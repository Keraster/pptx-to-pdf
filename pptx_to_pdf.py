#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Заполнение PPTX-шаблона данными из XLSX и сохранение отдельного PDF на каждую строку.

В презентации используйте плейсхолдеры вида {{ИмяСтолбца}}.
Имя файла тоже может содержать плейсхолдеры, например: Сертификат {{ФИО}}.
PDF можно раскладывать по подпапкам по столбцу, например: {{Специальность}}.
Для экспорта в PDF нужен установленный Microsoft PowerPoint.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

PLACEHOLDER_RE = re.compile(r"\{\{([^{}]+)\}\}")
INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


# ---------------------------------------------------------------------------
# Данные
# ---------------------------------------------------------------------------

def read_xlsx_rows(path: str) -> tuple[list[str], list[dict[str, str]]]:
    """Читает первый лист: заголовки и строки как словари столбец → значение."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        if not header_row:
            raise ValueError("В таблице нет заголовков.")

        columns: list[str] = []
        for cell in header_row:
            name = "" if cell is None else str(cell).strip()
            columns.append(name)

        if not any(columns):
            raise ValueError("Строка заголовков пуста.")

        data: list[dict[str, str]] = []
        for row in rows_iter:
            if row is None or all(c is None or str(c).strip() == "" for c in row):
                continue
            record: dict[str, str] = {}
            for idx, col in enumerate(columns):
                if not col:
                    continue
                value = row[idx] if idx < len(row) else None
                record[col] = "" if value is None else str(value)
            data.append(record)

        if not data:
            raise ValueError("В таблице нет строк с данными.")
        return columns, data
    finally:
        wb.close()


def find_placeholders_in_pptx(path: str) -> list[str]:
    """Собирает уникальные имена плейсхолдеров из первого слайда."""
    prs = Presentation(path)
    if not prs.slides:
        return []
    found: list[str] = []
    seen: set[str] = set()
    for text in _iter_shape_texts(prs.slides[0].shapes):
        for name in PLACEHOLDER_RE.findall(text):
            key = name.strip()
            if key and key not in seen:
                seen.add(key)
                found.append(key)
    return found


def apply_placeholders(text: str, values: dict[str, str]) -> str:
    def repl(match: re.Match[str]) -> str:
        key = match.group(1).strip()
        return values.get(key, "")

    return PLACEHOLDER_RE.sub(repl, text)


def sanitize_filename(name: str) -> str:
    name = INVALID_FILENAME_RE.sub("_", name).strip(" .")
    return name or "result"


def resolve_output_subdir(base: Path, folder_pattern: str, row: dict[str, str]) -> Path:
    """Подпапка по шаблону ({{Столбец}} или имя столбца). Пустой шаблон → base."""
    pattern = folder_pattern.strip()
    if not pattern:
        return base

    if "{{" not in pattern:
        pattern = "{{" + pattern + "}}"

    raw = apply_placeholders(pattern, row)
    parts: list[str] = []
    for part in re.split(r"[\\/]+", raw):
        cleaned = sanitize_filename(part)
        if cleaned:
            parts.append(cleaned)

    if not parts:
        parts = ["Без_категории"]

    target = base.joinpath(*parts)
    target.mkdir(parents=True, exist_ok=True)
    return target


def unique_pdf_path(directory: Path, base_name: str, used: set[str]) -> Path:
    """Строит уникальный путь PDF в папке (учитывает уже занятые имена в этой сессии)."""
    stem = Path(base_name).stem
    candidate = f"{stem}.pdf"
    n = 2
    while True:
        path = directory / candidate
        key = str(path).lower()
        if key not in used and not path.exists():
            used.add(key)
            return path
        candidate = f"{stem}_{n}.pdf"
        n += 1


# ---------------------------------------------------------------------------
# PPTX: замена текста
# ---------------------------------------------------------------------------

def _iter_shape_texts(shapes) -> list[str]:
    texts: list[str] = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            texts.extend(_iter_shape_texts(shape.shapes))
            continue
        if shape.has_text_frame:
            texts.append(shape.text_frame.text)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    texts.append(cell.text_frame.text)
    return texts


def _replace_in_text_frame(text_frame, values: dict[str, str]) -> None:
    for paragraph in text_frame.paragraphs:
        if not paragraph.runs:
            continue

        full = "".join(run.text for run in paragraph.runs)
        if "{{" not in full:
            continue

        new_full = apply_placeholders(full, values)
        if new_full == full:
            continue

        # Сохраняем форматирование первого run, остальной текст туда же
        paragraph.runs[0].text = new_full
        for run in paragraph.runs[1:]:
            run.text = ""


def _replace_in_shapes(shapes, values: dict[str, str]) -> None:
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            _replace_in_shapes(shape.shapes, values)
            continue
        if shape.has_text_frame:
            _replace_in_text_frame(shape.text_frame, values)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    _replace_in_text_frame(cell.text_frame, values)


def _duplicate_slide(prs: Presentation, index: int = 0):
    """Копирует слайд в конец презентации (включая картинки)."""
    from copy import deepcopy

    source = prs.slides[index]
    dest = prs.slides.add_slide(source.slide_layout)

    for shape in list(dest.shapes):
        shape.element.getparent().remove(shape.element)

    rId_map: dict[str, str] = {}
    for rel in source.part.rels.values():
        if "notesSlide" in rel.reltype or "slideLayout" in rel.reltype:
            continue
        try:
            if rel.is_external:
                new_rid = dest.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
            else:
                new_rid = dest.part.relate_to(rel.target_part, rel.reltype)
            rId_map[rel.rId] = new_rid
        except Exception:
            continue

    for shape in source.shapes:
        el = deepcopy(shape.element)
        for node in el.iter():
            for attr_name in list(node.attrib):
                if attr_name.endswith("}embed") or attr_name.endswith("}link") or attr_name.endswith("}id"):
                    old = node.get(attr_name)
                    if old in rId_map:
                        node.set(attr_name, rId_map[old])
        dest.shapes._spTree.append(el)

    return dest


def build_batch_pptx(template_path: str, rows: list[dict[str, str]], out_pptx: str) -> None:
    """Один PPTX: по слайду на каждую строку (сначала копируем шаблон, потом заполняем)."""
    shutil.copy2(template_path, out_pptx)
    prs = Presentation(out_pptx)
    if len(prs.slides) == 0:
        raise ValueError("В презентации нет слайдов.")

    for _ in range(len(rows) - 1):
        _duplicate_slide(prs, 0)

    for i, row in enumerate(rows):
        _replace_in_shapes(prs.slides[i].shapes, row)

    prs.save(out_pptx)


def export_pptx_to_pdf(pptx_path: str, pdf_path: str, app=None) -> None:
    """Экспорт через Microsoft PowerPoint (COM). Если app передан — переиспользуется."""
    try:
        import win32com.client  # type: ignore
        import pythoncom  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "Не установлен pywin32. Выполните: pip install pywin32"
        ) from exc

    pptx_path = str(Path(pptx_path).resolve())
    pdf_path = str(Path(pdf_path).resolve())
    Path(pdf_path).parent.mkdir(parents=True, exist_ok=True)

    own_app = app is None
    if own_app:
        pythoncom.CoInitialize()

    presentation = None
    try:
        if own_app:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            try:
                app.Visible = 0
            except Exception:
                app.Visible = 1

        presentation = app.Presentations.Open(
            pptx_path,
            WithWindow=False,
            ReadOnly=True,
        )
        # 32 = ppSaveAsPDF
        presentation.SaveAs(pdf_path, 32)
    except Exception as exc:
        raise RuntimeError(
            "Не удалось экспортировать в PDF. "
            "Убедитесь, что установлен Microsoft PowerPoint.\n\n"
            f"Детали: {exc}"
        ) from exc
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass
        if own_app and app is not None:
            try:
                app.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()


def export_with_deckcraft(pptx_path: str, pdf_path: str) -> None:
    """Export PPTX to PDF using DeckCraft CLI."""
    executable = shutil.which("deckcraft-cli")
    if not executable and os.name == "nt":
        for root in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
            if root:
                candidate = Path(root) / "ArtCraft" / "DeckCraft" / "deckcraft-cli.exe"
                if candidate.is_file():
                    executable = str(candidate)
                    break
    if not executable:
        raise RuntimeError("Не найден deckcraft-cli. Установите DeckCraft CLI или добавьте его в PATH.")
    result = subprocess.run(
        [executable, "convert", str(Path(pptx_path).resolve()), str(Path(pdf_path).resolve())],
        capture_output=True, text=True, encoding="utf-8", errors="replace", check=False,
    )
    if result.returncode != 0 or not Path(pdf_path).is_file():
        details = (result.stderr or result.stdout).strip()
        raise RuntimeError(f"DeckCraft не создал PDF: {details or 'неизвестная ошибка'}")


# Разрешение растеризации PDF (текст становится картинкой — не выделяется)
PDF_RASTER_DPI = 200


def split_pdf_to_paths(combined_pdf: Path, output_paths: list[Path]) -> None:
    """Режет PDF на отдельные файлы и растеризует страницы (текст невыделяемый)."""
    try:
        import pymupdf as fitz
    except ImportError as exc:
        raise RuntimeError(
            "Не установлен pymupdf. Выполните: pip install pymupdf"
        ) from exc

    doc = fitz.open(str(combined_pdf))
    try:
        if len(doc) != len(output_paths):
            raise RuntimeError(
                f"Число страниц PDF ({len(doc)}) не совпало "
                f"с числом строк ({len(output_paths)})."
            )

        zoom = PDF_RASTER_DPI / 72.0
        matrix = fitz.Matrix(zoom, zoom)

        for i, out_path in enumerate(output_paths):
            page = doc[i]
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            out_doc = fitz.open()
            try:
                rect = page.rect
                new_page = out_doc.new_page(width=rect.width, height=rect.height)
                new_page.insert_image(rect, pixmap=pix)
                out_path.parent.mkdir(parents=True, exist_ok=True)
                out_doc.save(str(out_path), deflate=True)
            finally:
                out_doc.close()
    finally:
        doc.close()


# Сколько строк обрабатывать за один экспорт в PowerPoint (баланс скорость/память)
PPTX_BATCH_SIZE = 80


def generate_pdfs(
    template_path: str,
    xlsx_path: str,
    output_dir: str,
    filename_pattern: str,
    folder_pattern: str = "",
    progress: Callable[[str], None] | None = None,
    exporter: str = "PowerPoint",
) -> list[str]:
    """Создаёт отдельный PDF для каждой строки Excel. Возвращает список путей."""
    def log(msg: str) -> None:
        if progress:
            progress(msg)

    if exporter not in ("PowerPoint", "DeckCraft"):
        raise ValueError(f"Неизвестный экспортёр: {exporter}")
    if exporter == "PowerPoint":
        try:
            import win32com.client  # type: ignore
            import pythoncom  # type: ignore
        except ImportError as exc:
            raise RuntimeError("Не установлен pywin32. Выполните: pip install pywin32") from exc

    log("Чтение Excel…")
    _, rows = read_xlsx_rows(xlsx_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    pattern = filename_pattern.strip() or "result"
    used_names: set[str] = set()
    results: list[str] = []

    # Сразу планируем пути выходных файлов
    planned: list[Path] = []
    for row in rows:
        target_dir = resolve_output_subdir(out_dir, folder_pattern, row)
        name = apply_placeholders(pattern, row)
        if not name.lower().endswith(".pdf"):
            name += ".pdf"
        name = sanitize_filename(name)
        planned.append(unique_pdf_path(target_dir, name, used_names))

    if exporter == "PowerPoint":
        pythoncom.CoInitialize()
    app = None
    try:
        if exporter == "PowerPoint":
            app = win32com.client.DispatchEx("PowerPoint.Application")
            try:
                app.Visible = 0
            except Exception:
                app.Visible = 1

        total = len(rows)
        with tempfile.TemporaryDirectory(prefix="pptx_fill_") as tmp:
            tmp_path = Path(tmp)
            for start in range(0, total, PPTX_BATCH_SIZE):
                end = min(start + PPTX_BATCH_SIZE, total)
                batch_rows = rows[start:end]
                batch_paths = planned[start:end]
                batch_no = start // PPTX_BATCH_SIZE + 1
                batches = (total + PPTX_BATCH_SIZE - 1) // PPTX_BATCH_SIZE

                log(f"Пакет {batch_no}/{batches}: заполнение слайдов {start + 1}–{end}…")
                batch_pptx = str(tmp_path / f"batch_{batch_no}.pptx")
                build_batch_pptx(template_path, batch_rows, batch_pptx)

                log(f"Пакет {batch_no}/{batches}: экспорт в PDF через PowerPoint…")
                batch_pdf = tmp_path / f"batch_{batch_no}.pdf"
                if exporter == "PowerPoint":
                    export_pptx_to_pdf(batch_pptx, str(batch_pdf), app=app)
                else:
                    export_with_deckcraft(batch_pptx, str(batch_pdf))

                log(f"Пакет {batch_no}/{batches}: сохранение PDF (текст как изображение)…")
                split_pdf_to_paths(batch_pdf, batch_paths)
                results.extend(str(p) for p in batch_paths)
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        if exporter == "PowerPoint":
            pythoncom.CoUninitialize()

    log(f"Готово: {len(results)} файл(ов)")
    return results


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("PPTX → PDF по шаблону")
        self.minsize(640, 580)
        self.geometry("720x620")

        self.pptx_var = tk.StringVar()
        self.xlsx_var = tk.StringVar()
        self.outdir_var = tk.StringVar()
        self.name_var = tk.StringVar(value="Сертификат {{ФИО}}")
        self.folder_var = tk.StringVar(value="{{Специальность}}")
        self.exporter_var = tk.StringVar(value="PowerPoint")

        self._build_ui()
        self._set_busy(False)

    def _build_ui(self) -> None:
        pad = {"padx": 12, "pady": 6}
        root = ttk.Frame(self, padding=12)
        root.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            root,
            text="Шаблон: один слайд PPTX с плейсхолдерами {{ИмяСтолбца}}. "
            "Каждая строка Excel → отдельный PDF.",
            wraplength=680,
        ).pack(anchor=tk.W, **pad)

        self._path_row(root, "Шаблон PPTX:", self.pptx_var, self._browse_pptx)
        self._path_row(root, "Таблица XLSX:", self.xlsx_var, self._browse_xlsx)
        self._path_row(root, "Папка сохранения:", self.outdir_var, self._browse_outdir)

        exporter_row = ttk.Frame(root)
        exporter_row.pack(fill=tk.X, **pad)
        ttk.Label(exporter_row, text="Экспорт через:", width=18).pack(side=tk.LEFT)
        ttk.Combobox(exporter_row, textvariable=self.exporter_var,
                     values=("PowerPoint", "DeckCraft"), state="readonly", width=18).pack(side=tk.LEFT)

        name_frame = ttk.Frame(root)
        name_frame.pack(fill=tk.X, **pad)
        ttk.Label(name_frame, text="Имя файла:", width=18).pack(side=tk.LEFT)
        ttk.Entry(name_frame, textvariable=self.name_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 0)
        )
        ttk.Label(
            root,
            text="Пример: Сертификат {{ФИО}} — расширение .pdf добавится само.",
            wraplength=680,
            foreground="#555",
        ).pack(anchor=tk.W, padx=12)

        folder_frame = ttk.Frame(root)
        folder_frame.pack(fill=tk.X, **pad)
        ttk.Label(folder_frame, text="Папки по столбцу:", width=18).pack(side=tk.LEFT)
        ttk.Entry(folder_frame, textvariable=self.folder_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        ttk.Label(
            root,
            text="Пример: {{Специальность}} или просто Специальность. "
            "Папки создаются автоматически. Пусто — всё в одну папку. "
            "Вложенность: {{Факультет}}/{{Специальность}}.",
            wraplength=680,
            foreground="#555",
        ).pack(anchor=tk.W, padx=12)

        info = ttk.Panedwindow(root, orient=tk.HORIZONTAL)
        info.pack(fill=tk.BOTH, expand=True, **pad)

        left = ttk.Labelframe(info, text="Плейсхолдеры в PPTX", padding=8)
        right = ttk.Labelframe(info, text="Столбцы в XLSX", padding=8)
        info.add(left, weight=1)
        info.add(right, weight=1)

        self.placeholders_list = tk.Listbox(left, height=8, exportselection=False)
        self.placeholders_list.pack(fill=tk.BOTH, expand=True)
        self.columns_list = tk.Listbox(right, height=8, exportselection=False)
        self.columns_list.pack(fill=tk.BOTH, expand=True)

        btns = ttk.Frame(root)
        btns.pack(fill=tk.X, **pad)
        ttk.Button(btns, text="Обновить списки", command=self.refresh_lists).pack(
            side=tk.LEFT
        )
        self.run_btn = ttk.Button(btns, text="Сгенерировать PDF", command=self.on_generate)
        self.run_btn.pack(side=tk.RIGHT)

        self.progress = ttk.Progressbar(root, mode="indeterminate")
        self.progress.pack(fill=tk.X, **pad)

        self.status_var = tk.StringVar(value="Выберите файлы и нажмите «Сгенерировать PDF».")
        ttk.Label(root, textvariable=self.status_var, wraplength=680).pack(
            anchor=tk.W, **pad
        )

        self.pptx_var.trace_add("write", lambda *_: self.after(200, self.refresh_lists))
        self.xlsx_var.trace_add("write", lambda *_: self.after(200, self.refresh_lists))

    def _path_row(
        self,
        parent: ttk.Frame,
        label: str,
        variable: tk.StringVar,
        command: Callable[[], None],
    ) -> None:
        frame = ttk.Frame(parent)
        frame.pack(fill=tk.X, padx=12, pady=4)
        ttk.Label(frame, text=label, width=18).pack(side=tk.LEFT)
        ttk.Entry(frame, textvariable=variable).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        ttk.Button(frame, text="Обзор…", command=command, width=10).pack(side=tk.RIGHT)

    def _browse_pptx(self) -> None:
        path = filedialog.askopenfilename(
            title="Шаблон презентации",
            filetypes=[("PowerPoint", "*.pptx"), ("Все файлы", "*.*")],
        )
        if path:
            self.pptx_var.set(path)
            if not self.outdir_var.get():
                self.outdir_var.set(str(Path(path).parent))

    def _browse_xlsx(self) -> None:
        path = filedialog.askopenfilename(
            title="Таблица Excel",
            filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
        )
        if path:
            self.xlsx_var.set(path)
            if not self.outdir_var.get():
                self.outdir_var.set(str(Path(path).parent))

    def _browse_outdir(self) -> None:
        path = filedialog.askdirectory(title="Папка для PDF")
        if path:
            self.outdir_var.set(path)

    def refresh_lists(self) -> None:
        self.placeholders_list.delete(0, tk.END)
        self.columns_list.delete(0, tk.END)

        pptx = self.pptx_var.get().strip()
        xlsx = self.xlsx_var.get().strip()

        placeholders: list[str] = []
        columns: list[str] = []

        if pptx and Path(pptx).is_file():
            try:
                placeholders = find_placeholders_in_pptx(pptx)
                for p in placeholders:
                    self.placeholders_list.insert(tk.END, p)
            except Exception as exc:
                self.placeholders_list.insert(tk.END, f"Ошибка: {exc}")

        if xlsx and Path(xlsx).is_file():
            try:
                columns, _ = read_xlsx_rows(xlsx)
                for c in columns:
                    if c:
                        self.columns_list.insert(tk.END, c)
            except Exception as exc:
                self.columns_list.insert(tk.END, f"Ошибка: {exc}")

        if placeholders and columns:
            missing = [p for p in placeholders if p not in columns]
            if missing:
                self.status_var.set(
                    "Столбцов нет в Excel (будут пустыми): " + ", ".join(missing)
                )
            else:
                self.status_var.set("Все плейсхолдеры найдены в столбцах Excel.")

    def _set_busy(self, busy: bool) -> None:
        state = tk.DISABLED if busy else tk.NORMAL
        self.run_btn.configure(state=state)
        if busy:
            self.progress.start(12)
        else:
            self.progress.stop()

    def on_generate(self) -> None:
        pptx = self.pptx_var.get().strip()
        xlsx = self.xlsx_var.get().strip()
        outdir = self.outdir_var.get().strip()
        pattern = self.name_var.get().strip()
        folder_pattern = self.folder_var.get().strip()

        if not pptx or not Path(pptx).is_file():
            messagebox.showerror("Ошибка", "Укажите существующий файл PPTX.")
            return
        if not xlsx or not Path(xlsx).is_file():
            messagebox.showerror("Ошибка", "Укажите существующий файл XLSX.")
            return
        if not outdir:
            messagebox.showerror("Ошибка", "Укажите папку сохранения.")
            return
        if not Path(outdir).is_dir():
            try:
                Path(outdir).mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                messagebox.showerror("Ошибка", f"Не удалось создать папку:\n{exc}")
                return
        if not pattern:
            messagebox.showerror("Ошибка", "Укажите имя выходного файла.")
            return

        self._set_busy(True)
        self.status_var.set("Генерация…")

        def work() -> None:
            try:
                result = generate_pdfs(
                    pptx,
                    xlsx,
                    outdir,
                    pattern,
                    folder_pattern=folder_pattern,
                    exporter=self.exporter_var.get(),
                    progress=lambda msg: self.after(0, lambda m=msg: self.status_var.set(m)),
                )
            except Exception as exc:
                # Важно: после except переменная exc обнуляется — захватываем заранее
                err_text = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
                self.after(0, lambda t=err_text: self._on_fail(t))
            else:
                self.after(0, lambda r=result: self._on_ok(r, outdir))

        threading.Thread(target=work, daemon=True).start()

    def _on_ok(self, paths: list[str], outdir: str) -> None:
        self._set_busy(False)
        self.status_var.set(f"Готово: {len(paths)} PDF в {outdir}")
        if messagebox.askyesno(
            "Готово",
            f"Создано файлов: {len(paths)}\nПапка:\n{outdir}\n\nОткрыть папку?",
        ):
            try:
                os.startfile(outdir)
            except OSError:
                pass

    def _on_fail(self, err_text: str) -> None:
        self._set_busy(False)
        self.status_var.set("Ошибка при генерации.")
        # Короткое сообщение + детали в конце
        short = err_text.strip().splitlines()[-1] if err_text.strip() else "Неизвестная ошибка"
        messagebox.showerror("Ошибка", f"{short}\n\nПодробности:\n{err_text[-1500:]}")


def main() -> None:
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
