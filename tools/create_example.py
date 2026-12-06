"""Create fictional PPTX/XLSX input for a quick local check."""

from pathlib import Path

from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches, Pt


def main() -> None:
    output = Path(__file__).resolve().parents[1] / "example"
    output.mkdir(exist_ok=True)

    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    title = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
    title.text_frame.text = "Сертификат: {{ФИО}}"
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(30)
    detail = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
    detail.text_frame.text = "Курс: {{Курс}}"
    presentation.save(output / "template.pptx")

    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["ФИО", "Курс"])
    sheet.append(["Иван Петров", "Введение в дизайн"])
    sheet.append(["Мария Соколова", "Основы Python"])
    workbook.save(output / "data.xlsx")
    print(output)


if __name__ == "__main__":
    main()
