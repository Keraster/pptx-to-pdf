# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['pptx_to_pdf.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=['pythoncom', 'win32com', 'win32com.client', 'openpyxl', 'pptx', 'pymupdf'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'scipy', 'sqlalchemy', 'pydantic', 'rich', 'pygments', 'jinja2', 'fsspec', 'IPython', 'matplotlib', 'sklearn'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='PPTX_to_PDF',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
