# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec — 4fencingPackingList (FisherVC)
# Сборка: pyinstaller build.spec  или  .\build.ps1

from pathlib import Path

block_cipher = None
project_dir = Path(SPECPATH)

a = Analysis(
    [str(project_dir / "main.py")],
    pathex=[str(project_dir)],
    binaries=[],
    datas=[],
    hiddenimports=[
        "pdfplumber",
        "pdfminer",
        "pdfminer.layout",
        "pdfminer.pdfpage",
        "pdfminer.pdfinterp",
        "pdfminer.converter",
        "pdfminer.cmapdb",
        "pdfminer.pdfdocument",
        "pdfminer.pdftypes",
        "PIL",
        "PIL._imagingtk",
        "openpyxl",
        "openpyxl.cell._writer",
        "reportlab",
        "reportlab.pdfbase._fontdata",
        "reportlab.pdfbase._fontdata_enc_standard",
        "reportlab.pdfbase._fontdata_enc_winansi",
        "reportlab.pdfbase._fontdata_enc_symbol",
        "reportlab.pdfbase._fontdata_enc_zapfdingbats",
        "pandas",
        "pandas._libs.tslibs.timedeltas",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "matplotlib",
        "scipy",
        "numpy.tests",
        "pandas.tests",
        "pytest",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="4fencingPackingList",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    version=str(project_dir / "file_version_info.txt"),
    icon=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="4fencingPackingList",
)
