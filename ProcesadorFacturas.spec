# -*- mode: python ; coding: utf-8 -*-

import glob
import os

# ── Tesseract OCR (binaries + tessdata) ────────────────────────────────────
_TESS_DIR = r'C:\Program Files\Tesseract-OCR'

_tess_binaries = (
    [(os.path.join(_TESS_DIR, 'tesseract.exe'), '.')]
    + [(f, '.') for f in glob.glob(os.path.join(_TESS_DIR, '*.dll'))]
)

_tess_data = [
    (os.path.join(_TESS_DIR, 'tessdata', 'eng.traineddata'), 'tessdata'),
    (os.path.join(_TESS_DIR, 'tessdata', 'spa.traineddata'), 'tessdata'),
    (os.path.join(_TESS_DIR, 'tessdata', 'osd.traineddata'), 'tessdata'),
]

# ── Análisis ────────────────────────────────────────────────────────────────
a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=_tess_binaries,
    datas=_tess_data,
    hiddenimports=[
        'pytesseract',
        'pdfplumber',
        'pdfminer',
        'pdfminer.high_level',
        'pdfminer.layout',
        'pdfminer.converter',
        'pdf2image',
        'PIL._imaging',
        'openpyxl',
        'xlrd',
        'pandas',
        'anthropic',
        'docx',
        'argostranslate',
        'argostranslate.translate',
        'argostranslate.package',
        'argostranslate.settings',
        'sentencepiece',
        'pkg_resources',
        'pkg_resources.py2_compat',
    ],
    hookspath=['hooks'],
    hooksconfig={},
    runtime_hooks=['hooks/rthook_tesseract.py'],
    # Excluir librerías pesadas de easyocr que no necesitamos
    # (Tesseract bundleado cubre todo el OCR)
    excludes=[
        'torch', 'torchvision', 'torchaudio',
        'cv2', 'opencv',
        'scipy',
        'pyarrow',
        'easyocr',
        'stanza',
        'sklearn', 'scikit_learn',
    ],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='ProcesadorFacturas',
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
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='ProcesadorFacturas',
)
