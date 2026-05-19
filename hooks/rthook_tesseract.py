"""
Runtime hook de PyInstaller: apunta pytesseract al tesseract.exe bundleado.
Se ejecuta antes que cualquier código de usuario al arrancar el exe compilado.
"""
import os
import sys

if getattr(sys, 'frozen', False):
    _base = sys._MEIPASS
    _tesseract_exe = os.path.join(_base, 'tesseract.exe')

    # Tesseract 5.x trata TESSDATA_PREFIX como la carpeta que contiene
    # los archivos .traineddata directamente (no el padre de tessdata/).
    os.environ['TESSDATA_PREFIX'] = os.path.join(_base, 'tessdata')

    try:
        import pytesseract
        pytesseract.pytesseract.tesseract_cmd = _tesseract_exe
    except Exception:
        pass
