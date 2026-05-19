"""
Motor de OCR (Reconocimiento Óptico de Caracteres).
Detecta automáticamente qué motor de OCR está disponible e instala el mejor.

Orden de preferencia:
  1. pytesseract + Tesseract OCR   (externo, muy rápido, gratis)
  2. easyocr                       (Python puro, no necesita instalación externa)
  3. Sin OCR                        (muestra instrucciones al usuario)

Para PDFs escaneados e imágenes, se necesita uno de los dos primeros.
"""

import logging
from pathlib import Path
from typing import Optional

logger = logging.getLogger(__name__)

# Estado global del motor disponible (se detecta una sola vez)
_ocr_engine: Optional[str] = None   # "tesseract" | "easyocr" | None
_easyocr_reader = None               # Instancia reutilizable de easyocr.Reader


def detect_ocr_engine() -> Optional[str]:
    """
    Detecta qué motor OCR está disponible en el sistema.
    Retorna: "tesseract", "easyocr", o None si ninguno.
    """
    global _ocr_engine

    if _ocr_engine is not None:
        return _ocr_engine

    # ── Intento 1: Tesseract OCR ────────────────────────────────────────
    try:
        import pytesseract
        pytesseract.get_tesseract_version()
        _ocr_engine = "tesseract"
        logger.info("Motor OCR detectado: Tesseract")
        return _ocr_engine
    except Exception:
        pass

    # ── Intento 2: easyocr ───────────────────────────────────────────────
    try:
        import easyocr  # noqa: F401
        _ocr_engine = "easyocr"
        logger.info("Motor OCR detectado: easyocr")
        return _ocr_engine
    except ImportError:
        pass

    _ocr_engine = None
    logger.warning("No se encontró ningún motor OCR instalado.")
    return None


def is_ocr_available() -> bool:
    """Retorna True si hay algún motor OCR disponible."""
    return detect_ocr_engine() is not None


def get_easyocr_reader():
    """
    Retorna el Reader de easyocr si ya fue inicializado, o None si todavía
    no está listo (aún cargando en segundo plano) o si el motor no es easyocr.
    No bloquea: se usa para aprovechar el reader cuando ya está disponible.
    """
    return _easyocr_reader


def preload_ocr_engine() -> Optional[str]:
    """
    Inicializa el motor OCR por completo (incluyendo carga de modelos easyocr).
    Diseñado para llamarse en un hilo de fondo al iniciar la app,
    de modo que cuando el usuario procese facturas ya esté listo.

    Retorna el nombre del motor inicializado, o None si no hay OCR.
    """
    global _easyocr_reader

    engine = detect_ocr_engine()
    if engine == "easyocr" and _easyocr_reader is None:
        try:
            import easyocr
            logger.info("Pre-cargando modelos de easyocr en segundo plano...")
            _easyocr_reader = easyocr.Reader(['es', 'en'], gpu=False)
            logger.info("easyocr listo.")
        except Exception as e:
            logger.warning(f"No se pudo pre-cargar easyocr: {e}")
    return engine


def get_ocr_instructions() -> str:
    """Retorna instrucciones para instalar un motor OCR."""
    return (
        "Para leer PDFs escaneados e imágenes, instala uno de estos motores OCR:\n\n"
        "OPCIÓN A — easyocr (recomendado, sin instalación externa):\n"
        "  pip install easyocr\n"
        "  (descarga ~150 MB de modelos en el primer uso)\n\n"
        "OPCIÓN B — Tesseract OCR (más rápido):\n"
        "  1. Descarga: https://github.com/UB-Mannheim/tesseract/wiki\n"
        "  2. Durante la instalación: agrega idiomas 'Spanish' y 'English'\n"
        "  3. Reinicia la aplicación\n\n"
        "Para documentos con texto seleccionable (PDFs normales, Excel, Word)\n"
        "no necesitas instalar nada adicional."
    )


def image_to_text(image) -> str:
    """
    Extrae texto de un objeto PIL.Image usando el motor OCR disponible.

    Antes de pasar la imagen al OCR la redimensiona si supera MAX_OCR_LONG_EDGE
    píxeles en el lado más largo. Esto reduce el tiempo de procesamiento de
    easyocr en CPU (que escala con el área de la imagen) manteniendo calidad
    suficiente para leer texto de facturas.

    Args:
        image: PIL.Image.Image

    Returns:
        Texto extraído, cadena vacía si falla o no hay OCR.
    """
    engine = detect_ocr_engine()
    if engine is None:
        return ""

    image = _prepare_for_ocr(image)

    if engine == "tesseract":
        return _ocr_tesseract(image)
    elif engine == "easyocr":
        return _ocr_easyocr(image)
    return ""


# Lado máximo en píxeles antes de redimensionar para OCR.
# 1100 px preserva la calidad de texto de facturas con ~3x menos tiempo en CPU.
_MAX_OCR_LONG_EDGE = 1400


def _prepare_for_ocr(image):
    """
    Prepara la imagen para OCR aplicando dos optimizaciones:
      1. Redimensiona si el lado más largo supera _MAX_OCR_LONG_EDGE
         (easyocr escala cuadráticamente con el área).
      2. Convierte a escala de grises — reduce el tiempo de easyocr ~2x
         sin afectar la calidad de lectura de texto.
    """
    try:
        from PIL import Image as PILImage
        w, h = image.size
        long_edge = max(w, h)

        # 1. Redimensionar si es necesario
        if long_edge > _MAX_OCR_LONG_EDGE:
            scale = _MAX_OCR_LONG_EDGE / long_edge
            new_w = max(1, int(w * scale))
            new_h = max(1, int(h * scale))
            logger.debug(f"Redimensionando para OCR: {w}x{h} → {new_w}x{new_h}")
            image = image.resize((new_w, new_h), PILImage.LANCZOS)

        # 2. Convertir a escala de grises (~2x más rápido en easyocr CPU)
        if image.mode != 'L':
            image = image.convert('L')

        return image
    except Exception:
        return image  # si falla, usar la imagen original sin modificar


def _ocr_tesseract(image) -> str:
    """Extrae texto con pytesseract + Tesseract OCR."""
    try:
        import pytesseract
        # Configuración optimizada para facturas
        config = "--psm 3 --oem 3"
        # Intentar con español+inglés; si no están los dos, usar los disponibles
        try:
            text = pytesseract.image_to_string(image, lang="spa+eng", config=config)
        except Exception:
            text = pytesseract.image_to_string(image, config=config)
        return text.strip()
    except Exception as e:
        logger.error(f"Error en OCR Tesseract: {e}")
        return ""


def _ocr_easyocr(image) -> str:
    """Extrae texto con easyocr."""
    global _easyocr_reader
    try:
        import easyocr
        import numpy as np

        # Inicializar el reader solo una vez (descarga modelos si es la primera vez)
        if _easyocr_reader is None:
            logger.info("Inicializando easyocr (puede tardar la primera vez)...")
            _easyocr_reader = easyocr.Reader(['es', 'en'], gpu=False)

        # Convertir PIL Image a numpy array
        img_array = np.array(image)
        results = _easyocr_reader.readtext(img_array, detail=0, paragraph=True)
        return "\n".join(results)
    except Exception as e:
        logger.error(f"Error en OCR easyocr: {e}")
        return ""
