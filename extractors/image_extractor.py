"""
Extractor para archivos de imagen (JPG, PNG, BMP, TIFF, etc.).
Estrategia:
  - El documento es siempre imagen-based (is_image_based=True).
  - extract_text() aplica OCR local con pytesseract como fallback.
  - El AI parser preferirá enviar la imagen directamente a Claude Vision
    para mejores resultados que OCR local.
"""

import base64
import logging
from pathlib import Path
from typing import Optional

from extractors.base_extractor import BaseExtractor

logger = logging.getLogger(__name__)


class ImageExtractor(BaseExtractor):
    """Extrae texto de imágenes usando OCR (pytesseract) o Claude Vision."""

    def __init__(self, file_path: str):
        super().__init__(file_path)
        self._text_cache: Optional[str] = None

    # ─────────────────────────────────────────────────────────────────────────
    def extract_text(self) -> str:
        """
        Extrae texto de la imagen mediante OCR con pytesseract.
        Requiere Tesseract OCR instalado en el sistema.
        Si falla, retorna cadena vacía (el AI parser usará visión directamente).
        """
        if self._text_cache is not None:
            return self._text_cache

        try:
            from PIL import Image
            import pytesseract
        except ImportError:
            logger.warning(
                "pytesseract o Pillow no están instalados. "
                "Se usará Claude Vision directamente para imágenes."
            )
            self._text_cache = ""
            return ""

        try:
            img = Image.open(self.file_path)
            # Configuración de Tesseract: modo de segmentación y lenguaje
            config = "--psm 3 --oem 3"
            text = pytesseract.image_to_string(img, lang="spa+eng", config=config)
            self._text_cache = text.strip()
        except Exception as e:
            logger.warning(f"OCR falló para '{self.file_path.name}': {e}. Se usará visión AI.")
            self._text_cache = ""

        return self._text_cache

    # ─────────────────────────────────────────────────────────────────────────
    def is_image_based(self) -> bool:
        """Las imágenes siempre son imagen-based."""
        return True

    # ─────────────────────────────────────────────────────────────────────────
    def get_base64(self) -> str:
        """
        Retorna la imagen como string base64.
        Usado por el AI parser para enviar la imagen a Claude Vision.
        """
        with open(self.file_path, "rb") as f:
            return base64.standard_b64encode(f.read()).decode("utf-8")

    # ─────────────────────────────────────────────────────────────────────────
    def get_media_type(self) -> str:
        """Determina el media type MIME según la extensión del archivo."""
        ext = self.file_path.suffix.lower()
        media_types = {
            ".jpg":  "image/jpeg",
            ".jpeg": "image/jpeg",
            ".png":  "image/png",
            ".gif":  "image/gif",
            ".webp": "image/webp",
            ".bmp":  "image/bmp",
            ".tiff": "image/tiff",
            ".tif":  "image/tiff",
        }
        return media_types.get(ext, "image/jpeg")
