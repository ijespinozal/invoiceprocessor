"""
Extractor de texto para archivos PDF.
Estrategia:
  1. Intenta extraer texto seleccionable con pdfplumber (rápido, gratuito).
  2. Si el texto extraído es muy corto (PDF escaneado), marca el doc como imagen-based
     para que el AI parser lo procese con visión.
"""

import logging
from pathlib import Path
from typing import Optional

from extractors.base_extractor import BaseExtractor

logger = logging.getLogger(__name__)

# Cantidad mínima de caracteres para considerar que un PDF tiene texto real
MIN_TEXT_LENGTH = 50


class PDFExtractor(BaseExtractor):
    """Extrae texto de archivos PDF usando pdfplumber como motor principal."""

    def __init__(self, file_path: str):
        super().__init__(file_path)
        self._text_cache: Optional[str] = None   # Caché para evitar re-procesar

    # ─────────────────────────────────────────────────────────────────────────
    def extract_text(self) -> str:
        """
        Extrae todo el texto del PDF concatenando todas las páginas.
        Retorna string vacío si falla o si el PDF no tiene texto (escaneado).
        """
        if self._text_cache is not None:
            return self._text_cache

        try:
            import pdfplumber
        except ImportError:
            logger.error("pdfplumber no está instalado. Ejecuta: pip install pdfplumber")
            self._text_cache = ""
            return ""

        text_parts = []
        try:
            with pdfplumber.open(self.file_path) as pdf:
                for page_num, page in enumerate(pdf.pages, start=1):
                    page_text = page.extract_text()
                    if page_text:
                        text_parts.append(f"--- Página {page_num} ---\n{page_text}")
        except Exception as e:
            logger.error(f"Error al leer PDF '{self.file_path.name}': {e}")
            self._text_cache = ""
            return ""

        pdfplumber_text = "\n".join(text_parts)

        # Si hay texto real de pdfplumber, intentar también leer el logo/header
        # de la primera página por OCR (el nombre de empresa suele estar en imagen).
        # Se usa como fallback en _find_seller() si el texto no lo contiene.
        if len(pdfplumber_text.strip()) >= MIN_TEXT_LENGTH:
            header_company = self._extract_header_company()
            if header_company:
                pdfplumber_text = f"[HEADER]: {header_company}\n" + pdfplumber_text

        self._text_cache = pdfplumber_text
        return self._text_cache

    # ─────────────────────────────────────────────────────────────────────────
    def is_image_based(self) -> bool:
        """
        Devuelve True si el PDF parece ser un escáneo (sin texto extraíble).
        En ese caso el AI parser lo enviará como imagen a Claude Vision.
        """
        text = self.extract_text()
        return len(text.strip()) < MIN_TEXT_LENGTH

    # ─────────────────────────────────────────────────────────────────────────
    def extract_pages_as_images(self) -> list:
        """
        Convierte las páginas del PDF a objetos PIL.Image para OCR o visión.
        Intenta primero con pypdfium2 (ya incluido con pdfplumber, sin dependencias extra).
        Fallback a pdf2image/poppler si pypdfium2 no está disponible.
        Retorna lista de imágenes PIL, vacía si ambos fallan.
        """
        # ── Intento 1: pypdfium2 (viene con pdfplumber, no requiere poppler) ──
        images = self._render_with_pypdfium2()
        if images:
            return images

        # ── Intento 2: pdf2image + poppler (requiere instalación externa) ──
        try:
            from pdf2image import convert_from_path
            images = convert_from_path(str(self.file_path), dpi=200)
            return images
        except ImportError:
            logger.warning("pdf2image/poppler no disponible.")
            return []
        except Exception as e:
            logger.error(f"Error al convertir PDF a imágenes con pdf2image: {e}")
            return []

    def _extract_header_company(self) -> str:
        """
        Intenta extraer el nombre de empresa del área de logo (esquina superior
        derecha de la primera página) usando OCR de alta resolución.

        Solo se ejecuta si el Reader de easyocr ya está inicializado en memoria
        (precargado al inicio de la app). Si no está listo, retorna "" sin bloquear.

        Estrategia:
          1. Renderizar la página a escala 2.0
          2. Recortar la mitad derecha + 22% superior (área típica de logo)
          3. Aumentar la resolución del recorte ×2.5 con PIL (≈ escala 5× para esa zona)
          4. Ejecutar OCR y limpiar el texto resultante
        """
        try:
            from core.ocr_engine import get_easyocr_reader
            reader = get_easyocr_reader()
            if reader is None:
                return ''   # Aún cargando en segundo plano — no bloquear

            import pypdfium2 as pdfium
            import numpy as np
            from PIL import Image as PILImage

            doc = pdfium.PdfDocument(str(self.file_path))
            page = doc[0]
            # Renderizar a escala 5.0 para capturar detalles del logo
            # (logos estilizados requieren alta resolución para OCR confiable)
            # Luego recortar para mantener la imagen de OCR manejable.
            bitmap = page.render(scale=5.0)
            img = bitmap.to_pil()
            w, h = img.size

            # Recorte: mitad derecha (x ≥ 45%) × franja superior (y ≤ 22%)
            crop_hi = img.crop((int(w * 0.45), 0, w, int(h * 0.22)))

            results = reader.readtext(np.array(crop_hi), detail=1, paragraph=False)
            texts = [t for _, t, c in results if c >= 0.25 and len(t.strip()) >= 2]
            if not texts:
                return ''

            company = PDFExtractor._cleanup_company_ocr(texts)
            if company:
                logger.debug(f"Logo OCR → empresa: {company!r}")
            return company

        except Exception as e:
            logger.debug(f"No se pudo extraer empresa del header: {e}")
            return ''

    @staticmethod
    def _cleanup_company_ocr(tokens: list) -> str:
        """
        Limpia el texto OCR de un logo de empresa:
          - "TE C H N 0 L 0 G Y" → "Technology"  (letras espaciadas + 0→O)
          - "better"              → "Better"       (capitalizar)
          - Descarta tokens de solo números o muy cortos
        """
        import re
        text = ' '.join(tokens)

        # Sustituir 0 sueltos por O (error típico de OCR en logos)
        text = re.sub(r'(?<=[A-Za-z])\b0\b(?=[A-Za-z ])', 'O', text)
        text = re.sub(r'\b0\b', 'O', text)

        # Colapsar secuencias de tokens de 1-2 caracteres en mayúscula: "T E C H" → "TECH"
        def _collapse(m):
            return m.group(0).replace(' ', '')
        text = re.sub(
            r'(?<!\w)(?:[A-Z0-9]{1,2} )+[A-Z0-9]{1,2}(?!\w)',
            _collapse, text,
        )

        # Sustituir 0→O en palabras completamente en mayúsculas
        def _fix_zeros(m):
            w = m.group(0)
            return w.replace('0', 'O') if re.match(r'^[A-Z0-9]{3,}$', w) else w
        text = re.sub(r'\b[A-Z0-9]{3,}\b', _fix_zeros, text)

        # Capitalizar y tomar máximo 5 palabras; descartar tokens de puro número
        words = [w.capitalize() for w in text.split()
                 if len(w) >= 2 and not re.match(r'^\d+$', w)]
        return ' '.join(words[:5])

    def _render_with_pypdfium2(self) -> list:
        """
        Renderiza las páginas del PDF usando pypdfium2.
        pypdfium2 se instala automáticamente con pdfplumber, no requiere poppler.
        Retorna lista de PIL.Image, vacía si falla.
        """
        try:
            import pypdfium2 as pdfium
            from PIL import Image

            pdf = pdfium.PdfDocument(str(self.file_path))
            images = []
            for page in pdf:
                # scale=2.0 → ~144 DPI, buena calidad para OCR
                bitmap = page.render(scale=2.0)
                pil_img = bitmap.to_pil()
                images.append(pil_img)
            return images

        except ImportError:
            logger.debug("pypdfium2 no disponible para renderizar PDF.")
            return []
        except Exception as e:
            logger.error(f"Error al renderizar PDF con pypdfium2: {e}")
            return []
