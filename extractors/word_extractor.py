"""
Extractor de texto para archivos Word (.docx).
Usa python-docx para leer párrafos y tablas del documento.
"""

import logging
from typing import Optional

from extractors.base_extractor import BaseExtractor

logger = logging.getLogger(__name__)


class WordExtractor(BaseExtractor):
    """Extrae texto de documentos Word (.docx) usando python-docx."""

    def __init__(self, file_path: str):
        super().__init__(file_path)
        self._text_cache: Optional[str] = None

    # ─────────────────────────────────────────────────────────────────────────
    def extract_text(self) -> str:
        """
        Extrae el texto de párrafos y tablas del documento Word.
        Las tablas se convierten en texto tabulado para preservar estructura.
        """
        if self._text_cache is not None:
            return self._text_cache

        try:
            from docx import Document
        except ImportError:
            logger.error("python-docx no está instalado. Ejecuta: pip install python-docx")
            self._text_cache = ""
            return ""

        try:
            doc = Document(str(self.file_path))
        except Exception as e:
            logger.error(f"Error al abrir Word '{self.file_path.name}': {e}")
            self._text_cache = ""
            return ""

        parts = []

        # ── Extraer párrafos ──────────────────────────────────────────────
        paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        if paragraphs:
            parts.append("\n".join(paragraphs))

        # ── Extraer tablas ────────────────────────────────────────────────
        for table_idx, table in enumerate(doc.tables, start=1):
            table_lines = [f"--- Tabla {table_idx} ---"]
            for row in table.rows:
                cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if cells:
                    table_lines.append(" | ".join(cells))
            if len(table_lines) > 1:
                parts.append("\n".join(table_lines))

        self._text_cache = "\n\n".join(parts)
        return self._text_cache

    # ─────────────────────────────────────────────────────────────────────────
    def is_image_based(self) -> bool:
        """Los documentos Word siempre tienen texto seleccionable."""
        return False
