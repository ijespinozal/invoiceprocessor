"""
Extractor de texto para archivos Excel (.xlsx, .xls).
Convierte el contenido de las celdas a texto plano estructurado
para que la IA pueda interpretarlo como una factura.
"""

import logging
from typing import Optional

import pandas as pd

from extractors.base_extractor import BaseExtractor

logger = logging.getLogger(__name__)


class ExcelExtractor(BaseExtractor):
    """Extrae texto/datos de archivos Excel usando pandas."""

    def __init__(self, file_path: str):
        super().__init__(file_path)
        self._text_cache: Optional[str] = None

    # ─────────────────────────────────────────────────────────────────────────
    def extract_text(self) -> str:
        """
        Lee todas las hojas del Excel y las convierte a texto estructurado.
        El formato de salida facilita que la IA identifique cabeceras e ítems.
        """
        if self._text_cache is not None:
            return self._text_cache

        try:
            xl = pd.ExcelFile(self.file_path)
        except Exception as e:
            logger.error(f"Error al abrir Excel '{self.file_path.name}': {e}")
            self._text_cache = ""
            return ""

        parts = []
        for sheet_name in xl.sheet_names:
            try:
                df = xl.parse(sheet_name, header=None, dtype=str)
                # Rellenar NaN con cadena vacía
                df = df.fillna("")
                sheet_text = self._dataframe_to_text(df, sheet_name)
                if sheet_text.strip():
                    parts.append(sheet_text)
            except Exception as e:
                logger.warning(f"No se pudo leer la hoja '{sheet_name}': {e}")

        self._text_cache = "\n\n".join(parts)
        return self._text_cache

    # ─────────────────────────────────────────────────────────────────────────
    def is_image_based(self) -> bool:
        """Los archivos Excel siempre tienen texto seleccionable."""
        return False

    # ─────────────────────────────────────────────────────────────────────────
    def _dataframe_to_text(self, df: pd.DataFrame, sheet_name: str) -> str:
        """
        Convierte un DataFrame a texto legible conservando la estructura tabular.
        Elimina filas completamente vacías para reducir ruido.
        """
        lines = [f"=== Hoja: {sheet_name} ==="]
        for _, row in df.iterrows():
            # Filtrar celdas vacías de la fila
            cell_values = [str(v).strip() for v in row if str(v).strip()]
            if cell_values:
                lines.append(" | ".join(cell_values))
        return "\n".join(lines)
