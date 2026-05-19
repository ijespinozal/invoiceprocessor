"""
Módulo para cargar y validar el archivo Excel MANIFIESTO.
Convierte las filas del Excel en objetos ManifiestoRow.
"""

import logging
from pathlib import Path
from typing import List, Tuple

import pandas as pd

from config.settings import (
    MANIFIESTO_COL_BULTOS,
    MANIFIESTO_COL_CONSIGNATARIO,
    MANIFIESTO_COL_DESCRIPCION,
    MANIFIESTO_COL_DNI,
    MANIFIESTO_COL_FLETE,
    MANIFIESTO_COL_GUIA_HIJA,
    MANIFIESTO_COL_PESO,
    MANIFIESTO_COL_TIPO_DOC,
    MANIFIESTO_COL_USUARIO,
    MANIFIESTO_REQUIRED_COLUMNS,
)
from models.data_models import ManifiestoRow

logger = logging.getLogger(__name__)


class ManifiestoProcessor:
    """
    Carga y valida el archivo Excel MANIFIESTO.
    Provee los datos como lista de ManifiestoRow para uso en el pipeline.
    """

    def __init__(self):
        self._rows: List[ManifiestoRow] = []
        self._file_path: str = ""
        self._loaded: bool = False

    # ─────────────────────────────────────────────────────────────────────────
    def load(self, file_path: str) -> Tuple[bool, str]:
        """
        Carga el archivo MANIFIESTO desde un path.

        Args:
            file_path: Ruta completa al archivo .xlsx

        Returns:
            Tuple (success: bool, message: str)
        """
        path = Path(file_path)
        if not path.exists():
            return False, f"El archivo no existe: {file_path}"
        if path.suffix.lower() not in {".xlsx", ".xls"}:
            return False, "El MANIFIESTO debe ser un archivo Excel (.xlsx o .xls)"

        try:
            df = pd.read_excel(file_path, dtype=str)
        except Exception as e:
            return False, f"Error al leer el archivo Excel: {e}"

        # ── Validar columnas requeridas ────────────────────────────────────
        missing = [col for col in MANIFIESTO_REQUIRED_COLUMNS if col not in df.columns]
        if missing:
            return False, (
                f"El MANIFIESTO no contiene las columnas requeridas:\n"
                f"  Faltantes: {', '.join(missing)}\n"
                f"  Columnas encontradas: {', '.join(df.columns.tolist())}"
            )

        # ── Convertir filas a ManifiestoRow ────────────────────────────────
        self._rows = []
        for idx, row in df.iterrows():
            mr = ManifiestoRow(
                usuario=self._safe_str(row, MANIFIESTO_COL_USUARIO),
                guia_hija=self._safe_str(row, MANIFIESTO_COL_GUIA_HIJA),
                bultos=self._safe_float(row, MANIFIESTO_COL_BULTOS),
                peso=self._safe_float(row, MANIFIESTO_COL_PESO),
                flete=self._safe_float(row, MANIFIESTO_COL_FLETE),
                consignatario=self._safe_str(row, MANIFIESTO_COL_CONSIGNATARIO),
                tipo_documento=self._safe_str(row, MANIFIESTO_COL_TIPO_DOC),
                dni=self._safe_str(row, MANIFIESTO_COL_DNI),
                descripcion=self._safe_str(row, MANIFIESTO_COL_DESCRIPCION),
                row_index=int(idx),
            )
            # Saltar filas vacías (sin GuiaHija ni Consignatario)
            if mr.guia_hija or mr.consignatario:
                self._rows.append(mr)

        if not self._rows:
            return False, "El MANIFIESTO no contiene filas de datos válidas."

        self._file_path = str(file_path)
        self._loaded = True
        logger.info(f"MANIFIESTO cargado: {len(self._rows)} filas desde '{path.name}'")
        return True, f"MANIFIESTO cargado exitosamente: {len(self._rows)} registros."

    # ─────────────────────────────────────────────────────────────────────────
    @property
    def rows(self) -> List[ManifiestoRow]:
        """Retorna la lista de filas del MANIFIESTO cargado."""
        return self._rows

    @property
    def is_loaded(self) -> bool:
        """True si el MANIFIESTO fue cargado correctamente."""
        return self._loaded

    @property
    def file_name(self) -> str:
        """Nombre del archivo cargado."""
        return Path(self._file_path).name if self._file_path else ""

    # ─────────────────────────────────────────────────────────────────────────
    # HELPERS
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _safe_str(row: pd.Series, col: str) -> str:
        """Lee una celda como string; retorna '' si no existe o es NaN."""
        val = row.get(col, "")
        if pd.isna(val) or val is None:
            return ""
        return str(val).strip()

    @staticmethod
    def _safe_float(row: pd.Series, col: str) -> float:
        """Lee una celda como float; retorna 0.0 si no existe, NaN o no numérico."""
        val = row.get(col, 0)
        if pd.isna(val) or val is None:
            return 0.0
        try:
            return float(str(val).replace(",", "."))
        except (ValueError, TypeError):
            return 0.0
