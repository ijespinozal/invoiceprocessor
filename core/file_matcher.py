"""
Módulo de matching entre archivos de facturas y filas del MANIFIESTO.

Lógica de matching:
  El nombre del archivo (sin extensión) se compara contra:
    1. La columna "GuiaHija" (ej: "MAND129", "MAND128")
    2. La columna "Consignatario" (ej: "ANA PEREZ", "Francisco Andrade")

  Se soportan sufijos para múltiples facturas por GuiaHija:
    - "MAND128 A", "MAND128 B", "MAND128 1", "MAND128 2"
    - "ANA PEREZ 1", "ANA PEREZ 2"

  El matching es tolerante a:
    - Diferencias de mayúsculas/minúsculas
    - Espacios adicionales
    - Acentos y caracteres especiales
"""

import re
import unicodedata
import logging
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from models.data_models import InvoiceData, ManifiestoRow, MatchedInvoice

logger = logging.getLogger(__name__)


def normalize(text: str) -> str:
    """
    Normaliza un texto para comparación:
      - Convierte a mayúsculas
      - Elimina acentos (á→a, ñ→n, etc.)
      - Elimina caracteres no alfanuméricos excepto espacios
      - Colapsa múltiples espacios en uno
    """
    # Quitar acentos
    nfkd = unicodedata.normalize("NFKD", text)
    text_no_accent = "".join(c for c in nfkd if not unicodedata.combining(c))
    # Mayúsculas, solo alfanumerico y espacios
    cleaned = re.sub(r"[^A-Z0-9 ]", " ", text_no_accent.upper())
    return re.sub(r"\s+", " ", cleaned).strip()


def extract_base_name(filename_stem: str) -> str:
    """
    Extrae el nombre base de un archivo eliminando los sufijos de orden
    (A, B, C, 1, 2, 3, etc.) que se usan cuando hay múltiples facturas
    por GuiaHija.

    Ejemplos:
      "MAND128 A"   → "MAND128"
      "MAND128 B"   → "MAND128"
      "MAND128 1"   → "MAND128"
      "ANA PEREZ 2" → "ANA PEREZ"
      "MAND129"     → "MAND129"   (sin sufijo, no cambia)
    """
    norm = normalize(filename_stem)
    # Eliminar sufijo final que sea una sola letra o un número
    stripped = re.sub(r'\s+[A-Z0-9]$', '', norm).strip()
    return stripped if stripped else norm


class FileMatcher:
    """
    Asocia archivos de facturas con las filas correspondientes del MANIFIESTO.
    Retorna una lista de MatchedInvoice listos para generar el reporte.
    """

    def __init__(self, manifiesto_rows: List[ManifiestoRow]):
        """
        Args:
            manifiesto_rows: Filas del MANIFIESTO ya cargadas por ManifiestoProcessor
        """
        self._rows = manifiesto_rows
        # Índice de búsqueda rápida: clave normalizada → ManifiestoRow
        self._index = self._build_index()

    # ─────────────────────────────────────────────────────────────────────────
    def match_files(
        self,
        invoice_map: Dict[str, InvoiceData],
    ) -> Tuple[List[MatchedInvoice], List[str]]:
        """
        Asocia facturas procesadas con filas del MANIFIESTO.

        Args:
            invoice_map: Diccionario {file_path: InvoiceData} de facturas ya procesadas

        Returns:
            Tuple:
              - matched: Lista de MatchedInvoice (una por fila del MANIFIESTO con facturas)
              - unmatched_files: Archivos que no se pudieron asociar a ninguna GuiaHija
        """
        # Agrupar archivos por GuiaHija
        groups: Dict[str, List[InvoiceData]] = {}   # guia_hija_key → [InvoiceData, ...]
        unmatched: List[str] = []

        for file_path, invoice_data in invoice_map.items():
            # Saltar entradas None (extracción que falló completamente)
            if invoice_data is None:
                unmatched.append(file_path)
                continue

            stem = Path(file_path).stem
            manifiesto_row = self._find_row(stem)

            if manifiesto_row is None:
                logger.warning(f"Sin match en MANIFIESTO para archivo: '{stem}'")
                unmatched.append(file_path)
                continue

            key = normalize(manifiesto_row.guia_hija)
            if key not in groups:
                groups[key] = []
            groups[key].append(invoice_data)
            logger.info(
                f"  '{stem}' → GuiaHija='{manifiesto_row.guia_hija}' "
                f"({manifiesto_row.consignatario})"
            )

        # Construir objetos MatchedInvoice
        matched: List[MatchedInvoice] = []
        for row in self._rows:
            key = normalize(row.guia_hija)
            invoices = groups.get(key, [])
            if invoices:
                matched.append(MatchedInvoice(
                    manifiesto_row=row,
                    invoices=invoices,
                ))

        logger.info(
            f"Matching completo: {len(matched)} GuíasHija con facturas, "
            f"{len(unmatched)} archivos sin match"
        )
        return matched, unmatched

    # ─────────────────────────────────────────────────────────────────────────
    def _build_index(self) -> Dict[str, ManifiestoRow]:
        """
        Construye un índice de búsqueda rápida desde:
          - GuiaHija normalizada → ManifiestoRow
          - Consignatario normalizado → ManifiestoRow
        """
        index: Dict[str, ManifiestoRow] = {}
        for row in self._rows:
            if row.guia_hija:
                index[normalize(row.guia_hija)] = row
            if row.consignatario:
                index[normalize(row.consignatario)] = row
        return index

    # ─────────────────────────────────────────────────────────────────────────
    def _find_row(self, filename_stem: str) -> Optional[ManifiestoRow]:
        """
        Busca la fila del MANIFIESTO que corresponde al nombre de archivo dado.
        Estrategia de búsqueda (orden de prioridad):
          1. Match exacto del nombre normalizado
          2. Match del nombre base (sin sufijo A/B/1/2)
        """
        norm_full = normalize(filename_stem)
        norm_base = extract_base_name(filename_stem)

        # Intento 1: match exacto
        if norm_full in self._index:
            return self._index[norm_full]

        # Intento 2: match del nombre base (para "MAND128 A" → "MAND128")
        if norm_base != norm_full and norm_base in self._index:
            return self._index[norm_base]

        # Intento 3: búsqueda por prefijo (el nombre del archivo comienza con una GuiaHija)
        for key, row in self._index.items():
            if norm_full.startswith(key) or norm_base.startswith(key):
                return row

        return None

    # ─────────────────────────────────────────────────────────────────────────
    def get_all_matched(self) -> List[MatchedInvoice]:
        """
        Retorna una lista de MatchedInvoice para TODAS las filas del MANIFIESTO,
        incluyendo las que no tienen facturas asociadas (invoices=[]).
        Útil para auditar cuáles guías quedaron sin factura.
        """
        result = []
        for row in self._rows:
            result.append(MatchedInvoice(manifiesto_row=row))
        return result
