"""
Módulo generador del Excel final (reporte).
Toma la lista de MatchedInvoice y produce el archivo .xlsx de salida
con todas las columnas especificadas, fórmulas y formato profesional.
"""

import logging
import re
from datetime import date
from pathlib import Path
from typing import List, Optional

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from openpyxl.utils import get_column_letter

from config.settings import (
    COL_IDX_AJUSTE,
    COL_IDX_CATEGORIA,
    COL_IDX_PARTIDA,
    COL_IDX_VALOR_FOB,
    FIXED_VALUES,
    OUTPUT_COLUMNS,
)
from core.translator import translate_en_to_es
from models.data_models import InvoiceData, InvoiceItem, MatchedInvoice

logger = logging.getLogger(__name__)

# Palabras clave que indican mercancía USADA/REACONDICIONADA → ESTADO "20"
_USADO_RE = re.compile(
    r'\b(?:used|usado|refurb(?:ished)?|remanufactur(?:ado|ed)?|reacondicion(?:ado)?)\b',
    re.IGNORECASE,
)


def _determine_estado(description: str) -> str:
    """Retorna '20' si la descripción indica producto usado/reacondicionado, '01' en cualquier otro caso."""
    return "20" if _USADO_RE.search(description or "") else "01"


# Columnas numéricas que se muestran con 3 decimales en el Excel
_THREE_DECIMAL_COLS = {
    "VALOR FOB", "AJUSTE", "FLETE", "PESO BRUTO",
    "CANT BULTOS", "UNIDAD FISICA", "UNIDAD COMERCIAL",
}


def _distribute_evenly(total: float, n: int, decimals: int = 2) -> list:
    """
    Distribuye `total` en exactamente `n` partes con redondeo correcto.
    Los primeros n-1 partes reciben el piso (floor) al número de decimales
    indicado; la última parte recibe el resto, garantizando que la suma
    sea exactamente `total`.

    Ejemplo: _distribute_evenly(3.4, 3) → [1.13, 1.13, 1.14]  (suma=3.40)
    """
    if n <= 0:
        return []
    if n == 1:
        return [round(total, decimals)]
    factor = 10 ** decimals
    base   = int(total * factor / n) / factor   # floor a `decimals` decimales
    parts  = [base] * (n - 1)
    parts.append(round(total - base * (n - 1), decimals))
    return parts

# ─────────────────────────────────────────────────────────────────────────────
# ESTILOS DEL EXCEL
# ─────────────────────────────────────────────────────────────────────────────
HEADER_FILL  = PatternFill("solid", fgColor="1F4E79")   # Azul oscuro
HEADER_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=9)
CELL_FONT    = Font(name="Calibri", size=9)
BORDER_SIDE  = Side(style="thin", color="BFBFBF")
THIN_BORDER  = Border(
    left=BORDER_SIDE, right=BORDER_SIDE,
    top=BORDER_SIDE,  bottom=BORDER_SIDE,
)

# Letra Excel de las columnas clave (calculadas desde los índices en settings)
_LETTER_FOB    = get_column_letter(COL_IDX_VALOR_FOB)   # "AI"
_LETTER_AJUSTE = get_column_letter(COL_IDX_AJUSTE)      # "AJ"


class ReportGenerator:
    """
    Genera el archivo Excel final con los datos del MANIFIESTO y las facturas.
    Aplica fórmulas, formatos y validaciones según las especificaciones.
    """

    def __init__(self):
        self._wb: Optional[Workbook] = None

    # ─────────────────────────────────────────────────────────────────────────
    def generate(
        self,
        matched_invoices: List[MatchedInvoice],
        output_path: str,
        ruc_transportista: str = "",
        ruc_dteer: str = "",
        referencia: str = "",
        translate_descriptions: bool = False,
    ) -> tuple:
        """
        Genera el archivo Excel y lo guarda en output_path.

        Args:
            matched_invoices: Lista de GuíasHija con sus facturas asociadas
            output_path: Ruta completa del archivo Excel de salida

        Returns:
            Tuple (success: bool, message: str)
        """
        try:
            self._wb = Workbook()
            ws = self._wb.active
            ws.title = "Tabla Final"

            # ── Cabecera ────────────────────────────────────────────────────
            self._write_header(ws)

            # ── Datos ───────────────────────────────────────────────────────
            current_row = 2  # Fila 1 = cabecera, datos empiezan en fila 2
            for matched in matched_invoices:
                if not matched.invoices:
                    logger.warning(
                        f"GuiaHija '{matched.manifiesto_row.guia_hija}' "
                        "no tiene facturas — omitida del reporte."
                    )
                    continue
                current_row = self._write_matched_invoice(
                    ws, matched, current_row,
                    ruc_transportista=ruc_transportista,
                    ruc_dteer=ruc_dteer,
                    referencia=referencia,
                    translate_descriptions=translate_descriptions,
                )

            # ── Formato final ────────────────────────────────────────────────
            self._apply_column_widths(ws)
            self._freeze_header(ws)

            # ── Guardar ──────────────────────────────────────────────────────
            Path(output_path).parent.mkdir(parents=True, exist_ok=True)
            self._wb.save(output_path)

            total_rows = current_row - 2
            logger.info(f"Reporte generado: '{output_path}' con {total_rows} filas de datos.")
            return True, f"Reporte generado exitosamente con {total_rows} filas.\n📁 {output_path}"

        except Exception as e:
            logger.exception(f"Error al generar el reporte: {e}")
            return False, f"Error al generar el reporte: {e}"

    # ─────────────────────────────────────────────────────────────────────────
    # ESCRITURA DE CABECERA
    # ─────────────────────────────────────────────────────────────────────────

    def _write_header(self, ws) -> None:
        """Escribe la fila de cabecera con estilos."""
        for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = THIN_BORDER
        ws.row_dimensions[1].height = 30

    # ─────────────────────────────────────────────────────────────────────────
    # ESCRITURA DE FILAS POR GUIA HIJA
    # ─────────────────────────────────────────────────────────────────────────

    def _write_matched_invoice(
        self,
        ws,
        matched: MatchedInvoice,
        start_row: int,
        ruc_transportista: str = "",
        ruc_dteer: str = "",
        referencia: str = "",
        translate_descriptions: bool = False,
    ) -> int:
        """
        Escribe todas las filas correspondientes a una GuiaHija.
        Cada ítem de cada factura genera UNA fila en el Excel.
        Retorna la próxima fila disponible.
        """
        mr = matched.manifiesto_row
        today_str = date.today().strftime("%d/%m/%Y")

        # Distribuir flete y peso sin decimales periódicos (3 decimales)
        n_items      = matched.total_items
        flete_values = _distribute_evenly(mr.flete, n_items, decimals=3) if n_items else []
        peso_values  = _distribute_evenly(mr.peso,  n_items, decimals=3) if n_items else []

        current_row = start_row
        global_item_num = 0    # Contador global de ítems para esta GuiaHija
        is_first_item = True   # Solo el primer ítem lleva el valor de BULTOS

        for invoice in matched.invoices:
            for item in invoice.items:
                idx = global_item_num   # índice 0-based antes de incrementar
                global_item_num += 1
                self._write_item_row(
                    ws                = ws,
                    row               = current_row,
                    mr                = mr,
                    invoice           = invoice,
                    item              = item,
                    item_num          = global_item_num,
                    today_str         = today_str,
                    flete_item        = flete_values[idx] if flete_values else 0.0,
                    peso_item         = peso_values[idx]  if peso_values  else 0.0,
                    is_first               = is_first_item,
                    ruc_transportista      = ruc_transportista,
                    ruc_dteer              = ruc_dteer,
                    referencia             = referencia,
                    translate_descriptions = translate_descriptions,
                )
                is_first_item = False
                current_row += 1

        return current_row

    # ─────────────────────────────────────────────────────────────────────────
    # ESCRITURA DE UNA FILA (UN ÍTEM)
    # ─────────────────────────────────────────────────────────────────────────

    def _write_item_row(
        self, ws, row: int,
        mr, invoice: InvoiceData, item: InvoiceItem,
        item_num: int, today_str: str,
        flete_item: float, peso_item: float,
        is_first: bool,
        ruc_transportista: str = "",
        ruc_dteer: str = "",
        referencia: str = "",
        translate_descriptions: bool = False,
    ) -> None:
        """
        Escribe una fila completa con todos los campos del Excel de salida.
        Los campos vacíos (sin especificación de valor) quedan en blanco.
        """

        # Letras de columna para las fórmulas de esta fila
        fob_cell    = f"{_LETTER_FOB}{row}"
        ajuste_cell = f"{_LETTER_AJUSTE}{row}"
        formula_sum = f"({fob_cell}+{ajuste_cell})"

        qty_3dec = round(float(item.quantity), 3)
        raw_desc = item.description_short or item.description_full
        desc = translate_en_to_es(raw_desc) if translate_descriptions else raw_desc

        # ── Construir diccionario columna→valor ───────────────────────────
        values = {
            # ─ Datos del MANIFIESTO ─
            "GUIA HIJA":                    mr.guia_hija,
            "FECHA EMISION":                today_str,
            "CATEGORIA":                    f"=IF({formula_sum}<=200,\"02\",\"03\")",
            "RUC TRANSPORTISTA":            ruc_transportista,
            "RUC DTEER":                    ruc_dteer,
            "TIPO FACTURA":                 "01",
            "FACTURA":                      invoice.invoice_code,
            "FECHA FACTURA":                invoice.date,
            "RIESGO IMPORTADOR":            FIXED_VALUES["RIESGO IMPORTADOR"],
            "INDICADOR DIVER. GUIAS":       "",
            "INDICADOR ENV FRONTERA":       "",
            "INDICADOR RECONOCIMIENTO FISICO": "N",
            "VIGENCIA DE MERCADERIA":       "N",

            # ─ Consignatario (del MANIFIESTO) ─
            "TIPO DOCUMENTO CONSIGNATARIO": mr.tipo_documento,
            "NRO DOCUMENTO CONSIGNATARIO":  mr.dni,
            "NOMBRE COMPLETO CONSIGNATARIO": mr.consignatario,
            "DIRECCION CONSIGNATARIO":      FIXED_VALUES["DIRECCION CONSIGNATARIO"],
            "CIUDAD CONSIGNATARIO":         FIXED_VALUES["CIUDAD CONSIGNATARIO"],
            "PAIS CONSIGNATARIO":           FIXED_VALUES["PAIS CONSIGNATARIO"],
            "TELEFONO":                     "",
            "CORREO":                       "",

            # ─ Embarcador (vacío por ahora) ─
            "TIPO DOCUMENTO EMBARCADOR":    "",
            "NRO DOCUMENTO EMBARCADOR":     "",
            "NOMBRE COMPLETO EMBARCADOR":   "",

            # ─ Remitente (de la factura) ─
            "TIPO DOCUMENTO REMITENTE":     "",
            "NRO DOCUMENTO REMITENTE":      "",
            "NOMBRE COMPLETO REMITENTE":    invoice.seller_name,
            "DIRECCION REMITENTE":          "",
            "CIUDAD REMITENTE":             "",
            "PAIS REMITENTE":               "",

            # ─ Ítem / Producto ─
            "ITEM":                         str(item_num).zfill(4),   # 0001, 0002, ...
            "PARTIDA ARANCELARIA":          f"=IF({formula_sum}<=200,9809000020,9809000030)",
            "TNAN":                         "",
            "PAIS ORIGEN":                  "US",

            # ─ Valores FOB y Ajuste (claves para las fórmulas) ─
            "VALOR FOB":                    round(item.total_price, 3),
            "AJUSTE":                       0.0,

            # ─ Flete y Peso (distribuidos entre todos los ítems de la GuiaHija) ─
            "MONEDA FLETE":                 "USD",
            "FLETE":                        round(flete_item, 3),
            "SEGURO":                       "",
            "PESO BRUTO":                   round(peso_item, 3),

            # ─ CANT BULTOS: primer ítem con valor, resto 0.000 ─
            "CANT BULTOS":                  round(float(mr.bultos), 3) if is_first else 0.0,

            # ─ Unidades ─
            "UNIDAD FISICA":                qty_3dec,
            "TIPO UNIDAD COMERCIAL":        "U",
            "UNIDAD COMERCIAL":             qty_3dec,

            # ─ Descripción del producto (traducida si está habilitado) ─
            "DESCRIPCION MERCANCIA":        desc,
            "DESCRIPCION COMERCIAL":        desc,
            "MARCA":                        item.brand,
            "MODELO":                       item.model,

            # ─ ESTADO: "01"=nuevo/sin dato, "20"=usado/reacondicionado ─
            "ESTADO":                       _determine_estado(item.description_full),
            "MERCANCIA RESTRINGIDA":        "",
            "CATEGORIA RIESGO":             "",
            "CONTENIDO":                    "",
            "TIPO DE SEGURO":               1,
            "REFERENCIA":                   referencia,
        }

        # ── Escribir cada celda ───────────────────────────────────────────
        for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
            value = values.get(col_name, "")
            cell = ws.cell(row=row, column=col_idx, value=value)
            cell.font = CELL_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=False)

            if isinstance(value, (int, float)):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if col_name in _THREE_DECIMAL_COLS:
                    cell.number_format = "0.000"

    # ─────────────────────────────────────────────────────────────────────────
    # FORMATO FINAL
    # ─────────────────────────────────────────────────────────────────────────

    def _apply_column_widths(self, ws) -> None:
        """Ajusta el ancho de cada columna según el contenido."""
        # Anchos predefinidos para columnas conocidas
        custom_widths = {
            "GUIA HIJA":                    12,
            "FECHA EMISION":                13,
            "CATEGORIA":                    10,
            "FACTURA":                      16,
            "FECHA FACTURA":                13,
            "TIPO DOCUMENTO CONSIGNATARIO": 12,
            "NRO DOCUMENTO CONSIGNATARIO":  14,
            "NOMBRE COMPLETO CONSIGNATARIO": 25,
            "NOMBRE COMPLETO REMITENTE":    22,
            "ITEM":                         6,
            "PARTIDA ARANCELARIA":          16,
            "VALOR FOB":                    12,
            "FLETE":                        10,
            "PESO BRUTO":                   10,
            "CANT BULTOS":                  11,
            "UNIDAD FISICA":                12,
            "DESCRIPCION MERCANCIA":        30,
            "DESCRIPCION COMERCIAL":        30,
            "MARCA":                        14,
            "MODELO":                       16,
        }
        for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
            letter = get_column_letter(col_idx)
            width  = custom_widths.get(col_name, 11)
            ws.column_dimensions[letter].width = width

    def _freeze_header(self, ws) -> None:
        """Congela la fila de cabecera para facilitar la navegación."""
        ws.freeze_panes = "A2"
