"""
Parser dedicado para facturas en formato Word (.docx / .doc).
Lee el documento con python-docx directamente para preservar la estructura de tablas.

Maneja tres formatos de tabla:
  1. Normal    — una fila por ítem con encabezados reconocibles (NAZLY RODRIGUEZ, MUNDI134)
  2. Multi-línea — celda de producto con saltos de línea internos (LEAN TIRAPO JULIA)
  3. Apilado   — todos los ítems en una sola fila de la tabla, separados por \\n
                 dentro de cada celda (MUNDI131 B / joyería)

NO afecta el procesamiento de PDFs, imágenes ni Excel.
"""

import re
import logging
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from models.data_models import InvoiceData, InvoiceItem

logger = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────────────────────
# TABLAS DE RECONOCIMIENTO DE ENCABEZADOS
# ─────────────────────────────────────────────────────────────────────────────

_QTY_HEADERS = {
    'cantidad', 'cant', 'qty', 'quantity', 'unidades', 'unidad',
    'units', 'pcs', 'pza', 'pzas', 'u', 'qty ordered',
}
_DESC_HEADERS = {
    'producto', 'descripcion', 'descripcion', 'description',
    'concepto', 'articulo', 'articulo', 'article', 'detalle',
    'detail', 'item', 'items', 'mercaderia', 'mercancias',
    'activity', 'activities',
}
_PRICE_HEADERS = {
    'precio', 'price', 'valor', 'costo', 'unitario', 'unit',
    'p.unitario', 'pu', '$', 's/.', 'monto', 'rate',
    'unit price', 'p/u',
}
_TOTAL_HEADERS = {'total', 'importe', 'amount', 'subtotal', 'sub-total'}
_BRAND_HEADERS = {'marca', 'brand', 'fabricante', 'manufacturer'}
_MODEL_HEADERS = {
    'modelo', 'model', 'codigo', 'code', 'cod', 'sku', 'ref',
    'item #', 'item#', 'codigo articulo', 'codigo de producto',
}

_FOOTER_RE = re.compile(
    r'^\s*(?:sub[\s\-]*total|total|impuest|tax|igv|iva|descuento|discount|'
    r'shipping|envio|flete|thank|gracias|balance\s*due)',
    re.IGNORECASE,
)
_META_SKIP_RE = re.compile(
    r'\b(?:order|invoice|factura|fecha|date|number|numero|thank|you|'
    r'ship|bill|sold\s*to|due\s*date|terms|deliver|account|payment|'
    r'billing|fulfillment|details|address|'
    r'january|february|march|april|may|june|july|august|'
    r'september|october|november|december)\b',
    re.IGNORECASE,
)

# Marcas conocidas para detección cuando la heurística falla
_KNOWN_BRANDS: set = {
    'JBL', 'SONY', 'SAMSUNG', 'LG', 'APPLE', 'AMAZON', 'BEATS', 'BOSE',
    'HARMAN', 'PIONEER', 'KENWOOD', 'JABRA', 'SENNHEISER', 'ANKER',
    'NIKE', 'ADIDAS', 'PUMA', 'REEBOK', 'CONVERSE', 'NEW BALANCE',
    'COACH', 'GUCCI', 'PRADA', 'MICHAEL KORS', 'CALVIN KLEIN',
    'ARMANI', 'TOMMY HILFIGER', 'RALPH LAUREN', 'HUGO BOSS', 'LACOSTE',
    'VICTORIA SECRET', 'JORDAN', 'UNDER ARMOUR',
    'HP', 'DELL', 'LENOVO', 'ASUS', 'ACER', 'MICROSOFT', 'INTEL',
    'CANON', 'NIKON', 'FUJIFILM', 'GOPRO',
    'SUBARU', 'TOYOTA', 'HONDA', 'FORD', 'BMW', 'MERCEDES', 'AUDI', 'NISSAN',
}


def _norm(text: str) -> str:
    nfkd = unicodedata.normalize('NFD', text)
    return ''.join(c for c in nfkd if not unicodedata.combining(c)).lower().strip()


def _to_float(text: str) -> Optional[float]:
    if not text:
        return None
    clean = re.sub(r'[^\d.,]', '', text.strip())
    if not clean:
        return None
    try:
        if clean.count(',') == 1 and clean.count('.') == 0:
            clean = clean.replace(',', '.')
        elif clean.count(',') >= 1 and clean.count('.') >= 1:
            if clean.rindex(',') > clean.rindex('.'):
                clean = clean.replace('.', '').replace(',', '.')
            else:
                clean = clean.replace(',', '')
        return float(clean)
    except ValueError:
        return None


# ─────────────────────────────────────────────────────────────────────────────
class WordInvoiceParser:
    """Parser de facturas Word. Lee tablas directamente con python-docx."""

    def parse(self, file_path: str) -> Optional[InvoiceData]:
        try:
            from docx import Document
        except ImportError:
            logger.error("python-docx no está instalado. Ejecuta: pip install python-docx")
            return None

        try:
            doc = Document(str(file_path))
        except Exception as e:
            logger.error(f"Error abriendo Word '{Path(file_path).name}': {e}")
            return InvoiceData(
                source_file=file_path, extraction_ok=False,
                error_message=f"No se pudo abrir el archivo: {e}", items=[],
            )

        invoice_code, date, seller_name = self._extract_metadata(doc)

        # Complementar metadata faltante buscando en textboxes del documento.
        # Algunos Word tienen el número de factura en una caja de texto flotante
        # que python-docx no expone como párrafo ni como celda de tabla.
        if not invoice_code or not date:
            for txbx in self._extract_textbox_texts(str(file_path)):
                if not invoice_code:
                    invoice_code = self._find_invoice_code(txbx)
                if not invoice_code:
                    # Patrón específico: "ORDER NO  PAGE  fecha  número  pág"
                    m = re.search(
                        r'ORDER\s+NO\b.{0,60}?(\d{5,8})\s+\d{1,2}\b',
                        txbx, re.IGNORECASE | re.DOTALL,
                    )
                    if m:
                        invoice_code = m.group(1)
                if not date:
                    date = self._find_date(txbx)
                if invoice_code and date:
                    break

        items = self._extract_items_from_tables(doc)

        # Fallback: si las tablas no dieron resultados, intentar extracción XML completa
        # (captura texto de cajas de texto y elementos de dibujo que python-docx ignora)
        if not items:
            xml_text = self._extract_xml_text(str(file_path))
            if xml_text:
                receipt = self._parse_receipt_xml_text(xml_text, str(file_path))
                if receipt.items:
                    items = receipt.items
                    if not invoice_code:
                        invoice_code = receipt.invoice_code
                    if not date:
                        date = receipt.date
                    if not seller_name:
                        seller_name = receipt.seller_name

        # Último recurso: text_parser genérico
        if not items:
            from extractors.word_extractor import WordExtractor
            from core.text_parser import TextInvoiceParser
            text = WordExtractor(file_path).extract_text()
            result = TextInvoiceParser().parse(text, source_file=file_path)
            items = result.items
            if not invoice_code:
                invoice_code = result.invoice_code
            if not date:
                date = result.date
            if not seller_name:
                seller_name = result.seller_name

        ok = bool(items and any(i.total_price > 0 for i in items))
        logger.info(
            f"word_parser '{Path(file_path).name}': "
            f"code={invoice_code!r}, seller={seller_name!r}, items={len(items)}"
        )
        return InvoiceData(
            invoice_code=invoice_code,
            date=date,
            seller_name=seller_name,
            items=items,
            source_file=file_path,
            extraction_ok=ok,
            error_message="" if ok else "No se identificaron ítems en el documento Word.",
        )

    # ─────────────────────────────────────────────────────────────────────────
    # METADATA
    # ─────────────────────────────────────────────────────────────────────────

    def _extract_metadata(self, doc) -> Tuple[str, str, str]:
        invoice_code = ""
        date = ""
        seller_name = ""

        # Párrafos (suelen tener nombre de empresa, número de orden, fecha)
        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            if not invoice_code:
                invoice_code = self._find_invoice_code(text)
            if not date:
                date = self._find_date(text)
            if not seller_name:
                seller_name = self._try_seller(text)

        # Celdas anteriores al header de la primera tabla
        if doc.tables and (not invoice_code or not date or not seller_name):
            table = doc.tables[0]
            header_row_idx, _ = self._find_header_row(table)
            limit = header_row_idx if header_row_idx > 0 else min(5, len(table.rows))
            for row in table.rows[:limit]:
                line = " ".join(
                    c.text.strip().replace('\n', ' ')
                    for c in self._unique_cells(row)
                    if c.text.strip()
                )
                if not invoice_code:
                    invoice_code = self._find_invoice_code(line)
                if not date:
                    date = self._find_date(line)
                if not seller_name:
                    seller_name = self._try_seller(line)

        return invoice_code, date, seller_name

    @staticmethod
    def _find_known_brand(text: str) -> str:
        """Busca marcas conocidas en el texto. Devuelve la primera encontrada o ''."""
        upper = text.upper()
        for brand in _KNOWN_BRANDS:
            if re.search(r'\b' + re.escape(brand) + r'\b', upper):
                return brand
        return ''

    # Palabras que NO son códigos de factura aunque el regex las capture
    _CODE_BLACKLIST = {
        'invoice', 'order', 'issue', 'date', 'number', 'numero', 'total', 'price',
        'receipt', 'shipment', 'delivery', 'payment', 'tracking', 'note', 'terms',
        'billing', 'shipping', 'details', 'address', 'summary', 'thank', 'from',
        'item', 'name', 'quantity', 'amount', 'description', 'method', 'credit',
    }

    @staticmethod
    def _find_invoice_code(text: str) -> str:
        patterns = [
            # "Order Number:\t32605034" — patrón específico, evita capturar "Number" o "Issue"
            r'(?:order|pedido)\s+(?:number|numero|n[°º]?)\s*[:\t]+\s*([A-Z0-9][\w\-]{2,20})',
            r'(?:invoice|order|factura|pedido|receipt)[#\s:#nNº°\'"]*([A-Z0-9][\w\-\.]{2,20})',
            r"[Nn][°º'\"]\s*:?\s*([A-Z0-9][\w\-\.]{2,15})",
            r'#\s*([A-Z0-9][\w\-]{3,20})',
        ]
        for pat in patterns:
            m = re.search(pat, text, re.IGNORECASE)
            if m:
                val = m.group(1).strip().rstrip('.')
                if re.match(r'^\d{2}[/\-]\d{2}', val):
                    continue   # parece fecha
                # Rechazar palabras comunes capturadas como falsos positivos
                if re.match(r'^[A-Za-z]+$', val) and val.lower() in WordInvoiceParser._CODE_BLACKLIST:
                    continue
                return val
        return ""

    @staticmethod
    def _find_date(text: str) -> str:
        patterns = [
            r'(?:fecha|date)[:\s]+(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})',
            r'\b(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{4})\b',
            r'\b(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})\b',
        ]
        for pat in patterns:
            m = re.search(pat, text, re.IGNORECASE)
            if m:
                return WordInvoiceParser._normalize_date(m.group(1))
        # Formato con nombre de mes: "March 13, 2026" / "Issue Date: March 13, 2026"
        m = re.search(
            r'\b([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})\b',
            text, re.IGNORECASE,
        )
        if m:
            mon = WordInvoiceParser._MONTH_MAP.get(m.group(1).lower()[:3])
            if mon:
                return f"{m.group(2).zfill(2)}/{mon}/{m.group(3)}"
        return ""

    @staticmethod
    def _normalize_date(raw: str) -> str:
        parts = re.split(r'[/\-\.]', raw)
        if len(parts) != 3:
            return raw
        a, b, c = parts[0].strip(), parts[1].strip(), parts[2].strip()
        if len(a) == 4:
            return f"{c.zfill(2)}/{b.zfill(2)}/{a}"
        year = c if len(c) == 4 else f"20{c}"
        return f"{a.zfill(2)}/{b.zfill(2)}/{year}"

    @staticmethod
    def _try_seller(text: str) -> str:
        """Retorna el texto si parece nombre de empresa, vacío si es metadata."""
        if not text or len(text) <= 3:
            return ""
        if _META_SKIP_RE.search(text):
            return ""
        if re.match(r'^\d', text):
            return ""
        if re.search(r'@|www\.|http|\.com', text, re.IGNORECASE):
            return ""
        clean = re.sub(r'[0-9\$\./\-\:\,\#\+\t]', '', text).strip()
        return clean if len(clean) > 3 else ""

    # ─────────────────────────────────────────────────────────────────────────
    # UTILIDADES DE TABLA
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _unique_cells(row) -> list:
        """Retorna celdas únicas (descarta duplicados de celdas fusionadas)."""
        seen: set = set()
        result = []
        for cell in row.cells:
            if id(cell) not in seen:
                seen.add(id(cell))
                result.append(cell)
        return result

    def _find_header_row(self, table) -> Tuple[int, Dict[str, int]]:
        """
        Busca la fila con encabezados de tabla y retorna (row_idx, col_map).
        col_map mapea rol semántico → índice real de columna en la fila.
        Maneja celdas fusionadas (merged cells) usando índice de posición real.
        """
        for row_idx, row in enumerate(table.rows):
            col_map: Dict[str, int] = {}
            seen_ids: set = set()
            for col_i, cell in enumerate(row.cells):
                if id(cell) in seen_ids:
                    continue
                seen_ids.add(id(cell))

                key = _norm(cell.text.strip())
                key = re.sub(r'\s+', ' ', key)

                if key in _QTY_HEADERS and 'qty' not in col_map:
                    col_map['qty'] = col_i
                elif key in _DESC_HEADERS and 'desc' not in col_map:
                    col_map['desc'] = col_i
                elif key in _PRICE_HEADERS:
                    if 'price' not in col_map:
                        col_map['price'] = col_i
                    elif 'total' not in col_map:
                        # Segunda columna de precio → es el total de fila
                        col_map['total'] = col_i
                elif key in _TOTAL_HEADERS and 'total' not in col_map:
                    col_map['total'] = col_i
                elif key in _BRAND_HEADERS and 'brand' not in col_map:
                    col_map['brand'] = col_i
                elif key in _MODEL_HEADERS and 'model' not in col_map:
                    col_map['model'] = col_i

            if 'desc' in col_map and ('price' in col_map or 'total' in col_map):
                return row_idx, col_map

        return -1, {}

    # ─────────────────────────────────────────────────────────────────────────
    # EXTRACCIÓN DE ÍTEMS
    # ─────────────────────────────────────────────────────────────────────────

    def _extract_items_from_tables(self, doc) -> List[InvoiceItem]:
        for table in doc.tables:
            header_row_idx, col_map = self._find_header_row(table)
            if not col_map or 'desc' not in col_map:
                continue
            if self._is_stacked_format(table, header_row_idx, col_map):
                items = self._extract_stacked_items(table, header_row_idx, col_map)
            else:
                items = self._extract_normal_items(table, header_row_idx, col_map)
            if items:
                return items
        return []

    def _is_stacked_format(
        self, table, header_row_idx: int, col_map: Dict[str, int]
    ) -> bool:
        """
        True si el formato es apilado: todos los ítems en una sola fila,
        separados por \\n dentro de cada celda.
        Criterio: la columna de precio O total también tiene múltiples líneas.
        Esto distingue el formato apilado (MUNDI131 B) del formato de celda
        multi-línea (LEAN TIRAPO JULIA, donde solo la descripción tiene varias líneas).
        """
        start = header_row_idx + 1
        if start >= len(table.rows):
            return False
        row = table.rows[start]

        desc_col = col_map.get('desc', -1)
        if desc_col < 0 or desc_col >= len(row.cells):
            return False
        desc_lines = [l.strip() for l in row.cells[desc_col].text.split('\n') if l.strip()]
        if len(desc_lines) < 3:
            return False

        # Verificar que la columna de precio o total también tenga múltiples líneas
        for col_key in ('price', 'total', 'qty'):
            col_idx = col_map.get(col_key, -1)
            if col_idx < 0 or col_idx >= len(row.cells):
                continue
            value_lines = [l.strip() for l in row.cells[col_idx].text.split('\n') if l.strip()]
            if len(value_lines) >= 2:
                return True

        return False

    def _cell_text_at(self, row, col_idx: int) -> str:
        """Retorna el texto de la celda en la posición col_idx (maneja merged cells)."""
        if col_idx < len(row.cells):
            return row.cells[col_idx].text
        return ""

    def _extract_normal_items(
        self, table, header_row_idx: int, col_map: Dict[str, int]
    ) -> List[InvoiceItem]:
        """
        Extracción fila por fila.
        Normaliza saltos de línea internos en cada celda (une con espacio).
        Soporta columnas MARCA y MODELO explícitas.
        """
        items: List[InvoiceItem] = []
        from core.text_parser import TextInvoiceParser
        text_parser = TextInvoiceParser()

        for row in table.rows[header_row_idx + 1:]:
            cells: Dict[int, str] = {}
            seen_ids: set = set()
            for col_i, cell in enumerate(row.cells):
                if id(cell) in seen_ids:
                    continue
                seen_ids.add(id(cell))
                cells[col_i] = ' '.join(
                    l.strip() for l in cell.text.split('\n') if l.strip()
                )

            desc_raw = cells.get(col_map['desc'], '').strip()
            if not desc_raw:
                continue
            if _FOOTER_RE.match(desc_raw):
                break
            if _norm(desc_raw) in _DESC_HEADERS:
                continue

            qty = 1.0
            if 'qty' in col_map:
                qty = _to_float(cells.get(col_map['qty'], '')) or 1.0
            if qty <= 0 or qty > 9999:
                qty = 1.0

            price: Optional[float] = None
            total: Optional[float] = None
            if 'price' in col_map:
                price = _to_float(cells.get(col_map['price'], ''))
            if 'total' in col_map:
                total = _to_float(cells.get(col_map['total'], ''))

            if price is None and total is None:
                continue
            if total is None:
                total = round((price or 0.0) * qty, 2)
            if price is None:
                price = round(total / qty, 2) if qty else total
            if (total or 0) <= 0:
                continue

            explicit_brand = cells.get(col_map.get('brand', -1), '').strip().upper()
            explicit_model = cells.get(col_map.get('model', -1), '').strip().upper()

            if explicit_brand:
                # Columna MARCA explícita: no cortar la descripción con heurísticas
                brand      = explicit_brand
                model      = explicit_model or "S/M"
                short_desc = desc_raw
            else:
                brand, model, short_desc = text_parser._extract_brand_model(desc_raw)
                if explicit_model:
                    model = explicit_model
                # Si la heurística no detectó marca, buscar en lista de marcas conocidas
                if (not brand or brand == 'S/M'):
                    known = WordInvoiceParser._find_known_brand(desc_raw)
                    if known:
                        brand = known

            items.append(InvoiceItem(
                description_full  = desc_raw,
                description_short = short_desc,
                brand             = brand or "S/M",
                model             = model or "S/M",
                quantity          = qty,
                unit_price        = round(price or 0.0, 2),
                total_price       = round(total or 0.0, 2),
            ))

        return items

    def _extract_stacked_items(
        self, table, header_row_idx: int, col_map: Dict[str, int]
    ) -> List[InvoiceItem]:
        """
        Extracción de formato apilado: todos los ítems en una sola fila,
        separados por \\n dentro de cada celda.
        Usa la columna con más líneas como guía del número total de ítems
        y mapea proporcionalmente las columnas más cortas (p.ej. descripciones
        que agrupan varios ítems por línea).
        """
        items: List[InvoiceItem] = []
        from core.text_parser import TextInvoiceParser
        text_parser = TextInvoiceParser()

        for row in table.rows[header_row_idx + 1:]:
            cells: Dict[int, str] = {}
            seen_ids: set = set()
            for col_i, cell in enumerate(row.cells):
                if id(cell) in seen_ids:
                    continue
                seen_ids.add(id(cell))
                cells[col_i] = cell.text

            def _split(col_key: str) -> List[str]:
                raw = cells.get(col_map.get(col_key, -1), '')
                return [l.strip() for l in raw.split('\n') if l.strip()] if raw else []

            descs  = _split('desc')
            qtys   = _split('qty')
            prices = _split('price')
            totals = _split('total')

            if not descs and not prices and not totals:
                continue

            # Columna con más líneas determina el número real de ítems
            n_items = max(len(qtys), len(prices), len(totals))
            if n_items == 0:
                continue

            # Normalizar descripciones: si hay menos líneas que ítems,
            # mapear proporcionalmente (varias descripciones por línea)
            def _get_desc(i: int) -> str:
                if not descs:
                    return ""
                if len(descs) >= n_items:
                    return descs[i] if i < len(descs) else descs[-1]
                idx = min(int(i * len(descs) / n_items), len(descs) - 1)
                return descs[idx]

            for i in range(n_items):
                desc_raw = _get_desc(i)
                if _FOOTER_RE.match(desc_raw):
                    break

                qty = _to_float(qtys[i] if i < len(qtys) else '') or 1.0
                if qty <= 0 or qty > 9999:
                    qty = 1.0

                price = _to_float(prices[i] if i < len(prices) else '')
                total = _to_float(totals[i] if i < len(totals) else '')

                if price is None and total is None:
                    continue
                if total is None:
                    total = round((price or 0.0) * qty, 2)
                if price is None:
                    price = round(total / qty, 2) if qty else total
                if (total or 0) <= 0:
                    continue

                brand, model, short_desc = text_parser._extract_brand_model(desc_raw)

                items.append(InvoiceItem(
                    description_full  = desc_raw,
                    description_short = short_desc,
                    brand             = brand or "S/M",
                    model             = model or "S/M",
                    quantity          = qty,
                    unit_price        = round(price or 0.0, 2),
                    total_price       = round(total or 0.0, 2),
                ))

        return items

    # ─────────────────────────────────────────────────────────────────────────
    # EXTRACCIÓN XML COMPLETA (cajas de texto, dibujos, etc.)
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _extract_textbox_texts(file_path: str) -> list:
        """Retorna lista de textos de cada textbox (txbxContent) del documento."""
        import zipfile as _zf
        import re as _re
        try:
            with _zf.ZipFile(file_path, 'r') as z:
                if 'word/document.xml' not in z.namelist():
                    return []
                xml = z.read('word/document.xml').decode('utf-8', errors='replace')
                texts = []
                seen = set()
                for m in _re.finditer(r'<w:txbxContent>(.*?)</w:txbxContent>', xml, _re.DOTALL):
                    t = _re.sub(r'<[^>]+>', ' ', m.group(1))
                    t = _re.sub(r'\s+', ' ', t).strip()
                    if t and t not in seen:
                        seen.add(t)
                        texts.append(t)
                return texts
        except Exception:
            return []

    @staticmethod
    def _extract_xml_text(file_path: str) -> str:
        """Extrae TODO el texto del docx leyendo el XML crudo, incluyendo
        cajas de texto y elementos de dibujo que python-docx no expone."""
        import zipfile as _zipfile
        import re as _re
        try:
            with _zipfile.ZipFile(file_path, 'r') as z:
                if 'word/document.xml' not in z.namelist():
                    return ''
                content = z.read('word/document.xml').decode('utf-8', errors='replace')
                text = _re.sub(r'<[^>]+>', ' ', content)
                text = (text.replace('&amp;', '&').replace('&lt;', '<')
                        .replace('&gt;', '>').replace('&nbsp;', ' '))
                return _re.sub(r'\s+', ' ', text).strip()
        except Exception:
            return ''

    _MONTH_MAP = {
        'jan': '01', 'feb': '02', 'mar': '03', 'apr': '04',
        'may': '05', 'jun': '06', 'jul': '07', 'aug': '08',
        'sep': '09', 'oct': '10', 'nov': '11', 'dec': '12',
        'january': '01', 'february': '02', 'march': '03', 'april': '04',
        'june': '06', 'july': '07', 'august': '08', 'september': '09',
        'october': '10', 'november': '11', 'december': '12',
    }

    def _parse_receipt_xml_text(self, xml_text: str, file_path: str) -> 'InvoiceData':
        """Intenta extraer ítems de recibos/órdenes online (eBay, Amazon, tiendas)."""
        items: List[InvoiceItem] = []
        invoice_code = ''
        date = ''
        seller_name = ''

        # ── PATRÓN A: eBay / PayPal ───────────────────────────────────────────
        # "Qty Item name ... Item price"  →  "1 Telefono Apple - 256 GB - Model: A3257 . Made in China. ... $199.99"
        if 'Item name' in xml_text and 'Item price' in xml_text:
            m = re.search(
                r'\b(\d+)\s+([\w][\w\s\-\.]{4,50}?)\s+-\s+'
                r'(?:\d[\d\s]*\w+\s+-\s+)?'
                r'Model:\s*([\w\-]+)\s*\.\s*Made\s+in[^$]*'
                r'\$\s*([\d\s\.,]+)',
                xml_text, re.IGNORECASE,
            )
            if m:
                qty       = float(m.group(1))
                desc_raw  = m.group(2).strip()
                model_val = m.group(3).strip().upper()
                price_val = _to_float(re.sub(r'\s', '', m.group(4)))
                if price_val and price_val > 0:
                    brand_val  = self._find_known_brand(desc_raw) or 'S/M'
                    short_desc = re.sub(r'\b' + re.escape(brand_val) + r'\b', '',
                                        desc_raw, flags=re.IGNORECASE).strip() or desc_raw
                    items.append(InvoiceItem(
                        description_full=desc_raw, description_short=short_desc,
                        brand=brand_val, model=model_val,
                        quantity=qty, unit_price=round(price_val, 2),
                        total_price=round(price_val * qty, 2),
                    ))
            m_num = re.search(r'ORDER\s+NUMBER[:\s]+([\d\-]+)', xml_text, re.IGNORECASE)
            if m_num:
                invoice_code = m_num.group(1)
            m_dt = re.search(
                r'Order\s+placed\s+on\b[^,]+,\s*([A-Za-z]{3,9})\s+(\d{1,2}),?\s*([\d\s]{4,5})',
                xml_text, re.IGNORECASE,
            )
            if m_dt:
                mon  = self._MONTH_MAP.get(m_dt.group(1).lower()[:3], '00')
                day  = m_dt.group(2).zfill(2)
                year = re.sub(r'\s', '', m_dt.group(3))
                date = f"{day}/{mon}/{year}"

        # ── PATRÓN B: Amazon ──────────────────────────────────────────────────
        # "8 of: Amazon Echo Dot (5th generation) Sold by: ... $24.90 ... Order Total: $199.20"
        if not items and 'of:' in xml_text and 'Sold by' in xml_text:
            m = re.search(
                r'(\d+)\s+of:\s+([\w][\w\s\(\)\.]{3,60}?)\s+Sold\s+by:.*?\$\s*([\d\.,]+)',
                xml_text, re.IGNORECASE | re.DOTALL,
            )
            if m:
                qty      = float(m.group(1))
                desc_raw = m.group(2).strip()
                unit_p   = _to_float(m.group(3))
                m_tot = re.search(
                    r'(?:Order\s+Total|Item[^\$]*Subtotal)[:\s]*\$\s*([\d\.,]+)',
                    xml_text, re.IGNORECASE,
                )
                total_val = _to_float(m_tot.group(1)) if m_tot else round((unit_p or 0) * qty, 2)
                if unit_p and unit_p > 0:
                    m_model = re.search(
                        r'\(([^)]+(?:gen|model|version|edition)[^)]*)\)', desc_raw, re.IGNORECASE
                    )
                    model_val  = m_model.group(1).strip().upper() if m_model else 'S/M'
                    clean_desc = re.sub(r'\s*\([^)]*\)', '', desc_raw).strip()
                    brand_val  = (self._find_known_brand(clean_desc)
                                  or self._find_known_brand(desc_raw) or 'S/M')
                    short_desc = re.sub(r'\b' + re.escape(brand_val) + r'\b', '',
                                        clean_desc, flags=re.IGNORECASE).strip() or clean_desc
                    items.append(InvoiceItem(
                        description_full=desc_raw, description_short=short_desc,
                        brand=brand_val, model=model_val,
                        quantity=qty, unit_price=round(unit_p, 2),
                        total_price=round(total_val or unit_p * qty, 2),
                    ))
            m_num = re.search(
                r'(?:order\s+number|order\s+#)[:\s]*([\w\-]{5,30})', xml_text, re.IGNORECASE
            )
            if m_num:
                invoice_code = m_num.group(1)
            m_dt = re.search(
                r'Order\s+Placed:\s+([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})',
                xml_text, re.IGNORECASE,
            )
            if m_dt:
                mon  = self._MONTH_MAP.get(m_dt.group(1).lower()[:3], '00')
                date = f"{m_dt.group(2).zfill(2)}/{mon}/{m_dt.group(3)}"

        # ── PATRÓN C: tienda online (M&M style) ──────────────────────────────
        # "Product SKU Price ... Total  [product] For [brand] ... Fulfilled ... $price USD qty"
        if not items and 'Product' in xml_text and 'SKU' in xml_text and 'For ' in xml_text:
            m = re.search(
                r'Product\s+SKU\s+Price.*?Total\s+'
                r'([\w][\w\s\-]{5,60}?)\s+For\s+([\w]{3,20})'
                r'.*?Fulfilled',
                xml_text, re.IGNORECASE | re.DOTALL,
            )
            if m:
                desc_raw  = m.group(1).strip()
                brand_val = m.group(2).strip().upper()
                m_sku = re.search(r'(\w+-\w+-\w+[\w\-\s]{0,20}?-\d+)\s+\$', xml_text)
                model_val = re.sub(r'\s+', '', m_sku.group(1)).upper() if m_sku else 'S/M'
                m_price = re.search(r'\$\s*([\d\s\.]+)\s+USD\s+(\d+)\s+\$', xml_text)
                if m_price:
                    price_val = _to_float(re.sub(r'\s', '', m_price.group(1)))
                    qty_val   = float(m_price.group(2))
                else:
                    price_val = None
                    qty_val   = 1.0
                m_sub = re.search(r'Subtotal\s+\$\s*([\d\s\.]+)\s+USD', xml_text, re.IGNORECASE)
                total_val = _to_float(re.sub(r'\s', '', m_sub.group(1))) if m_sub else None
                if price_val and price_val > 0:
                    items.append(InvoiceItem(
                        description_full=desc_raw, description_short=desc_raw,
                        brand=brand_val, model=model_val,
                        quantity=qty_val, unit_price=round(price_val, 2),
                        total_price=round(total_val or price_val * qty_val, 2),
                    ))
            m_num = re.search(r'ORDER\s+#\s*(\d+)', xml_text, re.IGNORECASE)
            if m_num:
                invoice_code = m_num.group(1)
            m_dt = re.search(
                r'([A-Za-z]{4,9})\s+(\d{1,2}),\s+(\d{4})\s+\d{2}:\d{2}', xml_text,
            )
            if m_dt:
                mon  = self._MONTH_MAP.get(m_dt.group(1).lower()[:3], '00')
                date = f"{m_dt.group(2).zfill(2)}/{mon}/{m_dt.group(3)}"

        ok = bool(items and any(i.total_price > 0 for i in items))
        return InvoiceData(
            invoice_code=invoice_code, date=date, seller_name=seller_name,
            items=items, source_file=file_path, extraction_ok=ok,
            error_message='' if ok else 'No se encontraron ítems en el texto XML.',
        )
