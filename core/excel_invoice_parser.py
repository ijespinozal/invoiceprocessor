"""
Parser dedicado para facturas en formato Excel (.xlsx / .xls).
Lee el DataFrame directamente —sin convertir a texto— para preservar
la estructura tabular y aplicar heurísticas específicas al formato Excel.

NO afecta el procesamiento de PDFs, imágenes ni Word.
"""

import re
import logging
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd

from models.data_models import InvoiceData, InvoiceItem

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# TABLAS DE CLASIFICACIÓN
# ─────────────────────────────────────────────────────────────────────────────

# Nombres de columna reconocidos → rol semántico
_QTY_HEADERS   = {'cantidad', 'cant', 'qty', 'quantity', 'unidades', 'pcs',
                  'pzas', 'unidad', 'u', 'q'}
_DESC_HEADERS  = {'producto', 'descripcion', 'descripción', 'description',
                  'concepto', 'articulo', 'artículo', 'article',
                  'detalle', 'detail', 'item', 'items', 'mercaderia', 'mercancias'}
_PRICE_HEADERS = {'precio', 'price', 'valor', 'costo', 'unitario',
                  'unit', 'p.unitario', 'pu', '$', 's/.', 'monto'}
_TOTAL_HEADERS = {'total', 'importe', 'amount', 'subtotal', 'sub-total'}

# Colores — nunca son marcas
_COLORS = {
    'negro', 'negra', 'blanco', 'blanca', 'rojo', 'roja', 'azul', 'verde',
    'gris', 'rosa', 'rosado', 'rosada', 'amarillo', 'amarilla', 'naranja',
    'morado', 'morada', 'violeta', 'beige', 'crema', 'cafe', 'marron',
    'dorado', 'plateado', 'plomo', 'celeste', 'turquesa', 'fucsia',
    'salmon', 'lila', 'corazon', 'color', 'floral', 'estampado',
    # English colors
    'black', 'white', 'red', 'blue', 'green', 'gray', 'grey', 'pink',
    'gold', 'silver', 'brown', 'burgundy', 'cream', 'navy',
    # Tonos y modificadores
    'claro', 'oscuro', 'light', 'dark', 'pastel',
    # Colores adicionales en español
    'mostaza', 'olivo', 'khaki', 'caqui', 'terracota', 'lavanda',
    'magenta', 'coral', 'vino', 'nude', 'off',
    # Patrones de tela — nunca son marcas
    'rayas', 'listado', 'listada', 'cuadros', 'puntos', 'flores',
    'floreado', 'floreada', 'estampado', 'estampada', 'liso', 'lisa',
}

# Tallas — nunca son marcas
_SIZES = {
    'talla', 'talle', 'size', 'grande', 'mediano', 'mediana',
    'pequeno', 'pequena', 'chico', 'chica', 'extra', 'plus',
    'xs', 'xxs', 'xxxs', 'xl', 'xxl', 'xxxl',
}
_SIZE_SINGLE_LETTERS = {'s', 'm', 'l', 'g', 'p'}   # solo si son 1 carácter solo

# Palabras de enlace — no son marcas
_STOPWORDS = {
    'de', 'del', 'la', 'el', 'los', 'las', 'un', 'una', 'para',
    'con', 'sin', 'por', 'en', 'a', 'y', 'e',
    'and', 'for', 'with', 'the', 'an', 'of',
}

# Sustantivos de producto: primera palabra es tipo, no marca
_PRODUCT_NOUNS = {
    # Calzado
    'zapatilla', 'zapatillas', 'zapato', 'zapatos', 'sandalia', 'sandalias',
    'bota', 'botas', 'tenis', 'calzado',
    # Ropa
    'camisa', 'camisas', 'camiseta', 'camisetas', 'polo', 'polos',
    'blusa', 'blusas', 'pantalon', 'pantalones', 'jean', 'jeans',
    'vestido', 'vestidos', 'falda', 'faldas', 'abrigo', 'abrigos',
    'casaca', 'casacas', 'chaqueta', 'chaquetas', 'chompa', 'chompas',
    'buzo', 'buzos', 'buso', 'busos', 'short', 'shorts',
    'bermuda', 'bermudas', 'leggins', 'medias', 'calcetines',
    'pantie', 'panties', 'panty', 'brasier', 'brasieres', 'bra',
    'boxer', 'boxers', 'calzon', 'calzones', 'ropa',
    'gorra', 'gorras', 'sombrero', 'sombreros', 'bufanda', 'bufandas',
    'guante', 'guantes', 'cinturon', 'cinturones', 'corbata', 'chaleco',
    # Bolsos y accesorios
    'bolso', 'bolsos', 'bolsa', 'bolsas', 'mochila', 'mochilas',
    'billetera', 'billeteras', 'cartera', 'carteras', 'bandolera', 'bandoleras',
    'maleta', 'maletas', 'maletin', 'monedero', 'monederos', 'neceser',
    # Joyería
    'collar', 'collares', 'pulsera', 'pulseras', 'aretes', 'anillo', 'anillos', 'cadena',
    # Tecnología
    'celular', 'celulares', 'telefono', 'telefonos', 'laptop', 'laptops',
    'tablet', 'tablets', 'audifono', 'audifonos', 'auricular', 'auriculares',
    'reloj', 'relojes', 'lentes', 'gafas', 'camara', 'camaras',
    'parlante', 'parlantes', 'altavoz', 'estuche', 'estuches',
    'funda', 'fundas', 'protector', 'protectores', 'cargador', 'cable', 'cables',
    'teclado', 'mouse', 'computadora', 'computador',
    # Belleza
    'perfume', 'perfumes', 'crema', 'cremas', 'locion', 'maquillaje', 'labial',
    # Electrodomésticos / hogar
    'licuadora', 'plancha', 'lampara', 'toalla', 'toallas',
    # Varios
    'accesorio', 'accesorios', 'herramienta', 'herramientas',
    'organizador', 'organizadores',
}


# ─────────────────────────────────────────────────────────────────────────────
def _norm(text: str) -> str:
    """Quita acentos y convierte a minúsculas para comparaciones."""
    nfkd = unicodedata.normalize('NFD', text)
    return ''.join(c for c in nfkd if not unicodedata.combining(c)).lower().strip()


# ─────────────────────────────────────────────────────────────────────────────
class ExcelInvoiceParser:
    """
    Parser de facturas en formato Excel.
    Trabaja directamente con el DataFrame (sin pasar por texto plano)
    para preservar la estructura tabular y extraer datos con precisión.
    """

    def parse(self, file_path: str) -> Optional[InvoiceData]:
        """
        Lee todas las hojas del Excel y retorna un InvoiceData consolidado.
        """
        try:
            xl = pd.ExcelFile(file_path)
        except Exception as e:
            logger.error(f"Error abriendo Excel '{Path(file_path).name}': {e}")
            return InvoiceData(
                source_file=file_path, extraction_ok=False,
                error_message=f"No se pudo abrir el archivo: {e}", items=[],
            )

        all_items: List[InvoiceItem] = []
        invoice_code = ""
        date = ""
        seller_name = ""

        for sheet_name in xl.sheet_names:
            try:
                df = xl.parse(sheet_name, header=None, dtype=str).fillna("")
                items, code, dt, seller = self._parse_sheet(df)
                all_items.extend(items)
                if not invoice_code and code:
                    invoice_code = code
                if not date and dt:
                    date = dt
                if not seller_name and seller:
                    seller_name = seller
            except Exception as e:
                logger.warning(f"Error en hoja '{sheet_name}': {e}")

        ok = bool(all_items)
        logger.info(
            f"excel_parser '{Path(file_path).name}': "
            f"code={invoice_code!r}, date={date!r}, "
            f"seller={seller_name!r}, items={len(all_items)}"
        )
        return InvoiceData(
            invoice_code=invoice_code,
            date=date,
            seller_name=seller_name,
            items=all_items,
            source_file=file_path,
            extraction_ok=ok,
            error_message="" if ok else "No se identificaron ítems en el Excel.",
        )

    # ─────────────────────────────────────────────────────────────────────────

    def _parse_sheet(
        self, df: pd.DataFrame
    ) -> Tuple[List[InvoiceItem], str, str, str]:
        header_row_idx, col_map = self._find_header_row(df)
        invoice_code, date, seller = self._extract_metadata(df, header_row_idx)
        items = self._extract_items(df, header_row_idx, col_map)
        return items, invoice_code, date, seller

    # ─────────────────────────────────────────────────────────────────────────
    # DETECCIÓN DE ENCABEZADO Y COLUMNAS
    # ─────────────────────────────────────────────────────────────────────────

    def _find_header_row(
        self, df: pd.DataFrame
    ) -> Tuple[int, Dict[str, int]]:
        """
        Busca la fila que contiene los encabezados de columna
        (Cantidad, Producto, Precio, etc.).
        Retorna (row_index, {role: col_index}).
        """
        for row_idx, row in df.iterrows():
            col_map: Dict[str, int] = {}
            for col_idx, cell in enumerate(row):
                key = _norm(str(cell))
                if key in _QTY_HEADERS and 'qty' not in col_map:
                    col_map['qty'] = col_idx
                elif key in _DESC_HEADERS and 'desc' not in col_map:
                    col_map['desc'] = col_idx
                elif key in _PRICE_HEADERS and 'price' not in col_map:
                    col_map['price'] = col_idx
                elif key in _TOTAL_HEADERS and 'total' not in col_map:
                    col_map['total'] = col_idx

            if 'desc' in col_map and ('price' in col_map or 'total' in col_map):
                # Si la columna qty contiene numeración de ítems (1,2,3...) en lugar
                # de cantidades reales, descartarla para que qty quede en 1.0
                if 'qty' in col_map and self._qty_col_is_item_numbers(
                    df, int(row_idx), col_map['qty']
                ):
                    del col_map['qty']
                return row_idx, col_map

        # Fallback: inferir por posición (número | texto | número)
        return self._infer_columns_by_structure(df)

    def _qty_col_is_item_numbers(
        self, df: pd.DataFrame, header_row_idx: int, qty_col: int
    ) -> bool:
        """
        Devuelve True si la columna `qty_col` contiene numeración secuencial de ítems
        (1, 2, 3, ...) en lugar de cantidades reales.
        Verifica hasta las primeras 10 filas de datos.
        """
        start = header_row_idx + 1
        values: List[float] = []
        for _, row in df.iloc[start:start + 10].iterrows():
            vals = [str(v).strip() for v in row]
            if qty_col < len(vals) and vals[qty_col]:
                f = self._to_float(vals[qty_col])
                if f is not None and f > 0:
                    values.append(f)
        if len(values) < 3:
            return False
        return all(values[i] == float(i + 1) for i in range(len(values)))

    def _infer_columns_by_structure(
        self, df: pd.DataFrame
    ) -> Tuple[int, Dict[str, int]]:
        """
        Fallback cuando no hay encabezados reconocibles:
        busca la primera fila de datos con patrón (número, texto, número)
        y asume que la fila anterior es el encabezado (o -1 si es la primera).
        """
        for row_idx, row in df.iterrows():
            vals = [str(v).strip() for v in row]
            if len(vals) < 2:
                continue
            first_num = self._to_float(vals[0]) is not None and vals[0].strip()
            mid_text  = not self._to_float(vals[1]) and len(vals[1]) > 2
            if first_num and mid_text:
                col_map = {'qty': 0, 'desc': 1}
                if len(vals) >= 3:
                    col_map['price'] = len(vals) - 1
                return row_idx - 1, col_map

        return -1, {'desc': 0}

    # ─────────────────────────────────────────────────────────────────────────
    # METADATA (número de factura, fecha, vendedor)
    # ─────────────────────────────────────────────────────────────────────────

    def _extract_metadata(
        self, df: pd.DataFrame, header_row_idx: int
    ) -> Tuple[str, str, str]:
        """
        Extrae código de factura, fecha y nombre de vendedor de las filas
        que aparecen ANTES del encabezado de la tabla de ítems.
        """
        invoice_code = ""
        date = ""
        seller_name = ""

        limit = header_row_idx if header_row_idx > 0 else min(10, len(df))
        for _, row in df.iloc[:limit].iterrows():
            cells = [str(v).strip() for v in row if str(v).strip()]
            line = " ".join(cells)

            if not invoice_code:
                m = re.search(
                    r'(?:invoice[\s_-]*number|order[\s_-]*(?:no|number)?|pedido|factura|n[°º#])'
                    r'[\s:#]*([A-Z0-9][\w\-]{1,20})',
                    line, re.IGNORECASE,
                )
                if m:
                    candidate = m.group(1).strip()
                    if not re.match(r'^\d{1,2}[/\-]\d{1,2}', candidate):
                        invoice_code = candidate
                elif re.match(r'^(\d{4,})$', line.strip()):
                    invoice_code = line.strip()

            if not date:
                m = re.search(
                    r'(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})'
                    r'|(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})',
                    line,
                )
                if m:
                    raw = (m.group(1) or m.group(2)).strip()
                    date = self._normalize_date(raw)

            # Seller name: solo desde la primera columna (col 0).
            # Los nombres de empresa en facturas Excel aparecen arriba a la izquierda.
            # Evita capturar nombres de clientes que están en la columna de producto.
            if not seller_name:
                first_cell = str(row.iloc[0]).strip() if len(row) > 0 else ""
                text_only = re.sub(r'[0-9\$\./\-\:\,\#\+]', '', first_cell).strip()
                text_only = re.sub(r'\s{2,}', ' ', text_only)
                skip = re.search(
                    r'\b(?:order|invoice|factura|fecha|date|number|numero|thank|you)\b',
                    text_only, re.IGNORECASE,
                )
                if len(text_only) > 5 and not skip:
                    seller_name = text_only.strip()

        return invoice_code, date, seller_name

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

    # ─────────────────────────────────────────────────────────────────────────
    # EXTRACCIÓN DE ÍTEMS
    # ─────────────────────────────────────────────────────────────────────────

    def _extract_items(
        self,
        df: pd.DataFrame,
        header_row_idx: int,
        col_map: Dict[str, int],
    ) -> List[InvoiceItem]:
        """
        Itera las filas después del encabezado y construye InvoiceItem por fila.
        """
        items: List[InvoiceItem] = []
        start = header_row_idx + 1 if header_row_idx >= 0 else 0

        for _, row in df.iloc[start:].iterrows():
            vals = [str(v).strip() for v in row]

            desc_col = col_map.get('desc', 1)
            desc_raw = vals[desc_col] if desc_col < len(vals) else ""
            if not desc_raw:
                continue

            # Parar en líneas de totales/pie
            if re.match(
                r'^\s*(?:sub[\s\-]*total|total|impuest|tax|igv|iva|descuento|discount|'
                r'shipping|envio|flete|thank|gracias)',
                desc_raw, re.IGNORECASE,
            ):
                break

            # Ignorar filas que parecen encabezados repetidos
            if _norm(desc_raw) in _DESC_HEADERS:
                continue

            qty = 1.0
            if 'qty' in col_map and col_map['qty'] < len(vals):
                qty = self._to_float(vals[col_map['qty']]) or 1.0
            if qty <= 0 or qty > 9999:
                qty = 1.0

            price: Optional[float] = None
            total: Optional[float] = None

            if 'price' in col_map and col_map['price'] < len(vals):
                price = self._to_float(vals[col_map['price']])
            if 'total' in col_map and col_map['total'] < len(vals):
                total = self._to_float(vals[col_map['total']])

            # Si ninguna columna tiene precio, buscar el último número numérico de la fila
            if price is None and total is None:
                for v in reversed(vals):
                    f = self._to_float(v)
                    if f and f > 0:
                        price = f
                        break

            if price is None and total is None:
                continue

            if total is None:
                total = round((price or 0.0) * qty, 2)
            if price is None:
                price = round(total / qty, 2) if qty else total

            if (total or 0) <= 0:
                continue

            brand, model, short_desc = self._extract_brand_model_excel(desc_raw)

            items.append(InvoiceItem(
                description_full  = desc_raw,
                description_short = short_desc,
                brand             = brand,
                model             = model,
                quantity          = qty,
                unit_price        = round(price or 0.0, 2),
                total_price       = round(total or 0.0, 2),
            ))

        return items

    # ─────────────────────────────────────────────────────────────────────────
    # EXTRACCIÓN DE MARCA / MODELO — optimizada para celdas Excel cortas
    # ─────────────────────────────────────────────────────────────────────────

    def _extract_brand_model_excel(
        self, product_text: str
    ) -> Tuple[str, str, str]:
        """
        Extrae (brand, model, description_short) de una celda de producto Excel.

        Lógica (específica para el formato Excel, NO afecta PDFs):
          1. Detectar modelo: código alfanumérico tipo "CK2656-001"
          2. Si la primera palabra es sustantivo de producto conocido:
               brand_candidates = palabras restantes que NO son color, talla ni stopword
               - Si hay candidates → brand = candidates, desc = texto original − brand
               - Si no hay candidates → brand = S/M, desc = texto original completo
          3. Si la primera palabra NO es sustantivo de producto:
               → desc = texto completo, brand = S/M
        """
        text = product_text.strip()
        words = text.split()
        if not words:
            return "S/M", "S/M", text.upper()

        # ── 1. Modelo: código alfanumérico mezclado ────────────────────────
        model = "S/M"
        model_match = re.search(
            r'\b([A-Z]{1,5}\d{3,}[A-Z0-9\-]*'
            r'|[A-Z0-9]{3,}-[A-Z0-9]{2,}'
            r'|[A-Z]{2,}\d{4,}[A-Z0-9]*'
            r'|[A-Z]\d{2,}[A-Z0-9]*)\b',
            text.upper(),
        )
        if model_match:
            model = model_match.group(1)

        first_norm = _norm(words[0])

        # ── 2. Primera palabra NO es tipo de producto → no extraer marca ──
        if first_norm not in _PRODUCT_NOUNS:
            return "S/M", model, text.upper()

        # ── 3. Identificar palabras de marca (desde words[1:]) ─────────────
        brand_word_indices: List[int] = []
        for idx in range(1, len(words)):
            w = words[idx]
            w_norm = _norm(w)
            is_color    = w_norm in _COLORS
            is_size     = w_norm in _SIZES or (len(w) == 1 and w_norm in _SIZE_SINGLE_LETTERS)
            is_stopword = w_norm in _STOPWORDS
            is_noun     = w_norm in _PRODUCT_NOUNS
            if not (is_color or is_size or is_stopword or is_noun):
                brand_word_indices.append(idx)

        if not brand_word_indices:
            # Sin marca identificable → descripción es el texto completo
            return "S/M", model, text.upper()

        brand_words = [words[i] for i in brand_word_indices]
        brand       = " ".join(brand_words).upper()

        # Descripción = palabras originales que NO son de marca
        brand_set  = set(brand_word_indices)
        desc_words = [w for i, w in enumerate(words) if i not in brand_set]
        short_desc = " ".join(desc_words).upper()

        return brand, model, short_desc

    # ─────────────────────────────────────────────────────────────────────────
    # HELPERS
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _to_float(text: str) -> Optional[float]:
        """Convierte texto a float limpiando símbolos de moneda."""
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
