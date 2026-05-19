"""
Parser de facturas basado en expresiones regulares y heurísticas.
No requiere API key ni conexión a internet.

Soporta DOS formatos de tabla que producen los distintos motores OCR:

  FORMATO A — línea completa por ítem (pdfplumber, texto seleccionable):
      Unidades Concepto Precio Total
      02 PARLANTE JBL $30.00 $60.00
      01 ESTUCHE PARA PARLANTE $25.00 $25.00

  FORMATO B — una celda por línea (easyocr, Tesseract en tablas sin bordes):
      Unidades
      Concepto
      Precio
      Total
      02
      PARLANTE JBL
      $30.00
      $60.00
      ...
"""

import re
import unicodedata
import logging
from typing import Dict, List, Optional, Tuple

from models.data_models import InvoiceData, InvoiceItem


def _strip_accents(text: str) -> str:
    """Elimina acentos: 'descripción' → 'descripcion'."""
    return ''.join(
        c for c in unicodedata.normalize('NFD', text)
        if not unicodedata.combining(c)
    )

logger = logging.getLogger(__name__)

# Meses en español e inglés → número de dos dígitos
_MONTH_NAMES: Dict[str, str] = {
    'enero': '01', 'febrero': '02', 'marzo': '03', 'abril': '04',
    'mayo': '05', 'junio': '06', 'julio': '07', 'agosto': '08',
    'septiembre': '09', 'setiembre': '09', 'octubre': '10',
    'noviembre': '11', 'diciembre': '12',
    'january': '01', 'february': '02', 'march': '03', 'april': '04',
    'may': '05', 'june': '06', 'july': '07', 'august': '08',
    'september': '09', 'october': '10', 'november': '11', 'december': '12',
}

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTES Y PATRONES
# ─────────────────────────────────────────────────────────────────────────────

# Patrones para número de factura
RE_INVOICE_CODE = [
    # Maneja "FACTURA N° X", "FACTU RA N' X" (OCR split), "invoice #X"
    # Solo espacio horizontal en el separador ([ \t]) para evitar cruzar saltos de línea
    # y capturar palabras como "Fecha" de la línea siguiente.
    r"(?:factu\s*ra|invoice|receipt|comprobante|order|orden)[ \t:#nNº°'\"]*[ \t]*([A-Z0-9][\w\-\.]{2,20})",
    r'\b([A-Z]{1,4}\d{3,4}[-\s]\d{4,9})\b',
    # N° X  /  N' X  (sin necesidad de palabra "factura" antes)
    r"[Nn][°º'\"]\s*:?\s*([A-Z0-9][\w\-\.]{2,15})",
    # "no." o "no " como palabra completa (evita capturar "mbre" de "Nombre")
    r"(?:\bno\b\.?\s+)([A-Z0-9][\w\-\.]{3,15})",
    r'(?:factura|invoice)[:\s]+(\d{5,})',
]

# Patrones para fecha
RE_DATE = [
    r'(?:fecha|date|emis)[:\s]+(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})',
    r'(?:fecha|date)[:\s]+(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})',
    r'\b(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{4})\b',
    r'\b(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})\b',
]

# Símbolo de moneda (NO incluir '.' para no corromper decimales)
RE_CURRENCY = re.compile(r'S/\.|[\$€£¥]')

# Número con decimales opcionales
RE_NUMBER = re.compile(r'\d[\d,\.]*')

# Número NO embebido dentro de códigos de producto (no captura "493" en "AMZ493BRN").
RE_ISOLATED_NUMBER = re.compile(r'(?<!\w)\d[\d,\.]*(?!\w)')

# Medidas de cantidad física: "100 mL", "1.5 kg" → no son qty ni precio
RE_MEASUREMENT = re.compile(
    r'\b\d+(?:[.,]\d+)?\s*(?:ml|cl|dl|l|g|kg|mg|oz|lb|lbs|libras?|onzas?|cm|mm|m|in|pulgadas?)\b',
    re.IGNORECASE,
)

# Líneas de cliente/cabecera — nunca son ítems de factura
RE_CLIENT_LINE = re.compile(
    r'^(?:nombre|numero|nro|n°|fecha|tel[ef]|fax|email|correo'
    r'|direcci|ciudad|pais|cp:|zip|ruc|dni|cedula|pasaporte'
    r'|informaci|banco|cuenta|cliente|bill\s*to|ship\s*to|sold\s*to)',
    re.IGNORECASE,
)

# Líneas de pie de página / totales — detienen el parsing de ítems
RE_FOOTER_LINE = re.compile(
    r'^\s*(?:sub\s*total|suma\s*total|total\s*:?\s*[\$S]?|impuest|tax|igv|iva|descuento'
    r'|discount|shipping|envio|flete|thank|gracias|terms|condicion|terminos'
    r'|lorem\s+ipsum|t[eé]rminos)',
    re.IGNORECASE,
)

# Palabras de encabezado de tabla (formato A — todas en una línea)
TABLE_HEADER_WORDS = {
    'qty', 'quantity', 'cant', 'cantidad', 'unidades', 'unidad', 'units', 'pcs',
    'desc', 'description', 'concepto', 'producto', 'articulo', 'article',
    'item', 'items', 'detalle', 'detail', 'descripcion',
    'precio', 'price', 'valor', 'value', 'costo', 'cost',
    'total', 'importe', 'amount',
}

# Mapeo de palabra de encabezado → rol semántico de la columna
# Usado para el FORMATO B (una celda por línea)
COLUMN_ROLE_MAP: Dict[str, str] = {
    # Cantidad / unidades
    'qty': 'qty',       'quantity': 'qty',
    'cant': 'qty',      'cantidad': 'qty',
    'unidades': 'qty',  'unidad': 'qty',
    'units': 'qty',     'pcs': 'qty',
    'pza': 'qty',       'pzas': 'qty',
    # Descripción del producto
    'desc': 'desc',         'description': 'desc',
    'concepto': 'desc',     'producto': 'desc',
    'articulo': 'desc',     'article': 'desc',
    'item': 'desc',         'items': 'desc',
    'detalle': 'desc',      'detail': 'desc',
    'descripcion': 'desc',
    # Precio unitario
    'precio': 'uprice',     'price': 'uprice',
    'valor': 'uprice',      'value': 'uprice',
    'costo': 'uprice',      'cost': 'uprice',
    # Total de la fila
    'total': 'total',       'importe': 'total',
    'amount': 'total',
}

# Palabras genéricas que nunca son marcas
_BRAND_STOP_WORDS = {
    'para', 'con', 'sin', 'de', 'del', 'la', 'el', 'los', 'las',
    'un', 'una', 'and', 'for', 'with', 'the', 'a', 'an', 'por',
    'negro', 'blanco', 'rojo', 'azul', 'verde', 'gris', 'rosa',
    'grande', 'pequeno', 'mediano', 'nuevo', 'usado',
    'mano', 'mesa', 'mujer', 'hombre', 'dama', 'nino', 'unisex',
    'set', 'kit', 'pack', 'paquete', 'juego', 'combo',
    # Palabras que describen productos/formas pero no son marcas
    'rosquillas', 'donas', 'bagels', 'cucharas', 'tapas', 'tazas',
    'bolsas', 'puntas', 'tuberia', 'decoracion', 'suministros',
    'postres', 'postre', 'soporte', 'juego', 'piezas', 'unidades',
    'colores', 'color', 'tamano', 'estilo', 'tipo', 'modelo',
    'largo', 'corto', 'ancho', 'alto', 'redondo', 'cuadrado',
}

# Sustantivos que identifican tipos de producto (nunca son marcas)
_PRODUCT_NOUNS = {
    # Accesorios / moda
    'bolso', 'bolsa', 'mochila', 'billetera', 'cartera', 'bandolera',
    'zapato', 'zapatilla', 'sandalia', 'bota', 'tenis', 'calzado',
    'camisa', 'camiseta', 'pantalon', 'vestido', 'falda', 'abrigo', 'polo',
    'gorra', 'sombrero', 'bufanda', 'guante', 'cinturon', 'corbata',
    # Tecnología / electrónica
    'celular', 'telefono', 'laptop', 'tablet', 'audifono', 'auricular',
    'reloj', 'lentes', 'gafas', 'camara', 'impresora', 'monitor',
    'parlante', 'altavoz', 'estuche', 'funda', 'cargador', 'cable',
    'teclado', 'mouse', 'router', 'televisor', 'television',
    # Electrodomésticos / cocina
    'licuadora', 'batidora', 'aspiradora', 'cafetera', 'tostadora',
    'microondas', 'refrigerador', 'lavadora', 'secadora', 'plancha',
    'olla', 'sarten', 'cuchillo', 'tenedor', 'cuchara', 'vaso', 'taza',
    # Hogar / muebles
    'soporte', 'lampara', 'silla', 'mesa', 'organizador', 'canasta',
    # Belleza / cuidado
    'perfume', 'crema', 'locion', 'shampoo', 'acondicionador', 'serum',
    # Juguetes / libros
    'juguete', 'peluche', 'figura', 'libro', 'cuaderno',
    # Accesorios varios
    'accesorio', 'accesorios', 'herramienta', 'kit', 'set', 'pack',
}


# ─────────────────────────────────────────────────────────────────────────────
class TextInvoiceParser:
    """
    Extrae datos estructurados de una factura a partir de texto plano.
    Maneja automáticamente texto en línea completa (pdfplumber)
    y texto de OCR donde cada celda está en su propia línea (easyocr).
    """

    # ─────────────────────────────────────────────────────────────────────────
    def parse(self, text: str, source_file: str = "") -> InvoiceData:
        """
        Punto de entrada principal.
        Extrae invoice_code, date, seller_name e items del texto plano.
        """
        # Limpiar artefactos OCR comunes antes de procesar
        text = re.sub(r'\|', ' ', text)                    # pipes → espacio
        text = re.sub(r'[ \t]{2,}', ' ', text)            # espacios múltiples
        lines = [l.strip() for l in text.splitlines() if l.strip()]

        # ── Detección temprana de formatos de marketplace ─────────────────
        marketplace = self._try_ebay_order(text, lines)
        if marketplace:
            marketplace.source_file = source_file
            logger.info(
                f"text_parser '{source_file}': eBay order detected, "
                f"code={marketplace.invoice_code!r}, items={len(marketplace.items)}"
            )
            return marketplace

        invoice_code = self._find_invoice_code(text)
        date         = self._find_date(text)
        seller       = self._find_seller(lines)
        items        = self._find_items(lines)

        ok = bool(items and any(i.total_price > 0 for i in items))
        if not ok:
            items = [InvoiceItem(
                description_full  = "Item no identificado — revise el documento",
                description_short = "Producto",
                brand="S/M", model="S/M",
                quantity=1.0, unit_price=0.0, total_price=0.0,
            )]

        logger.info(
            f"text_parser '{source_file}': "
            f"code={invoice_code!r}, date={date!r}, "
            f"seller={seller!r}, items={len(items)}"
        )
        return InvoiceData(
            invoice_code  = invoice_code,
            date          = date,
            seller_name   = seller,
            items         = items,
            source_file   = source_file,
            extraction_ok = ok,
            error_message = "" if ok else "No se identificaron ítems con valores en el documento.",
        )

    # ─────────────────────────────────────────────────────────────────────────
    # MARKETPLACE: eBay
    # ─────────────────────────────────────────────────────────────────────────

    def _try_ebay_order(
        self, text: str, lines: List[str]
    ) -> Optional['InvoiceData']:
        """
        Detecta órdenes de eBay (confirmaciones en español con 'de pedido:')
        y las parsea con lógica dedicada.

        Señales de eBay:
          - "de pedido: XX-XXXXX-XXXXX"  (número de orden en formato eBay)
          - Línea de ítem: "QTY  Desc - SKU - Cond Year (ITEM_ID)  Servicio  $PRICE"

        Extrae:
          seller_name  = 'EBAY'
          invoice_code = número de pedido (ej: "27-14339-87441")
          date         = fecha en español ("14 de marzo de 2026")
          model        = ID del artículo eBay, ej: "157723254467"
          brand        = primera marca reconocida en la descripción principal
          description  = parte antes del primer " - " (ej: "Mochila Oakley Kitchen Sink")
        """
        # Señal eBay: número de pedido con formato XX-XXXXX-XXXXX
        if not re.search(r'de\s+pedido\s*:', text, re.IGNORECASE):
            return None
        if not re.search(r'\d{2}-\d{4,6}-\d{4,6}', text):
            return None

        # Código de pedido
        m_code = re.search(r'de\s+pedido\s*:\s*([\d\-]{7,30})', text, re.IGNORECASE)
        invoice_code = m_code.group(1).strip() if m_code else ''

        # Fecha en español: "14 de marzo de 2026"
        date = ''
        m_date = re.search(
            r'(\d{1,2})\s+de\s+([a-záéíóúñ]{3,12})\s+de\s+(\d{4})',
            text, re.IGNORECASE,
        )
        if m_date:
            mon = _MONTH_NAMES.get(m_date.group(2).lower())
            if mon:
                date = f"{m_date.group(1).zfill(2)}/{mon}/{m_date.group(3)}"
        if not date:
            date = self._find_date(text)

        # Ítems: "QTY  Desc - SKU - Cond Year (ITEM_ID)  Servicio  $PRICE"
        items = []
        for line in lines:
            m_item = re.match(
                r'^(\d{1,3})\s+(.+?)\s+\((\d{7,15})\)\s+.+?\$\s*([\d\.,]+)\s*$',
                line.strip(),
            )
            if not m_item:
                continue
            qty = float(m_item.group(1))
            raw = m_item.group(2).strip()
            ebay_id = m_item.group(3)
            try:
                price = float(m_item.group(4).replace(',', ''))
            except ValueError:
                continue
            if price <= 0:
                continue

            # Descripción limpia: solo la parte antes del primer " - "
            main_desc = re.split(r'\s+-\s+', raw)[0].strip()
            brand, _, short_desc = self._extract_brand_model(main_desc)

            items.append(InvoiceItem(
                description_full  = main_desc,
                description_short = short_desc,
                brand             = brand,
                model             = ebay_id,
                quantity          = qty,
                unit_price        = round(price, 2),
                total_price       = round(price * qty, 2),
            ))

        if not items:
            return None

        return InvoiceData(
            invoice_code  = invoice_code,
            date          = date,
            seller_name   = 'EBAY',
            items         = items,
            source_file   = '',
            extraction_ok = True,
            error_message = '',
        )

    # ─────────────────────────────────────────────────────────────────────────
    # EXTRACCIÓN DE CAMPOS DE CABECERA
    # ─────────────────────────────────────────────────────────────────────────

    def _find_invoice_code(self, text: str) -> str:
        for pattern in RE_INVOICE_CODE:
            m = re.search(pattern, text, re.IGNORECASE)
            if m:
                val = m.group(1).strip().rstrip('.')
                if not re.match(r'^\d{2}[/\-]\d{2}', val):
                    return val
        return ""

    def _find_date(self, text: str) -> str:
        for pattern in RE_DATE:
            m = re.search(pattern, text, re.IGNORECASE)
            if m:
                return self._normalize_date(m.group(1))
        return ""

    def _normalize_date(self, raw: str) -> str:
        parts = re.split(r'[/\-\.]', raw)
        if len(parts) != 3:
            return raw
        a, b, c = parts[0].strip(), parts[1].strip(), parts[2].strip()
        if len(a) == 4:
            return f"{c.zfill(2)}/{b.zfill(2)}/{a}"
        year = c if len(c) == 4 else f"20{c}"
        return f"{a.zfill(2)}/{b.zfill(2)}/{year}"

    def _find_seller(self, lines: List[str]) -> str:
        # (1) Buscar marcador [HEADER] inyectado por el extractor PDF cuando el
        #     nombre de la empresa está en una imagen/logo y no en texto seleccionable
        header_company = ''
        for line in lines[:4]:
            m = re.match(r'\[HEADER\]:\s*(.+)', line)
            if m:
                header_company = m.group(1).strip()
                break

        # (2) Buscar en el texto de pdfplumber (más fiable cuando existe)
        for line in lines[:15]:
            if re.match(r'\[HEADER\]:', line):
                continue
            # Llegamos al cuerpo del documento — dejar de buscar
            if re.search(
                r'(?:fecha|date|descripci|cantidad|precio|total|informaci)[:\s]?',
                line, re.IGNORECASE
            ):
                break
            # Línea que contiene "invoice/factura" — intentar extraer nombre antes del keyword
            if re.search(r'(?:factu\s*ra|invoice|receipt|recibo|comprobante)', line, re.IGNORECASE):
                pre = re.split(r'(?:factu\s*ra|invoice|receipt|recibo|comprobante)', line,
                               flags=re.IGNORECASE)[0].strip()
                if pre and len(pre) > 2 and not re.match(r'^\d', pre):
                    return pre
                continue
            # Patrón de número de factura "N° 01234" / "N' 01234"
            if re.search(r"[Nn][°º'\"]\s*\d", line):
                continue
            if re.match(r'^\d', line):
                continue
            # Número de teléfono: "(316) 212-3456", "+51 999 999 999"
            if re.match(r'^\(?\+?[\d][\d\s\-\(\)\.]{6,}$', line.strip()):
                continue
            if re.search(r'@|www\.|http|calle|av\.|\.com', line, re.IGNORECASE):
                continue
            # Separadores visuales o marcadores de página (ej: "---Pagina 1---", "=====")
            if re.match(r'^[\-=_\*\.~]{2,}', line):
                continue
            if re.search(r'p[aá]gin[ao]?\s*\d|page\s+\d', line, re.IGNORECASE):
                continue
            if len(line) > 3:
                return line   # (2) Encontrado en texto — prioridad sobre OCR

        # (3) Fallback: usar nombre del logo OCR si el texto no lo tenía
        return header_company

    # ─────────────────────────────────────────────────────────────────────────
    # DETECCIÓN Y PARSING DE LA TABLA DE ÍTEMS
    # ─────────────────────────────────────────────────────────────────────────

    def _find_items(self, lines: List[str]) -> List[InvoiceItem]:
        """
        Intenta extraer ítems probando los formatos de tabla en orden:
          1. Formato B (multi-línea por celda) — producido por easyocr / OCR de tablas
          2. Formato A (una línea por fila)    — texto seleccionable, OCR bueno
          3. Fallback  (escaneo libre)          — sin tabla clara
        """
        # ── Intento 1: tabla multi-línea (easyocr split cells) ───────────
        result = self._detect_and_parse_multiline(lines)
        if result:
            return result

        # ── Intento 2: tabla de línea completa ───────────────────────────
        header_idx = self._find_single_line_header(lines)
        if header_idx is not None:
            items = self._parse_after_single_line_header(lines, header_idx)
            if items:
                return items

        # ── Intento 3: fallback — escaneo libre ──────────────────────────
        return self._scan_for_items(lines)

    # ── FORMATO B: multi-línea ────────────────────────────────────────────

    def _detect_and_parse_multiline(
        self, lines: List[str]
    ) -> Optional[List[InvoiceItem]]:
        """
        Detecta si la tabla está en formato multi-línea (una celda por línea).

        El encabezado se ve así (cada palabra en su propia línea):
            Unidades
            Concepto
            Precio
            Total

        Requisitos para confirmar que es multi-línea:
          - Al menos 2 líneas consecutivas, cada una con UN SOLO término de encabezado
          - El conjunto debe incluir un rol 'desc' O 'qty'
        """
        i = 0
        while i < len(lines):
            # Intentar empezar secuencia de encabezados en línea i
            col_roles: List[str] = []   # roles en orden: [role_col0, role_col1, ...]
            j = i
            while j < len(lines):
                words = re.findall(r'\w+', lines[j].lower())
                if len(words) == 1:
                    word_norm = _strip_accents(words[0])   # "descripción" → "descripcion"
                    if word_norm in COLUMN_ROLE_MAP:
                        col_roles.append(COLUMN_ROLE_MAP[word_norm])
                        j += 1
                        continue
                break  # línea no es un encabezado de columna

            # Validar: ≥2 columnas y al menos un 'desc' o 'qty'
            if len(col_roles) >= 2 and ('desc' in col_roles or 'qty' in col_roles):
                # j es la primera línea de datos
                items = self._parse_multiline_items(lines, j, col_roles)
                if not items:
                    # La cantidad puede estar ausente en el OCR; intentar pares desc+precio
                    items = self._parse_desc_price_pairs(lines, j)
                if items:
                    logger.debug(
                        f"Tabla multi-línea detectada: {len(col_roles)} columnas "
                        f"({col_roles}), {len(items)} ítems"
                    )
                    return items
                # Si no encontró ítems, seguir buscando

            i += 1

        return None

    def _parse_multiline_items(
        self,
        lines: List[str],
        start_idx: int,
        col_roles: List[str],
    ) -> List[InvoiceItem]:
        """
        Lee la tabla multi-línea agrupando líneas en bloques del tamaño
        del número de columnas detectadas.

        Ejemplo con 4 columnas [qty, desc, uprice, total]:
          línea 0 → qty     = "02"
          línea 1 → desc    = "PARLANTE JBL"
          línea 2 → uprice  = "$30.00"
          línea 3 → total   = "$60.00"
        """
        num_cols = len(col_roles)
        items: List[InvoiceItem] = []
        i = start_idx

        while i < len(lines):
            # Tomar el siguiente bloque de num_cols líneas
            group = lines[i: i + num_cols]
            if len(group) < num_cols:
                break

            # Parar si la DESCRIPCIÓN del bloque es una línea de pie/total
            # (solo comprobar la columna desc para evitar falsos positivos con "TOTAL" en otras columnas)
            check_idx = col_roles.index('desc') if 'desc' in col_roles else 0
            if RE_FOOTER_LINE.match(group[check_idx]):
                break

            # Verificar que el bloque parece datos de ítem válido:
            # La primera línea de rol 'qty' debe ser un número pequeño
            # La primera línea de rol 'desc' debe ser texto no vacío
            qty_idx  = col_roles.index('qty')  if 'qty'  in col_roles else -1
            desc_idx = col_roles.index('desc') if 'desc' in col_roles else -1

            qty_ok  = (qty_idx == -1) or bool(re.match(r'^\d{1,4}$', group[qty_idx].strip()))
            desc_ok = (desc_idx == -1) or bool(group[desc_idx].strip())

            if not (qty_ok and desc_ok):
                # Este bloque no parece un ítem; avanzar 1 línea
                i += 1
                continue

            item = self._build_item_from_group(group, col_roles)
            if item:
                items.append(item)
                i += num_cols   # saltar el bloque completo
            else:
                i += 1

        return items

    def _build_item_from_group(
        self, group: List[str], col_roles: List[str]
    ) -> Optional[InvoiceItem]:
        """
        Construye un InvoiceItem a partir de un bloque de celdas.
        group[i] es el valor de la columna col_roles[i].
        """
        values: Dict[str, str] = {}
        for idx, role in enumerate(col_roles):
            if idx < len(group):
                values[role] = group[idx].strip()

        desc = values.get('desc', '')
        if not desc:
            return None

        # Cantidad
        qty = self._clean_number(values.get('qty', '1'))
        if qty is None or qty <= 0 or qty > 9999:
            qty = 1.0

        # Precio unitario y total
        uprice = self._clean_price(values.get('uprice', ''))
        total  = self._clean_price(values.get('total',  ''))

        # Calcular el que falte
        if total is None and uprice is not None:
            total = round(uprice * qty, 2)
        elif uprice is None and total is not None:
            uprice = round(total / qty, 2) if qty else total
        elif total is None and uprice is None:
            return None   # Sin precio no se puede crear el ítem

        # Descripción
        brand, model, short_desc = self._extract_brand_model(desc)

        return InvoiceItem(
            description_full  = desc,
            description_short = short_desc,
            brand             = brand,
            model             = model,
            quantity          = qty,
            unit_price        = round(uprice, 2),
            total_price       = round(total, 2),
        )

    def _is_price_line(self, line: str) -> Optional[float]:
        """
        Retorna el precio si la línea es PRINCIPALMENTE un valor numérico
        (puede tener símbolo de moneda), o None si contiene texto descriptivo.

        "199.90"              → 199.90
        "$30.00"              → 30.0
        "Celular Galaxy 128"  → None  (tiene letras, no es solo un precio)
        """
        clean = RE_CURRENCY.sub('', line).strip()
        if re.match(r'^[\d\s\.,]+$', clean) and clean.replace(' ', ''):
            return self._clean_price(line)
        return None

    def _parse_desc_price_pairs(
        self, lines: List[str], start_idx: int
    ) -> List[InvoiceItem]:
        """
        Fallback para facturas donde el OCR no capturó la columna de cantidad.
        Busca pares (línea de descripción, línea de precio) consecutivos.
        Asume qty = 1 cuando no hay dato de cantidad.
        """
        items: List[InvoiceItem] = []
        i = start_idx
        while i < len(lines):
            line = lines[i]
            if RE_FOOTER_LINE.match(line):
                break
            # Saltar encabezados de columna
            words = re.findall(r'\w+', line.lower())
            is_header = len(words) == 1 and _strip_accents(words[0]) in COLUMN_ROLE_MAP
            if is_header or len(line) <= 2:
                i += 1
                continue
            # Saltar líneas que SON un precio (no una descripción)
            if self._is_price_line(line) is not None:
                i += 1
                continue
            # La línea debe tener contenido textual real para ser descripción
            text_chars = len(re.sub(r'[\d\s\.,]', '', line))
            if text_chars < 2:
                i += 1
                continue
            # Buscar precio en las siguientes 1-3 líneas
            for j in range(i + 1, min(i + 4, len(lines))):
                if RE_FOOTER_LINE.match(lines[j]):
                    break
                price = self._is_price_line(lines[j])
                if price and price > 0:
                    # Detectar patrón uprice + total en líneas consecutivas
                    # Ej: línea j="65.00", línea j+1="130.00" → qty=2
                    qty        = 1.0
                    unit_price = price
                    total_val  = price
                    skip_to    = j + 1

                    if j + 1 < len(lines) and not RE_FOOTER_LINE.match(lines[j + 1]):
                        next_price = self._is_price_line(lines[j + 1])
                        if next_price and next_price > price:
                            ratio         = next_price / price
                            rounded_ratio = round(ratio)
                            if rounded_ratio > 1 and abs(ratio - rounded_ratio) <= 0.05:
                                qty        = float(rounded_ratio)
                                unit_price = price
                                total_val  = next_price
                                skip_to    = j + 2

                    brand, model, short_desc = self._extract_brand_model(line)
                    items.append(InvoiceItem(
                        description_full  = line,
                        description_short = short_desc,
                        brand             = brand,
                        model             = model,
                        quantity          = qty,
                        unit_price        = round(unit_price, 2),
                        total_price       = round(total_val, 2),
                    ))
                    i = skip_to
                    break
            else:
                i += 1
        return items

    # ── FORMATO A: línea completa ─────────────────────────────────────────

    def _find_single_line_header(self, lines: List[str]) -> Optional[int]:
        """
        Encuentra la línea que contiene el encabezado de la tabla (todo en una línea).
        Una línea es encabezado si:
          - tiene ≥2 palabras clave de TABLE_HEADER_WORDS, O
          - está en MAYÚSCULAS, sin números, y ≥1 palabra es prefijo de una keyword
            (OCR corta palabras: "DESCRIPCIO" en vez de "DESCRIPCION")
        """
        for i, line in enumerate(lines):
            words_norm = [_strip_accents(w) for w in re.findall(r'\w+', line.lower())]
            words_in_line = set(words_norm)
            matches = len(words_in_line & TABLE_HEADER_WORDS)
            if matches >= 2:
                return i
            # Fallback: línea en mayúsculas sin números con ≥1 palabra que sea
            # prefijo (≥5 chars) de alguna palabra clave
            if (line.replace(' ', '').isupper()
                    and not RE_ISOLATED_NUMBER.search(line)):
                for w in words_norm:
                    if len(w) >= 5 and any(hw.startswith(w) and len(hw) > len(w) for hw in TABLE_HEADER_WORDS):
                        return i
        return None

    def _parse_after_single_line_header(
        self, lines: List[str], header_idx: int
    ) -> List[InvoiceItem]:
        """
        Extrae ítems de las líneas que siguen al encabezado de tabla (formato A).

        Maneja dos sub-formatos:
          • Ítem completo en una línea: "Licuadora Ninja AMZ493BRN 2 $50.00 $100.00"
          • Descripción separada de precios (pdfplumber ordena por coordenada Y,
            por lo que líneas de descripción multi-celda aparecen antes Y después
            de la fila de precios):
                "Accesorios para batidora de mano"  ← texto antes del precio
                "1 $80.00 $80.00"                   ← fila de precios
                "Kitchenaid"                         ← continuación de descripción
        """
        data_lines = lines[header_idx + 1:]
        items: List[InvoiceItem] = []
        pending_desc = ""
        i = 0
        n = len(data_lines)

        def _is_footer(ln: str) -> bool:
            if RE_FOOTER_LINE.match(ln):
                return True
            return bool(re.search(
                r'sub[\s\-]*total|total\s+a\s+pagar|informaci.{1,3}n\s+de\s+pago',
                ln, re.IGNORECASE,
            ))

        while i < n:
            line = data_lines[i]

            if _is_footer(line):
                break

            # ── Fila de precios: ≥2 números aislados, texto mínimo ──────────
            if self._is_price_row(line):
                if pending_desc:
                    item = self._build_item_from_desc_price_row(pending_desc, line)
                    i += 1   # avanzar siempre, independientemente de si item es None
                    if item:
                        # Consumir líneas de continuación después de la fila de precios
                        # (e.g. "Kitchenaid" que pdfplumber coloca tras el precio)
                        while i < n:
                            nxt = data_lines[i]
                            if _is_footer(nxt):
                                break
                            nxt_is_text = (
                                not self._is_price_row(nxt)
                                and self._parse_single_line_item(nxt) is None
                            )
                            nxt_next_is_price = (
                                i + 1 < n and self._is_price_row(data_lines[i + 1])
                            )
                            if nxt_is_text and not nxt_next_is_price:
                                item = InvoiceItem(
                                    description_full  = item.description_full + " " + nxt,
                                    description_short = item.description_short,
                                    brand             = item.brand,
                                    model             = item.model,
                                    quantity          = item.quantity,
                                    unit_price        = item.unit_price,
                                    total_price       = item.total_price,
                                )
                                i += 1
                            else:
                                break
                        items.append(self._finalize_item(item))
                else:
                    i += 1   # fila de precios sin descripción pendiente — ignorar
                pending_desc = ""
                continue

            # ── Línea completa: texto + números en la misma línea ───────────
            item = self._parse_single_line_item(line)
            if item:
                # Si hay una descripción pendiente más larga, usarla como descripción real
                # (el texto OCR antes de la fila de precios es más fiable que el ruido en la misma fila)
                if pending_desc and len(pending_desc) > len(item.description_full) * 1.5:
                    brand, model, short_desc = self._extract_brand_model(pending_desc)
                    item = InvoiceItem(
                        description_full  = pending_desc,
                        description_short = short_desc,
                        brand             = brand,
                        model             = model,
                        quantity          = item.quantity,
                        unit_price        = item.unit_price,
                        total_price       = item.total_price,
                    )
                    pending_desc = ""
                i += 1
                # Consumir continuaciones de texto puro (sin números)
                while i < n:
                    nxt = data_lines[i]
                    if _is_footer(nxt):
                        break
                    nxt_is_text = (
                        not self._is_price_row(nxt)
                        and self._parse_single_line_item(nxt) is None
                    )
                    nxt_next_is_price = (
                        i + 1 < n and self._is_price_row(data_lines[i + 1])
                    )
                    if nxt_is_text and not nxt_next_is_price:
                        item = InvoiceItem(
                            description_full  = item.description_full + " " + nxt,
                            description_short = item.description_short,
                            brand             = item.brand,
                            model             = item.model,
                            quantity          = item.quantity,
                            unit_price        = item.unit_price,
                            total_price       = item.total_price,
                        )
                        i += 1
                    else:
                        break
                items.append(self._finalize_item(item))
                pending_desc = ""
                continue

            # ── Texto puro — acumular como descripción pendiente ─────────────
            pending_desc = (pending_desc + " " + line).strip() if pending_desc else line
            i += 1

        return items

    def _is_price_row(self, line: str) -> bool:
        """
        True si la línea es principalmente datos de precio (qty + precio + total).
        La línea puede tener símbolo de moneda pero muy poco texto.

        "1 $80.00 $80.00"            → True
        "Licuadora Ninja AMZ 2 $50"  → False  (tiene texto largo)
        "Kitchenaid"                 → False  (sin números suficientes)
        """
        clean = RE_CURRENCY.sub('', line)
        nums = RE_ISOLATED_NUMBER.findall(clean)
        if len(nums) < 2:
            return False
        # Quitar los números aislados y ver cuánto texto queda
        text_left = RE_ISOLATED_NUMBER.sub('', clean)
        text_left = re.sub(r'[^\w]', '', text_left)
        return len(text_left) < 4

    def _build_item_from_desc_price_row(
        self, desc: str, price_line: str
    ) -> Optional[InvoiceItem]:
        """
        Construye un InvoiceItem combinando una línea de descripción pura
        y una línea de precios separada.
        """
        clean = RE_CURRENCY.sub('', price_line)
        clean = RE_MEASUREMENT.sub(' ', clean)
        nums_raw = RE_ISOLATED_NUMBER.findall(clean)
        if len(nums_raw) < 2:
            return None
        nums = [self._str_to_float(n) for n in nums_raw]
        nums = [n for n in nums if n is not None]
        if not nums:
            return None

        # Detectar orden "PRECIO QTY TOTAL": primer número > nums[-2] y nums[-2] es entero pequeño
        first_has_decimal = ('.' in nums_raw[0] or ',' in nums_raw[0])
        mid = nums[-2] if len(nums) >= 3 else None
        if (first_has_decimal and mid is not None
                and mid == int(mid) and 1 <= mid <= 999
                and nums[0] > mid):
            qty        = float(int(mid))
            unit_price = nums[0]
            total      = nums[-1]
        else:
            qty = nums[0]
            if qty <= 0 or qty > 9999:
                qty = 1.0
            total      = nums[-1]
            unit_price = nums[-2] if len(nums) >= 3 else (round(total / qty, 2) if qty else total)

        if total <= 0:
            return None

        brand, model, short_desc = self._extract_brand_model(desc)
        return InvoiceItem(
            description_full  = desc,
            description_short = short_desc,
            brand             = brand,
            model             = model,
            quantity          = qty,
            unit_price        = round(unit_price, 2),
            total_price       = round(total, 2),
        )

    def _parse_single_line_item(self, line: str) -> Optional[InvoiceItem]:
        """
        Parsea una línea completa de ítem: [qty] [descripción] [precio] [total]
        Retorna None si la línea no parece un ítem.
        """
        if RE_FOOTER_LINE.match(line):
            return None
        # Saltar líneas de datos del cliente/cabecera
        if RE_CLIENT_LINE.match(line):
            return None

        clean = RE_CURRENCY.sub('', line)
        # Quitar medidas físicas antes de extraer números (e.g. "100 mL" no es qty)
        clean = RE_MEASUREMENT.sub(' ', clean)
        # Quitar IDs de producto entre paréntesis (ej: Amazon "(157723254467)")
        # Son números de ≥5 dígitos encerrados en paréntesis — nunca son precios ni cantidades
        clean = re.sub(r'\(\d{5,}\)', '', clean)
        nums_raw = RE_ISOLATED_NUMBER.findall(clean)

        # ── Caso: ítem con un solo precio, qty=1 implícito ───────────────
        # Ej: "ESTUCHE PARA PARLANTE $25.00"
        # Solo aplicar si el número está AL FINAL de la línea (es precio, no descripción)
        if len(nums_raw) == 1:
            num = self._str_to_float(nums_raw[0])
            if num and num > 0:
                # Descartar números que parecen códigos de documento (muchos dígitos, sin decimal)
                if re.search(r'factur|invoice|n[°º\']|receipt|orden|order', line, re.IGNORECASE):
                    return None
                # Verificar que el número está cerca del final de la línea
                clean_nc = RE_CURRENCY.sub('', line)
                pos = clean_nc.rfind(nums_raw[0])
                after_num = clean_nc[pos + len(nums_raw[0]):].strip()
                if len(re.sub(r'\W', '', after_num)) > 3:
                    return None   # hay texto significativo después → es descripción, no precio
                desc = RE_CURRENCY.sub('', line)
                desc = RE_MEASUREMENT.sub(' ', desc)
                desc = RE_ISOLATED_NUMBER.sub('', desc)
                desc = re.sub(r'\s{2,}', ' ', desc).strip()
                if len(re.sub(r'\W', '', desc)) >= 3:
                    brand, model, short_desc = self._extract_brand_model(desc)
                    return InvoiceItem(
                        description_full=desc, description_short=short_desc,
                        brand=brand, model=model,
                        quantity=1.0, unit_price=num, total_price=num,
                    )
            return None

        if len(nums_raw) < 2:
            return None

        nums = [self._str_to_float(n) for n in nums_raw]
        nums = [n for n in nums if n is not None]
        if not nums:
            return None

        # ── Detectar orden de columnas ────────────────────────────────────
        first_has_decimal = ('.' in nums_raw[0] or ',' in nums_raw[0])
        if first_has_decimal:
            # Primer número es precio, no cantidad
            # Detectar formato "PRECIO QTY TOTAL": nums[-2] es entero pequeño
            mid = nums[-2] if len(nums) >= 3 else None
            if (mid is not None
                    and mid == int(mid) and 1 <= mid <= 999
                    and nums[0] > mid):
                # Orden: precio unitario · qty · total
                qty        = float(int(mid))
                unit_price = nums[0]
                total      = nums[-1]
            else:
                # Formato "PRECIO TOTAL" sin qty explícita → qty=1
                qty        = 1.0
                total      = nums[-1]
                unit_price = nums[-2] if len(nums) >= 2 else total
        else:
            # Orden normal: QTY · PRECIO · TOTAL
            qty = nums[0]
            if qty <= 0 or qty > 9999:
                return None
            total      = nums[-1]
            unit_price = nums[-2] if len(nums) >= 3 else (round(total / qty, 2) if qty else total)

        if total <= 0:
            return None

        # Sanity: unit_price no puede ser mayor que el total (indicaría número espurio
        # como un año "2025" o un código numérico captado como precio)
        if unit_price > total and qty > 0:
            unit_price = round(total / qty, 2)

        # Descripción: quitar números aislados, medidas, IDs en paréntesis
        desc = RE_CURRENCY.sub('', line)
        desc = RE_MEASUREMENT.sub(' ', desc)
        desc = re.sub(r'\(\d{5,}\)', '', desc)   # IDs de producto en paréntesis
        desc = RE_ISOLATED_NUMBER.sub('', desc)
        desc = re.sub(r'\(\s*\)', '', desc)       # paréntesis vacíos residuales
        desc = re.sub(r'\s{2,}', ' ', desc).strip()

        if not desc or len(desc) < 2:
            return None
        if re.match(r'^(?:tel|fax|email|correo|www|calle|av\.|cp:)', desc, re.IGNORECASE):
            return None

        brand, model, short_desc = self._extract_brand_model(desc)
        return InvoiceItem(
            description_full  = desc,
            description_short = short_desc,
            brand             = brand,
            model             = model,
            quantity          = qty,
            unit_price        = round(unit_price, 2),
            total_price       = round(total, 2),
        )

    # ── FALLBACK ──────────────────────────────────────────────────────────

    def _scan_for_items(self, lines: List[str]) -> List[InvoiceItem]:
        """
        Escaneo libre: intenta encontrar ítems en todo el texto sin cabecera.
        Último recurso cuando no hay estructura de tabla clara.
        """
        items = []
        for line in lines:
            if RE_FOOTER_LINE.match(line):
                continue
            if RE_CLIENT_LINE.match(line):
                continue
            item = self._parse_single_line_item(line)
            if item:
                items.append(item)
        return items

    # ─────────────────────────────────────────────────────────────────────────
    # FINALIZACIÓN DE ÍTEM (re-evalúa brand/model/desc tras acumular continuaciones)
    # ─────────────────────────────────────────────────────────────────────────

    def _finalize_item(self, item: "InvoiceItem") -> "InvoiceItem":
        """Re-ejecuta _extract_brand_model sobre description_full completo."""
        brand, model, short_desc = self._extract_brand_model(item.description_full)
        return InvoiceItem(
            description_full  = item.description_full,
            description_short = short_desc,
            brand             = brand  if brand  != "S/M" else item.brand,
            model             = model  if model  != "S/M" else item.model,
            quantity          = item.quantity,
            unit_price        = item.unit_price,
            total_price       = item.total_price,
        )

    # ─────────────────────────────────────────────────────────────────────────
    # EXTRACCIÓN DE MARCA, MODELO Y DESCRIPCIÓN BREVE
    # ─────────────────────────────────────────────────────────────────────────

    def _extract_brand_model(self, description: str) -> Tuple[str, str, str]:
        """
        Extrae marca, modelo y descripción breve de la descripción de un producto.

        Heurísticas (en orden de prioridad):
          0. Marca en paréntesis: "(VENUS)", "(NIKE)" → marca explícita, máxima prioridad
          1. Modelo: código alfanumérico (ej: "NE8074PK", "CK2656-001")
          2. Marca: separador " - "/" | ", sigla final en MAYÚSCULAS, o heurísticas de posición
          3. Desc.: texto restante tras quitar marca y modelo
        """
        desc  = description.strip()
        words = desc.split()

        # ── 1. Modelo ─────────────────────────────────────────────────────
        model_match = re.search(
            r'\b([A-Z]{1,5}\d{3,}[A-Z0-9\-]*'    # NE8074PK, JBL-456
            r'|[A-Z0-9]{3,}-[A-Z0-9]{2,}'         # CK2656-001
            r'|[A-Z]{2,}\d{4,}[A-Z0-9]*'          # MQDY3LL
            r'|\d{4,}[A-Z]{2,}[A-Z0-9]*'          # 8097YWCTCC6
            r'|[A-Z]\d{2,}[A-Z0-9]*)\b',          # A16, S24
            desc,
        )
        model = model_match.group(1) if model_match else "S/M"

        # ── 0. Marca en paréntesis (máxima prioridad) ─────────────────────
        # Detecta "(VENUS)", "(NIKE)", "(VENU S)" → normaliza espacios internos
        paren_match = re.search(r'\(([A-Z]{2,}(?:\s+[A-Z]+)*)\)', desc)
        if paren_match:
            brand = re.sub(r'\s+', '', paren_match.group(1))   # "VENU S" → "VENUS"
            # Descripción: quitar el bloque entre paréntesis y el modelo
            short_work = desc.replace(paren_match.group(0), '')
            if model != "S/M":
                short_work = short_work.replace(model, '')
            short_work = re.sub(r'\s{2,}', ' ', short_work).strip().strip('-–|,;/').strip()
            return brand, model, short_work

        # ── 2. Marca (heurísticas cuando no hay paréntesis) ───────────────
        brand    = "S/M"
        sep_part = None

        # 2a. Separador explícito " - " o " | "
        sep_match = re.match(r'^(.+?)\s+[-–|]\s+(.+)$', desc)
        if sep_match:
            candidate_words = sep_match.group(1).strip().split()
            # Saltar primera palabra si es un descriptor de producto ("SET", "KIT",
            # "Mochila", etc.) — esa palabra no forma parte de la marca
            start = 0
            if candidate_words and (
                candidate_words[0].lower() in _BRAND_STOP_WORDS
                or candidate_words[0].lower() in _PRODUCT_NOUNS
            ):
                start = 1
            brand    = " ".join(candidate_words[start:start + 2])
            sep_part = sep_match.group(2).strip()

        # 2b. Última palabra corta EN MAYÚSCULAS = sigla de marca
        elif len(words) >= 2:
            last = words[-1]
            if (re.match(r'^[A-Z]{2,6}$', last) and
                    last.lower() not in _BRAND_STOP_WORDS and
                    last not in {'SKU', 'REF', 'COD', 'NRO', 'NUM', 'PARA'}):
                brand = last

        # 2c. Primera palabra + el resto contiene sustantivo de producto
        if brand == "S/M" and len(words) >= 2:
            first      = words[0]
            rest_lower = {w.lower() for w in words[1:]}
            first_is_noun = first.lower() in _PRODUCT_NOUNS
            rest_has_noun = bool(rest_lower & _PRODUCT_NOUNS)
            if rest_has_noun and not first_is_noun:
                brand = first

        # 2d. Primera palabra es sustantivo → la segunda puede ser la marca
        #     Ej: "Licuadora Ninja AMZ493BRN" → first="Licuadora" (noun), brand="Ninja"
        if brand == "S/M" and len(words) >= 2 and words[0].lower() in _PRODUCT_NOUNS:
            second = words[1]
            if (second[0].isupper()
                    and second.lower() not in _BRAND_STOP_WORDS
                    and second.lower() not in _PRODUCT_NOUNS
                    and not re.match(r'^\d', second)
                    and not re.match(r'^[A-Z0-9]{2,}-', second)):
                brand = second

        # 2e. Última palabra en TitleCase = posible marca appended al final
        #     Ej: "Accesorios para batidora de mano Kitchenaid" → brand="Kitchenaid"
        #     Solo si el resto de la descripción contiene un sustantivo de producto
        if brand == "S/M" and len(words) >= 3:
            last = words[-1].rstrip('.,;:')
            rest_words = words[:-1]
            rest_has_noun = any(w.lower() in _PRODUCT_NOUNS for w in rest_words)
            if (len(last) >= 4
                    and last[0].isupper() and not last.isupper()
                    and not re.search(r'\d', last)
                    and last.lower() not in _BRAND_STOP_WORDS
                    and last.lower() not in _PRODUCT_NOUNS
                    and rest_has_noun):
                brand = last

        if brand and brand.lower() == desc.lower():
            brand = "S/M"

        # ── 3. Descripción: texto limpio sin marca ni modelo ──────────────
        if sep_part:
            short_work = sep_part
        else:
            short_work = desc
            if brand != "S/M":
                short_work = re.sub(re.escape(brand), '', short_work, 1, re.IGNORECASE)
        if model != "S/M":
            short_work = re.sub(re.escape(model), '', short_work, 1)
        # Quitar también el bloque de paréntesis si quedó vacío: "()" → ""
        short_work = re.sub(r'\(\s*\)', '', short_work)
        short_work = re.sub(r'[-–|,;/]', ' ', short_work)
        short_work = re.sub(r'\s{2,}', ' ', short_work).strip()

        # Usar el texto limpio completo como descripción corta
        short_desc = short_work if short_work else (words[0] if words else desc[:30])

        return brand, model, short_desc

    # ─────────────────────────────────────────────────────────────────────────
    # HELPERS NUMÉRICOS
    # ─────────────────────────────────────────────────────────────────────────

    def _clean_price(self, text: str) -> Optional[float]:
        """
        Extrae el primer número válido de un texto de precio (ej: "$30.00" → 30.0).
        Retorna None si no hay número.
        """
        if not text:
            return None
        clean = RE_CURRENCY.sub('', text).strip()
        nums = RE_NUMBER.findall(clean)
        if not nums:
            return None
        return self._str_to_float(nums[-1])   # tomar el último número del campo

    def _clean_number(self, text: str) -> Optional[float]:
        """Convierte texto a float limpiando moneda y formato."""
        if not text:
            return None
        clean = RE_CURRENCY.sub('', text).strip()
        nums = RE_NUMBER.findall(clean)
        if not nums:
            return None
        return self._str_to_float(nums[0])

    @staticmethod
    def _str_to_float(s: str) -> Optional[float]:
        """
        Convierte string numérico a float manejando formatos:
          "1,234.56" → 1234.56
          "1.234,56" → 1234.56
          "30.00"    → 30.0
          "30"       → 30.0
        """
        s = s.strip()
        try:
            if s.count(',') == 1 and s.count('.') == 0:
                s = s.replace(',', '.')          # "30,00" → "30.00"
            elif s.count(',') >= 1 and s.count('.') >= 1:
                if s.rindex(',') > s.rindex('.'):  # "1.234,56"
                    s = s.replace('.', '').replace(',', '.')
                else:                               # "1,234.56"
                    s = s.replace(',', '')
            return float(s)
        except ValueError:
            return None
