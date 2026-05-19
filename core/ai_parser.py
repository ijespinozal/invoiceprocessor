"""
Módulo de parsing inteligente de facturas usando la API de Claude (Anthropic).
Responsable de:
  1. Recibir texto extraído o bytes de imagen de una factura.
  2. Enviar a Claude con prompt caching para reducir costos en procesamiento masivo.
  3. Parsear el JSON retornado y construir un objeto InvoiceData.
  4. Proveer un fallback basado en regex cuando no hay API key disponible.
"""

import base64
import json
import logging
import re
from pathlib import Path
from typing import Optional

from models.data_models import InvoiceData, InvoiceItem

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# PROMPT DEL SISTEMA (se cachea con prompt caching de Anthropic)
# ─────────────────────────────────────────────────────────────────────────────
SYSTEM_PROMPT = """Eres un experto en análisis y extracción de datos de facturas comerciales internacionales.
Tu tarea es extraer información estructurada de facturas, recibos u órdenes de compra en CUALQUIER idioma.

DEBES extraer los siguientes campos:

1. invoice_code: Código o número de factura (ej: "F001-0000123", "INV-2024-001", "#ORDER-45678")
2. date: Fecha de la factura en formato dd/MM/yyyy
3. seller_name: Nombre completo de la tienda, empresa o proveedor que emitió la factura (quien VENDE)
4. items: Lista de todos los productos/servicios de la factura, cada uno con:
   - description_full: Descripción completa exactamente como aparece en el documento
   - description_short: Descripción breve y entendible del tipo de producto (1-3 palabras en español)
     Ejemplos: "Bandolera", "Laptop", "Zapatilla deportiva", "Reloj", "Camiseta", "Perfume"
     REGLA: Extrae solo el TIPO de objeto, sin marca, sin código, sin adjetivos de color/tamaño
   - brand: Solo la MARCA del producto (ej: "Calvin Klein", "Nike", "Apple")
     Si no hay marca identificable → usa exactamente "S/M"
   - model: Solo el CÓDIGO o MODELO del producto (ej: "8097YWCTCC6", "Air Max 270", "iPhone 15 Pro")
     Si no hay código/modelo → usa exactamente "S/M"
   - quantity: Cantidad numérica de unidades (decimal)
   - unit_price: Precio por unidad (número decimal sin símbolo de moneda)
   - total_price: Precio total del ítem = quantity × unit_price (número decimal)

EJEMPLOS de extracción de descripción:
  - "Calvin Klein Lucy - Bandolera cruzada con triple compartimiento para mujer 8097YWCTCC6"
    → description_short: "Bandolera", brand: "Calvin Klein", model: "8097YWCTCC6"
  - "Nike Air Max 270 Running Shoes Black/White Size 10 CK2656-001"
    → description_short: "Zapatilla", brand: "Nike", model: "CK2656-001"
  - "Apple AirPods Pro (2nd Generation) with MagSafe Case MQDY3LL/A"
    → description_short: "Audífonos inalámbricos", brand: "Apple", model: "MQDY3LL/A"

REGLAS IMPORTANTES:
  - Todos los precios son números decimales puros (sin $, S/., USD, etc.)
  - Si un campo no existe en el documento, usa null (excepto brand/model que usan "S/M")
  - NO inventes ni estimes valores; usa solo lo que está en el documento
  - Si hay descuentos o impuestos, usa el precio FINAL del ítem para total_price
  - Responde ÚNICAMENTE con JSON válido, sin texto previo ni posterior, sin bloques markdown

FORMATO DE RESPUESTA (JSON puro):
{
  "invoice_code": "string o null",
  "date": "dd/MM/yyyy o null",
  "seller_name": "string o null",
  "items": [
    {
      "description_full": "string",
      "description_short": "string",
      "brand": "string",
      "model": "string",
      "quantity": number,
      "unit_price": number,
      "total_price": number
    }
  ]
}"""


class InvoiceAIParser:
    """
    Parser inteligente de facturas usando Claude API.
    Soporta texto plano e imágenes con prompt caching para optimizar costos.
    """

    def __init__(self, api_key: str):
        """
        Inicializa el parser con una API key de Anthropic.

        Args:
            api_key: API key de Anthropic (https://console.anthropic.com/)
        """
        try:
            import anthropic
            self.client = anthropic.Anthropic(api_key=api_key)
            self._available = True
        except ImportError:
            logger.error("anthropic SDK no instalado. Ejecuta: pip install anthropic")
            self._available = False
        except Exception as e:
            logger.error(f"Error al inicializar cliente Anthropic: {e}")
            self._available = False

    # ─────────────────────────────────────────────────────────────────────────
    def parse_from_text(self, text: str, source_file: str = "") -> Optional[InvoiceData]:
        """
        Envía texto extraído de una factura a Claude para análisis.
        Usa prompt caching (cache_control ephemeral) para el system prompt.

        Args:
            text: Texto plano extraído del documento
            source_file: Nombre del archivo origen (para trazabilidad)

        Returns:
            InvoiceData con los datos extraídos, o None si falla
        """
        if not self._available:
            logger.warning("Claude API no disponible. Usando fallback regex.")
            return self._regex_fallback(text, source_file)

        if not text.strip():
            logger.warning(f"Texto vacío para '{source_file}'")
            return None

        try:
            import anthropic

            response = self.client.messages.create(
                model="claude-opus-4-6",
                max_tokens=2048,
                # El system prompt se cachea: se reutiliza entre llamadas consecutivas
                system=[
                    {
                        "type": "text",
                        "text": SYSTEM_PROMPT,
                        "cache_control": {"type": "ephemeral"},
                    }
                ],
                messages=[
                    {
                        "role": "user",
                        "content": (
                            f"Extrae los datos de esta factura y responde solo con JSON:\n\n"
                            f"{text[:8000]}"  # Limitar texto para no exceder contexto
                        ),
                    }
                ],
            )

            raw_json = response.content[0].text.strip()
            return self._parse_json_response(raw_json, source_file)

        except Exception as e:
            logger.error(f"Error en Claude API para '{source_file}': {e}")
            return self._regex_fallback(text, source_file)

    # ─────────────────────────────────────────────────────────────────────────
    def parse_from_image(self, image_path: str) -> Optional[InvoiceData]:
        """
        Envía una imagen directamente a Claude Vision para análisis.
        Ideal para imágenes de facturas y PDFs escaneados.

        Args:
            image_path: Ruta al archivo de imagen

        Returns:
            InvoiceData con los datos extraídos, o None si falla
        """
        if not self._available:
            logger.warning("Claude API no disponible. No se puede procesar imagen sin API.")
            return None

        try:
            import anthropic

            path = Path(image_path)
            with open(path, "rb") as f:
                img_data = base64.standard_b64encode(f.read()).decode("utf-8")

            # Determinar media type según extensión
            media_type = self._get_media_type(path.suffix.lower())

            response = self.client.messages.create(
                model="claude-opus-4-6",
                max_tokens=2048,
                system=[
                    {
                        "type": "text",
                        "text": SYSTEM_PROMPT,
                        "cache_control": {"type": "ephemeral"},
                    }
                ],
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {
                                "type": "image",
                                "source": {
                                    "type": "base64",
                                    "media_type": media_type,
                                    "data": img_data,
                                },
                            },
                            {
                                "type": "text",
                                "text": "Extrae los datos de esta factura y responde solo con JSON:",
                            },
                        ],
                    }
                ],
            )

            raw_json = response.content[0].text.strip()
            return self._parse_json_response(raw_json, image_path)

        except Exception as e:
            logger.error(f"Error en Claude Vision para '{image_path}': {e}")
            return None

    # ─────────────────────────────────────────────────────────────────────────
    def parse_from_pdf(self, pdf_path: str) -> Optional[InvoiceData]:
        """
        Envía un PDF directamente a Claude usando el soporte nativo de documentos PDF.
        Este método funciona tanto para PDFs con texto como para PDFs escaneados
        (imágenes), sin necesidad de poppler ni conversión previa.

        Args:
            pdf_path: Ruta al archivo PDF

        Returns:
            InvoiceData con los datos extraídos, o None si falla
        """
        if not self._available:
            logger.warning("Claude API no disponible. No se puede procesar PDF sin API.")
            return None

        try:
            with open(pdf_path, "rb") as f:
                pdf_data = base64.standard_b64encode(f.read()).decode("utf-8")

            response = self.client.messages.create(
                model="claude-opus-4-6",
                max_tokens=2048,
                system=[
                    {
                        "type": "text",
                        "text": SYSTEM_PROMPT,
                        "cache_control": {"type": "ephemeral"},
                    }
                ],
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {
                                # Claude soporta PDFs nativamente como tipo "document"
                                "type": "document",
                                "source": {
                                    "type": "base64",
                                    "media_type": "application/pdf",
                                    "data": pdf_data,
                                },
                            },
                            {
                                "type": "text",
                                "text": "Extrae los datos de esta factura y responde solo con JSON:",
                            },
                        ],
                    }
                ],
            )

            raw_json = response.content[0].text.strip()
            return self._parse_json_response(raw_json, pdf_path)

        except Exception as e:
            logger.error(f"Error en Claude PDF para '{pdf_path}': {e}")
            return None

    # ─────────────────────────────────────────────────────────────────────────
    # MÉTODOS INTERNOS
    # ─────────────────────────────────────────────────────────────────────────

    def _parse_json_response(self, raw_json: str, source_file: str) -> Optional[InvoiceData]:
        """
        Parsea la respuesta JSON de Claude y construye un InvoiceData.
        Intenta limpiar el JSON si Claude devuelve texto extra (raro pero posible).
        """
        # Extraer JSON si hay texto rodeándolo (por si acaso)
        json_match = re.search(r'\{[\s\S]*\}', raw_json)
        if json_match:
            raw_json = json_match.group(0)

        try:
            data = json.loads(raw_json)
        except json.JSONDecodeError as e:
            logger.error(f"JSON inválido en respuesta de Claude: {e}\nRespuesta: {raw_json[:200]}")
            return None

        # Construir lista de ítems
        items = []
        for item_raw in data.get("items", []):
            item = InvoiceItem(
                description_full=str(item_raw.get("description_full") or ""),
                description_short=str(item_raw.get("description_short") or ""),
                brand=str(item_raw.get("brand") or "S/M") or "S/M",
                model=str(item_raw.get("model") or "S/M") or "S/M",
                quantity=self._to_float(item_raw.get("quantity"), default=1.0),
                unit_price=self._to_float(item_raw.get("unit_price"), default=0.0),
                total_price=self._to_float(item_raw.get("total_price"), default=0.0),
            )
            # Calcular total si no viene explícito o es 0
            if item.total_price == 0.0 and item.unit_price > 0:
                item.total_price = round(item.unit_price * item.quantity, 2)
            items.append(item)

        return InvoiceData(
            invoice_code=str(data.get("invoice_code") or ""),
            date=str(data.get("date") or ""),
            seller_name=str(data.get("seller_name") or ""),
            items=items,
            source_file=source_file,
            extraction_ok=True,
        )

    def _regex_fallback(self, text: str, source_file: str) -> Optional[InvoiceData]:
        """
        Extracción básica mediante regex cuando Claude API no está disponible.
        Solo extrae datos simples; la calidad es menor que con IA.
        """
        logger.info(f"Usando extracción regex para '{source_file}'")

        invoice_code = ""
        date = ""

        # Buscar número de factura (patrones comunes)
        patterns_code = [
            r'(?:factura|invoice|receipt|orden|order)[:\s#]*([A-Z0-9\-]+)',
            r'(?:N[°º]|No\.?)[:\s]*([A-Z0-9\-]+)',
            r'([A-Z]\d{3}-\d{4,8})',
        ]
        for pat in patterns_code:
            m = re.search(pat, text, re.IGNORECASE)
            if m:
                invoice_code = m.group(1).strip()
                break

        # Buscar fecha (formatos comunes)
        patterns_date = [
            r'(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})',
            r'(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})',
        ]
        for pat in patterns_date:
            m = re.search(pat, text)
            if m:
                groups = m.groups()
                if len(groups[0]) == 4:  # YYYY-MM-DD
                    date = f"{groups[2]}/{groups[1]}/{groups[0]}"
                else:
                    date = f"{groups[0]}/{groups[1]}/{groups[2]}"
                break

        # Sin ítems disponibles en fallback regex (requiere IA para parseo de ítems)
        invoice = InvoiceData(
            invoice_code=invoice_code,
            date=date,
            seller_name="",
            items=[InvoiceItem(
                description_full="Producto no identificado (sin API de IA)",
                description_short="Producto",
                brand="S/M",
                model="S/M",
                quantity=1.0,
                unit_price=0.0,
                total_price=0.0,
            )],
            source_file=source_file,
            extraction_ok=False,
            error_message="Extracción parcial: API de IA no disponible.",
        )
        return invoice

    @staticmethod
    def _to_float(value, default: float = 0.0) -> float:
        """Convierte un valor a float de forma segura."""
        if value is None:
            return default
        try:
            return float(str(value).replace(",", ""))
        except (ValueError, TypeError):
            return default

    @staticmethod
    def _get_media_type(ext: str) -> str:
        """Mapea extensión de archivo a MIME type para la API de visión."""
        return {
            ".jpg":  "image/jpeg",
            ".jpeg": "image/jpeg",
            ".png":  "image/png",
            ".gif":  "image/gif",
            ".webp": "image/webp",
            ".bmp":  "image/bmp",
            ".tiff": "image/tiff",
            ".tif":  "image/tiff",
        }.get(ext, "image/jpeg")
