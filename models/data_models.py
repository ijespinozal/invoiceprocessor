"""
Modelos de datos (dataclasses) usados en toda la aplicación.
Define las estructuras para facturas, ítems y filas del manifiesto.
"""

from dataclasses import dataclass, field
from typing import List, Optional


# ─────────────────────────────────────────────────────────────────────────────
# MODELO: Ítem / Producto de una factura
# ─────────────────────────────────────────────────────────────────────────────
@dataclass
class InvoiceItem:
    """Representa un producto o línea de ítem dentro de una factura."""

    # Descripción completa tal como aparece en el documento
    description_full: str = ""

    # Descripción breve y entendible (ej: "Bandolera", "Laptop", "Zapatilla")
    description_short: str = ""

    # Marca del producto (ej: "Calvin Klein"). "S/M" si no se identifica.
    brand: str = "S/M"

    # Código / modelo / SKU del producto (ej: "8097YWCTCC6"). "S/M" si no se identifica.
    model: str = "S/M"

    # Cantidad de unidades
    quantity: float = 1.0

    # Precio unitario en la moneda de la factura
    unit_price: float = 0.0

    # Precio total del ítem (quantity × unit_price)
    total_price: float = 0.0


# ─────────────────────────────────────────────────────────────────────────────
# MODELO: Factura completa
# ─────────────────────────────────────────────────────────────────────────────
@dataclass
class InvoiceData:
    """Representa una factura con todos sus datos de cabecera e ítems."""

    # Código o número de factura (ej: "F001-0000123")
    invoice_code: str = ""

    # Fecha de la factura en formato dd/MM/yyyy
    date: str = ""

    # Nombre de la tienda / proveedor / vendedor que emitió la factura
    seller_name: str = ""

    # Lista de productos/ítems de la factura
    items: List[InvoiceItem] = field(default_factory=list)

    # Ruta del archivo origen del que se extrajo esta factura
    source_file: str = ""

    # Flag que indica si la extracción fue exitosa
    extraction_ok: bool = True

    # Mensaje de error en caso de fallo de extracción
    error_message: str = ""

    @property
    def num_items(self) -> int:
        """Número de ítems en la factura."""
        return len(self.items)


# ─────────────────────────────────────────────────────────────────────────────
# MODELO: Fila del archivo MANIFIESTO
# ─────────────────────────────────────────────────────────────────────────────
@dataclass
class ManifiestoRow:
    """Representa una fila del archivo Excel MANIFIESTO."""

    usuario: str = ""
    guia_hija: str = ""         # Identificador principal, ej: "MAND129"
    bultos: float = 0.0
    peso: float = 0.0
    flete: float = 0.0
    consignatario: str = ""     # Nombre del destinatario, ej: "ANA PEREZ"
    tipo_documento: str = ""    # Tipo doc del consignatario (DNI, RUC, etc.)
    dni: str = ""               # Número de documento del consignatario
    descripcion: str = ""

    # Índice de la fila original en el Excel (base 0)
    row_index: int = 0


# ─────────────────────────────────────────────────────────────────────────────
# MODELO: Resultado de matching entre factura y fila del MANIFIESTO
# ─────────────────────────────────────────────────────────────────────────────
@dataclass
class MatchedInvoice:
    """
    Agrupa una fila del MANIFIESTO con sus facturas asociadas.
    Una GuiaHija puede tener una o más facturas.
    """

    # Fila del manifiesto a la que pertenecen las facturas
    manifiesto_row: ManifiestoRow = field(default_factory=ManifiestoRow)

    # Lista de facturas asociadas a esta GuiaHija
    invoices: List[InvoiceData] = field(default_factory=list)

    # Archivos que se intentaron cargar pero fallaron el matching
    unmatched_files: List[str] = field(default_factory=list)

    @property
    def total_items(self) -> int:
        """Total de ítems sumando todas las facturas de esta GuiaHija."""
        return sum(inv.num_items for inv in self.invoices)

    @property
    def flete_per_item(self) -> float:
        """
        Flete distribuido por ítem.
        Se divide el flete del MANIFIESTO entre el TOTAL de ítems de TODAS las facturas.
        Regla: flete_manifiesto / total_items_todas_las_facturas
        """
        if self.total_items == 0:
            return 0.0
        return self.manifiesto_row.flete / self.total_items

    @property
    def peso_per_item(self) -> float:
        """
        Peso distribuido por ítem.
        Se divide el peso del MANIFIESTO entre el TOTAL de ítems de TODAS las facturas.
        Regla: peso_manifiesto / total_items_todas_las_facturas
        """
        if self.total_items == 0:
            return 0.0
        return self.manifiesto_row.peso / self.total_items
