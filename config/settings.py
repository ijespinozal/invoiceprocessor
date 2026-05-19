"""
Configuración global de la aplicación.
Contiene constantes, nombres de columnas y parámetros centrales.
Modificar aquí para ajustar el comportamiento global del sistema.
"""

# ─────────────────────────────────────────────────────────────────────────────
# COLUMNAS ESPERADAS EN EL EXCEL MANIFIESTO (entrada del punto 1)
# Estos son los nombres exactos de columnas que debe tener el archivo MANIFIESTO
# ─────────────────────────────────────────────────────────────────────────────
MANIFIESTO_COL_USUARIO       = "Usuario"
MANIFIESTO_COL_GUIA_HIJA     = "GuiaHija"
MANIFIESTO_COL_BULTOS        = "Bultos"
MANIFIESTO_COL_PESO          = "Peso"
MANIFIESTO_COL_FLETE         = "Flete"
MANIFIESTO_COL_CONSIGNATARIO = "Consignatario"
MANIFIESTO_COL_TIPO_DOC      = "TipoDocumento"
MANIFIESTO_COL_DNI           = "DNI"
MANIFIESTO_COL_DESCRIPCION   = "Descripción"

# Lista de columnas requeridas para validación del MANIFIESTO
MANIFIESTO_REQUIRED_COLUMNS = [
    MANIFIESTO_COL_GUIA_HIJA,
    MANIFIESTO_COL_BULTOS,
    MANIFIESTO_COL_PESO,
    MANIFIESTO_COL_FLETE,
    MANIFIESTO_COL_CONSIGNATARIO,
    MANIFIESTO_COL_TIPO_DOC,
    MANIFIESTO_COL_DNI,
]

# ─────────────────────────────────────────────────────────────────────────────
# COLUMNAS DEL EXCEL DE SALIDA (punto 5)
# El ORDEN de esta lista define el orden de columnas en el reporte final.
# NO cambiar el orden sin actualizar también los índices de fórmulas abajo.
# ─────────────────────────────────────────────────────────────────────────────
OUTPUT_COLUMNS = [
    "GUIA HIJA",                        # A  (1)
    "FECHA EMISION",                    # B  (2)
    "CATEGORIA",                        # C  (3)  ← fórmula =IF(AI+AJ<=200,"02","03")
    "RUC TRANSPORTISTA",                # D  (4)
    "RUC DTEER",                        # E  (5)
    "TIPO FACTURA",                     # F  (6)
    "FACTURA",                          # G  (7)
    "FECHA FACTURA",                    # H  (8)
    "RIESGO IMPORTADOR",                # I  (9)
    "INDICADOR DIVER. GUIAS",           # J  (10)
    "INDICADOR ENV FRONTERA",           # K  (11)
    "INDICADOR RECONOCIMIENTO FISICO",  # L  (12)
    "VIGENCIA DE MERCADERIA",           # M  (13)
    "TIPO DOCUMENTO CONSIGNATARIO",     # N  (14)
    "NRO DOCUMENTO CONSIGNATARIO",      # O  (15)
    "NOMBRE COMPLETO CONSIGNATARIO",    # P  (16)
    "DIRECCION CONSIGNATARIO",          # Q  (17)
    "CIUDAD CONSIGNATARIO",             # R  (18)
    "PAIS CONSIGNATARIO",               # S  (19)
    "TELEFONO",                         # T  (20)
    "CORREO",                           # U  (21)
    "TIPO DOCUMENTO EMBARCADOR",        # V  (22)
    "NRO DOCUMENTO EMBARCADOR",         # W  (23)
    "NOMBRE COMPLETO EMBARCADOR",       # X  (24)
    "TIPO DOCUMENTO REMITENTE",         # Y  (25)
    "NRO DOCUMENTO REMITENTE",          # Z  (26)
    "NOMBRE COMPLETO REMITENTE",        # AA (27)
    "DIRECCION REMITENTE",              # AB (28)
    "CIUDAD REMITENTE",                 # AC (29)
    "PAIS REMITENTE",                   # AD (30)
    "ITEM",                             # AE (31)
    "PARTIDA ARANCELARIA",              # AF (32)  ← fórmula =IF(AI+AJ<=200,9809000020,9809000030)
    "TNAN",                             # AG (33)
    "PAIS ORIGEN",                      # AH (34)
    "VALOR FOB",                        # AI (35)  ← usado en fórmulas de CATEGORIA y PARTIDA
    "AJUSTE",                           # AJ (36)  ← usado en fórmulas de CATEGORIA y PARTIDA
    "MONEDA FLETE",                     # AK (37)
    "FLETE",                            # AL (38)
    "SEGURO",                           # AM (39)
    "PESO BRUTO",                       # AN (40)
    "CANT BULTOS",                      # AO (41)
    "UNIDAD FISICA",                    # AP (42)
    "TIPO UNIDAD COMERCIAL",            # AQ (43)
    "UNIDAD COMERCIAL",                 # AR (44)
    "DESCRIPCION MERCANCIA",            # AS (45)
    "DESCRIPCION COMERCIAL",            # AT (46)
    "MARCA",                            # AU (47)
    "MODELO",                           # AV (48)
    "ESTADO",                           # AW (49)
    "MERCANCIA RESTRINGIDA",            # AX (50)
    "CATEGORIA RIESGO",                 # AY (51)
    "CONTENIDO",                        # AZ (52)
    "TIPO DE SEGURO",                   # BA (53)
    "REFERENCIA",                       # BB (54)
]

# Índices (base 1) de las columnas clave — usados para construir fórmulas Excel
COL_IDX_VALOR_FOB = OUTPUT_COLUMNS.index("VALOR FOB") + 1    # 35  → AI
COL_IDX_AJUSTE    = OUTPUT_COLUMNS.index("AJUSTE")   + 1    # 36  → AJ
COL_IDX_CATEGORIA = OUTPUT_COLUMNS.index("CATEGORIA") + 1   # 3   → C
COL_IDX_PARTIDA   = OUTPUT_COLUMNS.index("PARTIDA ARANCELARIA") + 1  # 32 → AF

# ─────────────────────────────────────────────────────────────────────────────
# VALORES FIJOS DEL EXCEL DE SALIDA
# Columnas que siempre llevan el mismo valor sin importar la factura
# ─────────────────────────────────────────────────────────────────────────────
FIXED_VALUES = {
    "RIESGO IMPORTADOR":      1,
    "DIRECCION CONSIGNATARIO": "LIMA",
    "CIUDAD CONSIGNATARIO":   "LIMA",
    "PAIS CONSIGNATARIO":     "PE",
    "TIPO UNIDAD COMERCIAL":  "U",
}

# ─────────────────────────────────────────────────────────────────────────────
# EXTENSIONES DE ARCHIVO SOPORTADAS POR TIPO
# ─────────────────────────────────────────────────────────────────────────────
SUPPORTED_EXT_PDF   = {".pdf"}
SUPPORTED_EXT_EXCEL = {".xlsx", ".xls"}
SUPPORTED_EXT_IMAGE = {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".webp"}
SUPPORTED_EXT_WORD  = {".docx", ".doc"}

ALL_SUPPORTED_EXTENSIONS = (
    SUPPORTED_EXT_PDF | SUPPORTED_EXT_EXCEL |
    SUPPORTED_EXT_IMAGE | SUPPORTED_EXT_WORD
)

# Tupla de extensiones para el diálogo de archivos de tkinter
FILETYPES_DIALOG = [
    ("Todos los archivos soportados",
     "*.pdf *.xlsx *.xls *.jpg *.jpeg *.png *.bmp *.tiff *.tif *.webp *.docx *.doc"),
    ("PDF",              "*.pdf"),
    ("Excel",            "*.xlsx *.xls"),
    ("Imágenes",         "*.jpg *.jpeg *.png *.bmp *.tiff *.tif *.webp"),
    ("Word",             "*.docx *.doc"),
]

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN DE LA IA (Anthropic Claude)
# ─────────────────────────────────────────────────────────────────────────────
AI_MODEL      = "claude-opus-4-6"   # Modelo más capaz para análisis de documentos
AI_MAX_TOKENS = 2048                 # Tokens máximos de respuesta

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN DE LA INTERFAZ GRÁFICA
# ─────────────────────────────────────────────────────────────────────────────
APP_TITLE   = "Procesador de Manifiestos y Facturas"
APP_VERSION = "1.0.0"
APP_WIDTH   = 1150
APP_HEIGHT  = 780

# Colores de la paleta UI
COLOR_PRIMARY    = "#2563EB"   # Azul principal (botones)
COLOR_SUCCESS    = "#16A34A"   # Verde (éxito / cargado)
COLOR_WARNING    = "#D97706"   # Naranja (advertencia)
COLOR_ERROR      = "#DC2626"   # Rojo (error)
COLOR_BG         = "#F8FAFC"   # Fondo general
COLOR_CARD       = "#FFFFFF"   # Fondo de tarjetas/paneles
COLOR_BORDER     = "#E2E8F0"   # Bordes
COLOR_TEXT       = "#1E293B"   # Texto principal
COLOR_TEXT_LIGHT = "#64748B"   # Texto secundario

# Nombre del archivo de configuración del usuario (API key, etc.)
USER_CONFIG_FILE = "user_config.json"
