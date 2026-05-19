"""
Ventana principal de la aplicación.
Construida con tkinter + ttk para compatibilidad nativa en Windows.

Layout:
  ┌─────────────────────────────────────────────────┐
  │  TÍTULO                              [Config ⚙] │
  ├───────────────────┬─────────────────────────────┤
  │  MANIFIESTO       │  ARCHIVOS DE FACTURAS        │
  │  [Cargar]  [info] │  [Agregar] [Quitar] [Limpiar]│
  │  archivo.xlsx ✓   │  lista de archivos + estado  │
  ├───────────────────┴─────────────────────────────┤
  │  RESUMEN DE MATCHING (tabla)                    │
  ├─────────────────────────────────────────────────┤
  │          [🔄 Procesar Facturas]                 │
  │          [📊 Generar Tabla Final]               │
  ├─────────────────────────────────────────────────┤
  │  Barra de estado / progreso                     │
  └─────────────────────────────────────────────────┘
"""

import json
import logging
import os
import threading
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext
import tkinter as tk
import tkinter.ttk as ttk
from typing import Dict, List, Optional

from config.settings import (
    ALL_SUPPORTED_EXTENSIONS,
    APP_HEIGHT,
    APP_TITLE,
    APP_VERSION,
    APP_WIDTH,
    COLOR_BG,
    COLOR_BORDER,
    COLOR_CARD,
    COLOR_ERROR,
    COLOR_PRIMARY,
    COLOR_SUCCESS,
    COLOR_TEXT,
    COLOR_TEXT_LIGHT,
    COLOR_WARNING,
    FILETYPES_DIALOG,
    USER_CONFIG_FILE,
)
from core.ai_parser import InvoiceAIParser
from core.file_matcher import FileMatcher
from core.manifiesto_processor import ManifiestoProcessor
from core.report_generator import ReportGenerator
from extractors.image_extractor import ImageExtractor
from extractors.pdf_extractor import PDFExtractor
from extractors.word_extractor import WordExtractor
from models.data_models import InvoiceData, MatchedInvoice

logger = logging.getLogger(__name__)


class MainWindow:
    """Ventana principal de la aplicación Procesador de Manifiestos."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self._setup_root()

        # Estado de la aplicación
        self._manifiesto = ManifiestoProcessor()
        self._invoice_files: List[str] = []               # Rutas de archivos cargados
        self._invoice_data: Dict[str, InvoiceData] = {}   # Facturas procesadas
        self._matched: List[MatchedInvoice] = []           # Resultado del matching
        self._api_key: str = self._load_api_key()

        # Construir UI
        self._build_ui()
        self._update_buttons_state()

        # Pre-inicializar OCR en segundo plano para que no bloquee al procesar
        threading.Thread(target=self._preload_ocr, daemon=True).start()

    # ─────────────────────────────────────────────────────────────────────────
    # CONFIGURACIÓN DE LA VENTANA RAÍZ
    # ─────────────────────────────────────────────────────────────────────────

    def _setup_root(self) -> None:
        """Configura la ventana principal."""
        self.root.title(f"{APP_TITLE} v{APP_VERSION}")
        self.root.geometry(f"{APP_WIDTH}x{APP_HEIGHT}")
        self.root.resizable(True, True)
        self.root.configure(bg=COLOR_BG)
        self.root.minsize(900, 600)
        # Centrar ventana en pantalla
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth()  - APP_WIDTH)  // 2
        y = (self.root.winfo_screenheight() - APP_HEIGHT) // 2
        self.root.geometry(f"{APP_WIDTH}x{APP_HEIGHT}+{x}+{y}")

    # ─────────────────────────────────────────────────────────────────────────
    # CONSTRUCCIÓN DE LA UI
    # ─────────────────────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        """Construye todos los widgets de la interfaz."""
        self._build_header()
        self._build_main_panels()
        self._build_ruc_panel()
        self._build_matching_table()
        self._build_action_buttons()
        self._build_status_bar()
        self._build_log_panel()

    # ── HEADER ────────────────────────────────────────────────────────────────

    def _build_header(self) -> None:
        """Barra superior con título y botón de configuración."""
        header = tk.Frame(self.root, bg=COLOR_PRIMARY, height=56)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        tk.Label(
            header,
            text=f"  {APP_TITLE}",
            font=("Calibri", 15, "bold"),
            bg=COLOR_PRIMARY, fg="white",
            anchor="w",
        ).pack(side="left", fill="y", padx=10)

        tk.Button(
            header,
            text="⚙ IA (opcional)",
            command=self._open_config_dialog,
            font=("Calibri", 10),
            bg="#1D4ED8", fg="white",
            relief="flat",
            cursor="hand2",
            padx=12, pady=6,
        ).pack(side="right", padx=12, pady=10)

        tk.Label(
            header,
            text=f"v{APP_VERSION}",
            font=("Calibri", 9),
            bg=COLOR_PRIMARY, fg="#93C5FD",
        ).pack(side="right", pady=10)

    # ── PANELES PRINCIPALES ───────────────────────────────────────────────────

    def _build_main_panels(self) -> None:
        """Dos paneles lado a lado: MANIFIESTO (izquierda) y FACTURAS (derecha)."""
        container = tk.Frame(self.root, bg=COLOR_BG)
        container.pack(fill="x", padx=12, pady=(10, 4))

        # Panel MANIFIESTO
        self._build_manifiesto_panel(container)
        # Panel FACTURAS
        self._build_invoices_panel(container)

    def _build_manifiesto_panel(self, parent) -> None:
        """Panel de carga del archivo MANIFIESTO."""
        frame = tk.LabelFrame(
            parent, text=" 1. Archivo MANIFIESTO (.xlsx) ",
            font=("Calibri", 10, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
            relief="groove", bd=2,
        )
        frame.pack(side="left", fill="both", expand=True, padx=(0, 6))

        # Botón cargar
        btn_row = tk.Frame(frame, bg=COLOR_CARD)
        btn_row.pack(fill="x", padx=10, pady=(8, 4))

        tk.Button(
            btn_row,
            text="📂 Cargar MANIFIESTO",
            command=self._load_manifiesto,
            font=("Calibri", 10, "bold"),
            bg=COLOR_PRIMARY, fg="white",
            relief="flat", cursor="hand2",
            padx=14, pady=6,
        ).pack(side="left")

        # Indicador de estado
        self._manifiesto_status_var = tk.StringVar(value="Sin cargar")
        self._manifiesto_status_lbl = tk.Label(
            btn_row,
            textvariable=self._manifiesto_status_var,
            font=("Calibri", 9),
            bg=COLOR_CARD, fg=COLOR_TEXT_LIGHT,
        )
        self._manifiesto_status_lbl.pack(side="left", padx=8)

        # Nombre del archivo y resumen
        self._manifiesto_file_var = tk.StringVar(value="Ningún archivo seleccionado")
        tk.Label(
            frame,
            textvariable=self._manifiesto_file_var,
            font=("Calibri", 9),
            bg=COLOR_CARD, fg=COLOR_TEXT_LIGHT,
            anchor="w", wraplength=320,
        ).pack(fill="x", padx=10, pady=(0, 8))

        # Tabla de vista previa del MANIFIESTO
        preview_frame = tk.Frame(frame, bg=COLOR_CARD)
        preview_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        cols = ("GuiaHija", "Consignatario", "Bultos", "Peso", "Flete")
        self._manif_tree = ttk.Treeview(
            preview_frame, columns=cols, show="headings", height=6
        )
        for col in cols:
            self._manif_tree.heading(col, text=col)
            self._manif_tree.column(col, width=90, anchor="center")
        self._manif_tree.column("GuiaHija", width=100)
        self._manif_tree.column("Consignatario", width=130)

        sb_m = ttk.Scrollbar(preview_frame, orient="vertical",
                              command=self._manif_tree.yview)
        self._manif_tree.configure(yscrollcommand=sb_m.set)
        self._manif_tree.pack(side="left", fill="both", expand=True)
        sb_m.pack(side="right", fill="y")

    def _build_invoices_panel(self, parent) -> None:
        """Panel para cargar múltiples archivos de facturas."""
        frame = tk.LabelFrame(
            parent, text=" 2. Archivos de Facturas (PDF, Excel, Imágenes, Word) ",
            font=("Calibri", 10, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
            relief="groove", bd=2,
        )
        frame.pack(side="left", fill="both", expand=True, padx=(6, 0))

        # Botones de acción
        btn_row = tk.Frame(frame, bg=COLOR_CARD)
        btn_row.pack(fill="x", padx=10, pady=(8, 4))

        tk.Button(
            btn_row, text="➕ Agregar Facturas",
            command=self._add_invoice_files,
            font=("Calibri", 10, "bold"),
            bg=COLOR_SUCCESS, fg="white",
            relief="flat", cursor="hand2",
            padx=12, pady=6,
        ).pack(side="left", padx=(0, 4))

        tk.Button(
            btn_row, text="🗑 Quitar",
            command=self._remove_selected_invoice,
            font=("Calibri", 9),
            bg=COLOR_WARNING, fg="white",
            relief="flat", cursor="hand2",
            padx=8, pady=6,
        ).pack(side="left", padx=(0, 4))

        tk.Button(
            btn_row, text="✖ Limpiar todo",
            command=self._clear_invoices,
            font=("Calibri", 9),
            bg=COLOR_ERROR, fg="white",
            relief="flat", cursor="hand2",
            padx=8, pady=6,
        ).pack(side="left")

        self._invoice_count_var = tk.StringVar(value="0 archivos cargados")
        tk.Label(
            btn_row,
            textvariable=self._invoice_count_var,
            font=("Calibri", 9),
            bg=COLOR_CARD, fg=COLOR_TEXT_LIGHT,
        ).pack(side="right")

        # Lista de archivos
        list_frame = tk.Frame(frame, bg=COLOR_CARD)
        list_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        inv_cols = ("Archivo", "Tipo", "Estado")
        self._inv_tree = ttk.Treeview(
            list_frame, columns=inv_cols, show="headings", height=6
        )
        self._inv_tree.heading("Archivo", text="Nombre de Archivo")
        self._inv_tree.heading("Tipo",    text="Tipo")
        self._inv_tree.heading("Estado",  text="Estado")
        self._inv_tree.column("Archivo", width=220, anchor="w")
        self._inv_tree.column("Tipo",    width=65,  anchor="center")
        self._inv_tree.column("Estado",  width=120, anchor="center")

        sb_i = ttk.Scrollbar(list_frame, orient="vertical",
                              command=self._inv_tree.yview)
        self._inv_tree.configure(yscrollcommand=sb_i.set)
        self._inv_tree.pack(side="left", fill="both", expand=True)
        sb_i.pack(side="right", fill="y")

    # ── PANEL RUC ─────────────────────────────────────────────────────────

    def _build_ruc_panel(self) -> None:
        """Panel con inputs para RUC TRANSPORTISTA y RUC DTEER."""
        frame = tk.LabelFrame(
            self.root, text=" Datos Adicionales del Reporte ",
            font=("Calibri", 10, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
            relief="groove", bd=2,
        )
        frame.pack(fill="x", padx=12, pady=(0, 4))

        inner = tk.Frame(frame, bg=COLOR_CARD)
        inner.pack(fill="x", padx=10, pady=6)

        tk.Label(
            inner, text="RUC TRANSPORTISTA:",
            font=("Calibri", 9, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
        ).grid(row=0, column=0, sticky="w", padx=(0, 6))

        self._ruc_transportista_var = tk.StringVar()
        tk.Entry(
            inner, textvariable=self._ruc_transportista_var,
            width=22, font=("Calibri", 10),
        ).grid(row=0, column=1, sticky="w", padx=(0, 24))

        tk.Label(
            inner, text="RUC DTEER:",
            font=("Calibri", 9, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
        ).grid(row=0, column=2, sticky="w", padx=(0, 6))

        self._ruc_dteer_var = tk.StringVar()
        tk.Entry(
            inner, textvariable=self._ruc_dteer_var,
            width=22, font=("Calibri", 10),
        ).grid(row=0, column=3, sticky="w", padx=(0, 24))

        tk.Label(
            inner, text="REFERENCIA:",
            font=("Calibri", 9, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
        ).grid(row=0, column=4, sticky="w", padx=(0, 6))

        self._referencia_var = tk.StringVar()
        tk.Entry(
            inner, textvariable=self._referencia_var,
            width=22, font=("Calibri", 10),
        ).grid(row=0, column=5, sticky="w", padx=(0, 24))

        # Checkbox de traducción
        self._translate_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            inner,
            text="Traducir descripciones al español",
            variable=self._translate_var,
            font=("Calibri", 9),
            bg=COLOR_CARD, fg=COLOR_TEXT,
            activebackground=COLOR_CARD,
            cursor="hand2",
        ).grid(row=0, column=6, sticky="w")

    # ── TABLA DE MATCHING ──────────────────────────────────────────────────

    def _build_matching_table(self) -> None:
        """Tabla que muestra el resultado del matching GuiaHija ↔ Facturas."""
        frame = tk.LabelFrame(
            self.root,
            text=" 3. Resultado del Matching (GuiaHija ↔ Facturas) ",
            font=("Calibri", 10, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
            relief="groove", bd=2,
        )
        frame.pack(fill="both", padx=12, pady=4)

        cols = ("GuiaHija", "Consignatario", "Facturas Asociadas",
                "Total Ítems", "Estado")
        self._match_tree = ttk.Treeview(
            frame, columns=cols, show="headings", height=5
        )
        self._match_tree.heading("GuiaHija",          text="GuiaHija")
        self._match_tree.heading("Consignatario",     text="Consignatario")
        self._match_tree.heading("Facturas Asociadas",text="Facturas Asociadas")
        self._match_tree.heading("Total Ítems",       text="Total Ítems")
        self._match_tree.heading("Estado",            text="Estado")
        self._match_tree.column("GuiaHija",           width=110, anchor="center")
        self._match_tree.column("Consignatario",      width=180, anchor="w")
        self._match_tree.column("Facturas Asociadas", width=280, anchor="w")
        self._match_tree.column("Total Ítems",        width=80,  anchor="center")
        self._match_tree.column("Estado",             width=120, anchor="center")

        # Tags para colorear filas
        self._match_tree.tag_configure("ok",      background="#DCFCE7")  # Verde claro
        self._match_tree.tag_configure("warning", background="#FEF9C3")  # Amarillo
        self._match_tree.tag_configure("error",   background="#FEE2E2")  # Rojo claro

        sb = ttk.Scrollbar(frame, orient="vertical", command=self._match_tree.yview)
        self._match_tree.configure(yscrollcommand=sb.set)
        self._match_tree.pack(side="left", fill="both", expand=True, padx=(8,0), pady=6)
        sb.pack(side="right", fill="y", pady=6, padx=(0,8))

    # ── BOTONES DE ACCIÓN ──────────────────────────────────────────────────

    def _build_action_buttons(self) -> None:
        """Botones principales de acción."""
        frame = tk.Frame(self.root, bg=COLOR_BG)
        frame.pack(fill="x", padx=12, pady=(4, 4))

        self._btn_process = tk.Button(
            frame,
            text="Procesar Facturas",
            command=self._process_invoices,
            font=("Calibri", 11, "bold"),
            bg="#2563EB", fg="white",
            relief="flat", cursor="hand2",
            padx=20, pady=10,
            state="disabled",
        )
        self._btn_process.pack(side="left", padx=(0, 8))

        self._btn_generate = tk.Button(
            frame,
            text="📊  Generar Tabla Final",
            command=self._generate_report,
            font=("Calibri", 11, "bold"),
            bg=COLOR_SUCCESS, fg="white",
            relief="flat", cursor="hand2",
            padx=20, pady=10,
            state="disabled",
        )
        self._btn_generate.pack(side="left", padx=(0, 8))

        tk.Button(
            frame,
            text="🗑 Nueva sesión",
            command=self._reset_all,
            font=("Calibri", 10),
            bg=COLOR_TEXT_LIGHT, fg="white",
            relief="flat", cursor="hand2",
            padx=14, pady=10,
        ).pack(side="right")

    # ── BARRA DE ESTADO ───────────────────────────────────────────────────

    def _build_status_bar(self) -> None:
        """Barra de estado en la parte inferior de la ventana."""
        status_frame = tk.Frame(self.root, bg=COLOR_BORDER, height=32)
        status_frame.pack(fill="x", side="bottom")
        status_frame.pack_propagate(False)

        self._status_var = tk.StringVar(value="Listo. Cargue el MANIFIESTO y las facturas para comenzar.")
        tk.Label(
            status_frame,
            textvariable=self._status_var,
            font=("Calibri", 9),
            bg=COLOR_BORDER, fg=COLOR_TEXT,
            anchor="w",
        ).pack(side="left", fill="y", padx=8)

        self._progress = ttk.Progressbar(
            status_frame, mode="indeterminate", length=160
        )
        self._progress.pack(side="right", padx=8, pady=4)

    # ── PANEL DE LOG ──────────────────────────────────────────────────────

    def _build_log_panel(self) -> None:
        """Panel de log/mensajes colapsable en la parte inferior."""
        log_frame = tk.LabelFrame(
            self.root, text=" Registro de actividad ",
            font=("Calibri", 9),
            bg=COLOR_CARD, fg=COLOR_TEXT_LIGHT,
            relief="groove", bd=1,
        )
        log_frame.pack(fill="both", padx=12, pady=(0, 8), expand=True)

        self._log_text = scrolledtext.ScrolledText(
            log_frame,
            font=("Consolas", 8),
            bg="#1E293B", fg="#94A3B8",
            height=4, state="disabled",
            wrap="word",
        )
        self._log_text.pack(fill="both", expand=True, padx=4, pady=4)
        self._setup_log_handler()

    # ─────────────────────────────────────────────────────────────────────────
    # ACCIONES DE LA UI
    # ─────────────────────────────────────────────────────────────────────────

    def _load_manifiesto(self) -> None:
        """Abre diálogo para seleccionar el archivo MANIFIESTO."""
        file_path = filedialog.askopenfilename(
            title="Seleccionar archivo MANIFIESTO",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*")],
        )
        if not file_path:
            return

        self._set_status("Cargando MANIFIESTO...", busy=True)
        ok, msg = self._manifiesto.load(file_path)

        if ok:
            self._manifiesto_file_var.set(
                f"✅  {Path(file_path).name}  "
                f"({len(self._manifiesto.rows)} registros)"
            )
            self._manifiesto_status_var.set("✓ Cargado")
            self._manifiesto_status_lbl.config(fg=COLOR_SUCCESS)
            self._populate_manifiesto_table()
            self._log(f"MANIFIESTO cargado: {Path(file_path).name} — {len(self._manifiesto.rows)} filas")
        else:
            self._manifiesto_file_var.set("❌  Error al cargar")
            self._manifiesto_status_var.set("✗ Error")
            self._manifiesto_status_lbl.config(fg=COLOR_ERROR)
            messagebox.showerror("Error — MANIFIESTO", msg)
            self._log(f"ERROR MANIFIESTO: {msg}", level="error")

        self._set_status(msg, busy=False)
        self._update_buttons_state()

    def _add_invoice_files(self) -> None:
        """Abre diálogo para seleccionar uno o más archivos de facturas."""
        files = filedialog.askopenfilenames(
            title="Seleccionar archivos de facturas",
            filetypes=FILETYPES_DIALOG,
        )
        if not files:
            return

        added = 0
        for f in files:
            if f not in self._invoice_files:
                ext = Path(f).suffix.lower()
                if ext in ALL_SUPPORTED_EXTENSIONS:
                    self._invoice_files.append(f)
                    self._inv_tree.insert(
                        "", "end",
                        values=(Path(f).name, ext.upper().lstrip("."), "Pendiente"),
                        iid=f,
                    )
                    added += 1
                else:
                    self._log(f"Extensión no soportada: {Path(f).name}", level="warning")

        self._invoice_count_var.set(f"{len(self._invoice_files)} archivos cargados")
        self._log(f"Se agregaron {added} archivo(s) de facturas.")
        self._update_buttons_state()

    def _remove_selected_invoice(self) -> None:
        """Elimina el archivo seleccionado de la lista de facturas."""
        selected = self._inv_tree.selection()
        if not selected:
            return
        for item_id in selected:
            self._inv_tree.delete(item_id)
            if item_id in self._invoice_files:
                self._invoice_files.remove(item_id)
            self._invoice_data.pop(item_id, None)
        self._invoice_count_var.set(f"{len(self._invoice_files)} archivos cargados")
        self._update_buttons_state()

    def _clear_invoices(self) -> None:
        """Limpia todos los archivos de facturas."""
        self._inv_tree.delete(*self._inv_tree.get_children())
        self._invoice_files.clear()
        self._invoice_data.clear()
        self._invoice_count_var.set("0 archivos cargados")
        self._update_buttons_state()

    # ─────────────────────────────────────────────────────────────────────────
    # PROCESAMIENTO DE FACTURAS (en hilo separado)
    # ─────────────────────────────────────────────────────────────────────────

    def _preload_ocr(self) -> None:
        """Pre-carga el motor OCR en segundo plano al iniciar la app."""
        from core.ocr_engine import preload_ocr_engine
        self._set_status("Cargando motor OCR en segundo plano...", busy=False)
        engine = preload_ocr_engine()
        if engine:
            self._set_status(
                f"Motor OCR listo ({engine}). Cargue el MANIFIESTO y las facturas para comenzar.",
                busy=False,
            )
        else:
            self._set_status(
                "Listo. Sin OCR instalado — solo se procesarán PDFs con texto, Excel y Word.",
                busy=False,
            )

    def _process_invoices(self) -> None:
        """
        Inicia el procesamiento de facturas en un hilo separado
        para no bloquear la interfaz de usuario.
        """
        if not self._invoice_files:
            messagebox.showwarning("Atención", "No hay archivos de facturas cargados.")
            return

        self._btn_process.config(state="disabled")
        self._btn_generate.config(state="disabled")
        self._progress.start(10)
        self._set_status("Procesando facturas... Por favor espere.", busy=True)

        thread = threading.Thread(target=self._process_invoices_thread, daemon=True)
        thread.start()

    def _process_invoices_thread(self) -> None:
        """Hilo de procesamiento: extrae y parsea cada factura."""
        try:
            ai_parser = InvoiceAIParser(api_key=self._api_key) if self._api_key else None

            for idx, file_path in enumerate(self._invoice_files, start=1):
                fname = Path(file_path).name
                self._set_status(f"[{idx}/{len(self._invoice_files)}] Procesando: {fname}")
                self._update_inv_status(file_path, "Procesando...")

                try:
                    self._log(f"Extrayendo: {fname}")
                    invoice_data = self._extract_invoice(file_path, ai_parser)

                    if invoice_data is None:
                        # Extracción fallida sin datos aprovechables — no agregar al mapa
                        self._update_inv_status(file_path, "✗ Sin datos", ok=False)
                        self._log(
                            f"✗ {fname}: La extracción no retornó datos. "
                            "Verifique su API key o el formato del archivo.",
                            level="error",
                        )
                    elif invoice_data.extraction_ok:
                        self._invoice_data[file_path] = invoice_data
                        status = f"✓ {invoice_data.num_items} ítem(s)"
                        self._update_inv_status(file_path, status, ok=True)
                        self._log(
                            f"✓ {fname}: código={invoice_data.invoice_code}, "
                            f"ítems={invoice_data.num_items}, "
                            f"vendedor={invoice_data.seller_name}"
                        )
                    else:
                        # Extracción parcial (sin API key): igual se agrega para generar filas
                        self._invoice_data[file_path] = invoice_data
                        self._update_inv_status(file_path, "⚠ Parcial", ok=False)
                        self._log(f"⚠ {fname}: {invoice_data.error_message}", level="warning")

                except Exception as e:
                    self._update_inv_status(file_path, "✗ Error", ok=False)
                    self._log(f"✗ ERROR en {fname}: {e}", level="error")
                    logger.exception(f"Error procesando {file_path}")

            # ── Matching ─────────────────────────────────────────────────
            self._set_status("Realizando matching con el MANIFIESTO...")
            matcher = FileMatcher(self._manifiesto.rows)
            self._matched, unmatched = matcher.match_files(self._invoice_data)

            # Notificar archivos sin match
            for f in unmatched:
                self._update_inv_status(f, "✗ Sin match", ok=False)
                self._log(
                    f"⚠ Sin match: '{Path(f).name}' no corresponde a ninguna GuiaHija.",
                    level="warning",
                )

            # ── Actualizar tabla de matching ──────────────────────────────
            self.root.after(0, self._populate_matching_table)
            self.root.after(0, self._on_processing_done)

        except Exception as e:
            self._log(f"ERROR crítico en procesamiento: {e}", level="error")
            logger.exception("Error crítico en procesamiento")
            self.root.after(0, lambda: messagebox.showerror("Error", str(e)))
            self.root.after(0, self._on_processing_done)

    def _extract_invoice(
        self, file_path: str, ai_parser: Optional[InvoiceAIParser]
    ) -> Optional[InvoiceData]:
        """
        Extrae datos de una factura según su tipo de archivo.

        RUTA EXCEL (siempre, independiente de si hay IA):
          Excel → ExcelInvoiceParser lee el DataFrame directamente.
          Esta ruta es completamente independiente de las rutas de PDF/imagen/Word.

        RUTA SIN IA (modo normal, sin API key):
          1. PDF con texto   → pdfplumber extrae texto → text_parser analiza
          2. PDF escaneado   → pypdfium2 renderiza → OCR → text_parser analiza
          3. Imagen JPG/PNG  → OCR directo → text_parser analiza
          4. Word            → python-docx extrae texto → text_parser analiza

        RUTA CON IA (opcional, requiere API key de Anthropic):
          - PDF              → Claude lee el PDF nativamente (texto o escaneado)
          - Imagen           → Claude Vision analiza la imagen
          - Word             → texto → Claude analiza
          IA da mayor precisión en marcas, modelos y descripciones breves.
        """
        ext = Path(file_path).suffix.lower()
        fname = Path(file_path).name

        # ── Excel: parser dedicado (aislado del resto de rutas) ──────────
        # Usa el DataFrame directamente para preservar estructura tabular.
        # Nunca toca text_parser ni la lógica de PDF/OCR.
        if ext in {".xlsx", ".xls"}:
            from core.excel_invoice_parser import ExcelInvoiceParser
            return ExcelInvoiceParser().parse(file_path)

        # ── Word: parser dedicado (aislado del resto de rutas) ───────────
        # Lee tablas con python-docx directamente para preservar estructura.
        # Nunca toca la lógica de PDF/OCR.
        if ext in {".docx", ".doc"}:
            from core.word_invoice_parser import WordInvoiceParser
            return WordInvoiceParser().parse(file_path)

        # ── Resto de formatos: lógica original sin cambios ────────────────
        from core.text_parser import TextInvoiceParser
        from core.ocr_engine import image_to_text, is_ocr_available, get_ocr_instructions

        text_parser = TextInvoiceParser()

        # ── Seleccionar extractor según tipo de archivo ───────────────────
        if ext == ".pdf":
            extractor = PDFExtractor(file_path)
        elif ext in {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".webp"}:
            extractor = ImageExtractor(file_path)
        elif ext in {".docx", ".doc"}:
            extractor = WordExtractor(file_path)
        else:
            raise ValueError(f"Tipo de archivo no soportado: {ext}")

        # ════════════════════════════════════════════════════════════════
        # RUTA SIN IA — funciona sin configurar ninguna API key
        # ════════════════════════════════════════════════════════════════
        if not ai_parser:

            # ── PDF ──────────────────────────────────────────────────────
            if ext == ".pdf":
                text = extractor.extract_text()

                if text.strip():
                    # PDF con texto seleccionable → parsear directamente
                    logger.info(f"'{fname}': PDF con texto, extrayendo con regex...")
                    return text_parser.parse(text, source_file=file_path)

                else:
                    # PDF escaneado (imagen) → necesita OCR
                    logger.info(f"'{fname}': PDF escaneado, intentando OCR...")
                    self._set_status(f"Aplicando OCR a {fname}...")
                    images = extractor.extract_pages_as_images()

                    if not images:
                        return InvoiceData(
                            source_file=file_path, extraction_ok=False,
                            error_message="PDF escaneado sin OCR disponible.",
                            items=[],
                        )

                    if not is_ocr_available():
                        # Mostrar mensaje de instalación al usuario
                        self._log(
                            f"'{fname}' es un PDF escaneado. "
                            "Para leerlo instala easyocr: pip install easyocr",
                            level="warning",
                        )
                        self.root.after(0, lambda: messagebox.showwarning(
                            "OCR no instalado",
                            f"El archivo '{fname}' es un PDF escaneado (imagen).\n\n"
                            + get_ocr_instructions(),
                        ))
                        return InvoiceData(
                            source_file=file_path, extraction_ok=False,
                            error_message="PDF escaneado: instala easyocr (pip install easyocr).",
                            items=[],
                        )

                    # Aplicar OCR a cada página y unir texto
                    parts = [image_to_text(img) for img in images]
                    text  = "\n".join(p for p in parts if p)
                    return text_parser.parse(text, source_file=file_path)

            # ── Imagen JPG/PNG/etc. ───────────────────────────────────────
            elif isinstance(extractor, ImageExtractor):
                self._set_status(f"Aplicando OCR a {fname}...")
                if not is_ocr_available():
                    self._log(
                        f"'{fname}' es una imagen. "
                        "Para leerla instala easyocr: pip install easyocr",
                        level="warning",
                    )
                    self.root.after(0, lambda: messagebox.showwarning(
                        "OCR no instalado",
                        f"El archivo '{fname}' es una imagen.\n\n"
                        + get_ocr_instructions(),
                    ))
                    return InvoiceData(
                        source_file=file_path, extraction_ok=False,
                        error_message="Imagen: instala easyocr (pip install easyocr).",
                        items=[],
                    )
                from PIL import Image as PILImage
                img  = PILImage.open(file_path)
                text = image_to_text(img)
                return text_parser.parse(text, source_file=file_path)

            # ── Excel / Word → siempre tienen texto ──────────────────────
            else:
                text = extractor.extract_text()
                return text_parser.parse(text, source_file=file_path)

        # ════════════════════════════════════════════════════════════════
        # RUTA CON IA (opcional) — mayor precisión en marca/modelo/desc
        # ════════════════════════════════════════════════════════════════
        if ext == ".pdf":
            # Claude soporta PDF nativo (texto y escaneados, sin poppler)
            result = ai_parser.parse_from_pdf(file_path)
            if result:
                return result
            # Fallback: si la API falla, usar ruta sin IA
            logger.warning(f"Claude PDF falló para '{fname}', usando extracción local...")
            text = extractor.extract_text()
            if text.strip():
                return text_parser.parse(text, source_file=file_path)
            # PDF escaneado + API falló → OCR local
            images = extractor.extract_pages_as_images()
            if images:
                parts = [image_to_text(img) for img in images]
                text  = "\n".join(p for p in parts if p)
                return text_parser.parse(text, source_file=file_path)
            return None

        elif isinstance(extractor, ImageExtractor):
            result = ai_parser.parse_from_image(file_path)
            if result:
                return result
            # Fallback a OCR local
            from PIL import Image as PILImage
            text = image_to_text(PILImage.open(file_path))
            return text_parser.parse(text, source_file=file_path)

        else:
            # Excel / Word → texto → Claude
            text = extractor.extract_text()
            result = ai_parser.parse_from_text(text, source_file=file_path)
            if result:
                return result
            # Fallback regex
            return text_parser.parse(text, source_file=file_path)

    def _on_processing_done(self) -> None:
        """Callback al terminar el procesamiento (en hilo principal)."""
        self._progress.stop()
        self._btn_process.config(state="normal")

        total = len(self._matched)
        total_items = sum(m.total_items for m in self._matched)
        self._set_status(
            f"Procesamiento completo. {total} GuíasHija emparejadas, "
            f"{total_items} ítems en total.",
            busy=False,
        )

        if self._matched:
            self._btn_generate.config(state="normal")
            self._log(
                f"✅ Procesamiento completo: {total} GuíasHija, {total_items} ítems.",
            )
        else:
            messagebox.showwarning(
                "Sin resultados",
                "No se encontró ninguna correspondencia entre las facturas "
                "y el MANIFIESTO.\n\nVerifica que los nombres de los archivos "
                "coincidan con los valores de GuiaHija o Consignatario.",
            )

    # ─────────────────────────────────────────────────────────────────────────
    # GENERACIÓN DEL REPORTE
    # ─────────────────────────────────────────────────────────────────────────

    def _generate_report(self) -> None:
        """Abre diálogo para guardar y genera el Excel final."""
        if not self._matched:
            messagebox.showwarning("Sin datos", "Primero procesa las facturas.")
            return

        output_path = filedialog.asksaveasfilename(
            title="Guardar Tabla Final",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="Tabla_Final.xlsx",
        )
        if not output_path:
            return

        self._set_status("Generando Excel final...", busy=True)
        self._progress.start(10)
        self._btn_generate.config(state="disabled")

        def _gen():
            gen = ReportGenerator()
            ok, msg = gen.generate(
                self._matched, output_path,
                ruc_transportista=self._ruc_transportista_var.get().strip(),
                ruc_dteer=self._ruc_dteer_var.get().strip(),
                referencia=self._referencia_var.get().strip(),
                translate_descriptions=self._translate_var.get(),
            )
            self.root.after(0, lambda: self._on_report_done(ok, msg, output_path))

        threading.Thread(target=_gen, daemon=True).start()

    def _on_report_done(self, ok: bool, msg: str, output_path: str) -> None:
        """Callback al terminar la generación del reporte."""
        self._progress.stop()
        self._btn_generate.config(state="normal")

        if ok:
            self._set_status(f"✅ Reporte generado: {Path(output_path).name}", busy=False)
            self._log(f"✅ Reporte generado: {output_path}")
            if messagebox.askyesno(
                "Reporte generado",
                f"{msg}\n\n¿Desea abrir el archivo ahora?",
            ):
                os.startfile(output_path)
        else:
            self._set_status(f"❌ Error al generar reporte", busy=False)
            self._log(f"ERROR al generar reporte: {msg}", level="error")
            messagebox.showerror("Error al generar reporte", msg)

    # ─────────────────────────────────────────────────────────────────────────
    # DIÁLOGO DE CONFIGURACIÓN
    # ─────────────────────────────────────────────────────────────────────────

    def _open_config_dialog(self) -> None:
        """Abre un diálogo modal para configurar la API key de Anthropic."""
        dialog = tk.Toplevel(self.root)
        dialog.title("Configuración — API Key")
        dialog.geometry("520x220")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.configure(bg=COLOR_BG)

        # Centrar sobre la ventana principal
        dialog.update_idletasks()
        x = self.root.winfo_x() + (APP_WIDTH  - 520) // 2
        y = self.root.winfo_y() + (APP_HEIGHT - 220) // 2
        dialog.geometry(f"520x220+{x}+{y}")

        tk.Label(
            dialog,
            text="API Key de Anthropic (Claude)",
            font=("Calibri", 11, "bold"),
            bg=COLOR_BG, fg=COLOR_TEXT,
        ).pack(pady=(16, 4))

        tk.Label(
            dialog,
            text="Obtén tu API key en: https://console.anthropic.com/",
            font=("Calibri", 9), bg=COLOR_BG, fg=COLOR_TEXT_LIGHT,
        ).pack()

        entry_var = tk.StringVar(value=self._api_key)
        entry = tk.Entry(
            dialog, textvariable=entry_var, width=55,
            font=("Consolas", 10), show="•",
        )
        entry.pack(padx=20, pady=10)

        def toggle_show():
            entry.config(show="" if entry.cget("show") == "•" else "•")

        tk.Checkbutton(
            dialog, text="Mostrar key", command=toggle_show,
            bg=COLOR_BG, font=("Calibri", 9),
        ).pack()

        def save():
            self._api_key = entry_var.get().strip()
            self._save_api_key(self._api_key)
            dialog.destroy()
            self._log("API key guardada correctamente.")
            self._set_status("API key actualizada.")

        tk.Button(
            dialog, text="Guardar",
            command=save,
            font=("Calibri", 10, "bold"),
            bg=COLOR_PRIMARY, fg="white",
            relief="flat", cursor="hand2",
            padx=16, pady=6,
        ).pack(pady=8)

    # ─────────────────────────────────────────────────────────────────────────
    # HELPERS DE ESTADO Y UI
    # ─────────────────────────────────────────────────────────────────────────

    def _populate_manifiesto_table(self) -> None:
        """Rellena la tabla de vista previa del MANIFIESTO."""
        self._manif_tree.delete(*self._manif_tree.get_children())
        for row in self._manifiesto.rows:
            self._manif_tree.insert(
                "", "end",
                values=(row.guia_hija, row.consignatario,
                        row.bultos, row.peso, row.flete),
            )

    def _populate_matching_table(self) -> None:
        """Rellena la tabla de matching con el resultado del procesamiento."""
        self._match_tree.delete(*self._match_tree.get_children())
        for m in self._matched:
            invoice_names = ", ".join(
                Path(inv.source_file).name for inv in m.invoices
            )
            tag = "ok" if m.invoices else "error"
            self._match_tree.insert(
                "", "end",
                values=(
                    m.manifiesto_row.guia_hija,
                    m.manifiesto_row.consignatario,
                    invoice_names or "—",
                    m.total_items,
                    "✅ Listo" if m.invoices else "⚠ Sin factura",
                ),
                tags=(tag,),
            )

    def _update_inv_status(self, file_path: str, status: str, ok: bool = True) -> None:
        """Actualiza el estado de un archivo en la tabla de facturas (thread-safe)."""
        def _update():
            if self._inv_tree.exists(file_path):
                vals = list(self._inv_tree.item(file_path, "values"))
                vals[2] = status
                self._inv_tree.item(file_path, values=vals)
        self.root.after(0, _update)

    def _update_buttons_state(self) -> None:
        """Habilita/deshabilita botones según el estado actual."""
        can_process = (
            self._manifiesto.is_loaded and
            len(self._invoice_files) > 0
        )
        self._btn_process.config(
            state="normal" if can_process else "disabled"
        )
        self._btn_generate.config(
            state="normal" if self._matched else "disabled"
        )

    def _set_status(self, msg: str, busy: bool = False) -> None:
        """Actualiza la barra de estado (thread-safe)."""
        def _update():
            self._status_var.set(msg)
            if not busy:
                self._progress.stop()
        self.root.after(0, _update)

    def _reset_all(self) -> None:
        """Reinicia toda la aplicación al estado inicial."""
        if messagebox.askyesno("Nueva sesión", "¿Desea limpiar todos los datos?"):
            self._manifiesto = ManifiestoProcessor()
            self._invoice_files.clear()
            self._invoice_data.clear()
            self._matched.clear()
            self._manif_tree.delete(*self._manif_tree.get_children())
            self._inv_tree.delete(*self._inv_tree.get_children())
            self._match_tree.delete(*self._match_tree.get_children())
            self._manifiesto_file_var.set("Ningún archivo seleccionado")
            self._manifiesto_status_var.set("Sin cargar")
            self._invoice_count_var.set("0 archivos cargados")
            self._set_status("Nueva sesión iniciada.")
            self._update_buttons_state()

    # ─────────────────────────────────────────────────────────────────────────
    # SISTEMA DE LOG EN LA UI
    # ─────────────────────────────────────────────────────────────────────────

    def _log(self, msg: str, level: str = "info") -> None:
        """Agrega un mensaje al panel de log de la UI."""
        prefix = {"info": "ℹ", "warning": "⚠", "error": "✗"}.get(level, "ℹ")
        colors = {"info": "#94A3B8", "warning": "#FCD34D", "error": "#F87171"}
        color  = colors.get(level, "#94A3B8")

        def _insert():
            self._log_text.config(state="normal")
            self._log_text.insert("end", f"{prefix} {msg}\n", level)
            self._log_text.tag_config(level, foreground=color)
            self._log_text.see("end")
            self._log_text.config(state="disabled")

        self.root.after(0, _insert)

    def _setup_log_handler(self) -> None:
        """Redirige los logs de Python al panel de log de la UI."""
        class UILogHandler(logging.Handler):
            def __init__(self_, log_fn):
                super().__init__()
                self_._log_fn = log_fn

            def emit(self_, record):
                level_map = {
                    logging.WARNING: "warning",
                    logging.ERROR:   "error",
                    logging.CRITICAL:"error",
                }
                level = level_map.get(record.levelno, "info")
                self_._log_fn(self_.format(record), level)

        handler = UILogHandler(self._log)
        handler.setFormatter(logging.Formatter("%(name)s: %(message)s"))
        logging.getLogger().addHandler(handler)
        logging.getLogger().setLevel(logging.INFO)

    # ─────────────────────────────────────────────────────────────────────────
    # PERSISTENCIA DE CONFIGURACIÓN
    # ─────────────────────────────────────────────────────────────────────────

    def _load_api_key(self) -> str:
        """Carga la API key desde el archivo de configuración del usuario."""
        config_path = Path(__file__).parent.parent / USER_CONFIG_FILE
        try:
            if config_path.exists():
                with open(config_path, "r") as f:
                    data = json.load(f)
                return data.get("anthropic_api_key", "")
        except Exception:
            pass
        return ""

    def _save_api_key(self, api_key: str) -> None:
        """Guarda la API key en el archivo de configuración del usuario."""
        config_path = Path(__file__).parent.parent / USER_CONFIG_FILE
        try:
            data = {"anthropic_api_key": api_key}
            with open(config_path, "w") as f:
                json.dump(data, f, indent=2)
        except Exception as e:
            logger.warning(f"No se pudo guardar la configuración: {e}")
