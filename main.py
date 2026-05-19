"""
╔══════════════════════════════════════════════════════════════════════════════╗
║         PROCESADOR DE MANIFIESTOS Y FACTURAS                                ║
║         Versión 1.0.0                                                        ║
║                                                                              ║
║  Punto de entrada principal de la aplicación.                               ║
║  Ejecutar con: python main.py                                                ║
╚══════════════════════════════════════════════════════════════════════════════╝

Estructura del proyecto:
  main.py                  ← Este archivo (entrada)
  config/settings.py       ← Constantes y configuración global
  models/data_models.py    ← Estructuras de datos (dataclasses)
  extractors/
    base_extractor.py      ← Clase abstracta base
    pdf_extractor.py       ← Extracción de texto de PDFs
    excel_extractor.py     ← Extracción de texto de Excel
    image_extractor.py     ← OCR para imágenes
    word_extractor.py      ← Extracción de texto de Word
  core/
    manifiesto_processor.py← Carga y valida el MANIFIESTO
    file_matcher.py        ← Asocia facturas con GuíasHija
    ai_parser.py           ← Parseo inteligente con Claude API
    report_generator.py    ← Genera el Excel final
  ui/
    main_window.py         ← Interfaz gráfica (tkinter)
"""

import sys
import tkinter as tk
from pathlib import Path

# Agregar el directorio raíz del proyecto al path de Python
# para que los imports relativos funcionen correctamente
PROJECT_ROOT = Path(__file__).parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


def main():
    """Función principal: inicializa y lanza la aplicación."""
    try:
        from ui.main_window import MainWindow
        from config.settings import APP_TITLE

        # Crear ventana raíz de tkinter
        root = tk.Tk()

        # Aplicar estilo ttk (usa el tema nativo de Windows cuando está disponible)
        try:
            import tkinter.ttk as ttk
            style = ttk.Style()
            # "vista" y "winnative" son los temas nativos de Windows
            available = style.theme_names()
            for preferred in ("vista", "winnative", "xpnative", "clam"):
                if preferred in available:
                    style.theme_use(preferred)
                    break
        except Exception:
            pass  # Si falla el estilo, continuar con el default

        # Inicializar la ventana principal
        app = MainWindow(root)

        # Iniciar el loop de eventos de tkinter
        root.mainloop()

    except ImportError as e:
        # Error de dependencias: mostrar mensaje claro al usuario
        print("=" * 60)
        print("ERROR: Faltan dependencias requeridas")
        print("=" * 60)
        print(f"Detalle: {e}")
        print()
        print("Solución: Instala las dependencias ejecutando:")
        print("  pip install -r requirements.txt")
        print()
        print("Si el error persiste, asegúrate de tener instalado:")
        print("  - Tesseract OCR (para procesar imágenes)")
        print("  - Poppler for Windows (para PDFs escaneados)")
        sys.exit(1)

    except Exception as e:
        print(f"Error inesperado al iniciar la aplicación: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
