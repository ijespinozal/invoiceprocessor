"""
Módulo de traducción inglés → español usando argostranslate (offline, sin costo).
El paquete de idioma (~100 MB) se descarga automáticamente la primera vez que se usa.
"""

import logging
import sys

logger = logging.getLogger(__name__)

_IS_FROZEN = getattr(sys, 'frozen', False)

_translation = None   # Caché del objeto de traducción


def _get_translation():
    """Devuelve el objeto de traducción en→es, instalando el paquete si es necesario."""
    global _translation
    if _translation is not None:
        return _translation

    try:
        from argostranslate import package as argpkg
        from argostranslate import translate as argtrans

        # Verificar si ya está instalado
        installed = argtrans.get_installed_languages()
        from_lang = next((l for l in installed if l.code == "en"), None)
        to_lang   = next((l for l in installed if l.code == "es"), None)

        if from_lang and to_lang:
            _translation = from_lang.get_translation(to_lang)
            logger.info("Paquete de traducción en→es listo.")
            return _translation

        # No está instalado — descargar automáticamente
        logger.info(
            "Paquete de traducción en→es no encontrado. "
            "Descargando (~100 MB, solo la primera vez)..."
        )
        argpkg.update_package_index()
        available = argpkg.get_available_packages()
        pkg = next(
            (p for p in available if p.from_code == "en" and p.to_code == "es"),
            None,
        )

        if pkg is None:
            logger.warning("No se encontró el paquete en→es en el índice de argostranslate.")
            return None

        pkg_path = pkg.download()
        argpkg.install_from_path(pkg_path)
        logger.info("Paquete de traducción en→es instalado correctamente.")

        installed = argtrans.get_installed_languages()
        from_lang = next((l for l in installed if l.code == "en"), None)
        to_lang   = next((l for l in installed if l.code == "es"), None)

        if from_lang and to_lang:
            _translation = from_lang.get_translation(to_lang)
            return _translation

    except ImportError:
        if _IS_FROZEN:
            logger.debug("Traducción no disponible en esta versión del ejecutable.")
        else:
            logger.warning(
                "argostranslate no está instalado. "
                "Instálalo con: pip install argostranslate"
            )
    except Exception as e:
        if _IS_FROZEN:
            logger.debug(f"Traducción no disponible: {e}")
        else:
            logger.warning(f"Error al inicializar la traducción: {e}")

    return None


def translate_en_to_es(text: str) -> str:
    """
    Traduce texto de inglés a español.
    Si argostranslate no está disponible o falla, retorna el texto original sin cambios.
    """
    if not text or not text.strip():
        return text
    try:
        t = _get_translation()
        if t:
            return t.translate(text)
    except Exception as e:
        logger.warning(f"Error al traducir '{text[:50]}': {e}")
    return text


def is_argostranslate_installed() -> bool:
    """Verifica si argostranslate está instalado (sin descargar nada)."""
    try:
        import argostranslate  # noqa: F401
        return True
    except ImportError:
        return False
