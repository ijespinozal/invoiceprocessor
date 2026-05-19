"""
Clase base abstracta para todos los extractores de documentos.
Define la interfaz común que deben implementar PDF, Excel, Imagen y Word.
"""

from abc import ABC, abstractmethod
from pathlib import Path


class BaseExtractor(ABC):
    """
    Interfaz base para extractores de texto de documentos.
    Cada formato de archivo tiene su propia implementación concreta.
    """

    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"Archivo no encontrado: {file_path}")

    @abstractmethod
    def extract_text(self) -> str:
        """
        Extrae el texto plano del documento.
        Retorna el texto como string, vacío si no se puede extraer.
        """
        pass

    @abstractmethod
    def is_image_based(self) -> bool:
        """
        Indica si el documento es principalmente una imagen (requiere OCR/Vision).
        True para imágenes y PDFs escaneados; False para documentos con texto seleccionable.
        """
        pass

    def get_file_bytes(self) -> bytes:
        """Lee el archivo completo como bytes (útil para enviar a la API de visión)."""
        with open(self.file_path, "rb") as f:
            return f.read()

    def __repr__(self) -> str:
        return f"{self.__class__.__name__}('{self.file_path.name}')"
