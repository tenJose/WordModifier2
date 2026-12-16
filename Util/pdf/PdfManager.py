"""Fachada de un solo punto de entrada para el modulo PDF.

PdfManager combina:
  - Operaciones atomicas de pdf_ops (convertir, merge, extraer, borrar,
    reordenar, rotar, anadir pagina en blanco, render de thumbnails).
  - El motor de secuencias SequenceRunner para pipelines en cadena.

La UI (PdfWindow) habla solo con esta clase; no conoce pdf_ops ni SequenceRunner
de forma directa. Esto aísla la UI de cambios de implementacion del motor.
"""
from __future__ import annotations

from typing import Optional

from . import pdf_ops
from . import win_com
from .sequence import PdfStep, SequenceError, SequenceRunner

PREV = "$prev"


class PdfManager:
    def __init__(self, work_dir: Optional[str] = None):
        self.runner = SequenceRunner(work_dir=work_dir)

    # ----- Flujo incremental (UI): un paso, un output -----
    @staticmethod
    def execute_step(op: str, source: str, params: dict,
                     output_folder: str, output_name: Optional[str] = None) -> str:
        """Ejecuta un paso aislado y devuelve el path del PDF generado.

        Es la entrada usada por PdfWindow en su flujo incremental: cada paso
        produce un PDF intermedio que se anade a la lista de archivos
        seleccionables. La gestion del worker thread (incluida la inicializacion
        de COM en Windows) la hace PdfWindow, no este metodo.
        """
        return pdf_ops.execute_step(op, source, params, output_folder, output_name)

    @staticmethod
    def build_output_name(op: str, source: str, params: dict,
                          extra_files: Optional[list[str]] = None) -> str:
        return pdf_ops.build_output_name(op, source, params, extra_files)

    # ----- Alta nivel: secuencias (API legacy, para batch / tests) -----
    def add_step(self, step: PdfStep) -> PdfStep:
        return self.runner.add(step)

    def remove_step(self, output_id: str) -> None:
        self.runner.remove(output_id)

    def move_step(self, output_id: str, new_index: int) -> None:
        self.runner.move(output_id, new_index)

    def clear_steps(self) -> None:
        self.runner.clear()

    def list_steps(self) -> list[PdfStep]:
        return list(self.runner.steps)

    def run(self, final_output: str) -> list[str]:
        return self.runner.run(final_output)

    def cleanup(self) -> None:
        self.runner.cleanup()

    @property
    def outputs(self) -> dict[str, str]:
        return self.runner.outputs

    # ----- Bajo nivel: acceso a ops atomicas -----
    @staticmethod
    def libreoffice_available() -> bool:
        return pdf_ops.find_libreoffice() is not None

    @staticmethod
    def word_available() -> bool:
        """True si Microsoft Word esta registrado (Windows). En Linux/mac False."""
        return win_com.word_available()

    @staticmethod
    def pdf_engine_available() -> bool:
        """True si hay algun motor de conversion DOCX->PDF (Word o LibreOffice)."""
        return win_com.word_available() or pdf_ops.find_libreoffice() is not None

    @staticmethod
    def is_image_source(source: str) -> bool:
        from os.path import splitext
        return splitext(source)[1].lower() in pdf_ops.IMAGE_EXTENSIONS

    @staticmethod
    def is_word_source(source: str) -> bool:
        from os.path import splitext
        return splitext(source)[1].lower() in pdf_ops.WORD_EXTENSIONS

    @staticmethod
    def is_convertible_source(source: str) -> bool:
        return PdfManager.is_image_source(source) or PdfManager.is_word_source(source)

    @staticmethod
    def page_count(pdf_path: str) -> int:
        return pdf_ops.page_count(pdf_path)

    @staticmethod
    def convert_to_pdf(
        source: str, output_folder: str, output_name: Optional[str] = None
    ) -> str:
        return pdf_ops.convert_to_pdf(source, output_folder, output_name)

    @staticmethod
    def images_to_pdf(sources: list[str], output_path: str) -> str:
        return pdf_ops.images_to_pdf(sources, output_path)

    @staticmethod
    def merge_pdfs(sources: list[str], output_path: str) -> str:
        return pdf_ops.merge_pdfs(sources, output_path)

    @staticmethod
    def extract_pages(source: str, pages, output_path: str) -> str:
        return pdf_ops.extract_pages(source, pages, output_path)

    @staticmethod
    def delete_pages(source: str, pages, output_path: str) -> str:
        return pdf_ops.delete_pages(source, pages, output_path)

    @staticmethod
    def reorder_pages(source: str, new_order, output_path: str) -> str:
        return pdf_ops.reorder_pages(source, new_order, output_path)

    @staticmethod
    def rotate_pages(source: str, pages, rotation: int, output_path: str) -> str:
        return pdf_ops.rotate_pages(source, pages, rotation, output_path)

    @staticmethod
    def add_blank_page(source: str, output_path: str, position=None) -> str:
        return pdf_ops.add_blank_page(source, output_path, position)

    @staticmethod
    def thumbnail(pdf_path: str, page_index: int, size=(160, 220)) -> bytes:
        """PNG bytes. API pre-cableada para UI escalable; no usado en MVP."""
        return pdf_ops.render_page_thumbnail(pdf_path, page_index, size)
