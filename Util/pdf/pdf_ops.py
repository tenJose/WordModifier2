"""Operaciones atomicas sobre PDFs.

Funciones sueltas, sin dependencias de Tkinter, testeables de forma aislada.
La conversion DOCX/DOC -> PDF:
  - En Windows: Microsoft Word COM (win_com.convert_to_pdf_via_word).
  - En Linux/mac: LibreOffice headless (find_libreoffice + soffice).
Operaciones sobre PDFs existentes usan PyMuPDF (fitz) y pypdf.
"""
from __future__ import annotations

import os
import subprocess
import sys
import tempfile
from typing import Iterable, Optional

import fitz
from pypdf import PdfReader, PdfWriter

from Util.office import find_libreoffice

from . import win_com

IMAGE_EXTENSIONS = {
    ".bmp", ".gif", ".jfif", ".jpeg", ".jpg", ".png", ".tif", ".tiff", ".webp"
}
WORD_EXTENSIONS = {".doc", ".docx"}

def _convert_image_to_pdf(source: str, output_pdf: str) -> str:
    """Convierte una imagen soportada por PyMuPDF en un PDF."""
    return images_to_pdf([source], output_pdf)


def images_to_pdf(sources: list[str], output_path: str) -> str:
    """Convierte una o varias imagenes en un PDF, una imagen por pagina."""
    if not sources:
        raise ValueError("Se necesita al menos una imagen para crear el PDF")

    for source in sources:
        if not os.path.isfile(source):
            raise FileNotFoundError(f"Archivo no encontrado: {source}")
        extension = os.path.splitext(source)[1].lower()
        if extension not in IMAGE_EXTENSIONS:
            raise ValueError(f"El archivo no es una imagen compatible: {source}")

    if os.path.exists(output_path):
        os.remove(output_path)

    output_document = fitz.open()
    try:
        for source in sources:
            image_document = fitz.open(source)
            pdf_document = None
            try:
                pdf_document = fitz.open("pdf", image_document.convert_to_pdf())
                output_document.insert_pdf(pdf_document)
            finally:
                if pdf_document is not None:
                    pdf_document.close()
                image_document.close()

        os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
        output_document.save(output_path, garbage=4, deflate=True)
    finally:
        output_document.close()
    return output_path


def convert_to_pdf(
    source: str, output_folder: str, output_name: Optional[str] = None
) -> str:
    """Convierte DOCX/DOC o una imagen compatible a PDF.

    En Windows usa Microsoft Word COM (requiere Word instalado; el caller debe
    haber llamado a `pythoncom.CoInitialize()` en su thread).
    En Linux/mac usa LibreOffice headless como fallback legacy.

    Lanza:
      - win_com.NoWordInstalledError si Word falta en Windows.
      - win_com.ConvertError si la conversion falla en Windows.
      - EnvironmentError si LibreOffice falta en Linux/mac.
    """
    if not os.path.isfile(source):
        raise FileNotFoundError(f"Archivo no encontrado: {source}")

    output_folder = os.path.abspath(output_folder)
    os.makedirs(output_folder, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(source))[0]
    pdf_path = os.path.join(output_folder, output_name or base_name + ".pdf")
    extension = os.path.splitext(source)[1].lower()

    if extension in IMAGE_EXTENSIONS:
        return _convert_image_to_pdf(source, pdf_path)

    if extension not in WORD_EXTENSIONS:
        raise ValueError(
            f"No se puede convertir '{extension or '(sin extensión)'}' a PDF"
        )

    if sys.platform == "win32":
        return win_com.convert_to_pdf_via_word(source, pdf_path)

    soffice = find_libreoffice()
    if not soffice:
        raise EnvironmentError(
            "LibreOffice no encontrado. Instálalo desde https://www.libreoffice.org/"
        )
    with tempfile.TemporaryDirectory(prefix="dockgen_convert_") as temp_dir:
        result = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf",
             "--outdir", temp_dir, source],
            capture_output=True,
            text=True,
        )
        if result.returncode != 0:
            raise RuntimeError(f"Error al convertir {source}:\n{result.stderr}")
        produced = os.path.join(temp_dir, base_name + ".pdf")
        if not os.path.isfile(produced):
            raise RuntimeError(
                f"LibreOffice no generó el PDF esperado para {source}"
            )
        os.replace(produced, pdf_path)
    return pdf_path


def convert_to_word(
    source: str, output_folder: str, output_name: Optional[str] = None
) -> str:
    """Convierte un PDF a DOCX editable con pdf2docx, sin abrir Word."""
    _validate_pdf_path(source)
    if not source.lower().endswith(".pdf"):
        raise ValueError("El origen debe ser un PDF")
    base_name = os.path.splitext(os.path.basename(source))[0]
    output = os.path.join(
        os.path.abspath(output_folder), output_name or base_name + ".docx"
    )
    from pdf2docx import Converter

    os.makedirs(os.path.dirname(output), exist_ok=True)
    converter = Converter(source)
    try:
        converter.convert(output)
    finally:
        converter.close()
    return output


def _validate_pdf_path(pdf_path: str) -> None:
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF no encontrado: {pdf_path}")


def _normalize_pages(pages: Iterable[int], total: int) -> list[int]:
    """Convierte a 0-based, descarta fuera de rango, deduplica conservando orden."""
    out: list[int] = []
    seen: set[int] = set()
    for p in pages:
        if p < 0:
            p += total
        if 0 <= p < total and p not in seen:
            out.append(p)
            seen.add(p)
    return out


def merge_pdfs(sources: list[str], output_path: str) -> str:
    """Concatena varios PDFs en uno. Resuelve la operacion 'Merge'."""
    if len(sources) < 2:
        raise ValueError("Se necesitan al menos dos PDFs para fusionar")
    writer = PdfWriter()
    for src in sources:
        _validate_pdf_path(src)
        for page in PdfReader(src).pages:
            writer.add_page(page)
    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
    with open(output_path, "wb") as f:
        writer.write(f)
    return output_path


def extract_pages(source: str, pages: Iterable[int], output_path: str) -> str:
    """Extrae un subconjunto de paginas (0-based, negativas = desde el final)."""
    _validate_pdf_path(source)
    reader = PdfReader(source)
    total = len(reader.pages)
    wanted = _normalize_pages(pages, total)
    if not wanted:
        raise ValueError("No hay paginas validas para extraer")
    writer = PdfWriter()
    for idx in wanted:
        writer.add_page(reader.pages[idx])
    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
    with open(output_path, "wb") as f:
        writer.write(f)
    return output_path


def delete_pages(source: str, pages: Iterable[int], output_path: str) -> str:
    """Igual que extract pero conservando TODAS excepto las indicadas."""
    _validate_pdf_path(source)
    reader = PdfReader(source)
    total = len(reader.pages)
    drop = set(_normalize_pages(pages, total))
    if len(drop) == total:
        raise ValueError("No se pueden eliminar todas las paginas del PDF")
    writer = PdfWriter()
    for idx in range(total):
        if idx not in drop:
            writer.add_page(reader.pages[idx])
    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
    with open(output_path, "wb") as f:
        writer.write(f)
    return output_path


def reorder_pages(source: str, new_order: Iterable[int], output_path: str) -> str:
    """Reordena segun la lista de indices 0-based. Debe cubrir todas las paginas."""
    _validate_pdf_path(source)
    reader = PdfReader(source)
    total = len(reader.pages)
    order = list(new_order)
    normalized = _normalize_pages(order, total)
    if len(normalized) != total:
        raise ValueError(
            "new_order debe contener exactamente todas las paginas una sola vez"
        )
    writer = PdfWriter()
    for idx in normalized:
        writer.add_page(reader.pages[idx])
    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
    with open(output_path, "wb") as f:
        writer.write(f)
    return output_path


def rotate_pages(
    source: str, pages: Iterable[int], rotation: int, output_path: str
) -> str:
    """Rota las pagamas indicadas. rotation debe ser 90, 180 o 270."""
    if rotation not in (90, 180, 270):
        raise ValueError("rotation debe ser 90, 180 o 270")
    _validate_pdf_path(source)
    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
    doc = fitz.open(source)
    try:
        total = doc.page_count
        for idx in _normalize_pages(pages, total):
            page = doc[idx]
            page.set_rotation((page.rotation + rotation) % 360)
        doc.save(output_path, garbage=4, deflate=True)
    finally:
        doc.close()
    return output_path


def add_blank_page(source: str, output_path: str, position: Optional[int] = None) -> str:
    """Anade una pagina en blanco. position=None la agrega al final."""
    _validate_pdf_path(source)
    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
    doc = fitz.open(source)
    try:
        total = doc.page_count
        if position is None or position >= total:
            doc.new_page()
        else:
            pos = position if position >= 0 else max(0, total + position)
            doc.new_page(pno=pos)
        doc.save(output_path, garbage=4, deflate=True)
    finally:
        doc.close()
    return output_path


def render_page_thumbnail(pdf_path: str, page_index: int, size: tuple[int, int]) -> bytes:
    """Render PNG de una pagina como bytes PNG. Pre-cableado para UI futura.

    No se invoca desde la UI del MVP, pero queda disponible para que PdfWindow
    pueda mostrar vistas previas sin tocar PdfManager.
    """
    _validate_pdf_path(pdf_path)
    doc = fitz.open(pdf_path)
    try:
        if page_index < 0 or page_index >= doc.page_count:
            raise IndexError(
                f"page_index {page_index} fuera de rango (0..{doc.page_count - 1})"
            )
        page = doc[page_index]
        w, h = size
        zoom = min(w / page.rect.width, h / page.rect.height)
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        return pix.tobytes("png")
    finally:
        doc.close()


def page_count(pdf_path: str) -> int:
    _validate_pdf_path(pdf_path)
    doc = fitz.open(pdf_path)
    try:
        return doc.page_count
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Naming legible para outputs intermedios
# ---------------------------------------------------------------------------

def _short_basename(path: str) -> str:
    """Nombre sin extension y sin path. 'enero.docx' -> 'enero'."""
    return os.path.splitext(os.path.basename(path))[0]


def _dedupe(path: str) -> str:
    """Si path ya existe, appenda _2, _3, ... hasta encontrar uno libre."""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while os.path.exists(f"{base}_{i}{ext}"):
        i += 1
    return f"{base}_{i}{ext}"


def build_output_name(op: str, source: str, params: dict,
                      extra_files: Optional[list[str]] = None) -> str:
    """Genera un nombre de archivo legible segun la operacion y parametros.

    Devuelve solo el nombre (sin path). El caller lo resuelve contra la
    carpeta de intermedios.
    """
    src_name = _short_basename(source)
    extra_files = extra_files or []

    if op == "convert":
        return f"{src_name}.pdf"
    if op == "to_word":
        return f"{src_name}.docx"
    if op == "images_to_pdf":
        image_count = 1 + len(extra_files)
        if image_count == 1:
            return f"{src_name}.pdf"
        return f"imagenes_{src_name}_y_{image_count - 1}_mas.pdf"
    if op == "extract":
        pages = params.get("pages", [])
        pag_s = "_".join(str(p + 1) for p in pages) if pages else "0"
        return f"extraido_de_{src_name}_pag{pag_s}.pdf"
    if op == "delete":
        pages = params.get("pages", [])
        pag_s = "_".join(str(p + 1) for p in pages) if pages else "0"
        return f"borrado_de_{src_name}_pag{pag_s}.pdf"
    if op == "reorder":
        return f"reordenado_de_{src_name}.pdf"
    if op == "rotate":
        pages = params.get("pages", [])
        rot = params.get("rotation", 0)
        pag_s = "_".join(str(p + 1) for p in pages) if pages else "all"
        return f"rotado_{rot}deg_{src_name}_pag{pag_s}.pdf"
    if op == "add_blank":
        return f"con_blanco_de_{src_name}.pdf"
    if op == "merge":
        names = [src_name] + [_short_basename(f) for f in extra_files]
        return "fusionado_" + "_y_".join(names) + ".pdf"
    return f"salida_{src_name}.pdf"


def execute_step(
    op: str,
    source: str,
    params: dict,
    output_folder: str,
    output_name: Optional[str] = None,
) -> str:
    """Ejecuta UN paso de forma aislada y devuelve la ruta del PDF generado.

    Esta funcion reemplaza a SequenceRunner en el flujo incremental de la UI:
    cada paso se ejecuta al anadirse y su output entra en la lista de archivos
    seleccionables.

    Args:
      op: 'convert' | 'images_to_pdf' | 'merge' | 'extract' | 'delete' |
          'reorder' | 'rotate' | 'add_blank'.
      source: path del archivo de origen (DOCX/DOC/imagen/PDF).
      params: {'pages': [0], 'rotation': 90, 'extra_files': [...]}. 0-based.
      output_folder: donde guardar el resultado.
      output_name: nombre opcional; si None, se genera via build_output_name.

    Returns:
      Path absoluto del PDF generado.
    """
    extra_files = params.get("extra_files", [])
    if output_name is None:
        output_name = build_output_name(op, source, params, extra_files)
    output_path = os.path.join(output_folder, output_name)
    output_path = _dedupe(output_path)

    if op == "convert":
        return convert_to_pdf(
            source, output_folder, output_name=os.path.basename(output_path)
        )
    if op == "to_word":
        return convert_to_word(
            source, output_folder, output_name=os.path.basename(output_path)
        )
    if op == "images_to_pdf":
        return images_to_pdf([source, *extra_files], output_path)
    if op == "merge":
        return merge_pdfs([source, *extra_files], output_path)
    if op == "extract":
        return extract_pages(source, params.get("pages", []), output_path)
    if op == "delete":
        return delete_pages(source, params.get("pages", []), output_path)
    if op == "reorder":
        return reorder_pages(source, params.get("new_order", []), output_path)
    if op == "rotate":
        return rotate_pages(
            source, params.get("pages", []),
            params.get("rotation", 90), output_path,
        )
    if op == "add_blank":
        return add_blank_page(source, output_path, params.get("position"))
    raise ValueError(f"Operacion desconocida: {op}")
