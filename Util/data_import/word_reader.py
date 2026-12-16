from contextlib import contextmanager
from pathlib import Path
import re
import tempfile

import docx2txt
import pandas as pd
from docx import Document
from docx.oxml.ns import qn

from Util.office import convert_word_to_docx

from .errors import WordConversionError, WordReadError
from .models import ImportResult, TableCandidate
from .table_detection import candidate_from_matrix


def _clean_cell_text(value):
    lines = [line.strip() for line in str(value or "").replace("\v", "\n").splitlines()]
    return "\n".join(line for line in lines if line)


def _xml_table_matrix(table):
    matrix = []
    for row in table._tbl.tr_lst:
        values = []
        for cell in row.tc_lst:
            text = "".join(node.text or "" for node in cell.iter(qn("w:t")))
            values.append(_clean_cell_text(text))
        matrix.append(values)
    return matrix


def _table_matrix(table):
    try:
        return [
            [_clean_cell_text(cell.text) for cell in row.cells]
            for row in table.rows
        ]
    except Exception:
        return _xml_table_matrix(table)


def _iter_tables(container, seen_tables, seen_cells):
    for table in getattr(container, "tables", ()):
        table_id = id(table._tbl)
        if table_id in seen_tables:
            continue
        seen_tables.add(table_id)
        yield table
        for row in table.rows:
            for cell in row.cells:
                cell_id = id(cell._tc)
                if cell_id in seen_cells:
                    continue
                seen_cells.add(cell_id)
                yield from _iter_tables(cell, seen_tables, seen_cells)


def _document_containers(document):
    yield "body", document
    seen_parts = set()
    attributes = (
        "header",
        "first_page_header",
        "even_page_header",
        "footer",
        "first_page_footer",
        "even_page_footer",
    )
    for section_number, section in enumerate(document.sections, start=1):
        for attribute in attributes:
            container = getattr(section, attribute)
            part_id = id(container.part)
            if part_id in seen_parts:
                continue
            seen_parts.add(part_id)
            yield f"section_{section_number}_{attribute}", container


@contextmanager
def materialize_word_document(file_path, force_conversion=False):
    path = Path(file_path)
    if path.suffix.lower() == ".docx" and not force_conversion:
        yield str(path)
        return
    with tempfile.TemporaryDirectory(prefix="dockgen_word_import_") as directory:
        try:
            converted = convert_word_to_docx(str(path), directory)
        except Exception as error:
            raise WordConversionError(error) from error
        yield converted


def _load_document(file_path):
    suffix = Path(file_path).suffix.lower()
    if suffix == ".doc":
        with materialize_word_document(file_path) as converted:
            try:
                return Document(converted), converted
            except Exception as error:
                raise WordReadError(error) from error
    try:
        return Document(file_path), file_path
    except Exception as direct_error:
        try:
            with materialize_word_document(file_path, force_conversion=True) as repaired:
                return Document(repaired), repaired
        except WordConversionError:
            raise WordReadError(direct_error) from direct_error
        except Exception as repair_error:
            raise WordReadError(
                f"Direct parsing failed ({direct_error}); repair failed ({repair_error})"
            ) from repair_error


def _extract_markers(file_path, markers):
    try:
        with materialize_word_document(file_path) as readable_path:
            text = docx2txt.process(readable_path)
    except Exception as direct_error:
        if Path(file_path).suffix.lower() != ".docx":
            if isinstance(direct_error, WordConversionError):
                raise
            raise WordReadError(direct_error) from direct_error
        try:
            with materialize_word_document(file_path, force_conversion=True) as repaired:
                text = docx2txt.process(repaired)
        except WordConversionError:
            raise WordReadError(direct_error) from direct_error
        except Exception as repair_error:
            raise WordReadError(
                f"Direct parsing failed ({direct_error}); repair failed ({repair_error})"
            ) from repair_error
    escaped = [re.escape(marker) for marker in sorted(markers, key=len, reverse=True)]
    known_stops = "|".join(escaped)
    generic_stop = (
        r"(?:^|\n|\t|\s{3,})"
        r"[A-Za-zÁÉÍÓÚÑÜáéíóúñü][A-Za-zÁÉÍÓÚÑÜáéíóúñü\s]{0,40}:"
    )
    stop_pattern = f"(?:{known_stops}|{generic_stop})"
    document_data = {}
    for marker in markers:
        expression = rf"{re.escape(marker)}\s*:?\s*(.*?)(?={stop_pattern}|$)"
        match = re.search(expression, text, re.DOTALL | re.MULTILINE)
        if match:
            value = re.sub(r"\s+", " ", match.group(1)).strip()
            document_data[marker] = value or None
        else:
            document_data[marker] = None
    frame = pd.DataFrame([document_data])
    return TableCandidate(frame, "markers", "word_markers")


def inspect_word(file_path, from_markers=None):
    path = Path(file_path)
    if from_markers:
        candidate = _extract_markers(str(path), list(from_markers))
        return ImportResult(str(path), "word", [candidate])

    document, _ = _load_document(str(path))
    tables = []
    warnings = []
    seen_tables = set()
    seen_cells = set()
    table_number = 0
    for container_name, container in _document_containers(document):
        for table in _iter_tables(container, seen_tables, seen_cells):
            table_number += 1
            try:
                candidate = candidate_from_matrix(
                    _table_matrix(table),
                    name=f"table_{table_number}",
                    source_kind="word",
                    metadata={"container": container_name},
                    header_row=0,
                )
                if candidate is not None and not candidate.data.empty:
                    tables.append(candidate)
            except Exception as error:
                warnings.append(f"{table_number}: {error}")
    return ImportResult(str(path), "word", tables, warnings=warnings)
