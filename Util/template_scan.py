"""Detecta los espacios a llenar de las plantillas y crea el Excel de captura.

Sin dependencias de Tkinter. Los campos de casillas se nombran a partir de la
propia plantilla, por lo que al generar se vuelven a ubicar sin archivos de
configuracion.
"""
from dataclasses import dataclass, field
from difflib import SequenceMatcher
import os
import re
import shutil
import tempfile
import unicodedata

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from Util.data_import.excel_reader import LINKS_SHEET
from Util.office import convert_word_to_docx

TEXT = "text"
CHOICE = "choice"
KNOWN_MARKERS = ("CIUDAD", "DIA", "MES", "AÑO", "PERIODO", "GENERO")
FIRST_COLUMN = "NOMBRE_COMPLETO"
TABLE_NAME = "DatosDockGen"
ANY_TEMPLATE = "*"
_STOPWORDS = {"de", "del", "la", "el", "los", "las"}
_UPPER_WORD = re.compile(r"(?<!\w)[A-ZÁÉÍÓÚÜÑ][A-ZÁÉÍÓÚÜÑ0-9_]+(?!\w)")


@dataclass
class TemplateField:
    name: str
    kind: str = TEXT
    options: list = field(default_factory=list)
    selected: bool = True
    sources: list = field(default_factory=list)
    context: str = ""


@dataclass
class ChoiceField:
    name: str
    options: list
    cells: list
    context: str = ""


def document_roots(doc):
    """Cuerpo, encabezados y pies definidos por el documento."""
    roots = [doc.element.body]
    for section in doc.sections:
        for container in (
            section.header, section.first_page_header, section.even_page_header,
            section.footer, section.first_page_footer, section.even_page_footer,
        ):
            if not container.is_linked_to_previous:
                roots.append(container._element)
    return roots


def _nearest_paragraph(element):
    return next(element.iterancestors(qn("w:p")), None)


def _paragraph_text(paragraph):
    return "".join(
        node.text or ""
        for node in paragraph.iter(qn("w:t"))
        if _nearest_paragraph(node) is paragraph
    )


def _cell_text(cell):
    return " ".join(
        _paragraph_text(paragraph) for paragraph in cell.iter(qn("w:p"))
    ).strip()


def column_name(label):
    """Misma limpieza que aplica DockGen al importar columnas."""
    return "_".join(str(label).replace(":", "").split())


def _preceding_text(table):
    element = table.getprevious()
    while element is not None:
        if element.tag == qn("w:p"):
            text = _paragraph_text(element).strip()
            if text:
                return text
        element = element.getprevious()
    return ""


def find_choice_fields(doc):
    """Reconoce tres formas de tabla para marcar: matriz, escala y pares."""
    fields = []
    used = {}

    def add(label, options, cells, context):
        name = column_name(label)
        used[name] = used.get(name, 0) + 1
        if used[name] > 1:
            name = f"{name}_{used[name]}"
        fields.append(ChoiceField(name, options, cells, context))

    for table in doc.element.body.iter(qn("w:tbl")):
        rows = [row.findall(qn("w:tc")) for row in table.findall(qn("w:tr"))]
        if not rows or not all(rows):
            continue
        texts = [[_cell_text(cell) for cell in row] for row in rows]
        header = texts[0]
        context = _preceding_text(table)

        if len(header) >= 3 and all(header):
            matrix_rows = [
                index
                for index in range(1, len(rows))
                if len(rows[index]) == len(header)
                and texts[index][0]
                and not any(texts[index][1:])
            ]
            if matrix_rows:
                for index in matrix_rows:
                    add(texts[index][0], header[1:], rows[index][1:], context)
                continue

        if (
            len(rows) == 2
            and len(header) >= 2
            and len(rows[1]) == len(header)
            and all(header)
            and not any(texts[1])
        ):
            add(f"Escala {header[0]} a {header[-1]}", header, rows[1], context)
            continue

        if all(
            len(row) % 2 == 0
            and not any(row[0::2])
            and all(row[1::2])
            for row in texts
        ):
            options = [text for row in texts for text in row[1::2]]
            cells = [cell for row in rows for cell in row[0::2]]
            add(f"Seleccion {options[0]}", options, cells, context)

    return fields


def _find_text_fields(doc):
    found = {}

    def add(name, selected, context):
        current = found.get(name)
        if current is None:
            found[name] = TemplateField(name, selected=selected, context=context)
        elif selected:
            current.selected = True

    for root in document_roots(doc):
        for control in root.iter(qn("w:sdt")):
            content = control.find(qn("w:sdtContent"))
            if content is None:
                continue
            text = "".join(
                node.text or "" for node in content.iter(qn("w:t"))
            ).strip(" ,.;:")
            if _UPPER_WORD.fullmatch(text):
                add(text, True, "Control de contenido")
        for paragraph in root.iter(qn("w:p")):
            text = _paragraph_text(paragraph)
            for word in _UPPER_WORD.findall(text):
                if len(word) < 3 and word not in KNOWN_MARKERS:
                    continue
                add(word, "_" in word or word in KNOWN_MARKERS, text.strip())
    return list(found.values())


def _load(template):
    if os.path.splitext(template)[1].lower() == ".docx":
        return Document(template)
    with tempfile.TemporaryDirectory(prefix="dockgen_scan_") as directory:
        return Document(convert_word_to_docx(template, directory))


def scan_templates(templates):
    """Une los campos de todas las plantillas, sin repetir nombres."""
    merged = {}
    for template in templates:
        source = os.path.basename(template)
        if source.startswith("~$"):
            continue
        doc = _load(template)
        choices = [
            TemplateField(
                choice.name, CHOICE, list(choice.options),
                context=choice.context,
            )
            for choice in find_choice_fields(doc)
        ]
        for item in _find_text_fields(doc) + choices:
            current = merged.get(item.name)
            if current is None:
                item.sources = [source]
                merged[item.name] = item
                continue
            current.sources.append(source)
            current.selected = current.selected or item.selected
            current.options += [
                option for option in item.options
                if option not in current.options
            ]
    # Primero el nombre (nombra los archivos), luego texto y al final casillas.
    return sorted(
        merged.values(),
        key=lambda item: (
            item.name != FIRST_COLUMN,
            not item.selected,
            item.kind == CHOICE,
        ),
    )


def _tokens(name):
    plain = "".join(
        char
        for char in unicodedata.normalize("NFKD", str(name).casefold())
        if not unicodedata.combining(char)
    )
    words = [word for word in re.split(r"[^a-z0-9]+", plain) if word]
    return [word for word in words if word not in _STOPWORDS] or words


def match_key(name):
    """Igual para nombres que solo cambian en mayusculas, acentos o 'de'."""
    return "".join(_tokens(name))


def find_equivalent(name, columns):
    if name in columns:
        return name
    key = match_key(name)
    return next((column for column in columns if match_key(column) == key), None)


def find_similar(name, columns):
    """Nombres parecidos, del mas al menos parecido. Solo son sugerencias."""
    words = set(_tokens(name))
    scored = []
    for column in columns:
        other = set(_tokens(column))
        ratio = SequenceMatcher(None, match_key(name), match_key(column)).ratio()
        if match_key(name) == match_key(column):
            ratio = 1.0
        elif ratio < 0.82 and not (words <= other or other <= words):
            continue
        scored.append((ratio, column))
    return [column for _, column in sorted(scored, key=lambda item: -item[0])]


def _data_sheet(workbook, sheet_name=None):
    """Hoja, fila de encabezados, columnas y tabla donde se capturan datos."""
    visible = [ws for ws in workbook.worksheets if ws.title != LINKS_SHEET]
    sheet = next(
        (ws for ws in visible if ws.title == sheet_name),
        next((ws for ws in visible if TABLE_NAME in ws.tables), visible[0]),
    )
    table = sheet.tables.get(TABLE_NAME)
    if table is None and sheet.tables:
        table = next(iter(sheet.tables.values()))
    if table is not None:
        first, header_row, last, _ = range_boundaries(table.ref)
    else:
        header_row = next(
            (
                row[0].row for row in sheet.iter_rows()
                if any(cell.value not in (None, "") for cell in row)
            ),
            1,
        )
        used = [
            cell.column for cell in sheet[header_row]
            if cell.value not in (None, "")
        ]
        first, last = (min(used), max(used)) if used else (1, 0)
    headers = {
        column: column_name(sheet.cell(header_row, column).value)
        for column in range(first, last + 1)
        if sheet.cell(header_row, column).value not in (None, "")
    }
    return sheet, header_row, first, last, headers, table


def _links_from(workbook):
    if LINKS_SHEET not in workbook.sheetnames:
        return {}
    return {
        (str(template), str(marker)): str(column)
        for template, marker, column in workbook[LINKS_SHEET].iter_rows(
            min_row=2, max_col=3, values_only=True
        )
        if template and marker and column
    }


def read_links(path):
    """Que columna alimenta cada espacio: {(plantilla, espacio): columna}."""
    if os.path.splitext(path)[1].lower() not in {
        ".xlsx", ".xlsm", ".xltx", ".xltm"
    }:
        return {}
    workbook = load_workbook(path, read_only=True)
    try:
        return _links_from(workbook)
    finally:
        workbook.close()


def read_headers(path, sheet_name=None):
    """Nombres de columna, aunque el Excel todavia no tenga filas."""
    workbook = load_workbook(path)
    return list(_data_sheet(workbook, sheet_name)[4].values())


def plan_columns(fields, path=None, sheet_name=None):
    """Propone la columna de cada campo, sin escribir nada.

    Devuelve (campo, columna_propuesta, sugerencias). La propuesta es None
    cuando se debe crear una columna con el nombre del campo.
    """
    known, links = [], {}
    if path:
        workbook = load_workbook(path)
        known = list(_data_sheet(workbook, sheet_name)[4].values())
        links = _links_from(workbook)
    plan = []
    for item in sorted(fields, key=lambda item: item.name != FIRST_COLUMN):
        linked = next(
            (
                links[(source, item.name)]
                for source in item.sources or [ANY_TEMPLATE]
                if links.get((source, item.name)) in known
            ),
            None,
        )
        target = linked or find_equivalent(item.name, known)
        similar = [] if linked or item.name in known else find_similar(
            item.name, known
        )
        plan.append((item, target, similar))
        if target is None:
            known.append(item.name)
    return plan


def _add_column(sheet, column, header_row, last_row, item):
    letter = get_column_letter(column)
    header = sheet.cell(row=header_row, column=column, value=item.name)
    header.alignment = Alignment(wrap_text=True, vertical="top")
    sheet.column_dimensions[letter].width = min(45, max(18, len(item.name) + 4))
    note = []
    if item.sources:
        note.append("Plantillas: " + ", ".join(item.sources))
    if item.context:
        note.append(item.context[:300])
    if item.options:
        note.append("Opciones: " + " | ".join(item.options))
    if note:
        header.comment = Comment(
            "\n".join(note), "DockGen", width=320, height=160
        )
    for row in range(header_row + 1, last_row + 1):
        cell = sheet.cell(row=row, column=column)
        if cell.value is None:
            cell.number_format = "@"

    joined = ",".join(item.options)
    if (
        item.options
        and len(joined) <= 250
        and not any("," in option or '"' in option for option in item.options)
    ):
        validation = DataValidation(
            type="list", formula1=f'"{joined}"', allow_blank=True
        )
        validation.showErrorMessage = True
        validation.error = "Elige una opción de la lista."
        sheet.add_data_validation(validation)
        validation.add(f"{letter}{header_row + 1}:{letter}{last_row}")


def save_fields(fields, path, targets=None, rows=200, sheet_name=None):
    """Crea el Excel o le agrega las columnas que falten, sin tocar los datos.

    `targets` es {campo: columna existente, o None para crear una nueva}. Los
    campos ausentes usan la columna equivalente si la hay. Devuelve
    (columnas agregadas, ruta del respaldo o None).
    """
    if not fields:
        raise ValueError("No hay campos para guardar en el Excel")
    targets = targets or {}
    exists = os.path.isfile(path)
    if exists:
        workbook = load_workbook(path)
    else:
        workbook = Workbook()
        workbook.active.title = "Datos"
    sheet, header_row, first, last, headers, table = _data_sheet(
        workbook, sheet_name
    )
    links = _links_from(workbook)
    previous_links = dict(links)
    if table is not None:
        last_row = range_boundaries(table.ref)[3]
    else:
        last_row = max(sheet.max_row, header_row + rows)

    added = []
    for item, proposed, _ in plan_columns(
        fields, path if exists else None, sheet_name
    ):
        columns = list(headers.values())
        target = targets.get(item.name, proposed)
        if target is not None:
            target = find_equivalent(target, columns) or target
        if target not in columns:
            target = find_equivalent(item.name, columns) if (
                item.name not in targets
            ) else None
        if target is None:
            target = item.name
            if target not in columns:
                last += 1
                _add_column(sheet, last, header_row, last_row, item)
                headers[last] = target
                added.append(target)
        for source in item.sources or [ANY_TEMPLATE]:
            links[(source, item.name)] = target

    if exists and not added and links == previous_links:
        return added, None  # nada que cambiar: no se pisa el respaldo

    if added and (table is not None or not exists):
        name = TABLE_NAME
        style = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        if table is not None:
            name, style = table.displayName, table.tableStyleInfo
            del sheet.tables[table.name]
        new_table = Table(
            displayName=name,
            ref=(
                f"{get_column_letter(first)}{header_row}:"
                f"{get_column_letter(last)}{last_row}"
            ),
        )
        new_table.tableStyleInfo = style
        sheet.add_table(new_table)
    if not exists:
        sheet.freeze_panes = "B2"

    if LINKS_SHEET in workbook.sheetnames:
        del workbook[LINKS_SHEET]
    link_sheet = workbook.create_sheet(LINKS_SHEET)
    link_sheet.sheet_state = "hidden"
    link_sheet.append(["plantilla", "espacio", "columna"])
    for (template, marker), column in sorted(links.items()):
        link_sheet.append([template, marker, column])

    backup = None
    if exists:
        base, extension = os.path.splitext(path)
        backup = f"{base}.respaldo{extension}"
        shutil.copy2(path, backup)
    workbook.save(path)
    return added, backup


def column_aliases(template, fields, columns, links):
    """Espacios de una plantilla cuyo dato esta en una columna con otro nombre."""
    name = os.path.basename(template)
    aliases = {}
    for source in (ANY_TEMPLATE, name):
        for (linked_template, marker), column in links.items():
            if linked_template == source and column in columns and marker != column:
                aliases[marker] = column
    for item in fields:
        if item.selected and item.name not in columns and item.name not in aliases:
            column = find_equivalent(item.name, columns)
            if column is not None:
                aliases[item.name] = column
    return aliases


def document_fields(doc):
    """Campos de un documento ya abierto."""
    return _find_text_fields(doc) + [
        TemplateField(choice.name, CHOICE, list(choice.options))
        for choice in find_choice_fields(doc)
    ]


def form_fields(templates, columns, links):
    """Un campo por cada columna que necesitan las plantillas elegidas."""
    result = {}
    for template in templates:
        fields = document_fields(_load(template))
        aliases = column_aliases(template, fields, columns, links)
        for item in fields:
            if not item.selected:
                continue
            column = aliases.get(item.name, item.name)
            result.setdefault(
                column, TemplateField(column, item.kind, list(item.options))
            )
    return sorted(
        result.values(),
        key=lambda item: (item.name != FIRST_COLUMN, item.kind == CHOICE),
    )


def missing_fields(template, columns, links):
    """Espacios de texto de la plantilla que no tienen de donde llenarse."""
    fields = _find_text_fields(_load(template))
    aliases = column_aliases(template, fields, columns, links)
    return [
        item.name for item in fields
        if item.selected and item.name not in columns and item.name not in aliases
    ]
