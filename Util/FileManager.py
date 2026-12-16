from docx import Document
from docx.text.paragraph import Paragraph
from copy import deepcopy
import os
import pandas as pd
import re
import tempfile
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import date, datetime
from Util.office import convert_word_to_docx
from Util.template_scan import (
    column_aliases,
    document_fields,
    document_roots,
    find_choice_fields,
)

"""
    FileManager: generacion de documentos .docx a partir de una plantilla
    Word + datos tabulares. La conversion DOCX->PDF vive en Util/pdf/
    (PdfManager), usando Microsoft Word COM en Windows y LibreOffice como
    fallback en Linux/mac. Este modulo NO maneja PDFs.
"""
class FileManager:
    def __init__(
        self,
        template,
        output_folder=None,
        combined_pdf=False,
        markers=None,
        marker_rules=None,
        column_links=None,
    ):
        self.template = template
        self.column_links = dict(column_links or {})
        self.output_folder = output_folder
        self.combined_pdf = combined_pdf
        self.markers = markers
        self.marker_rules = self._normalize_marker_rules(marker_rules)


    def remove_protection(self, doc):
        settings = doc.settings.element
        for tag in ("w:documentProtection", "w:writeProtection"):
            element = settings.find(qn(tag))
            if element is not None:
                settings.remove(element)

    def unlock_document(self, doc_path, output_folder=None):

        doc = Document(doc_path)
        self.remove_protection(doc)

        if output_folder is None:
            output_path = doc_path
        elif os.path.isdir(output_folder):
            output_path = os.path.join(output_folder, os.path.basename(doc_path))
        else:
            output_path = output_folder

        doc.save(output_path)
        return output_path

    def unlock_folder(self, folder_path):
        unlocked = []
        for file_name in os.listdir(folder_path):
            if file_name.lower().endswith(".docx"):
                path = os.path.join(folder_path, file_name)
                self.unlock_document(path)
                unlocked.append(path)
        return unlocked

    @staticmethod
    def _marker_pattern(replacement):
        """Expresion que solo reconoce cada marcador como palabra completa."""
        parts = []
        for marker in sorted(replacement, key=len, reverse=True):
            if not marker:
                continue
            start = r"(?<!\w)" if re.match(r"\w", marker[0]) else ""
            end = r"(?!\w)" if re.match(r"\w", marker[-1]) else ""
            parts.append(start + re.escape(marker) + end)
        return re.compile("|".join(parts)) if parts else None

    @staticmethod
    def _set_text(node, text):
        pieces = re.split(r"([\n\t])", text)
        node.text = pieces[0]
        node.set(qn("xml:space"), "preserve")
        previous = node
        for piece in pieces[1:]:
            if piece in ("\n", "\t"):
                element = OxmlElement("w:br" if piece == "\n" else "w:tab")
            elif piece:
                element = OxmlElement("w:t")
                element.text = piece
                element.set(qn("xml:space"), "preserve")
            else:
                continue
            previous.addnext(element)
            previous = element

    def _replace_in_runs(self, runs, replacement):
        """Reemplaza marcadores repartidos en varios runs sin perder formato.

        El valor queda en el run donde empieza el marcador; el resto del texto
        conserva el formato de su propio run.
        """
        pattern = self._marker_pattern(replacement)
        if pattern is None:
            return
        separators = {qn("w:tab"): "\t", qn("w:br"): "\n", qn("w:cr"): "\n"}
        segments = []
        position = 0
        for run in runs:
            for child in run:
                if child.tag == qn("w:t"):
                    node, text = child, child.text or ""
                elif child.tag in separators:
                    node, text = None, separators[child.tag]
                else:
                    continue
                segments.append((node, position, text))
                position += len(text)

        full_text = "".join(text for _, _, text in segments)
        matches = list(pattern.finditer(full_text))
        if not matches:
            return
        texts = [text for _, _, text in segments]
        changed = set()
        # De atras hacia adelante para que las posiciones sigan siendo validas.
        for match in reversed(matches):
            value = replacement[match.group(0)]
            for index, (node, start, original) in enumerate(segments):
                end = start + len(original)
                if node is None or end <= match.start() or start >= match.end():
                    continue
                left = max(match.start() - start, 0)
                right = max(match.end() - start, 0)
                inserted = value if start <= match.start() else ""
                texts[index] = texts[index][:left] + inserted + texts[index][right:]
                changed.add(index)
        for index in changed:
            self._set_text(segments[index][0], texts[index])

    def replace_on_paragraph(self, paragraph, replacement):
        element = paragraph._p
        runs = [
            run for run in element.iter(qn("w:r"))
            if next(run.iterancestors(qn("w:p")), None) is element
        ]
        self._replace_in_runs(runs, replacement)

    def _replace_in_inline_runs(self, sdt_content, replacement):
        """Reemplaza en controles de contenido con runs sin w:p envolvente."""
        direct_runs = [
            run for run in sdt_content.iter(qn("w:r"))
            if next(run.iterancestors(qn("w:p")), None) is None
        ]
        self._replace_in_runs(direct_runs, replacement)

    def replace_in_doc(self, doc, replacement):
        for root in document_roots(doc):
            for p_xml in root.iter(qn("w:p")):
                paragraph = Paragraph(p_xml, doc)
                self.replace_on_paragraph(paragraph, replacement)
            for sdt_content in root.iter(qn("w:sdtContent")):
                self._replace_in_inline_runs(sdt_content, replacement)

    def _choice_value(self, name, value):
        text_value = self._format_value(value).strip()
        rules = self.marker_rules.get(name, {})
        return rules.get(self._normalize_rule_value(value), text_value)

    def _choice_index(self, choice, value):
        wanted = value.casefold()
        for index, option in enumerate(choice.options):
            if option.strip().casefold() == wanted:
                return index
        return None

    def validate_choices(self, choices, data):
        """Falla antes de generar si una casilla tiene un valor desconocido."""
        for choice in choices:
            if choice.name not in data.columns:
                continue
            for number, value in enumerate(data[choice.name], start=1):
                text_value = self._choice_value(choice.name, value)
                if text_value and self._choice_index(choice, text_value) is None:
                    raise ValueError(
                        f"Fila {number}, columna {choice.name}: "
                        f"'{text_value}' no es una opción válida "
                        f"({', '.join(choice.options)})"
                    )

    def fill_choices(self, doc, row):
        for choice in find_choice_fields(doc):
            if choice.name not in row.index:
                continue
            value = self._choice_value(choice.name, row[choice.name])
            if not value:
                continue
            index = self._choice_index(choice, value)
            if index is None:
                continue
            paragraph = Paragraph(choice.cells[index].find(qn("w:p")), doc._body)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.add_run("X").bold = True

    def generate_doc(self,template_path, name):
        doc = Document(template_path)

        file_name = name.replace(" ", "_").replace("/", "-")
        output_path = os.path.join(self.output_folder, f"Carta_{file_name}.docx")
        doc.save(output_path)
        return output_path

    @staticmethod
    def _safe_file_name(value):
        if pd.isna(value):
            value = ""
        file_name = str(value).strip()
        if not file_name:
            file_name = "documento"
        file_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", file_name)
        file_name = file_name.replace(" ", "_").rstrip(". ")
        if file_name.upper() in {
            "CON", "PRN", "AUX", "NUL",
            *(f"COM{i}" for i in range(1, 10)),
            *(f"LPT{i}" for i in range(1, 10)),
        }:
            file_name = f"_{file_name}"
        return file_name or "documento"

    @staticmethod
    def _format_value(value):
        if pd.isna(value):
            return ""
        if isinstance(value, (datetime, date)):
            has_time = isinstance(value, datetime) and (value.hour or value.minute)
            return value.strftime("%d/%m/%Y %H:%M" if has_time else "%d/%m/%Y")
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)

    @classmethod
    def _normalize_rule_value(cls, value):
        return cls._format_value(value).strip().casefold()

    @classmethod
    def _normalize_marker_rules(cls, marker_rules):
        normalized = {}
        for marker, rules in (marker_rules or {}).items():
            normalized[str(marker)] = {
                cls._normalize_rule_value(input_value): str(output_value)
                for input_value, output_value in rules.items()
            }
        return normalized

    @staticmethod
    def _dedupe_output_path(output_path):
        if not os.path.exists(output_path):
            return output_path
        base, extension = os.path.splitext(output_path)
        suffix = 2
        while os.path.exists(f"{base}_{suffix}{extension}"):
            suffix += 1
        return f"{base}_{suffix}{extension}"

    @staticmethod
    def _dedupe_output_path_for_run(output_path, next_suffixes):
        path_key = os.path.normcase(os.path.abspath(output_path))
        base, extension = os.path.splitext(output_path)
        suffix = next_suffixes.get(path_key, 1)
        candidate = output_path if suffix == 1 else f"{base}_{suffix}{extension}"
        while os.path.exists(candidate):
            suffix += 1
            candidate = f"{base}_{suffix}{extension}"
        next_suffixes[path_key] = suffix + 1
        return candidate

    def _row_replacement(self, row):
        if self.markers:
            columns = [marker for marker in self.markers if marker in row.index]
        else:
            columns = list(row.index)

        replacement = {}
        for column in columns:
            value = row[column]
            text_value = self._format_value(value)
            rules = self.marker_rules.get(str(column), {})
            replacement[str(column)] = rules.get(
                self._normalize_rule_value(value),
                text_value,
            )
        return replacement

    @classmethod
    def generate_from_templates(
        cls,
        templates,
        data,
        output_folder,
        markers=None,
        marker_rules=None,
        filename_column=None,
        progress=None,
        column_links=None,
    ):
        if not output_folder:
            raise ValueError("output_folder is required to generate documents")
        if not isinstance(data, pd.DataFrame):
            raise TypeError("data must be a pandas DataFrame")

        managers = [
            cls(
                template=template,
                markers=markers,
                marker_rules=marker_rules,
                column_links=column_links,
            )
            for template in templates
        ]
        documents = [manager._load_template_document() for manager in managers]
        choice_names = set()
        for manager, document in zip(managers, documents):
            choices = find_choice_fields(document)
            manager.validate_choices(choices, manager._apply_links(document, data))
            choice_names.update(choice.name for choice in choices)

        used_folder_names = {}
        results = []
        template_count = len(templates)
        documents_per_template = len(data.index)
        total_documents = template_count * documents_per_template
        completed_before_template = 0
        for template_index, template in enumerate(templates, start=1):
            template_name = os.path.splitext(os.path.basename(template))[0]
            base_folder_name = f"{cls._safe_file_name(template_name)}_output"
            folder_key = base_folder_name.casefold()
            occurrence = used_folder_names.get(folder_key, 0) + 1
            used_folder_names[folder_key] = occurrence
            folder_name = (
                base_folder_name
                if occurrence == 1
                else f"{base_folder_name}_{occurrence}"
            )
            template_output = os.path.join(output_folder, folder_name)
            manager = managers[template_index - 1]
            manager.output_folder = template_output
            generated_files = manager.generate_documents(
                data,
                filename_column=filename_column,
                template_document=documents[template_index - 1],
                choice_names=choice_names,
                progress=(
                    None
                    if progress is None
                    else lambda current, _total,
                    before=completed_before_template,
                    current_template=template_index,
                    template_path=template: progress(
                        before + current,
                        total_documents,
                        current_template,
                        template_count,
                        template_path,
                    )
                ),
            )
            results.append({
                "template": template,
                "output_folder": template_output,
                "files": generated_files,
            })
            completed_before_template += len(generated_files)

        return results

    def _apply_links(self, document, data):
        """Copia cada columna a los espacios que la usan con otro nombre."""
        aliases = column_aliases(
            self.template,
            document_fields(document),
            list(data.columns),
            self.column_links,
        )
        if not aliases:
            return data
        if self.markers:
            self.markers = list(self.markers) + [
                marker for marker in aliases if marker not in self.markers
            ]
        for marker, column in aliases.items():
            if column in self.marker_rules:
                self.marker_rules[marker] = self.marker_rules[column]
        return data.assign(
            **{marker: data[column] for marker, column in aliases.items()}
        )

    def generate_documents(
        self,
        data,
        filename_column=None,
        progress=None,
        template_document=None,
        choice_names=None,
    ):
        if self.output_folder is None:
            raise ValueError("output_folder is required to generate documents")

        if not isinstance(data, pd.DataFrame):
            raise TypeError("data must be a pandas DataFrame")

        if data.empty:
            return []

        os.makedirs(self.output_folder, exist_ok=True)

        if template_document is None:
            template_document = self._load_template_document()
        data = self._apply_links(template_document, data)
        choices = find_choice_fields(template_document)
        self.validate_choices(choices, data)
        # Las columnas de casillas no se reemplazan como texto: su nombre
        # puede coincidir con la etiqueta de la fila.
        excluded = set(choice_names or ())
        excluded.update(choice.name for choice in choices)
        total_documents = len(data.index)
        next_suffixes = {}
        generated_files = []
        for row_index, (_, row) in enumerate(data.iterrows()):
            replacement = {
                column: value
                for column, value in self._row_replacement(row).items()
                if column not in excluded
            }
            doc = deepcopy(template_document)
            self.replace_in_doc(doc, replacement)
            self.fill_choices(doc, row)

            prefix = "Document_"
            if filename_column and filename_column in row.index:
                base_name = self._safe_file_name(
                    self._format_value(row[filename_column])
                )
                prefix = ""
            elif self.markers and self.markers[0] in row.index:
                base_name = self._safe_file_name(row[self.markers[0]])
            else:
                base_name = f"row_{row_index + 1}"

            output_path = os.path.join(self.output_folder, f"{prefix}{base_name}.docx")
            output_path = self._dedupe_output_path_for_run(
                output_path,
                next_suffixes,
            )
            doc.save(output_path)
            generated_files.append(output_path)
            if progress is not None:
                progress(row_index + 1, total_documents)

        return generated_files

    def _load_template_document(self):
        extension = os.path.splitext(self.template)[1].lower()
        if extension == ".docx":
            return Document(self.template)
        if extension not in {".doc", ".odt"}:
            raise ValueError(f"Unsupported template format: {extension}")
        with tempfile.TemporaryDirectory(prefix="dockgen_template_") as directory:
            converted = convert_word_to_docx(self.template, directory)
            return Document(converted)

    def get_all_tables(self):
        doc = self._load_template_document()
        return doc.tables
