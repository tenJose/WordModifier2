import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import fitz
import pandas as pd
from docx import Document
from openpyxl import load_workbook

from Util.DataProcess import DataProcess
from Util.FileManager import FileManager
from Util.pdf import PdfManager
from Util.recent_values import RecentValues
from Util.template_scan import (
    CHOICE,
    TemplateField,
    find_choice_fields,
    form_fields,
    missing_fields,
    plan_columns,
    read_links,
    save_fields,
    scan_templates,
)


def make_template(path):
    document = Document()
    paragraph = document.add_paragraph("Constancia para ")
    paragraph.add_run("NOMBRE_")
    paragraph.add_run("COMPLETO")
    paragraph.add_run(" como ")
    paragraph.add_run("GENERO").bold = True
    document.add_paragraph("MESA DE TRABAJO, MES. ATENTAMENTE")

    matrix = document.add_table(rows=2, cols=3)
    for column, text in enumerate(("Preguntas", "Bajo", "Alto")):
        matrix.cell(0, column).text = text
    matrix.cell(1, 0).text = "Puntualidad"

    document.add_paragraph("Escala")
    scale = document.add_table(rows=2, cols=3)
    for column in range(3):
        scale.cell(0, column).text = str(column + 1)

    document.add_paragraph("Programa")
    pairs = document.add_table(rows=1, cols=4)
    pairs.cell(0, 1).text = "Lo use"
    pairs.cell(0, 3).text = "No lo use"
    document.save(path)


class TemplateFieldTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.template = self.root / "plantilla.docx"
        make_template(self.template)

    def test_scan_finds_text_and_checkbox_fields(self):
        fields = {item.name: item for item in scan_templates([str(self.template)])}

        self.assertTrue(fields["NOMBRE_COMPLETO"].selected)
        self.assertTrue(fields["GENERO"].selected)
        self.assertTrue(fields["MES"].selected)
        self.assertFalse(fields["ATENTAMENTE"].selected)
        self.assertEqual(fields["Puntualidad"].options, ["Bajo", "Alto"])
        self.assertEqual(fields["Escala_1_a_3"].kind, CHOICE)
        self.assertEqual(
            fields["Seleccion_Lo_use"].options, ["Lo use", "No lo use"]
        )

    def test_excel_round_trip_fills_text_and_checkboxes(self):
        fields = [
            item for item in scan_templates([str(self.template)]) if item.selected
        ]
        excel = self.root / "datos.xlsx"
        save_fields(fields, str(excel))

        workbook = load_workbook(excel)
        sheet = workbook.active
        headers = [cell.value for cell in sheet[1]]
        values = {
            "NOMBRE_COMPLETO": "Ana",
            "GENERO": "observadora",
            "MES": "marzo",
            "Puntualidad": "Alto",
            "Escala_1_a_3": "2",
            "Seleccion_Lo_use": "No lo use",
        }
        for column, header in enumerate(headers, start=1):
            sheet.cell(2, column, values[header])
        workbook.save(excel)

        data = DataProcess.inspect(str(excel)).tables[0].data
        generated = FileManager(
            str(self.template), str(self.root / "salida"),
            markers=list(data.columns),
        ).generate_documents(data)

        result = Document(generated[0])
        paragraph = result.paragraphs[0]
        self.assertEqual(headers[0], "NOMBRE_COMPLETO")
        self.assertEqual(
            paragraph.text, "Constancia para Ana como observadora"
        )
        self.assertEqual(
            [run.text for run in paragraph.runs if run.bold], ["observadora"]
        )
        self.assertEqual(
            result.paragraphs[1].text, "MESA DE TRABAJO, marzo. ATENTAMENTE"
        )
        matrix, scale, pairs = result.tables
        self.assertEqual(
            [cell.text for cell in matrix.rows[1].cells],
            ["Puntualidad", "", "X"],
        )
        self.assertEqual(
            [cell.text for cell in scale.rows[1].cells], ["", "X", ""]
        )
        self.assertEqual(
            [cell.text for cell in pairs.rows[0].cells],
            ["", "Lo use", "X", "No lo use"],
        )

    def test_second_template_reuses_columns_and_keeps_data(self):
        excel = self.root / "datos.xlsx"
        first = scan_templates([str(self.template)])
        save_fields([item for item in first if item.name == "NOMBRE_COMPLETO"], str(excel))
        workbook = load_workbook(excel)
        workbook["Datos"]["A2"] = "Ana"
        workbook.save(excel)

        other = self.root / "otra.docx"
        document = Document()
        document.add_paragraph("NOMBRE_DEL_COMPLETO")
        document.add_paragraph("NOMBRE_DEL_BRIGADISTA de UNIDAD_RECEPTORA")
        document.save(other)
        fields = [
            item for item in scan_templates([str(other)]) if item.selected
        ]
        added, backup = save_fields(
            fields, str(excel),
            {"NOMBRE_DEL_BRIGADISTA": "NOMBRE_COMPLETO"},
        )

        data = DataProcess.inspect(str(excel)).tables[0].data
        self.assertEqual(added, ["UNIDAD_RECEPTORA"])
        self.assertTrue(Path(backup).is_file())
        self.assertEqual(
            list(data.columns), ["NOMBRE_COMPLETO", "UNIDAD_RECEPTORA"]
        )
        self.assertEqual(data.iloc[0, 0], "Ana")
        self.assertEqual(DataProcess.get_sheet_names(str(excel)), ["Datos"])

        links = read_links(str(excel))
        self.assertEqual(
            missing_fields(str(other), list(data.columns), links), []
        )
        self.assertEqual(
            [item.name for item in form_fields(
                [str(other)], list(data.columns), links
            )],
            ["NOMBRE_COMPLETO", "UNIDAD_RECEPTORA"],
        )
        generated = FileManager(
            str(other), str(self.root / "salida"),
            markers=list(data.columns), column_links=links,
        ).generate_documents(
            data.fillna("Centro"), filename_column="NOMBRE_COMPLETO"
        )
        self.assertEqual(Path(generated[0]).name, "Ana.docx")
        paragraphs = [p.text for p in Document(generated[0]).paragraphs]
        self.assertEqual(paragraphs[0], "Ana")
        self.assertTrue(paragraphs[1].startswith("Ana de "))

    def test_similar_names_are_only_suggested(self):
        excel = self.root / "datos.xlsx"
        save_fields([TemplateField("UNIDAD_RECEPTORA")], str(excel))

        plan = plan_columns(
            [TemplateField("RESPONSABLE_UNIDAD_RECEPTORA")], str(excel)
        )

        _, target, similar = plan[0]
        self.assertIsNone(target)
        self.assertEqual(similar, ["UNIDAD_RECEPTORA"])

    def test_unknown_checkbox_value_stops_before_writing(self):
        output = self.root / "salida"
        data = pd.DataFrame({"Puntualidad": ["Alto", "Regular"]})

        with self.assertRaisesRegex(ValueError, "Fila 2, columna Puntualidad"):
            FileManager(str(self.template), str(output)).generate_documents(data)

        self.assertEqual(list(output.glob("*.docx")), [])

    def test_numbers_and_dates_are_written_naturally(self):
        manager = FileManager("x.docx")

        replacement = manager._row_replacement(pd.Series(
            {"Edad": 30.0, "Fecha": datetime(2026, 3, 12)}, dtype=object
        ))

        self.assertEqual(replacement, {"Edad": "30", "Fecha": "12/03/2026"})

    def test_template_without_tables_has_no_checkbox_fields(self):
        document = Document()
        document.add_paragraph("CIUDAD")

        self.assertEqual(find_choice_fields(document), [])


class RecentValuesTests(unittest.TestCase):
    def test_last_used_goes_first_and_survives_reload(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "recientes.json"
            recents = RecentValues(path)
            for name in ("Ana", "Luis", "Ana"):
                recents.remember({"NOMBRE_COMPLETO": name})

            self.assertEqual(
                RecentValues(path).get("NOMBRE_COMPLETO"), ["Ana", "Luis"]
            )
            path.write_text("no es json", encoding="utf-8")
            self.assertEqual(RecentValues(path).get("NOMBRE_COMPLETO"), [])


class PdfToWordTests(unittest.TestCase):
    def test_pdf_becomes_an_editable_docx(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "informe.pdf"
            document = fitz.open()
            document.new_page().insert_text((72, 72), "Texto del informe")
            document.save(source)
            document.close()

            output = PdfManager.execute_step("to_word", str(source), {}, directory)

            self.assertEqual(Path(output).name, "informe.docx")
            text = " ".join(p.text for p in Document(output).paragraphs)
            self.assertIn("Texto del informe", text)


if __name__ == "__main__":
    unittest.main()
