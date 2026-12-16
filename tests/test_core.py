import tempfile
import unittest
import sys
import json
from pathlib import Path
from unittest.mock import MagicMock, patch

import fitz
import pandas as pd
from PIL import Image
from docx import Document
from openpyxl import Workbook
from openpyxl.worksheet.table import Table as ExcelTable

from Util.DataProcess import DataProcess
from Util.FileManager import FileManager
from Util.MyApp import MyApp
from Util.ui_theme import DockGenToplevel
from Util.data_import import JsonReadError, WordReadError
from Util.pdf import PdfManager, PdfStep, SequenceError, SequenceRunner
from Util.pdf import (
    ExecutedPdfStep,
    MacroRecorder,
    MacroRunner,
    MacroStore,
    monthly_report_macro,
)


class DataProcessTests(unittest.TestCase):
    def test_csv_separator_is_detected(self):
        with tempfile.TemporaryDirectory() as directory:
            csv_path = Path(directory) / "datos.csv"
            csv_path.write_text(
                "Nombre;Ciudad\nAna;Chihuahua\n", encoding="utf-8"
            )

            frame = DataProcess.get_data(str(csv_path))

            self.assertEqual(list(frame.columns), ["Nombre", "Ciudad"])
            self.assertEqual(frame.iloc[0].tolist(), ["Ana", "Chihuahua"])

    def test_csv_cp1252_encoding_is_detected(self):
        with tempfile.TemporaryDirectory() as directory:
            csv_path = Path(directory) / "datos.csv"
            csv_path.write_bytes("Nombre;Ciudad\nJosé;Mérida\n".encode("cp1252"))

            result = DataProcess.inspect(str(csv_path))

            self.assertEqual(result.tables[0].metadata["encoding"], "cp1252")
            self.assertEqual(result.tables[0].data.iloc[0].tolist(), ["José", "Mérida"])

    def test_excel_lists_sheets_and_detects_separate_tables(self):
        with tempfile.TemporaryDirectory() as directory:
            workbook_path = Path(directory) / "datos.xlsx"
            workbook = Workbook()
            workbook.active.title = "Portada"
            sheet = workbook.create_sheet("Datos")
            sheet["A1"] = "Reporte mensual"
            sheet.append(["Nombre", "Ciudad", None, "Producto", "Cantidad"])
            sheet.append(["Ana", "Chihuahua", None, "Papel", 2])
            sheet.append(["Luis", "Juárez", None, "Tinta", 3])
            workbook.save(workbook_path)

            sheets = DataProcess.get_sheet_names(str(workbook_path))
            result = DataProcess.inspect(str(workbook_path), sheet_name="Datos")

            self.assertEqual(sheets, ["Portada", "Datos"])
            self.assertEqual(len(result.tables), 2)
            self.assertEqual(result.tables[0].cell_range, "A2:B4")
            self.assertEqual(
                list(result.tables[0].data.columns), ["Nombre", "Ciudad"]
            )
            self.assertEqual(
                list(result.tables[1].data.columns), ["Producto", "Cantidad"]
            )

    def test_excel_prefers_defined_tables_over_overlapping_regions(self):
        with tempfile.TemporaryDirectory() as directory:
            workbook_path = Path(directory) / "tabla_definida.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Datos"
            sheet.append(["Reporte"])
            sheet.append(["Nombre", "Ciudad"])
            sheet.append(["Ana", "Chihuahua"])
            sheet.append(["Luis", "Juárez"])
            sheet.add_table(ExcelTable(displayName="Clientes", ref="A2:B4"))
            workbook.save(workbook_path)

            result = DataProcess.inspect(str(workbook_path), sheet_name="Datos")

            self.assertEqual(len(result.tables), 1)
            self.assertEqual(result.tables[0].name, "Clientes")
            self.assertEqual(result.tables[0].source_kind, "excel_table")

    def test_json_discovers_multiple_nested_record_sets(self):
        with tempfile.TemporaryDirectory() as directory:
            json_path = Path(directory) / "datos.json"
            json_path.write_text(json.dumps({
                "clientes": [{"nombre": "Ana"}, {"nombre": "Luis"}],
                "pedidos": [{"folio": 1}, {"folio": 2}],
            }), encoding="utf-8")

            result = DataProcess.inspect(str(json_path))

            self.assertEqual(
                [candidate.name for candidate in result.tables],
                ["$.clientes", "$.pedidos"],
            )
            self.assertEqual(result.tables[0].data.iloc[0, 0], "Ana")

    def test_invalid_json_raises_a_specific_import_error(self):
        with tempfile.TemporaryDirectory() as directory:
            json_path = Path(directory) / "datos.json"
            json_path.write_text('{"incompleto":', encoding="utf-8")

            with self.assertRaises(JsonReadError):
                DataProcess.inspect(str(json_path))

    def test_docx_tables_include_nested_tables(self):
        with tempfile.TemporaryDirectory() as directory:
            document_path = Path(directory) / "datos.docx"
            document = Document()
            outer = document.add_table(rows=1, cols=1)
            nested = outer.cell(0, 0).add_table(rows=2, cols=2)
            nested.rows[0].cells[0].text = "Nombre"
            nested.rows[0].cells[1].text = "Ciudad"
            nested.rows[1].cells[0].text = "Ana"
            nested.rows[1].cells[1].text = "Chihuahua"
            document.save(document_path)

            result = DataProcess.inspect(str(document_path))

            matching = [
                candidate
                for candidate in result.tables
                if list(candidate.data.columns) == ["Nombre", "Ciudad"]
            ]
            self.assertEqual(len(matching), 1)
            self.assertEqual(matching[0].data.iloc[0].tolist(), ["Ana", "Chihuahua"])

    def test_docx_marker_extraction_stops_at_the_next_marker(self):
        with tempfile.TemporaryDirectory() as directory:
            document_path = Path(directory) / "ficha.docx"
            document = Document()
            document.add_paragraph("Nombre: Ana García")
            document.add_paragraph("Ciudad: Chihuahua")
            document.save(document_path)

            frames = DataProcess.get_data(
                str(document_path),
                from_markers=["Nombre", "Ciudad"],
            )

            self.assertEqual(frames[0].iloc[0].to_dict(), {
                "Nombre": "Ana García",
                "Ciudad": "Chihuahua",
            })

    def test_doc_extension_uses_the_legacy_conversion_adapter(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            converted_path = root / "converted.docx"
            document = Document()
            table = document.add_table(rows=2, cols=1)
            table.cell(0, 0).text = "Nombre"
            table.cell(1, 0).text = "Ana"
            document.save(converted_path)
            legacy_path = root / "legacy.doc"
            legacy_path.write_bytes(b"legacy-placeholder")

            with patch(
                "Util.data_import.word_reader.convert_word_to_docx",
                return_value=str(converted_path),
            ) as converter:
                result = DataProcess.inspect(str(legacy_path))

            converter.assert_called_once()
            self.assertEqual(result.tables[0].data.iloc[0, 0], "Ana")

    @unittest.skipUnless(
        sys.platform == "win32" and PdfManager.word_available(),
        "Microsoft Word is not installed",
    )
    def test_real_legacy_doc_is_converted_and_read_with_word(self):
        import gc
        import pythoncom
        import win32com.client

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            docx_path = root / "datos.docx"
            legacy_path = root / "datos.doc"
            document = Document()
            table = document.add_table(rows=2, cols=2)
            table.cell(0, 0).text = "Nombre"
            table.cell(0, 1).text = "Ciudad"
            table.cell(1, 0).text = "Ana"
            table.cell(1, 1).text = "Chihuahua"
            document.save(docx_path)

            pythoncom.CoInitialize()
            word = None
            opened = None
            try:
                word = win32com.client.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
                word.AutomationSecurity = 3
                opened = word.Documents.Open(str(docx_path), ReadOnly=True)
                opened.SaveAs2(str(legacy_path), FileFormat=0)
            finally:
                if opened is not None:
                    opened.Close(SaveChanges=0)
                if word is not None:
                    word.Quit()
                opened = None
                word = None
                gc.collect()
                pythoncom.CoUninitialize()

            result = DataProcess.inspect(str(legacy_path))

            self.assertEqual(len(result.tables), 1)
            self.assertEqual(
                result.tables[0].data.iloc[0].tolist(),
                ["Ana", "Chihuahua"],
            )

    def test_invalid_docx_wraps_the_parser_error(self):
        with tempfile.TemporaryDirectory() as directory:
            document_path = Path(directory) / "invalido.docx"
            document_path.write_bytes(b"not-a-docx")

            with patch(
                "Util.data_import.word_reader.convert_word_to_docx",
                side_effect=EnvironmentError("no repair engine"),
            ):
                with self.assertRaises(WordReadError):
                    DataProcess.inspect(str(document_path))


class MyAppDataBehaviorTests(unittest.TestCase):
    def test_marker_filter_keeps_only_matches_in_marker_order(self):
        frame = pd.DataFrame({
            "Nombre_completo": ["Ana"],
            "Edad": [30],
            "Ignorar": ["x"],
        })

        filtered = MyApp._filter_data_to_markers(
            frame,
            ["Edad", "Nombre completo", "Ausente"],
        )

        self.assertEqual(list(filtered.columns), ["Edad", "Nombre completo"])
        self.assertEqual(filtered.iloc[0].tolist(), [30, "Ana"])

    def test_empty_or_stale_rows_are_not_considered_record_data(self):
        self.assertFalse(MyApp._dataframe_has_values(pd.DataFrame(index=range(200))))
        self.assertFalse(MyApp._dataframe_has_values(pd.DataFrame({
            "Anterior": [""] * 200,
        })))
        self.assertTrue(MyApp._dataframe_has_values(pd.DataFrame({
            "Nombre": ["Ana"],
        })))

    def test_adding_marker_does_not_restore_stale_empty_rows(self):
        app = MyApp.__new__(MyApp)
        app.data = pd.DataFrame(index=range(200))
        app.markers = []
        app.update_markers_grid = MagicMock()

        added = app.add_marker("Nombre")

        self.assertTrue(added)
        self.assertEqual(app.data.shape, (0, 1))
        self.assertEqual(list(app.data.columns), ["Nombre"])

    def test_clear_all_removes_the_old_index_and_markers(self):
        app = MyApp.__new__(MyApp)
        app.data = pd.DataFrame({"Nombre": ["Ana", "Luis"]})
        app.markers = ["Nombre"]
        app.records_sheet = object()
        app.data_source_label = MagicMock()
        app.lang = MagicMock()
        app.lang.get.return_value = "no data"
        app.update_markers_grid = MagicMock()
        app.update_record_table = MagicMock()

        app.remove_all_records()

        self.assertEqual(app.data.shape, (0, 0))
        self.assertEqual(app.markers, [])
        self.assertIsNone(app.records_sheet)

    def test_sheet_edit_ignores_checkbox_and_offsets_data_columns(self):
        app = MyApp.__new__(MyApp)
        app.data = pd.DataFrame({"Nombre": ["Ana"], "Edad": [30]})
        app.records_sheet = MagicMock()

        app._on_sheet_edit({"row": 0, "column": 0, "value": True})
        app._on_sheet_edit({"row": 0, "column": 1, "value": "Luis"})

        self.assertEqual(app.data.iloc[0].tolist(), ["Luis", 30])

    def test_selected_generation_uses_only_checked_rows(self):
        class FakeSheet:
            def __init__(self, values):
                self.values = values

            def get_cell_data(self, row, column):
                return self.values[row]

        app = MyApp.__new__(MyApp)
        app.data = pd.DataFrame({"Nombre": ["Ana", "Luis", "Marta"]})
        app.records_sheet = FakeSheet([True, False, True])
        app._generate_documents_from_data = MagicMock(return_value=True)

        app.generate_selected_documents()

        selected = app._generate_documents_from_data.call_args.args[0]
        self.assertEqual(selected["Nombre"].tolist(), ["Ana", "Marta"])

    def test_manual_record_requires_at_least_one_non_whitespace_value(self):
        self.assertFalse(MyApp._manual_values_have_content(["", "   "]))
        self.assertTrue(MyApp._manual_values_have_content(["", "Ana"]))


class ModalWindowTests(unittest.TestCase):
    def test_modal_grab_waits_until_window_is_viewable(self):
        parent = object()
        window = MagicMock()
        window.winfo_exists.return_value = True
        window.winfo_viewable.side_effect = [False, True]
        window._grab_when_viewable = lambda attempts=0: (
            DockGenToplevel._grab_when_viewable(window, attempts)
        )
        window._retry_modal_grab = lambda attempts: (
            DockGenToplevel._retry_modal_grab(window, attempts)
        )

        DockGenToplevel.make_modal(window, parent)

        window.transient.assert_called_once_with(parent)
        window.grab_set.assert_not_called()
        first_attempt = window.after_idle.call_args.args[0]
        first_attempt()
        window.grab_set.assert_not_called()
        retry = window.after.call_args.args[1]
        retry()
        window.grab_set.assert_called_once_with()


class FileManagerTests(unittest.TestCase):
    def test_odt_template_is_converted_before_marker_replacement(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            template = root / "plantilla.odt"
            template.write_bytes(b"odt-placeholder")

            def convert_template(source, output_directory):
                converted = Path(output_directory) / "plantilla.docx"
                document = Document()
                document.add_paragraph("Nombre")
                document.save(converted)
                return str(converted)

            manager = FileManager(
                str(template),
                str(root / "salida"),
                markers=["Nombre"],
            )
            with patch(
                "Util.FileManager.convert_word_to_docx",
                side_effect=convert_template,
            ) as converter:
                generated = manager.generate_documents(
                    pd.DataFrame({"Nombre": ["Ana"]})
                )

            converter.assert_called_once()
            self.assertEqual(Document(generated[0]).paragraphs[0].text, "Ana")
            self.assertTrue(template.exists())

    def test_duplicate_names_do_not_overwrite_documents(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            template = root / "template.docx"
            document = Document()
            document.add_paragraph("Nombre")
            document.save(template)
            manager = FileManager(
                str(template),
                str(root / "docs"),
                markers=["Archivo", "Nombre"],
            )

            generated = manager.generate_documents(
                pd.DataFrame({
                    "Archivo": ["igual", "igual"],
                    "Nombre": ["Ana", "Luis"],
                })
            )

            self.assertEqual(
                [Path(file_path).name for file_path in generated],
                ["Document_igual.docx", "Document_igual_2.docx"],
            )
            self.assertEqual(
                [Document(file_path).paragraphs[0].text for file_path in generated],
                ["Ana", "Luis"],
            )

    def test_marker_rules_transform_matching_values_and_keep_other_values(self):
        manager = FileManager(
            "template.docx",
            markers=["Genero"],
            marker_rules={
                "Genero": {
                    "hombre": "observador",
                    "mujer": "observadora",
                    "otro": "observadxr",
                }
            },
        )

        transformed = manager._row_replacement(
            pd.Series({"Genero": "  MUJER "})
        )
        unchanged = manager._row_replacement(
            pd.Series({"Genero": "No especificado"})
        )

        self.assertEqual(transformed["Genero"], "observadora")
        self.assertEqual(unchanged["Genero"], "No especificado")

    def test_multiple_templates_generate_one_output_folder_per_template(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            templates = []
            for name in ("carta.docx", "constancia.docx"):
                template = root / name
                document = Document()
                document.add_paragraph("Nombre es Genero")
                document.save(template)
                templates.append(str(template))

            progress_updates = []
            results = FileManager.generate_from_templates(
                templates,
                pd.DataFrame({"Nombre": ["Ana"], "Genero": ["MUJER"]}),
                str(root / "salida"),
                markers=["Nombre", "Genero"],
                marker_rules={"Genero": {"mujer": "observadora"}},
                progress=lambda *update: progress_updates.append(update),
            )

            self.assertEqual(
                [Path(result["output_folder"]).name for result in results],
                ["carta_output", "constancia_output"],
            )
            self.assertEqual(
                [Path(result["files"][0]).name for result in results],
                ["Document_Ana.docx", "Document_Ana.docx"],
            )
            self.assertTrue(all(Path(result["files"][0]).exists() for result in results))
            self.assertEqual(
                [Document(result["files"][0]).paragraphs[0].text for result in results],
                ["Ana es observadora", "Ana es observadora"],
            )
            self.assertEqual(
                [update[:4] for update in progress_updates],
                [(1, 2, 1, 2), (2, 2, 2, 2)],
            )


class PdfPipelineTests(unittest.TestCase):
    def _make_report(self, output_path):
        document = fitz.open()
        for label in ("PORTADA_ANTIGUA", "CUERPO_1", "CUERPO_2"):
            page = document.new_page()
            page.insert_text((72, 72), label)
        document.save(output_path)
        document.close()

    def test_repeated_image_conversion_preserves_both_outputs(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            image_path = root / "portada.png"
            Image.new("RGB", (600, 800), "navy").save(image_path)
            outputs = root / "outputs"

            first = Path(PdfManager.execute_step(
                "convert", str(image_path), {}, str(outputs)
            ))
            second = Path(PdfManager.execute_step(
                "convert", str(image_path), {}, str(outputs)
            ))

            self.assertEqual(first.name, "portada.pdf")
            self.assertEqual(second.name, "portada_2.pdf")
            self.assertTrue(first.exists())
            self.assertTrue(second.exists())
            self.assertEqual(PdfManager.page_count(str(first)), 1)

    def test_multiple_images_become_pages_in_selected_order(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            portrait = root / "retrato.png"
            landscape = root / "paisaje.jpg"
            Image.new("RGB", (300, 600), "navy").save(portrait)
            Image.new("RGB", (800, 400), "gold").save(landscape)

            output = Path(PdfManager.execute_step(
                "images_to_pdf",
                str(portrait),
                {"extra_files": [str(landscape)]},
                str(root / "outputs"),
            ))

            document = fitz.open(output)
            try:
                self.assertEqual(document.page_count, 2)
                self.assertGreater(document[0].rect.height, document[0].rect.width)
                self.assertGreater(document[1].rect.width, document[1].rect.height)
            finally:
                document.close()

    def test_images_to_pdf_rejects_non_image_sources(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            image_path = root / "portada.png"
            not_image = root / "notas.txt"
            Image.new("RGB", (300, 600), "navy").save(image_path)
            not_image.write_text("contenido", encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "no es una imagen compatible"):
                PdfManager.execute_step(
                    "images_to_pdf",
                    str(image_path),
                    {"extra_files": [str(not_image)]},
                    str(root / "outputs"),
                )

    def test_sequence_can_replace_a_report_cover(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            image_path = root / "portada.png"
            Image.new("RGB", (600, 800), "navy").save(image_path)
            report = root / "informe.pdf"
            self._make_report(report)

            runner = SequenceRunner(work_dir=str(root / "macro_work"))
            runner.add(PdfStep(
                "convert", str(image_path), output_id="portada_nueva"
            ))
            runner.add(PdfStep(
                "delete", str(report), {"pages": [0]}, "cuerpo"
            ))
            runner.add(PdfStep(
                "merge",
                "portada_nueva",
                {"extra_files": ["cuerpo"]},
                "resultado",
            ))
            final_path = root / "informe_final.pdf"

            produced = runner.run(str(final_path))

            self.assertEqual(produced[-1], str(final_path))
            result = fitz.open(final_path)
            try:
                self.assertEqual(result.page_count, 3)
                self.assertIn("CUERPO_1", result[1].get_text())
                self.assertIn("CUERPO_2", result[2].get_text())
            finally:
                result.close()

    def test_sequence_rejects_duplicate_output_ids(self):
        runner = SequenceRunner()
        self.addCleanup(runner.cleanup)
        runner.add(PdfStep("extract", "a.pdf", {"pages": [0]}, "same"))

        with self.assertRaises(SequenceError):
            runner.add(PdfStep("extract", "b.pdf", {"pages": [0]}, "same"))

    def test_automatic_output_id_skips_explicit_ids(self):
        runner = SequenceRunner()
        self.addCleanup(runner.cleanup)
        runner.add(PdfStep("extract", "a.pdf", {"pages": [0]}, "step1"))

        automatic = runner.add(PdfStep("extract", "b.pdf", {"pages": [0]}))

        self.assertEqual(automatic.output_id, "step2")


class MacroTests(unittest.TestCase):
    def _make_report(self, output_path):
        document = fitz.open()
        for label in ("PORTADA_ANTIGUA", "CUERPO_1", "CUERPO_2"):
            page = document.new_page()
            page.insert_text((72, 72), label)
        document.save(output_path)
        document.close()

    def test_monthly_report_macro_replaces_cover(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            cover = root / "portada.png"
            Image.new("RGB", (600, 800), "navy").save(cover)
            report = root / "informe.pdf"
            self._make_report(report)
            runner = MacroRunner(work_dir=str(root / "work"))
            final_output = root / "informe_mensual.pdf"

            final_path, produced = runner.run(
                monthly_report_macro(),
                {"portada": str(cover), "informe": str(report)},
                str(final_output),
            )

            self.assertEqual(final_path, str(final_output))
            self.assertEqual(len(produced), 5)
            converted_cover = fitz.open(produced[0])
            try:
                self.assertEqual(converted_cover.page_count, 1)
            finally:
                converted_cover.close()
            result = fitz.open(final_path)
            try:
                self.assertEqual(result.page_count, 3)
                self.assertNotIn("PORTADA_ANTIGUA", result[0].get_text())
                self.assertIn("CUERPO_1", result[1].get_text())
                self.assertIn("CUERPO_2", result[2].get_text())
            finally:
                result.close()

    def test_monthly_report_macro_preserves_original_pdf_cover_flow(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            cover = root / "portada.pdf"
            cover_document = fitz.open()
            cover_page = cover_document.new_page()
            cover_page.insert_text((72, 72), "PORTADA_NUEVA")
            cover_document.save(cover)
            cover_document.close()
            report = root / "informe.pdf"
            self._make_report(report)

            final_path, produced = MacroRunner(
                work_dir=str(root / "work")
            ).run(
                monthly_report_macro(),
                {"portada": str(cover), "informe": str(report)},
                str(root / "informe_mensual.pdf"),
            )

            self.assertEqual(produced[0], str(cover))
            result = fitz.open(final_path)
            try:
                self.assertEqual(result.page_count, 3)
                self.assertIn("PORTADA_NUEVA", result[0].get_text())
                self.assertIn("CUERPO_1", result[1].get_text())
                self.assertIn("CUERPO_2", result[2].get_text())
            finally:
                result.close()

    @unittest.skipUnless(
        sys.platform == "win32" and PdfManager.word_available(),
        "Microsoft Word is not installed",
    )
    def test_monthly_report_macro_accepts_word_document(self):
        import pythoncom

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            cover = root / "portada.png"
            Image.new("RGB", (600, 800), "navy").save(cover)
            report = root / "informe.docx"
            document = Document()
            document.add_paragraph("PORTADA ANTIGUA")
            document.add_page_break()
            document.add_paragraph("CUERPO WORD 1")
            document.add_page_break()
            document.add_paragraph("CUERPO WORD 2")
            document.save(report)
            runner = MacroRunner(work_dir=str(root / "work"))

            pythoncom.CoInitialize()
            try:
                final_path, _ = runner.run(
                    monthly_report_macro(),
                    {"portada": str(cover), "informe": str(report)},
                    str(root / "informe_mensual.pdf"),
                )
            finally:
                pythoncom.CoUninitialize()

            result = fitz.open(final_path)
            try:
                self.assertEqual(result.page_count, 3)
                self.assertNotIn("PORTADA ANTIGUA", result[0].get_text())
                self.assertIn("CUERPO WORD 1", result[1].get_text())
                self.assertIn("CUERPO WORD 2", result[2].get_text())
            finally:
                result.close()

    def test_macro_store_exports_and_imports_portable_json(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            export_path = root / "informe.dockgen-macro.json"
            store = MacroStore(directory=str(root / "library"))

            store.export(monthly_report_macro(), str(export_path))
            imported = store.import_file(str(export_path))

            self.assertTrue(export_path.exists())
            self.assertNotEqual(imported.macro_id, "informe_mensual")
            self.assertTrue((root / "library").is_dir())
            self.assertEqual(len(store.list_macros()), 2)

    def test_recorded_macro_replaces_paths_with_inputs_and_outputs(self):
        executions = [
            ExecutedPdfStep(
                "convert",
                "C:\\documentos\\informe.docx",
                {},
                "C:\\salida\\informe.pdf",
            ),
            ExecutedPdfStep(
                "delete",
                "C:\\salida\\informe.pdf",
                {"pages": [0]},
                "C:\\salida\\sin_portada.pdf",
            ),
        ]

        macro = MacroRecorder.from_executions(
            "Informe sin portada", executions
        )

        self.assertEqual(len(macro.inputs), 1)
        self.assertTrue(macro.steps[0].source.startswith("$input:"))
        self.assertEqual(
            macro.steps[1].source,
            f"$output:{macro.steps[0].output_id}",
        )


if __name__ == "__main__":
    unittest.main()
