from pathlib import Path

import pandas as pd

from .csv_reader import inspect_csv
from .errors import SpssReadError, UnsupportedDataFormatError
from .excel_reader import inspect_excel, list_excel_sheets
from .json_reader import inspect_json
from .models import ImportResult, TableCandidate
from .word_reader import inspect_word


EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
WORD_EXTENSIONS = {".doc", ".docx"}
JSON_EXTENSIONS = {".json", ".jsonl", ".ndjson"}
CSV_EXTENSIONS = {".csv", ".tsv"}
SUPPORTED_EXTENSIONS = (
    EXCEL_EXTENSIONS | WORD_EXTENSIONS | JSON_EXTENSIONS | CSV_EXTENSIONS | {".sav"}
)


def inspect_data_source(file_path, *, sheet_name=None, from_markers=None, **options):
    path = Path(file_path)
    if not path.is_file():
        raise FileNotFoundError(str(path))
    extension = path.suffix.lower()
    if extension in CSV_EXTENSIONS:
        return inspect_csv(str(path), **options)
    if extension in EXCEL_EXTENSIONS:
        return inspect_excel(str(path), sheet_name=sheet_name)
    if extension in WORD_EXTENSIONS:
        return inspect_word(str(path), from_markers=from_markers)
    if extension in JSON_EXTENSIONS:
        return inspect_json(str(path))
    if extension == ".sav":
        try:
            frame = pd.read_spss(str(path), **options)
        except Exception as error:
            raise SpssReadError(error) from error
        candidate = TableCandidate(frame, path.name, "spss")
        return ImportResult(str(path), "spss", [candidate])
    raise UnsupportedDataFormatError(extension or "(no extension)")


def read_table(file_path, table_index=0, **options):
    result = inspect_data_source(file_path, **options)
    if not result.tables:
        return pd.DataFrame()
    try:
        return result.tables[table_index].data.copy()
    except IndexError as error:
        raise IndexError(
            f"Table index {table_index} is outside the detected table range."
        ) from error
