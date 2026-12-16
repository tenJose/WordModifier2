from pathlib import Path

import pandas as pd

from Util.data_import import (
    inspect_data_source,
    list_excel_sheets,
    read_table,
)
from Util.data_import.service import EXCEL_EXTENSIONS, WORD_EXTENSIONS


class DataProcess:
    def __init__(self, file_path):
        self.file_path = file_path

    @staticmethod
    def inspect(file_path, **kwargs):
        return inspect_data_source(file_path, **kwargs)

    @staticmethod
    def get_sheet_names(file_path):
        return list_excel_sheets(file_path)

    @staticmethod
    def read_table(file_path, table_index=0, **kwargs):
        return read_table(file_path, table_index=table_index, **kwargs)

    @staticmethod
    def get_data(file_path, **kwargs):
        extension = Path(file_path).suffix.lower()
        from_markers = kwargs.pop("from_markers", None)
        sheet_name = kwargs.pop("sheet_name", None)
        table_index = kwargs.pop("table_index", 0)

        if extension in EXCEL_EXTENSIONS and any(
            key in kwargs for key in ("skiprows", "header", "usecols", "nrows")
        ):
            return pd.read_excel(
                file_path,
                sheet_name=sheet_name or 0,
                **kwargs,
            )

        result = inspect_data_source(
            file_path,
            sheet_name=sheet_name,
            from_markers=from_markers,
            **kwargs,
        )
        if extension in WORD_EXTENSIONS:
            return [candidate.data.copy() for candidate in result.tables]
        if not result.tables:
            return pd.DataFrame()
        try:
            return result.tables[table_index].data.copy()
        except IndexError as error:
            raise IndexError(
                f"Table index {table_index} is outside the detected table range."
            ) from error
