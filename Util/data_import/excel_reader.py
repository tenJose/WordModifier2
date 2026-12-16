from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

from .errors import ExcelReadError
from .models import ImportResult
from .table_detection import (
    CellRegion,
    candidate_from_matrix,
    detect_sparse_regions,
    is_empty,
)


LINKS_SHEET = "_DockGen"


def _open_workbook(file_path, read_only=False):
    try:
        return load_workbook(
            filename=file_path,
            read_only=read_only,
            data_only=True,
            keep_links=False,
        )
    except Exception as error:
        raise ExcelReadError(error) from error


def list_excel_sheets(file_path):
    workbook = _open_workbook(file_path, read_only=True)
    try:
        return [
            worksheet.title for worksheet in workbook.worksheets
            if worksheet.title != LINKS_SHEET
        ]
    finally:
        workbook.close()


def _matrix_for_region(worksheet, region):
    return [
        [
            worksheet.cell(row=row, column=column).value
            for column in range(region.min_column, region.max_column + 1)
        ]
        for row in range(region.min_row, region.max_row + 1)
    ]


def _inside_region(row, column, region):
    return (
        region.min_row <= row <= region.max_row
        and region.min_column <= column <= region.max_column
    )


def inspect_excel(file_path, sheet_name=None):
    path = Path(file_path)
    workbook = _open_workbook(str(path))
    try:
        sheets = [
            worksheet.title for worksheet in workbook.worksheets
            if worksheet.title != LINKS_SHEET
        ]
        if not sheets:
            raise ExcelReadError("The workbook does not contain worksheets.")
        selected_sheet = sheet_name or sheets[0]
        if selected_sheet not in sheets:
            raise ExcelReadError(f"Worksheet not found: {selected_sheet}")
        worksheet = workbook[selected_sheet]
        candidates = []
        defined_regions = []

        for defined_table in worksheet.tables.values():
            min_column, min_row, max_column, max_row = range_boundaries(
                defined_table.ref
            )
            region = CellRegion(min_row, min_column, max_row, max_column)
            defined_regions.append(region)
            candidate = candidate_from_matrix(
                _matrix_for_region(worksheet, region),
                name=defined_table.displayName,
                source_kind="excel_table",
                sheet_name=selected_sheet,
                region=region,
                header_row=0,
                metadata={"defined_table": True},
            )
            if candidate is not None and not candidate.data.empty:
                candidates.append(candidate)

        cells = []
        for cell in worksheet._cells.values():
            if is_empty(cell.value):
                continue
            if any(
                _inside_region(cell.row, cell.column, region)
                for region in defined_regions
            ):
                continue
            cells.append((cell.row, cell.column, cell.value))

        detected_regions = detect_sparse_regions(cells)
        for index, region in enumerate(detected_regions, start=1):
            candidate = candidate_from_matrix(
                _matrix_for_region(worksheet, region),
                name=f"detected_table_{index}",
                source_kind="excel_region",
                sheet_name=selected_sheet,
                region=region,
                metadata={"defined_table": False},
            )
            if candidate is not None and not candidate.data.empty:
                candidates.append(candidate)

        return ImportResult(
            str(path),
            "excel",
            candidates,
            sheets=sheets,
        )
    except ExcelReadError:
        raise
    except Exception as error:
        raise ExcelReadError(error) from error
    finally:
        workbook.close()
