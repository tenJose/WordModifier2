from dataclasses import dataclass
from math import ceil
from typing import Iterable

import pandas as pd

from .models import TableCandidate


@dataclass(frozen=True)
class CellRegion:
    min_row: int
    min_column: int
    max_row: int
    max_column: int


def is_empty(value):
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    try:
        missing = pd.isna(value)
    except (TypeError, ValueError):
        return False
    try:
        return bool(missing)
    except (TypeError, ValueError):
        return False


def _consecutive_groups(numbers: Iterable[int]):
    ordered = sorted(set(numbers))
    if not ordered:
        return []
    groups = []
    start = previous = ordered[0]
    for number in ordered[1:]:
        if number != previous + 1:
            groups.append((start, previous))
            start = number
        previous = number
    groups.append((start, previous))
    return groups


def detect_sparse_regions(cells):
    occupied = {
        (int(row), int(column))
        for row, column, value in cells
        if not is_empty(value)
    }
    regions = []
    for row_start, row_end in _consecutive_groups(row for row, _ in occupied):
        row_band = {
            (row, column)
            for row, column in occupied
            if row_start <= row <= row_end
        }
        for column_start, column_end in _consecutive_groups(
            column for _, column in row_band
        ):
            column_band = {
                (row, column)
                for row, column in row_band
                if column_start <= column <= column_end
            }
            for subrow_start, subrow_end in _consecutive_groups(
                row for row, _ in column_band
            ):
                regions.append(CellRegion(
                    subrow_start,
                    column_start,
                    subrow_end,
                    column_end,
                ))
    return regions


def _normalise_matrix(matrix):
    rows = [list(row) for row in matrix]
    width = max((len(row) for row in rows), default=0)
    return [row + [None] * (width - len(row)) for row in rows]


def _trim_matrix(matrix):
    rows = _normalise_matrix(matrix)
    top_offset = 0
    while rows and all(is_empty(value) for value in rows[0]):
        rows.pop(0)
        top_offset += 1
    while rows and all(is_empty(value) for value in rows[-1]):
        rows.pop()
    if not rows:
        return [], 0, 0
    occupied_columns = [
        index
        for index in range(len(rows[0]))
        if any(not is_empty(row[index]) for row in rows)
    ]
    if not occupied_columns:
        return [], 0, 0
    left, right = occupied_columns[0], occupied_columns[-1]
    return [row[left:right + 1] for row in rows], top_offset, left


def _infer_header_row(rows):
    if len(rows) < 2:
        return 0
    counts = [sum(not is_empty(value) for value in row) for row in rows]
    maximum = max(counts, default=0)
    if maximum <= 1:
        return 0
    threshold = max(2, ceil(maximum * 0.6))
    for index, count in enumerate(counts[:-1]):
        if count < threshold:
            continue
        if any(later_count > 0 for later_count in counts[index + 1:]):
            return index
    return 0


def _headers_from_row(row):
    headers = []
    counts = {}
    for index, value in enumerate(row, start=1):
        base = str(value).strip() if not is_empty(value) else f"Column_{index}"
        counts[base] = counts.get(base, 0) + 1
        headers.append(
            base if counts[base] == 1 else f"{base}_{counts[base]}"
        )
    return headers


def _column_name(number):
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result or "A"


def region_to_range(region):
    return (
        f"{_column_name(region.min_column)}{region.min_row}:"
        f"{_column_name(region.max_column)}{region.max_row}"
    )


def candidate_from_matrix(
    matrix,
    *,
    name,
    source_kind,
    sheet_name=None,
    region=None,
    header_row=None,
    metadata=None,
):
    rows, top_offset, left_offset = _trim_matrix(matrix)
    if not rows:
        return None
    header_index = _infer_header_row(rows) if header_row is None else header_row
    header_index = max(0, min(int(header_index), len(rows) - 1))
    headers = _headers_from_row(rows[header_index])
    data_rows = [
        row
        for row in rows[header_index + 1:]
        if any(not is_empty(value) for value in row)
    ]
    frame = pd.DataFrame(data_rows, columns=headers)
    cell_range = None
    if region is not None:
        adjusted_region = CellRegion(
            region.min_row + top_offset + header_index,
            region.min_column + left_offset,
            region.max_row,
            region.max_column,
        )
        cell_range = region_to_range(adjusted_region)
    details = dict(metadata or {})
    details["header_row_offset"] = header_index
    return TableCandidate(
        data=frame,
        name=name,
        source_kind=source_kind,
        sheet_name=sheet_name,
        cell_range=cell_range,
        metadata=details,
    )
