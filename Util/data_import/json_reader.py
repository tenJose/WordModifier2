import json
from pathlib import Path

import pandas as pd

from .errors import JsonReadError
from .models import ImportResult, TableCandidate
from .table_detection import candidate_from_matrix


def _load_json(file_path):
    try:
        raw = Path(file_path).read_bytes()
    except OSError as error:
        raise JsonReadError(error) from error
    encodings = ["utf-8-sig", "cp1252"]
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in raw[:200]:
        encodings.insert(0, "utf-16")
    decoded = None
    for encoding in encodings:
        try:
            decoded = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        raise JsonReadError("The JSON text encoding could not be detected.")
    try:
        return json.loads(decoded)
    except json.JSONDecodeError as regular_error:
        records = []
        try:
            for line in decoded.splitlines():
                if line.strip():
                    records.append(json.loads(line))
        except json.JSONDecodeError:
            raise JsonReadError(
                f"Line {regular_error.lineno}, column {regular_error.colno}: "
                f"{regular_error.msg}"
            ) from regular_error
        if records:
            return records
        raise JsonReadError(regular_error) from regular_error


def _is_scalar(value):
    return value is None or isinstance(value, (str, int, float, bool))


def _path(parent, child):
    if isinstance(child, int):
        return f"{parent}[{child}]"
    return f"{parent}.{child}" if parent != "$" else f"$.{child}"


def _candidate(frame, name, kind="json"):
    return TableCandidate(frame, name, kind, metadata={"json_path": name})


def _discover(value, current_path, candidates):
    if isinstance(value, dict):
        if (
            "schema" in value
            and isinstance(value.get("data"), list)
            and all(isinstance(item, dict) for item in value["data"])
        ):
            candidates.append(_candidate(
                pd.json_normalize(value["data"]),
                current_path,
            ))
            return
        if {
            "columns",
            "data",
        }.issubset(value) and isinstance(value["columns"], list) and isinstance(
            value["data"], list
        ):
            try:
                candidates.append(_candidate(
                    pd.DataFrame(value["data"], columns=value["columns"]),
                    current_path,
                ))
                return
            except (TypeError, ValueError):
                pass

        if value and all(_is_scalar(item) for item in value.values()):
            candidates.append(_candidate(pd.DataFrame([value]), current_path))
            return

        if value and all(
            isinstance(item, list) and all(_is_scalar(cell) for cell in item)
            for item in value.values()
        ):
            lengths = {len(item) for item in value.values()}
            if len(lengths) == 1:
                candidates.append(_candidate(pd.DataFrame(value), current_path))
                return

        if value and all(isinstance(item, dict) for item in value.values()):
            try:
                frame = pd.DataFrame.from_dict(value, orient="index")
                frame.index.name = "key"
                candidates.append(_candidate(frame.reset_index(), current_path))
                return
            except (TypeError, ValueError):
                pass

        for key, child in value.items():
            if isinstance(child, (dict, list)):
                _discover(child, _path(current_path, key), candidates)
        return

    if isinstance(value, list):
        if not value:
            return
        if all(isinstance(item, dict) for item in value):
            try:
                candidates.append(_candidate(pd.json_normalize(value), current_path))
                return
            except (TypeError, ValueError):
                pass
        if all(isinstance(item, (list, tuple)) for item in value):
            candidate = candidate_from_matrix(
                value,
                name=current_path,
                source_kind="json_matrix",
                header_row=0,
                metadata={"json_path": current_path},
            )
            if candidate is not None:
                candidates.append(candidate)
            return
        if all(_is_scalar(item) for item in value):
            candidates.append(_candidate(pd.DataFrame({"value": value}), current_path))
            return
        for index, child in enumerate(value):
            if isinstance(child, (dict, list)):
                _discover(child, _path(current_path, index), candidates)


def inspect_json(file_path):
    path = Path(file_path)
    value = _load_json(str(path))
    candidates = []
    try:
        _discover(value, "$", candidates)
    except Exception as error:
        raise JsonReadError(error) from error
    return ImportResult(str(path), "json", candidates)
