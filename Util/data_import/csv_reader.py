import csv
import io
from pathlib import Path

import pandas as pd

from .errors import CsvReadError
from .models import ImportResult, TableCandidate


def _decode(raw, requested_encoding=None):
    if requested_encoding:
        try:
            return raw.decode(requested_encoding), requested_encoding
        except (LookupError, UnicodeDecodeError) as error:
            raise CsvReadError(error) from error
    encodings = ["utf-8-sig"]
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in raw[:200]:
        encodings.insert(0, "utf-16")
    encodings.append("cp1252")
    for encoding in encodings:
        try:
            return raw.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    raise CsvReadError("The text encoding could not be detected.")


def _detect_delimiter(text, suffix):
    sample = "\n".join(text.splitlines()[:50])
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return "\t" if suffix == ".tsv" else ","


def inspect_csv(file_path, **options):
    path = Path(file_path)
    try:
        raw = path.read_bytes()
        encoding = options.pop("encoding", None)
        text, detected_encoding = _decode(raw, encoding)
        delimiter = options.pop("delimiter", None)
        separator = options.pop("sep", None)
        separator = delimiter or separator or _detect_delimiter(text, path.suffix.lower())
        options.pop("engine", None)
        frame = pd.read_csv(
            io.StringIO(text),
            sep=separator,
            engine="python",
            **options,
        )
    except (OSError, pd.errors.ParserError, pd.errors.EmptyDataError, ValueError) as error:
        raise CsvReadError(error) from error
    candidate = TableCandidate(
        data=frame,
        name=path.name,
        source_kind="csv",
        metadata={"encoding": detected_encoding, "delimiter": separator},
    )
    return ImportResult(str(path), "csv", [candidate])
