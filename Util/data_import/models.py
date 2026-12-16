from dataclasses import dataclass, field
from typing import Any, Optional

import pandas as pd


@dataclass
class TableCandidate:
    data: pd.DataFrame
    name: str
    source_kind: str
    sheet_name: Optional[str] = None
    cell_range: Optional[str] = None
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass
class ImportResult:
    path: str
    source_kind: str
    tables: list[TableCandidate] = field(default_factory=list)
    sheets: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
