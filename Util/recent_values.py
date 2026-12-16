"""Ultimos valores usados en cada espacio, guardados entre sesiones."""
import json
import os
from pathlib import Path

LIMIT = 5


def default_path():
    base = os.environ.get("APPDATA") or os.environ.get(
        "XDG_DATA_HOME", str(Path.home() / ".local" / "share")
    )
    return Path(base) / "DockGen" / "recientes.json"


class RecentValues:
    def __init__(self, path=None):
        self.path = Path(path) if path else default_path()

    def _load(self):
        try:
            with open(self.path, "r", encoding="utf-8") as file:
                data = json.load(file)
        except (OSError, ValueError):
            return {}
        return data if isinstance(data, dict) else {}

    def get(self, name):
        """Del mas reciente al mas antiguo."""
        return list(self._load().get(name, []))

    def remember(self, values):
        """Pone cada {espacio: valor} al frente de su lista."""
        data = self._load()
        for name, value in values.items():
            older = [item for item in data.get(name, []) if item != value]
            data[name] = [value, *older][:LIMIT]
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary = self.path.with_suffix(".tmp")
        with open(temporary, "w", encoding="utf-8") as file:
            json.dump(data, file, ensure_ascii=False, indent=2)
        os.replace(temporary, self.path)
