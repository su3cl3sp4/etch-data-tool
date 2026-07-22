from pathlib import Path
from typing import Any
from functools import lru_cache
import yaml

def default_config_dir() -> Path:
    return Path(__file__).resolve().parents[2] / "config"

@lru_cache(maxsize=64)
def _load_yaml_cached(path_text: str, modified_ns: int) -> dict[str, Any]:
    del modified_ns  # The timestamp is part of the cache key so internal edits reload automatically.
    path = Path(path_text)
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def load_yaml(name: str, config_dir: Path | None = None) -> dict[str, Any]:
    """Load local configuration once per file version instead of once per extracted cell."""
    path = ((config_dir or default_config_dir()) / name).resolve()
    return _load_yaml_cached(str(path), path.stat().st_mtime_ns)
