from pathlib import Path
from typing import Any
import yaml

def default_config_dir() -> Path:
    return Path(__file__).resolve().parents[2] / "config"

def load_yaml(name: str, config_dir: Path | None = None) -> dict[str, Any]:
    path = (config_dir or default_config_dir()) / name
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}

