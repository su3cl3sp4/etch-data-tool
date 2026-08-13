from __future__ import annotations

from pathlib import Path
from typing import Any

from .database import existing_hashes, import_result
from .pipeline import inspect_directory


def import_directory(input_dir: Path, database: Path) -> tuple[dict[str, Any], dict[str, Any]]:
    """Run an incremental import, parsing only unseen file contents."""
    known = existing_hashes(database)
    result = inspect_directory(input_dir, skip_file_hashes=known)
    report = import_result(result, database, input_dir)
    return result, report
