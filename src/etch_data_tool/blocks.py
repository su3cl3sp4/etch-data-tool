from __future__ import annotations
from typing import Any
from openpyxl.utils.cell import range_boundaries
from .config import load_yaml
from .models import Block, ImageInfo

def _nonempty(value: Any) -> bool:
    return value not in (None, "")

def _components(matrix: list[list[Any]]) -> list[set[tuple[int, int]]]:
    cells = {(r, c) for r, row in enumerate(matrix) for c, value in enumerate(row) if _nonempty(value)}
    components = []
    while cells:
        seed = cells.pop(); component = {seed}; stack = [seed]
        while stack:
            r, c = stack.pop()
            for neighbor in ((r-1,c),(r+1,c),(r,c-1),(r,c+1)):
                if neighbor in cells:
                    cells.remove(neighbor); component.add(neighbor); stack.append(neighbor)
        components.append(component)
    return components

def _classify(matrix: list[list[Any]], title: str, config_dir=None) -> tuple[str, float, list[str], str]:
    rules = load_yaml("process_keywords.yaml", config_dir).get("block_types", {})
    haystack = " ".join(str(v).lower() for row in matrix for v in row if _nonempty(v)) + " " + title.lower()
    matches: list[tuple[str, list[str]]] = []
    for block_type, keywords in rules.items():
        found = [word for word in keywords if word.lower() in haystack]
        if found: matches.append((block_type, found))
    if not matches: return "unknown", .25, [], "no configured keyword matched"
    best = max(matches, key=lambda item: len(item[1]))
    return best[0], min(.95, .55 + .1 * len(best[1])), best[1], "configured keyword match"

def detect_blocks(
    file_name: str,
    sheet_name: str,
    matrix: list[list[Any]],
    images: list[ImageInfo],
    config_dir=None,
    merged_ranges: list[str] | None = None,
) -> list[Block]:
    """Detect non-empty connected regions; unknown regions are retained."""
    blocks = []
    for index, component in enumerate(sorted(_components(matrix), key=lambda x: min(x)), 1):
        if len(component) < 2: continue
        rows = [p[0] for p in component]; cols = [p[1] for p in component]
        r1,r2,c1,c2=min(rows),max(rows),min(cols),max(cols)
        data = [[matrix[r][c] if r < len(matrix) and c < len(matrix[r]) else None for c in range(c1,c2+1)] for r in range(r1,r2+1)]
        predicted, confidence, matched, reason = _classify(data, sheet_name, config_dir)
        near = any(img.row is not None and r1 <= img.row-1 <= r2+2 and img.column is not None and c1 <= img.column-1 <= c2+2 for img in images)
        relevant_merges = []
        for merged_range in merged_ranges or []:
            min_col, min_row, max_col, max_row = range_boundaries(merged_range)
            if not (max_row < r1 + 1 or min_row > r2 + 1 or max_col < c1 + 1 or min_col > c2 + 1):
                relevant_merges.append(merged_range)
        blocks.append(Block(f"{sheet_name}-B{index:03d}",file_name,sheet_name,r1+1,r2+1,c1+1,c2+1,data,
                            "orthogonal_nonempty_connectivity",predicted,confidence,matched,reason,near,
                            predicted=="unknown" or confidence<.65,relevant_merges))
    return blocks
