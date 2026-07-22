from __future__ import annotations
from dataclasses import asdict, dataclass, field
from typing import Any

@dataclass
class ImageInfo:
    anchor: str
    row: int | None
    column: int | None
    width_px: float
    height_px: float
    format: str

@dataclass
class SheetProfile:
    file_name: str
    sheet_name: str
    max_row: int
    max_column: int
    non_empty_cells: int
    blank_ratio: float
    numeric_ratio: float
    text_ratio: float
    date_ratio: float
    formula_count: int
    merged_range_count: int
    image_count: int
    likely_headers: list[int]
    likely_block_count: int = 0

@dataclass
class Block:
    block_id: str
    file_name: str
    sheet_name: str
    start_row: int
    end_row: int
    start_column: int
    end_column: int
    matrix: list[list[Any]]
    detection_rule: str
    predicted_type: str
    confidence_score: float
    matched_keywords: list[str] = field(default_factory=list)
    classification_reason: str = ""
    near_image: bool = False
    requires_review: bool = False
    merged_ranges: list[str] = field(default_factory=list)

@dataclass
class ExtractedField:
    raw_field_name: str
    normalized_field_name: str
    raw_value: Any
    normalized_value: Any
    raw_unit: str | None
    normalized_unit: str | None
    data_type: str
    field_role: str
    file_name: str
    sheet_name: str
    block_id: str
    cell_coordinate: str
    value_origin_coordinate: str
    source_row: int
    extraction_rule: str
    confidence_score: float
    review_status: str

def rows(items: list[Any]) -> list[dict[str, Any]]:
    return [asdict(item) for item in items]
