from __future__ import annotations
import re
import unicodedata
from typing import Any
from openpyxl.utils import get_column_letter
from .config import load_yaml
from .models import Block, ExtractedField

UNIT = re.compile(r"(?:\(([^)]+)\)|\[([^]]+)\]|_([a-zA-Z°μ]+))\s*$")

def _clean(name: Any) -> tuple[str, str | None]:
    text = unicodedata.normalize("NFKC", str(name)).strip().replace("\n", " ")
    match = UNIT.search(text); unit = next((g for g in match.groups() if g), None) if match else None
    if match: text = text[:match.start()].strip(" _-")
    return re.sub(r"[\s/_-]+", " ", text).strip(), unit

def _mapping(name: str, config_dir=None) -> str:
    dictionary = load_yaml("field_dictionary.yaml", config_dir).get("fields", {})
    key = re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", name.lower())
    for standard, spec in dictionary.items():
        candidates = [standard, *spec.get("aliases", [])]
        if key in {re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", str(x).lower()) for x in candidates}: return standard
    return name.lower().replace(" ", "_")

def _is_configured_field(name: str, config_dir=None) -> bool:
    dictionary = load_yaml("field_dictionary.yaml", config_dir).get("fields", {})
    key = re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", name.lower())
    return any(
        key in {re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", str(candidate).lower())
                for candidate in [standard, *spec.get("aliases", [])]}
        for standard, spec in dictionary.items()
    )

def _dtype(value: Any) -> str:
    if value in (None,"","N/A","-"): return "missing"
    return "number" if isinstance(value,(int,float)) and not isinstance(value,bool) else "text"

def extract_fields(block: Block, config_dir=None) -> list[ExtractedField]:
    """Extract key-value, header-row, vertical-record, multi-header and before/after layouts."""
    matrix = block.matrix
    row_offset = 0
    if matrix and matrix[0] and "SYNTHETIC TEST DATA" in str(matrix[0][0]):
        matrix = matrix[1:]
        row_offset = 1
    if not matrix: return []
    width=max((len(r) for r in matrix),default=0)
    first=[v for v in matrix[0] if v not in (None,"")]
    rule="header_row"
    first_row_looks_like_two_headers = False
    if width == 2 and len(matrix[0]) >= 2:
        mapped_headers = []
        for value in matrix[0][:2]:
            cleaned, _ = _clean(value)
            mapped_headers.append(_is_configured_field(cleaned, config_dir))
        first_row_looks_like_two_headers = all(mapped_headers)
    if width == 2 and not first_row_looks_like_two_headers and len(matrix)>=2 and sum(len([v for v in row if v not in (None,"")])>=2 for row in matrix)>=2:
        rule="key_value"
    elif len(matrix)>=3 and all(len(r)>0 for r in matrix) and sum(isinstance(r[0],str) for r in matrix[1:])>=2:
        rule="vertical_record" if len(first)<=2 else "header_row"
    if any("before" in str(v).lower() for v in first) and any("after" in str(v).lower() for v in first): rule="before_after"
    first_row_blanks = [index for index, value in enumerate(matrix[0]) if value in (None, "")]
    internal_blanks = [index for index in first_row_blanks if index > 0]
    if len(matrix)>=2 and internal_blanks and len([v for v in matrix[1] if v not in (None,"")])>=2:
        rule="multi_level_header"
    records=[]
    def add(raw_name,value,row,col,confidence=.82):
        name,unit=_clean(raw_name); normalized=_mapping(name,config_dir)
        records.append(ExtractedField(str(raw_name),normalized,value,None if value in ("N/A","-") else value,unit,unit,
            _dtype(value),block.file_name,block.sheet_name,block.block_id,f"{get_column_letter(block.start_column+col)}{block.start_row+row+row_offset}",rule,confidence,"review" if normalized==name.lower().replace(' ','_') or value in ("N/A","-") else "suggested"))
    if rule=="key_value":
        for r,row in enumerate(matrix):
            if len(row)>=2 and row[0] not in (None,""): add(row[0],row[1],r,1)
    else:
        header_row=1 if rule=="multi_level_header" else 0
        headers=[value if value not in (None, "") else f"unnamed_column_{index + 1}"
                 for index, value in enumerate(matrix[header_row])]
        for r,row in enumerate(matrix[header_row+1:],header_row+1):
            for c,header in enumerate(headers):
                if header not in (None,"") and c<len(row): add(header,row[c],r,c)
    return records
