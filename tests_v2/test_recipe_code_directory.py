"""Recipe-code-first directory tests for heterogeneous one-sheet workbooks.

Every workbook created here is synthetic.  The public recipe directory must
work without a standardized ``Main`` sheet: Main metadata may enrich an exact
code lookup, but it is never a prerequisite for finding a code-named source.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

from etch_data_tool.import_service import import_directory
from etch_data_tool.recipe_directory import (
    lookup_recipe_code,
    suggest_recipe_codes,
)


def _portable_path(value: object) -> str:
    """Normalize a stored path for assertions on Windows and POSIX."""
    return str(value or "").replace("\\", "/")


def _write_unknown_one_sheet(path: Path, marker: str) -> None:
    """Write an intentionally nonstandard worksheet with no Recipe-code cell."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Unstructured Notes"
    sheet.append(["Free-form laboratory note", marker, "not a standard template"])
    sheet.append(["arbitrary label", 17.25, "synthetic value"])
    sheet.append(["another label", "mixed text", None])
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def _write_recipe_page(path: Path, recipe_code: str, offset: float = 0.0) -> None:
    """Write one human-facing page with synthetic recipe and response regions."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Recipe Details"
    sheet.append(["Recipe Code", recipe_code])
    sheet.append([])
    sheet.append(["Step", "Synthetic Gas", "Pressure"])
    sheet.append(["S1", 10.0 + offset, 20.0 + offset])
    sheet.append([])
    sheet.append(["Sample", "Synthetic Response"])
    sheet.append(["P1", 30.0 + offset])
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def _write_main(path: Path, recipe_code: str) -> None:
    """Write optional Main metadata for one code."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    sheet.append(["Experiment ID", "RCP code", "Tool ID", "Chamber"])
    sheet.append(["SYN-OPTIONAL-MAIN-001", recipe_code, "TOOL-SYN", "CH-SYN"])
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def _write_integrated_reference(path: Path) -> None:
    """Write one conventional five-sheet workbook beside generic sources."""
    workbook = Workbook()
    main = workbook.active
    main.title = "main"
    main.append(["Experiment ID", "RCP code", "Tool ID", "Chamber"])
    main.append(["SYN-INTEGRATED-001", "STD-REF-01", "TOOL-REF", "CH-REF"])

    model = workbook.create_sheet("tool model")
    model.append(["model", "SYN-MODEL"])
    recipe = workbook.create_sheet("tool RCP")
    recipe.append(["recipe:", "STD-REF-01"])
    recipe.append(["step", "pressure"])
    recipe.append(["S1", 12.0])
    log = workbook.create_sheet("log")
    log.append(["parameter", "t0"])
    log.append(["pressure", 12.0])
    data = workbook.create_sheet("data")
    data.append(["measurement", "sample"])
    data.append(["Synthetic CD", 44.0])
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


@pytest.fixture(scope="module")
def standalone_directory_database(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Import only code-named one-sheet files; deliberately omit Main."""
    root = tmp_path_factory.mktemp("recipe_code_standalone")
    data = root / "input"
    data.mkdir()
    _write_recipe_page(data / "RCP-SOLO.xlsx", "RCP-SOLO")
    _write_unknown_one_sheet(data / "ODD-LAYOUT-77.xlsx", "unrelated marker")
    _write_recipe_page(data / "RCP-1.xlsx", "RCP-1", 1.0)
    _write_recipe_page(data / "RCP-10.xlsx", "RCP-10", 10.0)
    _write_recipe_page(data / "vendor_a" / "RCP-DUP.xlsx", "RCP-DUP", 1.0)
    _write_recipe_page(data / "vendor_b" / "RCP-DUP.xlsx", "RCP-DUP", 2.0)
    for index in range(12):
        code = f"SUG-CODE-{index:02d}"
        _write_unknown_one_sheet(data / f"{code}.xlsx", f"marker {index}")

    database = root / "standalone.db"
    import_directory(data, database)
    return database


@pytest.fixture(scope="module")
def enriched_directory_database(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Import one code source plus optional Main metadata."""
    root = tmp_path_factory.mktemp("recipe_code_enriched")
    data = root / "input"
    data.mkdir()
    _write_main(data / "Main.xlsx", "RCP-ENRICH")
    _write_recipe_page(data / "RCP-ENRICH.xlsx", "RCP-ENRICH")
    database = root / "enriched.db"
    import_directory(data, database)
    return database


@pytest.fixture(scope="module")
def mixed_directory_database(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Import a generic code page beside a conventional integrated workbook."""
    root = tmp_path_factory.mktemp("recipe_code_mixed")
    data = root / "input"
    data.mkdir()
    _write_unknown_one_sheet(data / "MIX-CODE-42.xlsx", "generic source")
    _write_integrated_reference(data / "standardized_reference.xlsx")
    database = root / "mixed.db"
    import_directory(data, database)
    return database


def _source_paths(result: Mapping[str, Any]) -> set[str]:
    """Return normalized relative paths from an exact lookup result."""
    return {
        _portable_path(source.get("relative_path"))
        for source in result.get("sources", [])
    }


def _assert_no_private_trace_fields(value: Any) -> None:
    """Recursively reject database identifiers and hashes from public records."""
    forbidden = {
        "sha256",
        "hash",
        "run_id",
        "sheet_id",
        "artifact_id",
        "artifact_ids",
        "block_id",
        "block_ids",
        "workbook_version_id",
        "source_file_id",
    }
    if isinstance(value, Mapping):
        for key, nested in value.items():
            text = str(key)
            assert not text.startswith("_"), f"private key leaked: {text}"
            assert text.casefold() not in forbidden, f"technical key leaked: {text}"
            _assert_no_private_trace_fields(nested)
    elif isinstance(value, Sequence) and not isinstance(value, (str, bytes, bytearray)):
        for nested in value:
            _assert_no_private_trace_fields(nested)


def test_exact_code_lookup_works_without_main(
    standalone_directory_database: Path,
) -> None:
    """A code-named one-sheet workbook is a first-class directory entry."""
    result = lookup_recipe_code(standalone_directory_database, "RCP-SOLO")

    assert result["found"] is True
    assert result["recipe_code_key"] == "rcp-solo"
    assert result["source_count"] == 1
    assert result["main_entry_count"] == 0
    assert _source_paths(result) == {"RCP-SOLO.xlsx"}


def test_unknown_layout_is_still_found_from_its_filename_code(
    standalone_directory_database: Path,
) -> None:
    """Parsing confidence affects role, not whether an exact filename is findable."""
    result = lookup_recipe_code(standalone_directory_database, "odd-layout-77")

    assert result["found"] is True
    assert result["source_count"] == 1
    assert _source_paths(result) == {"ODD-LAYOUT-77.xlsx"}
    assert result["sources"][0]["sheet_name"] == "Unstructured Notes"


def test_exact_lookup_never_treats_rcp_1_as_rcp_10(
    standalone_directory_database: Path,
) -> None:
    """Exact lookup uses normalized equality, not substring matching."""
    short = lookup_recipe_code(standalone_directory_database, "RCP-1")
    long = lookup_recipe_code(standalone_directory_database, "RCP-10")

    assert _source_paths(short) == {"RCP-1.xlsx"}
    assert _source_paths(long) == {"RCP-10.xlsx"}
    assert "RCP-10.xlsx" not in _source_paths(short)


def test_main_is_optional_enrichment_not_a_lookup_requirement(
    standalone_directory_database: Path,
    enriched_directory_database: Path,
) -> None:
    """Main adds human context while the source index remains code-first."""
    without_main = lookup_recipe_code(standalone_directory_database, "RCP-SOLO")
    with_main = lookup_recipe_code(enriched_directory_database, "RCP-ENRICH")

    assert without_main["found"] is True
    assert without_main["main_entry_count"] == 0
    assert with_main["found"] is True
    assert with_main["source_count"] == 1
    assert with_main["main_entry_count"] == 1
    assert with_main["main_entries"][0]["experiment_id"] == "SYN-OPTIONAL-MAIN-001"


def test_code_first_lookup_remains_available_in_a_mixed_database(
    mixed_directory_database: Path,
) -> None:
    """Presence of standardized runs must not hide generic code-named sources."""
    generic = lookup_recipe_code(mixed_directory_database, "MIX-CODE-42")
    integrated = lookup_recipe_code(mixed_directory_database, "STD-REF-01")

    assert generic["found"] is True
    assert _source_paths(generic) == {"MIX-CODE-42.xlsx"}
    assert integrated["found"] is True
    assert integrated["main_entry_count"] == 1


def test_duplicate_code_sources_are_all_visible_without_a_unique_claim(
    standalone_directory_database: Path,
) -> None:
    """Duplicate exact pages stay visible and are never silently resolved."""
    result = lookup_recipe_code(standalone_directory_database, "RCP-DUP")

    assert result["found"] is True
    assert result["source_count"] == 2
    assert _source_paths(result) == {
        "vendor_a/RCP-DUP.xlsx",
        "vendor_b/RCP-DUP.xlsx",
    }
    assert not any(
        str(source.get("review_status", "")).casefold()
        in {"confirmed", "approved", "unique"}
        for source in result["sources"]
    )


def test_prefix_suggestions_respect_the_requested_cap(
    standalone_directory_database: Path,
) -> None:
    """Broad prefixes provide navigation suggestions without unbounded output."""
    suggestions = suggest_recipe_codes(
        standalone_directory_database,
        "SUG-CODE-",
        limit=4,
    )

    assert len(suggestions) == 4
    assert all(item["recipe_code"].startswith("SUG-CODE-") for item in suggestions)
    assert len({item["recipe_code_key"] for item in suggestions}) == 4


def test_public_recipe_directory_records_do_not_leak_internal_trace_fields(
    enriched_directory_database: Path,
) -> None:
    """Engineer-facing records omit hashes and internal database identifiers."""
    lookup = lookup_recipe_code(enriched_directory_database, "RCP-ENRICH")
    suggestions = suggest_recipe_codes(enriched_directory_database, "RCP-", limit=10)

    _assert_no_private_trace_fields(lookup)
    _assert_no_private_trace_fields(suggestions)


def test_streamlit_exact_code_search_opens_a_source_without_main(tmp_path: Path) -> None:
    """The primary UI must show a code source even when Main is completely absent."""
    from streamlit.testing.v1 import AppTest

    data = tmp_path / "input"
    data.mkdir()
    _write_unknown_one_sheet(data / "UI-CODE-88.xlsx", "source without Main")
    database = tmp_path / "ui_code.db"
    import_directory(data, database)
    app_path = Path(__file__).parents[1] / "src" / "etch_data_tool" / "app.py"

    app = AppTest.from_file(str(app_path), default_timeout=20).run()
    app.sidebar.text_input[0].set_value(str(database)).run()
    search_input = next(
        item for item in app.text_input if item.label == "搜尋 Recipe code 或 main 資訊"
    )
    search_input.set_value("UI-CODE-88")
    next(item for item in app.button if item.label == "搜尋").click().run()

    assert not app.exception
    assert any(item.value == "Recipe code 相關來源" for item in app.subheader)
    assert any(
        "沒有 Main 不影響來源查詢" in item.value
        for item in app.caption
    )
