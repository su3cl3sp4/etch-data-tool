"""Regression tests for a Main index linked to code-named one-sheet files.

All workbooks in this module are synthetic.  The assertions intentionally cover
the public engineer workflow instead of database implementation details:

* a stand-alone Main worksheet remains searchable;
* an exact recipe code resolves to the correct source workbook;
* prefix-like recipe codes never collide;
* duplicate exact candidates fail closed and require review; and
* generic source-sheet search remains available beside standardized data.
"""

from __future__ import annotations

from pathlib import Path
from typing import Iterable

import pytest
from openpyxl import Workbook

from etch_data_tool.engineer_workflow import (
    build_xy_export,
    search_source_sheets,
    search_standardized_runs,
    standardized_run_detail,
    xy_variable_catalog,
)
from etch_data_tool.database import connect_database, import_result
from etch_data_tool.import_service import import_directory
from etch_data_tool.pipeline import inspect_directory


MAIN_RUNS = (
    ("SYN-MAIN-001", "RCP-1", "CH-SYN-A"),
    ("SYN-MAIN-002", "RCP-10", "CH-SYN-A"),
    ("SYN-MAIN-003", "RCP-ALPHA", "CH-SYN-B"),
)


def _portable_path(value: object) -> str:
    """Normalize stored relative paths for assertions on Windows and POSIX."""
    return str(value or "").replace("\\", "/")


def _write_main_only(
    path: Path,
    rows: Iterable[tuple[str, str, str]],
) -> None:
    """Create a one-sheet synthetic experiment index with no embedded details."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    sheet.append(
        [
            "Experiment ID",
            "RCP code",
            "Tool ID",
            "Chamber",
            "Purpose of RCP",
        ]
    )
    for experiment_id, recipe_code, chamber in rows:
        sheet.append(
            [
                experiment_id,
                recipe_code,
                "TOOL-SYN-01",
                chamber,
                "FICTIONAL REGRESSION TEST ONLY",
            ]
        )
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def _write_one_sheet_detail(path: Path, recipe_code: str, offset: float) -> None:
    """Create one worksheet containing separate recipe and measurement regions."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Recipe and Data"

    # Keep metadata and the parameter table as separate connected regions.  They
    # are two sections of one human-facing page, not duplicate candidate files.
    sheet.append(["Recipe Code", recipe_code, None, "Synthetic values only"])
    sheet.append([])
    sheet.append(["Step", "N2 (sccm)", "Pressure (mTorr)", "Instruction"])
    sheet.append(["SYN-STEP-1", 20.0 + offset, 10.0 + offset, "Prepare fictional input"])
    sheet.append(["SYN-STEP-2", 35.0 + offset, 15.0 + offset, "Record fictional response"])
    sheet.append([])
    sheet.append([])

    # The second connected region is TEM-like numeric data.  Keeping both
    # regions on one sheet reproduces a common mixed Recipe/Data workbook.
    sheet.append(["Sample ID", "Top CD (nm)", "Bottom CD (nm)", "TEM Note"])
    sheet.append([f"{recipe_code}-S1", 50.0 + offset, 61.0 + offset, "synthetic image omitted"])
    sheet.append([f"{recipe_code}-S2", 51.0 + offset, 62.0 + offset, "synthetic image omitted"])

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def _write_integrated_standard(path: Path) -> None:
    """Create a minimal valid five-sheet standardized workbook for mixed-mode tests."""
    workbook = Workbook()
    main = workbook.active
    main.title = "main"
    main.append(["Experiment ID", "RCP code", "Tool model", "Tool ID", "Chamber"])
    main.append(["SYN-STD-001", "STD-RCP-77", "MODEL-SYN", "TOOL-SYN-77", "CH-SYN-Z"])

    model = workbook.create_sheet("tool model")
    model.append(["Synthetic model name", "MODEL-SYN"])
    model.append(["pressure range", "0-100 mTorr"])

    recipe = workbook.create_sheet("tool RCP")
    recipe.append(["recipe:", "STD-RCP-77"])
    recipe.append(["step", "pressure (mTorr)", "N2 (sccm)"])
    recipe.append(["SYN-STEP", 22.0, 44.0])

    log = workbook.create_sheet("log")
    log.append(["SYN-LOG-001"])
    log.append([None, "rule", "t0", "t1"])
    log.append(["pressure (mTorr)", "synthetic", 21.0, 22.0])

    data = workbook.create_sheet("data")
    data.append([None, "SYN-STD-S1", "SYN-STD-S2"])
    data.append(["site", "center", "edge"])
    data.append(["Top CD (nm)", 70.0, 71.0])

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


@pytest.fixture(scope="module")
def mixed_directory_database(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Import Main + three linked files + one unrelated standard workbook."""
    root = tmp_path_factory.mktemp("cross_file_directory")
    data = root / "input"
    data.mkdir()
    _write_main_only(data / "Main.xlsx", MAIN_RUNS)
    for offset, (_experiment_id, recipe_code, _chamber) in enumerate(MAIN_RUNS, 1):
        _write_one_sheet_detail(data / f"{recipe_code}.xlsx", recipe_code, float(offset))
    _write_integrated_standard(data / "standardized_reference.xlsx")

    database = root / "cross_file_directory.db"
    import_directory(data, database)
    return database


@pytest.fixture(scope="module")
def ambiguous_directory_database(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Import one Main run with two equally exact code-named candidates."""
    root = tmp_path_factory.mktemp("cross_file_ambiguous")
    data = root / "input"
    data.mkdir()
    _write_main_only(data / "Main.xlsx", [("SYN-DUP-001", "RCP-DUP", "CH-SYN-D")])
    _write_one_sheet_detail(data / "vendor_a" / "RCP-DUP.xlsx", "RCP-DUP", 1.0)
    _write_one_sheet_detail(data / "vendor_b" / "RCP-DUP.xlsx", "RCP-DUP", 2.0)

    database = root / "cross_file_ambiguous.db"
    import_directory(data, database)
    return database


def _main_run(database: Path, recipe_code: str) -> dict[str, object]:
    """Return exactly one Main-index run for a complete recipe-code search."""
    matches = [
        row
        for row in search_standardized_runs(database, recipe_code)
        if row.get("recipe_code") == recipe_code
        and str(row.get("experiment_id") or "").startswith("SYN-MAIN-")
    ]
    assert len(matches) == 1, f"expected one Main run for {recipe_code}, got {matches}"
    return matches[0]


def test_main_only_sheet_exposes_all_three_searchable_runs(
    mixed_directory_database: Path,
) -> None:
    """A stand-alone Main workbook must not require embedded detail worksheets."""
    found = {
        (row["experiment_id"], row["recipe_code"])
        for row in search_standardized_runs(mixed_directory_database, "SYN-MAIN-")
    }
    assert found == {
        ("SYN-MAIN-001", "RCP-1"),
        ("SYN-MAIN-002", "RCP-10"),
        ("SYN-MAIN-003", "RCP-ALPHA"),
    }


@pytest.mark.parametrize("recipe_code", ["RCP-1", "RCP-10", "RCP-ALPHA"])
def test_each_main_run_links_to_the_exact_code_named_workbook(
    mixed_directory_database: Path,
    recipe_code: str,
) -> None:
    """A unique exact code candidate becomes the run's confirmed source link."""
    run = _main_run(mixed_directory_database, recipe_code)
    detail = standardized_run_detail(mixed_directory_database, int(run["_run_id"]))

    assert detail is not None
    related = detail.get("related_sources", [])
    assert len(related) == 1
    source = related[0]
    assert _portable_path(source["relative_path"]) == f"{recipe_code}.xlsx"
    assert source["source_sheet"] == "Recipe and Data"
    assert source["review_status"] == "confirmed"
    assert "exact" in str(source["match_method"]).casefold()


def test_recipe_code_prefixes_do_not_collide(
    mixed_directory_database: Path,
) -> None:
    """RCP-1 must neither return nor link the distinct code RCP-10."""
    search_rows = search_standardized_runs(mixed_directory_database, "RCP-1")
    main_codes = {
        row["recipe_code"]
        for row in search_rows
        if str(row.get("experiment_id") or "").startswith("SYN-MAIN-")
    }
    assert main_codes == {"RCP-1"}

    run = _main_run(mixed_directory_database, "RCP-1")
    detail = standardized_run_detail(mixed_directory_database, int(run["_run_id"]))
    assert detail is not None
    linked_paths = {
        _portable_path(item["relative_path"])
        for item in detail.get("related_sources", [])
    }
    assert linked_paths == {"RCP-1.xlsx"}
    assert "RCP-10.xlsx" not in linked_paths


def test_duplicate_exact_candidates_are_not_arbitrarily_selected(
    ambiguous_directory_database: Path,
) -> None:
    """Two equally exact filenames remain visible candidates and fail closed."""
    rows = search_standardized_runs(ambiguous_directory_database, "RCP-DUP")
    assert len(rows) == 1
    detail = standardized_run_detail(
        ambiguous_directory_database,
        int(rows[0]["_run_id"]),
    )

    assert detail is not None
    related = detail.get("related_sources", [])
    assert {_portable_path(item["relative_path"]) for item in related} == {
        "vendor_a/RCP-DUP.xlsx",
        "vendor_b/RCP-DUP.xlsx",
    }
    assert not any(item["review_status"] == "confirmed" for item in related)
    assert all(
        item["review_status"] in {"ambiguous", "conflict", "review_required"}
        for item in related
    )


def test_generic_source_search_remains_visible_in_a_mixed_database(
    mixed_directory_database: Path,
) -> None:
    """Standardized runs must not globally hide generic one-sheet workbooks."""
    assert search_standardized_runs(mixed_directory_database, "STD-RCP-77")

    source_hits = search_source_sheets(mixed_directory_database, "RCP-ALPHA")
    matching = [
        row
        for row in source_hits
        if _portable_path(row["relative_path"]) == "RCP-ALPHA.xlsx"
        and row["sheet_name"] == "Recipe and Data"
    ]
    assert len(matching) == 1
    assert {
        "file_name",
        "relative_path",
        "sheet_name",
        "version_number",
        "first_cell",
        "block_count",
        "field_count",
    } <= matching[0].keys()


def test_confirmed_cross_file_recipe_and_tem_values_are_available_for_xy(
    mixed_directory_database: Path,
) -> None:
    """Only a confirmed linked page contributes its numeric Recipe X and TEM Y."""
    run = _main_run(mixed_directory_database, "RCP-ALPHA")
    run_id = int(run["_run_id"])
    catalog = xy_variable_catalog(mixed_directory_database, [run_id])

    x = next(
        item
        for item in catalog["x"]
        if item["step_name"] == "SYN-STEP-1"
        and item["normalized_name"] == "chamber_pressure"
    )
    y = next(
        item for item in catalog["y"] if item["normalized_name"] == "bottom_cd"
    )
    package = build_xy_export(
        mixed_directory_database,
        [run_id],
        [x["key"]],
        [y["key"]],
    )

    wide = package["wide"][0]
    x_column = next(column for column in wide if column.startswith("X__"))
    y_column = next(column for column in wide if column.startswith("Y__"))
    assert wide[x_column] == pytest.approx(13.0)
    assert wide[y_column] == pytest.approx(64.5)
    assert {row["source_file"] for row in package["raw_long"]} == {
        "RCP-ALPHA.xlsx"
    }
    assert {row["role"] for row in package["raw_long"]} == {"X", "Y"}


def test_one_main_cell_with_three_explicit_codes_becomes_three_directory_entries(
    tmp_path: Path,
) -> None:
    """A semicolon-separated Main cell is expanded without splitting code punctuation."""
    data = tmp_path / "input"
    data.mkdir()
    _write_main_only(
        data / "Main.xlsx",
        [("SYN-MULTI-001", "RCP-A; RCP-B; RCP-C", "CH-SYN-M")],
    )
    database = tmp_path / "multi_code.db"
    import_directory(data, database)

    rows = search_standardized_runs(database, "SYN-MULTI-001")
    assert {row["recipe_code"] for row in rows} == {"RCP-A", "RCP-B", "RCP-C"}
    assert len({row["_run_id"] for row in rows}) == 3


def test_existing_raw_main_is_reprocessed_once_after_upgrade(tmp_path: Path) -> None:
    """An unchanged pre-directory Main snapshot becomes searchable on re-import."""
    data = tmp_path / "input"
    data.mkdir()
    _write_main_only(data / "Main.xlsx", [("SYN-UPGRADE-001", "RCP-UP", "CH-UP")])
    _write_one_sheet_detail(data / "RCP-UP.xlsx", "RCP-UP", 1.0)

    # Simulate a pre-0.9 import: the raw sheets/blocks exist, but Main-only
    # parsing did not yet create a standardized run.
    original = inspect_directory(data)
    original["standardized_runs"] = []
    database = tmp_path / "upgrade.db"
    import_result(original, database, data)
    assert not search_standardized_runs(database, "RCP-UP")

    _result, report = import_directory(data, database)
    rows = search_standardized_runs(database, "RCP-UP")
    assert len(rows) == 1
    assert report["reprocessed_files"] == 1
    detail = standardized_run_detail(database, int(rows[0]["_run_id"]))
    assert detail["related_sources"][0]["review_status"] == "confirmed"

    _second_result, second_report = import_directory(data, database)
    assert second_report["reprocessed_files"] == 0
    assert second_report["skipped_files"] == 2
    second_rows = search_standardized_runs(database, "RCP-UP")
    second_detail = standardized_run_detail(database, int(second_rows[0]["_run_id"]))
    assert second_detail["related_sources"][0]["review_status"] == "confirmed"
    with connect_database(database, readonly=True) as connection:
        archived_links = connection.execute(
            "SELECT COUNT(*) FROM run_artifact_link_history"
        ).fetchone()[0]
    assert archived_links > 0


def test_same_code_across_different_machine_contexts_fails_closed(tmp_path: Path) -> None:
    """A globally reused code must not auto-link across different chambers."""
    data = tmp_path / "input"
    data.mkdir()
    _write_main_only(
        data / "Main.xlsx",
        [
            ("SYN-MACHINE-A", "RCP-GLOBAL", "CH-A"),
            ("SYN-MACHINE-B", "RCP-GLOBAL", "CH-B"),
        ],
    )
    _write_one_sheet_detail(data / "RCP-GLOBAL.xlsx", "RCP-GLOBAL", 1.0)
    database = tmp_path / "machine_context.db"
    import_directory(data, database)

    rows = search_standardized_runs(database, "RCP-GLOBAL")
    assert len(rows) == 2
    for row in rows:
        detail = standardized_run_detail(database, int(row["_run_id"]))
        assert detail["related_sources"]
        assert not any(
            source["review_status"] == "confirmed"
            for source in detail["related_sources"]
        )
        catalog = xy_variable_catalog(database, [int(row["_run_id"])])
        assert catalog["x"] == []
        assert catalog["y"] == []


def test_one_database_rejects_a_different_input_root(tmp_path: Path) -> None:
    """Equal relative paths from different roots cannot silently share source IDs."""
    first = tmp_path / "first"
    second = tmp_path / "second"
    first.mkdir()
    second.mkdir()
    _write_main_only(first / "Main.xlsx", [("SYN-A", "RCP-A", "CH-A")])
    _write_main_only(second / "Main.xlsx", [("SYN-B", "RCP-B", "CH-B")])
    database = tmp_path / "root_isolation.db"
    import_directory(first, database)

    with pytest.raises(ValueError, match="已綁定另一個 Excel 根目錄"):
        import_directory(second, database)
