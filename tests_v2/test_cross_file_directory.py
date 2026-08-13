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
import shutil
import sqlite3

import pytest
from openpyxl import Workbook

from etch_data_tool.engineer_workflow import (
    build_xy_export,
    search_source_sheets,
    search_standardized_runs,
    standardized_run_detail,
    xy_variable_catalog,
)
from etch_data_tool.database import connect_database, import_result, initialize_database
from etch_data_tool.import_service import import_directory
from etch_data_tool.pipeline import inspect_directory
from etch_data_tool.recipe_directory import lookup_recipe_code, suggest_recipe_codes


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


def _write_rows(path: Path, sheet_name: str, rows: Iterable[Iterable[object]]) -> None:
    """Write one deliberately flexible worksheet used by folder-role tests."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    for row in rows:
        sheet.append(list(row))
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


@pytest.fixture(scope="module")
def folder_role_database(
    tmp_path_factory: pytest.TempPathFactory,
) -> tuple[Path, int]:
    """Import heterogeneous one-sheet files separated only by human folders.

    The fixture intentionally avoids the old five-sheet template.  ``Main``
    contains four unrelated layouts; Recipe and Data each contain one page per
    code.  Extra folders prove that role hints never become an import gate.
    """
    root = tmp_path_factory.mktemp("folder_role_directory")
    data = root / "input"

    _write_rows(
        data / "Main" / "daily_index.xlsx",
        "2026 experiment list",
        [
            ["Synthetic folder-workflow fixture"],
            [],
            ["Tracking Key", "Recipe Code", "Owner note"],
            ["FOLDER-EXP-001", "FX-ALPHA-01", "table-column example"],
            ["FOLDER-EXP-002", "FX-BETA-02; FX-GAMMA-03", "multiple codes"],
            ["FOLDER-EXP-003", "FX-DUP-06", "duplicate-source example"],
        ],
    )
    _write_rows(
        data / "Main" / "key_value_card.xlsx",
        "Index Card",
        [
            ["Arbitrary heading", "Synthetic only"],
            ["Recipe Code", "FX-DELTA-04"],
            ["Engineer comment", "No fixed Main schema is required"],
        ],
    )
    _write_rows(
        data / "Main" / "inline_note.xlsx",
        "Free Text",
        [
            ["Recipe Code: FX-EPSILON-05"],
            ["Comment", "Code is embedded in one cell"],
        ],
    )
    _write_rows(
        data / "Main" / "unknown_layout.xlsx",
        "Anything",
        [
            ["This workbook has no recognizable recipe code"],
            ["Pressure should be numeric", "not-a-number"],
            ["Operator note", "retain everything and warn later"],
        ],
    )

    for code, marker in (
        ("FX-ALPHA-01", "alpha recipe"),
        ("FX-BETA-02", "beta recipe"),
        ("FX-DELTA-04", "delta recipe"),
        ("FX-EPSILON-05", "epsilon recipe"),
    ):
        _write_rows(
            data / "Recipe" / f"{code}.xlsx",
            "One Page Recipe",
            [
                ["Uncontrolled layout", marker],
                ["Step description", "Pressure", "Synthetic Gas"],
                ["Long free-form step", "not-a-number", 12.5],
            ],
        )
    # A code may live in a cell even when the filename is not the code.
    _write_rows(
        data / "Recipe" / "vendor_export_003.xlsx",
        "Vendor Page",
        [["Recipe Code", "FX-GAMMA-03"], ["Step", "free-form instruction"]],
    )
    _write_rows(
        data / "Recipe" / "FX-ORPHAN-99.xlsx",
        "Recipe Without Main",
        [["Anything", "goes here"], ["Parameter", "text is retained"]],
    )
    for vendor, value in (("vendor_a", 11.0), ("vendor_b", 12.0)):
        _write_rows(
            data / "Recipe" / vendor / "FX-DUP-06.xlsx",
            "Duplicate Candidate",
            [["Recipe Code", "FX-DUP-06"], ["Pressure", value]],
        )

    for code, value in (
        ("FX-ALPHA-01", 51.2),
        ("FX-BETA-02", 52.3),
        ("FX-GAMMA-03", 53.4),
        ("FX-DELTA-04", 54.5),
        ("FX-EPSILON-05", 55.6),
        ("FX-DUP-06", 56.7),
        ("FX-ORPHAN-99", 57.8),
    ):
        _write_rows(
            data / "Data" / f"{code}.xlsx",
            "One Page Data",
            [["Sample", "TEM CD", "Review note"], ["S1", value, "synthetic"]],
        )

    _write_rows(
        data / "Tool Model" / "fictional_model.xlsx",
        "Capability",
        [["Model", "SYN-MODEL"], ["Pressure range", "free text allowed"]],
    )
    _write_rows(
        data / "Log" / "shift_log.xlsx",
        "Log",
        [["Timestamp", "Message"], ["2026-01-01 00:00", "synthetic log row"]],
    )
    _write_rows(
        data / "Other" / "misc_notes.xlsx",
        "Notes",
        [["Unclassified source", "must still be imported and searchable"]],
    )

    expected_files = len(list(data.rglob("*.xlsx")))
    database = root / "folder_roles.db"
    _result, report = import_directory(data, database)
    assert report["new_files"] == expected_files
    return database, expected_files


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


def test_folder_roles_import_every_workbook_without_a_layout_gate(
    folder_role_database: tuple[Path, int],
) -> None:
    """Folder hints classify sources but never reject unknown workbook layouts."""
    database, expected_files = folder_role_database
    with connect_database(database, readonly=True) as connection:
        stored = connection.execute(
            "SELECT sf.relative_path,sf.folder_role,wv.processing_status "
            "FROM source_files sf JOIN workbook_versions wv "
            "ON wv.source_file_id=sf.id ORDER BY sf.relative_path"
        ).fetchall()
        current_snapshot = connection.execute(
            "SELECT COUNT(*),SUM(workbook_version_id IS NULL) FROM import_run_files "
            "WHERE import_run_id=(SELECT MAX(id) FROM import_runs WHERE status='completed')"
        ).fetchone()

    assert len(stored) == expected_files
    assert current_snapshot == (expected_files, 0)
    roles_by_path = {
        _portable_path(relative_path): str(folder_role)
        for relative_path, folder_role, _status in stored
    }
    assert roles_by_path["Main/unknown_layout.xlsx"] == "main"
    assert roles_by_path["Recipe/FX-ALPHA-01.xlsx"] == "recipe"
    assert roles_by_path["Data/FX-ALPHA-01.xlsx"] == "data"
    assert roles_by_path["Tool Model/fictional_model.xlsx"] == "tool_model"
    assert roles_by_path["Log/shift_log.xlsx"] == "log"
    assert roles_by_path["Other/misc_notes.xlsx"] == "unclassified"


@pytest.mark.parametrize(
    "recipe_code",
    [
        "FX-ALPHA-01",  # delayed table header + value below it
        "FX-BETA-02",  # first code in a multi-code table cell
        "FX-GAMMA-03",  # second code in the same Main cell
        "FX-DELTA-04",  # horizontal label/value pair
        "FX-EPSILON-05",  # inline ``Recipe Code: value`` text
        "FX-DUP-06",
    ],
)
def test_heterogeneous_main_folder_builds_sparse_code_directory_entries(
    folder_role_database: tuple[Path, int],
    recipe_code: str,
) -> None:
    """A Main folder, not a rigid worksheet template, defines directory sources."""
    database, _expected_files = folder_role_database
    result = lookup_recipe_code(database, recipe_code)

    assert result["found"] is True
    assert result["main_entry_count"] >= 1
    assert all(entry["folder_role"] == "main" for entry in result["main_entries"])
    assert all(
        _portable_path(entry["relative_path"]).startswith("Main/")
        for entry in result["main_entries"]
    )


@pytest.mark.parametrize(
    "query",
    [
        "fx-al",
        "FX ALPHA",
        "fxalpha",
        "  fX-aLpHa  ",
    ],
)
def test_candidate_search_tolerates_partial_case_spacing_and_hyphen_variants(
    folder_role_database: tuple[Path, int],
    query: str,
) -> None:
    """Loose navigation finds candidates, while final linking remains exact."""
    database, _expected_files = folder_role_database
    suggestions = suggest_recipe_codes(database, query, limit=20)

    assert "fx-alpha-01" in {
        str(item["recipe_code_key"]) for item in suggestions
    }


def test_selecting_a_main_code_exposes_both_recipe_and_data_pages(
    folder_role_database: tuple[Path, int],
) -> None:
    """The engineer can open one Recipe page and its same-code Data page."""
    database, _expected_files = folder_role_database
    result = lookup_recipe_code(database, "FX-ALPHA-01")

    sources = {
        (_portable_path(source["relative_path"]), source["folder_role"])
        for source in result["sources"]
    }
    assert sources == {
        ("Recipe/FX-ALPHA-01.xlsx", "recipe"),
        ("Data/FX-ALPHA-01.xlsx", "data"),
    }
    assert {source["artifact_type"] for source in result["sources"]} == {
        "recipe",
        "data",
    }


def test_unknown_and_wrong_type_values_are_stored_without_blocking_import(
    folder_role_database: tuple[Path, int],
) -> None:
    """Bad-looking values remain in the raw snapshot for later human correction."""
    database, _expected_files = folder_role_database
    with connect_database(database, readonly=True) as connection:
        raw_rows = connection.execute(
            "SELECT sf.relative_path,sh.snapshot_json "
            "FROM sheets sh "
            "JOIN workbook_versions wv ON wv.id=sh.workbook_version_id "
            "JOIN source_files sf ON sf.id=wv.source_file_id "
            "WHERE sh.snapshot_json LIKE '%not-a-number%'"
        ).fetchall()

    assert {
        _portable_path(relative_path) for relative_path, _data_json in raw_rows
    } >= {
        "Main/unknown_layout.xlsx",
        "Recipe/FX-ALPHA-01.xlsx",
    }


def test_duplicate_same_role_candidates_stay_visible_and_unselected(
    folder_role_database: tuple[Path, int],
) -> None:
    """Two Recipe pages for one code are shown for review, never picked silently."""
    database, _expected_files = folder_role_database
    result = lookup_recipe_code(database, "FX-DUP-06")
    recipe_sources = [
        source for source in result["sources"] if source["folder_role"] == "recipe"
    ]

    assert {
        _portable_path(source["relative_path"]) for source in recipe_sources
    } == {
        "Recipe/vendor_a/FX-DUP-06.xlsx",
        "Recipe/vendor_b/FX-DUP-06.xlsx",
    }
    assert all(source["review_status"] == "review_required" for source in recipe_sources)


def test_recipe_and_data_folders_remain_searchable_without_any_main_entry(
    folder_role_database: tuple[Path, int],
) -> None:
    """Main enriches the catalog but is never an ingestion or lookup prerequisite."""
    database, _expected_files = folder_role_database
    result = lookup_recipe_code(database, "FX-ORPHAN-99")

    assert result["found"] is True
    assert result["main_entry_count"] == 0
    assert {source["folder_role"] for source in result["sources"]} == {
        "recipe",
        "data",
    }


def test_streamlit_folder_workflow_uses_one_partial_search_and_role_picker(
    folder_role_database: tuple[Path, int],
) -> None:
    """The primary UI follows Main directory -> code -> Recipe/Data pages."""
    from streamlit.testing.v1 import AppTest

    database, _expected_files = folder_role_database
    app_path = Path(__file__).parents[1] / "src" / "etch_data_tool" / "app.py"
    app = AppTest.from_file(str(app_path), default_timeout=30).run()
    app.sidebar.text_input[0].set_value(str(database)).run()
    search_input = next(
        item
        for item in app.text_input
        if item.label == "搜尋 Recipe code 或 main 資訊"
    )
    search_input.set_value("fxalpha")
    next(item for item in app.button if item.label == "搜尋").click().run()

    assert not app.exception
    assert any(item.value == "Main Recipe code 目錄" for item in app.subheader)
    assert any(item.value == "Main 實驗目錄" for item in app.subheader)
    role_radios = [item for item in app.radio if item.label == "選擇要查看的資料"]
    assert len(role_radios) == 1
    assert set(role_radios[0].options) == {"Recipe", "Data"}


def test_byte_identical_recipe_and_data_files_are_both_preserved(tmp_path: Path) -> None:
    """A global content hash must never make one role/path disappear."""
    data = tmp_path / "input"
    recipe_path = data / "Recipe" / "FX-SAME-88.xlsx"
    data_path = data / "Data" / "FX-SAME-88.xlsx"
    _write_rows(
        recipe_path,
        "One Page",
        [["Recipe Code", "FX-SAME-88"], ["Value", "same bytes"]],
    )
    data_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(recipe_path, data_path)
    _write_rows(
        data / "Main" / "index.xlsx",
        "Main",
        [["RCP", "FX-SAME-88"]],
    )

    database = tmp_path / "same_content.db"
    _result, report = import_directory(data, database)
    result = lookup_recipe_code(database, "FX-SAME-88")

    assert report["new_files"] == 3
    assert report["new_versions"] == 3
    assert {
        (_portable_path(source["relative_path"]), source["folder_role"])
        for source in result["sources"]
    } == {
        ("Recipe/FX-SAME-88.xlsx", "recipe"),
        ("Data/FX-SAME-88.xlsx", "data"),
    }


def test_old_global_hash_database_migrates_without_losing_ids(tmp_path: Path) -> None:
    """Existing local databases accept equal hashes at different source paths."""
    database = tmp_path / "legacy_hash.db"
    with sqlite3.connect(database) as connection:
        connection.executescript(
            "CREATE TABLE source_files("
            "id INTEGER PRIMARY KEY,relative_path TEXT,file_name TEXT,UNIQUE(relative_path));"
            "CREATE TABLE workbook_versions("
            "id INTEGER PRIMARY KEY,source_file_id INTEGER,sha256 TEXT UNIQUE,"
            "version_number INTEGER,file_size INTEGER,imported_at TEXT,import_run_id INTEGER);"
            "INSERT INTO source_files(id,relative_path,file_name) "
            "VALUES(1,'Recipe/LEGACY.xlsx','LEGACY.xlsx');"
            "INSERT INTO workbook_versions("
            "id,source_file_id,sha256,version_number,file_size,imported_at,import_run_id) "
            "VALUES(7,1,'same-hash',1,10,'synthetic',NULL);"
        )

    initialize_database(database)
    with connect_database(database) as connection:
        connection.execute(
            "INSERT INTO source_files(id,relative_path,file_name,folder_role) "
            "VALUES(2,'Data/LEGACY.xlsx','LEGACY.xlsx','data')"
        )
        connection.execute(
            "INSERT INTO workbook_versions("
            "id,source_file_id,sha256,version_number,file_size,imported_at,import_run_id) "
            "VALUES(8,2,'same-hash',1,10,'synthetic',NULL)"
        )
        ids = connection.execute(
            "SELECT id,source_file_id FROM workbook_versions ORDER BY id"
        ).fetchall()

    assert ids == [(7, 1), (8, 2)]


def test_role_folders_win_when_common_input_root_is_itself_named_data(
    tmp_path: Path,
) -> None:
    """The selected root name must not override its first-level role folders."""
    input_root = tmp_path / "Data"
    _write_rows(
        input_root / "Main" / "index.xlsx",
        "Directory",
        [["Recipe Code", "ROOT-NAME-01"]],
    )
    _write_rows(
        input_root / "Recipe" / "ROOT-NAME-01.xlsx",
        "Recipe Page",
        [["Step", "Pressure"], ["S1", 10.0]],
    )
    _write_rows(
        input_root / "Data" / "ROOT-NAME-01.xlsx",
        "Data Page",
        [["Sample", "TEM CD"], ["S1", 50.0]],
    )

    database = tmp_path / "root_named_data.db"
    import_directory(input_root, database)
    with connect_database(database, readonly=True) as connection:
        roles = {
            _portable_path(path): role
            for path, role in connection.execute(
                "SELECT relative_path,folder_role FROM source_files"
            )
        }

    assert roles == {
        "Main/index.xlsx": "main",
        "Recipe/ROOT-NAME-01.xlsx": "recipe",
        "Data/ROOT-NAME-01.xlsx": "data",
    }
    result = lookup_recipe_code(database, "ROOT-NAME-01")
    assert {source["folder_role"] for source in result["sources"]} == {
        "recipe",
        "data",
    }


@pytest.mark.parametrize(
    ("filename_code", "in_cell_codes"),
    [
        ("CODE-A", "CODE-B"),
        ("CODE-MULTI-A", "CODE-B; CODE-C"),
    ],
)
def test_recipe_filename_code_survives_conflicting_in_cell_codes(
    tmp_path: Path,
    filename_code: str,
    in_cell_codes: str,
) -> None:
    """Folder filename stays the exact key while conflicting cells require review."""
    input_root = tmp_path / "input"
    relative_path = f"Recipe/{filename_code}.xlsx"
    _write_rows(
        input_root / relative_path,
        "Vendor Recipe",
        [
            ["Recipe Code", in_cell_codes],
            ["Step", "Instruction"],
            ["S1", "This text must not rewrite the filename identity"],
        ],
    )

    database = tmp_path / f"{filename_code}.db"
    import_directory(input_root, database)
    exact = lookup_recipe_code(database, filename_code)
    exact_paths = {
        _portable_path(source["relative_path"]): source
        for source in exact["sources"]
    }

    assert relative_path in exact_paths
    assert exact_paths[relative_path]["folder_role"] == "recipe"
    assert exact_paths[relative_path]["review_status"] == "review_required"
    for mentioned_code in ("CODE-B", "CODE-C"):
        mentioned = lookup_recipe_code(database, mentioned_code)
        assert relative_path not in {
            _portable_path(source["relative_path"])
            for source in mentioned["sources"]
        }


def test_candidate_search_unions_prefix_and_middle_matches_before_limit(
    tmp_path: Path,
) -> None:
    """A prefix hit must not suppress another code containing the query mid-string."""
    input_root = tmp_path / "input"
    for code in ("ABC-001", "TOOL-ABC-002", "UNRELATED-003"):
        _write_rows(
            input_root / "Recipe" / f"{code}.xlsx",
            "Recipe",
            [["Step", "Value"], ["S1", 1.0]],
        )

    database = tmp_path / "candidate_union.db"
    import_directory(input_root, database)
    suggestions = suggest_recipe_codes(database, "ABC", limit=10)
    keys = {str(item["recipe_code_key"]) for item in suggestions}

    assert {"abc-001", "tool-abc-002"} <= keys
    capped = suggest_recipe_codes(database, "ABC", limit=1)
    assert len(capped) == 1


def test_main_directory_dataframe_drops_columns_that_are_entirely_empty(
    tmp_path: Path,
) -> None:
    """Sparse heterogeneous Main rows show only fields containing useful values."""
    from streamlit.testing.v1 import AppTest

    input_root = tmp_path / "input"
    _write_rows(
        input_root / "Main" / "sparse_card.xlsx",
        "Anything",
        [["Recipe Code", "UI-SPARSE-01"]],
    )
    _write_rows(
        input_root / "Recipe" / "UI-SPARSE-01.xlsx",
        "Recipe",
        [["Step", "Instruction"], ["S1", "synthetic"]],
    )
    database = tmp_path / "sparse_ui.db"
    import_directory(input_root, database)

    app_path = Path(__file__).parents[1] / "src" / "etch_data_tool" / "app.py"
    app = AppTest.from_file(str(app_path), default_timeout=30).run()
    app.sidebar.text_input[0].set_value(str(database)).run()
    search_input = next(
        item
        for item in app.text_input
        if item.label == "搜尋 Recipe code 或 main 資訊"
    )
    search_input.set_value("UI-SPARSE-01")
    next(item for item in app.button if item.label == "搜尋").click().run()

    assert not app.exception
    main_frames = [
        item.value
        for item in app.dataframe
        if hasattr(item.value, "columns") and "RCP code" in item.value.columns
    ]
    assert len(main_frames) == 1
    main_frame = main_frames[0]
    assert all(
        main_frame[column].notna().any()
        and main_frame[column].astype(str).str.strip().ne("").any()
        for column in main_frame.columns
    )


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
