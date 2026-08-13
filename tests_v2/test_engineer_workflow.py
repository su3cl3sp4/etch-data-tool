from __future__ import annotations

from io import BytesIO
from pathlib import Path
import csv
import zipfile

import pytest
from openpyxl import Workbook

from etch_data_tool.engineer_workflow import (
    build_code_xy_export,
    build_xy_export,
    code_xy_export_zip,
    code_xy_variable_catalog,
    detail_grid,
    search_standardized_runs,
    standardized_run_count,
    standardized_run_detail,
    xy_export_zip,
    xy_variable_catalog,
)
from etch_data_tool.database import connect_database
from etch_data_tool.generate_samples import _standardized_recipe_sample, generate_samples
from etch_data_tool.import_service import import_directory


MAIN_FIELD_ORDER = (
    "node",
    "experiment_id",
    "lot_id",
    "wafer_id",
    "part_id",
    "stage",
    "layer",
    "operation_no",
    "tv",
    "recipe_code",
    "recipe_purpose",
    "por_start",
    "por_end",
    "tool_brand",
    "tool_model",
    "tool_version",
    "process_start_time",
    "process_end_time",
    "tool_id",
    "chamber",
)

TECHNICAL_KEYS = {
    "id",
    "run_id",
    "run_key",
    "sha256",
    "hash",
    "workbook_version_id",
    "source_file_id",
    "internal_id",
    "database_id",
}


@pytest.fixture(scope="module")
def standardized_database(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Build one shared, deterministic database from the synthetic workbook set."""
    root = tmp_path_factory.mktemp("engineer_workflow")
    data = root / "sample_data"
    database = root / "engineer_workflow.db"
    generate_samples(data)
    import_directory(data, database)
    return database


def _assert_public_mapping(mapping: dict[str, object]) -> None:
    """Ensure a UI/export mapping cannot accidentally expose database internals."""
    for key in mapping:
        lowered = str(key).casefold()
        assert not lowered.startswith("_"), f"private key leaked: {key}"
        assert lowered not in TECHNICAL_KEYS, f"technical key leaked: {key}"
        assert "sha" not in lowered, f"hash key leaked: {key}"
        assert "hash" not in lowered, f"hash key leaked: {key}"
        assert "run_key" not in lowered, f"internal run key leaked: {key}"


def _csv_rows(payload: bytes) -> list[dict[str, str]]:
    text = payload.decode("utf-8-sig")
    return list(csv.DictReader(text.splitlines()))


def _write_one_sheet(path: Path, rows: list[list[object]]) -> None:
    """Write one synthetic folder-role workbook without imposing a template."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "One Page"
    for row in rows:
        sheet.append(row)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def test_searches_recipe_experiment_and_tool_without_public_technical_fields(
    standardized_database: Path,
) -> None:
    recipe_rows = search_standardized_runs(
        standardized_database, "fake-rcp-b"
    )
    assert {row["experiment_id"] for row in recipe_rows} == {
        "SYN-RUN-04",
        "SYN-RUN-05",
        "SYN-RUN-06",
    }

    experiment_rows = search_standardized_runs(
        standardized_database, "SYN-RUN-02"
    )
    assert len(experiment_rows) == 1
    assert experiment_rows[0]["recipe_code"] == "FAKE-RCP-A"

    tool_rows = search_standardized_runs(
        standardized_database, "TOOL-SYN-01", limit=2
    )
    assert len(tool_rows) == 2
    assert all(row["tool_id"] == "TOOL-SYN-01" for row in tool_rows)
    assert standardized_run_count(standardized_database, "TOOL-SYN-01") == 9
    next_tool_rows = search_standardized_runs(
        standardized_database, "TOOL-SYN-01", limit=2, offset=2
    )
    assert {row["_run_id"] for row in tool_rows}.isdisjoint(
        {row["_run_id"] for row in next_tool_rows}
    )

    for row in recipe_rows + experiment_rows + tool_rows:
        assert isinstance(row["_run_id"], int)
        _assert_public_mapping(
            {key: value for key, value in row.items() if not key.startswith("_")}
        )


def test_run_detail_preserves_main_order_and_has_clickable_sheet_targets(
    standardized_database: Path,
) -> None:
    selected = search_standardized_runs(
        standardized_database, "SYN-RUN-01"
    )[0]
    detail = standardized_run_detail(
        standardized_database, selected["_run_id"]
    )

    assert detail is not None
    main = detail["main"]
    assert tuple(main)[: len(MAIN_FIELD_ORDER)] == MAIN_FIELD_ORDER
    assert main["experiment_id"] == "SYN-RUN-01"
    assert main["recipe_code"] == "FAKE-RCP-A"
    _assert_public_mapping(main)

    links = {item["link_type"]: item for item in detail["links"]}
    assert set(links) == {"main", "tool_recipe", "log", "data"}
    assert (links["main"]["target_sheet"], links["main"]["target_cell"]) == (
        "main",
        "A2",
    )
    assert (
        links["tool_recipe"]["target_sheet"],
        links["tool_recipe"]["target_cell"],
    ) == ("tool RCP", "A1")
    assert (links["log"]["target_sheet"], links["log"]["target_cell"]) == (
        "log",
        "A1",
    )
    assert (links["data"]["target_sheet"], links["data"]["target_cell"]) == (
        "data",
        "A1",
    )
    for link in links.values():
        _assert_public_mapping(link)

    assert detail["counts"]["recipe_steps"] == 3
    assert detail["counts"]["numeric_x"] > 0
    assert detail["counts"]["numeric_y_points"] == 4


def test_xy_catalog_separates_numeric_recipe_inputs_from_tem_outputs(
    standardized_database: Path,
) -> None:
    selected = search_standardized_runs(
        standardized_database, "FAKE-RCP-A"
    )
    run_ids = [row["_run_id"] for row in selected]
    catalog = xy_variable_catalog(standardized_database, run_ids)

    assert set(catalog) == {"x", "y", "warnings"}
    assert catalog["x"] and catalog["y"]
    assert all(item["role"] == "X" for item in catalog["x"])
    assert all(item["role"] == "Y" for item in catalog["y"])
    assert all(item["numeric_value_count"] > 0 for item in catalog["x"])
    assert all(item["numeric_value_count"] > 0 for item in catalog["y"])

    main_pressure = next(
        item
        for item in catalog["x"]
        if item["step_name"] == "fictional main"
        and item["normalized_name"] == "chamber_pressure"
        and item["unit"] == "mTorr"
    )
    stabilize_pressure = next(
        item
        for item in catalog["x"]
        if item["step_name"] == "stabilize"
        and item["normalized_name"] == "chamber_pressure"
        and item["unit"] == "mTorr"
    )
    assert main_pressure["key"] != stabilize_pressure["key"]
    assert main_pressure["run_count"] == 3
    assert all(
        item["normalized_name"] != "step_type" for item in catalog["x"]
    )

    outcome = next(
        item
        for item in catalog["y"]
        if item["normalized_name"] == "wdc_bottom_cd" and item["unit"] == "nm"
    )
    assert outcome["run_count"] == 3
    assert outcome["numeric_value_count"] == 12


def test_selected_run_export_has_meta_x_y_median_and_traceable_raw_rows(
    standardized_database: Path,
) -> None:
    selected = search_standardized_runs(
        standardized_database, "SYN-RUN-01"
    )[0]
    run_ids = [selected["_run_id"]]
    catalog = xy_variable_catalog(standardized_database, run_ids)
    x_key = next(
        item["key"]
        for item in catalog["x"]
        if item["step_name"] == "fictional main"
        and item["normalized_name"] == "chamber_pressure"
    )
    y_key = next(
        item["key"]
        for item in catalog["y"]
        if item["normalized_name"] == "wdc_bottom_cd"
    )

    package = build_xy_export(
        standardized_database,
        run_ids,
        [x_key],
        [y_key],
        y_aggregation="median",
    )
    assert set(package) == {"wide", "raw_long", "dictionary", "warnings"}

    assert len(package["wide"]) == 1
    wide = package["wide"][0]
    _assert_public_mapping(wide)
    meta_columns = [column for column in wide if column.startswith("META__")]
    x_columns = [column for column in wide if column.startswith("X__")]
    y_columns = [column for column in wide if column.startswith("Y__")]
    assert meta_columns and len(x_columns) == 1 and len(y_columns) == 1
    assert wide["META__experiment_id"] == "SYN-RUN-01"
    assert wide["META__recipe_code"] == "FAKE-RCP-A"
    assert wide[x_columns[0]] == pytest.approx(20.0)
    assert wide[y_columns[0]] == pytest.approx(52.05)

    raw_x = [row for row in package["raw_long"] if row["role"] == "X"]
    raw_y = [row for row in package["raw_long"] if row["role"] == "Y"]
    assert len(raw_x) == 1
    assert len(raw_y) == 4
    assert {row["source_sheet"] for row in raw_x} == {"tool RCP"}
    assert {row["source_sheet"] for row in raw_y} == {"data"}
    assert all(row["sample_ID"] and row["context"] for row in raw_y)
    assert all(row["source_file"].endswith(".xlsx") for row in package["raw_long"])
    assert all(row["source_cell"] for row in package["raw_long"])
    for row in package["raw_long"]:
        _assert_public_mapping(row)

    assert {row["role"] for row in package["dictionary"]} == {"X", "Y"}
    for row in package["dictionary"]:
        _assert_public_mapping(row)


def test_xy_export_zip_contains_four_human_facing_files_without_internal_columns(
    standardized_database: Path,
) -> None:
    selected = search_standardized_runs(
        standardized_database, "SYN-RUN-01"
    )[0]
    run_ids = [selected["_run_id"]]
    catalog = xy_variable_catalog(standardized_database, run_ids)
    x_key = next(
        item["key"]
        for item in catalog["x"]
        if item["step_name"] == "fictional main"
        and item["normalized_name"] == "chamber_pressure"
    )
    y_key = next(
        item["key"]
        for item in catalog["y"]
        if item["normalized_name"] == "wdc_bottom_cd"
    )
    package = build_xy_export(
        standardized_database, run_ids, [x_key], [y_key]
    )

    payload = xy_export_zip(package)
    assert isinstance(payload, bytes) and payload
    with zipfile.ZipFile(BytesIO(payload)) as archive:
        assert set(archive.namelist()) == {
            "ml_xy_wide.csv",
            "selected_raw_long.csv",
            "variable_dictionary.csv",
            "README.txt",
        }
        for name in (
            "ml_xy_wide.csv",
            "selected_raw_long.csv",
            "variable_dictionary.csv",
        ):
            rows = _csv_rows(archive.read(name))
            assert rows, f"{name} should not be empty"
            for row in rows:
                _assert_public_mapping(row)
        readme = archive.read("README.txt").decode("utf-8-sig")
        assert "median" in readme.casefold()
        assert "X" in readme and "Y" in readme


def test_conflicting_duplicate_x_is_left_blank_and_warned(tmp_path: Path) -> None:
    data = tmp_path / "data"
    data.mkdir()
    _standardized_recipe_sample(data, 1, "FAKE-RCP-A", 20, 40, 52)
    database = tmp_path / "duplicate_x.db"
    import_directory(data, database)
    selected = search_standardized_runs(database, "SYN-RUN-01")[0]
    run_id = int(selected["_run_id"])
    with connect_database(database) as connection:
        source = connection.execute(
            "SELECT recipe_code,step_index,step_name,raw_parameter_name,"
            "normalized_parameter_name,unit,source_sheet FROM standardized_recipe_parameters "
            "WHERE run_id=? AND step_name='fictional main' "
            "AND normalized_parameter_name='chamber_pressure'",
            (run_id,),
        ).fetchone()
        assert source is not None
        connection.execute(
            "INSERT INTO standardized_recipe_parameters(run_id,recipe_code,step_index,step_name,"
            "raw_parameter_name,normalized_parameter_name,raw_value,numeric_value,unit,"
            "source_sheet,source_cell) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
            (
                run_id,
                source[0],
                source[1],
                source[2],
                source[3],
                source[4],
                "999",
                999.0,
                source[5],
                source[6],
                "Z99",
            ),
        )

    catalog = xy_variable_catalog(database, [run_id])
    x_key = next(
        item["key"]
        for item in catalog["x"]
        if item["step_name"] == "fictional main"
        and item["normalized_name"] == "chamber_pressure"
    )
    y_key = catalog["y"][0]["key"]
    package = build_xy_export(database, [run_id], [x_key], [y_key])
    x_column = next(name for name in package["wide"][0] if name.startswith("X__"))
    assert package["wide"][0][x_column] is None
    assert any("衝突" in warning for warning in package["warnings"])
    assert len([row for row in package["raw_long"] if row["role"] == "X"]) == 2


def test_detail_grids_keep_duplicate_sample_ids_and_chambers_separate() -> None:
    detail = {
        "measurements": [
            {
                "sample_id": "SAME",
                "sample_column": 2,
                "context_json": '{"site":"center"}',
                "raw_metric_name": "CD",
                "normalized_metric_name": "cd",
                "replicate_index": 1,
                "raw_value": "10",
                "unit": "nm",
            },
            {
                "sample_id": "SAME",
                "sample_column": 3,
                "context_json": '{"site":"edge"}',
                "raw_metric_name": "CD",
                "normalized_metric_name": "cd",
                "replicate_index": 1,
                "raw_value": "20",
                "unit": "nm",
            },
        ],
        "logs": [
            {
                "log_run_label": "RUN",
                "tool_chamber": "A",
                "raw_signal_name": "pressure",
                "rule_text": "",
                "unit": "mTorr",
                "time_label": "t0",
                "time_index": 0,
                "raw_value": "1",
            },
            {
                "log_run_label": "RUN",
                "tool_chamber": "B",
                "raw_signal_name": "pressure",
                "rule_text": "",
                "unit": "mTorr",
                "time_label": "t0",
                "time_index": 0,
                "raw_value": "2",
            },
        ],
    }

    data_grid = detail_grid(detail, "data")
    assert {"SAME [欄 2]", "SAME [欄 3]"} <= set(data_grid[-1])
    log_grid = detail_grid(detail, "log")
    assert {(row["Chamber"], row["t0"]) for row in log_grid} == {("A", "1"), ("B", "2")}


def test_code_xy_export_uses_snapshot_tables_key_values_and_union(tmp_path: Path) -> None:
    """Folder Recipe numbers become X and Data points become median Y per code."""
    data = tmp_path / "input"
    _write_one_sheet(
        data / "Recipe" / "CODE-A.xlsx",
        [
            ["Recipe Code", "CODE-A"],
            [],
            ["Parameter", "Value"],
            ["Time (s)", 10],
            ["Pressure (mTorr)", 5],
            ["Comment", "retain this text"],
            [],
            ["Step", "Power (W)", "Step No"],
            ["Main", 100, 1],
            ["Over", 120, 2],
        ],
    )
    _write_one_sheet(
        data / "Recipe" / "CODE-B.xlsx",
        [
            ["Recipe Code", "CODE-B"],
            [],
            ["Parameter", "Value"],
            ["Time (s)", "operator-note"],
            ["Pressure (mTorr)", 7],
        ],
    )
    _write_one_sheet(
        data / "Data" / "CODE-A.xlsx",
        [
            ["Sample", "Site", "CD (nm)", "Index"],
            ["A1", "Center", 50, 1],
            ["A2", "Edge", 54, 2],
        ],
    )
    _write_one_sheet(
        data / "Data" / "CODE-B.xlsx",
        [
            ["Metric", "B1", "B2"],
            ["CD (nm)", 60, 64],
            ["Sample ID", "B1", "B2"],
        ],
    )
    database = tmp_path / "code_xy.db"
    import_directory(data, database)

    catalog = code_xy_variable_catalog(database, ["CODE-A", "CODE-B"])
    assert set(catalog) == {"x", "y", "warnings"}
    assert not catalog["warnings"]
    assert {
        (item["normalized_name"], item["step_name"])
        for item in catalog["x"]
    } >= {
        ("time", ""),
        ("power", "Main"),
        ("power", "Over"),
    }
    forbidden_identifiers = {
        "recipe_code",
        "sample",
        "site",
        "index",
        "step",
        "step_no",
    }
    assert not forbidden_identifiers.intersection(
        {item["normalized_name"] for item in [*catalog["x"], *catalog["y"]]}
    )
    time_key = next(
        item["key"]
        for item in catalog["x"]
        if item["normalized_name"] == "time" and not item["step_name"]
    )
    cd_key = next(
        item["key"] for item in catalog["y"] if item["normalized_name"] == "cd"
    )
    package = build_code_xy_export(
        database,
        ["CODE-A", "CODE-B"],
        [time_key],
        [cd_key],
    )

    assert list(package) == ["wide", "raw_long", "dictionary", "warnings"]
    assert {tuple(row) for row in package["wide"]} == {
        ("recipe_code", "X_time", "Y_cd")
    }
    wide = {row["recipe_code"]: row for row in package["wide"]}
    assert wide["CODE-A"] == {"recipe_code": "CODE-A", "X_time": 10.0, "Y_cd": 52.0}
    assert wide["CODE-B"] == {"recipe_code": "CODE-B", "X_time": None, "Y_cd": 62.0}
    assert any(
        row["recipe_code"] == "CODE-B"
        and row["role"] == "X"
        and row["raw_value"] == "operator-note"
        and row["numeric_value"] is None
        for row in package["raw_long"]
    )
    assert len([row for row in package["raw_long"] if row["role"] == "Y"]) == 4
    for section in ("wide", "raw_long", "dictionary"):
        for row in package[section]:
            _assert_public_mapping(row)
            assert str(tmp_path) not in " ".join(str(value) for value in row.values())

    payload = code_xy_export_zip(package)
    with zipfile.ZipFile(BytesIO(payload)) as archive:
        assert {
            "ml_xy_wide.csv",
            "selected_raw_long.csv",
            "variable_dictionary.csv",
            "README.txt",
        } <= set(archive.namelist())


def test_code_xy_duplicate_role_source_is_warned_and_excluded(tmp_path: Path) -> None:
    """Same-role duplicate pages never silently contribute or merge X values."""
    data = tmp_path / "input"
    _write_one_sheet(
        data / "Recipe" / "OK.xlsx",
        [["Time (s)", 8]],
    )
    _write_one_sheet(
        data / "Data" / "OK.xlsx",
        [["Sample", "CD (nm)"], ["O1", 40]],
    )
    for vendor, value in (("vendor_a", 10), ("vendor_b", 20)):
        _write_one_sheet(
            data / "Recipe" / vendor / "DUP.xlsx",
            [["Time (s)", value]],
        )
    _write_one_sheet(
        data / "Data" / "DUP.xlsx",
        [["Sample", "CD (nm)"], ["D1", 50], ["D2", 54]],
    )
    database = tmp_path / "duplicate_code_xy.db"
    import_directory(data, database)

    catalog = code_xy_variable_catalog(database, ["OK", "DUP"])
    assert any("DUP" in warning and "Recipe" in warning and "排除" in warning for warning in catalog["warnings"])
    time_key = next(item["key"] for item in catalog["x"] if item["normalized_name"] == "time")
    cd_key = next(item["key"] for item in catalog["y"] if item["normalized_name"] == "cd")
    package = build_code_xy_export(database, ["OK", "DUP"], [time_key], [cd_key])
    wide = {row["recipe_code"]: row for row in package["wide"]}

    assert wide["OK"]["X_time"] == 8.0
    assert wide["DUP"]["X_time"] is None
    assert wide["DUP"]["Y_cd"] == 52.0
    assert not any(
        row["recipe_code"] == "DUP" and row["role"] == "X"
        for row in package["raw_long"]
    )
    assert any("DUP" in warning and "排除" in warning for warning in package["warnings"])
