"""Tests for ``excel-grapher bindings validate``."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

from excel_grapher.cli import main
from tests.integration.user_flows.utils import write_ffv2_workbook
from tests.paths import INVERTED_TREE_TINY_DSA
from tests.paths import SERIES_BINDINGS_FIXTURES as FIXTURES


def test_main_rejects_removed_ctx_paradigm() -> None:
    with pytest.raises(SystemExit) as exc:
        main(["bindings", "validate", "model.xlsx", "--paradigm", "ctx"])
    assert exc.value.code == 2


def test_main_missing_workbook(tmp_path: Path) -> None:
    missing = tmp_path / "missing.xlsx"
    exit_code = main(["bindings", "validate", str(missing)])
    assert exit_code == 1


def test_main_validate_bindings_shard_directory(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    import yaml

    workbook = tmp_path / "ffv2.xlsx"
    write_ffv2_workbook(workbook)
    document = yaml.safe_load((FIXTURES / "ffv2.yaml").read_text(encoding="utf-8"))
    shard_dir = tmp_path / "ffv2.bindings"
    shard_dir.mkdir()
    midpoint = len(document["series"]) // 2
    for name, chunk in (
        ("inputs.bindings.yaml", document["series"][:midpoint]),
        ("outputs.bindings.yaml", document["series"][midpoint:]),
    ):
        shard = {
            "schema_version": document["schema_version"],
            "workbook": document["workbook"],
            "concept_scheme": document["concept_scheme"],
            "series": chunk,
        }
        (shard_dir / name).write_text(yaml.safe_dump(shard, sort_keys=False), encoding="utf-8")

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            "ffv2.bindings",
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 0, captured.err
    assert "ok=True" in captured.out
    assert (
        len(yaml.safe_load((FIXTURES / "ffv2.yaml").read_text(encoding="utf-8"))["series"])
        > midpoint
    )


def test_main_validate_ffv2_fixture(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    workbook = tmp_path / "ffv2.xlsx"
    write_ffv2_workbook(workbook)
    bindings = FIXTURES / "ffv2.yaml"

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 0
    assert "ok=True" in captured.out
    assert "inputs=" in captured.out
    assert "puka_receptions" in captured.out
    assert "setters=" not in captured.out


def test_main_validate_json_output(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    workbook = tmp_path / "ffv2.xlsx"
    write_ffv2_workbook(workbook)
    bindings = FIXTURES / "ffv2.yaml"

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
            "--json",
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 0
    payload = json.loads(captured.out)
    assert payload["ok"] is True
    assert "setters" not in payload


def test_main_validate_verbose_prints_warnings(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    import yaml

    workbook = tmp_path / "ffv2.xlsx"
    write_ffv2_workbook(workbook)
    bindings = tmp_path / "dtype_mismatch.yaml"
    document = yaml.safe_load((FIXTURES / "ffv2.yaml").read_text(encoding="utf-8"))
    document["concept_scheme"]["concepts"][0]["dtype"] = "int"
    bindings.write_text(yaml.safe_dump(document, sort_keys=False), encoding="utf-8")

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
            "-v",
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 0
    assert "ok=True" in captured.out
    assert "warning [dtype_read_mismatch]" in captured.out


def test_main_validate_prints_errors_without_verbose(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    import yaml

    workbook = tmp_path / "ffv2.xlsx"
    write_ffv2_workbook(workbook)
    bindings = tmp_path / "bad_read.yaml"
    document = yaml.safe_load((FIXTURES / "ffv2.yaml").read_text(encoding="utf-8"))
    document["series"][0]["structure"]["measure"]["bind"]["read"] = "bool"
    bindings.write_text(yaml.safe_dump(document, sort_keys=False), encoding="utf-8")

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 1
    assert "ok=False" in captured.out
    assert "error [" in captured.out


@pytest.mark.diagnostics
def test_cli_module_runs_in_fresh_interpreter() -> None:
    result = subprocess.run(
        [sys.executable, "-m", "excel_grapher.cli", "bindings", "validate", "--help"],
        check=False,
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0
    assert "--smoke-test" in result.stdout


def test_validate_help(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exc:
        main(["bindings", "validate", "--help"])
    assert exc.value.code == 0
    help_text = capsys.readouterr().out
    assert "--smoke-test" in help_text
    assert "--paradigm" not in help_text
    assert "--verbose" in help_text
    assert "--constraints" not in help_text
    assert "--use-cached-dynamic-refs" in help_text


def test_undomained_subcommand_is_registered(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exc:
        main(["bindings", "--help"])
    assert exc.value.code == 0
    assert "undomained" in capsys.readouterr().out


def test_main_schema_error_is_human_readable(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    import yaml

    workbook = tmp_path / "ffv2.xlsx"
    write_ffv2_workbook(workbook)
    bindings = tmp_path / "missing_key.yaml"
    document = yaml.safe_load((FIXTURES / "ffv2.yaml").read_text(encoding="utf-8"))
    document["series"][-1].pop("key")
    bindings.write_text(yaml.safe_dump(document, sort_keys=False), encoding="utf-8")

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 1
    assert "schema error" in captured.err.lower()
    assert "puka_week_1_fantasy_score" in captured.err
    assert "key" in captured.err
    assert captured.err.count("Traceback") == 0


def test_main_validate_bind_resolution_failed_for_row_label_in_measure_cell(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:

    import fastpyxl
    import yaml

    workbook = tmp_path / "ffv2.xlsx"
    write_ffv2_workbook(workbook)
    wb = fastpyxl.load_workbook(workbook)
    wb["Sheet1"]["A4"].value = "Tgts"
    wb.save(workbook)

    bindings = tmp_path / "puka_targets_row_label.yaml"
    document = yaml.safe_load((FIXTURES / "ffv2.yaml").read_text(encoding="utf-8"))
    document["series"] = [
        series for series in document["series"] if series["id"] != "puka_week_1_fantasy_score"
    ]
    for series in document["series"]:
        if series["id"] == "puka_targets":
            series["data_range"] = "Sheet1!A4:Q4"
            break
    bindings.write_text(yaml.safe_dump(document, sort_keys=False), encoding="utf-8")

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 1
    assert "bind_resolution_failed" in captured.out
    assert "puka_targets" in captured.out
    assert "Sheet1!A4" in captured.out
    assert "Tgts" in captured.out


def test_main_emit_writes_compute_package(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    import yaml

    from tests.unit.exporter.inverted_tree.helpers import (
        bindings_document,
        series_entry,
        write_workbook,
    )

    workbook = write_workbook(
        tmp_path / "inv.xlsx",
        {
            "Inputs": {"A1": 2},
            "Engine": {"A1": "=Inputs!A1*3"},
            "Outputs": {"A1": "=Engine!A1"},
        },
    )
    document = bindings_document(
        series_entry("x", "Inputs!A1", layout="scalar", direction="input"),
        series_entry("y", "Engine!A1", layout="scalar", direction="internal"),
        series_entry(
            "z",
            "Outputs!A1",
            layout="scalar",
            direction="output",
            compute_name="compute_z",
        ),
    )
    document["workbook"] = "inv.xlsx"
    bindings = tmp_path / "inv.bindings.yaml"
    bindings.write_text(yaml.safe_dump(document, sort_keys=False), encoding="utf-8")
    emit_dir = tmp_path / "out"

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
            "--emit-dir",
            str(emit_dir),
            "--package-name",
            "inv_pkg",
            "--smoke-test",
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 0, captured.err
    assert "compute functions passed smoke checks" in captured.out
    api = (emit_dir / "inv_pkg" / "api.py").read_text(encoding="utf-8")
    assert "def make_context" not in api
    assert "def set_" not in api
    assert "def compute_z" in api


_TINY_DSA_WORKBOOK = INVERTED_TREE_TINY_DSA / "tiny-dsa.xlsx"
_TINY_DSA_BINDINGS = INVERTED_TREE_TINY_DSA / "bindings"


def test_main_tiny_dsa_derives_bindings_domains(
    capsys: pytest.CaptureFixture[str],
) -> None:
    exit_code = main(
        [
            "bindings",
            "validate",
            str(_TINY_DSA_WORKBOOK),
            "--bindings",
            str(_TINY_DSA_BINDINGS),
            "--smoke-test",
        ]
    )

    captured = capsys.readouterr()
    assert exit_code == 0, captured.err
    assert "compute functions passed smoke checks" in captured.out


def test_main_use_cached_dynamic_refs_resolves_offset(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    import yaml

    from tests.unit.exporter.inverted_tree.helpers import (
        bindings_document,
        series_entry,
        write_workbook,
    )

    workbook = write_workbook(
        tmp_path / "offset.xlsx",
        {
            "Inputs": {"A1": 10, "B1": 0},
            "Engine": {"A1": "=OFFSET(Inputs!A1,Inputs!B1,0)"},
            "Outputs": {"A1": "=Engine!A1"},
        },
    )
    document = bindings_document(
        series_entry("base", "Inputs!A1", layout="scalar", direction="input"),
        series_entry("rows", "Inputs!B1", layout="scalar", direction="input"),
        series_entry(
            "result",
            "Outputs!A1",
            layout="scalar",
            direction="output",
            compute_name="compute_result",
        ),
    )
    document["workbook"] = "offset.xlsx"
    bindings = tmp_path / "offset.bindings.yaml"
    bindings.write_text(yaml.safe_dump(document, sort_keys=False), encoding="utf-8")

    without_flag = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
        ]
    )
    captured_without = capsys.readouterr()
    assert without_flag != 0
    assert "series domain" in captured_without.err
    assert "--use-cached-dynamic-refs" in captured_without.err

    with_flag = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
            "--use-cached-dynamic-refs",
        ]
    )
    captured_with = capsys.readouterr()
    assert with_flag == 0, captured_with.err
    assert "ok=True" in captured_with.out


def test_main_undomained_lists_uncovered_leaves(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    import yaml

    from tests.unit.exporter.inverted_tree.helpers import (
        bindings_document,
        series_entry,
        write_workbook,
    )

    workbook = write_workbook(
        tmp_path / "plain.xlsx",
        {"Inputs": {"A1": 1, "B1": 2}},
    )
    document = bindings_document(
        series_entry(
            "covered",
            "Inputs!A1",
            layout="scalar",
            direction="input",
            domain={"real_between": {"min": 0, "max": 10}},
        ),
        series_entry("uncovered", "Inputs!B1", layout="scalar", direction="input"),
        schema_version="1.19.0",
    )
    document["workbook"] = "plain.xlsx"
    bindings = tmp_path / "plain.bindings.yaml"
    bindings.write_text(yaml.safe_dump(document, sort_keys=False), encoding="utf-8")

    exit_code = main(
        [
            "bindings",
            "undomained",
            str(workbook),
            "--bindings",
            str(bindings),
        ]
    )
    captured = capsys.readouterr()
    assert exit_code == 0, captured.err
    assert "Inputs!B1" in captured.out
    assert "Inputs!A1" not in captured.out


def test_main_validate_max_edges_flag(capsys: pytest.CaptureFixture[str]) -> None:
    workbook = INVERTED_TREE_TINY_DSA / "tiny-dsa.xlsx"
    bindings = INVERTED_TREE_TINY_DSA / "bindings"

    # Too-low edge budget fails cleanly with EdgeBudgetExceededError message (no dynamic-ref hint).
    exit_fail = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
            "--max-edges",
            "5",
        ]
    )
    captured_fail = capsys.readouterr()
    assert exit_fail == 1
    assert "edge budget exceeded" in captured_fail.err.lower()
    assert "--use-cached-dynamic-refs" not in captured_fail.err

    # Disabling the guard with `--max-edges none` succeeds.
    exit_none = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
            "--max-edges",
            "none",
        ]
    )
    captured_none = capsys.readouterr()
    assert exit_none == 0, captured_none.err
    assert "ok=True" in captured_none.out

    # Negative value rejected by argparse.
    with pytest.raises(SystemExit) as exc:
        main(["bindings", "validate", str(workbook), "--max-edges", "-1"])
    assert exc.value.code == 2


def test_main_validate_smoke_test_forwards_max_edges(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    from excel_grapher.cli import bindings as cli_bindings

    workbook = INVERTED_TREE_TINY_DSA / "tiny-dsa.xlsx"
    bindings = INVERTED_TREE_TINY_DSA / "bindings"
    seen_max_edges: list[int | None] = []
    real_run = cli_bindings.run_binding_checks

    def _spy_run_binding_checks(*args: object, **kwargs: object) -> object:
        seen_max_edges.append(kwargs.get("max_edges"))  # type: ignore[arg-type]
        return real_run(*args, **kwargs)  # type: ignore[arg-type]

    monkeypatch.setattr(cli_bindings, "run_binding_checks", _spy_run_binding_checks)

    exit_code = main(
        [
            "bindings",
            "validate",
            str(workbook),
            "--bindings",
            str(bindings),
            "--smoke-test",
            "--max-edges",
            "none",
        ]
    )
    captured = capsys.readouterr()
    assert exit_code == 0, captured.err
    assert seen_max_edges == [None]
