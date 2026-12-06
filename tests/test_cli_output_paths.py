"""Exercise CLI output guards using disposable synthetic inputs."""

import os
from pathlib import Path
import shutil
import subprocess
import sys

import pytest


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
EXPORT = ROOT / "scripts" / "export_review.py"


def _check_rejection(command, cwd):
    before = {path: path.read_bytes() for path in cwd.iterdir() if path.is_file()}
    result = subprocess.run(
        [sys.executable, *map(str, command)], cwd=cwd, capture_output=True, text=True,
        timeout=30,
    )
    assert result.returncode == 2, result.stderr
    assert "Output path" in result.stderr and "conflicts with" in result.stderr
    assert {path: path.read_bytes() for path in cwd.iterdir() if path.is_file()} == before


@pytest.mark.parametrize(
    "output_name",
    ["source.xlsx", "schema.json"] + (["SOURCE.XLSX"] if os.name == "nt" else []),
)
def test_validation_cli_protects_relative_and_absolute_input_paths(tmp_path, output_name):
    workbook = shutil.copyfile(SAMPLE, tmp_path / "source.xlsx")
    schema = tmp_path / "schema.json"
    schema.write_text("{}", encoding="utf-8")
    _check_rejection(
        ["-m", "sheetwise", workbook, "--validate", "--schema", schema, "--output", output_name],
        tmp_path,
    )


@pytest.mark.parametrize("destination", ["source.xlsx", "schema.json", "report.json", "copy.xlsx"])
def test_export_cli_checks_workbook_and_audit_destinations_before_writing(tmp_path, destination):
    workbook = shutil.copyfile(SAMPLE, tmp_path / "source.xlsx")
    schema = tmp_path / "schema.json"
    schema.write_text("{}", encoding="utf-8")
    review = tmp_path / ("copy.audit.json" if destination == "copy.xlsx" else "report.json")
    review.write_text("{}", encoding="utf-8")
    _check_rejection(
        [EXPORT, "--workbook", workbook, "--review", review, "--schema", schema, "--output", destination],
        tmp_path,
    )


@pytest.mark.parametrize("link_kind", ["hard", "symbolic"])
def test_validation_cli_protects_file_aliases(tmp_path, link_kind):
    workbook = tmp_path / "source.xlsx"
    shutil.copyfile(SAMPLE, workbook)
    alias = tmp_path / "alias.json"
    try:
        if link_kind == "hard":
            os.link(workbook, alias)
        else:
            alias.symlink_to(workbook)
    except (NotImplementedError, OSError) as exc:
        pytest.skip(f"Temporary filesystem does not support {link_kind} links: {exc}")
    _check_rejection(["-m", "sheetwise", workbook, "--output", alias], tmp_path)


def test_export_cli_checks_for_colliding_workbook_and_audit_paths(tmp_path):
    workbook = shutil.copyfile(SAMPLE, tmp_path / "source.xlsx")
    review = tmp_path / "review.json"
    review.write_text("{}", encoding="utf-8")
    output = tmp_path / "copy.xlsx"
    output.write_bytes(b"previous output")
    try:
        os.link(output, output.with_suffix(".audit.json"))
    except (NotImplementedError, OSError) as exc:
        pytest.skip(f"Temporary filesystem does not support hard links: {exc}")
    _check_rejection([EXPORT, "--workbook", workbook, "--review", review, "--output", output], tmp_path)


@pytest.mark.parametrize("input_name", ["sheetwise_messy_sample.xlsx", "ai_demo_response.json", "generic_schema.json"])
def test_offline_demo_cli_protects_public_inputs(tmp_path, input_name):
    scripts = tmp_path / "scripts"
    scripts.mkdir()
    script = shutil.copyfile(ROOT / "scripts" / "run_ai_demo.py", scripts / "run_ai_demo.py")
    for fixture in ("samples/sheetwise_messy_sample.xlsx", "samples/ai_demo_response.json",
                    "config/generic_schema.json"):
        target = tmp_path / fixture
        target.parent.mkdir(exist_ok=True)
        shutil.copyfile(ROOT / fixture, target)
    inputs = tmp_path / ("config" if input_name == "generic_schema.json" else "samples")
    _check_rejection([script, "--output", input_name], inputs)
