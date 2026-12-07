"""Verify the live text fixture gate without credentials or model requests."""

from hashlib import sha256
import importlib.util
import json
from pathlib import Path
import shutil
import sys
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook
import pytest


ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture
def demo(tmp_path, monkeypatch):
    spec = importlib.util.spec_from_file_location("text_demo", ROOT / "scripts" / "run_ai_demo.py")
    script = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(script)
    for source in (script.SAMPLE, script.SCHEMA, script.FIXTURE):
        shutil.copyfile(source, tmp_path / source.name)
    monkeypatch.setattr(script, "ROOT", tmp_path)
    for attribute in ("SAMPLE", "SCHEMA", "FIXTURE"):
        monkeypatch.setattr(script, attribute, tmp_path / getattr(script, attribute).name)
    return script


@pytest.mark.parametrize("args", [[], ["--refresh"]], ids=["cached", "refresh"])
def test_changed_workbook_is_rejected_before_notes_credentials_or_cache(demo, monkeypatch, capsys, args):
    workbook = demo.SAMPLE.read_bytes()
    schema = json.loads(demo.SCHEMA.read_bytes())
    model = "fictional-model-for-cache-test"
    notes = demo.collect_notes(demo.extract_workbook_bytes(workbook), schema)
    cache_key = sha256((model + demo.make_prompt(notes)).encode("utf-8")).hexdigest()

    book = load_workbook(demo.SAMPLE)
    book["Notes"]["Z1"] = "Fictional fixture alteration outside note data"
    book.save(demo.SAMPLE)
    book.close()
    original = demo.SAMPLE.read_bytes()
    assert original != workbook
    assert demo.collect_notes(demo.extract_workbook_bytes(original), schema) == notes
    cache = demo.ROOT / "results" / "ai_cache"
    cache.mkdir(parents=True)
    cached_response = cache / f"{cache_key}.json"
    cached_response.write_bytes(demo.FIXTURE.read_bytes())
    output = demo.ROOT / "results" / "ai_proposals.json"
    output.write_bytes(b"previous proposals")

    def forbidden(*args, **kwargs):
        pytest.fail("Unapproved workbook reached notes, configuration, or inference")

    monkeypatch.setitem(sys.modules, "dotenv", SimpleNamespace(load_dotenv=forbidden))
    monkeypatch.setattr(demo, "extract_workbook_bytes", forbidden)
    monkeypatch.setattr(demo, "collect_notes", forbidden)
    monkeypatch.setattr(demo, "call_gemini", forbidden)
    monkeypatch.setattr(demo, "read_proposal_bytes", forbidden)
    monkeypatch.setenv("GEMINI_MODEL", model)
    monkeypatch.setattr(sys, "argv", ["run_ai_demo.py", "--live", *args])

    with pytest.raises(SystemExit) as error:
        demo.main()
    assert error.value.code == 2
    assert "approved fictional workbook SHA-256" in capsys.readouterr().err
    assert demo.SAMPLE.read_bytes() == original
    assert output.read_bytes() == b"previous proposals"
    assert cached_response.read_bytes() == demo.FIXTURE.read_bytes()


def test_replaced_workbook_cannot_reach_live_inference(demo, monkeypatch, capsys):
    workbook = Workbook()
    workbook.active["A1"] = "Fictional replacement workbook"
    workbook.save(demo.SAMPLE)
    workbook.close()

    def forbidden(*args, **kwargs):
        pytest.fail("Replacement workbook reached inference")

    monkeypatch.setitem(sys.modules, "dotenv", SimpleNamespace(load_dotenv=forbidden))
    monkeypatch.setattr(demo, "call_gemini", forbidden)
    monkeypatch.setattr(sys, "argv", ["run_ai_demo.py", "--live"])
    with pytest.raises(SystemExit) as error:
        demo.main()
    assert error.value.code == 2
    assert "approved fictional workbook SHA-256" in capsys.readouterr().err


def test_live_demo_uses_the_verified_snapshot_even_if_path_changes(demo, monkeypatch):
    original = demo.SAMPLE.read_bytes()
    assert sha256(original).hexdigest() == demo.LIVE_SAMPLE_SHA256
    raw_response = demo.FIXTURE.read_text(encoding="utf-8")
    extract = demo.extract_workbook_bytes
    read = demo.read_workbook_bytes
    seen = []

    def read_then_replace(path):
        data = read(path)
        path.write_bytes(b"fictional replacement after reading")
        return data

    def checked_extract(data, *, filename):
        assert data == original
        return extract(data, filename=filename)

    def mock_inference(notes, *, model):
        seen.extend(notes)
        return raw_response, {}

    monkeypatch.setitem(sys.modules, "dotenv", SimpleNamespace(load_dotenv=lambda path: None))
    monkeypatch.setattr(demo, "read_workbook_bytes", read_then_replace)
    monkeypatch.setattr(demo, "extract_workbook_bytes", checked_extract)
    monkeypatch.setattr(demo, "call_gemini", mock_inference)
    monkeypatch.setattr(sys, "argv", ["run_ai_demo.py", "--live", "--refresh"])

    demo.main()

    assert len(seen) == 2
    assert (demo.ROOT / "results" / "ai_proposals.json").is_file()


def test_oversized_offline_text_fixture_is_rejected_without_output(demo, monkeypatch, capsys):
    demo.FIXTURE.write_bytes(b" " * 1_000_001)
    monkeypatch.setattr(sys, "argv", ["run_ai_demo.py"])
    with pytest.raises(SystemExit) as error:
        demo.main()
    assert error.value.code == 2
    assert "exceeds the 1 MB limit" in capsys.readouterr().err
    assert not (demo.ROOT / "results" / "ai_proposals.json").exists()
