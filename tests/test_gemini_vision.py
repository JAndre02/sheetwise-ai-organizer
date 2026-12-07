"""Offline checks of the live entry point and the installed Gemini SDK request budget."""

from base64 import urlsafe_b64decode
from dataclasses import replace
from hashlib import sha256
import json
from types import SimpleNamespace

import pytest

from sheetwise import gemini_vision as vision
from test_image_document_demo import RESPONSE, WORKBOOK, _extract, _main_in, _response


@pytest.fixture
def mock_sdk(monkeypatch):
    httpx = pytest.importorskip("httpx")
    pytest.importorskip("google.genai")
    dotenv = pytest.importorskip("dotenv")
    monkeypatch.setattr(dotenv, "load_dotenv", lambda _path: None)
    monkeypatch.setattr(vision, "os", SimpleNamespace(getenv=lambda key, default=None: (
        "mock-not-a-real-credential" if key == "GEMINI_API_KEY" else default
    )))
    return httpx


def _candidate(text=None, *, reason="STOP", continuation=None, function=None):
    parts = [{"text": text}] if text is not None else [{"functionCall": function}]
    candidate = {"content": {"role": "model", "parts": parts}, "finishReason": reason}
    if continuation is not None:
        candidate["continuationToken"] = continuation
    return {"candidates": [candidate], "modelVersion": "gemini-3.5-flash-lite", "usageMetadata": {
        "promptTokenCount": 12, "candidatesTokenCount": 8, "totalTokenCount": 25, "thoughtsTokenCount": 5,
    }}


@pytest.mark.parametrize("case,code,expected", [
    ("success", 200, "RESPONSE_RECEIVED"),
    ("auth", 401, "GEMINI_HTTP_401"),
    ("quota", 429, "GEMINI_HTTP_429"),
    ("service", 503, "GEMINI_HTTP_503"),
    ("redirect307", 307, "GEMINI_HTTP_307"),
    ("redirect308", 308, "GEMINI_HTTP_308"),
    ("timeout", None, "TRANSPORT_TIMEOUT"),
    ("disconnect", None, "TRANSPORT_FAILURE"),
    ("continuation", 200, "INCOMPLETE_MODEL_RESPONSE"),
    ("follow_up_tool", 200, "NO_MODEL_TEXT"),
    ("invalid_model_json", 200, "RESPONSE_RECEIVED"),
    ("invalid_service_json", 200, "RESPONSE_OR_RUNTIME_FAILURE"),
])
def test_real_sdk_stays_within_one_mocked_http_attempt(mock_sdk, monkeypatch, tmp_path, case, code, expected):
    httpx = mock_sdk
    requests, transport_options = [], []
    image = _extract(WORKBOOK)
    initial_hash = sha256(WORKBOOK.read_bytes()).hexdigest()
    fixture_text = RESPONSE.read_text(encoding="utf-8")
    receipt = tmp_path / "receipt.json"

    def respond(request):
        requests.append(json.loads(request.content))
        assert receipt.is_file()
        if case.startswith("redirect"):
            return httpx.Response(code, headers={"Location": str(request.url)})
        if case in {"auth", "quota", "service"}:
            return httpx.Response(code, json={"error": {"code": code, "message": "fictional service error"}})
        if case == "timeout":
            raise httpx.ReadTimeout("mock timeout", request=request)
        if case == "disconnect":
            raise httpx.ReadError("mock disconnect", request=request)
        if case == "continuation":
            return httpx.Response(200, json=_candidate(fixture_text, reason="CONTINUATION", continuation="bW9jaw=="))
        if case == "follow_up_tool":
            return httpx.Response(200, json=_candidate(function={"name": "fictional_tool", "args": {}}))
        if case == "invalid_service_json":
            return httpx.Response(200, content=b"not JSON")
        return httpx.Response(200, json=_candidate("not JSON" if case == "invalid_model_json" else fixture_text))

    def backend(**config):
        transport_options.append(config)
        return httpx.MockTransport(respond)

    monkeypatch.setattr(httpx, "HTTPTransport", backend)
    attempt = vision.run_live_inference(image, dotenv_path=tmp_path / ".env", receipt=receipt)
    assert attempt.status == expected
    assert attempt.request_count == len(requests) == 1
    assert attempt.http_status == code
    assert attempt.latency_seconds is not None
    assert transport_options == [{"retries": 0, "trust_env": False}]
    assert json.loads(receipt.read_bytes())["image_sha256"] == vision.FIXTURE_IMAGE_SHA256
    [content] = requests[0]["contents"]
    assert len(content["parts"]) == 2
    [prompt_part, image_part] = content["parts"]
    assert "untrusted evidence" in prompt_part["text"]
    assert "Return null" in prompt_part["text"]
    embedded = image_part["inlineData"]
    assert embedded["mime_type"] == "image/png"
    assert urlsafe_b64decode(embedded["data"]) == image.data
    request_text = json.dumps(requests[0])
    for forbidden in ("Alex Example", "DEMO-001", "2026-11-10", "2026-11-12", "Stated duration: 3 days",
                      "workbook_value", "expected", "synthetic fixture answer"):
        assert forbidden not in request_text
    if case == "success":
        assert attempt.usage == {"input_tokens": 12, "output_tokens": 8, "total_tokens": 25, "reasoning_tokens": 5}
        assert attempt.model_text == fixture_text
    if case == "invalid_service_json":
        assert attempt.raw_response == b"not JSON"
    if code != 200:
        assert attempt.raw_response is None
    assert sha256(WORKBOOK.read_bytes()).hexdigest() == initial_hash
    with pytest.raises(FileExistsError):
        vision.run_live_inference(image, dotenv_path=tmp_path / ".env", receipt=receipt)
    assert len(requests) == 1


@pytest.mark.parametrize("alter_request", [False, True], ids=["extra-generation", "altered-payload"])
def test_transport_fails_closed_even_if_sdk_is_called_again_or_payload_changes(mock_sdk, monkeypatch, tmp_path,
                                                                                alter_request):
    httpx = mock_sdk
    from google.genai.models import Models
    original_generate = Models.generate_content
    dispatched = []

    def response(request):
        dispatched.append(request.url.path)
        return httpx.Response(200, json=_candidate(RESPONSE.read_text(encoding="utf-8")))

    def modified_generate(self, **kwargs):
        if alter_request:
            kwargs["contents"].parts[0].text += " Unexpected outbound text."
        else:
            original_generate(self, **kwargs)
        return original_generate(self, **kwargs)

    monkeypatch.setattr(httpx, "HTTPTransport", lambda **kwargs: httpx.MockTransport(response))
    monkeypatch.setattr(Models, "generate_content", modified_generate)
    receipt = tmp_path / "receipt.json"
    attempt = vision.run_live_inference(_extract(WORKBOOK), dotenv_path=tmp_path / ".env", receipt=receipt)
    expected_count = 0 if alter_request else 1
    assert attempt.status == "REQUEST_SAFETY_GUARD"
    assert attempt.request_count == len(dispatched) == expected_count
    assert receipt.exists() == bool(expected_count)


@pytest.mark.parametrize("wrong_value", ["image", "workbook", "logo"])
def test_live_fixture_restrictions_precede_runtime_configuration(wrong_value, tmp_path):
    image = _extract(WORKBOOK)
    if wrong_value == "image":
        image = replace(image, data=b"unapproved")
    if wrong_value == "workbook":
        image = replace(image, provenance=replace(image.provenance, workbook_sha256="0" * 64))
    if wrong_value == "logo":
        image = _extract(WORKBOOK, "sheet-1-drawing-1-anchor-1-picture-1")
    receipt = tmp_path / "receipt.json"
    with pytest.raises(ValueError, match="verified fictional supporting letter"):
        vision.run_live_inference(image, dotenv_path=tmp_path / ".env", receipt=receipt)
    assert not receipt.exists()


def test_offline_default_does_not_initialize_inference(tmp_path, monkeypatch):
    def unexpected(*args, **kwargs):
        pytest.fail("No live initialization is permitted for the default CLI.")

    main = _main_in(tmp_path, monkeypatch)
    monkeypatch.setitem(main.__globals__, "run_live_inference", unexpected)
    main()
    [path] = (tmp_path / "results").glob("*.json")
    report = json.loads(path.read_bytes())
    assert report["response_source"] == "CHECKED_IN_OFFLINE_FIXTURE"
    assert "inference" not in report


@pytest.mark.parametrize("valid_response", [True, False])
def test_live_cli_preserves_actual_output_and_never_uses_offline_fallback(tmp_path, monkeypatch, valid_response):
    output = tmp_path / "results/live-report.json"
    fixture_payload = _response() if valid_response else None
    if valid_response:
        # Distinct from the offline response, including one supported null and one invented date.
        fixture_payload["employee_id"] = None
        fixture_payload["unclear_fields"] = ["employee_id"]
        del fixture_payload["evidence"]["employee_id"]
        fixture_payload["issue_date"] = "2026-10-01"
        fixture_payload["evidence"]["issue_date"] = "Fictional incorrect quote"
        fixture_payload["missing_fields"] = []
    raw_text = json.dumps(fixture_payload) if valid_response else "{malformed"
    raw_service = json.dumps(_candidate(raw_text)).encode("utf-8")
    calls = []

    def infer(image, *, dotenv_path, receipt):
        calls.append(image.provenance.image_sha256)
        receipt.write_text("{}", encoding="utf-8")
        return vision.VisionAttempt(model="gemini-3.5-flash-lite", request_count=1, http_status=200,
                                    status="RESPONSE_RECEIVED", raw_response=raw_service, model_text=raw_text)

    main = _main_in(tmp_path, monkeypatch, ("--live", "--output", output))
    monkeypatch.setitem(main.__globals__, "RESPONSE", tmp_path / "offline-fixture-is-unavailable.json")
    monkeypatch.setitem(main.__globals__, "run_live_inference", infer)
    if valid_response:
        main()
    else:
        with pytest.raises(SystemExit) as error:
            main()
        assert error.value.code == 1
    report = json.loads(output.read_bytes())
    assert report["response_source"] == "LIVE_GEMINI_VISION"
    assert report["review_state"] == "PENDING_VISUAL_VERIFICATION"
    assert report["human_verification_required"] and not report["correction_eligible"]
    assert report["inference"]["request_count"] == 1
    assert report["structured_response_validation"] == ("PASSED" if valid_response else "FAILED")
    assert output.with_suffix(".response.json").read_bytes() == raw_service
    assert output.with_suffix(".model.txt").read_bytes() == raw_text.encode("utf-8")
    assert calls == [vision.FIXTURE_IMAGE_SHA256]
    if valid_response:
        comparison = report["workbook_comparison"]
        assert comparison["fields"]["stated_duration_days"]["state"] == "CONFLICT"
        assert comparison["fields"]["leave_start"]["evidence_state"] == "UNVERIFIED_EVIDENCE"
        assert comparison["calculated_inclusive_calendar_days"] == 3
        truth = report["fictional_ground_truth_comparison"]
        assert truth["employee_id"]["state"] == "MISSING"
        assert truth["issue_date"]["state"] == "UNSUPPORTED_OR_FABRICATED"
    else:
        assert report["interpretation"] is None
        assert report["workbook_comparison"] is None
    with pytest.raises(SystemExit) as error:
        main()
    assert error.value.code == 2 and len(calls) == 1
