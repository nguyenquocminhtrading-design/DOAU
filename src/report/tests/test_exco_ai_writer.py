import json
from pathlib import Path

from src.report.exco_ai_payload import (
    baseline_copy_from_html,
    build_fact_packet,
    measure_layout_contract,
)
from src.report.exco_ai_writer import (
    generate_valid_copy,
    normalize_copy,
    run_pilot,
    validate_copy,
)
from src.report.generate_exco_report import generate_exco_report

from exco_fixture import make_exco_data


def _baseline(tmp_path: Path):
    data = make_exco_data()
    data_path = tmp_path / "data.json"
    data_path.write_text(json.dumps(data), encoding="utf-8")
    html_path = tmp_path / "report.html"
    generate_exco_report(str(data_path), str(html_path))
    return data, data_path, html_path


def _copy_with_ids(layout, payload):
    ids = [f["id"] for f in payload["facts"]]
    copy = {
        "slide_id": layout["slide_id"],
        "slots": {
            "s03.headline": {
                "text": "Feb revenue +50.0% MoM; GM 6.7%, YTD EBITDA $16K",
                "fact_ids": ids[:3],
            },
            "s03.highlights": [
                {"text": "Top-line: revenue reached $1.50M, up +50.0% MoM.", "fact_ids": ids[:3]},
                {"text": "Margin: GM is 6.7% vs YTD 6.0%; protect COGS.", "fact_ids": ids[:2]},
                {"text": "Liquidity: BS cash $500K and current ratio 1.86x at 28 Feb 2027.", "fact_ids": ids[:3]},
            ],
        },
    }
    return copy


class _FakeWriter:
    name = "fake"

    def __init__(self, copy):
        self.copy = copy

    def generate(self, prompt):
        return json.dumps(self.copy)


def test_fact_packet_and_layout_contract_are_measured(tmp_path: Path):
    data, _, html_path = _baseline(tmp_path)
    payload = build_fact_packet(data, 3)
    layout = measure_layout_contract(html_path, 3)
    ids = {f["id"] for f in payload["facts"]}
    assert {"rev_cur", "rev_mom", "cash_bs", "current_ratio"} <= ids
    assert payload["as_of"] == "28 Feb 2027"
    slots = {s["slot_id"]: s for s in layout["slots"]}
    assert set(slots) == {"s03.headline", "s03.highlights"}
    assert slots["s03.headline"]["max_lines_total"] == 1
    assert slots["s03.highlights"]["item_count"] == 3
    assert slots["s03.highlights"]["max_chars_per_item"] > 40

    monthly = build_fact_packet(data, 6)
    assert all(f["period_basis"] == "MONTH" for f in monthly["facts"])
    assert "YTD" in monthly["forbidden_claims"]


def test_validator_accepts_grounded_copy_and_rejects_bad_numbers_and_periods(tmp_path: Path):
    data, _, html_path = _baseline(tmp_path)
    payload = build_fact_packet(data, 3)
    layout = measure_layout_contract(html_path, 3)
    good = _copy_with_ids(layout, payload)
    assert validate_copy(payload, layout, good)["ok"]

    content_only = {
        "slide_id": "03",
        "slots": {
            "s03.headline": good["slots"]["s03.headline"]["text"],
            "s03.highlights": [x["text"] for x in good["slots"]["s03.highlights"]],
        },
    }
    normalized = normalize_copy(payload, layout, content_only)
    assert normalized["slots"]["s03.headline"]["fact_ids"]
    assert all(x["fact_ids"] for x in normalized["slots"]["s03.highlights"])
    assert validate_copy(payload, layout, normalized)["ok"]

    bad = json.loads(json.dumps(good))
    bad["slots"]["s03.highlights"][0]["text"] = "Revenue rose 999.9% MoM."
    issues = validate_copy(payload, layout, bad)["issues"]
    assert any("999.9%" in x for x in issues)

    bad2 = json.loads(json.dumps(good))
    bad2["slots"]["s03.highlights"] = bad2["slots"]["s03.highlights"][:2]
    assert any("expected 3 items" in x for x in validate_copy(payload, layout, bad2)["issues"])

    monthly = build_fact_packet(data, 6)
    monthly_layout = {"slide_id": "06", "slots": [{"slot_id": "s06.headline", "kind": "headline", "item_count": 1, "max_chars": 999}]}
    wrong_period = {
        "slide_id": "06",
        "slots": {"s06.headline": {"text": "YTD sales concentration remains high", "fact_ids": [monthly["facts"][0]["id"]]}},
    }
    assert any("YTD wording" in x for x in validate_copy(monthly, monthly_layout, wrong_period)["issues"])


def test_ai_copy_passes_fit_and_baseline_is_fallback(tmp_path: Path):
    data, _, html_path = _baseline(tmp_path)
    payload = build_fact_packet(data, 3)
    layout = measure_layout_contract(html_path, 3)
    good = _copy_with_ids(layout, payload)
    outcome = generate_valid_copy(
        payload, layout, html_path.read_text(encoding="utf-8"), html_path.name, _FakeWriter(good)
    )
    assert outcome["mode"] == "ai"
    assert outcome["validation"]["ok"]
    assert outcome["fit"]["ok"]

    baseline = baseline_copy_from_html(html_path, layout)
    assert baseline["slots"]["s03.headline"]["text"].startswith("Feb revenue")


def test_pilot_writes_artifacts_without_touching_official_html(tmp_path: Path, monkeypatch):
    data, data_path, html_path = _baseline(tmp_path)
    before = html_path.read_text(encoding="utf-8")
    monkeypatch.delenv("DOAU_AI_COMMAND", raising=False)
    monkeypatch.setattr("src.report.exco_ai_writer.shutil.which", lambda _: None)
    out_dir = tmp_path / "ai_pilot"
    manifest = run_pilot(
        "2027-02",
        slide=3,
        command=[],
        data_file=data_path,
        html_file=html_path,
        out_dir=out_dir,
    )
    assert manifest["mode"] == "fallback"
    assert manifest["official_deck_overwritten"] is False
    assert html_path.read_text(encoding="utf-8") == before
    for name in [
        "prompt_slide_03.md",
        "facts_slide_03.json",
        "layout_slide_03.json",
        "copy_slide_03.json",
        "validation_slide_03.json",
        "review_slide_03.md",
        "manifest.json",
        "slide_03_baseline.png",
        "slide_03_fallback.png",
    ]:
        assert (out_dir / name).is_file(), name
