from hashlib import sha256

from src.report.build_exco_master_candidate import (
    DATA_JSON,
    SOURCE_HTML,
    build_master_candidate,
)


def test_build_master_candidate_preserves_source_and_creates_16_slides(tmp_path):
    source_hash = sha256(SOURCE_HTML.read_bytes()).hexdigest()
    output = tmp_path / "candidate.html"

    build_master_candidate(SOURCE_HTML, DATA_JSON, output)

    report = output.read_text(encoding="utf-8")
    assert source_hash == sha256(SOURCE_HTML.read_bytes()).hexdigest()
    assert report.count('<div class="exco-slide-container') == 16
    assert "Table of Contents" in report
    assert "Working capital supports liquidity, but CCC remains to be confirmed" in report
    assert "Cash bridge is positive, but operating cash remains negative" in report
    assert "Four actions are required to convert recovery into cash" in report
    assert "Appendix: reconciliations, definitions and source basis" in report
    assert report.count("data-chart-spec=") == 7
    assert "target-chart" not in report
