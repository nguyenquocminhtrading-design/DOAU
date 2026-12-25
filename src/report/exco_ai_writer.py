"""Phase 1/2 AI writer orchestration for the Exco deck.

The deterministic deck remains the source of truth. This module only:
1. builds a validated fact + layout brief,
2. asks an OpenCode writer adapter for copy JSON,
3. validates numbers/periods/slots,
4. renders a candidate and checks fit (HTML), with at most two repairs,
5. falls back to rule-based copy and writes pilot artifacts.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any, Protocol

from src.report.exco_ai_payload import (
    PROMPT_VERSION,
    baseline_copy_from_html,
    build_fact_packet,
    build_user_prompt,
    measure_layout_contract,
)


class WriterError(RuntimeError):
    pass


class AIWriter(Protocol):
    def generate(self, prompt: str) -> str: ...


class SubprocessWriter:
    """Run an OpenCode sidecar/CLI command that reads the prompt on stdin."""

    def __init__(self, command: list[str], timeout: int = 180):
        self.command = command
        self.timeout = timeout

    def generate(self, prompt: str) -> str:
        proc = subprocess.run(
            self.command,
            input=prompt,
            text=True,
            capture_output=True,
            timeout=self.timeout,
            encoding="utf-8",
        )
        if proc.returncode != 0:
            detail = (proc.stderr or proc.stdout or "").strip()[-500:]
            raise WriterError(f"writer command failed ({proc.returncode}): {detail}")
        return proc.stdout


def parse_json_output(raw: str) -> dict:
    """Parse a JSON object from model/CLI output (tolerates fences/prose)."""
    text = raw.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text, flags=re.S)
    try:
        obj = json.loads(text)
    except json.JSONDecodeError:
        start = text.find("{")
        end = text.rfind("}")
        if start < 0 or end <= start:
            raise WriterError("writer output is not a JSON object")
        try:
            obj = json.loads(text[start : end + 1])
        except json.JSONDecodeError as exc:
            raise WriterError(f"writer output JSON is invalid: {exc}") from exc
    if not isinstance(obj, dict):
        raise WriterError("writer output must be a JSON object")
    return obj


def _slot_copy_items(copy_slot: Any) -> list[dict]:
    if isinstance(copy_slot, str):
        return [{"text": copy_slot}]
    if isinstance(copy_slot, list):
        return [
            {"text": x} if isinstance(x, str) else x
            for x in copy_slot
            if isinstance(x, (str, dict))
        ]
    if isinstance(copy_slot, dict):
        return [copy_slot]
    return []


def _iter_texts(copy: dict) -> list[tuple[str, str, list[str]]]:
    out: list[tuple[str, str, list[str]]] = []
    for sid, val in (copy.get("slots") or {}).items():
        for item in _slot_copy_items(val):
            text = str(item.get("text") or "")
            ids = item.get("fact_ids") or []
            out.append((sid, text, [str(x) for x in ids] if isinstance(ids, list) else []))
    return out


_NUM_TOKEN = re.compile(
    r"\(?\$?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\)?[KMB%x](?![A-Za-z])"
)


def _normalize_numeric(text: str) -> str:
    return re.sub(r"[\s,$]", "", text).replace("(", "(").replace(")", ")").lower()


def _allowed_numeric_corpus(payload: dict) -> str:
    parts: list[str] = []
    for f in payload.get("facts") or []:
        parts.extend(
            [
                str(f.get("display") or ""),
                str(f.get("value") or ""),
                str(f.get("label") or ""),
                str(f.get("period") or ""),
            ]
        )
    parts.extend(
        [
            str(payload.get("reporting_period") or ""),
            str(payload.get("prior_period") or ""),
            str(payload.get("as_of") or ""),
        ]
    )
    return _normalize_numeric(" ".join(parts))


def _fact_matches_text(fact: dict, text: str) -> bool:
    display = str(fact.get("display") or "").strip()
    if display and display in text:
        return True
    text_tokens = {_normalize_numeric(t) for t in _NUM_TOKEN.findall(text)}
    fact_tokens = {_normalize_numeric(t) for t in _NUM_TOKEN.findall(display)}
    return bool(text_tokens & fact_tokens)


def normalize_copy(payload: dict, layout: dict, copy: dict) -> dict:
    """Accept content-only output and attach derived fact_ids for audit."""
    facts = payload.get("facts") or []
    raw_slots = copy.get("slots") if isinstance(copy.get("slots"), dict) else {}
    specs = {s["slot_id"]: s for s in layout.get("slots") or []}
    normalized: dict[str, Any] = {"slide_id": copy.get("slide_id"), "slots": {}}
    for sid, val in raw_slots.items():
        items = _slot_copy_items(val)
        clean_items = []
        for item in items:
            text = str(item.get("text") or "")
            ids = item.get("fact_ids")
            if not isinstance(ids, list):
                ids = [f["id"] for f in facts if _fact_matches_text(f, text)]
            clean_items.append({"text": text, "fact_ids": [str(x) for x in ids]})
        kind = (specs.get(sid) or {}).get("kind")
        if kind == "headline":
            normalized["slots"][sid] = clean_items[0] if clean_items else {"text": "", "fact_ids": []}
        else:
            normalized["slots"][sid] = clean_items
    return normalized


def validate_copy(payload: dict, layout: dict, copy: dict) -> dict[str, Any]:
    """Validate schema, fact IDs, numeric grounding and period/claim rules."""
    issues: list[str] = []
    slide = layout["slide_id"]
    if str(copy.get("slide_id") or "") != slide:
        issues.append(f"slide_id must be {slide}")
    expected_slots = {s["slot_id"]: s for s in layout.get("slots") or []}
    actual_slots = copy.get("slots") or {}
    if not isinstance(actual_slots, dict):
        issues.append("slots must be an object")
        actual_slots = {}
    for sid, spec in expected_slots.items():
        if sid not in actual_slots:
            issues.append(f"missing slot {sid}")
            continue
        val = actual_slots[sid]
        if spec["kind"] == "headline":
            items = _slot_copy_items(val)
            if len(items) != 1:
                issues.append(f"{sid}: expected exactly 1 item")
        else:
            if not isinstance(val, list):
                issues.append(f"{sid}: expected a list")
                continue
            if len(val) != int(spec.get("item_count") or 1):
                issues.append(
                    f"{sid}: expected {spec.get('item_count')} items, got {len(val)}"
                )
            items = _slot_copy_items(val)
        for item in items:
            text = str(item.get("text") or "").strip()
            if not text:
                issues.append(f"{sid}: empty text")
            if len(text) > int(spec.get("max_chars_per_item") or spec.get("max_chars") or 10**9):
                issues.append(
                    f"{sid}: text exceeds max_chars ({len(text)} > {spec.get('max_chars_per_item') or spec.get('max_chars')})"
                )
    for sid in actual_slots:
        if sid not in expected_slots:
            issues.append(f"unexpected slot {sid}")

    known_ids = {f["id"] for f in payload.get("facts") or []}
    corpus = _allowed_numeric_corpus(payload)
    forbidden = [str(x).lower() for x in payload.get("forbidden_claims") or []]
    month_rule_slide = slide in {"06", "07"}
    for sid, text, ids in _iter_texts(copy):
        for fid in ids:
            if fid not in known_ids:
                issues.append(f"{sid}: unknown fact_id {fid}")
        low = text.lower()
        for token in _NUM_TOKEN.findall(text):
            norm = _normalize_numeric(token)
            if norm and norm not in corpus:
                issues.append(f"{sid}: number {token.strip()!r} is not in the fact packet")
        if month_rule_slide and re.search(r"\bytd\b|year-to-date|jan\s*[–-]\s*nov", low):
            issues.append(f"{sid}: YTD wording is forbidden for monthly-only data")
        for phrase in forbidden:
            if phrase and phrase in low:
                issues.append(f"{sid}: forbidden claim {phrase!r}")
    return {"ok": not issues, "issues": issues}


def content_only_copy(copy: dict) -> dict:
    """Return the copy shape shown to reviewers: text only, no refs/IDs."""
    out_slots: dict[str, Any] = {}
    for sid, val in (copy.get("slots") or {}).items():
        items = _slot_copy_items(val)
        if isinstance(val, list):
            out_slots[sid] = [str(x.get("text") or "") for x in items]
        else:
            out_slots[sid] = str(items[0].get("text") or "") if items else ""
    return {"slide_id": copy.get("slide_id"), "slots": out_slots}


def _bold_label(text: str) -> str:
    from src.report.exco_format import esc

    m = re.match(r"^([^:]{2,48}):\s*(.+)$", text)
    if m:
        return f"<strong>{esc(m.group(1))}:</strong> {esc(m.group(2))}"
    return esc(text)


def apply_copy_to_html(html: str, layout: dict, copy: dict) -> str:
    """Replace only the measured AI slots in the baseline HTML."""
    result = html
    slots = copy.get("slots") or {}
    for sid in [s["slot_id"] for s in layout.get("slots") or []]:
        val = slots.get(sid)
        if val is None:
            continue
        from src.report.exco_format import esc

        if isinstance(val, dict):
            text = esc(str(val.get("text") or ""))
            result, n = re.subn(
                rf'(data-ai-slot="{re.escape(sid)}"[^>]*>)(.*?)(</div>)',
                lambda m: m.group(1) + text + m.group(3),
                result,
                count=1,
                flags=re.S,
            )
            if n != 1:
                raise WriterError(f"could not apply headline slot {sid}")
        elif isinstance(val, list):
            items_html = "".join(
                f"<li>{_bold_label(str(item.get('text') or ''))}</li>"
                for item in val
                if isinstance(item, dict)
            )
            result, n = re.subn(
                rf'(data-ai-slot="{re.escape(sid)}"[\s\S]*?<ul[^>]*>)([\s\S]*?)(</ul>)',
                lambda m: m.group(1) + items_html + m.group(3),
                result,
                count=1,
            )
            if n != 1:
                raise WriterError(f"could not apply bullet slot {sid}")
    return result


def evaluate_fit(html_path: str | Path, slide: int) -> dict:
    """Evaluate one slide with the existing visual-review metrics."""
    from playwright.sync_api import sync_playwright

    from src.report.exco_visual_review import (
        CHART_HEIGHT_SLIDES,
        CLOSING_SLIDES,
        METRICS_JS,
        _evaluate_slide,
    )

    source = Path(html_path).resolve()
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = browser.new_page(viewport={"width": 1280, "height": 720})
        page.goto(source.as_uri(), wait_until="networkidle")
        metrics = page.locator(".exco-slide-container").nth(slide - 1).evaluate(
            METRICS_JS
        )
        browser.close()
    review = _evaluate_slide(
        slide, metrics, control_slides=set(), chart_slides=set(), closing_slides=set()
    )
    # A candidate can only fail hard checks during the fit loop; density WARNs are
    # informative but do not block fallback on their own.
    return {
        "ok": review["status"] != "FAIL",
        "status": review["status"],
        "fails": review["fails"],
        "warns": review["warns"],
        "metrics": {
            "content_fill_pct": metrics.get("content_fill_pct"),
            "bottom_gap_pct": metrics.get("bottom_gap_pct"),
            "text_clip_count": metrics.get("text_clip_count"),
            "overlap_count": metrics.get("overlap_count"),
            "overflow_count": metrics.get("overflow_count"),
        },
    }


def _render_candidate(base_html: str, layout: dict, copy: dict, out_path: Path) -> Path:
    out_path.write_text(apply_copy_to_html(base_html, layout, copy), encoding="utf-8")
    return out_path


def _screenshot(html_path: Path, slide: int, out_png: Path) -> None:
    from playwright.sync_api import sync_playwright

    out_png.parent.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = browser.new_page(viewport={"width": 1280, "height": 720})
        page.goto(html_path.resolve().as_uri(), wait_until="networkidle")
        page.locator(".exco-slide-container").nth(slide - 1).screenshot(path=str(out_png))
        browser.close()


def generate_valid_copy(
    payload: dict,
    layout: dict,
    base_html: str,
    base_html_name: str,
    adapter: AIWriter | None,
    *,
    max_repairs: int = 2,
) -> dict[str, Any]:
    """Call the adapter, validate, fit-check and repair; return an outcome dict."""
    prompt = build_user_prompt(payload, layout)
    if adapter is None:
        raise WriterError("no AI writer adapter configured")
    attempts: list[dict] = []
    current_prompt = prompt
    for attempt in range(max_repairs + 1):
        raw = adapter.generate(current_prompt)
        try:
            copy = normalize_copy(payload, layout, parse_json_output(raw))
        except WriterError as exc:
            validation = {"ok": False, "issues": [str(exc)]}
            attempts.append({"attempt": attempt + 1, "stage": "parse", "issues": validation["issues"]})
            current_prompt = prompt + f"\n\nPrevious output could not be parsed: {exc}. Return JSON only."
            continue
        validation = validate_copy(payload, layout, copy)
        fit = None
        if validation["ok"]:
            with tempfile.TemporaryDirectory() as td:
                candidate = _render_candidate(base_html, layout, copy, Path(td) / "candidate.html")
                fit = evaluate_fit(candidate, int(layout["slide_id"]))
            if not fit["ok"]:
                validation["ok"] = False
                validation["issues"] = list(validation["issues"]) + list(fit["fails"])
        attempts.append(
            {
                "attempt": attempt + 1,
                "validation": validation,
                "fit": fit,
            }
        )
        if validation["ok"]:
            return {
                "mode": "ai",
                "copy": copy,
                "prompt": prompt,
                "validation": validation,
                "fit": fit,
                "attempts": attempts,
                "copy_source": getattr(adapter, "name", "opencode"),
            }
        current_prompt = (
            prompt
            + "\n\nYour previous output failed validation. Fix ONLY these issues and return corrected JSON only:\n- "
            + "\n- ".join(validation["issues"][:12])
        )
    raise WriterError("AI copy did not pass validation/fit within repair budget")


def run_pilot(
    period: str,
    slide: int = 3,
    command: list[str] | None = None,
    data_file: str | Path | None = None,
    html_file: str | Path | None = None,
    out_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Generate one-slide pilot artifacts without overwriting the official deck."""
    repo = Path(__file__).resolve().parents[2]
    ym = period.replace("-", "-")
    data_path = Path(data_file) if data_file else repo / "03_audit_check" / f"{period}" / "extracted_data.json"
    html_path = Path(html_file) if html_file else repo / "04_reports" / f"{period}" / f"DOAU_Exco_Report_{period.replace('-', '-')}.html"
    # Resolve standard report path robustly (period is YYYY-MM).
    if not html_path.exists():
        candidate = repo / "04_reports" / period / f"DOAU_Exco_Report_{period}.html"
        if candidate.exists():
            html_path = candidate
    if not data_path.exists() or not html_path.exists():
        raise FileNotFoundError(f"Missing baseline data/html: {data_path} / {html_path}")
    out = Path(out_dir) if out_dir else repo / "04_reports" / period / "ai_pilot"
    out.mkdir(parents=True, exist_ok=True)
    slide_id = f"{slide:02d}"
    data = json.loads(data_path.read_text(encoding="utf-8"))
    payload = build_fact_packet(data, slide_id)
    layout = measure_layout_contract(html_path, slide_id)
    prompt = build_user_prompt(payload, layout)
    base_html = html_path.read_text(encoding="utf-8")
    baseline_copy = baseline_copy_from_html(html_path, layout)
    baseline_html = out / f"slide_{slide_id}_baseline.html"
    baseline_html.write_text(base_html, encoding="utf-8")

    adapter: AIWriter | None = None
    cmd = command
    if command == []:
        cmd = None
    elif not cmd:
        env_cmd = os.environ.get("DOAU_AI_COMMAND", "").strip()
        if env_cmd:
            cmd = env_cmd.split()
        elif shutil.which("bun"):
            cmd = ["bun", str(repo / "tools" / "opencode_writer" / "index.mjs")]
        else:
            wrapper = repo / "tools" / "opencode_writer" / "run_cli.py"
            if wrapper.exists():
                cmd = [sys.executable, str(wrapper)]
    if cmd:
        adapter = SubprocessWriter(cmd)
        adapter.name = "opencode"  # type: ignore[attr-defined]

    outcome: dict[str, Any]
    fallback_reason = ""
    try:
        if adapter is None:
            raise WriterError("OpenCode runtime/sidecar is not available on this machine")
        outcome = generate_valid_copy(payload, layout, base_html, html_path.name, adapter)
        outcome["raw_prompt"] = prompt
    except Exception as exc:  # fallback is intentional; pilot must never break the deck
        fallback_reason = str(exc)
        outcome = {
            "mode": "fallback",
            "copy": baseline_copy,
            "prompt": prompt,
            "validation": {"ok": True, "issues": [], "source": "rule_based_fallback"},
            "fit": None,
            "attempts": [],
            "copy_source": "rule_based_fallback",
        }

    candidate_html = out / f"slide_{slide_id}_{'ai' if outcome['mode'] == 'ai' else 'fallback'}.html"
    _render_candidate(base_html, layout, outcome["copy"], candidate_html)
    fit = evaluate_fit(candidate_html, slide)
    (out / f"prompt_slide_{slide_id}.md").write_text(outcome["prompt"], encoding="utf-8")
    (out / f"facts_slide_{slide_id}.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / f"layout_slide_{slide_id}.json").write_text(json.dumps(layout, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / f"copy_slide_{slide_id}.json").write_text(
        json.dumps(content_only_copy(outcome["copy"]), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    derived_fact_ids: dict[str, Any] = {}
    for sid, val in (outcome["copy"].get("slots") or {}).items():
        items = _slot_copy_items(val)
        derived_fact_ids[sid] = (
            [x.get("fact_ids") or [] for x in items]
            if isinstance(val, list)
            else (items[0].get("fact_ids") or [] if items else [])
        )
    validation = {
        "ok": outcome["validation"].get("ok", False),
        "issues": outcome["validation"].get("issues", []),
        "attempts": outcome.get("attempts", []),
        "fit": fit,
        "mode": outcome["mode"],
        "fallback_reason": fallback_reason,
        "derived_fact_ids": derived_fact_ids,
    }
    (out / f"validation_slide_{slide_id}.json").write_text(json.dumps(validation, ensure_ascii=False, indent=2), encoding="utf-8")
    baseline_png = out / f"slide_{slide_id}_baseline.png"
    candidate_png = out / f"slide_{slide_id}_{'ai' if outcome['mode'] == 'ai' else 'fallback'}.png"
    _screenshot(html_path, slide, baseline_png)
    _screenshot(candidate_html, slide, candidate_png)

    manifest = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "period": period,
        "slide": slide_id,
        "mode": outcome["mode"],
        "copy_source": outcome["copy_source"],
        "fallback_reason": fallback_reason,
        "prompt_version": PROMPT_VERSION,
        "prompt_path": f"prompt_slide_{slide_id}.md",
        "payload_sha256": hashlib.sha256(json.dumps(payload, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest(),
        "layout_sha256": hashlib.sha256(json.dumps(layout, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest(),
        "adapter_command": cmd,
        "attempts": len(outcome.get("attempts", [])),
        "validation_ok": bool(outcome["validation"].get("ok")),
        "fit_ok": bool(fit.get("ok")),
        "official_deck_overwritten": False,
    }
    (out / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    lines = [
        f"# AI pilot review — Slide {slide_id}",
        "",
        f"- Mode: **{outcome['mode']}** ({outcome['copy_source']})",
        f"- Fallback reason: {fallback_reason or '—'}",
        f"- Prompt version: {PROMPT_VERSION}",
        f"- Validation: {'PASS' if outcome['validation'].get('ok') else 'FAIL'}",
        f"- Fit: {'PASS' if fit.get('ok') else 'FAIL'} {fit.get('fails') or ''}",
        "- Official HTML/PPTX overwritten: **No**",
        "",
        "## Prompt",
        "",
        "See `prompt_slide_%s.md`." % slide_id,
        "",
        "## Copy",
        "",
    ]
    for sid, val in (outcome["copy"].get("slots") or {}).items():
        lines.append(f"### {sid}")
        for item in _slot_copy_items(val):
            lines.append(f"- {item.get('text')}")
        lines.append("")
    (out / f"review_slide_{slide_id}.md").write_text("\n".join(lines), encoding="utf-8")
    return manifest


def main() -> int:
    ap = argparse.ArgumentParser(description="Run Exco AI pilot for one slide")
    ap.add_argument("--period", required=True, help="YYYY-MM")
    ap.add_argument("--slide", type=int, default=3)
    ap.add_argument("--command", nargs="*", default=None, help="Writer command (stdin prompt, stdout JSON)")
    ap.add_argument("--data", default=None)
    ap.add_argument("--html", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    manifest = run_pilot(
        args.period,
        slide=args.slide,
        command=args.command or None,
        data_file=args.data,
        html_file=args.html,
        out_dir=args.out,
    )
    print(json.dumps(manifest, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
