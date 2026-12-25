"""OpenCode CLI adapter for the DOAU Exco AI pilot.

Reads a prompt on stdin, attaches it as a temporary file to a headless
OpenCode run, and prints the concatenated model text so the Python writer can
parse/validate it. Uses the user's existing OpenCode configuration/model; no
API key is stored in the repository.
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

FALLBACK_CLI = Path(
    r"C:\Users\minhnq\AppData\Roaming\rune-opencode.stable\cli\2.6.7-x64-28499b3e75ea\opencode-cli.exe"
)


def _find_cli() -> str:
    for candidate in (
        os.environ.get("OPENCODE_CLI"),
        shutil.which("opencode"),
        shutil.which("opencode-cli"),
        str(FALLBACK_CLI) if FALLBACK_CLI.exists() else None,
    ):
        if candidate and Path(candidate).exists():
            return candidate
    raise SystemExit("OpenCode CLI not found; set OPENCODE_CLI")


def main() -> int:
    prompt = sys.stdin.read()
    cli = _find_cli()
    with tempfile.TemporaryDirectory(prefix="doau_opencode_") as td:
        prompt_file = Path(td) / "prompt.md"
        prompt_file.write_text(prompt, encoding="utf-8")
        cmd = [
            cli,
            "run",
            "--format",
            "json",
            "--file",
            str(prompt_file),
            "Follow the attached prompt exactly. Return only the requested JSON object and no Markdown fences or commentary.",
        ]
        proc = subprocess.run(
            cmd,
            cwd=td,
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=240,
        )
    if proc.returncode != 0:
        sys.stderr.write(proc.stderr or proc.stdout or "opencode run failed")
        return proc.returncode
    texts: list[str] = []
    for line in proc.stdout.splitlines():
        line = line.strip()
        if not line.startswith("{"):
            continue
        try:
            event = json.loads(line)
        except json.JSONDecodeError:
            continue
        if event.get("type") == "text":
            part = event.get("part") or {}
            text = part.get("text")
            if text:
                texts.append(str(text))
    if not texts:
        sys.stderr.write(proc.stdout[-1000:])
        return 1
    sys.stdout.write("".join(texts))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
