# DOAU OpenCode writer sidecar

Phase 2 optional adapter for the Exco AI slide writer.

- Requirement: Bun + OpenCode configured with a provider/model on the machine running the pipeline.
- Install: `cd tools/opencode_writer && bun install`
- Invoke manually: `python -m src.report.exco_ai_writer --period 2026-11 --slide 3 --command bun tools/opencode_writer/index.mjs`
- Or set `DOAU_AI_COMMAND` to another command that reads the prompt from stdin and writes JSON to stdout.

If Bun/OpenCode is not available or the writer fails validation/fit, the pilot falls back to the deterministic rule-based copy and records the reason in `ai_pilot/manifest.json`. The official HTML/PPTX is never overwritten by the pilot.
