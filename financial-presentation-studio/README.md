# Financial Presentation Studio MVP

Prototype located inside the existing DOAU repository. It is isolated from the current report pipeline.

## Run

Terminal 1:

```powershell
cd "C:\Users\Acer\Desktop\Dan on food\DOAU\financial-presentation-studio\backend"
python -m uvicorn main:app --host 127.0.0.1 --port 8000
```

Terminal 2:

```powershell
cd "C:\Users\Acer\Desktop\Dan on food\DOAU\financial-presentation-studio\frontend"
npm run dev -- --host 127.0.0.1
```

Open `http://127.0.0.1:5173`.

The backend API is available at `http://127.0.0.1:8000`; API docs are at `/docs`.

The imported project keeps an opaque source-deck ID. The original PPTX is stored
under a generated filename; client-provided filenames are never used as storage paths.
Export edits that source presentation so its masters, layouts, theme, groups, images,
and objects not edited by the user remain present. A browser-rendered, text-cleared
preview is layered under editable objects in the canvas. Text and table values are
native-editable; raster images and complex picture fills are labeled as non-native.
`/api/health` includes a backend `buildId`; restart the backend after backend code
changes and confirm this value changes before importing another template. Projects
from older imports that lack `sourceDeckId` or image `sourceRef` data must be
re-imported from the original PPTX as a new project. Keep the old project until the
new one has been checked; export rejects unlinked source images rather than silently
building a deck that loses them.

## Current workflow

1. Click **Import template**.
2. Select slides and objects in the source-faithful canvas.
3. Use **Canvas → Text box** to drag out a new editable text box; click once for a default-size box. Press Escape to cancel.
4. Edit text, table cell values, or supported object geometry.
5. Upload an `.xlsx` or `.xlsm` workbook.
6. Click **Save**.
7. Click **Export PPTX**.

The slide canvas scales to the available workspace while keeping model coordinates
at 1280x720. Preflight separates blocking errors from non-blocking warnings; clicking
an issue navigates to its slide and object. Source-backed images are preserved but
their pixels are not independently editable. **Pages & charts** lists rendered slide
previews and standalone editable chart SVGs from the project's reporting month; use
the SVG download link to open the vector in a compatible editor.

Data is stored in `storage/studio.sqlite3`, uploads in `storage/uploads`, and exports in `storage/exports`.

## Canonical project model

The studio now uses a 1280x720 canonical canvas. Imported and stored projects are normalized on load/save:

- legacy `kind/w/h/native` fields are migrated to `type/width/height/style/nativeEditable`;
- legacy 1000x562.5 coordinates are scaled to 1280x720;
- existing element IDs are preserved;
- duplicate element IDs are rejected;
- canonical projects are idempotent when saved and reopened.

The frontend uses Zustand for project state and a canonical TypeScript model in `frontend/src/types/project.ts`.

## Test

```powershell
cd "C:\Users\Acer\Desktop\Dan on food\DOAU\financial-presentation-studio"
python -m pytest backend/tests/test_models.py -q

cd frontend
npm test
npm run test:e2e
npm run build
npm run lint

cd ../backend
python -m pytest tests/test_visual_check.py -q
python visual_check.py
```

The Playwright test starts isolated backend/frontend servers on ports 8108 and 5179
with a temporary SQLite/upload/export directory. It imports the DOAU template,
edits text, creates a native text box, and edits a table cell; it saves/reloads through the API, runs preflight, exports
both the full deck and a selected slide, and compares source/export renders using
`pptx-wasm` in the same browser. It also checks the responsive canvas at 1328x760,
the Assets panel layout, backend build identification, and that legacy projects
without image source links cannot be exported. The running Studio on ports 8000/5173 is not reused.
The visual gate limits changed pixels to 15% for editor/source slide 2 and 20% for
editor/source table slide 13; an unchanged source/export slide must remain below a
0.5 mean RGB-channel difference. The current template measured 2.71% and 7.35%
editor/source changed pixels on those slides.

`visual_check.py` converts the template to PDF with LibreOffice, renders every page to PNG,
and writes `visual_check.json`. Install LibreOffice once if `soffice` is not available:

```powershell
winget install -e --id TheDocumentFoundation.LibreOffice --accept-package-agreements --accept-source-agreements
```

## Implemented in this upgrade

- canonical 1280x720 project model with legacy 1000x562.5 migration;
- Zustand frontend state and canonical element types;
- native text/shape/table PPTX export with 1 px position verification;
- Pydantic Excel mapping/validation with Decimal and exact sheet/cell diagnostics;
- Excel reconciliation for duplicate indicator-period, unit consistency,
  balance-sheet equality and detail-total equality;
- Excel wizard UI, refresh diff and manual-text preservation;
- project versions, independent clone, component reuse API and preflight checks;
- export dialog with all/selected slide scope and preflight gate.
- native KPI-card groups and native column/bar/line/pie/combo/waterfall chart export.

## Known limitations

- Unsupported freeform objects are preserved and rendered from the source preview,
  but are labeled non-native-editable.
- Microsoft PowerPoint confirmation is not part of the current automated test run.
- Editor and source PPTX render through different drawing paths; the automated
  visual comparison uses explicit pixel thresholds rather than claiming identity.
- Excel validation covers formula-cache, blank, dash, zero, numeric type, duplicate
  indicator-period, unit consistency, balance-sheet and detail-total reconciliation.

## Template

The importer expects:

`04_reports/2026-11/DOAU_Exco_Report_2026-11_hybrid_editable_text.pptx.pptx`

The Studio uses python-pptx for stable object mapping and source-preserving edits,
and `pptx-wasm` for browser rendering. Nested group transforms are applied when
mapping element geometry. Original slide-edge bleed is reported as a warning when
unchanged; moved objects that extend outside the slide remain preflight errors.
