import hashlib
import html
import json
import math
import os
import re
import sqlite3
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from fastapi import Body, FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, Response
from openpyxl import load_workbook
from pptx import Presentation

from models import normalize_project
from pptx_service import export_project_pptx
from pptx_import import build_editor_preview, presentation_to_project
from schemas import ExcelMapRequest, ExcelValidationRequest, RefreshDataRequest
from schemas import CloneProjectRequest, ComponentInsertRequest, ComponentRequest, VersionRequest
from excel_service import build_refresh_changes, validate_excel_source
from project_service import clone_project, preflight_project
from components_service import insert_component


ROOT = Path(__file__).resolve().parents[1]
REPO_ROOT = Path(__file__).resolve().parents[2]
STORAGE = Path(os.environ.get("STUDIO_STORAGE", ROOT / "storage")).resolve()
REPORTS_ROOT = Path(os.environ.get("DOAU_REPORTS_ROOT", REPO_ROOT / "04_reports")).resolve()
DB_PATH = STORAGE / "studio.sqlite3"
EXPORTS = STORAGE / "exports"
UPLOADS = STORAGE / "uploads"
TEMPLATE = REPO_ROOT / "04_reports" / "2026-11" / "DOAU_Exco_Report_2026-11_hybrid_editable_text.pptx.pptx"
RENDERED_PAGES = REPORTS_ROOT / "2026-11" / "rendered_pages"
PERIOD_PATTERN = re.compile(r"\d{4}-(0[1-9]|1[0-2])")
CHART_DATA_PATTERN = re.compile(
    r"<metadata\b[^>]*\bid=[\"']doau-chart-data[\"'][^>]*>([\s\S]*?)</metadata\s*>",
    re.IGNORECASE,
)
ALLOWED_ORIGINS = [
    origin.strip()
    for origin in os.environ.get(
        "STUDIO_ALLOWED_ORIGINS",
        "http://localhost:5173,http://127.0.0.1:5173",
    ).split(",")
    if origin.strip()
]

STORAGE.mkdir(parents=True, exist_ok=True)
EXPORTS.mkdir(parents=True, exist_ok=True)
UPLOADS.mkdir(parents=True, exist_ok=True)

_build_digest = hashlib.sha256()
for _module_name in ("main.py", "project_service.py", "pptx_import.py", "pptx_service.py"):
    _build_digest.update((Path(__file__).parent / _module_name).read_bytes())
BUILD_ID = _build_digest.hexdigest()[:12]

app = FastAPI(title="Financial Presentation Studio MVP")
app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with db() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS projects (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                data TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS excel_sources (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                data TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS project_versions (
                id TEXT PRIMARY KEY,
                project_id TEXT NOT NULL,
                name TEXT NOT NULL,
                note TEXT NOT NULL,
                data TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS components (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                data TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            """
        )


init_db()


@app.get("/api/health")
def health():
    return {"status": "ok", "buildId": BUILD_ID}


def _period_from_name(name: str) -> str | None:
    match = re.search(r"(?<!\d)\d{4}-(?:0[1-9]|1[0-2])(?!\d)", name)
    return match.group(0) if match else None


def _report_period_dir(period: str) -> Path:
    if not PERIOD_PATTERN.fullmatch(period):
        raise HTTPException(status_code=400, detail="Period must use YYYY-MM format.")
    return REPORTS_ROOT / period


def _chart_data_from_svg(path: Path) -> dict[str, Any] | None:
    try:
        contents = path.read_text(encoding="utf-8")
    except UnicodeDecodeError as exc:
        raise HTTPException(
            status_code=422,
            detail=f"Chart asset {path.name} is not valid UTF-8.",
        ) from exc

    match = CHART_DATA_PATTERN.search(contents)
    if match is None:
        return None
    try:
        payload = json.loads(html.unescape(match.group(1)))
    except json.JSONDecodeError as exc:
        raise HTTPException(
            status_code=422,
            detail=f"Chart asset {path.name} has invalid embedded chart data.",
        ) from exc

    chart_types = {"column", "bar", "line", "pie", "combo", "waterfall"}
    if not isinstance(payload, dict) or payload.get("type") not in chart_types:
        raise HTTPException(
            status_code=422,
            detail=f"Chart asset {path.name} has an unsupported chart type.",
        )
    categories = payload.get("categories")
    series = payload.get("series")
    if (
        not isinstance(categories, list)
        or not categories
        or not all(isinstance(category, str) for category in categories)
        or not isinstance(series, list)
        or not series
    ):
        raise HTTPException(
            status_code=422,
            detail=f"Chart asset {path.name} is missing categories or series.",
        )

    normalized_series = []
    for item in series:
        if not isinstance(item, dict) or not isinstance(item.get("name"), str):
            raise HTTPException(
                status_code=422,
                detail=f"Chart asset {path.name} has an invalid series.",
            )
        values = item.get("values")
        if (
            not isinstance(values, list)
            or len(values) != len(categories)
            or any(
                isinstance(value, bool)
                or not isinstance(value, (int, float))
                or not math.isfinite(value)
                for value in values
            )
        ):
            raise HTTPException(
                status_code=422,
                detail=f"Chart asset {path.name} has invalid numeric series values.",
            )
        normalized_series.append({"name": item["name"], "values": values})

    title = payload.get("title")
    if title is not None and not isinstance(title, str):
        raise HTTPException(
            status_code=422,
            detail=f"Chart asset {path.name} has an invalid title.",
        )
    return {
        "type": payload["type"],
        "categories": categories,
        "series": normalized_series,
        "legend": bool(payload.get("legend", True)),
        "title": title,
    }


def source_deck_path(source_deck_id: str) -> Path:
    match = re.fullmatch(r"t-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}", source_deck_id)
    if not match:
        raise HTTPException(status_code=404, detail="Source deck not found")
    path = UPLOADS / f"{source_deck_id}.pptx"
    if not path.is_file():
        raise HTTPException(status_code=404, detail="Source deck is no longer available")
    return path


@app.get("/api/source-decks/{source_deck_id}/preview")
def get_source_preview(source_deck_id: str):
    source_deck_path(source_deck_id)
    path = UPLOADS / f"{source_deck_id}-preview.pptx"
    if not path.is_file():
        raise HTTPException(status_code=404, detail="Source preview is not available")
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


@app.get("/api/source-decks/{source_deck_id}/images/{slide_index}/{shape_id}")
def get_source_image(source_deck_id: str, slide_index: int, shape_id: int):
    path = source_deck_path(source_deck_id)
    presentation = Presentation(path)
    if slide_index < 1 or slide_index > len(presentation.slides):
        raise HTTPException(status_code=404, detail="Source image not found")

    def find_shape(shapes: Any, native_id: int):
        for shape in shapes:
            if shape.shape_id == native_id:
                return shape
            if shape.shape_type.name == "GROUP":
                found = find_shape(shape.shapes, native_id)
                if found is not None:
                    return found
        return None

    shape = find_shape(presentation.slides[slide_index - 1].shapes, shape_id)
    if shape is None:
        raise HTTPException(status_code=404, detail="Source image not found")
    if shape.shape_type.name == "PICTURE":
        image_bytes = shape.image.blob
        content_type = shape.image.content_type
    else:
        try:
            if "PICTURE" not in str(shape.fill.type):
                raise HTTPException(status_code=404, detail="Source image not found")
            blip = shape.fill._xPr.blipFill.blip
            image_part = shape.part.related_part(blip.rEmbed)
            image_bytes = image_part.blob
            content_type = image_part.content_type
        except (AttributeError, KeyError, TypeError) as exc:
            raise HTTPException(status_code=404, detail="Source image not found") from exc
    return Response(content=image_bytes, media_type=content_type)


@app.post("/api/template/import-file")
async def import_template_file(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="Only .pptx files are supported")
    template_id = f"t-{uuid.uuid4()}"
    path = UPLOADS / f"{template_id}.pptx"
    path.write_bytes(await file.read())
    try:
        presentation = Presentation(str(path))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Cannot read this PPTX: {exc}") from exc

    with db() as conn:
        build_editor_preview(path, UPLOADS / f"{template_id}-preview.pptx")
        name = Path(file.filename).stem
        if name.lower().endswith(".pptx"):
            name = name[:-5]
        project = normalize_project(presentation_to_project(presentation, name, template_id))
        project["period"] = _period_from_name(name)
        conn.execute(
            "INSERT INTO projects(id,name,data,updated_at) VALUES(?,?,?,datetime('now'))",
            (project["id"], project["name"], __import__("json").dumps(project)),
        )
    return project


@app.get("/api/assets")
def list_assets(period: str = "2026-11"):
    report_dir = _report_period_dir(period)
    rendered_pages = report_dir / "rendered_pages"
    chart_assets = report_dir / "chart_assets"
    files = [
        {
            "name": path.name,
            "url": f"/api/assets/{period}/{path.name}",
            "size": path.stat().st_size,
            "kind": "page",
        }
        for path in rendered_pages.iterdir()
        if path.is_file() and path.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp"}
    ] if rendered_pages.is_dir() else []
    if chart_assets.is_dir():
        for path in chart_assets.iterdir():
            if not path.is_file() or path.suffix.lower() != ".svg":
                continue
            asset = {
                "name": path.name,
                "url": f"/api/chart-assets/{period}/{path.name}",
                "downloadUrl": f"/api/chart-assets/{period}/{path.name}?download=true",
                "size": path.stat().st_size,
                "kind": "chart",
            }
            chart_data = _chart_data_from_svg(path)
            if chart_data is not None:
                asset["chartData"] = chart_data
            files.append(asset)
    files.sort(key=lambda item: (item["kind"], item["name"]))
    return {
        "folder": str(rendered_pages),
        "chartFolder": str(chart_assets),
        "files": files,
    }


@app.get("/api/assets/{period}/{filename}")
def get_period_asset(period: str, filename: str):
    report_dir = _report_period_dir(period)
    if Path(filename).name != filename:
        raise HTTPException(status_code=404, detail="Asset not found")
    path = report_dir / "rendered_pages" / filename
    if path.suffix.lower() not in {".png", ".jpg", ".jpeg", ".webp"} or not path.is_file():
        raise HTTPException(status_code=404, detail="Asset not found")
    return FileResponse(path)


@app.get("/api/chart-assets/{period}/{filename}")
def get_chart_asset(period: str, filename: str, download: bool = False):
    report_dir = _report_period_dir(period)
    if Path(filename).name != filename or Path(filename).suffix.lower() != ".svg":
        raise HTTPException(status_code=404, detail="Chart asset not found")
    path = report_dir / "chart_assets" / filename
    if not path.is_file():
        raise HTTPException(status_code=404, detail="Chart asset not found")
    return FileResponse(
        path,
        media_type="image/svg+xml",
        filename=filename if download else None,
    )


@app.get("/api/assets/{filename}")
def get_asset(filename: str):
    path = RENDERED_PAGES / filename
    if path.parent != RENDERED_PAGES or not path.is_file():
        raise HTTPException(status_code=404, detail="Asset not found")
    return FileResponse(path)


@app.get("/api/projects/{project_id}")
def get_project(project_id: str):
    with db() as conn:
        row = conn.execute("SELECT data FROM projects WHERE id=?", (project_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Project not found")
    project = normalize_project(__import__("json").loads(row["data"]))
    with db() as conn:
        conn.execute(
            "UPDATE projects SET data=?,updated_at=datetime('now') WHERE id=?",
            (__import__("json").dumps(project), project_id),
        )
    return project


@app.put("/api/projects/{project_id}")
def save_project(project_id: str, project: dict):
    try:
        project = normalize_project(project)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    project["id"] = project_id
    with db() as conn:
        cur = conn.execute(
            "UPDATE projects SET name=?,data=?,updated_at=datetime('now') WHERE id=?",
            (project.get("name", "Untitled"), __import__("json").dumps(project), project_id),
        )
    if cur.rowcount == 0:
        raise HTTPException(status_code=404, detail="Project not found")
    return {"status": "saved"}


@app.post("/api/excel/upload")
async def upload_excel(file: UploadFile = File(...)):
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Only Excel workbooks are supported")
    source_id = f"x-{uuid.uuid4()}"
    path = UPLOADS / f"{source_id}-{file.filename}"
    path.write_bytes(await file.read())
    source_hash = hashlib.sha256(path.read_bytes()).hexdigest()
    wb = load_workbook(path, data_only=True, read_only=True)
    sheets = {}
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20), values_only=True):
            rows.append([None if value is None else value for value in row])
        sheets[ws.title] = rows
    payload = {
        "id": source_id,
        "name": file.filename,
        "sheets": sheets,
        "sourceHash": source_hash,
        "importedAt": datetime.now(timezone.utc).isoformat(),
        "_path": str(path),
    }
    with db() as conn:
        conn.execute(
            "INSERT INTO excel_sources(id,name,data) VALUES(?,?,?)",
            (source_id, file.filename, __import__("json").dumps(payload)),
        )
    return payload


@app.get("/api/excel/{source_id}")
def get_excel(source_id: str):
    with db() as conn:
        row = conn.execute("SELECT data FROM excel_sources WHERE id=?", (source_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Excel source not found")
    payload = __import__("json").loads(row["data"])
    payload.pop("_path", None)
    return payload


@app.post("/api/excel/{source_id}/map")
def map_excel(source_id: str, mapping: ExcelMapRequest):
    with db() as conn:
        row = conn.execute("SELECT data FROM excel_sources WHERE id=?", (source_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Excel source not found")
    source = __import__("json").loads(row["data"])
    sheet = mapping.sheet
    row_number = mapping.row
    column_number = mapping.column
    field = mapping.field
    wb = load_workbook(source["_path"], data_only=True, read_only=True)
    if sheet not in wb.sheetnames:
        raise HTTPException(status_code=400, detail="Sheet not found")
    value = wb[sheet].cell(row=row_number, column=column_number).value
    status = "missing" if value is None else "present"
    return {
        "sourceId": source_id,
        "field": field,
        "sheet": sheet,
        "row": row_number,
        "column": column_number,
        "value": value,
        "status": status,
    }


@app.post("/api/excel/{source_id}/validate")
def validate_excel(source_id: str, request: ExcelValidationRequest):
    with db() as conn:
        row = conn.execute("SELECT data FROM excel_sources WHERE id=?", (source_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Excel source not found")
    source = __import__("json").loads(row["data"])
    source_hash = source.get("sourceHash")
    if not source_hash:
        source_hash = hashlib.sha256(Path(source["_path"]).read_bytes()).hexdigest()
    values, issues = validate_excel_source(
        source_id,
        source_hash,
        Path(source["_path"]),
        request.mappings,
        request.reconciliation,
    )
    return {
        "valid": not any(issue.severity == "error" for issue in issues),
        "sourceId": source_id,
        "sourceHash": source_hash,
        "values": values,
        "issues": issues,
    }


@app.post("/api/projects/{project_id}/refresh-data")
def refresh_project_data(project_id: str, request: RefreshDataRequest):
    with db() as conn:
        project_row = conn.execute("SELECT data FROM projects WHERE id=?", (project_id,)).fetchone()
        source_row = conn.execute(
            "SELECT data FROM excel_sources WHERE id=?",
            (request.sourceId,),
        ).fetchone()
    if not project_row:
        raise HTTPException(status_code=404, detail="Project not found")
    if not source_row:
        raise HTTPException(status_code=404, detail="Excel source not found")

    project = normalize_project(__import__("json").loads(project_row["data"]))
    source = __import__("json").loads(source_row["data"])
    source_hash = source.get("sourceHash")
    if not source_hash:
        source_hash = hashlib.sha256(Path(source["_path"]).read_bytes()).hexdigest()
    values, issues = validate_excel_source(
        request.sourceId,
        source_hash,
        Path(source["_path"]),
        request.mappings,
        request.reconciliation,
    )
    if any(issue.severity == "error" for issue in issues):
        raise HTTPException(status_code=422, detail="Excel validation contains errors")

    updated_project, changes = build_refresh_changes(project, values, request.apply)
    if request.apply:
        with db() as conn:
            conn.execute(
                "UPDATE projects SET data=?,updated_at=datetime('now') WHERE id=?",
                (__import__("json").dumps(updated_project), project_id),
            )
    return {
        "sourceHash": source_hash,
        "applied": request.apply,
        "changes": changes,
    }


@app.post("/api/projects/{project_id}/versions")
def create_project_version(project_id: str, request: VersionRequest):
    with db() as conn:
        row = conn.execute("SELECT data FROM projects WHERE id=?", (project_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Project not found")
    version_id = f"v-{uuid.uuid4()}"
    with db() as conn:
        conn.execute(
            "INSERT INTO project_versions(id,project_id,name,note,data,created_at) VALUES(?,?,?,?,?,datetime('now'))",
            (
                version_id,
                project_id,
                request.name,
                request.note,
                row["data"],
            ),
        )
    return {"id": version_id, "name": request.name, "note": request.note}


@app.get("/api/projects/{project_id}/versions")
def list_project_versions(project_id: str):
    with db() as conn:
        rows = conn.execute(
            "SELECT id,name,note,created_at FROM project_versions WHERE project_id=? ORDER BY created_at DESC",
            (project_id,),
        ).fetchall()
    return {"versions": [dict(row) for row in rows]}


@app.post("/api/projects/{project_id}/clone")
def clone_project_route(project_id: str, request: CloneProjectRequest):
    with db() as conn:
        row = conn.execute("SELECT data FROM projects WHERE id=?", (project_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Project not found")
    project = normalize_project(__import__("json").loads(row["data"]))
    cloned = clone_project(project, request.name, request.period)
    with db() as conn:
        conn.execute(
            "INSERT INTO projects(id,name,data,updated_at) VALUES(?,?,?,datetime('now'))",
            (cloned["id"], cloned["name"], __import__("json").dumps(cloned)),
        )
    return cloned


@app.post("/api/projects/{project_id}/preflight")
def preflight_project_route(project_id: str, request: dict = Body(default={})):
    with db() as conn:
        row = conn.execute("SELECT data FROM projects WHERE id=?", (project_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Project not found")
    project = normalize_project(__import__("json").loads(row["data"]))
    issues = preflight_project(project, request.get("textMeasurements"))
    return {
        "valid": not any(issue["severity"] == "error" for issue in issues),
        "issues": issues,
    }


@app.post("/api/components")
def create_component(request: ComponentRequest):
    component_id = f"c-{uuid.uuid4()}"
    payload = {"id": component_id, "name": request.name, "elements": request.elements}
    with db() as conn:
        conn.execute(
            "INSERT INTO components(id,name,data,created_at) VALUES(?,?,?,datetime('now'))",
            (component_id, request.name, __import__("json").dumps(payload)),
        )
    return payload


@app.get("/api/components")
def list_components():
    with db() as conn:
        rows = conn.execute("SELECT data FROM components ORDER BY created_at DESC").fetchall()
    return {"components": [__import__("json").loads(row["data"]) for row in rows]}


@app.post("/api/projects/{project_id}/components/{component_id}/insert")
def insert_project_component(
    project_id: str,
    component_id: str,
    request: ComponentInsertRequest,
):
    with db() as conn:
        project_row = conn.execute("SELECT data FROM projects WHERE id=?", (project_id,)).fetchone()
        component_row = conn.execute("SELECT data FROM components WHERE id=?", (component_id,)).fetchone()
    if not project_row:
        raise HTTPException(status_code=404, detail="Project not found")
    if not component_row:
        raise HTTPException(status_code=404, detail="Component not found")
    project = normalize_project(__import__("json").loads(project_row["data"]))
    component = __import__("json").loads(component_row["data"])
    try:
        updated = normalize_project(insert_component(project, component, request.slideIndex))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    with db() as conn:
        conn.execute(
            "UPDATE projects SET data=?,updated_at=datetime('now') WHERE id=?",
            (__import__("json").dumps(updated), project_id),
        )
    return updated


@app.post("/api/projects/{project_id}/export")
def export_project(project_id: str, scope: str = "all", slide_index: int = 0):
    with db() as conn:
        row = conn.execute("SELECT data FROM projects WHERE id=?", (project_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Project not found")
    project = __import__("json").loads(row["data"])
    if scope not in {"all", "selected"}:
        raise HTTPException(status_code=400, detail="scope must be all or selected")
    if scope == "selected":
        if slide_index < 0 or slide_index >= len(project["slides"]):
            raise HTTPException(status_code=400, detail="slide_index out of range")
        project["slides"] = [project["slides"][slide_index]]
    blocking_issues = [
        issue for issue in preflight_project(project) if issue["severity"] == "error"
    ]
    if blocking_issues:
        raise HTTPException(
            status_code=422,
            detail={
                "message": "Project has blocking preflight errors.",
                "issues": blocking_issues,
            },
        )
    output = EXPORTS / f"{project_id}.pptx"
    source_path = (
        source_deck_path(project["sourceDeckId"])
        if project.get("sourceDeckId")
        else None
    )
    try:
        manifest = export_project_pptx(project, output, source_path)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    manifest_path = EXPORTS / f"{project_id}.json"
    manifest_path.write_text(__import__("json").dumps(manifest, indent=2), encoding="utf-8")
    return FileResponse(output, filename=f"{project.get('name', 'project')}.pptx")
