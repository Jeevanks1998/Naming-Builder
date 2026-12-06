"""FastAPI app. Endpoints are a skeleton: naming rules and the frontend wizard are next."""
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from . import naming_engine
from .dictionary_service import load_dictionary
from .excel_export import append_row
from .settings import FRONTEND, OUTPUT_COLUMNS, OUTPUT_PATH, ROOT

app = FastAPI(title="Media Naming Builder")

# Static assets for the page. config/settings.json is never served; only naming.json is.
app.mount("/css", StaticFiles(directory=ROOT / "css"), name="css")
app.mount("/js", StaticFiles(directory=ROOT / "js"), name="js")


class SaveRequest(BaseModel):
    country: str
    entity: str
    category: str
    values: dict[str, str] = {}


@app.get("/api/health")
def health():
    return {"status": "ok", "rules": "pending"}


@app.get("/api/dictionary")
def dictionary():
    d = load_dictionary()
    if d["missing"]:
        raise HTTPException(404, "data/dictionary.xlsx not found")
    return {"headers": d["headers"], "count": len(d["rows"])}


@app.post("/api/preview")
def preview(req: SaveRequest):
    try:
        return {
            "campaign": naming_engine.build_campaign_name(req.values),
            "adset": naming_engine.build_adset_name(req.values),
            "ad": naming_engine.build_ad_name(req.values),
        }
    except naming_engine.RulesPending as exc:
        raise HTTPException(409, str(exc))


@app.post("/api/save")
def save(req: SaveRequest):
    try:
        generated = {
            "campaign": naming_engine.build_campaign_name(req.values),
            "adset": naming_engine.build_adset_name(req.values),
            "ad": naming_engine.build_ad_name(req.values),
        }
    except naming_engine.RulesPending as exc:
        raise HTTPException(409, str(exc))
    values = {"country": req.country, "entity": req.entity, "category": req.category, **generated}
    headers = list(OUTPUT_COLUMNS.keys())
    row = append_row(OUTPUT_PATH, headers, {h: values[k] for h, k in OUTPUT_COLUMNS.items()})
    return {"saved_row": row, "file": OUTPUT_PATH.name}


@app.get("/config/naming.json")
def naming_config():
    return FileResponse(ROOT / "config" / "naming.json", media_type="application/json")


@app.get("/")
def index():
    page = FRONTEND / "index.html"
    if not page.exists():
        raise HTTPException(404, "Frontend not built yet")
    return FileResponse(page)
