
from io import BytesIO
from pathlib import Path
from typing import List
import tempfile
import cadquery as cq
from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from starlette.requests import Request

app = FastAPI(title="STEP Mengen")
templates = Jinja2Templates(directory="templates")
ALLOWED = {".step", ".stp"}

def properties(path: str):
    model = cq.importers.importStep(path)
    area = 0.0
    volume = 0.0
    for shape in model.vals():
        try:
            area += float(shape.Area())
        except Exception:
            pass
        try:
            volume += float(shape.Volume())
        except Exception:
            pass
    if area <= 0 or volume <= 0:
        try:
            shape = model.val()
            area = area if area > 0 else float(shape.Area())
            volume = volume if volume > 0 else float(shape.Volume())
        except Exception:
            pass
    if area <= 0:
        raise ValueError("Keine auswertbare Oberfläche gefunden.")
    if volume <= 0:
        raise ValueError("Kein geschlossener Volumenkörper gefunden.")
    return area, volume

@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.get("/health")
async def health():
    return {"status": "ok"}

@app.post("/auswerten")
async def auswerten(files: List[UploadFile] = File(...)):
    results, errors = [], []
    with tempfile.TemporaryDirectory() as tmp:
        for uploaded in files:
            name = Path(uploaded.filename or "Datei.step").name
            if Path(name).suffix.lower() not in ALLOWED:
                errors.append(f"{name}: keine STEP-Datei")
                continue
            data = await uploaded.read()
            if not data:
                errors.append(f"{name}: Datei ist leer")
                continue
            target = Path(tmp) / name
            target.write_bytes(data)
            try:
                area, volume = properties(str(target))
                results.append({
                    "filename": Path(name).stem,
                    "area_mm2": area,
                    "volume_mm3": volume
                })
            except Exception as exc:
                errors.append(f"{name}: {exc}")
    if not results:
        raise HTTPException(status_code=422, detail=" | ".join(errors))
    return {"results": results, "errors": errors}

@app.post("/excel")
async def excel(payload: dict):
    rows = payload.get("results", [])
    if not rows:
        raise HTTPException(status_code=400, detail="Keine Ergebnisse vorhanden.")
    wb = Workbook()
    ws = wb.active
    ws.title = "STEP Mengen"
    ws.append(["Dateiname", "Oberfläche (mm²)", "Volumen (mm³)"])
    for row in rows:
        ws.append([row["filename"], float(row["area_mm2"]), float(row["volume_mm3"])])
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    for c in ws[1]:
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 22
    for c in ws["B"][1:]:
        c.number_format = '#,##0.000'
    for c in ws["C"][1:]:
        c.number_format = '#,##0.000'
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return StreamingResponse(
        out,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="STEP_Mengen_mm2_mm3.xlsx"'}
    )
