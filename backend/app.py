"""
API FastAPI unificada para la Plataforma SSI Extractor.
Ejecutar desde la raíz: uvicorn backend.app:app --host 0.0.0.0 --port 8000
"""

import asyncio
import base64
import io
import json
import os
import tempfile
import uuid
from pathlib import Path
from typing import Any, Dict, List

import pandas as pd
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook
from playwright.async_api import async_playwright
from pydantic import BaseModel, Field

try:
    from .scraper import (
        ExtractionResult,
        ScraperConfig,
        SSIScraper,
        configurar_bloqueo_recursos,
        generar_csv_bytes,
        generar_excel_bytes,
        lanzar_navegador,
        limpiar_cui,
    )
except ImportError:
    from scraper import (
        ExtractionResult,
        ScraperConfig,
        SSIScraper,
        configurar_bloqueo_recursos,
        generar_csv_bytes,
        generar_excel_bytes,
        lanzar_navegador,
        limpiar_cui,
    )

app = FastAPI(title="Inversión Abierta · SSI Extractor API")

# Permite servir el frontend desde AWS Amplify / S3+CloudFront hacia este backend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

FRONTEND_DIR = Path(__file__).resolve().parent.parent / "frontend"
OUTPUT_DIR = Path(tempfile.gettempdir()) / "ssi_jobs"
OUTPUT_DIR.mkdir(exist_ok=True)

JOBS: Dict[str, Dict[str, Any]] = {}


class ParseExcelPayload(BaseModel):
    fileName: str = ""
    dataBase64: str


class ScrapeConfigPayload(BaseModel):
    target: str = "mef"
    autoDismissAlerts: bool = True
    timeoutSeconds: int = Field(default=45, ge=10, le=180)
    maxRetries: int = Field(default=3, ge=0, le=5)
    retryDelaySeconds: int = Field(default=2, ge=1, le=15)
    concurrency: int = Field(default=2, ge=1, le=5)


class StartScrapePayload(BaseModel):
    cuis: List[str]
    selectedFields: List[str]
    config: ScrapeConfigPayload = ScrapeConfigPayload()


def _emit_event(job_id: str, event: str, payload: Dict[str, Any]) -> None:
    job = JOBS[job_id]
    job["history"].append((event, payload))
    for q in list(job["listeners"]):
        q.put_nowait((event, payload))


@app.get("/api/health")
def health() -> Dict[str, str]:
    return {"status": "ok"}


@app.post("/api/parse-excel")
def parse_excel(payload: ParseExcelPayload) -> Dict[str, Any]:
    """Lee Excel/CSV enviado en base64 desde el frontend para mapear la columna CUI."""
    try:
        raw = base64.b64decode(payload.dataBase64)
        if len(raw) > 10 * 1024 * 1024:
            raise HTTPException(status_code=413, detail="El archivo supera 10 MB.")

        sheets: Dict[str, Any] = {}
        if payload.fileName.lower().endswith(".csv"):
            df = pd.read_csv(io.BytesIO(raw), dtype=str).fillna("")
            sheets["CSV"] = {"headers": list(df.columns), "rows": df.to_dict(orient="records")}
            return {"sheetNames": ["CSV"], "sheets": sheets}

        xls = pd.ExcelFile(io.BytesIO(raw))
        for sheet_name in xls.sheet_names:
            df = xls.parse(sheet_name, dtype=str).fillna("")
            sheets[sheet_name] = {"headers": list(df.columns), "rows": df.to_dict(orient="records")}
        return {"sheetNames": xls.sheet_names, "sheets": sheets}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"No se pudo leer el archivo: {e}")


@app.get("/api/excel-template")
def download_template() -> Response:
    wb = Workbook()
    ws = wb.active
    ws.title = "CUIs"
    ws.append(["CUI", "REFERENCIA"])
    ws.append(["2192834", "IE Junín"])
    ws.append(["2451029", "Agua Potable Anta"])
    ws.append(["2504118", "Centro de Salud Piura"])

    buf = io.BytesIO()
    wb.save(buf)
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="plantilla_cuis_ssi.xlsx"'},
    )


@app.post("/api/scrape/start")
async def start_scrape(payload: StartScrapePayload) -> Dict[str, str]:
    cuis = list(dict.fromkeys([limpiar_cui(c) for c in payload.cuis if limpiar_cui(c).isdigit()]))[:2000]
    if not cuis or not payload.selectedFields:
        raise HTTPException(status_code=400, detail="Envía al menos un CUI válido y un campo.")

    job_id = str(uuid.uuid4())
    JOBS[job_id] = {
        "cancelled": False,
        "done": False,
        "selectedFields": payload.selectedFields,
        "results": [],
        "history": [],
        "listeners": set(),
    }

    async def runner() -> None:
        cfg = ScraperConfig(
            target=payload.config.target,
            auto_dismiss_alerts=payload.config.autoDismissAlerts,
            timeout_seconds=payload.config.timeoutSeconds,
            max_retries=payload.config.maxRetries,
            retry_delay_seconds=payload.config.retryDelaySeconds,
            concurrency=payload.config.concurrency,
        )
        scraper = SSIScraper(cfg)
        metrics = {
            "processed": 0, "total": len(cuis), "success": 0,
            "alerts": 0, "retries": 0, "errors": 0,
        }

        queue_cuis: asyncio.Queue = asyncio.Queue()
        for c in cuis:
            queue_cuis.put_nowait(c)

        try:
            async with async_playwright() as p:
                browser = await lanzar_navegador(p, headless=True)
                workers_n = min(cfg.concurrency, len(cuis))

                async def worker() -> None:
                    # 1 contexto y 1 página por worker: bajo consumo de RAM en AWS Free Tier
                    ctx = await browser.new_context(viewport={"width": 1366, "height": 900})
                    await configurar_bloqueo_recursos(ctx)
                    page = await ctx.new_page()
                    try:
                        while not queue_cuis.empty() and not JOBS[job_id]["cancelled"]:
                            cui_actual = queue_cuis.get_nowait()
                            res = await scraper.scrape_single_cui(
                                page,
                                cui_actual,
                                payload.selectedFields,
                                log_cb=lambda m, lvl: _emit_event(job_id, "log", {"message": m, "level": lvl}),
                            )
                            metrics["processed"] += 1
                            metrics["alerts"] += res.alerts_closed
                            metrics["retries"] += res.retries_used
                            if res.status == "ok":
                                metrics["success"] += 1
                            else:
                                metrics["errors"] += 1

                            JOBS[job_id]["results"].append(res)
                            _emit_event(job_id, "progress", {
                                "metrics": dict(metrics),
                                "row": {
                                    "cui": res.cui,
                                    "status": res.status,
                                    "data": res.data,
                                    "alertsClosed": res.alerts_closed,
                                    "retriesUsed": res.retries_used,
                                    "error": res.error,
                                },
                            })
                    finally:
                        await ctx.close()

                await asyncio.gather(*[worker() for _ in range(workers_n)])
                await browser.close()
        except Exception as exc:
            _emit_event(job_id, "log", {"message": f"Error general: {exc}", "level": "err"})
        finally:
            JOBS[job_id]["done"] = True
            _emit_event(job_id, "done", {"metrics": metrics, "message": "Extracción finalizada."})

    asyncio.create_task(runner())
    return {"jobId": job_id}


@app.get("/api/scrape/stream/{job_id}")
async def stream_scrape(job_id: str) -> StreamingResponse:
    job = JOBS.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job no encontrado")

    q: asyncio.Queue = asyncio.Queue()
    for ev in job["history"]:
        q.put_nowait(ev)

    if not job["done"]:
        job["listeners"].add(q)

    async def event_generator():
        try:
            while True:
                event_name, data = await q.get()
                yield f"event: {event_name}\ndata: {json.dumps(data, ensure_ascii=False)}\n\n"
                if event_name == "done":
                    break
        finally:
            job["listeners"].discard(q)

    return StreamingResponse(event_generator(), media_type="text/event-stream")


@app.post("/api/scrape/cancel/{job_id}")
def cancel_scrape(job_id: str) -> Dict[str, bool]:
    job = JOBS.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job no encontrado")
    job["cancelled"] = True
    return {"ok": True}


@app.get("/api/scrape/export/{job_id}")
def export_job(job_id: str, format: str = "xlsx") -> Response:
    job = JOBS.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job no encontrado")

    if format == "csv":
        content = generar_csv_bytes(job["results"], job["selectedFields"])
        return Response(
            content=content,
            media_type="text/csv; charset=utf-8",
            headers={"Content-Disposition": 'attachment; filename="ssi_extraccion.csv"'},
        )

    content = generar_excel_bytes(job["results"], job["selectedFields"])
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="ssi_extraccion.xlsx"'},
    )


if FRONTEND_DIR.exists():
    @app.get("/mock-ssi", response_class=HTMLResponse)
    def mock_ssi_page() -> str:
        return """<!doctype html>
    <html lang="es"><head><meta charset="UTF-8"><title>SSI Simulación Local</title></head>
    <body style="font-family:Arial;margin:24px">
    <h2>Entorno de Prueba SSI Local (Playwright)</h2>
    <input id="txtCodigo" type="text" placeholder="CUI" />
    <button id="btnBuscar" type="button">Buscar</button>
    <div id="ssi-results-ready" data-ready="false"></div>
    <div id="ssi-content"></div>
    <div id="ssi-modal" class="modal" style="display:none">
        <p id="ssi-alert-message">Aviso SSI de prueba</p>
        <button id="ssi-alert-close-btn" class="btn-close" type="button">Cerrar</button>
    </div>
    <script>
        document.getElementById('ssi-alert-close-btn').onclick = () => {
        document.getElementById('ssi-modal').style.display = 'none';
        document.getElementById('ssi-modal').classList.remove('show');
        };
        document.getElementById('btnBuscar').onclick = () => {
        const cui = document.getElementById('txtCodigo').value.trim() || '2192834';
        document.getElementById('ssi-modal').style.display = 'block';
        document.getElementById('ssi-modal').classList.add('show');
        document.getElementById('ssi-content').innerHTML = `
            <table>
            <tr><th>CUI</th><td data-ssi-field="cui">${cui}</td></tr>
            <tr><th>Nombre</th><td data-ssi-field="nombre_inversion">PROYECTO DE PRUEBA ${cui}</td></tr>
            <tr><th>Costo Actualizado</th><td data-ssi-field="costo_actualizado">5,412,980.40</td></tr>
            <tr><th>PIM</th><td data-ssi-field="pim">1,850,000.00</td></tr>
            <tr><th>Devengado Año</th><td data-ssi-field="devengado_anio_vigente">1,420,850.00</td></tr>
            <tr><th>Avance Financiero</th><td data-ssi-field="avance_financiero_pct">75.93%</td></tr>
            <tr><th>Avance Físico</th><td data-ssi-field="avance_fisico_pct">78.50%</td></tr>
            </table>`;
        document.getElementById('ssi-results-ready').setAttribute('data-ready', 'true');
        };
    </script>
    </body></html>"""
    app.mount("/", StaticFiles(directory=str(FRONTEND_DIR), html=True), name="frontend")

if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)