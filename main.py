"""
CIMA Planning v2.0 r3 — main.py
=================================
FastAPI backend para generación de reportes de planificación de compras.

Rutas:
  GET  /api/obtener-parametros   → config.json + fecha última modificación Forecast.xlsx
  POST /api/guardar-parametros   → guarda config.json
  POST /api/generar-reporte      → genera PDF o Excel (forecast_fecha incluida)
  POST /api/actualizar-forecast  → sube nuevo Forecast.xlsx

Archivo maestro: assets/Planning_CIMA_rev03.xlsm
"""

from __future__ import annotations

import asyncio
import json
import os
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from processor import DEFAULT_PARAMS, StockProcessor
from pdf_generator import generate_pdf

# ─── Rutas ────────────────────────────────────────────────────────────────────
BASE_DIR      = Path(__file__).parent
ASSETS_DIR    = BASE_DIR / "assets"
OUTPUT_DIR    = BASE_DIR / "reports"
STATIC_DIR    = BASE_DIR / "static"
CONFIG_PATH   = ASSETS_DIR / "config.json"
FORECAST_PATH = ASSETS_DIR / "Forecast.xlsx"
XLSM_PATH     = ASSETS_DIR / "Planning_CIMA_rev03.xlsm"
LOGO_PATH     = ASSETS_DIR / "logo_cima.png"
ROADMAP_LOGO  = ASSETS_DIR / "logo_roadmap.png"

for _d in (ASSETS_DIR, OUTPUT_DIR, STATIC_DIR):
    _d.mkdir(parents=True, exist_ok=True)

# ─── App ──────────────────────────────────────────────────────────────────────
app = FastAPI(title="CIMA Planning API", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"], allow_methods=["*"], allow_headers=["*"],
)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


# ─── Utilidades ───────────────────────────────────────────────────────────────

def _load_config() -> dict:
    if CONFIG_PATH.exists():
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return DEFAULT_PARAMS.copy()


def _save_config(data: dict) -> None:
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _get_forecast_fecha() -> str:
    """Fecha de última modificación de Forecast.xlsx en formato DD/MM/YYYY."""
    if FORECAST_PATH.exists():
        try:
            mtime = os.path.getmtime(str(FORECAST_PATH))
            return datetime.fromtimestamp(mtime).strftime("%d/%m/%Y")
        except Exception:
            pass
    return "Sin archivo"


def _cleanup(tmp_dir: Path) -> None:
    try:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    except Exception:
        pass


# ─── Parámetros ───────────────────────────────────────────────────────────────

@app.get("/api/obtener-parametros")
async def obtener_parametros():
    """Devuelve parámetros de reposición y fecha de última modificación del forecast."""
    config = _load_config()
    fecha  = await asyncio.to_thread(_get_forecast_fecha)
    return JSONResponse(content={"params": config, "forecast_fecha": fecha})


@app.post("/api/guardar-parametros")
async def guardar_parametros(body: dict):
    valid_seguridad = {"2 semanas", "3 semanas", "1 mes", "2 meses"}

    for familia, cfg in body.items():
        if not isinstance(cfg, dict):
            raise HTTPException(400, f"Parámetros inválidos para '{familia}'")
        lt = cfg.get("lead_time")
        ss = cfg.get("stock_seguridad")
        if lt is not None and (not isinstance(lt, (int, float)) or lt < 0):
            raise HTTPException(400, f"lead_time inválido para '{familia}': {lt}")
        if ss is not None and ss not in valid_seguridad:
            raise HTTPException(400, f"stock_seguridad inválido para '{familia}': '{ss}'")

    await asyncio.to_thread(_save_config, body)
    return JSONResponse(content={"ok": True, "mensaje": "Parámetros guardados correctamente."})


# ─── Forecast ─────────────────────────────────────────────────────────────────

@app.post("/api/actualizar-forecast")
async def actualizar_forecast(forecast: UploadFile = File(...)):
    ext = Path(forecast.filename).suffix.lower()
    if ext not in (".xlsx", ".xls"):
        raise HTTPException(400, "El forecast debe ser un archivo .xlsx o .xls")

    data = await forecast.read()

    def _write():
        with open(FORECAST_PATH, "wb") as f:
            f.write(data)

    await asyncio.to_thread(_write)
    fecha = await asyncio.to_thread(_get_forecast_fecha)
    return JSONResponse(content={
        "ok": True,
        "mensaje": f"Forecast actualizado ({len(data):,} bytes).",
        "forecast_fecha": fecha,
    })


# ─── Generación de reportes ───────────────────────────────────────────────────

@app.post("/api/generar-reporte")
async def generar_reporte(
    med:           UploadFile = File(..., description="XLS stock Medicamentos"),
    acc:           UploadFile = File(..., description="XLS stock Accesorios"),
    bal:           UploadFile = File(..., description="XLS stock Balanceados"),
    familia:       str        = Form(default="Todas"),
    output_format: str        = Form(default="pdf"),
):
    if output_format not in ("pdf", "excel"):
        raise HTTPException(400, "output_format debe ser 'pdf' o 'excel'")

    if not XLSM_PATH.exists():
        raise HTTPException(
            500,
            f"Archivo maestro no encontrado: {XLSM_PATH}. "
            "Copiá Planning_CIMA_rev03.xlsm a la carpeta assets/."
        )

    print("=" * 60, flush=True)
    print(f"[REQUEST] Formato={output_format}  Familia={familia}", flush=True)
    ts = datetime.now().strftime("%Y-%m-%d_%H%M")

    med_bytes = await med.read()
    acc_bytes = await acc.read()
    bal_bytes = await bal.read()
    print(f"[IO] Med:{len(med_bytes):,}  Acc:{len(acc_bytes):,}  Bal:{len(bal_bytes):,}", flush=True)

    # Fecha forecast (lectura de filesystem — fuera del thread es seguro)
    forecast_fecha = _get_forecast_fecha()

    def _run_all():
        tmp_dir = Path(tempfile.mkdtemp(prefix="cima_"))
        try:
            p_med = tmp_dir / Path(med.filename).name
            p_acc = tmp_dir / Path(acc.filename).name
            p_bal = tmp_dir / Path(bal.filename).name
            p_med.write_bytes(med_bytes)
            p_acc.write_bytes(acc_bytes)
            p_bal.write_bytes(bal_bytes)

            params = _load_config()
            proc   = StockProcessor(str(XLSM_PATH), str(FORECAST_PATH))
            df     = proc.process(
                path_med      = p_med,
                path_acc      = p_acc,
                path_bal      = p_bal,
                family_filter = familia,
                params        = params,
                debug_dir     = str(tmp_dir),
            )

            if len(df) == 0:
                raise ValueError(
                    "No hay artículos para pedir con los parámetros actuales. "
                    "Verificá el Forecast y los parámetros de reposición."
                )

            if output_format == "pdf":
                content = generate_pdf(
                    df,
                    logo_path         = str(LOGO_PATH) if LOGO_PATH.exists() else None,
                    roadmap_logo_path = str(ROADMAP_LOGO) if ROADMAP_LOGO.exists() else None,
                    single_family     = familia.upper() != "TODAS",
                    forecast_fecha    = forecast_fecha,
                )
                suffix = ".pdf"
                media  = "application/pdf"
                fname  = f"Reporte_CIMA_{ts}{suffix}"
            else:
                content = proc.to_excel_bytes(df)
                suffix  = ".xlsx"
                media   = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                fc_slug = forecast_fecha.replace("/", "-") if forecast_fecha != "Sin archivo" else "sin-fecha"
                fname   = f"Reporte_CIMA_{ts}_fc{fc_slug}{suffix}"

            out_path = OUTPUT_DIR / fname
            (tmp_dir / fname).write_bytes(content)
            shutil.copy2(str(tmp_dir / fname), str(out_path))

            debug_csv = tmp_dir / "debug_matematica.csv"
            if debug_csv.exists():
                shutil.copy2(str(debug_csv), str(OUTPUT_DIR / f"debug_{ts}.csv"))

            print(f"[DONE] {fname} ({len(content):,} bytes)", flush=True)
            print("=" * 60, flush=True)
            return out_path, fname, media

        except Exception as exc:
            _cleanup(tmp_dir)
            raise exc

    try:
        out_path, fname, media = await asyncio.to_thread(_run_all)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc))
    except Exception as exc:
        print(f"[ERROR] {type(exc).__name__}: {exc}", flush=True)
        raise HTTPException(status_code=500, detail=f"Error procesando: {exc}")

    return FileResponse(
        path=str(out_path),
        media_type=media,
        filename=fname,
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


# ─── Raíz ─────────────────────────────────────────────────────────────────────

@app.get("/")
async def root():
    index = BASE_DIR / "index.html"
    if index.exists():
        return FileResponse(str(index))
    return JSONResponse({"status": "CIMA Planning API v2.0", "docs": "/docs"})