"""
Roadmap Analytics — main.py v3.5
==================================
Cambios v3.5:
  - MOD 3: Stock files opcionales en Planning. Si el usuario no sube archivos,
    se usan automáticamente los .XLS de assets/. Endpoint archivos-status
    incluye fechas de los archivos de stock de assets/.
  - MOD 4: Caché en memoria para /api/dashboard/data. Se invalida cuando se
    suben o sobreescriben Compras o Ventas.
  - MOD 5: Validación estricta de columnas en endpoints OVERWRITE. Si el
    archivo nuevo no tiene las mismas columnas (nombre y cantidad) que el
    existente, se devuelve HTTP 400.
"""

from __future__ import annotations

import asyncio
import io
import json
import os
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from processor import DEFAULT_PARAMS, ForecastEngine, StockProcessor
from pdf_generator import generate_pdf

# ─── Rutas del proyecto ───────────────────────────────────────────────────────
BACKEND_DIR  = Path(__file__).parent
PROJECT_ROOT = BACKEND_DIR.parent
ASSETS_DIR   = PROJECT_ROOT / "assets"
STATIC_DIR   = PROJECT_ROOT / "static"
FRONTEND_DIR = PROJECT_ROOT / "frontend"
OUTPUT_DIR   = BACKEND_DIR  / "reports"

XLSM_PATH     = ASSETS_DIR / "Planning_CIMA_rev03.xlsm"
FORECAST_PATH = ASSETS_DIR / "Forecast.xlsx"
CONFIG_PATH   = ASSETS_DIR / "config.json"
LOGO_PATH     = STATIC_DIR / "logo_cima.png"
ROADMAP_LOGO  = STATIC_DIR / "logo_roadmap.png"
COMPRAS_PATH  = ASSETS_DIR / "compras 2023-2025 v2.xlsx"
VENTAS_PATH   = ASSETS_DIR / "Ventas 2023-2025 (todas las categorías).xlsx"
MAESTRO_PATH  = ASSETS_DIR / "Maestro de Productos.xlsx"
STOCK_PATHS   = {
    "med": ASSETS_DIR / "stock medicamentos.XLS",
    "acc": ASSETS_DIR / "stock accesorios.XLS",
    "bal": ASSETS_DIR / "stock balanceados.XLS",
}
MASTER_DOWNLOAD_MAP = {
    "compras":  COMPRAS_PATH,
    "ventas":   VENTAS_PATH,
    "maestro":  MAESTRO_PATH,
    "forecast": FORECAST_PATH,
    "planning": XLSM_PATH,
}

for _d in (ASSETS_DIR, STATIC_DIR, OUTPUT_DIR, FRONTEND_DIR):
    _d.mkdir(parents=True, exist_ok=True)

# ─── MOD 4: Caché del Dashboard ───────────────────────────────────────────────
# Se invalida al subir/sobrescribir Compras o Ventas.
_dashboard_cache: Optional[dict] = None


def _invalidate_dashboard_cache() -> None:
    global _dashboard_cache
    _dashboard_cache = None
    print("[CACHE] Dashboard cache invalidado.", flush=True)


# ─── App ──────────────────────────────────────────────────────────────────────
app = FastAPI(title="Roadmap Analytics API")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/")
async def root():
    index = FRONTEND_DIR / "index.html"
    if index.exists():
        return FileResponse(str(index))
    return JSONResponse({"status": "Roadmap Analytics API", "docs": "/docs"})


# ─── Utilidades generales ─────────────────────────────────────────────────────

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


def _get_mtime_str(path: Path) -> str:
    if path.exists():
        try:
            return datetime.fromtimestamp(os.path.getmtime(str(path))).strftime("%d/%m/%Y %H:%M")
        except Exception:
            pass
    return "Sin archivo"


def _get_forecast_fecha() -> str:
    return _get_mtime_str(FORECAST_PATH).split(" ")[0] if FORECAST_PATH.exists() else "Sin archivo"


def _cleanup(tmp_dir: Path) -> None:
    try:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    except Exception:
        pass


def _read_excel_auto(path: Path, **kwargs) -> Optional[pd.DataFrame]:
    if not path.exists():
        return None
    ext    = path.suffix.lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    try:
        return pd.read_excel(path, engine=engine, **kwargs)
    except Exception as e:
        print(f"[WARN] No se pudo leer {path.name}: {e}", flush=True)
        return None


def _normalize_col_names(df: pd.DataFrame) -> pd.DataFrame:
    import unicodedata
    def _clean(c: str) -> str:
        c = str(c).strip()
        c = "".join(ch for ch in unicodedata.normalize("NFD", c)
                    if unicodedata.category(ch) != "Mn")
        return c.lower()
    df.columns = [_clean(c) for c in df.columns]
    return df


def _validate_overwrite_cols(new_data: bytes, existing_path: Path,
                              new_filename: str = "") -> None:
    """
    MOD 5 — Validación estricta de columnas para sobrescritura.
    Compara cantidad y nombres de columnas entre el archivo nuevo y el existente.
    Lanza ValueError con mensaje descriptivo si no coinciden.
    """
    if not existing_path.exists():
        return  # Sin archivo previo, cualquier estructura es válida

    # Detectar engine del archivo nuevo (por extensión)
    ext_new = Path(new_filename).suffix.lower() if new_filename else ".xlsx"
    engine_new = "xlrd" if ext_new == ".xls" else "openpyxl"

    # Detectar engine del archivo existente
    ext_exist = existing_path.suffix.lower()
    engine_exist = "xlrd" if ext_exist == ".xls" else "openpyxl"

    try:
        new_df    = pd.read_excel(io.BytesIO(new_data), engine=engine_new, nrows=0)
        exist_df  = pd.read_excel(existing_path, engine=engine_exist, nrows=0)
    except Exception as exc:
        raise ValueError(f"No se pudo leer uno de los archivos para validar: {exc}")

    new_cols   = [str(c).strip() for c in new_df.columns]
    exist_cols = [str(c).strip() for c in exist_df.columns]

    if len(new_cols) != len(exist_cols):
        raise ValueError(
            f"Columnas incompatibles: el archivo tiene {len(new_cols)} columnas, "
            f"se esperaban {len(exist_cols)}. "
            f"Verificá que estés subiendo el archivo correcto."
        )

    mismatched = [
        (i + 1, n, e)
        for i, (n, e) in enumerate(zip(new_cols, exist_cols))
        if n != e
    ]
    if mismatched:
        examples = "; ".join(
            f"col {i}: '{n}' ≠ '{e}'"
            for i, n, e in mismatched[:4]
        )
        raise ValueError(
            f"Nombres de columnas incompatibles ({len(mismatched)} diferencias): {examples}. "
            f"El archivo debe tener exactamente las mismas columnas que el original."
        )


# ─── Parámetros ───────────────────────────────────────────────────────────────

@app.get("/api/obtener-parametros")
async def obtener_parametros():
    config = _load_config()
    fecha  = await asyncio.to_thread(_get_forecast_fecha)
    return JSONResponse({"params": config, "forecast_fecha": fecha})


@app.post("/api/guardar-parametros")
async def guardar_parametros(body: dict):
    valid_seg = {"2 semanas", "3 semanas", "1 mes", "2 meses"}
    for fam, cfg in body.items():
        if not isinstance(cfg, dict):
            raise HTTPException(400, f"Parámetros inválidos para '{fam}'")
        lt = cfg.get("lead_time")
        ss = cfg.get("stock_seguridad")
        if lt is not None and (not isinstance(lt, (int, float)) or lt < 0):
            raise HTTPException(400, f"lead_time inválido: {lt}")
        if ss is not None and ss not in valid_seg:
            raise HTTPException(400, f"stock_seguridad inválido: '{ss}'")
    await asyncio.to_thread(_save_config, body)
    return JSONResponse({"ok": True, "mensaje": "Parámetros guardados correctamente."})


@app.get("/api/archivos-status")
async def archivos_status():
    """
    MOD 3: Incluye fechas de los archivos de stock de assets/
    para que el usuario decida si necesita subir nuevos.
    """
    return JSONResponse({
        "compras":   _get_mtime_str(COMPRAS_PATH),
        "ventas":    _get_mtime_str(VENTAS_PATH),
        "maestro":   _get_mtime_str(MAESTRO_PATH),
        "forecast":  _get_mtime_str(FORECAST_PATH),
        "planning":  _get_mtime_str(XLSM_PATH),
        # stock files en assets/ — para info en UI de Planning
        "stock_med": _get_mtime_str(STOCK_PATHS["med"]),
        "stock_acc": _get_mtime_str(STOCK_PATHS["acc"]),
        "stock_bal": _get_mtime_str(STOCK_PATHS["bal"]),
    })


# ─── Planning: Resolución de archivos de stock ────────────────────────────────

def _resolve_stock_path(
    tmp: Path,
    uploaded_bytes: Optional[bytes],
    uploaded_name: str,
    fallback_path: Path,
    label: str,
) -> Path:
    """
    MOD 3 — Si se recibió un archivo uploaded, lo guarda en tmp y devuelve esa ruta.
    Si no, devuelve la ruta del archivo en assets/ (fallback).
    """
    if uploaded_bytes:
        dest = tmp / Path(uploaded_name).name
        dest.write_bytes(uploaded_bytes)
        return dest
    # Fallback a assets/
    if not fallback_path.exists():
        raise ValueError(
            f"No se subió el archivo de {label} y tampoco existe en assets/. "
            f"Subí el archivo o verificá la carpeta assets/."
        )
    print(f"[PLANNING] Usando stock de assets/ para {label}: {fallback_path.name}", flush=True)
    return fallback_path


# ─── Planning: Preview ───────────────────────────────────────────────────────

@app.post("/api/planning/preview")
async def planning_preview(
    med:     Optional[UploadFile] = File(None),
    acc:     Optional[UploadFile] = File(None),
    bal:     Optional[UploadFile] = File(None),
    familia: str = Form(default="Todas"),
):
    """
    MOD 3: archivos de stock opcionales.
    Si no se suben, usa los .XLS de assets/.
    """
    if not XLSM_PATH.exists():
        raise HTTPException(500, "Planning_CIMA_rev03.xlsm no encontrado en assets/.")

    med_b    = await med.read() if med and med.filename else None
    acc_b    = await acc.read() if acc and acc.filename else None
    bal_b    = await bal.read() if bal and bal.filename else None
    med_name = (med.filename or "stock_med.xls") if med else "stock_med.xls"
    acc_name = (acc.filename or "stock_acc.xls") if acc else "stock_acc.xls"
    bal_name = (bal.filename or "stock_bal.xls") if bal else "stock_bal.xls"
    params   = _load_config()

    def _run():
        tmp = Path(tempfile.mkdtemp(prefix="cima_prev_"))
        try:
            p_med = _resolve_stock_path(tmp, med_b, med_name, STOCK_PATHS["med"], "Medicamentos")
            p_acc = _resolve_stock_path(tmp, acc_b, acc_name, STOCK_PATHS["acc"], "Accesorios")
            p_bal = _resolve_stock_path(tmp, bal_b, bal_name, STOCK_PATHS["bal"], "Balanceados")

            proc   = StockProcessor(str(XLSM_PATH), str(FORECAST_PATH))
            df_all = proc.process_all(p_med, p_acc, p_bal, familia, params)

            def _status(row):
                q, sm = row["CANTIDAD"], row["S_MIN"]
                if q <= 0:               return "Sin Stock"
                if q < sm:               return "Faltante"
                if sm > 0 and q >= 3*sm: return "Sobrestock"
                return "Normal"

            df_all["STATUS"] = df_all.apply(_status, axis=1)
            sc    = df_all["STATUS"].value_counts().to_dict()
            total = len(df_all)
            fam_breakdown = []
            for fn, grp in df_all.groupby("FAMILIA"):
                s = grp["STATUS"].value_counts().to_dict()
                fam_breakdown.append({
                    "familia":    fn,
                    "sin_stock":  int(s.get("Sin Stock", 0)),
                    "faltante":   int(s.get("Faltante", 0)),
                    "normal":     int(s.get("Normal", 0)),
                    "sobrestock": int(s.get("Sobrestock", 0)),
                    "total":      len(grp),
                    "a_pedir":    int(grp["PEDIR"].sum()),
                })
            total_stock = int(df_all["CANTIDAD"].clip(lower=0).sum())
            return {
                "total_articulos": total,
                "total_stock":     total_stock,
                "sin_stock":       int(sc.get("Sin Stock", 0)),
                "faltante":        int(sc.get("Faltante", 0)),
                "normal":          int(sc.get("Normal", 0)),
                "sobrestock":      int(sc.get("Sobrestock", 0)),
                "articulos_pedir": int((df_all["PEDIR"] > 0).sum()),
                "unidades_pedir":  int(df_all["PEDIR"].sum()),
                "fam_breakdown":   fam_breakdown,
                "forecast_fecha":  _get_forecast_fecha(),
                "uso_stock_base":  not bool(med_b or acc_b or bal_b),
            }
        finally:
            _cleanup(tmp)

    try:
        result = await asyncio.to_thread(_run)
    except ValueError as exc:
        raise HTTPException(422, str(exc))
    except Exception as exc:
        raise HTTPException(500, f"Error en preview: {exc}")
    return JSONResponse(result)


# ─── Planning: Generar Reporte ────────────────────────────────────────────────

@app.post("/api/generar-reporte")
async def generar_reporte(
    med:           Optional[UploadFile] = File(None),
    acc:           Optional[UploadFile] = File(None),
    bal:           Optional[UploadFile] = File(None),
    familia:       str = Form(default="Todas"),
    output_format: str = Form(default="pdf"),
):
    if output_format not in ("pdf", "excel"):
        raise HTTPException(400, "output_format debe ser 'pdf' o 'excel'")
    if not XLSM_PATH.exists():
        raise HTTPException(500, "Planning_CIMA_rev03.xlsm no encontrado en assets/.")

    ts       = datetime.now().strftime("%Y-%m-%d_%H%M")
    med_b    = await med.read() if med and med.filename else None
    acc_b    = await acc.read() if acc and acc.filename else None
    bal_b    = await bal.read() if bal and bal.filename else None
    med_name = (med.filename or "stock_med.xls") if med else "stock_med.xls"
    acc_name = (acc.filename or "stock_acc.xls") if acc else "stock_acc.xls"
    bal_name = (bal.filename or "stock_bal.xls") if bal else "stock_bal.xls"
    params   = _load_config()
    fc_fecha = _get_forecast_fecha()

    def _run():
        tmp = Path(tempfile.mkdtemp(prefix="cima_rep_"))
        try:
            p_med = _resolve_stock_path(tmp, med_b, med_name, STOCK_PATHS["med"], "Medicamentos")
            p_acc = _resolve_stock_path(tmp, acc_b, acc_name, STOCK_PATHS["acc"], "Accesorios")
            p_bal = _resolve_stock_path(tmp, bal_b, bal_name, STOCK_PATHS["bal"], "Balanceados")

            proc = StockProcessor(str(XLSM_PATH), str(FORECAST_PATH))
            df   = proc.process(p_med, p_acc, p_bal, familia, params, str(tmp))
            if len(df) == 0:
                raise ValueError("No hay artículos para pedir. Verificá el Pronóstico y los parámetros.")

            if output_format == "pdf":
                content = generate_pdf(
                    df,
                    logo_path         = str(LOGO_PATH)    if LOGO_PATH.exists()    else None,
                    roadmap_logo_path = str(ROADMAP_LOGO) if ROADMAP_LOGO.exists() else None,
                    single_family     = familia.upper() != "TODAS",
                    forecast_fecha    = fc_fecha,
                )
                fname = f"Reporte_CIMA_{ts}.pdf"
                media = "application/pdf"
            else:
                content = proc.to_excel_bytes(df)
                fc_slug = fc_fecha.replace("/", "-") if fc_fecha != "Sin archivo" else "sin-fecha"
                fname   = f"Reporte_CIMA_{ts}_fc{fc_slug}.xlsx"
                media   = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

            out = OUTPUT_DIR / fname
            out.write_bytes(content)
            debug = tmp / "debug_matematica.csv"
            if debug.exists():
                shutil.copy2(str(debug), str(OUTPUT_DIR / f"debug_{ts}.csv"))
            return out, fname, media
        except Exception as exc:
            _cleanup(tmp); raise exc

    try:
        out, fname, media = await asyncio.to_thread(_run)
    except ValueError as exc:
        raise HTTPException(422, str(exc))
    except Exception as exc:
        raise HTTPException(500, f"Error procesando: {exc}")

    return FileResponse(str(out), media_type=media, filename=fname,
                        headers={"Content-Disposition": f'attachment; filename="{fname}"'})


# ─── Planning: Status de Stock ────────────────────────────────────────────────

@app.post("/api/planning/status-stock")
async def status_stock_excel(
    med:     Optional[UploadFile] = File(None),
    acc:     Optional[UploadFile] = File(None),
    bal:     Optional[UploadFile] = File(None),
    familia: str = Form(default="Todas"),
):
    if not XLSM_PATH.exists():
        raise HTTPException(500, "Planning_CIMA_rev03.xlsm no encontrado en assets/.")

    ts     = datetime.now().strftime("%Y-%m-%d_%H%M")
    med_b  = await med.read() if med and med.filename else None
    acc_b  = await acc.read() if acc and acc.filename else None
    bal_b  = await bal.read() if bal and bal.filename else None
    med_name = (med.filename or "stock_med.xls") if med else "stock_med.xls"
    acc_name = (acc.filename or "stock_acc.xls") if acc else "stock_acc.xls"
    bal_name = (bal.filename or "stock_bal.xls") if bal else "stock_bal.xls"
    params = _load_config()

    def _run():
        tmp = Path(tempfile.mkdtemp(prefix="cima_sts_"))
        try:
            p_med = _resolve_stock_path(tmp, med_b, med_name, STOCK_PATHS["med"], "Medicamentos")
            p_acc = _resolve_stock_path(tmp, acc_b, acc_name, STOCK_PATHS["acc"], "Accesorios")
            p_bal = _resolve_stock_path(tmp, bal_b, bal_name, STOCK_PATHS["bal"], "Balanceados")

            proc    = StockProcessor(str(XLSM_PATH), str(FORECAST_PATH))
            content = proc.to_status_excel_bytes(p_med, p_acc, p_bal, familia, params)
            fname   = f"Status_Stock_CIMA_{ts}.xlsx"
            out     = OUTPUT_DIR / fname
            out.write_bytes(content)
            return out, fname
        finally:
            _cleanup(tmp)

    try:
        out, fname = await asyncio.to_thread(_run)
    except ValueError as exc:
        raise HTTPException(422, str(exc))
    except Exception as exc:
        raise HTTPException(500, f"Error generando status: {exc}")

    media = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return FileResponse(str(out), media_type=media, filename=fname,
                        headers={"Content-Disposition": f'attachment; filename="{fname}"'})


# ─── Forecast: Filtros ────────────────────────────────────────────────────────

@app.get("/api/forecast/filtros")
async def forecast_filtros():
    def _run():
        return ForecastEngine.get_forecast_filtros(
            forecast_path = FORECAST_PATH,
            maestro_path  = MAESTRO_PATH if MAESTRO_PATH.exists() else None,
        )
    try:
        result = await asyncio.to_thread(_run)
    except Exception as exc:
        raise HTTPException(500, f"Error obteniendo filtros: {exc}")
    return JSONResponse(result)


# ─── Forecast: Serie de tiempo ────────────────────────────────────────────────

@app.post("/api/forecast/timeseries")
async def forecast_timeseries(
    familia:   str = Form(default="Todas"),
    categoria: str = Form(default="Todas"),
    articulo:  str = Form(default=""),
):
    def _run():
        return ForecastEngine.get_timeseries_for_chart(
            ventas_path   = VENTAS_PATH,
            forecast_path = FORECAST_PATH,
            maestro_path  = MAESTRO_PATH if MAESTRO_PATH.exists() else None,
            familia   = familia,
            categoria = categoria,
            articulo  = articulo,
        )
    try:
        result = await asyncio.to_thread(_run)
    except Exception as exc:
        raise HTTPException(500, f"Error generando timeseries: {exc}")
    return JSONResponse(result)


# ─── Dashboard — con caché ────────────────────────────────────────────────────

@app.get("/api/dashboard/data")
async def dashboard_data():
    """
    MOD 4: Devuelve el caché si está disponible. Solo recalcula si el caché
    fue invalidado (al subir/sobrescribir Compras o Ventas).
    """
    global _dashboard_cache
    if _dashboard_cache is not None:
        print("[CACHE] Dashboard servido desde caché.", flush=True)
        return JSONResponse(_dashboard_cache)
    try:
        D = await asyncio.to_thread(_compute_dashboard)
        _dashboard_cache = D
        print("[CACHE] Dashboard calculado y guardado en caché.", flush=True)
        return JSONResponse(D)
    except Exception as exc:
        print(f"[DASH ERROR] {type(exc).__name__}: {exc}", flush=True)
        raise HTTPException(500, f"Error computando dashboard: {exc}")


def _compute_dashboard() -> dict:
    MES = list(range(1, 13))

    def fix_num(v) -> float:
        if v is None:
            return 0.0
        if isinstance(v, (int, np.integer)):
            return float(v)
        if isinstance(v, (float, np.floating)):
            return 0.0 if np.isnan(v) else float(v)
        try:
            s = str(v).strip().replace('\xa0', '').replace(' ', '')
            if not s or s.lower() in ('nan', 'none', ''):
                return 0.0
            if ',' in s and '.' in s:
                return float(s.replace('.', '').replace(',', '.'))
            if ',' in s:
                return float(s.replace(',', '.'))
            return float(s)
        except Exception:
            return 0.0

    def parse_dt(v):
        if v is None:
            return None
        if isinstance(v, (datetime, pd.Timestamp)):
            return pd.Timestamp(v)
        try:
            return pd.to_datetime(v, dayfirst=True, errors="coerce")
        except Exception:
            return None

    def gbsum(rows: list, kf, vf) -> dict:
        m: dict = {}
        for r in rows:
            k = kf(r)
            if k is None:
                continue
            m[k] = m.get(k, 0) + (vf(r) or 0)
        return m

    # ── VENTAS ────────────────────────────────────────────────────────────────
    vrows: list = []
    df_v = _read_excel_auto(VENTAS_PATH)
    if df_v is not None and len(df_v):
        df_v = _normalize_col_names(df_v)
        cols = list(df_v.columns)
        fc  = next((c for c in cols if "fecha" in c or "emisi" in c), cols[0])
        qc  = next((c for c in cols if "cantidad" in c), "")
        fmc = next((c for c in cols if "familia" in c or "categor" in c), "")
        adc = next((c for c in cols if "articulo desc" in c or ("articulo" in c and "desc" in c)), "")
        dc  = next((c for c in cols if c.startswith("descripc") and c not in (fmc, adc)), "")
        clc = next((c for c in cols if "denominaci" in c or "razon" in c), "")
        for _, row in df_v.iterrows():
            f = parse_dt(row.get(fc))
            if f is None or pd.isnull(f):
                continue
            vrows.append({
                "f":   f,
                "q":   fix_num(row.get(qc, 0)) if qc else 0,
                "fam": str(row.get(fmc, "") or "") if fmc else "",
                "ad":  str(row.get(adc, "") or "") if adc else "",
                "desc":str(row.get(dc,  "") or "") if dc  else "",
                "cl":  str(row.get(clc, "") or "") if clc else "",
                "yr":  int(f.year),
                "mo":  int(f.month),
            })

    print(f"[DASH] Ventas: {len(vrows)} filas", flush=True)
    years_v = sorted(set(r["yr"] for r in vrows if r["yr"] >= 2020)) if vrows else [datetime.now().year]

    kv: dict = {}; ventas_mes_anio_dict: dict = {}; ventas_fam_anio: dict = {}
    ventas_cat_anio: dict = {}; ventas_cat3_anio: dict = {}
    ventas_subcat_anio: dict = {}; top_prods_anio: dict = {}
    ventas_anio: list = []; total_ventas_anio: dict = {}
    cima_kv: dict = {}; cima_mes_anio: dict = {}
    cima_subcat_anio: dict = {}; cima_top_anio: dict = {}
    cima_clientes_anio: dict = {}

    all_years_set = set(years_v)
    for yr in sorted(all_years_set):
        sub = [r for r in vrows if r["yr"] == yr]
        byM = gbsum(sub, lambda r: r["mo"], lambda r: r["q"])
        ventas_mes_anio_dict[str(yr)] = {str(m): round(byM.get(m, 0)) for m in MES}
        kv[str(yr)] = {
            "unidades": round(sum(r["q"] for r in sub)),
            "tx":       len(sub),
            "clientes": len(set(r["cl"] for r in sub if r["cl"])),
        }
        fam_d = gbsum(sub, lambda r: r["fam"] or "Sin Categoría", lambda r: r["q"])
        ventas_fam_anio[str(yr)]  = {k: round(v) for k, v in fam_d.items()}
        ventas_cat_anio[str(yr)]  = sorted(
            [{"categoria": k, "unidades": round(v)} for k, v in fam_d.items()],
            key=lambda x: -x["unidades"])[:10]
        top3 = sorted(fam_d.items(), key=lambda x: -x[1])[:3]
        ventas_cat3_anio[str(yr)] = [{"cat": k, "unidades": round(v)} for k, v in top3]
        subc = gbsum(sub, lambda r: r["desc"] or "Sin Desc.", lambda r: r["q"])
        ventas_subcat_anio[str(yr)] = sorted(
            [{"subcat": k, "unidades": round(v)} for k, v in subc.items()],
            key=lambda x: -x["unidades"])[:12]
        tpd = gbsum(sub, lambda r: r["ad"] or "Sin Artículo", lambda r: r["q"])
        top_prods_anio[str(yr)] = sorted(
            [{"producto": k, "unidades": round(v)} for k, v in tpd.items()],
            key=lambda x: -x["unidades"])[:15]
        total_ventas_anio[str(yr)] = kv[str(yr)]["unidades"]

        cima_sub = [r for r in sub if "CIMA" in r["fam"].upper() or "SERVIC" in r["fam"].upper()]
        cima_kv[str(yr)] = {
            "unidades": round(sum(r["q"] for r in cima_sub)),
            "tx":       len(cima_sub),
            "clientes": len(set(r["cl"] for r in cima_sub if r["cl"])),
        }
        c_byM = gbsum(cima_sub, lambda r: r["mo"], lambda r: r["q"])
        cima_mes_anio[str(yr)] = {str(m): round(c_byM.get(m, 0)) for m in MES}
        cs = gbsum(cima_sub, lambda r: r["desc"] or "Sin Desc.", lambda r: r["q"])
        cima_subcat_anio[str(yr)] = sorted(
            [{"subcat": k, "unidades": round(v)} for k, v in cs.items()],
            key=lambda x: -x["unidades"])
        ct = gbsum(cima_sub, lambda r: r["ad"] or "Sin Artículo", lambda r: r["q"])
        cima_top_anio[str(yr)] = sorted(
            [{"producto": k, "unidades": round(v)} for k, v in ct.items()],
            key=lambda x: -x["unidades"])[:10]
        cc = gbsum(cima_sub, lambda r: r["cl"] or "Sin Cliente", lambda r: r["q"])
        cima_clientes_anio[str(yr)] = sorted(
            [{"cliente": k, "unidades": round(v)} for k, v in cc.items()],
            key=lambda x: -x["unidades"])[:10]

    all_fam = gbsum(vrows, lambda r: r["fam"] or "Sin Categoría", lambda r: r["q"])
    kv["all"] = {
        "unidades": round(sum(r["q"] for r in vrows)),
        "tx":       len(vrows),
        "clientes": len(set(r["cl"] for r in vrows if r["cl"])),
    }
    total_ventas_anio["all"] = kv["all"]["unidades"]
    ventas_cat_anio["all"]  = sorted(
        [{"categoria": k, "unidades": round(v)} for k, v in all_fam.items()],
        key=lambda x: -x["unidades"])[:10]
    ventas_cat3_anio["all"] = sorted(
        [{"cat": k, "unidades": round(v)} for k, v in all_fam.items()],
        key=lambda x: -x["unidades"])[:3]
    all_subc = gbsum(vrows, lambda r: r["desc"] or "Sin Desc.", lambda r: r["q"])
    ventas_subcat_anio["all"] = sorted(
        [{"subcat": k, "unidades": round(v)} for k, v in all_subc.items()],
        key=lambda x: -x["unidades"])[:12]
    all_tp = gbsum(vrows, lambda r: r["ad"] or "Sin Artículo", lambda r: r["q"])
    top_prods_anio["all"] = sorted(
        [{"producto": k, "unidades": round(v)} for k, v in all_tp.items()],
        key=lambda x: -x["unidades"])[:15]
    ventas_anio = [{"Año": yr, "unidades": kv[str(yr)]["unidades"]} for yr in sorted(all_years_set)]

    cima_all = [r for r in vrows if "CIMA" in r["fam"].upper() or "SERVIC" in r["fam"].upper()]
    cima_kv["all"] = {
        "unidades": round(sum(r["q"] for r in cima_all)),
        "tx":       len(cima_all),
        "clientes": len(set(r["cl"] for r in cima_all if r["cl"])),
    }
    all_ym: dict = {}
    for r in vrows:
        ym = f"{r['yr']}-{str(r['mo']).zfill(2)}"
        all_ym[ym] = round(all_ym.get(ym, 0) + r["q"])
    ventas_mes_anio_dict["all"] = all_ym
    cs_all = gbsum(cima_all, lambda r: r["desc"] or "Sin Desc.", lambda r: r["q"])
    cima_subcat_anio["all"] = sorted(
        [{"subcat": k, "unidades": round(v)} for k, v in cs_all.items()],
        key=lambda x: -x["unidades"])
    ct_all = gbsum(cima_all, lambda r: r["ad"] or "Sin Artículo", lambda r: r["q"])
    cima_top_anio["all"] = sorted(
        [{"producto": k, "unidades": round(v)} for k, v in ct_all.items()],
        key=lambda x: -x["unidades"])[:10]
    cc_all = gbsum(cima_all, lambda r: r["cl"] or "Sin Cliente", lambda r: r["q"])
    cima_clientes_anio["all"] = sorted(
        [{"cliente": k, "unidades": round(v)} for k, v in cc_all.items()],
        key=lambda x: -x["unidades"])[:10]
    cima_mes_anio["all"] = all_ym
    cima_anio = [{"Año": yr, "unidades": cima_kv[str(yr)]["unidades"]} for yr in sorted(all_years_set)]

    # ── COMPRAS ───────────────────────────────────────────────────────────────
    crows: list = []
    df_c = _read_excel_auto(COMPRAS_PATH)
    if df_c is not None and len(df_c):
        df_c = _normalize_col_names(df_c)
        cols = list(df_c.columns)
        fc   = next((c for c in cols if "emisi" in c or "fecha" in c), cols[0])
        qc   = next((c for c in cols if "cantidad" in c), "")
        pc   = next((c for c in cols if "nombre" in c or "proveedor" in c), "")
        for _, row in df_c.iterrows():
            f = parse_dt(row.get(fc))
            if f is None or pd.isnull(f):
                continue
            crows.append({
                "f":    f,
                "q":    fix_num(row.get(qc, 0)) if qc else 0,
                "prov": str(row.get(pc, "") or "") if pc else "",
                "yr":   int(f.year),
                "mo":   int(f.month),
            })

    print(f"[DASH] Compras: {len(crows)} filas", flush=True)
    years_c = sorted(set(r["yr"] for r in crows if r["yr"] >= 2020)) if crows else years_v
    all_years_c = set(years_v) | set(years_c)

    kc: dict = {}; compras_mes_anio: dict = {}; top_provs_anio: dict = {}
    for yr in sorted(all_years_c):
        sub = [r for r in crows if r["yr"] == yr]
        byM = gbsum(sub, lambda r: r["mo"], lambda r: r["q"])
        compras_mes_anio[str(yr)] = {str(m): round(byM.get(m, 0)) for m in MES}
        kc[str(yr)] = {
            "unidades":    round(sum(r["q"] for r in sub)),
            "tx":          len(sub),
            "proveedores": len(set(r["prov"] for r in sub if r["prov"])),
        }
        pv = gbsum(sub, lambda r: r["prov"] or "Sin Proveedor", lambda r: r["q"])
        top_provs_anio[str(yr)] = sorted(
            [{"proveedor": k, "unidades": round(v)} for k, v in pv.items()],
            key=lambda x: -x["unidades"])[:10]

    kc["all"] = {
        "unidades":    round(sum(r["q"] for r in crows)),
        "tx":          len(crows),
        "proveedores": len(set(r["prov"] for r in crows if r["prov"])),
    }
    all_ym_c: dict = {}
    for r in crows:
        ym = f"{r['yr']}-{str(r['mo']).zfill(2)}"
        all_ym_c[ym] = round(all_ym_c.get(ym, 0) + r["q"])
    compras_mes_anio["all"] = all_ym_c
    pv_all = gbsum(crows, lambda r: r["prov"] or "Sin Proveedor", lambda r: r["q"])
    top_provs_anio["all"] = sorted(
        [{"proveedor": k, "unidades": round(v)} for k, v in pv_all.items()],
        key=lambda x: -x["unidades"])[:10]

    # ── STOCK ─────────────────────────────────────────────────────────────────
    stock_items: list = []
    for spath in STOCK_PATHS.values():
        df_s = _read_excel_auto(spath)
        if df_s is None or not len(df_s):
            continue
        df_s = _normalize_col_names(df_s)
        cols = list(df_s.columns)
        ac  = next((c for c in cols if c.startswith("articulo") and "desc" not in c), cols[0] if cols else "")
        adc = next((c for c in cols if "articulo desc" in c or ("articulo" in c and "desc" in c)), "")
        qc  = next((c for c in cols if c == "cantidad"), "")
        mc  = next((c for c in cols if "minimo" in c or c.startswith("min")), "")
        for _, row in df_s.iterrows():
            q_raw = fix_num(row.get(qc, 0)) if qc else 0
            q  = max(0.0, q_raw)
            mn = max(0.0, fix_num(row.get(mc, 0)) if mc else 0)
            stock_items.append({
                "art":  str(row.get(ac, "") or ""),
                "desc": str(row.get(adc, "") or "") if adc else "",
                "q":    q, "min": mn, "dif": q - mn,
            })

    vh = gbsum(vrows, lambda r: r["ad"] or "", lambda r: r["q"])
    if stock_items:
        stock_kpis = {
            "total_productos": len(stock_items),
            "total_unidades":  int(sum(r["q"] for r in stock_items)),
            "sin_stock":       sum(1 for r in stock_items if r["q"] <= 0),
            "por_reponer":     sum(1 for r in stock_items if r["dif"] < 0),
            "en_exceso":       sum(1 for r in stock_items if r["min"] > 0 and r["q"] >= 3 * r["min"]),
        }
        stock_critico = sorted(
            [{"Artículo descripción": r["desc"], "Cantidad": r["q"],
              "Mínimo rep.": r["min"], "Diferencia": r["dif"],
              "ventas_total": round(vh.get(r["desc"], 0))}
             for r in stock_items if r["dif"] < 0],
            key=lambda x: -x["ventas_total"],
        )[:20]
    else:
        stock_kpis    = {"total_productos": 0, "total_unidades": 0,
                         "sin_stock": 0, "por_reponer": 0, "en_exceso": 0}
        stock_critico = []

    available_years = sorted(set(years_v) | set(years_c))

    return {
        "available_years":       [str(y) for y in available_years],
        "kv":                    kv,
        "ventas_mes_anio_dict":  ventas_mes_anio_dict,
        "ventas_fam_anio":       ventas_fam_anio,
        "ventas_cat_anio":       ventas_cat_anio,
        "ventas_cat3_anio":      ventas_cat3_anio,
        "ventas_subcat_anio":    ventas_subcat_anio,
        "top_prods_anio":        top_prods_anio,
        "ventas_anio":           ventas_anio,
        "total_ventas_anio":     total_ventas_anio,
        "kc":                    kc,
        "compras_mes_anio":      compras_mes_anio,
        "top_provs_anio":        top_provs_anio,
        "stock_kpis":            stock_kpis,
        "stock_critico":         stock_critico,
        "cima_kv":               cima_kv,
        "cima_mes_anio":         cima_mes_anio,
        "cima_subcat_anio":      cima_subcat_anio,
        "cima_top_anio":         cima_top_anio,
        "cima_clientes_anio":    cima_clientes_anio,
        "cima_anio":             cima_anio,
    }


# ─── MDM: Descarga ────────────────────────────────────────────────────────────

@app.get("/api/mdm/download/{tipo}")
async def mdm_download(tipo: str):
    path = MASTER_DOWNLOAD_MAP.get(tipo)
    if path is None:
        raise HTTPException(404, f"Tipo desconocido: '{tipo}'")
    if not path.exists():
        raise HTTPException(404, f"Archivo no encontrado: {path.name}")
    ext   = path.suffix.lower()
    media = ("application/vnd.ms-excel" if ext == ".xls"
             else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    return FileResponse(str(path), filename=path.name, media_type=media,
                        headers={"Content-Disposition": f'attachment; filename="{path.name}"'})


# ─── MDM: APPEND Compras ─────────────────────────────────────────────────────

@app.post("/api/mdm/upload-compras")
async def mdm_upload_compras(file: UploadFile = File(...)):
    data = await file.read()
    def _process():
        ext    = Path(file.filename).suffix.lower()
        engine = "xlrd" if ext == ".xls" else "openpyxl"
        new_df = pd.read_excel(io.BytesIO(data), engine=engine)
        emision_col = None
        for c in new_df.columns:
            if "emisi" in str(c).lower() or "fecha" in str(c).lower():
                emision_col = c; break
        if emision_col is None and len(new_df.columns) > 0:
            emision_col = new_df.columns[0]
        if emision_col is not None:
            mask_sub = new_df[emision_col].astype(str).str.lower().str.contains("subtotal", na=False)
            new_df   = new_df[~mask_sub].reset_index(drop=True)
        if COMPRAS_PATH.exists():
            master = pd.read_excel(COMPRAS_PATH, engine="openpyxl")
            if len(new_df.columns) != len(master.columns):
                raise ValueError(f"Columnas incompatibles: {len(new_df.columns)} vs {len(master.columns)}")
            new_df.columns = master.columns
            combined = pd.concat([master, new_df], ignore_index=True)
        else:
            combined = new_df
        combined.to_excel(COMPRAS_PATH, index=False, engine="openpyxl")
        return len(new_df)
    try:
        n = await asyncio.to_thread(_process)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        raise HTTPException(500, f"Error procesando compras: {exc}")
    _invalidate_dashboard_cache()
    return JSONResponse({"ok": True, "filas_agregadas": n, "ultima_mod": _get_mtime_str(COMPRAS_PATH)})


# ─── MDM: OVERWRITE Compras (con validación de columnas) ─────────────────────

@app.post("/api/mdm/overwrite-compras")
async def mdm_overwrite_compras(file: UploadFile = File(...)):
    """MOD 5: Reemplaza compras con validación estricta de columnas."""
    data = await file.read()
    def _validate():
        _validate_overwrite_cols(data, COMPRAS_PATH, file.filename or "")
    try:
        await asyncio.to_thread(_validate)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    await asyncio.to_thread(lambda: COMPRAS_PATH.write_bytes(data))
    _invalidate_dashboard_cache()
    return JSONResponse({"ok": True, "mensaje": "Archivo de compras sobrescrito.",
                         "ultima_mod": _get_mtime_str(COMPRAS_PATH)})


# ─── MDM: APPEND Ventas ──────────────────────────────────────────────────────

@app.post("/api/mdm/upload-ventas")
async def mdm_upload_ventas(file: UploadFile = File(...)):
    data = await file.read()
    def _process():
        ext    = Path(file.filename).suffix.lower()
        engine = "xlrd" if ext == ".xls" else "openpyxl"
        new_df = pd.read_excel(io.BytesIO(data), engine=engine)
        if VENTAS_PATH.exists():
            master = pd.read_excel(VENTAS_PATH, engine="openpyxl")
            if len(new_df.columns) != len(master.columns):
                raise ValueError(f"Columnas incompatibles: {len(new_df.columns)} vs {len(master.columns)}")
            new_df.columns = master.columns
            combined = pd.concat([master, new_df], ignore_index=True)
        else:
            combined = new_df
        combined.to_excel(VENTAS_PATH, index=False, engine="openpyxl")
        return len(new_df)
    try:
        n = await asyncio.to_thread(_process)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        raise HTTPException(500, f"Error procesando ventas: {exc}")

    _invalidate_dashboard_cache()

    if MAESTRO_PATH.exists():
        async def _recalc():
            def _run_fc():
                try:
                    ForecastEngine.run_and_save(VENTAS_PATH, MAESTRO_PATH, FORECAST_PATH)
                    print("[MDM-VENTAS] Pronóstico recalculado.", flush=True)
                except Exception as exc2:
                    print(f"[MDM-VENTAS] Warn: {exc2}", flush=True)
            await asyncio.to_thread(_run_fc)
        asyncio.create_task(_recalc())

    return JSONResponse({"ok": True, "filas_agregadas": n, "ultima_mod": _get_mtime_str(VENTAS_PATH)})


# ─── MDM: OVERWRITE Ventas (con validación de columnas) ──────────────────────

@app.post("/api/mdm/overwrite-ventas")
async def mdm_overwrite_ventas(file: UploadFile = File(...)):
    """MOD 5: Reemplaza ventas con validación estricta de columnas."""
    data = await file.read()
    def _validate():
        _validate_overwrite_cols(data, VENTAS_PATH, file.filename or "")
    try:
        await asyncio.to_thread(_validate)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    await asyncio.to_thread(lambda: VENTAS_PATH.write_bytes(data))
    _invalidate_dashboard_cache()

    if MAESTRO_PATH.exists():
        async def _recalc():
            def _run_fc():
                try:
                    ForecastEngine.run_and_save(VENTAS_PATH, MAESTRO_PATH, FORECAST_PATH)
                    print("[MDM-OVERWRITE] Pronóstico recalculado.", flush=True)
                except Exception as exc2:
                    print(f"[MDM-OVERWRITE] Warn: {exc2}", flush=True)
            await asyncio.to_thread(_run_fc)
        asyncio.create_task(_recalc())

    return JSONResponse({"ok": True, "mensaje": "Archivo de ventas sobrescrito.",
                         "ultima_mod": _get_mtime_str(VENTAS_PATH)})


# ─── MDM: APPEND Maestro ─────────────────────────────────────────────────────

@app.post("/api/mdm/upload-maestro")
async def mdm_upload_maestro(file: UploadFile = File(...)):
    data = await file.read()
    def _process():
        ext    = Path(file.filename).suffix.lower()
        engine = "xlrd" if ext == ".xls" else "openpyxl"
        new_df = pd.read_excel(io.BytesIO(data), engine=engine)
        new_df.columns = [str(c).strip() for c in new_df.columns]
        def _find_cod(cols):
            import unicodedata
            for c in cols:
                cn = "".join(ch for ch in unicodedata.normalize("NFD", str(c).lower())
                             if unicodedata.category(ch) != "Mn")
                if "articulo" in cn and "desc" not in cn:
                    return c
            return cols[0] if cols else None
        cod_new = _find_cod(list(new_df.columns))
        if cod_new:
            new_df[cod_new] = new_df[cod_new].astype(str).str.strip()
        if MAESTRO_PATH.exists():
            master = pd.read_excel(MAESTRO_PATH, engine="openpyxl")
            master.columns = [str(c).strip() for c in master.columns]
            if len(new_df.columns) != len(master.columns):
                raise ValueError(f"Columnas incompatibles: {len(new_df.columns)} vs {len(master.columns)}")
            cod_m    = _find_cod(list(master.columns))
            existing = set(master[cod_m].astype(str).str.strip().tolist()) if cod_m else set()
            new_df.columns = master.columns
            novelty  = new_df[~new_df[master.columns[0]].isin(existing)]
            combined = pd.concat([master, novelty], ignore_index=True)
            n_new    = len(novelty)
        else:
            combined = new_df; n_new = len(new_df)
        combined.to_excel(MAESTRO_PATH, index=False, engine="openpyxl")
        return n_new
    try:
        n = await asyncio.to_thread(_process)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        raise HTTPException(500, f"Error procesando maestro: {exc}")
    return JSONResponse({"ok": True, "codigos_nuevos_agregados": n,
                         "ultima_mod": _get_mtime_str(MAESTRO_PATH)})


# ─── MDM: OVERWRITE Maestro (con validación de columnas) ─────────────────────

@app.post("/api/mdm/overwrite-maestro")
async def mdm_overwrite_maestro(file: UploadFile = File(...)):
    """MOD 5: Reemplaza Maestro de Productos con validación estricta de columnas."""
    data = await file.read()
    def _validate():
        _validate_overwrite_cols(data, MAESTRO_PATH, file.filename or "")
    try:
        await asyncio.to_thread(_validate)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    await asyncio.to_thread(lambda: MAESTRO_PATH.write_bytes(data))
    return JSONResponse({"ok": True, "mensaje": "Maestro de Productos sobrescrito.",
                         "ultima_mod": _get_mtime_str(MAESTRO_PATH)})


# ─── MDM: Upload / Overwrite Forecast ────────────────────────────────────────

@app.post("/api/mdm/upload-forecast")
async def mdm_upload_forecast(file: UploadFile = File(...)):
    ext = Path(file.filename).suffix.lower()
    if ext not in (".xlsx", ".xls"):
        raise HTTPException(400, "El pronóstico debe ser .xlsx o .xls")
    data = await file.read()
    await asyncio.to_thread(lambda: FORECAST_PATH.write_bytes(data))
    fecha = _get_forecast_fecha()
    return JSONResponse({
        "ok": True, "mensaje": f"Pronóstico actualizado ({len(data):,} bytes).",
        "forecast_fecha": fecha, "ultima_mod": _get_mtime_str(FORECAST_PATH),
    })


@app.post("/api/mdm/overwrite-forecast")
async def mdm_overwrite_forecast(file: UploadFile = File(...)):
    """Sobrescribe Forecast.xlsx con validación de columnas."""
    ext = Path(file.filename).suffix.lower()
    if ext not in (".xlsx", ".xls"):
        raise HTTPException(400, "El pronóstico debe ser .xlsx o .xls")
    data = await file.read()
    def _validate():
        _validate_overwrite_cols(data, FORECAST_PATH, file.filename or "")
    try:
        await asyncio.to_thread(_validate)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    await asyncio.to_thread(lambda: FORECAST_PATH.write_bytes(data))
    fecha = _get_forecast_fecha()
    return JSONResponse({
        "ok": True, "mensaje": "Pronóstico sobrescrito.",
        "forecast_fecha": fecha, "ultima_mod": _get_mtime_str(FORECAST_PATH),
    })


# ─── MDM: Motor IA — Run Forecast ────────────────────────────────────────────

@app.post("/api/mdm/run-forecast")
async def mdm_run_forecast():
    for req_path, label in [
        (VENTAS_PATH,  "Ventas 2023-2025 (todas las categorías).xlsx"),
        (MAESTRO_PATH, "Maestro de Productos.xlsx"),
    ]:
        if not req_path.exists():
            raise HTTPException(404, f"Archivo requerido no encontrado: '{label}'.")

    def _run():
        return ForecastEngine.run_and_save(VENTAS_PATH, MAESTRO_PATH, FORECAST_PATH)

    try:
        stats = await asyncio.to_thread(_run)
    except RuntimeError as exc:
        raise HTTPException(503, str(exc))
    except Exception as exc:
        raise HTTPException(500, f"Error en motor de pronóstico: {exc}")

    return JSONResponse({
        "ok":      True,
        "mensaje": (f"Pronóstico regenerado (Holt-Winters Amortiguado). "
                    f"{stats['n_activos']} activos · {stats['n_inactivos']} inactivos · "
                    f"{stats['total_forecast']:,} uds. "
                    f"Período: {stats['periodo_inicio']} → {stats['periodo_fin']}"),
        "stats":          stats,
        "forecast_fecha": _get_forecast_fecha(),
        "ultima_mod":     _get_mtime_str(FORECAST_PATH),
    })