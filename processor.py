"""
CIMA Planning v2.0 r3 — processor.py
======================================
Calcula PEDIR con S_MIN dinámico derivado del Forecast por familia.

FÓRMULA S_MIN DINÁMICA (por familia):
  Demanda_Aplicable = Pronóstico del mes actual (día ≤ 15)
                    | Pronóstico del mes próximo (día > 15)
  Demanda_Diaria    = Demanda_Aplicable / 30
  S_SEGURIDAD       = Demanda_Aplicable × multiplicador_familia
  S_MIN             = S_SEGURIDAD + (Demanda_Diaria × lead_time_familia)

MULTIPLICADORES DE STOCK DE SEGURIDAD:
  "2 semanas" = 0.5,  "3 semanas" = 0.75,  "1 mes" = 1.0,  "2 meses" = 2.0

FÓRMULA PEDIR (Excel BC2 exacta, blindada):
  IF(OR(CANTIDAD>=S_MIN, CANTIDAD<0), 0, MAX(COMPRA_MIN, CEIL((S_MIN-CANTIDAD)/LOTE)*LOTE))

ENGINES:
  .xls  BIFF8 → xlrd 1.2.0 EXCLUSIVO
  .xlsm/.xlsx → openpyxl
"""

from __future__ import annotations

import io
import os
import unicodedata
from datetime import date
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd

# ─── Constantes del XLSM maestro ─────────────────────────────────────────────
XLSM_SHEET      = "Planificación"
XLSM_COLS_IDX   = [0, 1, 2, 5, 6, 7, 53, 54]
XLSM_COLS_NAMES = [
    "CODIGO",       # Col A   — Artículo
    "DESCRIPCION",  # Col B   — Desc. Artículos
    "FAMILIA",      # Col C   — Descripción (familia)
    "PROVEEDOR",    # Col F   — Proveedor
    "COMPRA_MIN",   # Col G   — Compra Mínima
    "LOTE",         # Col H   — Lote (divisor redondeo)
    "S_MIN_REF",    # Col BB  — S MIN del XLSM (solo referencia, no se usa)
    "PEDIR_REF",    # Col BC  — PEDIR del XLSM (solo referencia)
]

PROV_EXCLUDE = {"", "0", "FALSO", "FALSE", "SIN COMPRAS", "#N/A", "NONE"}

SAFETY_MULTIPLIERS = {
    "2 semanas": 0.5,
    "3 semanas": 0.75,
    "1 mes":     1.0,
    "2 meses":   2.0,
}

DEFAULT_PARAMS = {
    "ACCESORIOS":             {"lead_time": 7,  "stock_seguridad": "2 semanas"},
    "BALANCEADOS":            {"lead_time": 14, "stock_seguridad": "1 mes"},
    "MEDICAMENTOS FARMACIA":  {"lead_time": 10, "stock_seguridad": "3 semanas"},
}


# ─── Clase principal ──────────────────────────────────────────────────────────
class StockProcessor:

    def __init__(self, xlsm_path: str, forecast_path: str):
        self.xlsm_path     = Path(xlsm_path)
        self.forecast_path = Path(forecast_path)
        self._master_cache: Optional[pd.DataFrame] = None

    # ── API pública ────────────────────────────────────────────────────────────

    def process(
        self,
        path_med: Path,
        path_acc: Path,
        path_bal: Path,
        family_filter: str = "Todas",
        params: dict       = None,
        debug_dir: str     = None,
    ) -> pd.DataFrame:
        params = params or DEFAULT_PARAMS

        print("[PROC] ── Cargando datos maestros (XLSM)...", flush=True)
        master = self._load_master()
        print(f"[PROC]    Maestro: {len(master):,} artículos cargados", flush=True)

        print("[PROC] ── Cargando forecast...", flush=True)
        forecast = self._load_forecast()
        print(f"[PROC]    Forecast: {len(forecast):,} registros", flush=True)

        print("[PROC] ── Cargando archivos de stock...", flush=True)
        stock = self._load_all_stocks(path_med, path_acc, path_bal)
        print(f"[PROC]    Stock combinado: {len(stock):,} registros únicos", flush=True)

        print("[PROC] ── Cruzando datos...", flush=True)
        merged = self._merge(master, stock, forecast)

        print("[PROC] ── Calculando S_MIN dinámico y PEDIR...", flush=True)
        result = self._calculate(merged, params, debug_dir)

        if family_filter and family_filter.upper() != "TODAS":
            result = result[result["FAMILIA"].str.upper() == family_filter.upper()]
            result = result.reset_index(drop=True)

        summary = result.groupby("FAMILIA")["PEDIR"].sum().to_dict()
        print(f"[PROC]    Resultado: {len(result)} ítems a pedir", flush=True)
        print(f"[PROC]    Por familia: {summary}", flush=True)
        print(f"[PROC]    TOTAL: {result['PEDIR'].sum():,}", flush=True)

        return result[["PROVEEDOR", "FAMILIA", "CODIGO", "DESCRIPCION",
                        "CANTIDAD", "S_MIN", "PEDIR"]]

    def to_excel_bytes(self, df: pd.DataFrame) -> bytes:
        """
        Excel plano: solo 3 columnas CÓDIGO, DESCRIPCIÓN, A PEDIR.
        Sin logos, sin títulos, sin celdas combinadas.
        La fecha del forecast va en el nombre del archivo (gestionado por main.py).
        """
        output = io.BytesIO()
        export = df[["CODIGO", "DESCRIPCION", "PEDIR"]].copy()
        export.columns = ["CÓDIGO", "DESCRIPCIÓN", "A PEDIR"]

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            export.to_excel(writer, index=False, sheet_name="Pedidos")
            ws = writer.sheets["Pedidos"]
            ws.column_dimensions["A"].width = 20
            ws.column_dimensions["B"].width = 55
            ws.column_dimensions["C"].width = 12

        output.seek(0)
        return output.read()

    # ── Carga del maestro XLSM ─────────────────────────────────────────────────

    def _load_master(self) -> pd.DataFrame:
        if self._master_cache is not None:
            return self._master_cache.copy()

        df = pd.read_excel(
            self.xlsm_path,
            sheet_name=XLSM_SHEET,
            engine="openpyxl",
            header=0,
            usecols=XLSM_COLS_IDX,
        )
        df.columns = XLSM_COLS_NAMES

        for col in ("CODIGO", "DESCRIPCION", "FAMILIA", "PROVEEDOR"):
            df[col] = df[col].fillna("").astype(str).str.strip()

        df["_PROV_UPPER"] = df["PROVEEDOR"].str.upper()
        df = df[~df["_PROV_UPPER"].isin(PROV_EXCLUDE)]
        df = df[df["PROVEEDOR"].str.len() >= 2]
        df = df[df["CODIGO"] != ""]
        df = df.drop(columns=["_PROV_UPPER"])

        df["FAMILIA"] = df["FAMILIA"].replace({"": "SIN FAMILIA", "0": "SIN FAMILIA"})

        df["COMPRA_MIN"] = pd.to_numeric(df["COMPRA_MIN"], errors="coerce").fillna(1).clip(lower=1)
        df["LOTE"]       = pd.to_numeric(df["LOTE"],       errors="coerce").fillna(1).clip(lower=1)

        self._master_cache = df.copy()
        return df

    # ── Carga del Forecast ─────────────────────────────────────────────────────

    def _load_forecast(self) -> pd.DataFrame:
        if not self.forecast_path.exists():
            print("[FORECAST] Archivo no encontrado, S_MIN=0 para todos.", flush=True)
            return pd.DataFrame(columns=["CODIGO", "DEMANDA_APLICABLE"])

        df = pd.read_excel(self.forecast_path, engine="openpyxl", dtype=str)
        df.columns = [c.strip() for c in df.columns]

        col_map = {}
        for c in df.columns:
            cn = _strip_accents(c).lower()
            if "codigo" in cn or "código" in cn:
                col_map[c] = "Codigo"
            elif "pronostico" in cn or "pronóstico" in cn or "forecast" in cn:
                col_map[c] = "Pronostico"
            elif cn in ("mes", "month"):
                col_map[c] = "Mes"
            elif cn in ("año", "anio", "year", "ano"):
                col_map[c] = "Anio"
        df = df.rename(columns=col_map)

        required = {"Codigo", "Pronostico", "Mes", "Anio"}
        missing  = required - set(df.columns)
        if missing:
            print(f"[FORECAST] Columnas faltantes: {missing}. S_MIN=0 para todos.", flush=True)
            return pd.DataFrame(columns=["CODIGO", "DEMANDA_APLICABLE"])

        df["Codigo"]     = df["Codigo"].astype(str).str.strip().str.lstrip("0").str.strip()
        df["Pronostico"] = pd.to_numeric(df["Pronostico"], errors="coerce").fillna(0)
        df["Mes"]        = pd.to_numeric(df["Mes"],        errors="coerce").fillna(0).astype(int)
        df["Anio"]       = pd.to_numeric(df["Anio"],       errors="coerce").fillna(0).astype(int)

        today = date.today()
        if today.day <= 15:
            target_mes, target_anio = today.month, today.year
        else:
            if today.month == 12:
                target_mes, target_anio = 1, today.year + 1
            else:
                target_mes, target_anio = today.month + 1, today.year

        print(f"[FORECAST] Día {today.day} → usando Mes={target_mes}, Año={target_anio}", flush=True)

        period = df[(df["Mes"] == target_mes) & (df["Anio"] == target_anio)].copy()
        period = period[["Codigo", "Pronostico"]].rename(
            columns={"Pronostico": "DEMANDA_APLICABLE", "Codigo": "CODIGO"}
        )
        print(f"[FORECAST] {len(period)} registros para el período activo.", flush=True)
        return period

    # ── Carga de stocks XLS ────────────────────────────────────────────────────

    def _load_all_stocks(self, path_med, path_acc, path_bal) -> pd.DataFrame:
        frames = []
        for path, label in [
            (path_med, "Medicamentos"),
            (path_acc, "Accesorios"),
            (path_bal, "Balanceados"),
        ]:
            frames.append(self._read_xls(path, label))
        combined = pd.concat(frames, ignore_index=True)
        combined = combined.drop_duplicates(subset=["CODIGO"], keep="first")
        return combined[["CODIGO", "CANTIDAD"]]

    def _read_xls(self, path: Path, label: str) -> pd.DataFrame:
        ext = path.suffix.lower()
        print(f"[XLRD] Leyendo '{label}' ({path.name})...", flush=True)
        try:
            if ext == ".xls":
                df = pd.read_excel(path, engine="xlrd", header=0, dtype=str)
            elif ext in (".xlsx", ".xlsm"):
                df = pd.read_excel(path, engine="openpyxl", header=0, dtype=str)
            elif ext == ".csv":
                df = None
                for enc in ("utf-8", "latin-1", "cp1252"):
                    for sep in (",", ";", "\t"):
                        try:
                            df = pd.read_csv(path, encoding=enc, sep=sep, header=0, dtype=str)
                            if len(df.columns) >= 3:
                                break
                        except Exception:
                            continue
                    if df is not None and len(df.columns) >= 3:
                        break
                if df is None:
                    raise ValueError(f"No se pudo leer CSV '{path.name}'")
            else:
                raise ValueError(f"Extensión no soportada: '{ext}'")

            print(f"[XLRD]   ✓ OK — {len(df):,} filas", flush=True)
            return self._normalize_stock(df, label)
        except Exception as exc:
            raise ValueError(
                f"Error leyendo '{label}' ({path.name}): {exc}\n"
                "Verificá que xlrd==1.2.0 esté instalado para archivos .xls"
            ) from exc

    def _normalize_stock(self, df: pd.DataFrame, label: str) -> pd.DataFrame:
        col_map = self._build_column_map(df.columns)
        df = df.rename(columns=col_map)
        for col in ("CODIGO", "DESCRIPCION", "CANTIDAD"):
            if col not in df.columns:
                df[col] = ""
        df["CODIGO"]   = df["CODIGO"].fillna("").astype(str).str.strip()
        df["CANTIDAD"] = pd.to_numeric(df["CANTIDAD"], errors="coerce").fillna(0)
        df = df[df["CODIGO"] != ""].reset_index(drop=True)
        return df

    def _build_column_map(self, columns) -> dict:
        targets = {k: False for k in ("CODIGO","DESCRIPCION","CANTIDAD","MINIMO_REP","DIFERENCIA")}
        mapping = {}

        for col in columns:
            norm = _strip_accents(str(col))
            if not targets["CODIGO"] and norm.startswith("artic") and "desc" not in norm:
                mapping[col] = "CODIGO"; targets["CODIGO"] = True
            elif not targets["DESCRIPCION"] and (
                ("artic" in norm and "desc" in norm) or
                ("artic" in norm and targets["CODIGO"])
            ):
                mapping[col] = "DESCRIPCION"; targets["DESCRIPCION"] = True
            elif not targets["CANTIDAD"] and "cantidad" in norm:
                mapping[col] = "CANTIDAD"; targets["CANTIDAD"] = True
            elif not targets["MINIMO_REP"] and ("minimo" in norm or norm.startswith("min")):
                mapping[col] = "MINIMO_REP"; targets["MINIMO_REP"] = True
            elif not targets["DIFERENCIA"] and "diferencia" in norm:
                mapping[col] = "DIFERENCIA"; targets["DIFERENCIA"] = True

        if not targets["CODIGO"] or not targets["CANTIDAD"]:
            pos = {0:"CODIGO", 1:"DESCRIPCION", 2:"CANTIDAD", 3:"MINIMO_REP", 4:"DIFERENCIA"}
            for idx, col in enumerate(columns):
                if idx in pos and col not in mapping:
                    mapping[col] = pos[idx]
        return mapping

    # ── Merge y cálculo ────────────────────────────────────────────────────────

    def _merge(self, master, stock, forecast) -> pd.DataFrame:
        master = master.copy()
        stock  = stock.copy()

        master["_KEY"] = master["CODIGO"].astype(str).str.strip().str.lstrip("0").str.strip()
        stock["_KEY"]  = stock["CODIGO"].astype(str).str.strip().str.lstrip("0").str.strip()

        merged = master.merge(stock[["_KEY", "CANTIDAD"]], on="_KEY", how="left")
        merged["CANTIDAD"] = pd.to_numeric(merged["CANTIDAD"], errors="coerce").fillna(0)

        if len(forecast) > 0:
            forecast = forecast.copy()
            forecast["_FKEY"] = forecast["CODIGO"].astype(str).str.strip().str.lstrip("0").str.strip()
            merged = merged.merge(
                forecast[["_FKEY", "DEMANDA_APLICABLE"]].rename(columns={"_FKEY": "_KEY"}),
                on="_KEY", how="left"
            )
        else:
            merged["DEMANDA_APLICABLE"] = 0.0

        merged["DEMANDA_APLICABLE"] = pd.to_numeric(
            merged["DEMANDA_APLICABLE"], errors="coerce"
        ).fillna(0)

        coverage = (merged["CANTIDAD"] != 0).sum()
        print(
            f"[PROC]    Cruce: {len(merged):,} artículos, "
            f"{coverage:,} con stock ({coverage/max(len(merged),1)*100:.1f}%)",
            flush=True,
        )
        return merged

    def _calculate(self, df: pd.DataFrame, params: dict, debug_dir: str = None) -> pd.DataFrame:
        df = df.copy()

        df["CANTIDAD"]          = pd.to_numeric(df["CANTIDAD"],          errors="coerce").fillna(0)
        df["COMPRA_MIN"]        = pd.to_numeric(df["COMPRA_MIN"],        errors="coerce").fillna(1).clip(lower=1)
        df["LOTE"]              = pd.to_numeric(df["LOTE"],              errors="coerce").fillna(1)
        df["LOTE"]              = df["LOTE"].where(df["LOTE"] >= 1, 1)
        df["DEMANDA_APLICABLE"] = pd.to_numeric(df["DEMANDA_APLICABLE"], errors="coerce").fillna(0)

        df["S_MIN"] = 0.0

        for familia_key, familia_params in params.items():
            lead_time  = float(familia_params.get("lead_time", 7))
            seg_label  = familia_params.get("stock_seguridad", "2 semanas")
            multiplier = SAFETY_MULTIPLIERS.get(seg_label, 0.5)
            mask = df["FAMILIA"].str.upper() == familia_key.upper()
            demanda_diaria = df.loc[mask, "DEMANDA_APLICABLE"] / 30.0
            s_seguridad    = df.loc[mask, "DEMANDA_APLICABLE"] * multiplier
            df.loc[mask, "S_MIN"] = np.ceil(s_seguridad + (demanda_diaria * lead_time)).astype(float)
            print(f"[CALC]   {familia_key}: {mask.sum()} artículos, LT={lead_time}d, seg=×{multiplier}", flush=True)

        df["S_MIN"] = df["S_MIN"].clip(lower=0)

        no_pedir = (df["CANTIDAD"] >= df["S_MIN"]) | (df["CANTIDAD"] < 0) | (df["S_MIN"] <= 0)
        needs    = df["S_MIN"] - df["CANTIDAD"]
        pedido   = np.maximum(df["COMPRA_MIN"], np.ceil(needs / df["LOTE"]) * df["LOTE"])
        df["PEDIR"] = np.where(no_pedir, 0, pedido).astype(int)

        con_pedir = df[df["PEDIR"] > 0]
        print(f"[CALC]   CANTIDAD<0 excluidos: {(df['CANTIDAD']<0).sum()}", flush=True)
        print(f"[CALC]   Items PEDIR>0: {len(con_pedir)}  Total: {con_pedir['PEDIR'].sum():,}", flush=True)

        if debug_dir:
            debug_cols = ["CODIGO","DESCRIPCION","FAMILIA","CANTIDAD",
                          "DEMANDA_APLICABLE","S_MIN","COMPRA_MIN","LOTE","PEDIR"]
            p = os.path.join(debug_dir, "debug_matematica.csv")
            df[debug_cols].to_csv(p, index=False, encoding="utf-8-sig", sep=";")
            print(f"[DEBUG] CSV auditoría: {p} ({len(df):,} filas)", flush=True)

        return (
            df[df["PEDIR"] > 0]
            .sort_values(["PROVEEDOR", "FAMILIA", "CODIGO"])
            .reset_index(drop=True)
        )


# ─── Utilidad ─────────────────────────────────────────────────────────────────

def _strip_accents(text: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFD", text)
        if unicodedata.category(c) != "Mn"
    ).lower().strip()