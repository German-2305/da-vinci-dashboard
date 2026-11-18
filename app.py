"""
Da Vinci - Gestión de Abastecimiento (dashboard ejecutivo, valorizado)
    Compras      : SO vs RN   (lo solicitado vs lo recepcionado en almacén)
    Despachos    : RN vs OF   (lo recepcionado vs lo despachado a sitio)
    Confirmación : OF vs RNO  (lo despachado vs lo confirmado por operaciones)

Ejecutar:  streamlit run app.py
"""
from __future__ import annotations

import io
from pathlib import Path
import unicodedata

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

# =====================================================
# CONFIGURACIÓN DE RUTA (OUTPUT EN REPOSITORIO GH)
# =====================================================
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "OUTPUT"
ARCHIVO = OUTPUT_DIR / "TRAZABILIDAD_BASE.xlsx"

MONEDA = "S/"

META_COMPRAS = 95
META_DESPACHO = 95
META_CONFIRMACION = 95
META_PROVEEDORES = 95
REPORTES = ["Fill rate - Trazabilidad", "Cumplimiento Proveedores"]
TOPE_LINEA = True
SOLO_VENCIDAS_DEFECTO = True

NAVY, RED, STEEL, PINK, GREEN = "#1F5C85", "#E8434B", "#7FA3BA", "#F4898D", "#2E9E6B"
AMBAR, SLATE, DARKRED = "#F2B84B", "#4A5A6A", "#B3262E"
COLOR_MENU = "#D3E1EE"
PALETA = [NAVY, RED, STEEL, PINK, "#9AA5B1"]
INK, MUTED = "#1E2B3A", "#6B7A8C"

MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]

st.set_page_config(
    page_title="Da Vinci - Gestión de Abastecimiento", page_icon="📊", layout="wide",
    initial_sidebar_state="expanded",
)

NECESARIAS = [
    "SO Number", "SO Item Id", "SO Site", "SOE Site", "SO Family Name", "SO Group Name",
    "SO Suppliers", "PO Suppliers", "SO Delivery Date", "SO Creation Date",
    "RN Delivery Date", "OF Date", "RNO Delivery Date", "RNO Number", "RNO Item Id",
    "SO Total Price", "PO Total Price", "RN Total Price", "OF Total Price", "RNO Total Price",
    "SO Quantity", "RN Received Quantity", "OF Quantity", "RNO Received Quantity",
    "PO Number", "PO Item Id", "PO Quantity", "PO Delivery Date", "PO Valid", "RN Number", "RN Is Valid",
    "PO Family Name", "PO Group Name", "PO Item Name", "PO Packing Unit",
]
STOCK_PROPIO = "ALMACEN LIMA"
MONTOS = ["SO Total Price", "PO Total Price", "RN Total Price", "OF Total Price", "RNO Total Price"]
CANTIDADES = ["SO Quantity", "RN Received Quantity", "OF Quantity", "RNO Received Quantity"]
FECHAS = ["SO Delivery Date", "SO Creation Date", "RN Delivery Date", "OF Date", "RNO Delivery Date"]


def _norm(x) -> str:
    return unicodedata.normalize("NFKD", str(x)).encode("ascii", "ignore").decode().upper()


def es_almacen_como_sitio(serie: pd.Series) -> pd.Series:
    mapa = {v: _norm(v) for v in serie.dropna().unique()}
    n = serie.map(mapa).fillna("")
    return n.str.contains("NEWREST", na=False) & n.str.contains("ALMACEN", na=False)


def leer_excel(origen) -> pd.DataFrame:
    return pd.read_excel(origen, usecols=lambda c: str(c).strip() in NECESARIAS)


def consolidar(df: pd.DataFrame, tope_linea: bool = True):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    for c in MONTOS:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0) if c in df.columns else 0.0
    for c in CANTIDADES:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0) if c in df.columns else 0.0
    for c in FECHAS:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")

    df = df[~es_almacen_como_sitio(df["SO Site"])].copy()

    if "RNO Number" in df.columns and "RNO Item Id" in df.columns:
        clave = [df["RNO Number"], df["RNO Item Id"]]
        tiene = df["RNO Number"].notna() & df["RNO Item Id"].notna()
        for col_rno, col_of in [("RNO Total Price", "OF Total Price"), ("RNO Received Quantity", "OF Quantity")]:
            peso = df[col_of].where(tiene, 0.0)
            suma_peso = peso.groupby(clave).transform("sum")
            total_doc = df[col_rno].where(tiene, 0.0).groupby(clave).transform("sum")
            reparto = total_doc * peso / suma_peso.replace(0, np.nan)
            df[col_rno] = np.where(tiene & (suma_peso > 0), reparto, df[col_rno])
            df[col_rno] = np.nan_to_num(df[col_rno].astype(float))

    if "PO Suppliers" in df.columns and "SO Suppliers" in df.columns:
        df["Proveedor"] = df["PO Suppliers"].fillna(df["SO Suppliers"])
    elif "PO Suppliers" in df.columns:
        df["Proveedor"] = df["PO Suppliers"]
    else:
        df["Proveedor"] = df.get("SO Suppliers", "SIN PROVEEDOR")
    df["Proveedor"] = df["Proveedor"].fillna("SIN PROVEEDOR").astype(str)
    df["Es_stock"] = df["Proveedor"].str.upper().str.contains(STOCK_PROPIO, na=False)

    if "SOE Site" in df.columns:
        alm = df["SOE Site"].fillna("SIN DATO").astype(str).str.upper()
    else:
        alm = pd.Series("SIN DATO", index=df.index)
    df["Almacén"] = alm.str.replace("NEWREST ALMACEN", "", regex=False).str.strip().replace("", "SIN DATO")

    corte = max(
        df[c].max() for c in ["SO Creation Date", "RN Delivery Date", "OF Date", "RNO Delivery Date"]
        if c in df.columns and df[c].notna().any()
    )

    agg = {
        "SO Site": "first", "SO Family Name": "first", "SO Group Name": "first", "Proveedor": "first",
        "Es_stock": "max", "Almacén": "first",
        "SO Delivery Date": "min",
        **{c: "sum" for c in MONTOS},
        **{c: "sum" for c in CANTIDADES},
    }
    g = df.groupby(["SO Number", "SO Item Id"], sort=False).agg(agg).reset_index()
    g = g.rename(columns={
        "SO Number": "Pedido", "SO Site": "Sitio", "SO Family Name": "Familia",
        "SO Group Name": "Grupo", "SO Delivery Date": "Entrega",
        "SO Total Price": "SO", "PO Total Price": "PO", "RN Total Price": "RN",
        "OF Total Price": "OF", "RNO Total Price": "RNO",
        "SO Quantity": "SO_q", "RN Received Quantity": "RN_q",
        "OF Quantity": "OF_q", "RNO Received Quantity": "RNO_q",
    })
    for c in ["Sitio", "Familia", "Grupo"]:
        g[c] = g[c].fillna("SIN DATO").astype(str)

    for c in ["SO", "PO", "RN", "OF", "RNO", "SO_q", "RN_q", "OF_q", "RNO_q"]:
        g[c] = g[c].clip(lower=0)

    if tope_linea:
        g["RN_c"] = np.minimum(g["RN"], g["SO"])
        g["OF_c"] = np.minimum(g["OF"], g["RN"])
        g["RNO_c"] = np.minimum(g["RNO"], g["OF"])
        g["RN_qc"] = np.minimum(g["RN_q"], g["SO_q"])
        g["OF_qc"] = np.minimum(g["OF_q"], g["RN_q"])
        g["RNO_qc"] = np.minimum(g["RNO_q"], g["OF_q"])
    else:
        g["RN_c"] = g["RN"]
        g["OF_c"] = g["OF"]
        g["RNO_c"] = g["RNO"]
        g["RN_qc"], g["OF_qc"], g["RNO_qc"] = g["RN_q"], g["OF_q"], g["RNO_q"]

    g["Mes"] = g["Entrega"].dt.to_period("M").dt.to_timestamp()
    return g, corte


def kpis(g: pd.DataFrame) -> dict:
    so, rn, of, rno = g["SO"].sum(), g["RN"].sum(), g["OF"].sum(), g["RNO"].sum()
    rn_c, of_c, rno_c = g["RN_c"].sum(), g["OF_c"].sum(), g["RNO_c"].sum()
    so_q, rn_q, of_q = g["SO_q"].sum(), g["RN_q"].sum(), g["OF_q"].sum()
    return {
        "so": so, "rn": rn, "of": of, "rno": rno, "rn_c": rn_c, "of_c": of_c, "rno_c": rno_c,
        "fr": rn_c / so if so > 0 else np.nan,
        "ef": of_c / rn if rn > 0 else np.nan,
        "ce": rno_c / of if of > 0 else np.nan,
        "brecha_c": so - rn_c,
        "brecha_d": rn - of_c,
        "brecha_e": of - rno_c,
        "lineas": len(g),
        "pedidos": g["Pedido"].nunique(),
        "cq_c": g["RN_qc"].sum() / so_q if so_q > 0 else np.nan,
        "cq_d": g["OF_qc"].sum() / rn_q if rn_q > 0 else np.nan,
        "cq_e": g["RNO_qc"].sum() / of_q if of_q > 0 else np.nan,
    }


def resumen_por(g: pd.DataFrame, col: str) -> pd.DataFrame:
    d = g.groupby(col).agg(SO=("SO", "sum"), RN=("RN", "sum"), RN_c=("RN_c", "sum"),
                           OF=("OF", "sum"), OF_c=("OF_c", "sum"),
                           RNO=("RNO", "sum"), RNO_c=("RNO_c", "sum")).reset_index()
    d["Fill Rate"] = np.where(d["SO"] > 0, d["RN_c"] / d["SO"], np.nan)
    d["Eficiencia"] = np.where(d["RN"] > 0, d["OF_c"] / d["RN"], np.nan)
    d["Brecha compras"] = d["SO"] - d["RN_c"]
    d["Brecha despacho"] = d["RN"] - d["OF_c"]
    d["Confirmación"] = np.where(d["OF"] > 0, d["RNO_c"] / d["OF"], np.nan)
    d["Brecha confirmación"] = d["OF"] - d["RNO_c"]
    return d


def base_dim(g: pd.DataFrame, col: str) -> pd.DataFrame:
    return g[~g["Es_stock"]] if col == "Proveedor" else g


def top_y_otros(d: pd.DataFrame, col: str