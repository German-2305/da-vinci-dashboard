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
from io import BytesIO

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
from plotly.subplots import make_subplots

# =====================================================
# CONFIGURACIÓN DE RUTA (CARPETA OUTPUT LOCAL / GITHUB)
# =====================================================
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "OUTPUT"
ARCHIVO_TRAZABILIDAD = OUTPUT_DIR / "TRAZABILIDAD_BASE.xlsx"

MONEDA = "S/"

# Parámetros fijos (ya no hay barra lateral)
META_COMPRAS = 95        # % meta Fill Rate de compras
META_DESPACHO = 95       # % meta eficiencia de despacho
META_CONFIRMACION = 95   # % meta confirmación en operación
META_PROVEEDORES = 95    # % meta de POs atendidas completas
REPORTES = ["Fill rate - Trazabilidad", "Cumplimiento Proveedores"]
TOPE_LINEA = True        # un exceso en una línea no compensa el faltante de otra
SOLO_VENCIDAS_DEFECTO = True  # valor inicial del casillero "Solo entregas vencidas"

# Paleta tomada del dashboard de referencia
NAVY, RED, STEEL, PINK, GREEN = "#1F5C85", "#E8434B", "#7FA3BA", "#F4898D", "#2E9E6B"
AMBAR, SLATE, DARKRED = "#F2B84B", "#4A5A6A", "#B3262E"
PALETA = [NAVY, RED, STEEL, PINK, "#9AA5B1"]
INK, MUTED = "#1E2B3A", "#6B7A8C"

MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]

st.set_page_config(
    page_title="Da Vinci - Gestión de Abastecimiento",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ##### INICIO LÓGICA (sin Streamlit) #####
NECESARIAS = [
    "SO Number", "SO Item Id", "SO Site", "SOE Site", "SO Family Name", "SO Group Name",
    "SO Suppliers", "PO Suppliers", "SO Delivery Date", "SO Creation Date",
    "RN Delivery Date", "OF Date", "RNO Delivery Date", "RNO Number", "RNO Item Id",
    "SO Total Price", "PO Total Price", "RN Total Price", "OF Total Price", "RNO Total Price",
    "SO Quantity", "RN Received Quantity", "OF Quantity", "RNO Received Quantity",
    # Reporte de cumplimiento de proveedores (PO vs RN)
    "PO Number", "PO Item Id", "PO Quantity", "PO Delivery Date", "PO Valid", "RN Number", "RN Is Valid",
    "PO Family Name", "PO Group Name", "PO Item Name", "PO Packing Unit",
]
STOCK_PROPIO = "ALMACEN LIMA"  # proveedor que representa despachos del stock del almacén
MONTOS = ["SO Total Price", "PO Total Price", "RN Total Price", "OF Total Price", "RNO Total Price"]
CANTIDADES = ["SO Quantity", "RN Received Quantity", "OF Quantity", "RNO Received Quantity"]
FECHAS = ["SO Delivery Date", "SO Creation Date", "RN Delivery Date", "OF Date", "RNO Delivery Date"]


def _norm(x) -> str:
    return unicodedata.normalize("NFKD", str(x)).encode("ascii", "ignore").decode().upper()


def es_almacen_como_sitio(serie: pd.Series) -> pd.Series:
    """Sitios que en realidad son los almacenes (p. ej. NEWREST ALMACEN LIMA / AREQUIPA): se eliminan del análisis."""
    mapa = {v: _norm(v) for v in serie.dropna().unique()}
    n = serie.map(mapa).fillna("")
    return n.str.contains("NEWREST", na=False) & n.str.contains("ALMACEN", na=False)


def leer_excel() -> pd.DataFrame:
    """
    Lee el archivo TRAZABILIDAD_BASE.xlsx directamente desde la carpeta OUTPUT local/proyecto.
    """
    if not ARCHIVO_TRAZABILIDAD.exists():
        st.error(f"No se encontró el archivo en la ruta esperada: {ARCHIVO_TRAZABILIDAD}")
        st.stop()
        
    # Solo se leen las columnas necesarias: acelera mucho la carga
    return pd.read_excel(
        ARCHIVO_TRAZABILIDAD, 
        engine="openpyxl", 
        usecols=lambda c: str(c).strip() in NECESARIAS
    )


def consolidar(df: pd.DataFrame, tope_linea: bool = True):
    """
    Una fila por línea (SO Number + SO Item Id).
    Devuelve (lineas, fecha_corte_por_defecto).
    """
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    for c in MONTOS:
        df[c] = pd.to_numeric(df[c], errors="coerce