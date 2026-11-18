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
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0) if c in df.columns else 0.0
    for c in CANTIDADES:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0) if c in df.columns else 0.0
    for c in FECHAS:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")

    # Los almacenes NO se analizan como sitios
    df = df[~es_almacen_como_sitio(df["SO Site"])].copy()

    # Un mismo RNO (RNO Number + RNO Item Id) puede confirmar varios OF de líneas SO distintas, pero la base
    # deja todo su monto en la primera fila. Se reparte entre las filas del RNO en proporción a su OF.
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

    # Proveedor: el de la OC; si falta, el del pedido
    if "PO Suppliers" in df.columns and "SO Suppliers" in df.columns:
        df["Proveedor"] = df["PO Suppliers"].fillna(df["SO Suppliers"])
    elif "PO Suppliers" in df.columns:
        df["Proveedor"] = df["PO Suppliers"]
    else:
        df["Proveedor"] = df.get("SO Suppliers", "SIN PROVEEDOR")
    df["Proveedor"] = df["Proveedor"].fillna("SIN PROVEEDOR").astype(str)
    # Despachos del stock propio: suman en los montos, pero no se analizan como un proveedor más
    df["Es_stock"] = df["Proveedor"].str.upper().str.contains(STOCK_PROPIO, na=False)

    # Almacén de origen (SOE Site): LIMA / AREQUIPA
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

    # Cumplimiento valorizado por línea (con tope al 100% para que un exceso no tape un faltante)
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

    g["Mes"] = g["Entrega"].dt.to_period("M")
    return g, corte


# =====================================================
# INTERFAZ STREAMLIT PRINCIPAL
# =====================================================
st.title("📊 Da Vinci - Gestión de Abastecimiento")
st.markdown("Tablero ejecutivo de trazabilidad y control de cadena de suministro.")

# Carga de datos
df_raw = leer_excel()
df_lineas, fecha_corte = consolidar(df_raw, tope_linea=TOPE_LINEA)

if df_lineas.empty:
    st.warning("El archivo de trazabilidad no contiene registros válidos para analizar.")
    st.stop()

# Filtros visuales rápidos en la parte superior
col1, col2, col3 = st.columns(3)
with col1:
    sitios_disponibles = sorted(df_lineas["Sitio"].unique())
    sitio_sel = st.multiselect("Filtrar por Sitio:", sitios_disponibles, default=sitios_disponibles)
with col2:
    familias_disponibles = sorted(df_lineas["Familia"].unique())
    familia_sel = st.multiselect("Filtrar por Familia:", familias_disponibles, default=familias_disponibles)
with col3:
    meses_disponibles = sorted(df_lineas["Mes"].dropna().astype(str).unique())
    mes_sel = st.multiselect("Filtrar por Mes:", meses_disponibles, default=meses_disponibles)

# Aplicar filtros
df_filtrado = df_lineas[
    df_lineas["Sitio"].isin(sitio_sel) & 
    df_lineas["Familia"].isin(familia_sel) & 
    df_lineas["Mes"].astype(str).isin(mes_sel)
]

# Métricas principales ejecutivas
st.markdown("---")
m1, m2, m3, m4 = st.columns(4)

total_so = df_filtrado["SO"].sum()
total_rn = df_filtrado["RN_c"].sum()
total_of = df_filtrado["OF_c"].sum()
total_rno = df_filtrado["RNO_c"].sum()

fill_compras = (total_rn / total_so * 100) if total_so > 0 else 0
eficiencia_despacho = (total_of / total_rn * 100) if total_rn > 0 else 0
confirmacion_op = (total_rno / total_of * 100) if total_of > 0 else 0

m1.metric("Volumen Solicitado (SO)", f"{MONEDA} {total_so:,.2f}")
m2.metric("Fill Rate Compras (RN vs SO)", f"{fill_compras:.1f}%", f"Meta: {META_COMPRAS}%")
m3.metric("Eficiencia Despachos (OF vs RN)", f"{eficiencia_despacho:.1f}%", f"Meta: {META_DESPACHO}%")
m4.metric("Confirmación Operación (RNO vs OF)", f"{confirmacion_op:.1f}%", f"Meta: {META_CONFIRMACION}%")

# Gráfico resumen por mes
st.markdown("### 📈 Comportamiento Global por Mes")
if not df_filtrado.empty:
    df_mes = df_filtrado.groupby(df_filtrado["Mes"].astype(str))[[ "SO", "RN_c", "OF_c", "RNO_c" ]].sum().reset_index()
    
    fig = go.Figure()
    fig.add_trace(go.Bar(x=df_mes["Mes"], y=df_mes["SO"], name="Solicitado (SO)", marker_color=NAVY))
    fig.add_trace(go.Bar(x=df_mes["Mes"], y=df_mes["RN_c"], name="Recibido (RN)", marker_color=GREEN))
    fig.add_trace(go.Bar(x=df_mes["Mes"], y=df_mes["OF_c"], name="Despachado (OF)", marker_color=STEEL))
    
    fig.update_layout(barmode="group", template="plotly_white", margin=dict(t=20, b=20, l=20, r=20))
    st.plotly_chart(fig, use_container_width=True)
else:
    st.info("No hay datos disponibles para mostrar con los filtros seleccionados.")

st.markdown("---")
st.caption("Da Vinci Supply Chain Dashboard - Conectado directamente al entorno cloud.")