"""
Da Vinci - Gestión de Abastecimiento (dashboard ejecutivo, valorizado)
    Compras      : SO vs RN   (lo solicitado vs lo recepcionado en almacén)
    Despachos    : RN vs OF   (lo recepcionado vs lo despachado a sitio)
    Confirmación : OF vs RNO  (lo despachado vs lo confirmado por operaciones)

Ejecutar:  streamlit run app.py
"""
from __future__ import annotations

import io
import unicodedata
from io import BytesIO

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
from plotly.subplots import make_subplots

# =====================================================
# CONFIG (ENLACE DIRECTO ONEDRIVE / SHAREPOINT)
# =====================================================
URL_EXCEL = (
    "https://newrestgroup-my.sharepoint.com/:x:/g/personal/"
    "almacen_lima5_newrest_eu/IQDMCYC2597RS4_uvH3npDsVAQ-A3cHtvq4xjfflz3oJ5x0"
    "?e=vCuncN&download=1"
)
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


def leer_excel(origen) -> pd.DataFrame:
    # Solo se leen las columnas necesarias: acelera mucho la carga (110 columnas en el archivo)
    return pd.read_excel(origen, engine="openpyxl", usecols=lambda c: str(c).strip() in NECESARIAS)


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
    """El stock propio (ALMACEN LIMA) no se analiza como proveedor."""
    return g[~g["Es_stock"]] if col == "Proveedor" else g


def top_y_otros(d: pd.DataFrame, col: str, val: str, n: int = 4) -> pd.DataFrame:
    d = d[d[val] > 0].sort_values(val, ascending=False)
    if len(d) <= n:
        return d[[col, val]]
    top = d.head(n)[[col, val]]
    otros = pd.DataFrame({col: ["Otros"], val: [d.iloc[n:][val].sum()]})
    return pd.concat([top, otros], ignore_index=True)


def fmt_monto(x: float) -> str:
    if pd.isna(x):
        return "—"
    a = abs(x)
    if a >= 1_000_000:
        return f"{MONEDA} {x / 1_000_000:,.2f} M"
    if a >= 1_000:
        return f"{MONEDA} {x / 1_000:,.1f} K"
    return f"{MONEDA} {x:,.0f}"


def fmt_pct(x: float, dec: int = 1) -> str:
    return "—" if pd.isna(x) else f"{x * 100:.{dec}f}%"


def pct_de(valor: float, base: float, nombre: str) -> str:
    """Texto del comentario: qué % representa un valorizado respecto de su base."""
    return f"{valor / base * 100:.1f}% del {nombre}" if base and base > 0 else ""


def delta_html(actual: float, previo: float, tipo: str) -> str:
    """tipo='pct' -> variación relativa; tipo='pp' -> puntos porcentuales."""
    if previo is None or pd.isna(actual) or pd.isna(previo):
        return '<span class="dl dl-n">&nbsp;</span>'
    if tipo == "pct":
        if previo == 0:
            return '<span class="dl dl-n">&nbsp;</span>'
        v = (actual / previo - 1) * 100
        txt = f"{v:+.1f}%"
    else:
        v = (actual - previo) * 100
        txt = f"{v:+.1f} pp"
    cls = "dl-u" if v >= 0 else "dl-d"
    flecha = "▲" if v >= 0 else "▼"
    return f'<span class="dl {cls}">{flecha} {txt} vs mes ant.</span>'


def mes_label(ts: pd.Timestamp) -> str:
    return f"{MESES[ts.month - 1]} {ts.year}"


# ----- Cumplimiento de proveedores (PO vs RN) -----
TOL_PO = 0.001  # tolerancia para considerar "atendido" (0,1 %)

ESTADOS_ITEM = ["Atendido", "Atendido parcial", "Pendiente de atención"]
ESTADOS_PO = ["Atendida", "Atendida parcial", "Pendiente de atención"]


def _es_falso(serie: pd.Series) -> pd.Series:
    return serie.astype(str).str.strip().str.upper().isin(["FALSE", "0", "0.0"])


def construir_items_po(df: pd.DataFrame) -> pd.DataFrame:
    """
    Una fila por ítem de PO (PO Number + PO Item Id) con lo pedido (PO) y lo recibido en almacén (RN).
    Excluye los despachos del stock propio (ALMACEN LIMA) y las POs inválidas.
    """
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in ["PO Quantity", "PO Total Price", "RN Received Quantity", "RN Total Price"]:
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0) if c in d.columns else 0.0
    for c in ["PO Delivery Date", "RN Delivery Date"]:
        d[c] = pd.to_datetime(d[c], errors="coerce").dt.normalize() if c in d.columns else pd.NaT

    prov = d["PO Suppliers"].fillna("SIN PROVEEDOR").astype(str)
    d["Proveedor"] = prov
    d["Sitio"] = d["SO Site"].fillna("SIN DATO").astype(str)
    valida = ~_es_falso(d["PO Valid"]) if "PO Valid" in d.columns else True
    d = d[~prov.str.upper().str.contains(STOCK_PROPIO, na=False) & valida]
    d = d[d["PO Number"].notna() & d["PO Item Id"].notna()].copy()

    if "RN Is Valid" in d.columns:
        inval = _es_falso(d["RN Is Valid"]) & d["RN Number"].notna()
        d.loc[inval, ["RN Received Quantity", "RN Total Price"]] = 0.0

    d["_f_rn"] = d["RN Delivery Date"].where(d["RN Received Quantity"] > 0)

    if "SOE Site" in d.columns:
        alm = d["SOE Site"].fillna("SIN DATO").astype(str).str.upper()
    else:
        alm = pd.Series("SIN DATO", index=d.index)
    d["Almacén"] = alm.str.replace("NEWREST ALMACEN", "", regex=False).str.strip().replace("", "SIN DATO")
    for c, n in [("PO Family Name", "Familia"), ("PO Group Name", "Grupo"), ("PO Item Name", "Ítem"),
                 ("PO Packing Unit", "Unidad")]:
        d[n] = d[c].fillna("SIN DATO").astype(str) if c in d.columns else "SIN DATO"

    it = d.groupby(["PO Number", "PO Item Id"], sort=False).agg(
        Proveedor=("Proveedor", "first"), Sitio=("Sitio", "first"), **{"Fecha PO": ("PO Delivery Date", "min")},
        Familia=("Familia", "first"), Grupo=("Grupo", "first"), Ítem=("Ítem", "first"),
        Unidad=("Unidad", "first"), Almacén=("Almacén", "first"),
        **{"Cant PO": ("PO Quantity", "sum"), "Monto PO": ("PO Total Price", "sum"),
           "Cant RN": ("RN Received Quantity", "sum"), "Monto RN": ("RN Total Price", "sum"),
           "F primera RN": ("_f_rn", "min"), "F última RN": ("_f_rn", "max")},
    ).reset_index().rename(columns={"PO Number": "PO", "PO Item Id": "Item Id"})
    it["Mes"] = it["Fecha PO"].dt.to_period("M").dt.to_timestamp()
    return it


def clasificar_items(it: pd.DataFrame, corte: pd.Timestamp) -> pd.DataFrame:
    """Evalúa cada ítem de las POs ya vencidas (PO Delivery Date <= corte) según lo recibido (RN)."""
    it = it[it["Fecha PO"] <= corte].copy()
    completo = it["Cant RN"] >= it["Cant PO"] * (1 - TOL_PO)
    parcial = (it["Cant RN"] > 0) & ~completo
    it["Estado ítem"] = np.select([completo, parcial], ["Atendido", "Atendido parcial"],
                                  default="Pendiente de atención")
    it["Estado ítem"] = pd.Categorical(it["Estado ítem"], categories=ESTADOS_ITEM, ordered=True)

    it["Cant atendida"] = np.minimum(it["Cant RN"], it["Cant PO"])
    it["Faltante"] = it["Cant PO"] - it["Cant atendida"]
    frac = (it["Cant atendida"] / it["Cant PO"].replace(0, np.nan)).fillna(1.0)
    it["% cumpl"] = frac
    it["Monto atendido"] = it["Monto PO"] * frac
    it["Monto pendiente"] = it["Monto PO"] - it["Monto atendido"]
    it["Días vencida"] = np.where(completo, np.nan, (corte - it["Fecha PO"]).dt.days).astype(float)
    return it


def resumir_pos(it: pd.DataFrame) -> pd.DataFrame:
    """Una fila por PO con su estado global (¿se atendió el N° de PO completo?)."""
    e = it["Estado ítem"].astype(str)
    t = it.assign(_a=(e == "Atendido").astype(int), _p=(e == "Atendido parcial").astype(int),
                  _s=(e == "Pendiente de atención").astype(int))
    g = t.groupby("PO", sort=False).agg(
        Proveedor=("Proveedor", "first"), Sitio=("Sitio", "first"), **{"Fecha PO": ("Fecha PO", "first")}, Almacén=("Almacén", "first"),
        Mes=("Mes", "first"), Ítems=("Item Id", "size"),
        **{"Ítems atendidos": ("_a", "sum"), "Ítems parciales": ("_p", "sum"), "Ítems pendientes": ("_s", "sum"),
           "Cant PO": ("Cant PO", "sum"), "Cant atendida": ("Cant atendida", "sum"),
           "Monto PO": ("Monto PO", "sum"), "Monto atendido": ("Monto atendido", "sum"),
           "Monto pendiente": ("Monto pendiente", "sum"), "Días vencida": ("Días vencida", "max")},
    ).reset_index()
    p, s = g["Ítems parciales"], g["Ítems pendientes"]
    estado = np.select([(p + s) == 0, s == g["Ítems"]], ["Atendida", "Pendiente de atención"],
                       default="Atendida parcial")
    g["Estado PO"] = pd.Categorical(estado, categories=ESTADOS_PO, ordered=True)
    g["Tipo de parcialidad"] = np.select(
        [(estado == "Atendida parcial") & (s > 0) & (p == 0),
         (estado == "Atendida parcial") & (s == 0) & (p > 0),
         (estado == "Atendida parcial")],
        ["Faltan ítems", "Cantidades incompletas", "Faltan ítems y cantidades incompletas"], default="—")
    g["% cantidad"] = np.where(g["Cant PO"] > 0, g["Cant atendida"] / g["Cant PO"], np.nan)
    return g


def kpis_po(pos: pd.DataFrame, items: pd.DataFrame) -> dict:
    n = len(pos)
    est = pos["Estado PO"].astype(str)
    at, pa, pe = int((est == "Atendida").sum()), int((est == "Atendida parcial").sum()), int((est == "Pendiente de atención").sum())
    div = lambda a, b: a / b if b > 0 else np.nan
    ie = items["Estado ítem"].astype(str)
    inc = pos.loc[est != "Atendida", "Días vencida"]
    return {
        "pos": n, "pos_at": at, "pos_parc": pa, "pos_pend": pe,
        "p_at": div(at, n), "p_parc": div(pa, n), "p_pend": div(pe, n),
        "items": len(items), "it_at": int((ie == "Atendido").sum()), "it_parc": int((ie == "Atendido parcial").sum()),
        "it_pend": int((ie == "Pendiente de atención").sum()),
        "p_items_at": div(int((ie == "Atendido").sum()), len(items)),
        "cq": div(pos["Cant atendida"].sum(), pos["Cant PO"].sum()),
        "cv": div(pos["Monto atendido"].sum(), pos["Monto PO"].sum()),
        "monto_po": pos["Monto PO"].sum(), "monto_pend": pos["Monto pendiente"].sum(),
        "dias_prom": inc.mean() if len(inc) else np.nan,
    }


def resumen_proveedor(pos: pd.DataFrame, col: str = "Proveedor") -> pd.DataFrame:
    e = pos["Estado PO"].astype(str)
    t = pos.assign(_a=(e == "Atendida"), _p=(e == "Atendida parcial"), _s=(e == "Pendiente de atención"),
                   _inc=(e != "Atendida"))
    d = t.groupby(col).agg(
        POs=("PO", "size"),
        **{"Atendidas": ("_a", "sum"), "Parciales": ("_p", "sum"), "Pendientes": ("_s", "sum"),
           "Incompletas": ("_inc", "sum"),
           "Cant PO": ("Cant PO", "sum"), "Cant atendida": ("Cant atendida", "sum"),
           "Monto PO": ("Monto PO", "sum"), "Monto atendido": ("Monto atendido", "sum"),
           "Monto pendiente": ("Monto pendiente", "sum")},
    ).reset_index()
    d["% atendidas"] = d["Atendidas"] / d["POs"]
    d["% pendientes"] = d["Pendientes"] / d["POs"]
    d["% cantidad"] = np.where(d["Cant PO"] > 0, d["Cant atendida"] / d["Cant PO"], np.nan)
    d["% valorizado"] = np.where(d["Monto PO"] > 0, d["Monto atendido"] / d["Monto PO"], np.nan)
    dias = t[t["_inc"]].groupby(col)["Días vencida"].mean().rename("Días vencida prom.")
    return d.merge(dias, on=col, how="left")

# ##### FIN LÓGICA #####


# =====================================================
# ESTILO (tarjetas como en el dashboard de referencia)
# =====================================================
CSS = f"""
<style>
.stApp {{ background:#EEF2F6; }}
header[data-testid="stHeader"] {{ background:transparent; }}
.block-container {{
    padding-top:1.2rem;
    padding-left:1.6rem;
    padding-right:1.6rem;
    max-width:100%;
}}
[data-testid="stSidebar"] {{
    background: linear-gradient(
        180deg,
        #EAF3FA,
        #DDEAF5
    );
}}
div[class*="st-key-card"] {{
    background:#FFFFFF; border-radius:18px; padding:16px 22px;
    box-shadow:0 2px 12px rgba(30,60,90,.08); color:{INK};
}}
div[class*="st-key-card_hero"] {{
    background:linear-gradient(120deg,{NAVY} 0%,#2B7AA8 100%); color:#fff;
}}
.hero-t {{ font-size:1.9rem; font-weight:800; letter-spacing:.2px; margin:0; cursor:help; }}
.hero-s {{ font-size:.95rem; opacity:.9; margin-top:2px; }}
.hero-tag {{ float:right; background:rgba(255,255,255,.18); padding:6px 16px;
             border-radius:20px; font-weight:700; margin-top:-46px; }}
.ct {{ font-size:1.02rem; font-weight:800; color:{INK}; text-align:center; margin-bottom:4px; }}
.cs {{ font-size:.78rem; color:{MUTED}; text-align:center; margin-bottom:6px; }}
.khint {{ text-align:center; color:{MUTED}; font-size:.8rem; margin-bottom:8px; }}
.kitem {{ text-align:center; }}
.kico {{ width:44px; height:44px; border-radius:50%; margin:0 auto 4px; display:flex;
         align-items:center; justify-content:center; font-size:1.3rem; }}
.klab {{ font-weight:700; color:{INK}; font-size:.9rem; }}
.kval {{ font-weight:800; color:{INK}; font-size:1.4rem; line-height:1.5; }}
.kdelta {{ min-height:1.3rem; }}
.dl {{ font-size:.76rem; font-weight:700; }}
.dl-u {{ color:#1B9E5A; }} .dl-d {{ color:{RED}; }} .dl-n {{ color:{MUTED}; }}
div[class*="st-key-kbtn_"] {{ display:flex; justify-content:center; }}
div[class*="st-key-kbtn_"] button {{
    background:#F4F8FB; border:1px solid #D3DFEA; border-radius:12px; padding:0 14px; min-height:0;
}}
div[class*="st-key-kbtn_"] button p {{ font-size:1.4rem; font-weight:800; color:{NAVY}; line-height:1.5; margin:0; }}
div[class*="st-key-kbtn_"] button:hover {{ background:{NAVY}; border-color:{NAVY}; }}
div[class*="st-key-kbtn_"] button:hover p {{ color:#FFFFFF; }}
.srow {{ display:flex; justify-content:space-between; padding:7px 0; border-bottom:1px solid #EEF1F4;
         font-size:.92rem; }}
.srow span {{ color:{MUTED}; }} .srow b {{ color:{INK}; }}
.tip {{ cursor:help; border-bottom:1px dotted {MUT