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
    return f"{valor / base * 100:.1f}% del {nombre}" if base and base > 0 else ""


def delta_html(actual: float, previo: float, tipo: str) -> str:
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


TOL_PO = 0.001
ESTADOS_ITEM = ["Atendido", "Atendido parcial", "Pendiente de atención"]
ESTADOS_PO = ["Atendida", "Atendida parcial", "Pendiente de atención"]


def _es_falso(serie: pd.Series) -> pd.Series:
    return serie.astype(str).str.strip().str.upper().isin(["FALSE", "0", "0.0"])


def construir_items_po(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in ["PO Quantity", "PO Total Price", "RN Received Quantity", "RN Total Price"]:
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0) if c in d.columns else 0.0
    for c in ["PO Delivery Date", "RN Delivery Date"]:
        d[c] = pd.to_datetime(d[c], errors="coerce").dt.normalize() if c in d.columns else pd.NaT

    prov = d["PO Suppliers"].fillna("SIN PROVEEDOR").astype(str)
    d["Proveedor"] = prov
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
        Proveedor=("Proveedor", "first"),
        **{
            "Fecha PO": ("PO Delivery Date", "min"),
            "Familia": ("Familia", "first"),
            "Grupo": ("Grupo", "first"),
            "Ítem": ("Ítem", "first"),
            "Unidad": ("Unidad", "first"),
            "Almacén": ("Almacén", "first"),
            "Cant PO": ("PO Quantity", "sum"),
            "Monto PO": ("PO Total Price", "sum"),
            "Cant RN": ("RN Received Quantity", "sum"),
            "Monto RN": ("RN Total Price", "sum"),
            "F primera RN": ("_f_rn", "min"),
            "F última RN": ("_f_rn", "max")
        }
    ).reset_index().rename(columns={"PO Number": "PO", "PO Item Id": "Item Id"})
    it["Mes"] = it["Fecha PO"].dt.to_period("M").dt.to_timestamp()
    return it


def clasificar_items(it: pd.DataFrame, corte: pd.Timestamp) -> pd.DataFrame:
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
    e = it["Estado ítem"].astype(str)
    t = it.assign(_a=(e == "Atendido").astype(int), _p=(e == "Atendido parcial").astype(int),
                  _s=(e == "Pendiente de atención").astype(int))
    g = t.groupby("PO", sort=False).agg(
        Proveedor=("Proveedor", "first"),
        **{
            "Fecha PO": ("Fecha PO", "first"),
            "Almacén": ("Almacén", "first"),
            "Mes": ("Mes", "first"),
            "Ítems": ("Item Id", "size"),
            "Ítems atendidos": ("_a", "sum"),
            "Ítems parciales": ("_p", "sum"),
            "Ítems pendientes": ("_s", "sum"),
            "Cant PO": ("Cant PO", "sum"),
            "Cant atendida": ("Cant atendida", "sum"),
            "Monto PO": ("Monto PO", "sum"),
            "Monto atendido": ("Monto atendido", "sum"),
            "Monto pendiente": ("Monto pendiente", "sum"),
            "Días vencida": ("Días vencida", "max")
        }
    ).reset_index()
    p, s = g["Ítems parciales"], g["Ítems pendientes"]
    estado = np.select(
        [(p + s) == 0, s == g["Ítems"]],
        ["Atendida", "Pendiente de atención"],
        default="Atendida parcial"
    )
    g["Estado PO"] = pd.Categorical(estado, categories=ESTADOS_PO, ordered=True)
    g["Tipo de parcialidad"] = np.select(
        [
            (estado == "Atendida parcial") & (s > 0) & (p == 0),
            (estado == "Atendida parcial") & (s == 0) & (p > 0),
            (estado == "Atendida parcial")
        ],
        ["Faltan ítems", "Cantidades incompletas", "Faltan ítems y cantidades incompletas"],
        default="—"
    )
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
        **{
            "Atendidas": ("_a", "sum"),
            "Parciales": ("_p", "sum"),
            "Pendientes": ("_s", "sum"),
            "Incompletas": ("_inc", "sum"),
            "Cant PO": ("Cant PO", "sum"),
            "Cant atendida": ("Cant atendida", "sum"),
            "Monto PO": ("Monto PO", "sum"),
            "Monto atendido": ("Monto atendido", "sum"),
            "Monto pendiente": ("Monto pendiente", "sum")
        }
    ).reset_index()
    d["% atendidas"] = d["Atendidas"] / d["POs"]
    d["% pendientes"] = d["Pendientes"] / d["POs"]
    d["% cantidad"] = np.where(d["Cant PO"] > 0, d["Cant atendida"] / d["Cant PO"], np.nan)
    d["% valorizado"] = np.where(d["Monto PO"] > 0, d["Monto atendido"] / d["Monto PO"], np.nan)
    dias = t[t["_inc"]].groupby(col)["Días vencida"].mean().rename("Días vencida prom.")
    return d.merge(dias, on=col, how="left")


CSS = f"""
<style>
.stApp {{ background:#EEF2F6; }}
header[data-testid="stHeader"] {{ background:transparent; }}
.block-container {{ padding-top:1.2rem; padding-left:1.6rem; padding-right:1.6rem; max-width:100%; }}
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
.tip {{ cursor:help; border-bottom:1px dotted {MUTED}; }}
.pair {{ display:flex; justify-content:space-around; text-align:center; margin-top:2px; }}
.pair .pl {{ font-size:.8rem; color:{MUTED}; font-weight:700; }}
.pair .pv {{ font-size:1.15rem; font-weight:800; }}
.ksub {{ font-size:.76rem; color:{MUTED}; min-height:1.3rem; }}
section[data-testid="stSidebar"],
section[data-testid="stSidebar"] > div:first-child,
[data-testid="stSidebarContent"] {{ background:{COLOR_MENU}; }}
section[data-testid="stSidebar"][aria-expanded="true"] {{ min-width:250px; max-width:250px; }}
.menu-marca {{ font-size:1.35rem; font-weight:800; color:{NAVY}; margin:4px 0 0 0; }}
.menu-sub {{ font-size:.82rem; color:{MUTED}; margin:0 0 14px 0; }}
.menu-t {{ font-size:.78rem; font-weight:800; letter-spacing:.8px; color:{MUTED}; text-transform:uppercase; margin:6px 0 2px 0; }}
section[data-testid="stSidebar"] div[role="radiogroup"] {{ gap:6px; }}
section[data-testid="stSidebar"] div[role="radiogroup"] label {{
    padding:9px 12px; border-radius:12px; width:100%; cursor:pointer;
}}
section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {{
    background:#FFFFFF; box-shadow:0 1px 6px rgba(30,60,90,.15);
}}
section[data-testid="stSidebar"] div[role="radiogroup"] label p {{ font-size:.95rem; font-weight:600; color:{INK}; }}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


@st.cache_data(show_spinner="Cargando trazabilidad…")
def cargar(origen_bytes: bytes | None, ruta: str | None, tope: bool):
    origen = io.BytesIO(origen_bytes) if origen_bytes is not None else ruta
    crudo = leer_excel(origen)
    lineas_, corte_ = consolidar(crudo, tope_linea=tope)
    return lineas_, corte_, construir_items_po(crudo)


if ARCHIVO.exists():
    lineas, corte_def, items_po = cargar(None, str(ARCHIVO), TOPE_LINEA)
else:
    st.error(f"No se encontró el archivo en la ruta esperada: {ARCHIVO}. Asegúrate de que GitHub Actions haya generado y subido TRAZABILIDAD_BASE.xlsx a la carpeta OUTPUT.")
    subido = st.file_uploader("Archivo base (.xlsx)", type=["xlsx"])
    if subido is None:
        st.stop()
    lineas, corte_def, items_po = cargar(subido.getvalue(), None, TOPE_LINEA)

corte = pd.Timestamp(corte_def).normalize()


def base_layout(fig, h=260, legend=False):
    fig.update_layout(
        height=h, margin=dict(l=8, r=8, t=8, b=8), paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)", font=dict(family="Segoe UI, Arial", color=INK),
        showlegend=legend,
    )
    return fig


def grafico(fig, key):
    st.plotly_chart(fig, key=key, config={"displayModeBar": False})


def gauge(valor, meta, key):
    v = 0 if pd.isna(valor) else valor * 100
    fig = go.Figure(go.Indicator(
        mode="gauge+number", value=v,
        number={"suffix": "%", "valueformat": ".1f", "font": {"size": 34, "color": INK}},
        gauge={
            "axis": {"range": [0, 100], "tickwidth": 0, "tickfont": {"size": 10, "color": MUTED}},
            "bar": {"color": NAVY, "thickness": 0.28},
            "bgcolor": "white", "borderwidth": 0,
            "steps": [
                {"range": [0, meta - 5], "color": "#F7BFC1"},
                {"range": [meta - 5, meta], "color": "#FBE7A8"},
                {"range": [meta, 100], "color": "#BDE3CB"},
            ],
            "threshold": {"line": {"color": INK, "width": 3}, "thickness": 0.8, "value": meta},
        },
    ))
    base_layout(fig, h=210)
    fig.update_layout(margin=dict(l=20, r=20, t=20, b=0))
    grafico(fig, key)


def donut(cumplido, pendiente, nombre_ok, key):
    tot = cumplido + pendiente
    pct = cumplido / tot if tot > 0 else 0
    fig = go.Figure(go.Pie(
        labels=[nombre_ok, "Pendiente"], values=[cumplido, max(pendiente, 0)], hole=0.74,
        marker=dict(colors=[NAVY, RED], line=dict(color="white", width=2)),
        textinfo="none", sort=False, direction="clockwise",
        hovertemplate="%{label}: " + MONEDA + " %{value:,.0f}<extra></extra>",
    ))
    fig.add_annotation(text=f"<b>{pct * 100:.0f}%</b>", x=0.5, y=0.54, showarrow=False,
                       font=dict(size=34, color=NAVY))
    fig.add_annotation(text=nombre_ok.lower(), x=0.5, y=0.38, showarrow=False,
                       font=dict(size=12, color=MUTED))
    base_layout(fig, h=235)
    grafico(fig, key)


def pie(d, col, val, key):
    fig = go.Figure(go.Pie(
        labels=d[col], values=d[val], hole=0.0, sort=False,
        marker=dict(colors=PALETA[: len(d)], line=dict(color="white", width=2)),
        textinfo="percent", textfont=dict(color="white", size=13),
        hovertemplate="%{label}<br>" + MONEDA + " %{value:,.0f}<extra></extra>",
    ))
    base_layout(fig, h=235, legend=True)
    fig.update_layout(legend=dict(orientation="h", y=-0.08, font=dict(size=11)),
                      margin=dict(l=4, r=4, t=4, b=34))
    grafico(fig, key)


def stats(filas):
    out = []
    for f in filas:
        a, b = f[0], f[1]
        t = f[2] if len(f) > 2 and f[2] else ""
        val = f'<b class="tip" title="{t}">{b}</b>' if t else f"<b>{b}</b>"
        out.append(f'<div class="srow"><span>{a}</span>{val}</div>')
    return "<div>" + "".join(out) + "</div>"


def par(a_lab, a_val, b_lab, b_val, a_tip="", b_tip=""):
    return (f'<div class="pair"><div><div class="pl">{a_lab}</div>'
            f'<div class="pv tip" title="{a_tip}" style="color:{NAVY}">{a_val}</div></div>'
            f'<div><div class="pl">{b_lab}</div>'
            f'<div class="pv tip" title="{b_tip}" style="color:{RED}">{b_val}</div></div></div>')


COL_ESTADO_PO = {"Atendida": GREEN, "Atendida parcial": AMBAR, "Pendiente de atención": RED}
COL_ESTADO_ITEM = {"Atendido": GREEN, "Atendido parcial": AMBAR, "Pendiente de atención": RED}


def donut_estados(etiquetas, valores, colores, centro, sub, key):
    fig = go.Figure(go.Pie(
        labels=etiquetas, values=valores, hole=0.68, sort=False, direction="clockwise",
        marker=dict(colors=colores, line=dict(color="white", width=2)), textinfo="none",
        hovertemplate="%{label}<br>%{value:,} (%{percent})<extra></extra>",
    ))
    fig.add_annotation(text=f"<b>{centro}</b>", x=0.5, y=0.56, showarrow=False, font=dict(size=30, color=NAVY))
    fig.add_annotation(text=sub, x=0.5, y=0.40, showarrow=False, font=dict(size=12, color=MUTED))
    base_layout(fig, h=290, legend=True)
    fig.update_layout(legend=dict(orientation="h", y=-0.05, font=dict(size=10)), margin=dict(l=4, r=4, t=4, b=70))
    grafico(fig, key)


def kpi_html(icono, color, titulo, valor, sub):
    return (
        f'<div style="background:#FFFFFF; border-radius:18px; padding:16px 22px; box-shadow:0 2px 12px rgba(30,60,90,.08); color:{INK};">'
        f'<div style="text-align:center;"><div style="width:44px; height:44px; border-radius:50%; margin:0 auto 4px; display:flex; align-items:center; justify-content:center; font-size:1.3rem; background:{color}22">{icono}</div>'
        f'<div style="font-weight:700; color:{INK}; font-size:0.9rem;">{titulo}</div></div>'
        f'<div style="text-align:center;"><div style="font-weight:800; color:{INK}; font-size:1.4rem; line-height:1.5;">{valor}</div></div>'
        f'<div style="text-align:center; color:{MUTED}; font-size:0.76rem; min-height:1.3rem;">{sub}</div>'
        f'</div>'
    )


def reporte_fill_rate():
    cont_hero = st.container(key="card_hero")

    with st.container(key="card_filtros"):
        f1, f2, f3, f4, f5, f6 = st.columns([1.35, 1, 1, 1, 1.4, 0.95])
        with f6:
            st.markdown('<div style="height:1.75rem"></div>', unsafe_allow_html=True)
            corte_str = corte.strftime("%d/%m/%Y")
            solo_vencidas = st.checkbox(
                "Solo entregas vencidas", value=SOLO_VENCIDAS_DEFECTO, key="f_vencidas",
                help=f"Mide solo las líneas cuya fecha de entrega (SO Delivery Date) ya llegó a la fecha de corte "
                     f"({corte_str}). Desmárcalo para incluir también las entregas futuras.",
            )

        g_base = lineas[lineas["Entrega"] <= corte] if solo_vencidas else lineas
        if g_base.empty:
            st.warning("No hay datos para mostrar.")
            st.stop()

        f_min, f_max = g_base["Entrega"].min().date(), g_base["Entrega"].max().date()
        meses_base = sorted(g_base["Mes"].dropna().unique())
        opciones_mes = ["Todo el periodo"] + [mes_label(pd.Timestamp(m)) for m in reversed(meses_base)]
        mapa_mes = {mes_label(pd.Timestamp(m)): pd.Timestamp(m) for m in meses_base}
        tag = int(solo_vencidas)

        with f1:
            rango = st.date_input(
                "Fecha de entrega (SO Delivery Date)", value=(f_min, f_max), min_value=f_min, max_value=f_max,
                key=f"f_fecha_{tag}", help="Día o rango. Para un día puntual haz clic dos veces en la misma fecha.",
            )
        with f2:
            periodo = st.selectbox("Periodo (mes de entrega)", opciones_mes, key=f"f_periodo_{tag}")
        with f3:
            sel_fam = st.multiselect("Familia", sorted(lineas["Familia"].unique()), key="f_fam", placeholder="Todas")
        with f4:
            sel_alm = st.multiselect("Almacén (SOE Site)", sorted(lineas["Almacén"].unique()), key="f_alm",
                                     placeholder="Todos")
        with f5:
            sel_site = st.multiselect("SO Site", sorted(lineas["Sitio"].unique()), key="f_site", placeholder="Todos")

    g_ctx = g_base
    if sel_fam:
        g_ctx = g_ctx[g_ctx["Familia"].isin(sel_fam)]
    if sel_alm:
        g_ctx = g_ctx[g_ctx["Almacén"].isin(sel_alm)]
    if sel_site:
        g_ctx = g_ctx[g_ctx["Sitio"].isin(sel_site)]

    if g_ctx.empty:
        st.warning("No hay datos con los filtros seleccionados.")
        st.stop()

    if periodo == "Todo el periodo":
        g_p, g_prev = g_ctx, None
    else:
        m_sel = mapa_mes[periodo]
        g_p = g_ctx[g_ctx["Mes"] == m_sel]
        prev = g_ctx[g_ctx["Mes"] == (m_sel - pd.DateOffset(months=1))]
        g_prev = prev if not prev.empty else None

    if isinstance(rango, (tuple, list)):
        d_ini = rango[0]
        d_fin = rango[1] if len(rango) == 2 else rango[0]
    else:
        d_ini = d_fin = rango

    etiqueta = periodo
    if (d_ini, d_fin) != (f_min, f_max):
        g_p = g_p[(g_p["Entrega"].dt.date >= d_ini) & (g_p["Entrega"].dt.date <= d_fin)]
        g_prev = None
        d_ini_str = d_ini.strftime("%d/%m/%Y")
        d_fin_str = d_fin.strftime("%d/%m/%Y")
        etiqueta = d_ini_str if d_ini == d_fin else f"{d_ini_str} – {d_fin_str}"

    if g_p.empty:
        st.warning("No hay líneas con esa combinación de filtros.")
        st.stop()

    K = kpis(g_p)
    KP = kpis(g_prev) if g_prev is not None else None

    def prev_val(k):
        return KP[k] if KP is not None else None

    partes = []
    if sel_fam:
        partes.append(f"Familia: {', '.join(sel_fam)}")
    if sel_alm:
        partes.append(f"Almacén: {', '.join(sel_alm)}")
    if sel_site:
        partes.append(f"Site: {', '.join(sel_site)}")
    filtros_txt = " · ".join(partes) or "Todas las familias, almacenes y sites"

    corte_str_hero = corte.strftime("%d/%m/%Y")
    with cont_hero:
        st.markdown(
            f'<p class="hero-t" title="Data, Análisis, Visibilidad, Núcleo operativo, Control e Inteligencia logística">'
            f'📊 Da Vinci - Gestión de Abastecimiento</p>'
            f'<p class="hero-s">Reporte: {REPORTES[0]} · Compras (SO vs RN) · Despachos (RN vs OF) · Confirmación (OF vs RNO) · Montos en {MONEDA} · '
            f'Corte {corte_str_hero} ({"solo entregas vencidas" if solo_vencidas else "incluye entregas futuras"}) · '
            f'{filtros_txt}</p>'
            f'<span class="hero-tag">{etiqueta}</span>',
            unsafe_allow_html=True,
        )

    def contenido_eficiencia(pref, sub, valor, meta, filas, ok, pend, nombre_ok, nombre_pend,
                             pie_df, pie_col, pie_val, pie_titulo, pie_vacio, tip_ok="", tip_pend=""):
        st.caption(sub)
        c_g, c_s = st.columns([1.15, 1])
        with c_g:
            gauge(valor, meta, f"{pref}_g")
        with c_s:
            st.markdown(stats(filas), unsafe_allow_html=True)
        c_d, c_p = st.columns(2)
        with c_d:
            st.markdown('<div class="ct">Cumplimiento valorizado</div>', unsafe_allow_html=True)
            donut(ok, pend, nombre_ok, f"{pref}_d")
            st.markdown(par(nombre_ok, fmt_monto(ok), nombre_pend, fmt_monto(pend), tip_ok, tip_pend),
                        unsafe_allow_html=True)
        with c_p:
            st.markdown(f'<div class="ct">{pie_titulo}</div>', unsafe_allow_html=True)
            if pie_df.empty:
                st.info(pie_vacio)
            else:
                pie(pie_df, pie_col, pie_val, f"{pref}_p")

    SUFIJO_TOPE = "; con tope por línea" if TOPE_LINEA else ""

    def tip_cantidad(atendidas, pedidas):
        return (f"Unidades {atendidas} ÷ unidades {pedidas}, sumando todas las líneas sin distinguir la unidad de medida"
                f"{SUFIJO_TOPE}")

    @st.dialog("Eficiencia de compras · SO vs RN", width="large")
    def dlg_compras():
        pg = top_y_otros(resumen_por(g_p, "Grupo"), "Grupo", "Brecha compras")
        t_ok = pct_de(K["rn_c"], K["so"], "solicitado (SO)")
        t_br = pct_de(K["brecha_c"], K["so"], "solicitado (SO)")
        contenido_eficiencia(
            "dc", "Fill Rate: SO solicitado vs RN recepcionado en almacén", K["fr"], META_COMPRAS,
            [("Solicitado (SO)", fmt_monto(K["so"])),
             ("Recepcionado (≤ SO)", fmt_monto(K["rn_c"]), t_ok),
             ("Brecha", fmt_monto(K["brecha_c"]), t_br),
             ("Cumplimiento por cantidad", fmt_pct(K["cq_c"]), tip_cantidad("recepcionadas", "solicitadas")),
             ("Meta", f"{META_COMPRAS}%")],
            K["rn_c"], K["brecha_c"], "Recepcionado", "Pendiente",
            pg, "Grupo", "Brecha compras", "Brecha de compras por grupo", "Sin brecha de compras en el periodo.",
            t_ok, t_br,
        )

    @st.dialog("Eficiencia de despacho · RN vs OF", width="large")
    def dlg_despacho():
        ps = top_y_otros(resumen_por(g_p, "Sitio"), "Sitio", "Brecha despacho")
        t_ok = pct_de(K["of_c"], K["rn"], "recepcionado (RN)")
        t_br = pct_de(K["brecha_d"], K["rn"], "recepcionado (RN)")
        contenido_eficiencia(
            "dd", "Eficiencia: RN recepcionado vs OF despachado a sitio", K["ef"], META_DESPACHO,
            [("Recepcionado (RN)", fmt_monto(K["rn"])),
             ("Despachado (OF)", fmt_monto(K["of_c"]), t_ok),
             ("Por despachar", fmt_monto(K["brecha_d"]), t_br),
             ("Cumplimiento por cantidad", fmt_pct(K["cq_d"]), tip_cantidad("despachadas", "recepcionadas")),
             ("Meta", f"{META_DESPACHO}%")],
            K["of_c"], K["brecha_d"], "Despachado", "Por despachar",
            ps, "Sitio", "Brecha despacho", "Stock por despachar por sitio", "Sin saldo por despachar en el periodo.",
            t_ok, t_br,
        )

    @st.dialog("Confirmación en operación · OF vs RNO", width="large")
    def dlg_confirmacion():
        pe = top_y_otros(resumen_por(g_p, "Sitio"), "Sitio", "Brecha confirmación")
        t_ok = pct_de(K["rno_c"], K["of"], "despachado (OF)")
        t_br = pct_de(K["brecha_e"], K["of"], "despachado (OF)")
        contenido_eficiencia(
            "de", "OF despachado por el almacén central vs RNO confirmado por operaciones", K["ce"], META_CONFIRMACION,
            [("Despachado (OF)", fmt_monto(K["of"])),
             ("Confirmado (RNO)", fmt_monto(K["rno_c"]), t_ok),
             ("Sin confirmar", fmt_monto(K["brecha_e"]), t_br),
             ("Cumplimiento por cantidad", fmt_pct(K["cq_e"]), tip_cantidad("confirmadas", "despachadas")),
             ("Meta", f"{META_CONFIRMACION}%")],
            K["rno_c"], K["brecha_e"], "Confirmado", "Sin confirmar",
            pe, "Sitio", "Brecha confirmación", "Despacho sin confirmar por sitio",
            "Todo lo despachado está confirmado en el periodo.",
            t_ok, t_br,
        )

    def kcol(col, icono, color, titulo, valor, delta, boton=None, ayuda=None):
        with col:
            st.markdown(
                f'<div class="kitem"><div class="kico" style="background:{color}22">{icono}</div>'
                f'<div class="klab">{titulo}</div></div>', unsafe_allow_html=True)
            clic = False
            if boton:
                clic = st.button(valor, key=f"kbtn_{boton}", help=ayuda)
            else:
                st.markdown(f'<div class="kitem"><div class="kval">{valor}</div></div>', unsafe_allow_html=True)
            st.markdown(f'<div class="kitem kdelta">{delta}</div>', unsafe_allow_html=True)
        return clic

    with st.container(key="card_kpis"):
        st.markdown(
            '<div class="khint">Haz clic en el monto de <b>Recepcionado</b>, <b>Despachado</b> o <b>Confirmado</b> '
            'para ver su eficiencia</div>', unsafe_allow_html=True)
        kc = st.columns(7)
        kcol(kc[0], "🧾", NAVY, "Solicitado (SO)", fmt_monto(K["so"]), delta_html(K["so"], prev_val("so"), "pct"))
        abre_c = kcol(kc[1], "📥", STEEL, "Recepcionado (RN)", fmt_monto(K["rn"]),
                      delta_html(K["rn"], prev_val("rn"), "pct"), boton="rn", ayuda="Ver eficiencia de compras (SO vs RN)")
        abre_d = kcol(kc[2], "🚚", RED, "Despachado (OF)", fmt_monto(K["of"]),
                      delta_html(K["of"], prev_val("of"), "pct"), boton="of", ayuda="Ver eficiencia de despacho (RN vs OF)")
        abre_e = kcol(kc[3], "✅", GREEN, "Confirmado (RNO)", fmt_monto(K["rno"]),
                      delta_html(K["rno"], prev_val("rno"), "pct"), boton="rno", ayuda="Ver confirmación en operación (OF vs RNO)")
        kcol(kc[4], "🎯", NAVY, "Fill Rate Compras", fmt_pct(K["fr"]), delta_html(K["fr"], prev_val("fr"), "pp