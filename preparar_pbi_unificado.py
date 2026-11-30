from __future__ import annotations

import argparse
import os
from pathlib import Path
import unicodedata
import urllib.request
import numpy as np
import pandas as pd

MONEDA = "S/"
TOPE_LINEA = True
TOL_PO = 0.001
STOCK_PROPIO = "ALMACEN LIMA"

NECESARIAS = [
    "SO Number", "SO Item Id", "SO Site", "SOE Site", "SO Family Name", "SO Group Name",
    "SO Suppliers", "PO Suppliers", "SO Delivery Date", "SO Creation Date",
    "RN Delivery Date", "OF Date", "RNO Delivery Date", "RNO Number", "RNO Item Id",
    "SO Total Price", "PO Total Price", "RN Total Price", "OF Total Price", "RNO Total Price",
    "SO Quantity", "RN Received Quantity", "OF Quantity", "RNO Received Quantity",
    "PO Number", "PO Item Id", "PO Quantity", "PO Delivery Date", "PO Valid", "RN Number", "RN Is Valid",
    "PO Family Name", "PO Group Name", "PO Item Name", "PO Packing Unit",
]
MONTOS = ["SO Total Price", "PO Total Price", "RN Total Price", "OF Total Price", "RNO Total Price"]
CANTIDADES = ["SO Quantity", "RN Received Quantity", "OF Quantity", "RNO Received Quantity"]
FECHAS = ["SO Delivery Date", "SO Creation Date", "RN Delivery Date", "OF Date", "RNO Delivery Date"]


def _norm(x) -> str:
    return unicodedata.normalize("NFKD", str(x)).encode("ascii", "ignore").decode().upper()


def es_almacen_como_sitio(serie: pd.Series) -> pd.Series:
    mapa = {v: _norm(v) for v in serie.dropna().unique()}
    n = serie.map(mapa).fillna("")
    return n.str.contains("NEWREST", na=False) & n.str.contains("ALMACEN", na=False)


def _es_falso(serie: pd.Series) -> pd.Series:
    return serie.astype(str).str.strip().str.upper().isin(["FALSE", "0", "0.0"])


def descargar_asset_release(owner: str, repo: str, tag: str, asset_name: str, destino: Path) -> Path:
    destino.parent.mkdir(parents=True, exist_ok=True)
    url = f"https://github.com/{owner}/{repo}/releases/download/{tag}/{asset_name}"
    headers = {"User-Agent": "DaVinci-PBI-Unificado/1.0"}
    token = os.getenv("GITHUB_TOKEN", "")
    if token:
        headers["Authorization"] = f"Bearer {token}"
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=180) as resp:
        contenido = resp.read()
    tmp = destino.with_suffix(".tmp")
    tmp.write_bytes(contenido)
    tmp.replace(destino)
    return destino


def _preparar_base(df: pd.DataFrame, es_bi: bool = False) -> pd.DataFrame:
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]

    cols_num = MONTOS + CANTIDADES
    for c in cols_num:
        if c in d.columns:
            if es_bi and c in ["OF Total Price", "RNO Total Price", "OF Quantity", "RNO Received Quantity"]:
                d[c] = np.nan
            else:
                d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0.0)
        else:
            d[c] = np.nan if es_bi else 0.0

    for c in FECHAS:
        if c in d.columns:
            if es_bi and c in ["OF Date", "RNO Delivery Date"]:
                d[c] = pd.NaT
            else:
                d[c] = pd.to_datetime(d[c], errors="coerce")
        else:
            d[c] = pd.NaT

    if "SO Site" in d.columns:
        d = d[~es_almacen_como_sitio(d["SO Site"])].copy()
    else:
        d["SO Site"] = "SIN DATO"

    if not es_bi and "RNO Number" in d.columns and "RNO Item Id" in d.columns:
        clave = [d["RNO Number"], d["RNO Item Id"]]
        tiene = d["RNO Number"].notna() & d["RNO Item Id"].notna()
        for col_rno, col_of in [("RNO Total Price", "OF Total Price"), ("RNO Received Quantity", "OF Quantity")]:
            peso = d[col_of].where(tiene, 0.0)
            suma_peso = peso.groupby(clave).transform("sum")
            total_doc = d[col_rno].where(tiene, 0.0).groupby(clave).transform("sum")
            reparto = total_doc * peso / suma_peso.replace(0, np.nan)
            d[col_rno] = np.where(tiene & (suma_peso > 0), reparto, d[col_rno])
            d[col_rno] = np.nan_to_num(d[col_rno].astype(float))

    if "PO Suppliers" in d.columns and "SO Suppliers" in d.columns:
        d["Proveedor"] = d["PO Suppliers"].fillna(d["SO Suppliers"])
    elif "PO Suppliers" in d.columns:
        d["Proveedor"] = d["PO Suppliers"]
    else:
        d["Proveedor"] = d.get("SO Suppliers", "SIN PROVEEDOR")
    d["Proveedor"] = d["Proveedor"].fillna("SIN PROVEEDOR").astype(str)
    d["Es_stock"] = d["Proveedor"].str.upper().str.contains(STOCK_PROPIO, na=False)

    if "SOE Site" in d.columns:
        alm = d["SOE Site"].fillna("SIN DATO").astype(str).str.upper()
    else:
        alm = pd.Series("SIN DATO", index=d.index)
    d["Almacén"] = alm.str.replace("NEWREST ALMACEN", "", regex=False).str.strip().replace("", "SIN DATO")
    return d


def consolidar_lineas_origen(df: pd.DataFrame, origen: str, es_bi: bool = False, tope_linea: bool = True) -> pd.DataFrame:
    d = _preparar_base(df, es_bi=es_bi)

    def _agg_num(col: str):
        if es_bi and col in ["OF Total Price", "RNO Total Price", "OF Quantity", "RNO Received Quantity"]:
            return (col, lambda s: np.nan if s.isna().all() else s.sum())
        return (col, "sum")

    agg = {
        "SO Site": "first",
        "SO Family Name": "first",
        "SO Group Name": "first",
        "Proveedor": "first",
        "Es_stock": "max",
        "Almacén": "first",
        "SO Delivery Date": "min",
    }
    for c in MONTOS + CANTIDADES:
        nombre_agg, func_agg = _agg_num(c)
        agg[nombre_agg] = func_agg

    g = d.groupby(["SO Number", "SO Item Id"], sort=False).agg(**agg).reset_index() if False else (
        d.groupby(["SO Number", "SO Item Id"], sort=False).agg(agg).reset_index()
    )
    g = g.rename(columns={
        "SO Number": "Pedido",
        "SO Site": "Sitio",
        "SO Family Name": "Familia",
        "SO Group Name": "Grupo",
        "SO Delivery Date": "Entrega",
        "SO Total Price": "SO",
        "PO Total Price": "PO",
        "RN Total Price": "RN",
        "OF Total Price": "OF",
        "RNO Total Price": "RNO",
        "SO Quantity": "SO_q",
        "RN Received Quantity": "RN_q",
        "OF Quantity": "OF_q",
        "RNO Received Quantity": "RNO_q",
    })

    for c in ["Sitio", "Familia", "Grupo"]:
        g[c] = g[c].fillna("SIN DATO").astype(str)

    for c in ["SO", "PO", "RN", "SO_q", "RN_q"]:
        g[c] = pd.to_numeric(g[c], errors="coerce").fillna(0.0).clip(lower=0)

    if es_bi:
        for c in ["OF", "RNO", "OF_q", "RNO_q"]:
            g[c] = np.nan
    else:
        for c in ["OF", "RNO", "OF_q", "RNO_q"]:
            g[c] = pd.to_numeric(g[c], errors="coerce").fillna(0.0).clip(lower=0)

    if tope_linea:
        g["RN_c"] = np.minimum(g["RN"], g["SO"])
        g["RN_qc"] = np.minimum(g["RN_q"], g["SO_q"])
        if es_bi:
            g["OF_c"] = np.nan
            g["RNO_c"] = np.nan
            g["OF_qc"] = np.nan
            g["RNO_qc"] = np.nan
        else:
            g["OF_c"] = np.minimum(g["OF"], g["RN"])
            g["RNO_c"] = np.minimum(g["RNO"], g["OF"])
            g["OF_qc"] = np.minimum(g["OF_q"], g["RN_q"])
            g["RNO_qc"] = np.minimum(g["RNO_q"], g["OF_q"])
    else:
        g["RN_c"], g["RN_qc"] = g["RN"], g["RN_q"]
        if es_bi:
            g["OF_c"] = np.nan
            g["RNO_c"] = np.nan
            g["OF_qc"] = np.nan
            g["RNO_qc"] = np.nan
        else:
            g["OF_c"], g["RNO_c"] = g["OF"], g["RNO"]
            g["OF_qc"], g["RNO_qc"] = g["OF_q"], g["RNO_q"]

    g["Mes"] = g["Entrega"].dt.to_period("M").dt.to_timestamp()
    g["Origen"] = origen
    return g


def procesar_pos_origen(df: pd.DataFrame, origen: str, corte: pd.Timestamp) -> tuple[pd.DataFrame, pd.DataFrame, int]:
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
            "F última RN": ("_f_rn", "max"),
        },
    ).reset_index().rename(columns={"PO Number": "PO", "PO Item Id": "Item Id"})
    it["Mes"] = it["Fecha PO"].dt.to_period("M").dt.to_timestamp()

    en_plazo = int(it.loc[it["Fecha PO"] > corte, "PO"].nunique())
    it = it[it["Fecha PO"] <= corte].copy()

    completo = it["Cant RN"] >= it["Cant PO"] * (1 - TOL_PO)
    parcial = (it["Cant RN"] > 0) & ~completo
    it["Estado ítem"] = np.select([completo, parcial], ["Atendido", "Atendido parcial"],
                                  default="Pendiente de atención")
    it["Cant atendida"] = np.minimum(it["Cant RN"], it["Cant PO"])
    it["Faltante"] = it["Cant PO"] - it["Cant atendida"]
    frac = (it["Cant atendida"] / it["Cant PO"].replace(0, np.nan)).fillna(1.0)
    it["% cumpl"] = frac
    it["Monto atendido"] = it["Monto PO"] * frac
    it["Monto pendiente"] = it["Monto PO"] - it["Monto atendido"]
    it["Días vencida"] = np.where(completo, np.nan, (corte - it["Fecha PO"]).dt.days).astype(float)
    it["Origen"] = origen

    e = it["Estado ítem"].astype(str)
    t = it.assign(
        _a=(e == "Atendido").astype(int),
        _p=(e == "Atendido parcial").astype(int),
        _s=(e == "Pendiente de atención").astype(int),
    )
    pos = t.groupby("PO", sort=False).agg(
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
            "Días vencida": ("Días vencida", "max"),
        },
    ).reset_index()

    p, s = pos["Ítems parciales"], pos["Ítems pendientes"]
    estado = np.select(
        [(p + s) == 0, s == pos["Ítems"]],
        ["Atendida", "Pendiente de atención"],
        default="Atendida parcial",
    )
    pos["Estado PO"] = estado
    pos["Tipo de parcialidad"] = np.select(
        [
            (estado == "Atendida parcial") & (s > 0) & (p == 0),
            (estado == "Atendida parcial") & (s == 0) & (p > 0),
            (estado == "Atendida parcial"),
        ],
        ["Faltan ítems", "Cantidades incompletas", "Faltan ítems y cantidades incompletas"],
        default="—",
    )
    pos["% cantidad"] = np.where(pos["Cant PO"] > 0, pos["Cant atendida"] / pos["Cant PO"], np.nan)
    pos["Origen"] = origen
    return it, pos, en_plazo


def obtener_corte(dfs: list[pd.DataFrame]) -> pd.Timestamp:
    fechas_max = []
    for d in dfs:
        for c in ["SO Creation Date", "RN Delivery Date", "OF Date", "RNO Delivery Date"]:
            if c in d.columns:
                s = pd.to_datetime(d[c], errors="coerce")
                if s.notna().any():
                    fechas_max.append(s.max())
    return pd.Timestamp(max(fechas_max)).normalize()


def main():
    parser = argparse.ArgumentParser(description="Prepara CSVs unificados (Sitios Remotos y B&I) para Power BI.")
    parser.add_argument("--owner", required=True)
    parser.add_argument("--repo", required=True)
    parser.add_argument("--tag", required=True)
    parser.add_argument("--archivo-remotos", default="TRAZABILIDAD_BASE.xlsx")
    parser.add_argument("--archivo-bi", default="Trazabilidad base BI.xlsx")
    parser.add_argument("--cache-dir", default=Path("CACHE_RELEASE"), type=Path)
    parser.add_argument("--salida", default=Path("PBI_UNIFICADO"), type=Path)
    args = parser.parse_args()

    args.salida.mkdir(parents=True, exist_ok=True)

    ruta_remotos = descargar_asset_release(
        args.owner, args.repo, args.tag, args.archivo_remotos, args.cache_dir / args.archivo_remotos
    )
    ruta_bi = descargar_asset_release(
        args.owner, args.repo, args.tag, args.archivo_bi, args.cache_dir / args.archivo_bi
    )

    crudo_remotos = pd.read_excel(ruta_remotos, usecols=lambda c: str(c).strip() in NECESARIAS)
    crudo_bi = pd.read_excel(ruta_bi, usecols=lambda c: str(c).strip() in NECESARIAS)

    corte = obtener_corte([crudo_remotos, crudo_bi])

    lineas_remotos = consolidar_lineas_origen(crudo_remotos, origen="Sitios Remotos", es_bi=False, tope_linea=TOPE_LINEA)
    lineas_bi = consolidar_lineas_origen(crudo_bi, origen="B&I", es_bi=True, tope_linea=TOPE_LINEA)
    lineas_unificadas = pd.concat([lineas_remotos, lineas_bi], ignore_index=True)
    lineas_unificadas["Es_vencida_corte"] = (lineas_unificadas["Entrega"].dt.normalize() <= corte).astype(int)

    it_rem, pos_rem, plazo_rem = procesar_pos_origen(crudo_remotos, "Sitios Remotos", corte)
    it_bi, pos_bi, plazo_bi = procesar_pos_origen(crudo_bi, "B&I", corte)

    items_unificados = pd.concat([it_rem, it_bi], ignore_index=True)
    pos_unificadas = pd.concat([pos_rem, pos_bi], ignore_index=True)

    lineas_unificadas.to_csv(args.salida / "lineas_unificadas.csv", index=False, encoding="utf-8-sig")
    items_unificados.to_csv(args.salida / "items_po_unificados.csv", index=False, encoding="utf-8-sig")
    pos_unificadas.to_csv(args.salida / "pos_unificadas.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame([{
        "fecha_corte": corte.strftime("%Y-%m-%d"),
        "pos_en_plazo_remotos": plazo_rem,
        "pos_en_plazo_bi": plazo_bi,
        "moneda": MONEDA,
    }]).to_csv(args.salida / "metadata_corte.csv", index=False, encoding="utf-8-sig")

    print(
        f"Listo. Corte: {corte.strftime('%d/%m/%Y')} | "
        f"Líneas totales: {len(lineas_unificadas):,} | POs totales: {len(pos_unificadas):,}"
    )


if __name__ == "__main__":
    main()