#!/usr/bin/env python3
"""
Pipeline robusto en Python para Power BI (sin Power Query):
- Alimenta desde TRAZABILIDAD_BASE.xlsx (Sitios Remotos) y Trazabilidad base BI.xlsx (B&I)
- Mantiene descarga local/GitHub Releases y carpeta de salida PBI_UNIFICADO
- Blindaje de filtro madre (Origen: 'Sitios Remotos' | 'B&I'), auditoría SOE, topes y dimensiones
- Agrega dim_so_site.csv y dim_soe_site.csv (dim_soe_site restringida a Sitios Remotos; B&I no tiene SOE)
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable

import numpy as np
import pandas as pd


CABECERAS_42_OBJETIVO: list[str] = [
    "SO Site", "SO Number", "SO Creation Date", "SO Delivery Date", "SO Validation Date",
    "SO Item Id", "SO Family Name", "SO Group Name", "SO Sub Group Name", "SO Item Name",
    "SO Quantity", "SO Total Price", "SOE Site", "SOE Number", "SOE Creation Date",
    "SOE Validation Date", "SOE Quantity", "SOE Total Price", "PO Number", "PO Creation Date",
    "PO Delivery Date", "PO Validation Date", "PO Suppliers", "PO Packing Unit", "PO Quantity",
    "PO Total Price", "RN Number", "RN Delivery Order Number", "RN Creation Date",
    "RN Validation Date", "RN Received Quantity", "RN Total Price", "OF Number",
    "OF Creation Date", "OF Validation Date", "OF Quantity", "OF Total Price", "RNO Number",
    "RNO Creation Date", "RNO Validation Date", "RNO Received Quantity", "RNO Total Price",
]

COLUMNAS_NECESARIAS: list[str] = [
    "SO", "Entrega", "Pedido", "SO Site", "SO Number", "SO Validation Date",
    "SO Sub Group Name", "SOE Site", "SOE Validation Date", "SOE Quantity", "SOE Total Price",
    "PO Packing Unit", "RN Delivery Order Number", "RNO Validation Date", "Material",
    "Material desc.", "Familia", "Grupo", "Proveedor", "Almacén", "SO Q", "SO V", "PO",
    "Estado PO", "Fecha PO", "Fecha Entrega PO", "Fecha Modificación PO", "Modificado por",
    "RN", "RN Q", "RN V", "OF", "OF Q", "OF V", "RNO", "RNO Q", "RNO V",
    "Fecha Creacion SO", "Fecha Creacion SOE", "Fecha Creacion PO", "Fecha Creacion RN",
    "Fecha Creacion OF", "Fecha Creacion RNO", "Fecha Entrega SO",
    "Fecha Validacion OF", "Fecha Validacion RNO",
]

COLUMNAS_BI_PERMITIDAS: set[str] = {
    "SO", "Entrega", "Pedido", "SO Site", "SOE Site", "SO Number", "SO Validation Date",
    "SO Sub Group Name", "PO Packing Unit", "RN Delivery Order Number", "Material",
    "Material desc.", "Familia", "Grupo", "Proveedor", "Almacén", "SO Q", "SO V", "PO",
    "Estado PO", "Fecha PO", "Fecha Entrega PO", "Fecha Modificación PO", "Modificado por",
    "RN", "RN Q", "RN V", "Fecha Creacion SO", "Fecha Creacion PO", "Fecha Creacion RN",
    "Fecha Entrega SO",
}

MAPEO_COLUMNAS: dict[str, list[str]] = {
    "SO": ["SO Number", "SO"],
    "Entrega": ["SO Delivery Date", "Entrega"],
    "Pedido": ["SOE Number", "SO Number", "Pedido"],
    "SO Site": ["SO Site"],
    "SO Number": ["SO Number", "SO"],
    "SO Validation Date": ["SO Validation Date"],
    "SO Sub Group Name": ["SO Sub Group Name", "PO Sub Group Name", "RN Sub Group Name", "OF Sub Group Name", "RNO Sub Group Name"],
    "SOE Site": ["SOE Site", "SOE_SITE", "SOE Location"],
    "SOE Validation Date": ["SOE Validation Date"],
    "SOE Quantity": ["SOE Quantity"],
    "SOE Total Price": ["SOE Total Price"],
    "PO Packing Unit": ["PO Packing Unit"],
    "RN Delivery Order Number": ["RN Delivery Order Number"],
    "RNO Validation Date": ["RNO Validation Date"],
    "Material": ["SO Item Id", "PO Item Id", "RN Item Id", "OF Item Id", "RNO Item Id", "Material"],
    "Material desc.": ["SO Item Name", "PO Item Name", "RN Item Name", "OF Item Name", "RNO Item Name", "Material desc."],
    "Familia": ["SO Family Name", "PO Family Name", "RN Family Name", "OF Family Name", "RNO Family Name", "Familia"],
    "Grupo": ["SO Group Name", "PO Group Name", "RN Group Name", "OF Group Name", "RNO Group Name", "Grupo"],
    "Proveedor": ["PO Suppliers", "SO Suppliers", "SOE Suppliers", "Proveedor"],
    "Almacén": ["SO Location", "SOE Location", "OF Site To", "Almacén"],
    "SO Q": ["SO Quantity", "SO Q"],
    "SO V": ["SO Total Price", "SO V"],
    "PO": ["PO Number", "PO"],
    "Estado PO": ["PO Valid", "Estado PO"],
    "Fecha PO": ["PO Creation Date", "Fecha PO"],
    "Fecha Entrega PO": ["PO Delivery Date", "Fecha Entrega PO"],
    "Fecha Modificación PO": ["PO Validation Date", "Fecha Modificación PO"],
    "Modificado por": ["Modificado por"],
    "RN": ["RN Number", "RN"],
    "RN Q": ["RN Received Quantity", "RN Q"],
    "RN V": ["RN Total Price", "RN V"],
    "OF": ["OF Number", "OF"],
    "OF Q": ["OF Quantity", "OF Q"],
    "OF V": ["OF Total Price", "OF V"],
    "RNO": ["RNO Number", "RNO"],
    "RNO Q": ["RNO Received Quantity", "RNO Q"],
    "RNO V": ["RNO Total Price", "RNO V"],
    "Fecha Creacion SO": ["SO Creation Date", "Fecha Creacion SO"],
    "Fecha Creacion SOE": ["SOE Creation Date", "Fecha Creacion SOE"],
    "Fecha Creacion PO": ["PO Creation Date", "Fecha Creacion PO"],
    "Fecha Creacion RN": ["RN Creation Date", "Fecha Creacion RN"],
    "Fecha Creacion OF": ["OF Creation Date", "Fecha Creacion OF"],
    "Fecha Creacion RNO": ["RNO Creation Date", "Fecha Creacion RNO"],
    "Fecha Entrega SO": ["SO Delivery Date", "Fecha Entrega SO"],
    "Fecha Validacion OF": ["OF Validation Date", "Fecha Validacion OF"],
    "Fecha Validacion RNO": ["RNO Validation Date", "Fecha Validacion RNO"],
}

COLUMNAS_FECHAS: tuple[str, ...] = (
    "Entrega", "SO Validation Date", "SOE Validation Date", "RNO Validation Date",
    "Fecha PO", "Fecha Entrega PO", "Fecha Modificación PO", "Fecha Creacion SO",
    "Fecha Creacion SOE", "Fecha Creacion PO", "Fecha Creacion RN", "Fecha Creacion OF",
    "Fecha Creacion RNO", "Fecha Entrega SO", "Fecha Validacion OF", "Fecha Validacion RNO",
)


def descargar_asset_release(owner: str, repo: str, tag: str, asset_name: str, destino: Path) -> Path:
    destino.parent.mkdir(parents=True, exist_ok=True)
    url = (
        f"https://github.com/{urllib.parse.quote(owner.strip(), safe='')}/"
        f"{urllib.parse.quote(repo.strip(), safe='')}/releases/download/"
        f"{urllib.parse.quote(tag.strip(), safe='')}/{urllib.parse.quote(asset_name.strip(), safe='')}"
    )
    headers = {"User-Agent": "PBI-Trazabilidad-Robusta/2.1", "Accept": "application/octet-stream"}
    token = os.getenv("GITHUB_TOKEN", "").strip()
    if token:
        headers["Authorization"] = f"Bearer {token}"

    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=180) as resp:
        contenido = resp.read()

    tmp = destino.with_suffix(destino.suffix + ".tmp")
    tmp.write_bytes(contenido)
    tmp.replace(destino)
    return destino


def obtener_excel_entrada(
    nombre_archivo: str, owner: str, repo: str, tag: str, tmp_dir: Path, carpetas_locales: Iterable[Path]
) -> Path:
    nombre_limpio = nombre_archivo.strip()
    for carpeta in carpetas_locales:
        candidato = carpeta / nombre_limpio
        if candidato.exists() and candidato.is_file() and candidato.stat().st_size > 0:
            print(f"Usando archivo local: {candidato}")
            return candidato
    print(f"Descargando de Release ({tag}): {nombre_limpio}")
    return descargar_asset_release(owner, repo, tag, nombre_limpio, tmp_dir / nombre_limpio)


def normalizar_texto(serie: pd.Series) -> pd.Series:
    return (
        serie.fillna("").astype(str).str.strip()
        .replace({"nan": "", "None": "", "NaT": "", "nat": "", "NAN": "", "NONE": "", "NULL": "", "<NA>": ""})
    )


def normalizar_codigo_site(serie: pd.Series) -> pd.Series:
    return normalizar_texto(serie).str.upper()


def a_numero(serie: pd.Series, default: float | None = 0.0) -> pd.Series:
    if pd.api.types.is_numeric_dtype(serie):
        s = serie.astype(float)
    else:
        limpia = serie.fillna("").astype(str).str.strip().str.replace(r"[^\d,.\-]", "", regex=True)
        tiene_coma = limpia.str.contains(",", regex=False) & ~limpia.str.contains(".", regex=False)
        normalizada = np.where(
            tiene_coma, limpia.str.replace(",", ".", regex=False), limpia.str.replace(",", "", regex=False)
        )
        s = pd.to_numeric(normalizada, errors="coerce")
    return s if default is None else s.fillna(default).astype(float)


def a_fecha(serie: pd.Series) -> pd.Series:
    return pd.to_datetime(serie, errors="coerce")


def calcular_lead_time_dias(inicio: pd.Series, fin: pd.Series) -> pd.Series:
    return (fin - inicio).dt.total_seconds() / 86400.0


def detectar_fecha_corte(df_remotos: pd.DataFrame, df_bi: pd.DataFrame) -> datetime:
    fechas: list[pd.Timestamp] = []
    for df in (df_remotos, df_bi):
        for col in ("Fecha Modificación PO", "Fecha PO", "Entrega"):
            if col in df.columns:
                f = a_fecha(df[col]).dropna()
                if not f.empty:
                    fechas.append(f.max())
    return pd.Timestamp(max(fechas)).to_pydatetime() if fechas else datetime.now()


def tomar_columna(df: pd.DataFrame, candidatos: list[str], default=np.nan) -> pd.Series:
    for col in candidatos:
        if col in df.columns:
            return df[col]
    return pd.Series([default] * len(df), index=df.index)


def prorratear_rno_seguro(df: pd.DataFrame, grp_cols: list[str], base_col: str, target_col: str) -> pd.Series:
    rno_total = df.groupby(grp_cols, dropna=False)[target_col].transform("sum")
    tiene_rno = rno_total != 0
    if not tiene_rno.any():
        return df[target_col]

    base_sum = df.groupby(grp_cols, dropna=False)[base_col].transform("sum")
    factor = np.where((base_sum > 0) & (df[base_col] > 0), df[base_col] / base_sum.replace(0, np.nan), np.nan)
    prorrateado = rno_total * factor

    sin_base = tiene_rno & (base_sum <= 0)
    es_primera = ~df.duplicated(subset=grp_cols, keep="first")
    fallback = np.where(es_primera, rno_total, 0.0)

    resultado = np.where(sin_base, fallback, np.where(np.isnan(prorrateado), df[target_col], prorrateado))
    return pd.Series(resultado, index=df.index)


def preparar_base(ruta_xlsx: Path, origen: str, almacenes_excluidos: set[str], es_bi: bool) -> pd.DataFrame:
    df_raw = pd.read_excel(ruta_xlsx, engine="openpyxl")
    df_raw.columns = [str(c).strip() for c in df_raw.columns]

    df = pd.DataFrame(index=df_raw.index)
    for col in COLUMNAS_NECESARIAS:
        df[col] = np.nan if (es_bi and col not in COLUMNAS_BI_PERMITIDAS) else tomar_columna(
            df_raw, MAPEO_COLUMNAS.get(col, [col]), default=np.nan
        )

    for col_txt in (
        "SO", "SO Number", "SO Sub Group Name", "PO Packing Unit",
        "RN Delivery Order Number", "Pedido", "Material", "Material desc.",
        "Familia", "Grupo", "Proveedor", "Almacén", "PO", "Estado PO",
        "Modificado por", "RN", "OF", "RNO",
    ):
        df[col_txt] = normalizar_texto(df[col_txt])

    df["SO Site"] = normalizar_codigo_site(df["SO Site"])
    # B&I no tiene etapa SOE; se fuerza vacío para evitar contaminación o cruces inválidos
    df["SOE Site"] = "" if es_bi else normalizar_codigo_site(df["SOE Site"])

    df["ITEM_ID"] = df["Material"]

    if almacenes_excluidos:
        df = df[~df["Almacén"].str.upper().isin(almacenes_excluidos)].copy()

    for col_fec in COLUMNAS_FECHAS:
        df[col_fec] = a_fecha(df[col_fec])

    df["Lead_Time_SO_PO_dias"] = calcular_lead_time_dias(df["Fecha Creacion SO"], df["Fecha Creacion PO"])
    df["Lead_Time_PO_RN_dias"] = calcular_lead_time_dias(df["Fecha Creacion PO"], df["Fecha Creacion RN"])

    df["SO_q"] = a_numero(df["SO Q"], 0.0)
    df["SO"] = a_numero(df["SO V"], 0.0)
    df["RN_q"] = a_numero(df["RN Q"], 0.0)
    df["RN"] = a_numero(df["RN V"], 0.0)

    if es_bi:
        for c in ("SOE Quantity", "SOE Total Price", "OF_q", "OF", "RNO_q", "RNO"):
            df[c] = np.nan
        for c in ("Lead_Time_SO_SOE_dias", "Lead_Time_RN_OF_dias", "Lead_Time_OF_RNO_dias"):
            df[c] = np.nan
        df["Dif_SO_SOE_q"] = np.nan
        df["Flag_SOE_Diff"] = "N/A"
        df["Flag_RNO_Sin_OF"] = False
    else:
        df["SOE Quantity"] = a_numero(df["SOE Quantity"], 0.0)
        df["SOE Total Price"] = a_numero(df["SOE Total Price"], 0.0)
        df["Dif_SO_SOE_q"] = df["SO_q"] - df["SOE Quantity"]
        df["Flag_SOE_Diff"] = np.where(df["Dif_SO_SOE_q"].abs() > 1e-6, "REVISAR", "OK")

        df["Lead_Time_SO_SOE_dias"] = calcular_lead_time_dias(df["Fecha Creacion SO"], df["Fecha Creacion SOE"])
        df["OF_q"] = a_numero(df["OF Q"], 0.0)
        df["OF"] = a_numero(df["OF V"], 0.0)
        df["RNO_q"] = a_numero(df["RNO Q"], 0.0)
        df["RNO"] = a_numero(df["RNO V"], 0.0)

        df["Lead_Time_RN_OF_dias"] = calcular_lead_time_dias(df["Fecha Creacion RN"], df["Fecha Creacion OF"])
        df["Lead_Time_OF_RNO_dias"] = calcular_lead_time_dias(df["Fecha Creacion OF"], df["Fecha Creacion RNO"])

        grp_cols = ["PO", "ITEM_ID"]
        of_sum_grp = df.groupby(grp_cols, dropna=False)["OF"].transform("sum")
        df["Flag_RNO_Sin_OF"] = ((df["RNO"] != 0) | (df["RNO_q"] != 0)) & (of_sum_grp <= 0)

        df["RNO"] = prorratear_rno_seguro(df, grp_cols, "OF", "RNO")
        df["RNO_q"] = prorratear_rno_seguro(df, grp_cols, "OF_q", "RNO_q")

    so_pos = np.maximum(df["SO"], 0.0)
    so_q_pos = np.maximum(df["SO_q"], 0.0)
    df["RN_c"] = np.minimum(np.maximum(df["RN"], 0.0), so_pos)
    df["RN_qc"] = np.minimum(np.maximum(df["RN_q"], 0.0), so_q_pos)

    if es_bi:
        for c in ("OF_c", "OF_qc", "RNO_c", "RNO_qc"):
            df[c] = np.nan
    else:
        df["OF_c"] = np.minimum(np.maximum(df["OF"], 0.0), np.maximum(df["RN_c"], 0.0))
        df["OF_qc"] = np.minimum(np.maximum(df["OF_q"], 0.0), np.maximum(df["RN_qc"], 0.0))
        df["RNO_c"] = np.minimum(np.maximum(df["RNO"], 0.0), np.maximum(df["OF_c"], 0.0))
        df["RNO_qc"] = np.minimum(np.maximum(df["RNO_q"], 0.0), np.maximum(df["OF_qc"], 0.0))

    fecha_ref = df["Entrega"].fillna(df["Fecha PO"])
    df["Mes"] = fecha_ref.dt.to_period("M").dt.to_timestamp()
    df["Origen"] = origen
    return df


def clasificar_estado(solicitado: pd.Series, atendido: pd.Series) -> pd.Series:
    sol = pd.to_numeric(solicitado, errors="coerce").fillna(0.0)
    ate = pd.to_numeric(atendido, errors="coerce").fillna(0.0)
    return pd.Series(
        np.select([ate <= 1e-6, ate + 1e-6 < sol], ["Pendiente", "Atendido parcial"], default="Atendido"),
        index=solicitado.index,
    )


def construir_tablas_pbi(df_lineas: pd.DataFrame, fecha_corte: datetime):
    cols_lineas = [
        "Origen", "Mes", "Entrega", "Fecha Entrega SO", "Fecha Entrega PO",
        "Fecha Creacion SO", "Fecha Creacion SOE", "Fecha Creacion PO", "Fecha Creacion RN",
        "Fecha Creacion OF", "Fecha Creacion RNO", "SO Validation Date", "SOE Validation Date",
        "Fecha Validacion OF", "Fecha Validacion RNO", "RNO Validation Date",
        "Lead_Time_SO_SOE_dias", "Lead_Time_SO_PO_dias", "Lead_Time_PO_RN_dias",
        "Lead_Time_RN_OF_dias", "Lead_Time_OF_RNO_dias", "SO", "SO Number", "Pedido",
        "SO Site", "SOE Site", "ITEM_ID", "Material", "Material desc.", "Familia", "Grupo",
        "SO Sub Group Name", "Proveedor", "Almacén", "PO", "Estado PO", "Fecha PO",
        "Fecha Modificación PO", "Modificado por", "PO Packing Unit", "RN",
        "RN Delivery Order Number", "OF", "RNO", "SO_q", "SOE Quantity", "SOE Total Price",
        "Dif_SO_SOE_q", "Flag_SOE_Diff", "Flag_RNO_Sin_OF", "RN_q", "OF_q", "RNO_q",
        "RN_c", "OF_c", "RNO_c", "RN_qc", "OF_qc", "RNO_qc",
    ]
    lineas_out = df_lineas[cols_lineas].copy()

    con_po = df_lineas[df_lineas["PO"] != ""].copy()
    if con_po.empty:
        items_out = pd.DataFrame(columns=[
            "Origen", "PO", "ITEM_ID", "Material", "Material desc.", "Familia", "Grupo",
            "Proveedor", "Almacén", "SO Site", "SOE Site", "Fecha PO", "Fecha Entrega PO",
            "Estado PO", "Monto PO", "Monto atendido", "Monto pendiente", "Estado item",
        ])
        pos_out = pd.DataFrame(columns=[
            "Origen", "PO", "Proveedor", "Almacén", "SO Site", "SOE Site", "Fecha PO",
            "Fecha Entrega PO", "Estado PO", "Monto PO", "Monto atendido", "Monto pendiente",
            "Estado PO calc", "Tipo de parcialidad", "Días vencida", "Vencida",
        ])
        pos_multiatributo_remotos = 0
        pos_multiatributo_bi = 0
    else:
        items_out = (
            con_po.groupby(["Origen", "PO", "ITEM_ID"], as_index=False, dropna=False)
            .agg({
                "Material": "first", "Material desc.": "first", "Familia": "first", "Grupo": "first",
                "Proveedor": "first", "Almacén": "first", "SO Site": "first", "SOE Site": "first",
                "Fecha PO": "min", "Fecha Entrega PO": "max", "Estado PO": "first",
                "SO": "sum", "RN_c": "sum",
            })
            .rename(columns={"SO": "Monto PO", "RN_c": "Monto atendido"})
        )
        items_out["Monto pendiente"] = np.maximum(items_out["Monto PO"] - items_out["Monto atendido"], 0.0)
        items_out["Estado item"] = clasificar_estado(items_out["Monto PO"], items_out["Monto atendido"])

        pos_out = (
            con_po.groupby(["Origen", "PO"], as_index=False, dropna=False)
            .agg({
                "Proveedor": "first", "Almacén": "first", "SO Site": "first", "SOE Site": "first",
                "Fecha PO": "min", "Fecha Entrega PO": "max", "Estado PO": "first",
                "SO": "sum", "RN_c": "sum",
            })
            .rename(columns={"SO": "Monto PO", "RN_c": "Monto atendido"})
        )
        pos_out["Monto pendiente"] = np.maximum(pos_out["Monto PO"] - pos_out["Monto atendido"], 0.0)
        pos_out["Estado PO calc"] = clasificar_estado(pos_out["Monto PO"], pos_out["Monto atendido"])

        card_po = con_po.groupby(["Origen", "PO"], as_index=False).agg(
            n_prov=("Proveedor", "nunique"),
            n_alm=("Almacén", "nunique"),
        )
        card_po["multi"] = (card_po["n_prov"] > 1) | (card_po["n_alm"] > 1)
        pos_multiatributo_remotos = int(card_po.loc[card_po["Origen"] == "Sitios Remotos", "multi"].sum())
        pos_multiatributo_bi = int(card_po.loc[card_po["Origen"] == "B&I", "multi"].sum())

        resumen_items = (
            items_out.groupby(["Origen", "PO"], as_index=False)["Estado item"]
            .agg(
                n_atendidos=lambda s: int((s == "Atendido").sum()),
                n_parciales=lambda s: int((s == "Atendido parcial").sum()),
                n_pendientes=lambda s: int((s == "Pendiente").sum()),
            )
        )
        pos_out = pos_out.merge(resumen_items, on=["Origen", "PO"], how="left").fillna(0)
        pos_out["Tipo de parcialidad"] = np.select(
            [
                pos_out["Estado PO calc"] == "Atendido",
                pos_out["Estado PO calc"] == "Pendiente",
                (pos_out["n_atendidos"] > 0) & (pos_out["n_pendientes"] > 0),
                pos_out["n_parciales"] > 0,
            ],
            ["Completa", "Sin atención", "Parcial mixta (atendidos + pendientes)", "Parcial por ítem"],
            default="Parcial",
        )
        pos_out.drop(columns=["n_atendidos", "n_parciales", "n_pendientes"], inplace=True)

        dias = (pd.Timestamp(fecha_corte) - pos_out["Fecha Entrega PO"]).dt.days
        pos_out["Días vencida"] = np.where(
            (pos_out["Monto pendiente"] > 1e-6) & dias.notna() & (dias > 0), dias, 0
        ).astype(int)
        pos_out["Vencida"] = pos_out["Días vencida"] > 0

    dim_item = (
        df_lineas[df_lineas["ITEM_ID"] != ""][["ITEM_ID", "Material desc.", "Familia", "Grupo", "SO Sub Group Name"]]
        .drop_duplicates(subset=["ITEM_ID"])
    )
    dim_proveedor = (
        df_lineas[df_lineas["Proveedor"] != ""][["Proveedor"]]
        .drop_duplicates(subset=["Proveedor"])
    )
    dim_operacion = pd.DataFrame({
        "Origen": ["Sitios Remotos", "B&I"],
        "Etapas_Activas": ["SO-SOE-PO-RN-OF-RNO", "SO-PO-RN"],
        "Aplica_SOE": [True, False],
        "Aplica_OF_RNO": [True, False],
    })

    # Dimensiones dedicadas para segmentadores
    dim_so_site = (
        df_lineas[df_lineas["SO Site"] != ""][["SO Site"]]
        .drop_duplicates(subset=["SO Site"])
        .sort_values("SO Site")
        .reset_index(drop=True)
    )
    # Restringida estrictamente a Sitios Remotos porque B&I no tiene etapa SOE
    mask_rem_soe = (df_lineas["Origen"] == "Sitios Remotos") & (df_lineas["SOE Site"] != "")
    dim_soe_site = (
        df_lineas.loc[mask_rem_soe, ["SOE Site"]]
        .drop_duplicates(subset=["SOE Site"])
        .sort_values("SOE Site")
        .reset_index(drop=True)
    )

    def contar_en_plazo(origen_val: str) -> int:
        sub = pos_out[pos_out["Origen"] == origen_val]
        return 0 if sub.empty else int((~sub["Vencida"]).sum())

    mask_rem = df_lineas["Origen"] == "Sitios Remotos"
    meta_out = pd.DataFrame([{
        "fecha_corte": fecha_corte.strftime("%Y-%m-%d %H:%M:%S"),
        "generado_en_utc": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"),
        "total_lineas": int(len(lineas_out)),
        "total_items_po": int(len(items_out)),
        "total_pos": int(len(pos_out)),
        "lineas_sin_po": int((df_lineas["PO"] == "").sum()),
        "lineas_sin_item_id": int((df_lineas["ITEM_ID"] == "").sum()),
        "pos_multiatributo_remotos": pos_multiatributo_remotos,
        "pos_multiatributo_bi": pos_multiatributo_bi,
        "alertas_soe_diff_remotos": int((df_lineas.loc[mask_rem, "Flag_SOE_Diff"] == "REVISAR").sum()),
        "alertas_soe_diff_bi_estado": "NO_APLICA",
        "rno_sin_of_remotos": int(df_lineas.loc[mask_rem, "Flag_RNO_Sin_OF"].sum()),
        "pos_en_plazo_remotos": contar_en_plazo("Sitios Remotos"),
        "pos_en_plazo_bi": contar_en_plazo("B&I"),
    }])

    return (
        lineas_out, items_out, pos_out, meta_out,
        dim_item, dim_proveedor, dim_operacion, dim_so_site, dim_soe_site,
    )


def parse_args(argv: Iterable[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Genera CSVs unificados y dimensiones para Power BI.")
    parser.add_argument("--owner", required=True)
    parser.add_argument("--repo", required=True)
    parser.add_argument("--tag", required=True)
    parser.add_argument("--archivo-remotos", default="TRAZABILIDAD_BASE.xlsx")
    parser.add_argument("--archivo-bi", default="Trazabilidad base BI.xlsx")
    parser.add_argument("--excluir-almacenes", default="WHC1")
    parser.add_argument("--salida", default="PBI_UNIFICADO")
    return parser.parse_args(list(argv) if argv is not None else None)


def main(argv: Iterable[str] | None = None) -> int:
    args = parse_args(argv)
    salida_dir = Path(args.salida)
    salida_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir = salida_dir / "_tmp_descargas"
    carpetas_locales = [Path("OUTPUT"), Path("output"), salida_dir]
    almacenes_excluidos = {x.strip().upper() for x in re.split(r"[,;]+", args.excluir_almacenes or "") if x.strip()}

    ruta_remotos = obtener_excel_entrada(args.archivo_remotos, args.owner, args.repo, args.tag, tmp_dir, carpetas_locales)
    ruta_bi = obtener_excel_entrada(args.archivo_bi, args.owner, args.repo, args.tag, tmp_dir, carpetas_locales)

    df_remotos = preparar_base(ruta_remotos, "Sitios Remotos", almacenes_excluidos, es_bi=False)
    df_bi = preparar_base(ruta_bi, "B&I", almacenes_excluidos, es_bi=True)

    fecha_corte = detectar_fecha_corte(df_remotos, df_bi)
    df_unificado = pd.concat([df_remotos, df_bi], ignore_index=True)

    (
        lineas_out, items_out, pos_out, meta_out,
        dim_item, dim_proveedor, dim_operacion, dim_so_site, dim_soe_site,
    ) = construir_tablas_pbi(df_unificado, fecha_corte)

    lineas_out.to_csv(salida_dir / "lineas_unificadas.csv", index=False, encoding="utf-8-sig")
    items_out.to_csv(salida_dir / "items_po_unificados.csv", index=False, encoding="utf-8-sig")
    pos_out.to_csv(salida_dir / "pos_unificadas.csv", index=False, encoding="utf-8-sig")
    meta_out.to_csv(salida_dir / "metadata_corte.csv", index=False, encoding="utf-8-sig")
    dim_item.to_csv(salida_dir / "dim_item.csv", index=False, encoding="utf-8-sig")
    dim_proveedor.to_csv(salida_dir / "dim_proveedor.csv", index=False, encoding="utf-8-sig")
    dim_operacion.to_csv(salida_dir / "dim_operacion.csv", index=False, encoding="utf-8-sig")
    dim_so_site.to_csv(salida_dir / "dim_so_site.csv", index=False, encoding="utf-8-sig")
    dim_soe_site.to_csv(salida_dir / "dim_soe_site.csv", index=False, encoding="utf-8-sig")

    print(f"Listo. CSVs guardados en: {salida_dir.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())