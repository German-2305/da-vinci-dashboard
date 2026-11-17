"""
TRAZABILIDAD BASE + TRAZABILIDAD BASE BI

Una sola corrida genera los dos Excel en la carpeta OUTPUT:
  - TRAZABILIDAD_BASE.xlsx      : solo SOE Site = NEWREST ALMACEN LIMA / AREQUIPA
  - Trazabilidad base BI.xlsx   : todo lo demas (se eliminan Lima y Arequipa)
La logica de limpieza es la misma para ambos.
"""
import unicodedata

import pandas as pd
from pathlib import Path

# ======================================================
# CONFIGURACION (ADAPTADA PARA EJECUCION EN LA NUBE / LOCAL)
# ======================================================

BASE_DIR = Path(__file__).resolve().parent

DATA_DIR = BASE_DIR / "DATA_FABRIK_LOCAL"
OUTPUT_DIR = BASE_DIR / "OUTPUT"

SOURCE_FILE = DATA_DIR / "Trazabilidad_Food-FB.xlsx"

OUTPUT_FILE = OUTPUT_DIR / "TRAZABILIDAD_BASE.xlsx"
OUTPUT_FILE_BI = OUTPUT_DIR / "Trazabilidad base BI.xlsx"

# ======================================================
# CARGAR DATA FABRIC
# ======================================================

print("\nLeyendo Data_Fabric...")

df = pd.read_excel(
    SOURCE_FILE,
    sheet_name="Data_Fabric"
)

print(
    f"Registros cargados: {len(df):,}"
)

# ======================================================
# ELIMINAR PO STATUS = CANCELLED
# ======================================================

if "PO Status" in df.columns:

    filas_antes = len(df)

    df = df[
        ~df["PO Status"]
        .astype(str)
        .str.upper()
        .str.strip()
        .eq("CANCELLED")
    ]

    print(
        f"Filas eliminadas PO Status=Cancelled: "
        f"{filas_antes - len(df):,}"
    )

# ======================================================
# ELIMINAR SO IS ACTIVE = FALSO
# ======================================================

if "SO Is Active" in df.columns:

    filas_antes = len(df)

    df = df[
        ~df["SO Is Active"]
        .astype(str)
        .str.upper()
        .str.strip()
        .eq("FALSO")
    ]

    print(
        f"Filas eliminadas SO Is Active=FALSO: "
        f"{filas_antes - len(df):,}"
    )

print(
    f"Registros después de filtros iniciales: {len(df):,}"
)

columnas_requeridas = [

    "SO Item Id",
    "SO Family Name",
    "SO Group Name",
    "SO Item Name",

    "PO Item Id",
    "PO Family Name",
    "PO Group Name",
    "PO Item Name",
    "PO Packing Unit"

]

faltantes = [
    c
    for c in columnas_requeridas
    if c not in df.columns
]

if faltantes:

    raise Exception(
        "Data_Fabric no contiene:\n"
        + "\n".join(faltantes)
    )

# ======================================================
# ELIMINAR COLUMNAS NO REQUERIDAS
# ======================================================

columnas_eliminar = [

    "PO Status",
    "RN Status",
    "RNO Status",

    "RN NumberString",
    "RNO NumberString",

    "Sem_Deliv_OC",
    "Mes_Deliv"

]

df.drop(
    columns=[
        c
        for c in columnas_eliminar
        if c in df.columns
    ],
    inplace=True,
    errors="ignore"
)

# ======================================================
# RENOMBRAR COLUMNAS
# ======================================================

df.rename(
    columns={

        "SO Is Active":
            "SO Product Active",

        "SOE Is Active":
            "SOE Product Active",

        "PO Is Valid":
            "PO Valid",

        "OF Is Valid":
            "OF Valid",

        "RNO Is Active":
            "RNO Is Valid",

        "RN Quantity":
            "RN Received Quantity",

        "RNO Quantity":
            "RNO Received Quantity"

    },
    inplace=True
)

# ======================================================
# RECONSTRUIR COLUMNAS HISTORICAS
# ======================================================

# ------------------------------------------------------
# SOE
# ------------------------------------------------------

df["SOE Family Name"] = df["SO Family Name"]
df["SOE Group Name"]  = df["SO Group Name"]
df["SOE Item Id"]     = df["SO Item Id"]
df["SOE Item Name"]   = df["SO Item Name"]

# ------------------------------------------------------
# RN
# ------------------------------------------------------

df["RN Item Id"]      = df["PO Item Id"]
df["RN Family Name"]  = df["PO Family Name"]
df["RN Group Name"]   = df["PO Group Name"]
df["RN Item Name"]    = df["PO Item Name"]
df["RN Packing Unit"] = df["PO Packing Unit"]

# ------------------------------------------------------
# OF
# ------------------------------------------------------

df["OF Item Id"]      = df["RN Item Id"]
df["OF Family Name"]  = df["RN Family Name"]
df["OF Group Name"]   = df["RN Group Name"]
df["OF Item Name"]    = df["RN Item Name"]

# ------------------------------------------------------
# RNO
# ------------------------------------------------------

df["RNO Item Id"]      = df["OF Item Id"]
df["RNO Family Name"]  = df["OF Family Name"]
df["RNO Group Name"]   = df["OF Group Name"]
df["RNO Item Name"]    = df["OF Item Name"]

# ======================================================
# COMPLETAR CAMPOS SO VACIOS DESDE PO
# ======================================================

print(
    "\nCompletando campos vacíos de SO desde PO..."
)

columnas_so_po = {

    "SO Suppliers":        "PO Suppliers",
    "SO Item Id":          "PO Item Id",
    "SO Family Name":      "PO Family Name",
    "SO Group Name":       "PO Group Name",
    "SO Sub Group Name":   "PO Group Name",
    "SO Item Name":        "PO Item Name",
    "SO Packing Unit":     "PO Packing Unit",
    "SO Quantity":         "PO Quantity",
    "SO Packing Price":    "PO Packing Price",
    "SO Total Price":      "PO Total Price",
    "SO Tax Amount":       "PO Tax Amount",
    "SO Total Price Tax":  "PO Total Price Tax",
    "SO Product Active":   "PO Product Active"

}

for col_so, col_po in columnas_so_po.items():

    if (
        col_so in df.columns
        and
        col_po in df.columns
    ):

        df[col_so] = df[col_so].astype("object")

        mask = (

            df["SO Number"]
            .astype(str)
            .str.strip()
            .ne("")

        ) & (

            df[col_so]
            .replace("", pd.NA)
            .isna()

        )

        df.loc[
            mask,
            col_so
        ] = df.loc[
            mask,
            col_po
        ]

print(
    "Completar campos SO desde PO finalizado."
)

# ======================================================
# COMPLETAR CAMPOS SOE VACIOS DESDE PO
# ======================================================

print(
    "\nCompletando campos vacíos de SOE desde PO..."
)

columnas_soe_po = {

    "SOE Suppliers":        "PO Suppliers",
    "SOE Family Name":      "PO Family Name",
    "SOE Group Name":       "PO Group Name",
    "SOE Item Id":          "PO Item Id",
    "SOE Item Name":        "PO Item Name",
    "SOE Packing Unit":     "PO Packing Unit",
    "SOE Quantity":         "PO Quantity",
    "SOE Packing Price":    "PO Packing Price",
    "SOE Total Price":      "PO Total Price",
    "SOE Tax Amount":       "PO Tax Amount",
    "SOE Total Price Tax":  "PO Total Price Tax",
    "SOE Product Active":   "PO Product Active"

}

for col_soe, col_po in columnas_soe_po.items():

    if (
        col_soe in df.columns
        and
        col_po in df.columns
    ):
        df[col_soe] = df[col_soe].astype("object")

        mask = (

            df["PO Number"]
            .astype(str)
            .str.strip()
            .ne("")

        ) & (

            df[col_soe].isna()

            |

            df[col_soe]
            .astype(str)
            .str.strip()
            .eq("")

        )

        df.loc[
            mask,
            col_soe
        ] = df.loc[
            mask,
            col_po
        ]

print(
    "Completar campos SOE desde PO finalizado."
)

# ======================================================
# REORDENAR COLUMNAS
# EXACTAMENTE IGUAL AL REPORTE HISTORICO
# ======================================================

COLUMNAS_FINALES = [

    # SO
    "SO Site",
    "SO Number",
    "SO Creation Date",
    "SO Initial Date",
    "SO Final Date",
    "SO Delivery Date",
    "SO Location",
    "SO Valid",
    "SO Validation Date",
    "SO Suppliers",
    "SO Item Id",
    "SO Family Name",
    "SO Group Name",
    "SO Sub Group Name",
    "SO Item Name",
    "SO Packing Unit",
    "SO Quantity",
    "SO Packing Price",
    "SO Total Price",
    "SO Tax Amount",
    "SO Total Price Tax",
    "SO Product Active",

    # SOE
    "SOE Site",
    "SOE Number",
    "SOE Creation Date",
    "SOE Initial Date",
    "SOE Final Date",
    "SOE Delivery Date",
    "SOE Location",
    "SOE Valid",
    "SOE Validation Date",
    "SOE Suppliers",
    "SOE Family Name",
    "SOE Group Name",
    "SOE Item Id",
    "SOE Item Name",
    "SOE Packing Unit",
    "SOE Quantity",
    "SOE Packing Price",
    "SOE Total Price",
    "SOE Tax Amount",
    "SOE Total Price Tax",
    "SOE Product Active",

    # PO
    "PO Number",
    "PO Creation Date",
    "PO Delivery Date",
    "PO Valid",
    "PO Validation Date",
    "PO Suppliers",
    "PO Item Id",
    "PO Family Name",
    "PO Group Name",
    "PO Item Name",
    "PO Packing Unit",
    "PO Quantity",
    "PO Packing Price",
    "PO Total Price",
    "PO Tax Amount",
    "PO Total Price Tax",
    "PO Product Active",

    # RN
    "RN Number",
    "RN Delivery Order Number",
    "RN Creation Date",
    "RN Delivery Date",
    "RN Is Valid",
    "RN Validation Date",
    "RN Item Id",
    "RN Family Name",
    "RN Group Name",
    "RN Item Name",
    "RN Packing Unit",
    "RN Received Quantity",
    "RN Packing Price",
    "RN Total Price",
    "RN Tax Amount",
    "RN Total Price Tax",
    "RN Product Active",

    # OF
    "OF Number",
    "OF Date",
    "OF Creation Date",
    "OF Site From",
    "OF Site To",
    "OF Valid",
    "OF Validation Date",
    "OF Item Id",
    "OF Family Name",
    "OF Group Name",
    "OF Item Name",
    "OF Quantity",
    "OF Total Price",
    "OF Tax Amount",
    "OF Total Price Tax",
    "OF Product Active",

    # RNO
    "RNO Number",
    "RNO Delivery Order Number",
    "RNO Creation Date",
    "RNO Delivery Date",
    "RNO Is Valid",
    "RNO Validation Date",
    "RNO Item Id",
    "RNO Family Name",
    "RNO Group Name",
    "RNO Item Name",
    "RNO Packing Unit",
    "RNO Received Quantity",
    "RNO Packing Price",
    "RNO Total Price",
    "RNO Tax Amount",
    "RNO Total Price Tax",
    "RNO Product Active"
]

# ======================================================
# FUNCION AUXILIAR PARA COMPARAR NOMBRES DE SITE
# ======================================================

def normalizar_site(valor):

    texto = unicodedata.normalize(
        "NFKD", str(valor)
    ).encode("ascii", "ignore").decode()

    return " ".join(texto.upper().split())

# ======================================================
# PROCESO POR REPORTE
# ======================================================

def generar_trazabilidad(df_comun, modo, archivo_salida, nombre):

    df = df_comun.copy()

    print("\n" + "=" * 60)
    print(f"GENERANDO {nombre}")
    print("=" * 60)

    sites_validos = [
        "NEWREST ALMACEN LIMA",
        "NEWREST ALMACEN AREQUIPA"
    ]

    if modo == "BASE":

        df = df[
            df["SOE Site"]
            .astype(str)
            .str.upper()
            .isin(
                [s.upper() for s in sites_validos]
            )
        ]

    else:

        sites_excluir_norm = {
            normalizar_site(x)
            for x in sites_validos
        }

        filas_antes = len(df)

        df = df[
            ~df["SOE Site"]
            .map(normalizar_site)
            .isin(sites_excluir_norm)
        ]

        print(
            f"Filas eliminadas SOE Site = Newrest Almacen Lima / Arequipa: "
            f"{filas_antes - len(df):,}"
        )

    print(
        f"Después filtro SITE: {len(df):,}"
    )

    # ======================================================
    # ELIMINAR SOLO RN Received Quantity = 0
    # ======================================================

    df = df[

        pd.to_numeric(
            df["RN Received Quantity"],
            errors="coerce"
        )
        .ne(0)

        |

        df["RN Received Quantity"].isna()

    ]

    print(
        f"Después eliminar RN Received Quantity = 0: {len(df):,}"
    )

    # ======================================================
    # ORDENAMIENTO
    # ======================================================

    df = df.sort_values(
        by=[
            "SO Item Name",
            "SO Number",
            "OF Quantity"
        ],
        ascending=[
            True,
            True,
            False
        ]
    )

    # ======================================================
    # LIMPIAR BLOQUE OF SI OF Quantity = 0
    # ======================================================

    columnas_of = [

        "OF Number",
        "OF Date",
        "OF Creation Date",
        "OF Site From",
        "OF Site To",
        "OF Valid",
        "OF Validation Date",
        "OF Item Id",
        "OF Family Name",
        "OF Group Name",
        "OF Item Name",
        "OF Quantity",
        "OF Total Price",
        "OF Tax Amount",
        "OF Total Price Tax",
        "OF Product Active"

    ]

    mask_of_cero = (

        pd.to_numeric(
            df["OF Quantity"],
            errors="coerce"
        )
        .fillna(0)
        == 0

    )

    for col in columnas_of:

        if col in df.columns:

            df[col] = df[col].astype("object")

            df.loc[
                mask_of_cero,
                col
            ] = ""

    # ======================================================
    # REEMPLAZAR NULOS POR VACIO
    # ======================================================

    df = df.fillna("")

    # ======================================================
    # FUNCION DUPLICADOS
    # ======================================================

    def depurar_duplicados(
        df,
        campo_documento,
        campo_item,
        campo_qty,
        campo_total,
        nombre
    ):

        registros_validos = (

            df[campo_documento]
            .astype(str)
            .str.strip()
            != ""

        ) & (

            df[campo_item]
            .astype(str)
            .str.strip()
            != ""

        )

        duplicados = (

            registros_validos

        ) & (

            df.duplicated(
                subset=[
                    campo_documento,
                    campo_item
                ],
                keep="first"
            )

        )

        df.loc[
            duplicados &
            (
                df[campo_qty]
                .astype(str)
                .str.strip()
                != ""
            ),
            campo_qty
        ] = 0

        df.loc[
            duplicados &
            (
                df[campo_total]
                .astype(str)
                .str.strip()
                != ""
            ),
            campo_total
        ] = 0

        print(
            f"{nombre} duplicados encontrados: "
            f"{duplicados.sum():,}"
        )

        return df

    df = depurar_duplicados(
        df,
        "SO Number",
        "SO Item Id",
        "SO Quantity",
        "SO Total Price",
        "SO"
    )

    df = depurar_duplicados(
        df,
        "SOE Number",
        "SOE Item Id",
        "SOE Quantity",
        "SOE Total Price",
        "SOE"
    )

    df = depurar_duplicados(
        df,
        "PO Number",
        "PO Item Id",
        "PO Quantity",
        "PO Total Price",
        "PO"
    )

    df = depurar_duplicados(
        df,
        "RN Number",
        "RN Item Id",
        "RN Received Quantity",
        "RN Total Price",
        "RN"
    )

    df = depurar_duplicados(
        df,
        "OF Number",
        "OF Item Id",
        "OF Quantity",
        "OF Total Price",
        "OF"
    )

    # ======================================================
    # FUNCION REPARTO RNO
    # ======================================================

    def repartir_rno_por_of(df):

        doc = df["RNO Number"].astype(str).str.strip()
        item = df["RNO Item Id"].astype(str).str.strip()

        validos = (doc != "") & (item != "")

        primera = validos & ~df.duplicated(
            subset=["RNO Number", "RNO Item Id"],
            keep="first"
        )

        claves = [df["RNO Number"], df["RNO Item Id"]]

        pares = [
            ("RNO Received Quantity", "OF Quantity"),
            ("RNO Total Price", "OF Total Price")
        ]

        filas_repartidas = 0

        for campo_rno, campo_of in pares:

            rno = pd.to_numeric(
                df[campo_rno], errors="coerce"
            ).fillna(0)

            peso = pd.to_numeric(
                df[campo_of], errors="coerce"
            ).fillna(0).where(validos, 0)

            total_doc = rno.where(validos).groupby(claves).transform("first")

            suma_peso = peso.groupby(claves).transform("sum")

            reparto = total_doc * peso / suma_peso.where(suma_peso > 0)

            nuevo = reparto.where(
                validos & (suma_peso > 0),
                rno.where(primera, 0)
            )

            con_valor = validos & (
                df[campo_rno].astype(str).str.strip() != ""
            )

            df[campo_rno] = df[campo_rno].astype("object")

            df.loc[con_valor, campo_rno] = nuevo[con_valor].values

            if campo_rno == "RNO Total Price":
                filas_repartidas = int(
                    (con_valor & (suma_peso > 0) & ~primera & (nuevo > 0)).sum()
                )

        print(
            f"RNO repartido proporcional al OF "
            f"(filas con parte del RNO): {filas_repartidas:,}"
        )

        return df

    df = repartir_rno_por_of(df)

    # ======================================================
    # ELIMINAR FILAS SIN MOVIMIENTO
    # ======================================================

    so_qty = pd.to_numeric(df["SO Quantity"], errors="coerce").fillna(0)
    soe_qty = pd.to_numeric(df["SOE Quantity"], errors="coerce").fillna(0)
    po_qty = pd.to_numeric(df["PO Quantity"], errors="coerce").fillna(0)
    rn_qty = pd.to_numeric(df["RN Received Quantity"], errors="coerce").fillna(0)
    of_qty = pd.to_numeric(df["OF Quantity"], errors="coerce").fillna(0)
    rno_qty = pd.to_numeric(df["RNO Received Quantity"], errors="coerce").fillna(0)

    filas_sin_movimiento = (
        (so_qty == 0)
        & (soe_qty == 0)
        & (po_qty == 0)
        & (rn_qty == 0)
        & (of_qty == 0)
        & (rno_qty == 0)
    )

    cantidad_eliminadas = filas_sin_movimiento.sum()

    df = df.loc[~filas_sin_movimiento].copy()

    print(
        f"Filas eliminadas sin movimiento: "
        f"{cantidad_eliminadas:,}"
    )

    print(
        f"Registros restantes: "
        f"{len(df):,}"
    )

    # ======================================================
    # AJUSTE FINAL ALMACEN LIMA
    # ======================================================

    print(
        "\nAplicando ajuste final ALMACEN LIMA..."
    )

    mask_almacen_lima = (

        df["PO Suppliers"]
        .astype(str)
        .str.upper()
        .str.contains(
            "ALMACEN LIMA",
            na=False
        )

    ) & (

        df["OF Number"]
        .astype(str)
        .str.strip()
        != ""

    )

    cantidad_ajustes = int(mask_almacen_lima.sum())

    print(
        f"Filas encontradas ALMACEN LIMA: "
        f"{cantidad_ajustes:,}"
    )

    if cantidad_ajustes > 0:

        origen_qty = pd.to_numeric(
            df.loc[mask_almacen_lima, "OF Quantity"],
            errors="coerce"
        )

        origen_total = pd.to_numeric(
            df.loc[mask_almacen_lima, "OF Total Price"],
            errors="coerce"
        )

        df.loc[mask_almacen_lima, "RN Received Quantity"] = origen_qty.values
        df.loc[mask_almacen_lima, "RN Total Price"] = origen_total.values

    print(
        f"Filas ajustadas ALMACEN LIMA: "
        f"{cantidad_ajustes:,}"
    )

    # ======================================================
    # VALIDAR COLUMNAS FINALES
    # ======================================================

    faltantes = [
        c
        for c in COLUMNAS_FINALES
        if c not in df.columns
    ]

    if faltantes:

        raise Exception(
            "Faltan columnas:\n"
            + "\n".join(faltantes)
        )

    # ======================================================
    # REORDENAR COLUMNAS FINALES
    # ======================================================

    df = df[COLUMNAS_FINALES]

    # ======================================================
    # EXPORTAR
    # ======================================================

    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    df.to_excel(
        archivo_salida,
        index=False
    )

    # ======================================================
    # RESUMEN
    # ======================================================

    print("\n" + "=" * 60)
    print(f"{nombre} GENERADA CORRECTAMENTE")
    print(f"Registros finales : {len(df):,}")
    print(f"Archivo generado : {archivo_salida}")
    print("=" * 60)

# ======================================================
# GENERAR AMBOS REPORTES
# ======================================================

REPORTES_A_GENERAR = [
    ("BASE", OUTPUT_FILE,    "TRAZABILIDAD_BASE"),
    ("BI",   OUTPUT_FILE_BI, "TRAZABILIDAD BASE BI")
]

for modo, archivo, nombre in REPORTES_A_GENERAR:

    generar_trazabilidad(
        df,
        modo,
        archivo,
        nombre
    )

print("\nProceso finalizado: se generaron ambos reportes.")
