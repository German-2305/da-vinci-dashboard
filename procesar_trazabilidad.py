"""
TRAZABILIDAD BASE + TRAZABILIDAD BASE BI (VERSION DEFINITIVA CLOUD & LOCAL)
- Descarga automáticamente el archivo maestro desde tu OneDrive/SharePoint institucional y lo guarda en la carpeta DATA.
- Procesa filtros, duplicados, repartos y ajustes de Almacén Lima.
- Inyecta los resultados limpios en la plantilla corporativa (PLANTILLA).
- Guarda los reportes finales formateados en OUTPUT y los envía por correo.
"""
import unicodedata
import requests
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
import smtplib
from email.message import EmailMessage
import os

# ======================================================
# CONFIGURACION DE RUTAS Y ENLACE DE DESCARGA DIRECTA
# ======================================================

BASE_DIR = Path(__file__).resolve().parent

DATA_DIR = BASE_DIR / "DATA"
OUTPUT_DIR = BASE_DIR / "OUTPUT"
PLANTILLA_DIR = BASE_DIR / "PLANTILLA"

# Asegurar que las carpetas existan
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
PLANTILLA_DIR.mkdir(parents=True, exist_ok=True)
DATA_DIR.mkdir(parents=True, exist_ok=True)

SOURCE_FILE = DATA_DIR / "Trazabilidad_Food-FB.xlsx"
PLANTILLA_REPORTE = PLANTILLA_DIR / "Resumen_Trazabilidad_.xlsx"

# Archivos finales en OUTPUT
OUTPUT_FILE = OUTPUT_DIR / "TRAZABILIDAD_BASE.xlsx"
OUTPUT_FILE_BI = OUTPUT_DIR / "Trazabilidad base BI.xlsx"

REPORTE_FINAL_BASE = OUTPUT_DIR / "Resumen_Trazabilidad_Final.xlsx"
REPORTE_FINAL_BI = OUTPUT_DIR / "Resumen_Trazabilidad_BI_Final.xlsx"

# Enlace directo de descarga de tu OneDrive/SharePoint
URL_ONEDRIVE = "https://newrestgroup-my.sharepoint.com/:x:/g/personal/almacen_lima5_newrest_eu/IQAsGUutlPoUT5ZHu5ON89N4AaS13y7tUIeFXyhFn29QAZ4?e=Yl8YLY&download=1"

# ======================================================
# DESCARGA AUTOMÁTICA EN LA CARPETA DATA
# ======================================================

print("\nDescargando archivo maestro actualizado desde OneDrive hacia la carpeta DATA...")

try:
    response = requests.get(URL_ONEDRIVE, timeout=60)
    if response.status_code == 200:
        with open(SOURCE_FILE, "wb") as f:
            f.write(response.content)
        print("¡Archivo descargado y guardado exitosamente en DATA/Trazabilidad_Food-FB.xlsx!")
    else:
        print(f"Aviso: La petición HTTP retornó código {response.status_code}. Intentando usar archivo local existente...")
except Exception as e:
    print(f"Error de conexión al descargar: {e}. Intentando usar archivo local existente en DATA...")

# ======================================================
# CARGAR DATA FABRIC DESDE LA CARPETA DATA
# ======================================================

if not SOURCE_FILE.exists():
    raise FileNotFoundError(
        f"No se encontró el archivo fuente en: {SOURCE_FILE}. "
        "Verifica que la descarga desde OneDrive se haya completado correctamente."
    )

print("Leyendo Data_Fabric...")
df = pd.read_excel(
    SOURCE_FILE,
    sheet_name="Data_Fabric",
    engine="openpyxl"
)

print(f"Registros cargados: {len(df):,}")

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
    print(f"Filas eliminadas PO Status=Cancelled: {filas_antes - len(df):,}")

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
    print(f"Filas eliminadas SO Is Active=FALSO: {filas_antes - len(df):,}")

print(f"Registros después de filtros iniciales: {len(df):,}")

columnas_requeridas = [
    "SO Item Id", "SO Family Name", "SO Group Name", "SO Item Name",
    "PO Item Id", "PO Family Name", "PO Group Name", "PO Item Name", "PO Packing Unit"
]

faltantes = [c for c in columnas_requeridas if c not in df.columns]
if faltantes:
    raise Exception("Data_Fabric no contiene:\n" + "\n".join(faltantes))

# ======================================================
# ELIMINAR COLUMNAS NO REQUERIDAS Y RENOMBRAR
# ======================================================

columnas_eliminar = [
    "PO Status", "RN Status", "RNO Status",
    "RN NumberString", "RNO NumberString",
    "Sem_Deliv_OC", "Mes_Deliv"
]

df.drop(columns=[c for c in columnas_eliminar if c in df.columns], inplace=True, errors="ignore")

df.rename(
    columns={
        "SO Is Active": "SO Product Active",
        "SOE Is Active": "SOE Product Active",
        "PO Is Valid": "PO Valid",
        "OF Is Valid": "OF Valid",
        "RNO Is Active": "RNO Is Valid",
        "RN Quantity": "RN Received Quantity",
        "RNO Quantity": "RNO Received Quantity"
    },
    inplace=True
)

# ======================================================
# RECONSTRUIR COLUMNAS HISTORICAS
# ======================================================

df["SOE Family Name"] = df["SO Family Name"]
df["SOE Group Name"]  = df["SO Group Name"]
df["SOE Item Id"]     = df["SO Item Id"]
df["SOE Item Name"]   = df["SO Item Name"]

df["RN Item Id"]      = df["PO Item Id"]
df["RN Family Name"]  = df["PO Family Name"]
df["RN Group Name"]   = df["PO Group Name"]
df["RN Item Name"]    = df["PO Item Name"]
df["RN Packing Unit"] = df["PO Packing Unit"]

df["OF Item Id"]      = df["RN Item Id"]
df["OF Family Name"]  = df["RN Family Name"]
df["OF Group Name"]   = df["RN Group Name"]
df["OF Item Name"]    = df["RN Item Name"]

df["RNO Item Id"]      = df["OF Item Id"]
df["RNO Family Name"]  = df["OF Family Name"]
df["RNO Group Name"]   = df["OF Group Name"]
df["RNO Item Name"]    = df["OF Item Name"]

# ======================================================
# COMPLETAR CAMPOS SO Y SOE VACIOS DESDE PO
# ======================================================

columnas_so_po = {
    "SO Suppliers": "PO Suppliers", "SO Item Id": "PO Item Id",
    "SO Family Name": "PO Family Name", "SO Group Name": "PO Group Name",
    "SO Sub Group Name": "PO Group Name", "SO Item Name": "PO Item Name",
    "SO Packing Unit": "PO Packing Unit", "SO Quantity": "PO Quantity",
    "SO Packing Price": "PO Packing Price", "SO Total Price": "PO Total Price",
    "SO Tax Amount": "PO Tax Amount", "SO Total Price Tax": "PO Total Price Tax",
    "SO Product Active": "PO Product Active"
}

for col_so, col_po in columnas_so_po.items():
    if col_so in df.columns and col_po in df.columns:
        df[col_so] = df[col_so].astype("object")
        mask = (df["SO Number"].astype(str).str.strip().ne("")) & (df[col_so].replace("", pd.NA).isna())
        df.loc[mask, col_so] = df.loc[mask, col_po]

columnas_soe_po = {
    "SOE Suppliers": "PO Suppliers", "SOE Family Name": "PO Family Name",
    "SOE Group Name": "PO Group Name", "SOE Item Id": "PO Item Id",
    "SOE Item Name": "PO Item Name", "SOE Packing Unit": "PO Packing Unit",
    "SOE Quantity": "PO Quantity", "SOE Packing Price": "PO Packing Price",
    "SOE Total Price": "PO Total Price", "SOE Tax Amount": "PO Tax Amount",
    "SOE Total Price Tax": "PO Total Price Tax", "SOE Product Active": "PO Product Active"
}

for col_soe, col_po in columnas_soe_po.items():
    if col_soe in df.columns and col_po in df.columns:
        df[col_soe] = df[col_soe].astype("object")
        mask = (df["PO Number"].astype(str).str.strip().ne("")) & (df[col_soe].isna() | df[col_soe].astype(str).str.strip().eq(""))
        df.loc[mask, col_soe] = df.loc[mask, col_po]

# ======================================================
# COLUMNAS FINALES
# ======================================================

COLUMNAS_FINALES = [
    "SO Site", "SO Number", "SO Creation Date", "SO Initial Date", "SO Final Date", "SO Delivery Date", "SO Location", "SO Valid", "SO Validation Date", "SO Suppliers", "SO Item Id", "SO Family Name", "SO Group Name", "SO Sub Group Name", "SO Item Name", "SO Packing Unit", "SO Quantity", "SO Packing Price", "SO Total Price", "SO Tax Amount", "SO Total Price Tax", "SO Product Active",
    "SOE Site", "SOE Number", "SOE Creation Date", "SOE Initial Date", "SOE Final Date", "SOE Delivery Date", "SOE Location", "SOE Valid", "SOE Validation Date", "SOE Suppliers", "SOE Family Name", "SOE Group Name", "SOE Item Id", "SOE Item Name", "SOE Packing Unit", "SOE Quantity", "SOE Packing Price", "SOE Total Price", "SOE Tax Amount", "SOE Total Price Tax", "SOE Product Active",
    "PO Number", "PO Creation Date", "PO Delivery Date", "PO Valid", "PO Validation Date", "PO Suppliers", "PO Item Id", "PO Family Name", "PO Group Name", "PO Item Name", "PO Packing Unit", "PO Quantity", "PO Packing Price", "PO Total Price", "PO Tax Amount", "PO Total Price Tax", "PO Product Active",
    "RN Number", "RN Delivery Order Number", "RN Creation Date", "RN Delivery Date", "RN Is Valid", "RN Validation Date", "RN Item Id", "RN Family Name", "RN Group Name", "RN Item Name", "RN Packing Unit", "RN Received Quantity", "RN Packing Price", "RN Total Price", "RN Tax Amount", "RN Total Price Tax", "RN Product Active",
    "OF Number", "OF Date", "OF Creation Date", "OF Site From", "OF Site To", "OF Valid", "OF Validation Date", "OF Item Id", "OF Family Name", "OF Group Name", "OF Item Name", "OF Quantity", "OF Total Price", "OF Tax Amount", "OF Total Price Tax", "OF Product Active",
    "RNO Number", "RNO Delivery Order Number", "RNO Creation Date", "RNO Delivery Date", "RNO Is Valid", "RNO Validation Date", "RNO Item Id", "RNO Family Name", "RNO Group Name", "RNO Item Name", "RNO Packing Unit", "RNO Received Quantity", "RNO Packing Price", "RNO Total Price", "RNO Tax Amount", "RNO Total Price Tax", "RNO Product Active"
]

def normalizar_site(valor):
    texto = unicodedata.normalize("NFKD", str(valor)).encode("ascii", "ignore").decode()
    return " ".join(texto.upper().split())

def generar_y_formatear_trazabilidad(df_comun, modo, archivo_salida_base, archivo_final, nombre):
    df = df_comun.copy()
    print("\n" + "=" * 60)
    print(f"PROCESANDO {nombre}")
    print("=" * 60)

    sites_validos = ["NEWREST ALMACEN LIMA", "NEWREST ALMACEN AREQUIPA"]

    if modo == "BASE":
        df = df[df["SOE Site"].astype(str).str.upper().isin([s.upper() for s in sites_validos])]
    else:
        sites_excluir_norm = {normalizar_site(x) for x in sites_validos}
        filas_antes = len(df)
        df = df[~df["SOE Site"].map(normalizar_site).isin(sites_excluir_norm)]
        print(f"Filas eliminadas SOE Site = Newrest Almacen Lima / Arequipa: {filas_antes - len(df):,}")

    df = df[pd.to_numeric(df["RN Received Quantity"], errors="coerce").ne(0) | df["RN Received Quantity"].isna()]
    df = df.sort_values(by=["SO Item Name", "SO Number", "OF Quantity"], ascending=[True, True, False])

    columnas_of = [
        "OF Number", "OF Date", "OF Creation Date", "OF Site From", 
        "OF Site To", "OF Valid", "OF Validation Date", "OF Item Id", 
        "OF Family Name", "OF Group Name", "OF Item Name", "OF Quantity", 
        "OF Total Price", "OF Tax Amount", "OF Total Price Tax", "OF Product Active"
    ]
    mask_of_cero = pd.to_numeric(df["OF Quantity"], errors="coerce").fillna(0) == 0
    for col in columnas_of:
        if col in df.columns:
            df[col] = df[col].astype("object")
            df.loc[mask_of_cero, col] = ""

    df = df.fillna("")

    def depurar_duplicados(df, campo_documento, campo_item, campo_qty, campo_total, nombre_dep):
        registros_validos = (df[campo_documento].astype(str).str.strip() != "") & (df[campo_item].astype(str).str.strip() != "")
        duplicados = registros_validos & df.duplicated(subset=[campo_documento, campo_item], keep="first")
        df.loc[duplicados & (df[campo_qty].astype(str).str.strip() != ""), campo_qty] = 0
        df.loc[duplicados & (df[campo_total].astype(str).str.strip() != ""), campo_total] = 0
        return df

    df = depurar_duplicados(df, "SO Number", "SO Item Id", "SO Quantity", "SO Total Price", "SO")
    df = depurar_duplicados(df, "SOE Number", "SOE Item Id", "SOE Quantity", "SOE Total Price", "SOE")
    df = depurar_duplicados(df, "PO Number", "PO Item Id", "PO Quantity", "PO Total Price", "PO")
    df = depurar_duplicados(df, "RN Number", "RN Item Id", "RN Received Quantity", "RN Total Price", "RN")
    df = depurar_duplicados(df, "OF Number", "OF Item Id", "OF Quantity", "OF Total Price", "OF")

    def repartir_rno_por_of(df_sub):
        doc = df_sub["RNO Number"].astype(str).str.strip()
        item = df_sub["RNO Item Id"].astype(str).str.strip()
        validos = (doc != "") & (item != "")
        primera = validos & ~df_sub.duplicated(subset=["RNO Number", "RNO Item Id"], keep="first")
        claves = [df_sub["RNO Number"], df_sub["RNO Item Id"]]
        pares = [("RNO Received Quantity", "OF Quantity"), ("RNO Total Price", "OF Total Price")]
        
        for campo_rno, campo_of in pares:
            rno = pd.to_numeric(df_sub[campo_rno], errors="coerce").fillna(0)
            peso = pd.to_numeric(df_sub[campo_of], errors="coerce").fillna(0).where(validos, 0)
            total_doc = rno.where(validos).groupby(claves).transform("first")
            suma_peso = peso.groupby(claves).transform("sum")
            reparto = total_doc * peso / suma_peso.where(suma_peso > 0)
            nuevo = reparto.where(validos & (suma_peso > 0), rno.where(primera, 0))
            con_valor = validos & (df_sub[campo_rno].astype(str).str.strip() != "")
            df_sub[campo_rno] = df_sub[campo_rno].astype("object")
            df_sub.loc[con_valor, campo_rno] = nuevo[con_valor].values
        return df_sub

    df = repartir_rno_por_of(df)

    so_qty = pd.to_numeric(df["SO Quantity"], errors="coerce").fillna(0)
    soe_qty = pd.to_numeric(df["SOE Quantity"], errors="coerce").fillna(0)
    po_qty = pd.to_numeric(df["PO Quantity"], errors="coerce").fillna(0)
    rn_qty = pd.to_numeric(df["RN Received Quantity"], errors="coerce").fillna(0)
    of_qty = pd.to_numeric(df["OF Quantity"], errors="coerce").fillna(0)
    rno_qty = pd.to_numeric(df["RNO Received Quantity"], errors="coerce").fillna(0)

    filas_sin_movimiento = (so_qty == 0) & (soe_qty == 0) & (po_qty == 0) & (rn_qty == 0) & (of_qty == 0) & (rno_qty == 0)
    df = df.loc[~filas_sin_movimiento].copy()

    mask_almacen_lima = df["PO Suppliers"].astype(str).str.upper().str.contains("ALMACEN LIMA", na=False) & df["OF Number"].astype(str).str.strip().ne("")
    if mask_almacen_lima.sum() > 0:
        origen_qty = pd.to_numeric(df.loc[mask_almacen_lima, "OF Quantity"], errors="coerce")
        origen_total = pd.to_numeric(df.loc[mask_almacen_lima, "OF Total Price"], errors="coerce")
        df.loc[mask_almacen_lima, "RN Received Quantity"] = origen_qty.values
        df.loc[mask_almacen_lima, "RN Total Price"] = origen_total.values

    df = df[COLUMNAS_FINALES]

    # 1. Guardar reporte base intermedio
    df.to_excel(archivo_salida_base, index=False)
    print(f"Reporte base guardado: {archivo_salida_base}")

    # 2. Aplicar plantilla corporativa con tablas dinámicas y formato
    if PLANTILLA_REPORTE.exists():
        print(f"Aplicando plantilla corporativa para {nombre}...")
        wb = load_workbook(PLANTILLA_REPORTE)
        
        if "RptTrazabilidad" in wb.sheetnames:
            ws = wb["RptTrazabilidad"]
            max_row = ws.max_row
            if max_row >= 2:
                for row in ws.iter_rows(min_row=2, max_row=max_row, min_col=1, max_col=ws.max_column):
                    for cell in row:
                        cell.value = None
                        
            for col_idx, col_name in enumerate(df.columns, 1):
                ws.cell(row=1, column=col_idx, value=col_name)
                
            for row_idx, row_data in enumerate(df.values, 2):
                for col_idx, val in enumerate(row_data, 1):
                    ws.cell(row=row_idx, column=col_idx, value=val)
                    
            wb.save(archivo_final)
            print(f"Reporte final formateado en OUTPUT: {archivo_final} ({len(df):,} registros)")
        else:
            print("Advertencia: No se encontró la pestaña 'RptTrazabilidad'. Guardando plano.")
            df.to_excel(archivo_final, index=False)
    else:
        print(f"Aviso: No se encontró la plantilla en {PLANTILLA_REPORTE}. Guardando plano.")
        df.to_excel(archivo_final, index=False)

# ======================================================
# EJECUCIÓN GENERAL
# ======================================================

REPORTES_A_GENERAR = [
    ("BASE", OUTPUT_FILE,    REPORTE_FINAL_BASE, "TRAZABILIDAD_BASE"),
    ("BI",   OUTPUT_FILE_BI, REPORTE_FINAL_BI,   "TRAZABILIDAD BASE BI")
]

for modo, archivo_base, archivo_final, nombre in REPORTES_A_GENERAR:
    generar_y_formatear_trazabilidad(df, modo, archivo_base, archivo_final, nombre)

print("\n¡Proceso completo de descarga, procesamiento e inyección finalizado con éxito!")

# ======================================================
# ENVÍO AUTOMÁTICO POR CORREO (PUENTE HACIA POWER AUTOMATE)
# ======================================================

import os
import smtplib
import zipfile
import tempfile
from pathlib import Path
from email.message import EmailMessage

def enviar_reportes_por_correo():
    remitente = os.environ.get("MAIL_REMITENTE")
    password = os.environ.get("MAIL_PASSWORD")
    destinatario = "almacen.lima5@newrest.eu"

    if not remitente or not password:
        print("Aviso: No se configuraron las credenciales de correo en las variables de entorno. Omitiendo envío.")
        return

    archivos = [
        OUTPUT_DIR / "Resumen_Trazabilidad_Final.xlsx",
        OUTPUT_DIR / "Resumen_Trazabilidad_BI_Final.xlsx",
        OUTPUT_DIR / "TRAZABILIDAD_BASE.xlsx",
        OUTPUT_DIR / "Trazabilidad base BI.xlsx"
    ]

    # Guardar el ZIP en la carpeta temporal del sistema para que Git NO lo detecte ni supere el límite de 100 MB
    temp_dir = tempfile.gettempdir()
    zip_path = Path(temp_dir) / "Reportes_Trazabilidad.zip"
    
    print("Comprimiendo reportes temporalmente en la ruta del sistema...")
    
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for archivo in archivos:
            path_obj = Path(archivo)
            if path_obj.exists():
                zipf.write(path_obj, arcname=path_obj.name)
                print(f"  📦 Agregado al ZIP: {path_obj.name}")
            else:
                print(f"  ⚠️ Aviso: No se encontró el archivo {path_obj.name}")

    # Configurar el correo con el ZIP adjunto
    msg = EmailMessage()
    msg['Subject'] = "Reportes Automáticos de Trazabilidad (ZIP)"
    msg['From'] = remitente
    msg['To'] = destinatario
    msg.set_content("Hola, adjunto el archivo comprimido con los 4 reportes de trazabilidad actualizados automáticamente desde la nube.")

    with open(zip_path, "rb") as f:
        file_data = f.read()
        msg.add_attachment(file_data, maintype="application", subtype="zip", filename="Reportes_Trazabilidad.zip")

    try:
        print("Conectando al servidor SMTP de Gmail...")
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(remitente, password)
            smtp.send_message(msg)
        print("¡Correo con el ZIP de reportes enviado exitosamente!")
    except Exception as e:
        print(f"❌ Error detallado al enviar el correo: {e}")

# Ejecutar la función
enviar_reportes_por_correo()