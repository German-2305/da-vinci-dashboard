import os
from datetime import datetime
import requests

# 1. Enlace fuente de SharePoint / Teams (Trazabilidad_Food-FB.xlsx)
URL_SHAREPOINT = "https://newrestgroup.sharepoint.com/:x:/r/sites/ReporteTrazabilidad/_layouts/15/doc2.aspx?action=download&sourcedoc=%7B592bf05e-4baf-4e73-aabe-a0ae2c6f2751%7D&wdExp=TEAMS-TREATMENT&web=1"

# 2. Carpeta de destino local / en el servidor de ejecución
CARPETA_DESTINO = "DATA_FABRIK_LOCAL"
NOMBRE_ARCHIVO = "Trazabilidad_Food-FB.xlsx"


def copiar_archivo_sharepoint():
  print(
      "Iniciando la descarga del archivo desde SharePoint (Newrest Group)..."
  )

  # Crear la carpeta de trabajo si no existe
  os.makedirs(CARPETA_DESTINO, exist_ok=True)
  ruta_completa = os.path.join(CARPETA_DESTINO, NOMBRE_ARCHIVO)

  headers = {
      "User-Agent": (
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML,"
          " like Gecko) Chrome/120.0.0.0 Safari/537.36"
      )
  }

  try:
    response = requests.get(
        URL_SHAREPOINT, headers=headers, allow_redirects=True, timeout=60
    )
    response.raise_for_status()

    # Validar que no devuelva una página web de inicio de sesión de Microsoft
    content_type = response.headers.get("Content-Type", "").lower()
    if "text/html" in content_type or response.content[:15].lstrip().startswith(
        b"<!DOCTYPE"
    ):
      raise ValueError(
          "SharePoint requirió inicio de sesión. Verifica los permisos de"
          " acceso del archivo."
      )

    # Guardar el archivo en la ruta de trabajo
    with open(ruta_completa, "wb") as f:
      f.write(response.content)

    print(f"¡Éxito! Archivo guardado correctamente en: {ruta_completa}")
    print(f"Fecha y hora de sincronización: {datetime.now()}")

  except Exception as e:
    print(f"❌ Error al descargar el archivo: {e}")


if __name__ == "__main__":
  copiar_archivo_sharepoint()