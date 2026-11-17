import os
from datetime import datetime
import requests

# Lee y limpia el enlace seguro desde los Secrets de GitHub Actions
URL_SHAREPOINT = os.getenv("URL_SHAREPOINT", "").strip()

CARPETA_DESTINO = "DATA_FABRIK_LOCAL"
NOMBRE_ARCHIVO = "Trazabilidad_Food-FB.xlsx"

def copiar_archivo_sharepoint():
    print("Iniciando la descarga del archivo desde SharePoint (Newrest Group)...")
    
    # Validación clara si falta el secret
    if not URL_SHAREPOINT or URL_SHAREPOINT == "***":
        raise ValueError(
            "❌ Error crítico: El secret URL_SHAREPOINT no está configurado o está vacío en GitHub Actions."
        )

    os.makedirs(CARPETA_DESTINO, exist_ok=True)
    ruta_completa = os.path.join(CARPETA_DESTINO, NOMBRE_ARCHIVO)
    
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    }
    
    try:
        response = requests.get(URL_SHAREPOINT, headers=headers, allow_redirects=True, timeout=60)
        response.raise_for_status()
        
        content_type = response.headers.get("Content-Type", "").lower()
        if "text/html" in content_type or response.content[:15].lstrip().startswith(b"<!DOCTYPE"):
            raise ValueError(
                "SharePoint requirió inicio de sesión. Verifica los permisos de acceso del enlace."
            )
            
        with open(ruta_completa, "wb") as f:
            f.write(response.content)
            
        print(f"¡Éxito! Archivo guardado correctamente en: {ruta_completa}")
        print(f"Fecha y hora de sincronización: {datetime.now()}")
        
    except Exception as e:
        print(f"❌ Error al descargar el archivo: {e}")
        raise e

if __name__ == "__main__":
    copiar_archivo_sharepoint()