import json
import os
from pathlib import Path
import tempfile
import urllib.request
import zipfile
import acciones

VERSION_ACTUAL = "0.9.7"
URL_MANIFIESTO = "https://raw.githubusercontent.com/frodencio/nova-voz/main/version.json"  # Ej: "https://raw.githubusercontent.com/TU_USUARIO/nova-releases/main/version.json"
TIMEOUT_SEG = 8


def _parsear_version(v):
    partes = []
    for p in str(v or "0").strip().split("."):
        try:
            partes.append(int("".join(c for c in p if c.isdigit()) or 0))
        except ValueError:
            partes.append(0)
    return tuple(partes)


def consultar_manifiesto():
    if not URL_MANIFIESTO:
        return None
    req = urllib.request.Request(URL_MANIFIESTO, headers={"User-Agent": "NovaUpdater/1.0"})
    with urllib.request.urlopen(req, timeout=TIMEOUT_SEG) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    if not isinstance(data, dict) or "version" not in data:
        return None
    return data


def comprobar_y_avisar(descargar_si_hay=False):
    if not URL_MANIFIESTO:
        acciones.hablar(
            f"Versión actual {VERSION_ACTUAL}. Aún no configuré la dirección de actualizaciones online.",
            esperar=False
        )
        return None

    try:
        manifiesto = consultar_manifiesto()
    except Exception as e:
        print(f"[Actualizador] Error consultando manifiesto: {e}")
        acciones.hablar("No pude consultar actualizaciones en este momento.", esperar=False)
        return None

    if not manifiesto:
        acciones.hablar("No se recibió información válida de actualizaciones.", esperar=False)
        return None

    nueva_ver = str(manifiesto.get("version", "")).strip()
    if _parsear_version(nueva_ver) <= _parsear_version(VERSION_ACTUAL):
        acciones.hablar(f"Nova está actualizado en la versión {VERSION_ACTUAL}.", esperar=False)
        return {"hay_actualizacion": False, "version": VERSION_ACTUAL}

    notas = str(manifiesto.get("notas", "")).strip()
    url_zip = str(manifiesto.get("url_zip", "")).strip()
    mensaje = f"Hay una actualización disponible: versión {nueva_ver}."
    if notas:
        mensaje += f" Novedades: {notas[:180]}."

    if not descargar_si_hay or not url_zip:
        acciones.hablar(f"{mensaje} Puede descargarla cuando lo estime conveniente.", esperar=False)
        return {"hay_actualizacion": True, "version": nueva_ver, "url_zip": url_zip}

    try:
        destino_tmp = Path(tempfile.gettempdir()) / f"nova_update_{nueva_ver}.zip"
        urllib.request.urlretrieve(url_zip, str(destino_tmp))
        carpeta_extraccion = Path(tempfile.gettempdir()) / f"nova_update_{nueva_ver}"
        carpeta_extraccion.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(destino_tmp, "r") as zf:
            zf.extractall(carpeta_extraccion)
        acciones.hablar(
            f"Descargué la versión {nueva_ver} en su carpeta temporal para aplicarla sin tocar su configuración.",
            esperar=False
        )
        return {"hay_actualizacion": True, "version": nueva_ver, "ruta": str(carpeta_extraccion)}
    except Exception as e:
        print(f"[Actualizador] Error descargando paquete: {e}")
        acciones.hablar(f"{mensaje} No pude descargar el paquete automáticamente.", esperar=False)
        return {"hay_actualizacion": True, "version": nueva_ver, "error": str(e)}




<<<<<<< HEAD

=======
>>>>>>> 4b417786785a7b7437459480cda2daf41f6600af
