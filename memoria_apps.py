import json
import os
from pathlib import Path

def _ruta_recetas() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    carpeta = Path(base) / "Nova"
    carpeta.mkdir(parents=True, exist_ok=True)
    return carpeta / "recetas_apps.json"

def cargar_recetas() -> dict:
    p = _ruta_recetas()
    if not p.exists():
        return {}
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return {}

def guardar_recetas(data: dict) -> None:
    p = _ruta_recetas()
    p.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")

def obtener_receta(clave_app: str) -> dict | None:
    clave = (clave_app or "").strip().lower()
    return cargar_recetas().get(clave)

def obtener_estrategia_lectura(clave_app: str) -> str | None:
    receta = obtener_receta(clave_app)
    if not receta:
        return None
    return receta.get("estrategia_lectura")

def aprender_receta(clave_app: str, lanzador: str | None = None, estrategia_lectura: str | None = None, notas: str | None = None) -> dict:
    clave = (clave_app or "").strip().lower()
    data = cargar_recetas()
    receta = data.get(clave, {})
    if lanzador:
        receta["lanzador"] = lanzador
    if estrategia_lectura:
        receta["estrategia_lectura"] = estrategia_lectura
    if notas:
        receta["notas"] = notas
    data[clave] = receta
    guardar_recetas(data)
    return receta

def registrar_exito_automatico(clave_app: str, estrategia: str, origen: str = "auto") -> dict:
    clave = (clave_app or "").strip().lower()
    if not clave:
        return {}
    data = cargar_recetas()
    receta = data.get(clave, {})
    receta["estrategia_lectura"] = estrategia
    receta["origen"] = origen
    receta["exitos"] = int(receta.get("exitos", 0)) + 1
    data[clave] = receta
    guardar_recetas(data)
    return receta
