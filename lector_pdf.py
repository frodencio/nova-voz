import json
import os
from pypdf import PdfReader
import acciones

ARCHIVO_PROGRESO = "progreso_lectura.json"

def cargar_progreso():
    if os.path.exists(ARCHIVO_PROGRESO):
        try:
            with open(ARCHIVO_PROGRESO, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"ultimo_libro": None, "libros": {}}

def guardar_progreso(datos):
    with open(ARCHIVO_PROGRESO, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)

def leer_pagina_actual(ruta_pdf, pagina=0):
    if not os.path.exists(ruta_pdf):
        acciones.hablar("No encontré el archivo del libro. Verifica que no se haya movido de carpeta.")
        return

    try:
        lector = PdfReader(ruta_pdf)
        total = len(lector.pages)

        if pagina < 0:
            pagina = 0
        if pagina >= total:
            acciones.hablar("Ya llegaste al final de este libro.")
            return

        texto = lector.pages[pagina].extract_text() or ""
        texto_limpio = " ".join(texto.split())

        # Guardar avance automáticamente antes de empezar a leer
        datos = cargar_progreso()
        datos["ultimo_libro"] = ruta_pdf
        datos["libros"][ruta_pdf] = pagina
        guardar_progreso(datos)

        nombre_libro = os.path.basename(ruta_pdf).replace(".pdf", "")

        if not texto_limpio:
            acciones.hablar(f"Libro {nombre_libro}, página {pagina + 1} de {total}. Esta página no contiene texto legible, podría ser una portada o imagen.")
            return

        # Anuncia la página y luego lanza la lectura en segundo plano (esperar=False)
        mensaje = f"Leyendo {nombre_libro}, página {pagina + 1} de {total}. {texto_limpio}"
        acciones.hablar(mensaje, esperar=False)

    except Exception:
        acciones.hablar("Ocurrió un problema al intentar abrir ese archivo PDF.")

def abrir_libro(ruta_pdf):
    """Abre un PDF; si ya tenía avance guardado, retoma desde esa página."""
    datos = cargar_progreso()
    pagina_guardada = datos["libros"].get(ruta_pdf, 0)
    leer_pagina_actual(ruta_pdf, pagina_guardada)

def continuar_lectura():
    """Retoma el último libro leído exactamente en la página guardada."""
    datos = cargar_progreso()
    ultimo = datos.get("ultimo_libro")
    if not ultimo:
        acciones.hablar("Todavía no tienes ningún libro en curso. Pídeme leer los archivos de una carpeta y di: leer libro número uno.")
        return
    pagina = datos["libros"].get(ultimo, 0)
    leer_pagina_actual(ultimo, pagina)

def cambiar_pagina(salto):
    """Avanza (+1) o retrocede (-1) de página en el libro actual."""
    acciones.detener_voz()
    datos = cargar_progreso()
    ultimo = datos.get("ultimo_libro")
    if not ultimo:
        acciones.hablar("No hay ningún libro activo en este momento.")
        return
    nueva_pagina = datos["libros"].get(ultimo, 0) + salto
    leer_pagina_actual(ultimo, nueva_pagina)

def ir_a_pagina(numero_pagina):
    """Salta directamente a un número de página específico."""
    acciones.detener_voz()
    datos = cargar_progreso()
    ultimo = datos.get("ultimo_libro")
    if not ultimo:
        acciones.hablar("No hay ningún libro activo.")
        return
    leer_pagina_actual(ultimo, max(0, numero_pagina - 1))