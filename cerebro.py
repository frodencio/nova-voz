import ctypes
from datetime import datetime
import json
import os
import re
import subprocess
import time
import unicodedata
from pathlib import Path
import requests
import acciones
import clima
import gestor_ventanas
import lector_pdf
import navegador_web
import office_control
from portapapeles_citas import EstadoCita

try:
    import adaptador_apps
    ADAPTADOR_APPS_DISPONIBLE = True
except ImportError:
    ADAPTADOR_APPS_DISPONIBLE = False

try:
    import memoria_apps
    MEMORIA_APPS_DISPONIBLE = True
except ImportError:
    MEMORIA_APPS_DISPONIBLE = False

try:
    import actualizador
    ACTUALIZADOR_DISPONIBLE = True
except ImportError:
    ACTUALIZADOR_DISPONIBLE = False

try:
    import win32com.client as win32
    WIN32_DISPONIBLE = True
except ImportError:
    WIN32_DISPONIBLE = False

try:
    from google import genai
    from google.genai import types
    GEMINI_DISPONIBLE = True
except ImportError:
    GEMINI_DISPONIBLE = False

MODELO_GEMINI = "gemini-3.5-flash-lite"
MODELOS_GEMINI_RESPALDO = ("gemini-2.5-flash", "gemini-2.5-flash-lite")
MODELO_OLLAMA = "qwen2.5:3b"
URL_OLLAMA = "http://localhost:11434/api/generate"

_historial_charla = []
_MAX_HISTORIAL = 6
_estado_guardado_pendiente = None
_estado_tabla_paso_a_paso = None
_confirmacion_apagar_pendiente = False
_ultimo_dictado = ""
_dictado_seleccionado = False
_ultimos_documentos_word = []
_estado_cita = EstadoCita()
_ultimas_ventanas = []
_VENTANAS_CACHE = []

PROMPT_SISTEMA = """
Eres el cerebro de 'Nova', un asistente de Windows controlado por voz para un dueno de empresa con discapacidad visual.
Trata al usuario con cortesia, tono formal o semi formal, de forma servicial y sugerente.
Analiza SIEMPRE el contexto actual antes de elegir la accion. Las tablas se crean y trabajan por defecto en EXCEL, salvo que pidan explicitamente "en word".
Si el usuario pide abrir o iniciar Word ("abre word", "abrir word"), usa "abrir_word" y NUNCA "abrir_web".
Si pide hoja en blanco, documento nuevo o nuevo documento en Word, usa "nuevo_documento_word".
Si pide portada, titulo, subtitulo o parrafo en Word, usa "insertar_estructura_word".
Si pide ultimos archivos de word o temporales/recientes de word, usa "listar_recientes_word".
Si pide buscar o revisar actualizaciones, usa "buscar_actualizaciones".
Traduce la instruccion del usuario a UN UNICO objeto JSON valido, sin bloques markdown ni texto extra.

ACCIONES DISPONIBLES Y FORMATO JSON:
- {"accion": "donde_estoy"} -> saber que ventana o carpeta esta activa.
- {"accion": "leer_seleccion"} -> saber que boton o archivo tiene el foco.
- {"accion": "que_hay_pantalla"} -> describir o leer lo que muestra la pantalla actual (incluyendo Word si esta activo).
- {"accion": "abrir_word"} -> abrir la aplicacion de escritorio de Microsoft Word.
- {"accion": "nuevo_documento_word"} -> crear y abrir una hoja en blanco o documento nuevo en Microsoft Word.
- {"accion": "insertar_estructura_word", "tipo": "parrafo", "contenido": "", "subtitulo_extra": ""} -> tipo puede ser "portada", "titulo", "subtitulo" o "parrafo".
- {"accion": "listar_recientes_word"} -> listar los ultimos documentos o archivos recientes de Word.
- {"accion": "abrir_reciente_word", "numero": 1} -> abrir uno de los documentos recientes de Word por su numero (1, 2, 3...).
- {"accion": "leer_documento_word"} -> leer el contenido o resumen del documento activo de Word.
- {"accion": "dictar_texto", "texto": "texto dictado por el usuario"} -> guardar, escribir (si hay Word abierto con documento) y leer el texto dictado.
- {"accion": "seleccionar_dictado"} -> marcar como seleccionado el texto dictado y confirmar o leerlo.
- {"accion": "leer_dictado"} -> leer en voz alta el texto dictado actualmente guardado.
- {"accion": "reformular_dictado", "estilo": "claro y natural"} -> reformular el texto dictado manteniendo exactamente la misma idea o linea.
- {"accion": "buscar_actualizaciones"} -> comprobar si hay actualizaciones online disponibles para Nova.
- {"accion": "listar_carpetas", "en_escritorio": false} -> listar subcarpetas (true si pide del escritorio).
- {"accion": "listar_archivos", "en_escritorio": false} -> listar archivos (true si pide del escritorio).
- {"accion": "listar_todo", "en_escritorio": false} -> listar todo el contenido de la carpeta actual o escritorio.
- {"accion": "siguientes_elementos"} -> leer el siguiente bloque de carpetas o archivos de la lista actual.
- {"accion": "crear_carpeta", "nombre": "texto"} -> crear carpeta nueva.
- {"accion": "abrir_numero", "numero": 1} -> abrir carpeta o archivo de la lista en memoria por su posicion (1, 2, 3...).
- {"accion": "abrir_nombre", "nombre": "texto"} -> abrir carpeta o archivo por su nombre.
- {"accion": "abrir_app", "nombre": "whatsapp"} -> abrir o enfocar una aplicacion externa.
- {"accion": "leer_mensajes_app"} -> intentar leer los mensajes visibles de la aplicacion activa.
- {"accion": "aprender_app", "clave": "whatsapp", "lanzador": "", "estrategia": "", "notas": ""} -> guardar receta de uso para una app.
- {"accion": "ir_escritorio"} -> minimizar todo o ir al escritorio.
- {"accion": "volver_atras"} -> retroceder a la carpeta o pagina anterior.
- {"accion": "subir_nivel"} -> subir a la carpeta padre/superior.
- {"accion": "cerrar_pestana"} -> cerrar solo la pestana actual del navegador o noticia.
- {"accion": "cerrar_ventana"} -> cerrar el programa o ventana completa.
- {"accion": "cambiar_ventana"} -> alternar a otra ventana abierta.
- {"accion": "abrir_libro_numero", "numero": 1} -> empezar a leer un PDF de la lista por su numero.
- {"accion": "continuar_lectura"} -> retomar el libro PDF donde quedo guardado.
- {"accion": "siguiente_pagina"} -> avanzar una pagina del libro PDF.
- {"accion": "pagina_anterior"} -> retroceder una pagina del libro PDF.
- {"accion": "ir_a_pagina", "numero": 5} -> saltar a una pagina especifica del PDF.
- {"accion": "abrir_web", "consulta": "texto"} -> abrir diario o buscar algo en Google (no usar para abrir Word de escritorio).
- {"accion": "leer_noticias"} -> leer la lista de titulares del diario abierto.
- {"accion": "leer_noticia_numero", "numero": 1} -> abrir y leer el cuerpo de una noticia especifica por su numero.
- {"accion": "consultar_clima", "ciudad": "", "dia": "hoy"} -> consultar clima real ("ciudad" vacia si no menciona otra; "dia" puede ser "hoy" o "manana").
- {"accion": "consultar_hora"} -> decir la hora actual del sistema.
- {"accion": "consultar_bateria"} -> informar porcentaje y estado de carga de la bateria del notebook.
- {"accion": "apagar_equipo"} -> solicitar confirmacion o apagar el computador.

- {"accion": "nuevo_excel"} -> abrir o crear un libro nuevo de Excel.
- {"accion": "resumen_excel"} -> entregar resumen con totales, promedios, maximos y minimos de la tabla o planilla abierta.
- {"accion": "crear_grafico_excel", "titulo": ""} -> generar un grafico en Excel a partir de los datos de la tabla activa.
- {"accion": "analizar_graficos_excel"} -> explicar y resumir los graficos de la hoja de Excel.
- {"accion": "crear_columna_porcentajes_excel", "nombre_columna": "Porcentajes", "columna_base": "sueldo"} -> crear columna nueva y calcular el porcentaje de cada fila entre su valor base (ej. sueldo) y el total.
- {"accion": "leer_celda_excel", "referencia": ""} -> leer valor/resultado de una celda o rango.
- {"accion": "mover_celda_excel", "referencia": "", "d_fila": 0, "d_col": 0} -> ir a casilla o moverse filas/columnas.
- {"accion": "escribir_celda_excel", "referencia": "", "valor": "", "fuera_de_tabla": false} -> escribir un dato o valor en una casilla.
- {"accion": "formula_excel", "destino": "C10", "origen": "C2:C9", "operacion": "suma"} -> poner formula en casilla destino desde rango origen.
- {"accion": "operar_rango_relativo_excel", "operacion": "suma", "columna_ref": "ultima columna", "fila_inicio_ref": "primera fila", "fila_fin_ref": "ultima fila", "destino_ref": ""} -> calcular sobre referencias relativas de la tabla.
- {"accion": "correlativo_primera_columna_excel", "cantidad": 0} -> crear correlativo 1, 2, 3... en la primera columna de la tabla.
- {"accion": "iniciar_tabla_paso_a_paso", "titulo": ""} -> iniciar creacion guiada paso a paso de tabla en Excel.
- {"accion": "solicitar_guardar_excel", "carpeta": "", "nombre_archivo": ""} -> iniciar guardado de Excel preguntando carpeta y leyendo subcarpetas disponibles.
- {"accion": "crear_tabla_excel", "filas": 3, "columnas": 3, "encabezados": []} -> crear tabla real con filtros en EXCEL.
- {"accion": "rellenar_tabla_excel", "fila": 1, "columna": "", "valor": "", "fuera_de_tabla": false} -> rellenar casilla de la tabla en EXCEL.
- {"accion": "leer_columnas_tabla_excel"} -> leer solo los encabezados de las columnas de la tabla.
- {"accion": "leer_columnas_filtradas_excel", "columnas": []} -> leer datos de filas filtrando solo columnas indicadas.
- {"accion": "leer_dato_entidad_columna_excel", "entidad": "", "columna": ""} -> leer el valor de una columna especifica para una persona o registro.
- {"accion": "explicar_tabla_excel"} -> leer encabezados y el primer bloque de filas de la tabla en Excel.
- {"accion": "leer_siguientes_filas_excel"} -> leer el siguiente bloque de filas de la tabla en Excel.

- {"accion": "crear_tabla_word", "filas": 3, "columnas": 3, "encabezados": [], "titulo": ""} -> crear tabla en WORD solo si el usuario lo pide explicitamente para Word.
- {"accion": "rellenar_tabla_word", "fila": 1, "columna": "", "valor": ""} -> rellenar casilla de tabla en WORD.
- {"accion": "explicar_tabla_word"} -> explicar tabla en WORD.
- {"accion": "guardar_office"} -> guardar documento activo de Word o Excel.

- {"accion": "modo_offline"} -> cambiar asistente a modo sin internet.
- {"accion": "modo_online"} -> cambiar asistente a modo en linea.
- {"accion": "pausa"} -> callar o pausar lectura.
- {"accion": "responder_voz", "respuesta": "texto claro y natural"} -> para preguntas generales, dudas o conversacion. Escribe en espanol natural para ser escuchado en voz alta, sin vinetas, asteriscos, emojis ni simbolos raros.
"""


class _SYSTEM_POWER_STATUS(ctypes.Structure):
    _fields_ = [
        ("ACLineStatus", ctypes.c_byte),
        ("BatteryFlag", ctypes.c_byte),
        ("BatteryLifePercent", ctypes.c_byte),
        ("SystemStatusFlag", ctypes.c_byte),
        ("BatteryLifeTime", ctypes.c_ulong),
        ("BatteryFullLifeTime", ctypes.c_ulong),
    ]


def limpiar_texto(texto):
    texto = str(texto or "").lower().strip()
    return "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )


def _normalizar_comando_ventanas(texto: str) -> str:
    t = limpiar_texto(texto)
    t = re.sub(r"\bventas\b", "ventanas", t)
    t = re.sub(r"\babirtas\b", "abiertas", t)
    t = re.sub(r"\bexel\b", "excel", t)
    return t


def _limpiar_para_voz(texto):
    limpio = re.sub(r"[*#`_~]+", "", str(texto))
    limpio = re.sub(r"\s+", " ", limpio).strip()
    return limpio


def _registrar_turno(rol, contenido):
    if not contenido:
        return
    _historial_charla.append({"rol": rol, "texto": contenido[:220]})
    if len(_historial_charla) > _MAX_HISTORIAL:
        del _historial_charla[:-_MAX_HISTORIAL]


def obtener_mensaje_hora():
    ahora = datetime.now()
    hora_24 = ahora.hour
    minuto = ahora.minute
    periodo = "de la mañana" if hora_24 < 12 else ("de la tarde" if hora_24 < 20 else "de la noche")
    hora_12 = hora_24 % 12
    if hora_12 == 0:
        hora_12 = 12
    min_txt = "en punto" if minuto == 0 else (f"con {minuto}" if minuto < 10 else str(minuto))
    return f"Son las {hora_12} {min_txt} {periodo}."


def obtener_mensaje_bateria():
    try:
        status = _SYSTEM_POWER_STATUS()
        if not ctypes.windll.kernel32.GetSystemPowerStatus(ctypes.byref(status)):
            return "No pude consultar el estado de la batería en este momento."

        pct = int(status.BatteryLifePercent)
        conectado = (status.ACLineStatus == 1)
        cargando = bool(status.BatteryFlag & 8)

        if pct < 0 or pct > 100:
            if conectado:
                return "El equipo está conectado a la corriente eléctrica."
            return "No se detecta un porcentaje de batería disponible en este equipo."

        if conectado and cargando:
            return f"La batería está cargando y tiene un {pct} por ciento."
        if conectado:
            return f"El equipo está conectado a la corriente con un {pct} por ciento de batería."
        return f"La batería está funcionando con corriente propia y tiene un {pct} por ciento."
    except Exception:
        return "No pude leer el estado de la batería."


def _solicitar_o_ejecutar_apagado():
    global _confirmacion_apagar_pendiente
    _confirmacion_apagar_pendiente = True
    acciones.hablar(
        "¿Confirma que desea apagar el computador? "
        "Diga 'sí, apagar' para proceder o 'cancelar' para mantenerlo encendido.",
        esperar=False
    )


def _manejar_confirmacion_apagado(comando_crudo):
    global _confirmacion_apagar_pendiente
    if not _confirmacion_apagar_pendiente:
        return False

    limpio = limpiar_texto(comando_crudo)
    if any(p in limpio for p in ("cancelar", "no apagar", "mejor no", "quedate", "quédate")):
        _confirmacion_apagar_pendiente = False
        acciones.hablar("Apagado cancelado. El computador continuará encendido.", esperar=False)
        return True

    if any(p in limpio for p in ("si apagar", "sí apagar", "confirmar apagado", "apagalo", "apágalo", "si, apagar", "sí, apagar")) or limpio in ("si", "sí", "confirmo", "dale"):
        _confirmacion_apagar_pendiente = False
        acciones.hablar("Entendido. Apagando el computador en 10 segundos.", esperar=True)
        try:
            subprocess.Popen(["shutdown", "/s", "/t", "10"], shell=False)
        except Exception as e:
            acciones.hablar(f"No fue posible iniciar el apagado del equipo: {e}", esperar=False)
        return True

    acciones.hablar("Por seguridad, diga 'sí, apagar' para confirmar o 'cancelar' para anular.", esperar=False)
    return True


def _obtener_app_word(crear_si_no_existe=True):
    if not WIN32_DISPONIBLE:
        return None
    try:
        app = win32.GetActiveObject("Word.Application")
        app.Visible = True
        return app
    except Exception:
        if not crear_si_no_existe:
            return None
        try:
            app = win32.Dispatch("Word.Application")
            app.Visible = True
            return app
        except Exception as e:
            print(f"Aviso conectando Word COM: {e}")
            return None


def _abrir_aplicacion_word():
    app = _obtener_app_word(crear_si_no_existe=True)
    if app is not None:
        acciones.hablar(
            "Microsoft Word está abierto. Puede pedirme una hoja en blanco, una portada, ver sus archivos recientes o dictar.",
            esperar=False
        )
        return

    rutas_comunes = [
        r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Office16\WINWORD.EXE",
    ]
    for ruta in rutas_comunes:
        if os.path.exists(ruta):
            try:
                subprocess.Popen([ruta], shell=False)
                acciones.hablar("Abriendo Microsoft Word.", esperar=False)
                return
            except Exception as e:
                acciones.hablar(f"No fue posible abrir Word: {e}", esperar=False)
                return

    try:
        os.startfile("winword.exe")
        acciones.hablar("Abriendo Microsoft Word.", esperar=False)
    except Exception as e:
        acciones.hablar(f"No encontré Microsoft Word instalado en este equipo: {e}", esperar=False)


def _nuevo_documento_word():
    app = _obtener_app_word(crear_si_no_existe=True)
    if app is None:
        acciones.hablar("No pude conectar con Microsoft Word para crear una hoja en blanco.", esperar=False)
        return
    try:
        doc = app.Documents.Add()
        app.Visible = True
        try:
            doc.Activate()
        except Exception:
            pass
        acciones.hablar("Listo, abrí una hoja en blanco en Microsoft Word.", esperar=False)
    except Exception as e:
        acciones.hablar(f"No fue posible crear el documento nuevo en Word: {e}", esperar=False)


def _insertar_estructura_word(tipo, contenido="", subtitulo_extra=""):
    app = _obtener_app_word(crear_si_no_existe=True)
    if app is None:
        acciones.hablar("No pude conectar con Microsoft Word.", esperar=False)
        return

    try:
        if app.Documents.Count == 0:
            app.Documents.Add()
        app.Visible = True
        sel = app.Selection
        tipo_limpio = limpiar_texto(tipo)

        if tipo_limpio == "portada":
            titulo = (contenido or "Documento").strip()
            sub = (subtitulo_extra or "").strip()
            sel.Range.Text = f"{titulo}\n"
            try:
                sel.Paragraphs.Last.Style = "Title"
            except Exception:
                pass
            sel.Collapse(0)
            if sub:
                sel.Range.Text = f"{sub}\n\n"
                try:
                    sel.Paragraphs.Last.Style = "Subtitle"
                except Exception:
                    pass
            else:
                sel.Range.Text = "\n"
            sel.Collapse(0)
            acciones.hablar(f"Listo, creé una portada con el título {titulo}.", esperar=False)

        elif tipo_limpio in ("titulo", "titulo 1"):
            txt = (contenido or "").strip()
            if not txt:
                acciones.hablar("¿Qué título desea escribir?", esperar=False)
                return
            sel.Range.Text = f"{txt}\n"
            try:
                sel.Paragraphs.Last.Style = "Heading 1"
            except Exception:
                sel.Font.Bold = True
            sel.Collapse(0)
            acciones.hablar(f"Título agregado: {txt}", esperar=False)

        elif tipo_limpio in ("subtitulo", "titulo 2"):
            txt = (contenido or "").strip()
            if not txt:
                acciones.hablar("¿Qué subtítulo desea escribir?", esperar=False)
                return
            sel.Range.Text = f"{txt}\n"
            try:
                sel.Paragraphs.Last.Style = "Heading 2"
            except Exception:
                sel.Font.Bold = True
            sel.Collapse(0)
            acciones.hablar(f"Subtítulo agregado: {txt}", esperar=False)

        else:
            txt = (contenido or "").strip()
            if not txt:
                acciones.hablar("No escuché el texto del párrafo.", esperar=False)
                return
            segmentos = _segmentar_dictado_con_negrita(txt)
            try:
                sel.Style = "Normal"
            except Exception:
                pass
            _escribir_segmentos_en_word(segmentos, asegurar_doc=True)
            sel.Range.Text = "\n"
            sel.Collapse(0)
            acciones.hablar("Párrafo escrito.", esperar=False)
    except Exception as e:
        acciones.hablar(f"No pude aplicar ese formato en Word: {e}", esperar=False)


def _listar_recientes_word():
    global _ultimos_documentos_word
    encontrados = []

    app = _obtener_app_word(crear_si_no_existe=False)
    if app is not None:
        try:
            recientes = app.RecentFiles
            total = min(int(recientes.Count), 10)
            for i in range(1, total + 1):
                item = recientes.Item(i)
                nombre = str(getattr(item, "Name", "") or "").strip()
                ruta = str(getattr(item, "Path", "") or "").strip()
                ruta_completa = os.path.join(ruta, nombre) if (ruta and nombre) else nombre
                if nombre and ruta_completa not in encontrados:
                    encontrados.append(ruta_completa)
        except Exception as e:
            print(f"Aviso leyendo RecentFiles de Word: {e}")

    if not encontrados:
        candidatas_dirs = [
            os.path.join(os.path.expanduser("~"), "Documents"),
            os.path.join(os.path.expanduser("~"), "Documentos"),
            acciones.ESCRITORIO,
        ]
        archivos_doc = []
        for carpeta in candidatas_dirs:
            if carpeta and os.path.isdir(carpeta):
                try:
                    for raiz, _, files in os.walk(carpeta):
                        for f in files:
                            if f.lower().endswith((".docx", ".doc")) and not f.startswith("~$"):
                                p = os.path.join(raiz, f)
                                archivos_doc.append((os.path.getmtime(p), p))
                        if raiz.count(os.sep) - carpeta.count(os.sep) >= 1:
                            break
                except Exception:
                    pass
        archivos_doc.sort(key=lambda x: x[0], reverse=True)
        encontrados = [p for _, p in archivos_doc[:8]]

    if not encontrados:
        acciones.hablar("No encontré documentos recientes de Word para mostrarle.", esperar=False)
        return

    _ultimos_documentos_word = encontrados
    acciones.ultimos_elementos = encontrados
    listado = ", ".join(f"{i}: {os.path.basename(p)}" for i, p in enumerate(encontrados[:8], 1))
    acciones.hablar(
        f"Estos son sus últimos archivos de Word: {listado}. "
        "Puede decir 'abrir documento reciente' seguido del número para abrir alguno.",
        esperar=False
    )


def _abrir_reciente_word(numero):
    idx = int(numero or 0)
    if not _ultimos_documentos_word or idx < 1 or idx > len(_ultimos_documentos_word):
        acciones.hablar("Primero pídame que lea sus últimos archivos de Word para elegir un número.", esperar=False)
        return

    ruta = _ultimos_documentos_word[idx - 1]
    if not os.path.exists(ruta):
        acciones.hablar(f"No encontré el archivo {os.path.basename(ruta)} en su ubicación habitual.", esperar=False)
        return

    app = _obtener_app_word(crear_si_no_existe=True)
    if app is not None:
        try:
            app.Documents.Open(ruta)
            app.Visible = True
            acciones.hablar(f"Abriendo {os.path.basename(ruta)} en Word.", esperar=False)
            return
        except Exception as e:
            print(f"Aviso abriendo reciente vía COM: {e}")

    acciones.abrir_ruta(ruta)


def _leer_documento_word_o_pantalla(forzar_lectura=False):
    app = _obtener_app_word(crear_si_no_existe=False)
    if app is None:
        return False

    try:
        if app.Documents.Count == 0:
            acciones.hablar(
                "Está en la pantalla de inicio de Microsoft Word y no hay un documento abierto todavía. "
                "Puede pedirme que abra una hoja en blanco o que le lea sus archivos recientes.",
                esperar=False
            )
            return True

        doc = app.ActiveDocument
        nombre = getattr(doc, "Name", "documento")
        texto_completo = str(getattr(getattr(doc, "Content", None), "Text", "") or "").strip()
        texto_limpio = re.sub(r"[\r\x07]+", " ", texto_completo)
        texto_limpio = re.sub(r"\s+", " ", texto_limpio).strip()

        if not texto_limpio:
            acciones.hablar(
                f"Tiene abierto el documento {nombre} en Word y actualmente está en blanco.",
                esperar=False
            )
            return True

        extracto = texto_limpio[:600]
        sufijo = " Continúa más adelante." if len(texto_limpio) > 600 else ""
        prefijo = f"En el documento {nombre} dice: " if forzar_lectura else f"En pantalla tiene abierto {nombre} con este contenido: "
        acciones.hablar(f"{prefijo}{extracto}{sufijo}", esperar=False)
        return True
    except Exception as e:
        print(f"Aviso leyendo documento de Word: {e}")
        return False


def _segmentar_dictado_con_negrita(texto):
    crudo = re.sub(r"\s+", " ", str(texto or "")).strip()
    if not crudo:
        return []

    patron_bloque = re.compile(
        r"(?:destacar\s+)?(?:en\s+)?negrita\s+(.+?)\s+fin\s+(?:de\s+)?negrita\s*(.*)",
        flags=re.IGNORECASE
    )
    m_bloque = patron_bloque.search(crudo)
    if m_bloque:
        antes = crudo[:m_bloque.start()].strip()
        en_neg = m_bloque.group(1).strip()
        despues = m_bloque.group(2).strip()
        partes = []
        if antes:
            partes.append((antes, False))
        if en_neg:
            partes.append((en_neg, True))
        if despues:
            partes.extend(_segmentar_dictado_con_negrita(despues))
        return partes

    patron_sigo = re.compile(
        r"(?:destacar\s+)?(?:en\s+)?negrita\s+(.+?)\s+(?:y\s+)?(?:sigo|contin[uú]o)\s+(?:dictando|escribiendo)\s*(.*)",
        flags=re.IGNORECASE
    )
    m_sigo = patron_sigo.search(crudo)
    if m_sigo:
        antes = crudo[:m_sigo.start()].strip()
        en_neg = m_sigo.group(1).strip()
        despues = m_sigo.group(2).strip()
        partes = []
        if antes:
            partes.append((antes, False))
        if en_neg:
            partes.append((en_neg, True))
        if despues:
            partes.extend(_segmentar_dictado_con_negrita(despues))
        return partes

    m_final = re.search(r"^(.*?)\s*(?:destacar\s+)?(?:en\s+)?negrita\s+([^\s]+)$", crudo, flags=re.IGNORECASE)
    if m_final:
        antes = m_final.group(1).strip()
        palabra = m_final.group(2).strip()
        partes = []
        if antes:
            partes.append((antes, False))
        partes.append((palabra, True))
        return partes

    return [(crudo, False)]


def _escribir_segmentos_en_word(segmentos, asegurar_doc=False):
    app = _obtener_app_word(crear_si_no_existe=asegurar_doc)
    if app is None:
        return False
    try:
        if app.Documents.Count == 0:
            if not asegurar_doc:
                return False
            app.Documents.Add()
        app.Visible = True
        sel = app.Selection
        for idx, (texto_seg, es_neg) in enumerate(segmentos):
            sep = " " if idx > 0 else ""
            sel.Font.Bold = bool(es_neg)
            sel.Range.Text = f"{sep}{texto_seg}"
            sel.Collapse(0)
        sel.Font.Bold = False
        return True
    except Exception as e:
        print(f"Aviso escribiendo segmentos en Word: {e}")
        return False


def _guardar_dictado(texto, leer_ahora=True):
    global _ultimo_dictado, _dictado_seleccionado
    limpio = re.sub(r"\s+", " ", str(texto or "")).strip()
    if not limpio:
        acciones.hablar("No alcancé a captar el texto para dictar. Inténtelo de nuevo.", esperar=False)
        return
    segmentos = _segmentar_dictado_con_negrita(limpio)
    texto_plano = " ".join(seg for seg, _ in segmentos).strip() or limpio
    _ultimo_dictado = texto_plano
    _dictado_seleccionado = False
    escrito = _escribir_segmentos_en_word(segmentos, asegurar_doc=False)
    if leer_ahora:
        acciones.detener_voz()
        sufijo = " y lo escribí en Word." if escrito else "."
        acciones.hablar(f"Texto dictado: {texto_plano}{sufijo}", esperar=False)


def _seleccionar_dictado():
    global _dictado_seleccionado
    if not _ultimo_dictado:
        acciones.hablar("No hay ningún texto dictado todavía para seleccionar.", esperar=False)
        return
    _dictado_seleccionado = True
    acciones.detener_voz()
    acciones.hablar(f"Texto seleccionado: {_ultimo_dictado}", esperar=False)


def _leer_dictado():
    if not _ultimo_dictado:
        acciones.hablar("Aún no ha dictado ningún texto.", esperar=False)
        return
    acciones.detener_voz()
    acciones.hablar(_ultimo_dictado, esperar=False)


def obtener_gemini_api_key():
    clave_env = os.environ.get("GEMINI_API_KEY", "").strip()
    if clave_env:
        return clave_env

    base_local = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    carpeta_nova = Path(base_local) / "Nova"
    ruta_config = carpeta_nova / "config.json"

    try:
        carpeta_nova.mkdir(parents=True, exist_ok=True)
        if not ruta_config.exists():
            plantilla = {"gemini_api_key": ""}
            ruta_config.write_text(json.dumps(plantilla, indent=2, ensure_ascii=False), encoding="utf-8")
            return ""

        datos = json.loads(ruta_config.read_text(encoding="utf-8"))
        clave_json = str(datos.get("gemini_api_key", "")).strip()
        if clave_json and clave_json != "PEGA_AQUI_TU_CLAVE":
            return clave_json
    except (OSError, json.JSONDecodeError):
        return ""

    return ""


def _reformular_dictado(estilo="claro y natural"):
    global _ultimo_dictado, _dictado_seleccionado
    if not _ultimo_dictado:
        acciones.hablar("Primero dícteme un texto para poder reformularlo manteniendo la idea.", esperar=False)
        return

    estilo_limpio = str(estilo or "claro y natural").strip()
    instruccion = (
        f"Reformula el siguiente texto en español con un estilo {estilo_limpio}, "
        "manteniendo exactamente la misma idea, intención y datos sin agregar información nueva "
        "ni cambiar el sentido. Responde solo con el texto reformulado, listo para leer en voz alta:\n\n"
        f"\"{_ultimo_dictado}\""
    )

    api_key = obtener_gemini_api_key()
    nueva_version = None
    if GEMINI_DISPONIBLE and api_key:
        try:
            cliente = genai.Client(api_key=api_key)
            resp = cliente.models.generate_content(
                model=MODELO_GEMINI,
                contents=instruccion,
                config=types.GenerateContentConfig(temperature=0.4),
            )
            candidato = _limpiar_para_voz(resp.text or "")
            if candidato:
                nueva_version = candidato
        except Exception as e:
            print(f"Aviso reformulando con Gemini: {e}")

    if not nueva_version:
        nueva_version = _ultimo_dictado

    _ultimo_dictado = nueva_version
    _dictado_seleccionado = True
    acciones.detener_voz()
    acciones.hablar(f"Reformulado manteniendo la idea: {nueva_version}", esperar=False)


def _buscar_actualizaciones_online():
    if not ACTUALIZADOR_DISPONIBLE:
        acciones.hablar("El módulo de actualizaciones online aún no está instalado en esta versión.", esperar=False)
        return
    actualizador.comprobar_y_avisar()


def _obtener_lista_ventanas_segura():
    if hasattr(gestor_ventanas, "listar_ventanas"):
        return gestor_ventanas.listar_ventanas()
    if hasattr(gestor_ventanas, "listar_ventanas_abiertas"):
        return gestor_ventanas.listar_ventanas_abiertas()
    return []


def _enfocar_ventana_segura(v, objetivo=""):
    hwnd = v.get("hwnd") if isinstance(v, dict) else getattr(v, "hwnd", None)
    if hwnd is not None and hasattr(gestor_ventanas, "enfocar_ventana"):
        try:
            gestor_ventanas.enfocar_ventana(hwnd)
            return True
        except TypeError:
            pass
    if objetivo and hasattr(gestor_ventanas, "enfocar_ventana"):
        try:
            gestor_ventanas.enfocar_ventana(objetivo)
            return True
        except Exception:
            pass
    return False


def _abrir_o_enfocar_app_adaptativo(nombre_app: str):
    objetivo = (nombre_app or "").strip()
    if not objetivo:
        acciones.hablar("No indiqué qué aplicación abrir.", esperar=False)
        return

    receta = memoria_apps.obtener_receta(objetivo) if MEMORIA_APPS_DISPONIBLE else None
    if receta and receta.get("lanzador"):
        lanzador = receta["lanzador"]
        try:
            if ":" in lanzador and not os.path.exists(lanzador):
                os.startfile(lanzador)
            else:
                subprocess.Popen(["cmd", "/c", "start", "", lanzador], shell=False)
            acciones.hablar(f"Abriendo {objetivo} según su receta guardada.", esperar=False)
            return
        except Exception as e:
            print(f"[Receta app] Error usando lanzador {lanzador}: {e}")

    if ADAPTADOR_APPS_DISPONIBLE and hasattr(adaptador_apps, "abrir_o_enfocar_app"):
        ok, msg = adaptador_apps.abrir_o_enfocar_app(objetivo)
        acciones.hablar(msg, esperar=False)
        return

    ventanas = _obtener_lista_ventanas_segura()
    obj_norm = limpiar_texto(objetivo)
    for v in ventanas:
        titulo = limpiar_texto(v.get("titulo", "") if isinstance(v, dict) else str(v))
        proc = limpiar_texto(v.get("proceso", "") if isinstance(v, dict) else "")
        if obj_norm in titulo or obj_norm in proc:
            if _enfocar_ventana_segura(v, objetivo):
                acciones.hablar(f"Cambiando a {v.get('titulo', objetivo)}.", esperar=False)
                return

    acciones.hablar(f"No pude abrir {objetivo} en este momento.", esperar=False)


def _leer_mensajes_app_adaptativo():
    texto_uia = ""
    if ADAPTADOR_APPS_DISPONIBLE and hasattr(adaptador_apps, "leer_mensajes_ventana_activa"):
        texto_uia = adaptador_apps.leer_mensajes_ventana_activa()

    if texto_uia:
        acciones.hablar(f"Esto es lo que veo en la ventana activa: {texto_uia}", esperar=False)
        return

    acciones.hablar(
        "No logré leer los mensajes directamente desde la accesibilidad de esta aplicación. "
        "Si desea, puede indicarme cómo leerla para guardar una receta.",
        esperar=False
    )


def _aprender_app_por_voz(clave="", lanzador="", estrategia="", notas=""):
    if not MEMORIA_APPS_DISPONIBLE:
        acciones.hablar("El módulo de memoria de aplicaciones no está disponible.", esperar=False)
        return
    clave_limpia = limpiar_texto(clave) or "app_general"
    receta = memoria_apps.aprender_receta(
        clave_limpia,
        lanzador=lanzador or None,
        estrategia_lectura=estrategia or None,
        notas=notas or None,
    )
    acciones.hablar(f"Listo, guardé la receta para {clave_limpia}.", esperar=False)


def _iniciar_flujo_tabla_paso_a_paso(titulo=""):
    global _estado_tabla_paso_a_paso
    titulo_limpio = str(titulo or "").strip()
    if titulo_limpio:
        office_control.iniciar_tabla_excel_paso_a_paso(titulo_encabezado=titulo_limpio)
        _estado_tabla_paso_a_paso = {"paso": "pedir_primera_columna"}
        return

    _estado_tabla_paso_a_paso = {"paso": "pedir_encabezado"}
    acciones.hablar(
        "Con gusto creamos la tabla paso a paso en Excel. "
        "Primero, ¿qué encabezado o título le gustaría poner? "
        "Si prefiere omitirlo, dígame 'sin encabezado'."
    )


def _manejar_tabla_paso_a_paso(comando_crudo):
    global _estado_tabla_paso_a_paso
    estado = _estado_tabla_paso_a_paso
    if not estado:
        return False

    limpio = limpiar_texto(comando_crudo)
    paso = estado.get("paso")

    if any(p in limpio for p in ("cancelar tabla", "olvida la tabla", "abortar tabla")):
        _estado_tabla_paso_a_paso = None
        acciones.hablar("De acuerdo, cancelé la creación de la tabla.")
        return True

    if paso == "pedir_encabezado":
        if any(p in limpio for p in ("sin encabezado", "ninguno", "no tiene", "saltar", "pasar", "sin titulo")):
            office_control.iniciar_tabla_excel_paso_a_paso(titulo_encabezado=None)
        else:
            texto_enc = re.sub(r"^(?:el encabezado sera|encabezado|sera|se llama|llamarlo)\s+", "", comando_crudo.strip(), flags=re.IGNORECASE).strip()
            office_control.iniciar_tabla_excel_paso_a_paso(titulo_encabezado=texto_enc or comando_crudo.strip())
        _estado_tabla_paso_a_paso = {"paso": "pedir_primera_columna"}
        return True

    if paso == "pedir_primera_columna":
        if any(p in limpio for p in ("no quiero", "ya no", "terminar", "listo", "nada mas", "nada más")):
            _estado_tabla_paso_a_paso = None
            office_control.finalizar_columnas_tabla_excel()
            return True

        nombre_col = re.sub(
            r"^(?:la primera columna sera|primera columna|se llama|llamada|poner|nombre)\s+",
            "",
            comando_crudo.strip(),
            flags=re.IGNORECASE
        ).strip()
        office_control.agregar_columna_tabla_excel(nombre_col or comando_crudo.strip(), es_primera=True)
        _estado_tabla_paso_a_paso = {"paso": "pedir_otra_o_nombre_columna"}
        return True

    if paso == "pedir_otra_o_nombre_columna":
        cierre_palabras = ("no", "no quiero", "ya no", "no mas", "no más", "listo", "terminamos", "basta", "eso es todo", "nada mas", "nada más")
        if limpio in cierre_palabras or any(limpio.startswith(p + " ") for p in ("no quiero", "ya no", "no mas", "no más", "terminamos", "eso es todo")):
            _estado_tabla_paso_a_paso = None
            office_control.finalizar_columnas_tabla_excel()
            return True

        afirmativas_solas = ("si", "sí", "claro", "dale", "agrega otra", "agregar otra", "otra columna", "si quiero", "sí quiero")
        if limpio in afirmativas_solas:
            acciones.hablar("Perfecto, ¿cuál será el nombre de la siguiente columna?")
            return True

        nombre_col = re.sub(
            r"^(?:si,?\s*)?(?:la siguiente columna sera|siguiente columna|otra columna|columna|se llama|llamada|poner|nombre)\s+",
            "",
            comando_crudo.strip(),
            flags=re.IGNORECASE
        ).strip()
        office_control.agregar_columna_tabla_excel(nombre_col or comando_crudo.strip(), es_primera=False)
        return True

    return False


def _resolver_carpeta_destino(nombre_carpeta=None):
    base_doc = os.path.join(os.path.expanduser("~"), "Documents")
    if not os.path.isdir(base_doc):
        base_doc = os.path.join(os.path.expanduser("~"), "Documentos")

    if not nombre_carpeta or not str(nombre_carpeta).strip():
        return acciones.ESCRITORIO, base_doc

    limpio = limpiar_texto(nombre_carpeta)
    if "escritorio" in limpio:
        return acciones.ESCRITORIO, base_doc
    if "documento" in limpio:
        return (base_doc if os.path.isdir(base_doc) else acciones.ESCRITORIO), base_doc

    if os.path.isdir(nombre_carpeta):
        return nombre_carpeta, base_doc

    for raiz in (acciones.ESCRITORIO, base_doc, os.path.expanduser("~")):
        if raiz and os.path.isdir(raiz):
            candidata = os.path.join(raiz, str(nombre_carpeta).strip())
            if os.path.isdir(candidata):
                return candidata, base_doc
            try:
                for sub in os.listdir(raiz):
                    p = os.path.join(raiz, sub)
                    if os.path.isdir(p) and limpiar_texto(sub) == limpio:
                        return p, base_doc
            except Exception:
                pass

    return None, base_doc


def _listar_subcarpetas_en(ruta):
    if not ruta or not os.path.isdir(ruta):
        return []
    try:
        return sorted(
            [os.path.join(ruta, d) for d in os.listdir(ruta)
             if not d.startswith(".") and os.path.isdir(os.path.join(ruta, d))],
            key=lambda p: os.path.basename(p).lower()
        )
    except Exception:
        return []


def _iniciar_flujo_guardar_excel(carpeta_solicitada="", nombre_archivo=""):
    global _estado_guardado_pendiente

    if carpeta_solicitada and str(carpeta_solicitada).strip():
        ruta_elegida, _ = _resolver_carpeta_destino(carpeta_solicitada)
        if not ruta_elegida:
            acciones.hablar(
                f"No encontré una carpeta llamada {carpeta_solicitada}. "
                "¿Le gustaría guardarlo en el Escritorio, en Documentos o indicarme otra carpeta?"
            )
            _estado_guardado_pendiente = {
                "paso": "elegir_carpeta_raiz",
                "nombre_archivo": nombre_archivo,
            }
            return None

        subs = _listar_subcarpetas_en(ruta_elegida)
        acciones.ultimos_elementos = subs
        nombre_lugar = os.path.basename(ruta_elegida.rstrip("\\/")) or ruta_elegida

        if subs:
            listado = ", ".join(f"{i}: {os.path.basename(p)}" for i, p in enumerate(subs[:10], 1))
            extra = f" (hay {len(subs)} en total)" if len(subs) > 10 else ""
            acciones.hablar(
                f"En {nombre_lugar} tiene estas subcarpetas{extra}: {listado}. "
                "¿Le gustaría guardarlo ahí mismo o en alguna de esas subcarpetas?"
            )
            _estado_guardado_pendiente = {
                "paso": "elegir_subcarpeta",
                "carpeta_actual": ruta_elegida,
                "subcarpetas": subs,
                "nombre_archivo": nombre_archivo,
            }
            return None

        ruta_guardada = office_control.guardar_excel_en_carpeta(ruta_elegida, nombre_archivo=nombre_archivo)
        _estado_guardado_pendiente = None
        return ruta_guardada

    _estado_guardado_pendiente = {
        "paso": "elegir_carpeta_raiz",
        "nombre_archivo": nombre_archivo,
    }
    acciones.hablar(
        "¿En qué carpeta desea guardar la planilla de Excel? "
        "Puede indicarme el Escritorio, Documentos o el nombre de la carpeta que prefiera."
    )
    return None


def _manejar_respuesta_guardado_pendiente(comando_crudo):
    global _estado_guardado_pendiente
    estado = _estado_guardado_pendiente
    if not estado:
        return False

    limpio = limpiar_texto(comando_crudo)
    paso = estado.get("paso")
    nombre_arch = estado.get("nombre_archivo", "")

    if any(p in limpio for p in ("cancelar", "no guardar", "olvida lo de guardar", "mejor no")):
        _estado_guardado_pendiente = None
        acciones.hablar("De acuerdo, cancelé el guardado pendiente.")
        return True

    if paso == "elegir_carpeta_raiz":
        _iniciar_flujo_guardar_excel(
            carpeta_solicitada=comando_crudo,
            nombre_archivo=nombre_arch,
        )
        return True

    if paso == "elegir_subcarpeta":
        carpeta_actual = estado.get("carpeta_actual")
        subs = estado.get("subcarpetas") or []

        if any(p in limpio for p in ("ahi mismo", "aqui mismo", "en esa carpeta", "en esta carpeta", "directamente", "ninguna")):
            office_control.guardar_excel_en_carpeta(carpeta_actual, nombre_archivo=nombre_arch)
            _estado_guardado_pendiente = None
            return True

        idx = extraer_indice(limpio)
        elegida = None
        if idx is not None and 1 <= idx <= len(subs):
            elegida = subs[idx - 1]
        else:
            for s in subs:
                if limpiar_texto(os.path.basename(s)) in limpio:
                    elegida = s
                    break

        if elegida:
            subs_hijas = _listar_subcarpetas_en(elegida)
            if subs_hijas:
                acciones.ultimos_elementos = subs_hijas
                listado = ", ".join(f"{i}: {os.path.basename(p)}" for i, p in enumerate(subs_hijas[:10], 1))
                acciones.hablar(
                    f"Dentro de {os.path.basename(elegida)} dispone de: {listado}. "
                    "¿Desea guardarlo ahí mismo o en cuál de esas?"
                )
                estado["carpeta_actual"] = elegida
                estado["subcarpetas"] = subs_hijas
                return True

            office_control.guardar_excel_en_carpeta(elegida, nombre_archivo=nombre_arch)
            _estado_guardado_pendiente = None
            return True

        acciones.hablar(
            "No reconocí esa opción. Puede decir 'ahí mismo', el número de la subcarpeta o el nombre de otra carpeta."
        )
        return True

    return False


def obtener_contexto_actual():
    ruta = acciones.obtener_ruta_carpeta_activa() or "Fuera del explorador"
    en_nav = acciones.navegador_en_primer_plano()
    estado_office = office_control.obtener_estado_office()
    archivos_mem = [f"{i}: {os.path.basename(p)}" for i, p in enumerate(acciones.ultimos_elementos, 1)]
    recientes_word_mem = [f"{i}: {os.path.basename(p)}" for i, p in enumerate(_ultimos_documentos_word, 1)]
    noticias_mem = [f"{i}: {n[0][:50]}" for i, n in enumerate(navegador_web.ultimas_noticias_lista, 1)]
    charla_reciente = " | ".join(f"{t['rol']}: {t['texto']}" for t in _historial_charla[-4:]) or "ninguna"
    pendiente_txt = _estado_guardado_pendiente.get("paso") if _estado_guardado_pendiente else "ninguno"
    tabla_paso_txt = _estado_tabla_paso_a_paso.get("paso") if _estado_tabla_paso_a_paso else "ninguno"
    dictado_txt = _ultimo_dictado[:120] if _ultimo_dictado else "ninguno"

    return (
        f"Office: {estado_office} | Carpeta activa: {ruta} | Navegador al frente: {en_nav} | "
        f"Guardado pendiente: {pendiente_txt} | Tabla paso a paso: {tabla_paso_txt} | "
        f"Dictado actual: {dictado_txt} (seleccionado={_dictado_seleccionado}) | "
        f"Recientes Word: {recientes_word_mem or 'ninguno'} | "
        f"Lista archivos numerados: {archivos_mem or 'vacia'} | "
        f"Lista noticias numeradas: {noticias_mem or 'vacia'} | "
        f"Conversacion reciente: {charla_reciente}"
    )


def consultar_gemini(comando):
    api_key = obtener_gemini_api_key()
    if not GEMINI_DISPONIBLE or not api_key:
        return None

    try:
        cliente = genai.Client(api_key=api_key)
        prompt_usuario = f"Contexto actual:\n{obtener_contexto_actual()}\n\nOrden del usuario: \"{comando}\""
        modelos = [MODELO_GEMINI] + [m for m in MODELOS_GEMINI_RESPALDO if m != MODELO_GEMINI]

        for nombre_modelo in modelos:
            for intento in range(2):
                try:
                    respuesta = cliente.models.generate_content(
                        model=nombre_modelo,
                        contents=prompt_usuario,
                        config=types.GenerateContentConfig(
                            system_instruction=PROMPT_SISTEMA,
                            response_mime_type="application/json",
                            temperature=0.35,
                        ),
                    )
                    return json.loads(respuesta.text)
                except Exception as e:
                    msg = str(e)
                    print(f"Aviso Gemini ({nombre_modelo}, intento {intento + 1}): {msg}")
                    es_saturacion = ("503" in msg) or ("UNAVAILABLE" in msg)
                    if es_saturacion and intento == 0:
                        time.sleep(1.2)
                        continue
                    break
        return None
    except Exception as e:
        print(f"Aviso Gemini: {e}")
        return None


def consultar_ollama(comando):
    prompt_completo = (
        f"{PROMPT_SISTEMA}\n\n"
        f"Contexto actual:\n{obtener_contexto_actual()}\n"
        f"Orden del usuario: \"{comando}\"\nJSON:"
    )
    try:
        resp = requests.post(
            URL_OLLAMA,
            json={
                "model": MODELO_OLLAMA,
                "prompt": prompt_completo,
                "format": "json",
                "stream": False,
                "options": {"temperature": 0.35}
            },
            timeout=10
        )
        resp.raise_for_status()
        texto_json = resp.json().get("response", "")
        return json.loads(texto_json)
    except Exception as e:
        print(f"Aviso Ollama local (usando respaldo por reglas): {e}")
        return None


def _responder_conversacion_fallback(comando_crudo):
    texto = comando_crudo.strip()
    if not texto:
        acciones.hablar("No alcancé a escucharle con claridad. ¿Me repite por favor?")
        return
    acciones.hablar(
        "En este momento no logré conectar con el modelo de inteligencia para una respuesta conversacional, "
        "pero estoy a su disposición para carpetas, PDFs, noticias, clima, hora, batería, Excel y Word. "
        "¿Desea que le lea las noticias o revisar alguna planilla?",
        esperar=False
    )


def ejecutar_json_ia(datos, comando_crudo=""):
    accion = datos.get("accion", "")
    ruta_actual = acciones.obtener_ruta_carpeta_activa()

    if accion == "pausa":
        acciones.detener_voz()
        acciones.hablar("Lectura en pausa.")
    elif accion == "modo_offline":
        return "offline"
    elif accion == "modo_online":
        return "online"
    elif accion == "salir_programa":
        acciones.detener_voz()
        acciones.hablar("Cerrando el programa Nova. Hasta luego.", esperar=True)
        return "salir"

    elif accion == "buscar_actualizaciones":
        _buscar_actualizaciones_online()

    elif accion == "abrir_app":
        _abrir_o_enfocar_app_adaptativo(str(datos.get("nombre", "")).strip())
    elif accion == "leer_mensajes_app":
        _leer_mensajes_app_adaptativo()
    elif accion == "aprender_app":
        _aprender_app_por_voz(
            clave=str(datos.get("clave", "")).strip(),
            lanzador=str(datos.get("lanzador", "")).strip(),
            estrategia=str(datos.get("estrategia", "")).strip(),
            notas=str(datos.get("notas", "")).strip(),
        )

    elif accion == "abrir_word":
        _abrir_aplicacion_word()
    elif accion == "nuevo_documento_word":
        _nuevo_documento_word()
    elif accion == "insertar_estructura_word":
        _insertar_estructura_word(
            tipo=datos.get("tipo", "parrafo"),
            contenido=datos.get("contenido", ""),
            subtitulo_extra=datos.get("subtitulo_extra", "")
        )
    elif accion == "listar_recientes_word":
        _listar_recientes_word()
    elif accion == "abrir_reciente_word":
        _abrir_reciente_word(datos.get("numero", 0))
    elif accion == "leer_documento_word":
        if not _leer_documento_word_o_pantalla(forzar_lectura=True):
            acciones.hablar("No hay un documento abierto en Microsoft Word para leer.", esperar=False)

    elif accion == "dictar_texto":
        texto_dict = str(datos.get("texto", "")).strip() or comando_crudo.strip()
        _guardar_dictado(texto_dict, leer_ahora=True)
        _registrar_turno("usuario", comando_crudo)
        _registrar_turno("nova", _ultimo_dictado)

    elif accion == "seleccionar_dictado":
        _seleccionar_dictado()

    elif accion == "leer_dictado":
        _leer_dictado()

    elif accion == "reformular_dictado":
        estilo = str(datos.get("estilo", "claro y natural")).strip() or "claro y natural"
        _reformular_dictado(estilo=estilo)
        _registrar_turno("usuario", comando_crudo)
        _registrar_turno("nova", _ultimo_dictado)

    elif accion == "consultar_hora":
        mensaje = obtener_mensaje_hora()
        acciones.detener_voz()
        acciones.hablar(mensaje, esperar=False)
        _registrar_turno("usuario", comando_crudo)
        _registrar_turno("nova", mensaje)

    elif accion == "consultar_bateria":
        mensaje = obtener_mensaje_bateria()
        acciones.detener_voz()
        acciones.hablar(mensaje, esperar=False)
        _registrar_turno("usuario", comando_crudo)
        _registrar_turno("nova", mensaje)

    elif accion == "apagar_equipo":
        _solicitar_o_ejecutar_apagado()

    elif accion == "donde_estoy":
        acciones.leer_ventana_activa()
    elif accion == "leer_seleccion":
        if _dictado_seleccionado and _ultimo_dictado:
            acciones.hablar(_ultimo_dictado, esperar=False)
        else:
            acciones.hablar(acciones.describir_elemento_enfocado())
    elif accion == "que_hay_pantalla":
        if _leer_documento_word_o_pantalla(forzar_lectura=False):
            pass
        elif acciones.navegador_en_primer_plano():
            navegador_web.describir_pantalla_web()
        elif ruta_actual:
            acciones.listar_contenido(ruta_actual)
        else:
            acciones.leer_ventana_activa()

    elif accion in ("listar_carpetas", "listar_archivos", "listar_todo"):
        en_esc = bool(datos.get("en_escritorio", False))
        destino = acciones.ESCRITORIO if en_esc else (ruta_actual or acciones.ESCRITORIO)
        acciones.listar_contenido(
            destino,
            solo_carpetas=(accion == "listar_carpetas"),
            solo_archivos=(accion == "listar_archivos")
        )

    elif accion == "siguientes_elementos":
        acciones.leer_siguientes_elementos()

    elif accion == "crear_carpeta":
        nombre = str(datos.get("nombre", "")).strip()
        if nombre:
            acciones.crear_carpeta(nombre, ruta_actual)
        else:
            acciones.hablar("¿Qué nombre desea asignarle a la carpeta?")

    elif accion == "abrir_numero":
        idx = int(datos.get("numero", 0))
        if 1 <= idx <= len(acciones.ultimos_elementos):
            ruta = acciones.ultimos_elementos[idx - 1]
            if ruta.lower().endswith(".pdf"):
                lector_pdf.abrir_libro(ruta)
            else:
                acciones.abrir_ruta(ruta)
        else:
            acciones.hablar("Ese número no figura en la lista actual. ¿Desea que le lea las carpetas o archivos primero?")

    elif accion == "abrir_nombre":
        nombre = str(datos.get("nombre", "")).strip()
        base = ruta_actual or acciones.ESCRITORIO
        ruta = os.path.join(base, nombre)
        if not os.path.exists(ruta):
            ruta = os.path.join(acciones.ESCRITORIO, nombre)
        if nombre and os.path.exists(ruta):
            if ruta.lower().endswith(".pdf"):
                lector_pdf.abrir_libro(ruta)
            else:
                acciones.abrir_ruta(ruta)
        else:
            acciones.hablar(f"No encontré {nombre or 'ese elemento'}.")

    elif accion == "ir_escritorio":
        acciones.ir_al_escritorio()
    elif accion == "volver_atras":
        acciones.volver_atras()
    elif accion == "subir_nivel":
        acciones.subir_nivel()
    elif accion == "cerrar_pestana":
        acciones.cerrar_pestana()
    elif accion == "cerrar_ventana":
        acciones.cerrar_ventana()
    elif accion == "cambiar_ventana":
        acciones.cambiar_ventana()

    elif accion == "abrir_libro_numero":
        idx = int(datos.get("numero", 0))
        if 1 <= idx <= len(acciones.ultimos_elementos):
            ruta = acciones.ultimos_elementos[idx - 1]
            if ruta.lower().endswith(".pdf"):
                lector_pdf.abrir_libro(ruta)
            else:
                acciones.hablar("Ese archivo no corresponde a un PDF.")
        else:
            acciones.hablar("¿Desea que le muestre primero los archivos de la carpeta donde está el documento?")
    elif accion == "continuar_lectura":
        lector_pdf.continuar_lectura()
    elif accion == "siguiente_pagina":
        lector_pdf.cambiar_pagina(1)
    elif accion == "pagina_anterior":
        lector_pdf.cambiar_pagina(-1)
    elif accion == "ir_a_pagina":
        num = int(datos.get("numero", 1))
        lector_pdf.ir_a_pagina(num)

    elif accion == "abrir_web":
        consulta = str(datos.get("consulta", "")).strip()
        limpia = limpiar_texto(consulta)
        if "word" in limpia and not any(k in limpia for k in ("noticia", "google", "buscar", "web", "internet")):
            _abrir_aplicacion_word()
        else:
            navegador_web.abrir_sitio_o_busqueda(limpia)
    elif accion == "leer_noticias":
        navegador_web.leer_noticias_actuales()
    elif accion == "leer_noticia_numero":
        num = int(datos.get("numero", 0))
        navegador_web.leer_detalle_noticia(num)

    elif accion == "consultar_clima":
        ciudad = str(datos.get("ciudad", "")).strip() or None
        dia = str(datos.get("dia", "hoy")).strip() or "hoy"
        acciones.detener_voz()
        mensaje = clima.obtener_clima(ciudad=ciudad, dia=dia)
        acciones.hablar(mensaje, esperar=False)
        _registrar_turno("usuario", comando_crudo)
        _registrar_turno("nova", mensaje)

    elif accion == "nuevo_excel":
        office_control.crear_nuevo_excel()
    elif accion == "resumen_excel":
        office_control.resumen_general_excel()
    elif accion == "crear_grafico_excel":
        tit = str(datos.get("titulo", "")).strip() or None
        office_control.crear_grafico_desde_tabla_excel(titulo=tit)
    elif accion == "analizar_graficos_excel":
        office_control.analizar_graficos_excel()
    elif accion == "crear_columna_porcentajes_excel":
        nom_col = str(datos.get("nombre_columna", "Porcentajes")).strip() or "Porcentajes"
        col_base = str(datos.get("columna_base", "sueldo")).strip() or "sueldo"
        office_control.crear_columna_porcentajes_tabla_excel(nombre_columna=nom_col, columna_base=col_base)
    elif accion == "leer_celda_excel":
        ref = str(datos.get("referencia", "")).strip() or None
        office_control.leer_celda_o_rango_excel(ref)
    elif accion == "mover_celda_excel":
        ref = str(datos.get("referencia", "")).strip() or None
        df = int(datos.get("d_fila", 0) or 0)
        dc = int(datos.get("d_col", 0) or 0)
        office_control.mover_celda_excel(referencia=ref, d_fila=df, d_col=dc)
    elif accion == "escribir_celda_excel":
        ref = str(datos.get("referencia", "")).strip() or None
        val = datos.get("valor", "")
        fuera = bool(datos.get("fuera_de_tabla", False))
        office_control.escribir_celda_excel(val, referencia=ref, fuera_de_tabla=fuera)
    elif accion == "formula_excel":
        destino = str(datos.get("destino", "")).strip()
        origen = str(datos.get("origen", "")).strip()
        operacion = str(datos.get("operacion", "suma")).strip()
        office_control.escribir_formula_rango_excel(destino=destino, origen=origen, operacion=operacion)
    elif accion == "operar_rango_relativo_excel":
        op = str(datos.get("operacion", "suma")).strip()
        col_ref = str(datos.get("columna_ref", "ultima columna")).strip()
        f_ini_ref = str(datos.get("fila_inicio_ref", "primera fila")).strip()
        f_fin_ref = str(datos.get("fila_fin_ref", "ultima fila")).strip()
        dest_ref = str(datos.get("destino_ref", "")).strip() or None
        office_control.operar_rango_relativo_excel(
            operacion=op,
            columna_ref=col_ref,
            fila_inicio_ref=f_ini_ref,
            fila_fin_ref=f_fin_ref,
            destino_ref=dest_ref
        )
    elif accion == "correlativo_primera_columna_excel":
        cant = int(datos.get("cantidad", 0) or 0) or None
        office_control.crear_correlativo_primera_columna_excel(cantidad=cant)
    elif accion == "iniciar_tabla_paso_a_paso":
        tit = str(datos.get("titulo", "")).strip()
        _iniciar_flujo_tabla_paso_a_paso(titulo=tit)
    elif accion == "solicitar_guardar_excel":
        carpeta = str(datos.get("carpeta", "")).strip()
        nombre_arch = str(datos.get("nombre_archivo", "")).strip()
        _iniciar_flujo_guardar_excel(carpeta_solicitada=carpeta, nombre_archivo=nombre_arch)
    elif accion == "crear_tabla_excel":
        filas = int(datos.get("filas", 3) or 3)
        columnas = int(datos.get("columnas", 3) or 3)
        encabezados = datos.get("encabezados") or []
        office_control.crear_tabla_excel(filas=filas, columnas=columnas, encabezados=encabezados)
    elif accion == "rellenar_tabla_excel":
        fila = datos.get("fila", 1)
        columna = datos.get("columna", "")
        valor = datos.get("valor", "")
        fuera = bool(datos.get("fuera_de_tabla", False))
        office_control.rellenar_celda_excel_tabla(valor=valor, fila_datos=fila, columna=columna, fuera_de_tabla=fuera)
    elif accion == "leer_columnas_tabla_excel":
        office_control.leer_columnas_tabla_excel()
    elif accion == "leer_columnas_filtradas_excel":
        cols = datos.get("columnas") or []
        office_control.leer_columnas_filtradas_excel(cols)
    elif accion == "leer_dato_entidad_columna_excel":
        ent = str(datos.get("entidad", "")).strip()
        col = str(datos.get("columna", "")).strip() or None
        office_control.leer_dato_entidad_columna_excel(entidad_buscada=ent, columna_buscada=col)
    elif accion == "explicar_tabla_excel":
        office_control.explicar_tabla_excel_detallada()
    elif accion == "leer_siguientes_filas_excel":
        office_control.leer_siguientes_filas_tabla_excel()

    elif accion == "crear_tabla_word":
        filas = int(datos.get("filas", 3) or 3)
        columnas = int(datos.get("columnas", 3) or 3)
        encabezados = datos.get("encabezados") or []
        titulo = str(datos.get("titulo", "")).strip() or None
        office_control.crear_tabla_word(filas=filas, columnas=columnas, encabezados=encabezados, titulo_encabezado=titulo)
    elif accion == "rellenar_tabla_word":
        fila = int(datos.get("fila", 1) or 1)
        columna = datos.get("columna", "")
        valor = datos.get("valor", "")
        office_control.rellenar_celda_tabla_word(valor=valor, fila_datos=fila, columna=columna)
    elif accion == "explicar_tabla_word":
        office_control.explicar_tabla_detallada_word()
    elif accion == "guardar_office":
        office_control.guardar_documento_activo()

    elif accion == "responder_voz":
        respuesta = _limpiar_para_voz(datos.get("respuesta", ""))
        if respuesta:
            acciones.detener_voz()
            acciones.hablar(respuesta, esperar=False)
            _registrar_turno("usuario", comando_crudo)
            _registrar_turno("nova", respuesta)
        else:
            _responder_conversacion_fallback(comando_crudo)
    else:
        return None

    return "ok"


PALABRAS_A_NUMERO = {
    "primero": 1, "primera": 1, "uno": 1, "una": 1,
    "segundo": 2, "segunda": 2, "dos": 2,
    "tercero": 3, "tercera": 3, "tres": 3,
    "cuarto": 4, "cuarta": 4, "cuatro": 4,
    "quinto": 5, "quinta": 5, "cinco": 5,
    "sexto": 6, "sexta": 6, "seis": 6,
    "septimo": 7, "septima": 7, "siete": 7,
    "octavo": 8, "octava": 8, "ocho": 8,
    "noveno": 9, "novena": 9, "nueve": 9,
    "decimo": 10, "decima": 10, "diez": 10,
}


def contiene_alguna(texto, palabras):
    return any(p in texto for p in palabras)


def extraer_indice(comando):
    for palabra in comando.split():
        if palabra in PALABRAS_A_NUMERO:
            return PALABRAS_A_NUMERO[palabra]
    coincidencia = re.search(r"\b(\d+)\b", comando)
    return int(coincidencia.group(1)) if coincidencia else None


def _extraer_ciudad_clima(comando):
    m = re.search(r"\b(?:en|de|para)\s+([a-z\s]+?)(?:\s+(?:hoy|manana|ahora))?$", comando)
    if m:
        candidata = m.group(1).strip()
        if candidata not in ("el clima", "el tiempo", "mi ciudad", "aca", "aqui"):
            return candidata
    return None


def manejar_comando_ventanas_y_citas(cmd_limpio: str):
    global _ultimas_ventanas
    t = _normalizar_comando_ventanas(cmd_limpio)

    if any(k in t for k in ("que ventanas", "lista ventanas", "listar ventanas", "ventanas abiertas", "muestrame las ventanas", "dime las ventanas")):
        _ultimas_ventanas = _obtener_lista_ventanas_segura()
        if hasattr(gestor_ventanas, "resumir_ventanas_voz") and _ultimas_ventanas and isinstance(_ultimas_ventanas[0], dict) and "tipo" in _ultimas_ventanas[0]:
            msg = gestor_ventanas.resumir_ventanas_voz(_ultimas_ventanas)
        elif hasattr(gestor_ventanas, "describir_ventanas_abiertas"):
            msg = gestor_ventanas.describir_ventanas_abiertas()
        else:
            titulos = [v.get("titulo", "") if isinstance(v, dict) else str(v) for v in _ultimas_ventanas[:8]]
            msg = "Tienes abiertas: " + ", ".join(x for x in titulos if x) if titulos else "No encontré ventanas abiertas visibles."
        acciones.detener_voz()
        acciones.hablar(msg, esperar=False)
        return True

    for i in range(1, 10):
        if f"ventana {i}" in t or (f"la {i}" in t and "ventana" in t):
            ventanas = _ultimas_ventanas or _obtener_lista_ventanas_segura()
            if i <= len(ventanas):
                v = ventanas[i - 1]
                titulo = v.get("titulo", "ventana") if isinstance(v, dict) else str(v)
                tipo = v.get("tipo", "ventana") if isinstance(v, dict) else "ventana"
                if _enfocar_ventana_segura(v, titulo):
                    acciones.detener_voz()
                    acciones.hablar(f"Cambiando a {tipo}: {titulo[:35]}.", esperar=False)
                    return True

    mapa_tipos = {
        "word": "Word",
        "excel": "Excel",
        "carpeta": "Carpeta",
        "navegador": "Navegador",
        "chrome": "Navegador",
        "edge": "Navegador",
    }
    if any(t.startswith(p) for p in ("ve a ", "cambia a ", "cambiame a ", "ir a ", "enfoca ")):
        for clave, tipo in mapa_tipos.items():
            if clave in t:
                ventanas = _obtener_lista_ventanas_segura()
                match = next((v for v in ventanas if isinstance(v, dict) and v.get("tipo") == tipo), None)
                if match and _enfocar_ventana_segura(match, clave):
                    acciones.detener_voz()
                    acciones.hablar(f"Cambiando a {tipo}.", esperar=False)
                    return True

    if any(k in t for k in ("copia desde aqui", "desde aqui", "marcar inicio")):
        frag = _estado_cita.marcar_inicio(offset_retroceso=1)
        if frag:
            acciones.hablar(f"Inicio marcado cerca de: {frag[:60]}. Sigue hasta decir hasta aquí.", esperar=False)
        else:
            acciones.hablar("Aún no tengo fragmentos dictados o leídos para marcar inicio.", esperar=False)
        return True

    if any(k in t for k in ("hasta aqui", "terminar cita", "fin de cita")):
        texto = _estado_cita.marcar_fin()
        if texto:
            acciones.hablar(f"Seleccioné: {texto}. ¿Está bien o ajusto el inicio?", esperar=False)
        else:
            acciones.hablar("Primero dime desde aquí para marcar el inicio.", esperar=False)
        return True

    if any(k in t for k in ("retrocede el inicio", "una palabra antes", "incluye mas atras")):
        texto = _estado_cita.ajustar_inicio(-1)
        if texto:
            acciones.hablar(f"Ajustado. Ahora dice: {texto}", esperar=False)
        else:
            acciones.hablar("No hay una selección activa para ajustar.", esperar=False)
        return True

    if any(k in t for k in ("adelanta el inicio", "quita una palabra", "recorta el inicio")):
        texto = _estado_cita.ajustar_inicio(1)
        if texto:
            acciones.hablar(f"Ajustado. Ahora dice: {texto}", esperar=False)
        else:
            acciones.hablar("No hay una selección activa para ajustar.", esperar=False)
        return True

    if any(k in t for k in ("pegalo como cita", "inserta la cita", "cita en word", "pega la cita")):
        if not _estado_cita.texto_seleccionado:
            acciones.hablar("No tengo ninguna cita marcada para pegar.", esperar=False)
            return True
        try:
            office_control.insertar_cita_word(_estado_cita.texto_seleccionado)
            acciones.hablar("Listo, inserté la cita en Word con formato.", esperar=False)
        except Exception as e:
            print(f"[Cita Word] Error: {e}")
            acciones.hablar("No pude insertar la cita en Word. Verifica que el documento esté abierto.", esperar=False)
        return True

    return False


def _interceptar_ventanas_y_apps_local(comando_crudo: str):
    global _VENTANAS_CACHE
    t = _normalizar_comando_ventanas(comando_crudo)

    if manejar_comando_ventanas_y_citas(t):
        return "ok"

    if contiene_alguna(t, ["lee los mensajes", "leeme los mensajes", "mensajes de whatsapp", "leer whatsapp"]):
        _leer_mensajes_app_adaptativo()
        return "ok"

    m_obj = re.search(
        r"^(?:abre|abrir|cambia|cambiar|cambiame|ve|ir|enfoca|enfocar|muestra|muestrame|pon)\s+(?:a\s+|al\s+|la\s+ventana\s+de\s+|el\s+programa\s+de\s+|la\s+app\s+de\s+|la\s+aplicacion\s+de\s+)?(.+)$",
        t
    )
    if m_obj:
        objetivo = m_obj.group(1).strip(" .")
        if objetivo.startswith(("un nuevo", "una nueva", "hoja en blanco", "documento nuevo", "excel", "word")):
            return None
        ventanas = _obtener_lista_ventanas_segura()
        _VENTANAS_CACHE = ventanas
        for v in ventanas:
            if isinstance(v, dict):
                titulo = limpiar_texto(v.get("titulo", ""))
                tipo = limpiar_texto(v.get("tipo", ""))
                proc = limpiar_texto(v.get("proceso", ""))
            else:
                titulo, tipo, proc = limpiar_texto(str(v)), "", ""
            if objetivo in titulo or objetivo in tipo or objetivo in proc:
                titulo_real = v.get("titulo", objetivo) if isinstance(v, dict) else objetivo
                if _enfocar_ventana_segura(v, objetivo):
                    acciones.detener_voz()
                    acciones.hablar(f"Cambiando a {titulo_real[:45]}.", esperar=False)
                    return "ok"

        if "whatsapp" in objetivo:
            _abrir_o_enfocar_app_adaptativo(objetivo)
            return "ok"

    return None


def procesar_por_reglas(comando_crudo):
    comando = _normalizar_comando_ventanas(comando_crudo)
    ruta_actual = acciones.obtener_ruta_carpeta_activa()

    if contiene_alguna(comando, ["buscar actualizaciones", "revisar actualizaciones", "hay actualizaciones", "actualizar nova"]):
        _buscar_actualizaciones_online()
        return "ok"

    if contiene_alguna(comando, ["abre word", "abrir word", "abre microsoft word", "abrir microsoft word"]):
        _abrir_aplicacion_word()
        return "ok"

    if contiene_alguna(comando, ["hoja en blanco", "documento en blanco", "documento nuevo", "nuevo documento", "nuevo word", "un word"]):
        _nuevo_documento_word()
        return "ok"

    m_portada = re.search(r"^(?:crea|crear)\s+(?:una\s+)?portada(?:\s+(?:llamada|titulada|de))?\s*(.*)$", comando_crudo.strip(), flags=re.IGNORECASE)
    if m_portada:
        _insertar_estructura_word("portada", contenido=m_portada.group(1).strip())
        return "ok"

    m_titulo = re.search(r"^(?:pon|poner|agrega|agregar)?\s*(?:un\s+)?titulo(?:\s*:|\s+)", comando_crudo.strip(), flags=re.IGNORECASE)
    if comando.startswith(("titulo ", "titulo:", "pon titulo", "poner titulo", "agrega titulo", "agregar titulo")) and m_titulo:
        _insertar_estructura_word("titulo", contenido=comando_crudo.strip()[m_titulo.end():].strip())
        return "ok"

    m_sub = re.search(r"^(?:pon|poner|agrega|agregar)?\s*(?:un\s+)?subtitulo(?:\s*:|\s+)", comando)
    if comando.startswith(("subtitulo ", "subtitulo:", "pon subtitulo", "poner subtitulo", "agrega subtitulo", "agregar subtitulo")) and m_sub:
        _insertar_estructura_word("subtitulo", contenido=comando_crudo.strip()[m_sub.end():].strip())
        return "ok"

    m_par = re.search(r"^(?:escribe|escribir|agrega|agregar)?\s*(?:un\s+)?parrafo(?:\s*:|\s+)", comando)
    if comando.startswith(("parrafo ", "parrafo:", "escribe parrafo", "escribir parrafo")) and m_par:
        _insertar_estructura_word("parrafo", contenido=comando_crudo.strip()[m_par.end():].strip())
        return "ok"

    if contiene_alguna(comando, ["archivos temporales", "ultimos word", "ultimos archivos de word", "documentos recientes de word", "archivos recientes de word", "recientes de word"]):
        _listar_recientes_word()
        return "ok"

    if contiene_alguna(comando, ["lee el documento", "leeme el documento", "lee el word", "leeme el word"]):
        if not _leer_documento_word_o_pantalla(forzar_lectura=True):
            acciones.hablar("No hay un documento abierto en Word para leer.", esperar=False)
        return "ok"

    m_dictar = re.search(r"^(?:dicta|dictar|anota|anotar)\s+(.+)$", comando_crudo.strip(), flags=re.IGNORECASE)
    if m_dictar:
        _guardar_dictado(m_dictar.group(1).strip(), leer_ahora=True)
        return "ok"

    if contiene_alguna(comando, ["selecciona el dictado", "seleccionar dictado", "selecciona lo dictado", "marca lo dictado"]):
        _seleccionar_dictado()
        return "ok"

    if contiene_alguna(comando, ["lee lo que dicte", "leeme lo que dicte", "lee el dictado", "leeme el dictado"]):
        _leer_dictado()
        return "ok"

    if contiene_alguna(comando, ["reformulalo", "reformular", "redacta de otra manera", "redactalo de otra manera", "cambia la redaccion"]):
        estilo = "mas formal" if "formal" in comando else ("mas breve" if ("breve" in comando or "corto" in comando) else "claro y natural")
        _reformular_dictado(estilo=estilo)
        return "ok"

    if contiene_alguna(comando, ["que hora es", "dime la hora", "la hora por favor", "hora actual"]):
        acciones.detener_voz()
        acciones.hablar(obtener_mensaje_hora(), esperar=False)
        return "ok"

    if contiene_alguna(comando, ["bateria", "cuanta bateria", "estado de la bateria", "carga del equipo", "carga del notebook"]):
        acciones.detener_voz()
        acciones.hablar(obtener_mensaje_bateria(), esperar=False)
        return "ok"

    if contiene_alguna(comando, ["apagar el computador", "apagar el pc", "apagar notebook", "apagar equipo", "apagar computadora"]):
        _solicitar_o_ejecutar_apagado()
        return "ok"

    if "porcentaj" in comando and ("columna" in comando or "sueldo" in comando or "total" in comando):
        m_nom = re.search(r"(?:llamada|se llama|nombre)\s+([a-z0-9_\s]+?)(?:\s+y\s+|\s+con\s+|\s+para\s+|$)", comando)
        nom_col = m_nom.group(1).strip().title() if m_nom else "Porcentajes"
        office_control.crear_columna_porcentajes_tabla_excel(nombre_columna=nom_col, columna_base="sueldo")
        return "ok"

    if contiene_alguna(comando, ["siguientes filas", "siguientes registros", "sigue con la tabla", "continuar leyendo la tabla"]):
        office_control.leer_siguientes_filas_tabla_excel()
        return "ok"

    if contiene_alguna(comando, ["las siguientes", "siguientes carpetas", "siguientes archivos", "sigue leyendo", "las demas"]):
        acciones.leer_siguientes_elementos()
        return "ok"

    if contiene_alguna(comando, ["clima", "temperatura", "pronostico", "va a llover", "cuantos grados"]):
        dia = "manana" if "manana" in comando else "hoy"
        ciudad = _extraer_ciudad_clima(comando)
        acciones.detener_voz()
        acciones.hablar(clima.obtener_clima(ciudad=ciudad, dia=dia), esperar=False)
        return "ok"

    if "nuevo excel" in comando or "abre un excel" in comando or "crear excel" in comando:
        office_control.crear_nuevo_excel()
        return "ok"

    if contiene_alguna(comando, ["genera un grafico", "crea un grafico", "haz un grafico", "hace un grafico", "grafico con los datos"]):
        office_control.crear_grafico_desde_tabla_excel()
        return "ok"

    if contiene_alguna(comando, ["resumen de la tabla", "resume la tabla", "resumen del excel", "resumen de la planilla", "idea general", "panorama general"]):
        office_control.resumen_general_excel()
        return "ok"

    if contiene_alguna(comando, ["leeme las columnas de la tabla", "lee las columnas de la tabla", "cuales son las columnas de la tabla", "columnas de la tabla"]):
        office_control.leer_columnas_tabla_excel()
        return "ok"

    m_solo_cols = re.search(r"(?:solo|solamente)\s+(.+)$", comando)
    if m_solo_cols and contiene_alguna(comando, ["datos de la tabla", "lee", "leeme", "muestrame"]):
        raw_cols = m_solo_cols.group(1)
        partes_cols = [p.strip() for p in re.split(r"\s+y\s+|,\s*", raw_cols) if p.strip()]
        if partes_cols:
            office_control.leer_columnas_filtradas_excel(partes_cols)
            return "ok"

    m_entidad_col = re.search(r"(?:lee|leeme|dime|cual es)\s+(?:el|la|los|las)\s+([a-z0-9_]+)\s+(?:de|del)\s+(.+)$", comando)
    if m_entidad_col:
        col_nom = m_entidad_col.group(1).strip()
        ent_nom = m_entidad_col.group(2).strip()
        office_control.leer_dato_entidad_columna_excel(entidad_buscada=ent_nom, columna_buscada=col_nom)
        return "ok"

    if contiene_alguna(comando, ["leeme la tabla", "lee la tabla", "explica como es una tabla", "explicame detalladamente como es una tabla", "explica la tabla", "como es la tabla"]):
        if "word" in comando:
            office_control.explicar_tabla_detallada_word()
        else:
            office_control.explicar_tabla_excel_detallada()
        return "ok"

    if "correlativo" in comando and ("primera columna" in comando or "columna" in comando or "tabla" in comando):
        office_control.crear_correlativo_primera_columna_excel()
        return "ok"

    if ("ultima columna" in comando or "primera columna" in comando) and ("primera fila" in comando or "ultima fila" in comando):
        op = "promedio" if "promedio" in comando else ("maximo" if ("mayor" in comando or "maximo" in comando) else ("minimo" if ("menor" in comando or "minimo" in comando) else "suma"))
        col_ref = "ultima columna" if "ultima columna" in comando else "primera columna"
        f_ini = "primera fila" if "primera fila" in comando else "ultima fila"
        f_fin = "ultima fila" if comando.count("ultima fila") >= 1 and "hasta la primera fila" not in comando else "primera fila"
        office_control.operar_rango_relativo_excel(operacion=op, columna_ref=col_ref, fila_inicio_ref=f_ini, fila_fin_ref=f_fin)
        return "ok"

    m_relleno = re.search(
        r"(?:fila|casilla)\s+([a-z0-9]+)\s+(?:en\s+)?(?:la\s+)?(?:columna\s+)?([a-z0-9\s]+?)\s+(?:pon|poner|escribe|escribir|agrega|agregar|coloca)\s+(.+)$",
        comando
    )
    if m_relleno and not any(x in comando for x in ("suma", "sume", "promedio")):
        fila_tok = m_relleno.group(1).strip()
        col_tok = m_relleno.group(2).strip()
        m_val = re.search(r"(?:pon|poner|escribe|escribir|agrega|agregar|coloca)\s+(.+)$", comando_crudo.strip(), flags=re.IGNORECASE)
        val_final = m_val.group(1).strip() if m_val else ""
        fuera = "fuera de la tabla" in comando
        fila_num = extraer_indice(fila_tok) or fila_tok
        col_num = extraer_indice(col_tok) or col_tok
        office_control.rellenar_celda_excel_tabla(valor=val_final, fila_datos=fila_num, columna=col_num, fuera_de_tabla=fuera)
        return "ok"

    if "crear una tabla" in comando or "crea una tabla" in comando or "crear tabla" in comando:
        if "word" in comando:
            office_control.crear_tabla_word()
        else:
            _iniciar_flujo_tabla_paso_a_paso()
        return "ok"

    if (contiene_alguna(comando, ["grafico", "graficos"]) and "excel" in comando) or contiene_alguna(comando, ["analiza los graficos", "lee los graficos", "explica el grafico", "explicame el grafico"]):
        office_control.analizar_graficos_excel()
        return "ok"

    m_suma = re.search(r"\bcasilla\s+([a-z]+\d+).*(?:suma|sume).*(?:casilla\s+)?([a-z]+\d+)\s+(?:hasta|a|al)\s+(?:la\s+)?(?:casilla\s+)?([a-z]+\d+)", comando)
    if m_suma:
        dest = m_suma.group(1).upper()
        ini = m_suma.group(2).upper()
        fin = m_suma.group(3).upper()
        office_control.escribir_formula_rango_excel(destino=dest, origen=f"{ini}:{fin}", operacion="suma")
        return "ok"

    m_leer_celda = re.search(r"\b(?:casilla|celda)\s+([a-z]+\d+(?::[a-z]+\d+)?)\b", comando)
    if m_leer_celda and contiene_alguna(comando, ["resultado", "valor", "que hay", "lee", "leer", "cual es"]):
        office_control.leer_celda_o_rango_excel(m_leer_celda.group(1).upper())
        return "ok"

    if "guardar excel" in comando:
        _iniciar_flujo_guardar_excel()
        return "ok"

    if contiene_alguna(comando, ["que hay en pantalla", "leer pantalla", "que se ve", "que muestra la pantalla"]):
        if _leer_documento_word_o_pantalla(forzar_lectura=False):
            return "ok"
        if acciones.navegador_en_primer_plano():
            navegador_web.describir_pantalla_web()
        elif ruta_actual:
            acciones.listar_contenido(ruta_actual)
        else:
            acciones.leer_ventana_activa()
        return "ok"

    if contiene_alguna(comando, ["continuar la lectura", "continuar lectura", "seguir leyendo", "retomar lectura"]):
        lector_pdf.continuar_lectura()
        return "ok"
    if contiene_alguna(comando, ["siguiente pagina", "pagina siguiente", "avanzar pagina"]):
        lector_pdf.cambiar_pagina(1)
        return "ok"
    if contiene_alguna(comando, ["pagina anterior", "anterior pagina", "retroceder pagina"]):
        lector_pdf.cambiar_pagina(-1)
        return "ok"
    if "ir a la pagina" in comando or "ir a pagina" in comando:
        num = extraer_indice(comando)
        if num:
            lector_pdf.ir_a_pagina(num)
        return "ok"

    indice_cmd = extraer_indice(comando)
    if indice_cmd is not None and contiene_alguna(comando, ["noticia", "titular", "articulo"]):
        navegador_web.leer_detalle_noticia(indice_cmd)
        return "ok"
    if contiene_alguna(comando, ["leer las noticias", "lee las noticias", "leer noticias", "leer titulares"]):
        navegador_web.leer_noticias_actuales()
        return "ok"
    if navegador_web.detectar_sitio(comando) is not None or contiene_alguna(comando, ["navegador", "buscar en internet", "buscar en google"]):
        navegador_web.abrir_sitio_o_busqueda(comando)
        return "ok"

    if contiene_alguna(comando, ["volver al escritorio", "ir al escritorio", "mostrar escritorio", "minimizar todo"]):
        acciones.ir_al_escritorio()
        return "ok"
    if contiene_alguna(comando, ["volver atras", "carpeta anterior", "retroceder"]):
        acciones.volver_atras()
        return "ok"
    if contiene_alguna(comando, ["subir nivel", "carpeta superior", "salir de la carpeta"]):
        acciones.subir_nivel()
        return "ok"
    if contiene_alguna(comando, ["cerrar pestana", "cierra la pestana", "cerrar noticia", "cierra la noticia"]):
        acciones.cerrar_pestana()
        return "ok"
    if contiene_alguna(comando, ["cerrar ventana", "cierra la ventana", "cerrar esto"]):
        acciones.cerrar_ventana()
        return "ok"
    if contiene_alguna(comando, ["cambiar ventana", "cambiar de ventana", "otra ventana"]):
        acciones.cambiar_ventana()
        return "ok"

    if contiene_alguna(comando, ["donde estoy", "que ventana", "en que carpeta estoy"]):
        acciones.leer_ventana_activa()
    elif contiene_alguna(comando, ["seleccionado", "leer seleccion"]):
        if _dictado_seleccionado and _ultimo_dictado:
            acciones.hablar(_ultimo_dictado, esperar=False)
        else:
            acciones.hablar(acciones.describir_elemento_enfocado())
    elif contiene_alguna(comando, ["que carpetas", "dime las carpetas", "leer carpetas"]):
        destino = acciones.ESCRITORIO if "escritorio" in comando else (ruta_actual or acciones.ESCRITORIO)
        acciones.listar_contenido(destino, solo_carpetas=True)
    elif contiene_alguna(comando, ["que archivos", "dime los archivos", "leer archivos"]):
        destino = acciones.ESCRITORIO if "escritorio" in comando else (ruta_actual or acciones.ESCRITORIO)
        acciones.listar_contenido(destino, solo_archivos=True)
    elif contiene_alguna(comando, ["que hay", "leer escritorio", "leer carpeta", "contenido"]):
        destino = acciones.ESCRITORIO if "escritorio" in comando else (ruta_actual or acciones.ESCRITORIO)
        acciones.listar_contenido(destino)
    elif "crear carpeta" in comando or "nueva carpeta" in comando:
        nombre = comando.replace("crear carpeta", "").replace("nueva carpeta", "").replace("llamada", "").strip()
        if nombre:
            acciones.crear_carpeta(nombre, ruta_actual)
    elif contiene_alguna(comando, ["abrir", "abre", "entra", "entrar", "leer libro"]):
        if indice_cmd is not None and 1 <= indice_cmd <= len(acciones.ultimos_elementos):
            ruta_elegida = acciones.ultimos_elementos[indice_cmd - 1]
            if ruta_elegida.lower().endswith(".pdf"):
                lector_pdf.abrir_libro(ruta_elegida)
            else:
                acciones.abrir_ruta(ruta_elegida)
            return "ok"
        acciones.hablar("No encontré ese elemento. ¿Desea que le lea las carpetas primero?")
    else:
        _responder_conversacion_fallback(comando_crudo)

    return "ok"


def procesar_comando(comando_crudo, modo_online=True):
    cmd_limpio = _normalizar_comando_ventanas(comando_crudo)

    if _confirmacion_apagar_pendiente and _manejar_confirmacion_apagado(comando_crudo):
        return "ok"

    if contiene_alguna(cmd_limpio, ["pausa", "pausar", "detener lectura", "callate", "silencio", "para de leer"]):
        acciones.detener_voz()
        acciones.hablar("Lectura en pausa.")
        return "ok"
    if contiene_alguna(cmd_limpio, ["modo sin internet", "modo offline", "desconectar internet"]):
        return "offline"
    if contiene_alguna(cmd_limpio, ["modo en linea", "modo online", "modo con internet"]):
        return "online"
    if cmd_limpio in ("salir del programa", "cerrar el programa", "apagar el programa nova"):
        acciones.detener_voz()
        acciones.hablar("Cerrando el programa Nova. Hasta luego.", esperar=True)
        return "salir"

    if _estado_tabla_paso_a_paso and _manejar_tabla_paso_a_paso(comando_crudo):
        return "ok"
    if _estado_guardado_pendiente and _manejar_respuesta_guardado_pendiente(comando_crudo):
        return "ok"

    res_local = _interceptar_ventanas_y_apps_local(comando_crudo)
    if res_local is not None:
        return res_local

    datos_ia = None
    if modo_online:
        print("[IA] Consultando Gemini...")
        datos_ia = consultar_gemini(comando_crudo)
    else:
        print("[IA] Consultando Ollama local...")
        datos_ia = consultar_ollama(comando_crudo)

    if isinstance(datos_ia, dict) and "accion" in datos_ia:
        print(f"[IA JSON] -> {datos_ia}")
        resultado = ejecutar_json_ia(datos_ia, comando_crudo=comando_crudo)
        if resultado is not None:
            return resultado

    return procesar_por_reglas(comando_crudo)
