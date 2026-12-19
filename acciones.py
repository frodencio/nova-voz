import asyncio
import os
import tempfile
import threading
import time
import urllib.parse
import edge_tts
import pygame
import pythoncom
import uiautomation as auto
import win32com.client

# --- CONFIGURACIÓN DE VOZ (NEURAL + RESPALDO OFFLINE SAPI) ---
VOZ_NEURAL = "es-CL-CatalinaNeural"  # Opciones: "es-CL-LorenzoNeural", "es-MX-DaliaNeural"
_voz_lock = threading.Lock()
_hablando_evento = threading.Event()
_hablando = False
_detener_flag = False
_pygame_listo = False

# --- ESTADO DE ARCHIVOS, ESCRITORIO Y LECTURA POR BLOQUES ---
def _detectar_escritorio():
    """Obtiene la ruta real del Escritorio en Windows (incluso si está sincronizado con OneDrive)."""
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        ruta = shell.SpecialFolders("Desktop")
        if ruta and os.path.exists(ruta):
            return ruta
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Desktop")

ESCRITORIO = _detectar_escritorio()
ultimos_elementos = []       # Memoria numerada (1, 2, 3...) de la última carpeta listada
_indice_lectura = 0          # Siguiente posición a leer en ultimos_elementos
_etiqueta_lugar_actual = ""  # Nombre de la carpeta o lugar de la última lista
TAMANO_BLOQUE = 10           # Cantidad de elementos leídos por tanda

CLASES_NAVEGADOR = ("Chrome_WidgetWin_1", "MozillaWindowClass")
PALABRAS_NAVEGADOR = ("chrome", "edge", "firefox", "brave", "opera")


# ==========================================
# 1. MOTOR DE VOZ NATURAL Y CORTE INSTANTÁNEO
# ==========================================

def _set_hablando(estado: bool):
    global _hablando
    _hablando = bool(estado)
    if estado:
        _hablando_evento.set()
    else:
        _hablando_evento.clear()

def esta_hablando() -> bool:
    return _hablando_evento.is_set() or bool(_hablando)

def _inicializar_pygame():
    global _pygame_listo
    if not _pygame_listo:
        try:
            pygame.mixer.init()
            _pygame_listo = True
        except Exception:
            _pygame_listo = False

def detener_voz():
    """Corta de inmediato cualquier lectura o respuesta en curso."""
    global _detener_flag
    _detener_flag = True
    try:
        if _pygame_listo and pygame.mixer.get_init():
            pygame.mixer.music.stop()
    except Exception:
        pass
    _set_hablando(False)

async def _generar_mp3(texto, ruta_mp3):
    comunicador = edge_tts.Communicate(texto, VOZ_NEURAL, rate="+5%")
    await comunicador.save(ruta_mp3)

def _reproducir_neural(texto):
    """Genera y reproduce voz neural manteniendo _hablando activo hasta terminar."""
    _inicializar_pygame()
    if not _pygame_listo:
        return False

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".mp3")
    ruta_mp3 = tmp.name
    tmp.close()

    _set_hablando(True)
    try:
        asyncio.run(_generar_mp3(texto, ruta_mp3))
        if _detener_flag:
            return True

        pygame.mixer.music.load(ruta_mp3)
        pygame.mixer.music.play()

        while pygame.mixer.music.get_busy() and not _detener_flag:
            time.sleep(0.05)

        if _detener_flag:
            pygame.mixer.music.stop()

        return True
    except Exception as e:
        print(f"[Aviso Edge-TTS]: {e}")
        return False
    finally:
        try:
            if _pygame_listo and pygame.mixer.get_init():
                pygame.mixer.music.unload()
        except Exception:
            pass
        try:
            if os.path.exists(ruta_mp3):
                os.remove(ruta_mp3)
        except Exception:
            pass
        _set_hablando(False)

def _reproducir_sapi(texto):
    """Voz local de Windows para cuando no hay conexión a internet."""
    pythoncom.CoInitialize()
    _set_hablando(True)
    try:
        sapi = win32com.client.Dispatch("SAPI.SpVoice")
        # 1 = SVSFAsync (permite interrumpir con detener_voz)
        sapi.Speak(texto, 1)
        while sapi.Status.RunningState == 2 and not _detener_flag:
            time.sleep(0.05)
        if _detener_flag:
            sapi.Speak("", 2)
    except Exception as e:
        print(f"[Aviso SAPI]: {e}")
    finally:
        _set_hablando(False)
        pythoncom.CoUninitialize()

def hablar(texto, esperar=True, usar_online=True):
    """Habla con voz neural natural (online) y cae en SAPI de Windows si no hay internet."""
    global _detener_flag
    if not texto:
        return

    texto_limpio = str(texto).strip()
    if not texto_limpio:
        return

    print(f"Nova: {texto_limpio}")
    _detener_flag = False
    _set_hablando(True)

    def _tarea():
        with _voz_lock:
            try:
                if _detener_flag:
                    return
                exito = False
                if usar_online:
                    exito = _reproducir_neural(texto_limpio)
                if not exito and not _detener_flag:
                    _reproducir_sapi(texto_limpio)
            finally:
                _set_hablando(False)

    if esperar:
        _tarea()
    else:
        threading.Thread(target=_tarea, daemon=True).start()


# ==========================================
# 2. INSPECCIÓN DE VENTANAS Y ACCESIBILIDAD
# ==========================================

def navegador_en_primer_plano():
    """Devuelve True si la ventana activa es un navegador web."""
    try:
        with auto.UIAutomationInitializerInThread():
            ventana = auto.GetForegroundControl()
            if not ventana:
                return False
            clase = ventana.ClassName or ""
            nombre = (ventana.Name or "").lower()
            if clase in CLASES_NAVEGADOR:
                if any(nav in nombre for nav in PALABRAS_NAVEGADOR):
                    return True
            return any(nav in nombre for nav in PALABRAS_NAVEGADOR)
    except Exception:
        return False

def obtener_ruta_carpeta_activa():
    """Si la ventana en primer plano es el Explorador de archivos, obtiene su ruta real en disco."""
    pythoncom.CoInitialize()
    try:
        with auto.UIAutomationInitializerInThread():
            fg = auto.GetForegroundControl()
            if not fg or (fg.ClassName or "") not in ("CabinetWClass", "ExploreWClass"):
                return None
            hwnd_activo = fg.NativeWindowHandle

        shell = win32com.client.Dispatch("Shell.Application")
        for ventana in shell.Windows():
            try:
                if int(ventana.HWND) == int(hwnd_activo):
                    url = ventana.LocationURL
                    if url and url.startswith("file:///"):
                        ruta = urllib.parse.unquote(url[8:]).replace("/", "\\")
                        if os.path.isdir(ruta):
                            return ruta
                    ruta_doc = ventana.Document.Folder.Self.Path
                    if ruta_doc and os.path.isdir(ruta_doc):
                        return ruta_doc
            except Exception:
                continue
    except Exception:
        pass
    finally:
        pythoncom.CoUninitialize()
    return None

def leer_ventana_activa():
    """Anuncia en qué programa, pestaña o carpeta se encuentra el usuario."""
    ruta = obtener_ruta_carpeta_activa()
    if ruta:
        nombre_carpeta = os.path.basename(ruta.rstrip("\\/")) or ruta
        hablar(f"Estás en la carpeta {nombre_carpeta}.")
        return

    try:
        with auto.UIAutomationInitializerInThread():
            ventana = auto.GetForegroundControl()
            titulo = (ventana.Name or "").strip() if ventana else ""
            clase = (ventana.ClassName or "") if ventana else ""

        if clase in ("Progman", "WorkerW") or not titulo:
            hablar("Estás en el Escritorio de Windows.")
        else:
            hablar(f"Estás en {titulo}.")
    except Exception:
        hablar("No pude identificar la ventana activa.")

def describir_elemento_enfocado():
    """Devuelve una descripción clara del botón, ícono o archivo que tiene el foco del teclado."""
    try:
        with auto.UIAutomationInitializerInThread():
            ctrl = auto.GetFocusedControl()
            if not ctrl:
                return "No hay ningún elemento seleccionado en este momento."
            nombre = (ctrl.Name or "").strip()
            tipo = (ctrl.LocalizedControlType or "elemento").strip()
            if nombre:
                return f"Seleccionado: {tipo} {nombre}."
            return f"Seleccionado un {tipo} sin etiqueta de texto."
    except Exception:
        return "No pude leer el elemento seleccionado."


# ==========================================
# 3. GESTIÓN DE ARCHIVOS Y CARPETAS (POR BLOQUES)
# ==========================================

def _formatear_bloque(inicio, tamano=TAMANO_BLOQUE, es_continuacion=False):
    """Construye el texto hablado del siguiente bloque conservando la numeración real (1..N)."""
    global _indice_lectura
    total = len(ultimos_elementos)
    if inicio >= total:
        return "Ya leí todos los elementos de esta lista."

    fin = min(inicio + tamano, total)
    partes = []

    if not es_continuacion:
        tipo_plural = "carpetas" if all(os.path.isdir(x) for x in ultimos_elementos) else "elementos"
        partes.append(f"En {_etiqueta_lugar_actual} hay {total} {tipo_plural}.")
        if total > tamano:
            partes.append(f"Te leo primero del {inicio + 1} al {fin}.")
    else:
        partes.append(f"Del {inicio + 1} al {fin}:")

    for idx in range(inicio, fin):
        item = ultimos_elementos[idx]
        base = os.path.basename(item)
        prefijo = "Carpeta " if os.path.isdir(item) else ""
        partes.append(f"{idx + 1}: {prefijo}{base}.")

    restantes = total - fin
    if restantes > 0:
        partes.append(f"Quedan {restantes}. Di las siguientes para continuar, o abre el número que quieras.")
    else:
        partes.append("Esos son todos.")

    _indice_lectura = fin
    return " ".join(partes)

def listar_contenido(ruta, solo_carpetas=False, solo_archivos=False, tamano_bloque=TAMANO_BLOQUE):
    """Guarda todos los elementos en memoria y lee el primer bloque numerado."""
    global ultimos_elementos, _indice_lectura, _etiqueta_lugar_actual

    if not ruta or not os.path.isdir(ruta):
        hablar("No encontré esa carpeta.")
        return

    try:
        nombres = sorted(
            [n for n in os.listdir(ruta) if not n.startswith(".") and n.lower() != "desktop.ini"],
            key=lambda s: s.lower()
        )
    except PermissionError:
        hablar("Windows no permite leer el contenido de esta carpeta por permisos.")
        return
    except Exception:
        hablar("Ocurrió un problema al leer la carpeta.")
        return

    filtrados = []
    for n in nombres:
        ruta_completa = os.path.join(ruta, n)
        es_dir = os.path.isdir(ruta_completa)
        if solo_carpetas and not es_dir:
            continue
        if solo_archivos and es_dir:
            continue
        filtrados.append(ruta_completa)

    ultimos_elementos = filtrados
    _indice_lectura = 0
    _etiqueta_lugar_actual = "el Escritorio" if os.path.normcase(ruta) == os.path.normcase(ESCRITORIO) else f"la carpeta {os.path.basename(ruta)}"

    if not filtrados:
        tipo_txt = "carpetas" if solo_carpetas else ("archivos" if solo_archivos else "elementos")
        hablar(f"No hay {tipo_txt} en {_etiqueta_lugar_actual}.")
        return

    texto_bloque = _formatear_bloque(0, tamano=tamano_bloque, es_continuacion=False)
    hablar(texto_bloque, esperar=True)

def leer_siguientes_elementos(tamano_bloque=TAMANO_BLOQUE):
    """Lee el siguiente bloque de elementos guardados manteniendo su número original."""
    if not ultimos_elementos:
        hablar("No hay una lista activa para continuar. Primero pídeme leer las carpetas o archivos.")
        return

    if _indice_lectura >= len(ultimos_elementos):
        hablar(f"Ya leí todos los {len(ultimos_elementos)} elementos de {_etiqueta_lugar_actual}.")
        return

    texto_bloque = _formatear_bloque(_indice_lectura, tamano=tamano_bloque, es_continuacion=True)
    hablar(texto_bloque, esperar=True)

def abrir_ruta(ruta):
    """Abre una carpeta o archivo con su programa predeterminado en Windows."""
    if not ruta or not os.path.exists(ruta):
        hablar("Ese archivo o carpeta ya no existe.")
        return

    nombre = os.path.basename(ruta.rstrip("\\/")) or ruta
    es_carpeta = os.path.isdir(ruta)
    try:
        os.startfile(ruta)
        time.sleep(0.6)
        if es_carpeta:
            hablar(f"Abriendo carpeta {nombre}.")
        else:
            hablar(f"Abriendo archivo {nombre}.")
    except Exception:
        hablar(f"No pude abrir {nombre}.")

def crear_carpeta(nombre, ruta_base=None):
    """Crea una carpeta nueva en la carpeta activa o en el Escritorio."""
    limpio = "".join(c for c in nombre if c not in '<>:"/\\|?*').strip()
    if not limpio:
        hablar("El nombre de la carpeta no es válido.")
        return

    base = ruta_base if (ruta_base and os.path.isdir(ruta_base)) else ESCRITORIO
    destino = os.path.join(base, limpio)

    try:
        if os.path.exists(destino):
            hablar(f"Ya existe una carpeta llamada {limpio} aquí.")
            return
        os.makedirs(destino)
        hablar(f"Carpeta {limpio} creada.")
    except Exception:
        hablar("No pude crear la carpeta.")


# ==========================================
# 4. NAVEGACIÓN DE VENTANAS Y PESTAÑAS
# ==========================================

def ir_al_escritorio():
    """Minimiza todas las ventanas para despejar la pantalla y volver al Escritorio."""
    try:
        shell = win32com.client.Dispatch("Shell.Application")
        shell.MinimizeAll()
        time.sleep(0.4)
        hablar("Estás en el Escritorio.")
    except Exception:
        auto.SendKeys('{Win}d')
        time.sleep(0.4)
        hablar("Mostrando el Escritorio.")

def volver_atras():
    """Retrocede a la carpeta o página web anterior (Alt + Flecha Izquierda)."""
    auto.SendKeys('{Alt}{Left}')
    time.sleep(0.5)
    leer_ventana_activa()

def subir_nivel():
    """Sube a la carpeta contenedora superior en el Explorador (Alt + Flecha Arriba)."""
    if obtener_ruta_carpeta_activa():
        auto.SendKeys('{Alt}{Up}')
        time.sleep(0.5)
        leer_ventana_activa()
    else:
        hablar("No estás dentro de una carpeta del Explorador.")

def cerrar_pestana():
    """Cierra solo la pestaña actual (Ctrl + W) en navegadores o Explorador con pestañas."""
    try:
        with auto.UIAutomationInitializerInThread():
            ventana = auto.GetForegroundControl()
            clase = (ventana.ClassName or "") if ventana else ""
        es_compatible = navegador_en_primer_plano() or clase == "CabinetWClass"
        if not es_compatible:
            hablar("La ventana actual no usa pestañas. Si quieres cerrarla completa, di: cerrar ventana.")
            return
    except Exception:
        pass

    auto.SendKeys('{Ctrl}w')
    time.sleep(0.5)
    hablar("Pestaña cerrada.")
    leer_ventana_activa()

def cerrar_ventana():
    """Cierra la ventana activa protegiendo el Escritorio y la propia consola del asistente."""
    try:
        with auto.UIAutomationInitializerInThread():
            ventana = auto.GetForegroundControl()
            if not ventana:
                hablar("No hay ninguna ventana activa para cerrar.")
                return
            clase = ventana.ClassName or ""
            titulo = (ventana.Name or "").strip()
            titulo_low = titulo.lower()

        # Evita activar el menú de apagado de Windows o cerrar la consola del propio asistente
        if clase in ("Progman", "WorkerW", "Shell_TrayWnd"):
            hablar("Ya estás en el Escritorio, no hay ninguna ventana que cerrar.")
            return
        if "main.py" in titulo_low or "powershell" in titulo_low or "cmd.exe" in titulo_low:
            hablar("Esa es la consola del asistente. Para apagarme di: apagar asistente.")
            return

        auto.SendKeys('{Alt}{F4}')
        time.sleep(0.5)
        hablar("Ventana cerrada.")
        leer_ventana_activa()
    except Exception:
        hablar("No pude cerrar la ventana.")

def cambiar_ventana():
    """Alterna a la ventana anterior abierta (Alt + Tab)."""
    auto.SendKeys('{Alt}{Tab}')
    time.sleep(0.5)
    leer_ventana_activa()