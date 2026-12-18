import os
import re
import unicodedata
import win32com.client
import speech_recognition as sr
import uiautomation as auto

# 1. Configurar voz nativa de Windows (SAPI)
voz = win32com.client.Dispatch("SAPI.SpVoice")
voz.Rate = 2

def hablar(texto):
    print(f"Asistente: {texto}")
    voz.Speak(texto)

def limpiar_texto(texto):
    texto = texto.lower().strip()
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )

# 2. Configurar oído (STT)
reconocedor = sr.Recognizer()

def escuchar():
    with sr.Microphone() as fuente:
        print("\nEscuchando...")
        reconocedor.adjust_for_ambient_noise(fuente, duration=0.5)
        try:
            audio = reconocedor.listen(fuente, timeout=5, phrase_time_limit=6)
            texto = reconocedor.recognize_google(audio, language="es-ES")
            print(f"Usuario dijo: {texto}")
            return limpiar_texto(texto)
        except (sr.WaitTimeoutError, sr.UnknownValueError):
            return ""
        except sr.RequestError:
            hablar("No hay conexión a internet para reconocer la voz.")
            return ""

# 3. Memoria de la última lista leída y conversión de números
ESCRITORIO = os.path.join(os.path.expanduser("~"), "OneDrive", "Escritorio")
ultimos_elementos = []  # Guarda las rutas exactas de los elementos numerados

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

def extraer_indice(comando):
    """Detecta si el usuario dijo un número (ej. '2') o un ordinal (ej. 'segunda')."""
    # Primero busca palabras como 'segunda', 'tercera', 'dos'
    for palabra in comando.split():
        if palabra in PALABRAS_A_NUMERO:
            return PALABRAS_A_NUMERO[palabra]

    # Si no, busca dígitos como '1', '2', '3'
    coincidencia = re.search(r'\b(\d+)\b', comando)
    if coincidencia:
        return int(coincidencia.group(1))

    return None

def obtener_ruta_carpeta_activa():
    """Devuelve la ruta exacta si estás en el Explorador de archivos, o el Escritorio si estás ahí."""
    try:
        ventana_activa = auto.GetForegroundControl()
        hwnd_activo = ventana_activa.NativeWindowHandle

        shell = win32com.client.Dispatch("Shell.Application")
        for ventana in shell.Windows():
            if ventana.HWND == hwnd_activo:
                return ventana.Document.Folder.Self.Path

        if ventana_activa.ClassName in ("Progman", "WorkerW"):
            return ESCRITORIO
    except Exception:
        pass
    return None

def listar_contenido(ruta, solo_carpetas=False, solo_archivos=False):
    """Lee en voz alta los elementos numerados y los guarda en memoria para abrirlos por número."""
    global ultimos_elementos

    if not ruta or not os.path.exists(ruta):
        hablar("No estás dentro de una carpeta del explorador ni en el escritorio.")
        return

    try:
        elementos = sorted(os.listdir(ruta))
        carpetas = [e for e in elementos if os.path.isdir(os.path.join(ruta, e))]
        archivos = [e for e in elementos if os.path.isfile(os.path.join(ruta, e))]
        nombre_lugar = os.path.basename(ruta) or ruta

        if solo_carpetas:
            lista = carpetas
            etiqueta = "carpetas"
        elif solo_archivos:
            lista = archivos
            etiqueta = "archivos"
        else:
            # Primero carpetas y luego archivos
            lista = carpetas + archivos
            etiqueta = "elementos"

        if not lista:
            ultimos_elementos = []
            hablar(f"No hay {etiqueta} dentro de {nombre_lugar}.")
            return

        # Guarda hasta los primeros 10 elementos en memoria
        visibles = lista[:10]
        ultimos_elementos = [os.path.join(ruta, item) for item in visibles]

        hablar(f"En {nombre_lugar} hay {len(lista)} {etiqueta}. Te leo los primeros {len(visibles)}:")
        partes_texto = [f"Número {i}: {nombre}" for i, nombre in enumerate(visibles, start=1)]
        hablar(". ".join(partes_texto) + ".")

    except Exception:
        hablar("No pude leer el contenido de esta carpeta.")

# 4. Lectura de pantalla (UI Automation)
TIPOS_EN_ESPANOL = {
    "ButtonControl": "Botón",
    "EditControl": "Cuadro de texto",
    "ListItemControl": "Elemento de lista",
    "MenuItemControl": "Opción de menú",
    "TreeItemControl": "Carpeta",
    "CheckBoxControl": "Casilla",
    "TabItemControl": "Pestaña",
    "DocumentControl": "Documento",
    "HyperlinkControl": "Enlace",
    "WindowControl": "Ventana"
}

def describir_elemento_enfocado():
    try:
        elemento = auto.GetFocusedControl()
        if not elemento:
            return "No hay ningún elemento seleccionado."
        tipo = TIPOS_EN_ESPANOL.get(elemento.ControlTypeName, "Elemento")
        nombre = elemento.Name.strip() if elemento.Name else "sin nombre"
        return f"{tipo}: {nombre}."
    except Exception:
        return "No pude leer el elemento seleccionado."

def leer_ventana_activa():
    try:
        ventana = auto.GetForegroundControl()
        titulo = ventana.Name.strip() if ventana and ventana.Name else "Ventana sin título"
        foco = describir_elemento_enfocado()
        hablar(f"Estás en {titulo}. {foco}")
    except Exception:
        hablar("No pude detectar la ventana activa.")

# 5. Intérprete flexible de comandos
def contiene_alguna(texto, palabras):
    return any(p in texto for p in palabras)

def abrir_ruta(ruta):
    """Abre una carpeta o archivo y anuncia el resultado en voz alta."""
    nombre = os.path.basename(ruta)
    os.startfile(ruta)
    if os.path.isdir(ruta):
        elementos = os.listdir(ruta)
        hablar(f"Abriendo carpeta {nombre}. Tiene {len(elementos)} elementos.")
    else:
        hablar(f"Abriendo archivo {nombre}.")

def ejecutar_comando(comando):
    ruta_actual = obtener_ruta_carpeta_activa()

    # --- DÓNDE ESTOY ---
    if contiene_alguna(comando, ["donde estoy", "que ventana", "en que carpeta estoy"]):
        leer_ventana_activa()

    # --- QUÉ ESTÁ SELECCIONADO ---
    elif contiene_alguna(comando, ["seleccionado", "leer seleccion", "que toque", "que marque"]):
        hablar(describir_elemento_enfocado())

    # --- QUÉ CARPETAS HAY AQUÍ ---
    elif contiene_alguna(comando, ["que carpetas", "dime las carpetas", "leer carpetas", "lista de carpetas", "cuantas carpetas"]):
        destino = ESCRITORIO if "escritorio" in comando else (ruta_actual or ESCRITORIO)
        listar_contenido(destino, solo_carpetas=True)

    # --- QUÉ ARCHIVOS HAY AQUÍ ---
    elif contiene_alguna(comando, ["que archivos", "dime los archivos", "leer archivos", "cuantos archivos"]):
        destino = ESCRITORIO if "escritorio" in comando else (ruta_actual or ESCRITORIO)
        listar_contenido(destino, solo_archivos=True)

    # --- QUÉ HAY AQUÍ / EN EL ESCRITORIO ---
    elif contiene_alguna(comando, ["que hay", "leer escritorio", "leer carpeta", "que tiene", "contenido"]):
        destino = ESCRITORIO if "escritorio" in comando else (ruta_actual or ESCRITORIO)
        listar_contenido(destino)

    # --- CREAR CARPETA ---
    elif "crear carpeta" in comando or "nueva carpeta" in comando:
        nombre = comando.replace("crear carpeta", "").replace("nueva carpeta", "").replace("llamada", "").strip()
        if not nombre:
            hablar("Dime qué nombre quieres ponerle a la carpeta.")
            return True
        destino = ruta_actual or ESCRITORIO
        ruta = os.path.join(destino, nombre)
        try:
            os.makedirs(ruta, exist_ok=False)
            hablar(f"Carpeta {nombre} creada.")
        except FileExistsError:
            hablar(f"Ya existe una carpeta llamada {nombre}.")

    # --- ABRIR POR NÚMERO O POR NOMBRE ---
    elif contiene_alguna(comando, ["abrir", "abre", "entra", "entrar"]):
        indice = extraer_indice(comando)

        # 1) Si mencionó un número válido dentro de la última lista leída
        if indice is not None and 1 <= indice <= len(ultimos_elementos):
            ruta_elegida = ultimos_elementos[indice - 1]
            if os.path.exists(ruta_elegida):
                abrir_ruta(ruta_elegida)
                return True

        # 2) Si no, intenta buscar por nombre exacto en la carpeta actual o en el escritorio
        nombre = comando
        for prefijo in ["abrir carpeta", "abre la carpeta", "abrir la", "abre la", "abrir", "abre", "entra a la", "entra a", "entrar a"]:
            nombre = nombre.replace(prefijo, "")
        nombre = nombre.strip()

        base = ruta_actual or ESCRITORIO
        ruta = os.path.join(base, nombre)
        if not os.path.exists(ruta):
            ruta = os.path.join(ESCRITORIO, nombre)

        if nombre and os.path.exists(ruta):
            abrir_ruta(ruta)
        else:
            hablar(f"No encontré {nombre or 'ese elemento'}. Pídeme leer las carpetas primero para usar números.")

    # --- SALIR ---
    elif contiene_alguna(comando, ["salir", "apagar asistente", "cerrar asistente", "detente"]):
        hablar("Cerrando asistente. Hasta luego.")
        return False

    else:
        hablar(f"Escuché {comando}, pero no sé qué acción realizar.")

    return True

# 6. Bucle principal
if __name__ == "__main__":
    hablar("Asistente listo. Pide leer carpetas y luego di abrir la primera, la segunda, o el número que quieras.")
    activo = True
    while activo:
        orden = escuchar()
        if orden:
            activo = ejecutar_comando(orden)