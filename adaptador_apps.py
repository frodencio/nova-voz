import ctypes
from ctypes import wintypes
import io
import os
import re
import subprocess
import time

try:
    import memoria_apps
    MEMORIA_DISPONIBLE = True
except ImportError:
    MEMORIA_DISPONIBLE = False

try:
    from PIL import Image, ImageGrab, ImageStat
    PIL_DISPONIBLE = True
except ImportError:
    PIL_DISPONIBLE = False

try:
    from google import genai
    from google.genai import types
    GENAI_DISPONIBLE = True
except ImportError:
    GENAI_DISPONIBLE = False

MODELOS_VISION = ("gemini-3.5-flash-lite",)
ULTIMO_DIAGNOSTICO_APP = "sin_ejecutar"


def _normalizar(t: str) -> str:
    return (t or "").strip().lower()


def _obtener_ventana_activa_info():
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    hwnd = user32.GetForegroundWindow()
    if not hwnd:
        return 0, "", "", None

    length = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buf, length + 1)
    titulo = buf.value.strip()

    rect = wintypes.RECT()
    bbox = None
    if user32.GetWindowRect(hwnd, ctypes.byref(rect)):
        if rect.right > rect.left and rect.bottom > rect.top:
            bbox = (rect.left, rect.top, rect.right, rect.bottom)

    pid = wintypes.DWORD(0)
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    proceso = ""
    if pid.value:
        handle = kernel32.OpenProcess(0x1000, False, pid.value)
        if handle:
            try:
                size = wintypes.DWORD(260)
                pbuf = ctypes.create_unicode_buffer(size.value)
                if kernel32.QueryFullProcessImageNameW(handle, 0, pbuf, ctypes.byref(size)):
                    proceso = pbuf.value.split("\\")[-1].lower()
            finally:
                kernel32.CloseHandle(handle)
    return hwnd, titulo, proceso, bbox


def _maximizar_ventana_activa(hwnd: int):
    if not hwnd:
        return
    try:
        user32 = ctypes.windll.user32
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        user32.ShowWindow(hwnd, 3)      # SW_MAXIMIZE
        user32.SetForegroundWindow(hwnd)
        time.sleep(0.35)
    except Exception:
        pass


def abrir_o_enfocar_app(nombre_app: str) -> tuple[bool, str]:
    objetivo = _normalizar(nombre_app)
    if not objetivo:
        return False, "No indiqué qué aplicación abrir."

    try:
        import gestor_ventanas
        ventanas = []
        if hasattr(gestor_ventanas, "listar_ventanas"):
            ventanas = gestor_ventanas.listar_ventanas()
        elif hasattr(gestor_ventanas, "listar_ventanas_abiertas"):
            ventanas = gestor_ventanas.listar_ventanas_abiertas()

        for v in ventanas:
            titulo = _normalizar(v.get("titulo", "") if isinstance(v, dict) else str(v))
            proc = _normalizar(v.get("proceso", "") if isinstance(v, dict) else "")
            if objetivo in titulo or objetivo in proc:
                hwnd = v.get("hwnd") if isinstance(v, dict) else getattr(v, "hwnd", None)
                if hwnd and hasattr(gestor_ventanas, "enfocar_ventana"):
                    gestor_ventanas.enfocar_ventana(hwnd)
                    return True, f"Cambié a {v.get('titulo', nombre_app)}."
    except Exception as e:
        print(f"[Adaptador] Aviso enfocando {nombre_app}: {e}")

    if MEMORIA_DISPONIBLE:
        receta = memoria_apps.obtener_receta(objetivo)
        if receta and receta.get("lanzador"):
            lanzador = receta["lanzador"]
            try:
                if ":" in lanzador and not os.path.exists(lanzador):
                    os.startfile(lanzador)
                else:
                    subprocess.Popen(["cmd", "/c", "start", "", lanzador], shell=False)
                return True, f"Abriendo {nombre_app}."
            except Exception as e:
                print(f"[Adaptador] Falló lanzador guardado {lanzador}: {e}")

    if "whatsapp" in objetivo:
        try:
            os.startfile("whatsapp:")
            if MEMORIA_DISPONIBLE:
                memoria_apps.aprender_receta("whatsapp", lanzador="whatsapp:")
            return True, "Abriendo WhatsApp."
        except Exception:
            pass

    rutas_busqueda = [
        os.path.join(os.environ.get("APPDATA", ""), r"Microsoft\Windows\Start Menu\Programs"),
        os.path.join(os.environ.get("PROGRAMDATA", ""), r"Microsoft\Windows\Start Menu\Programs"),
        os.path.join(os.environ.get("USERPROFILE", ""), "Desktop"),
    ]
    for base in rutas_busqueda:
        if not base or not os.path.isdir(base):
            continue
        for raiz, _, archivos in os.walk(base):
            for fn in archivos:
                if fn.lower().endswith(".lnk") and objetivo in fn.lower():
                    try:
                        os.startfile(os.path.join(raiz, fn))
                        return True, f"Abriendo {fn[:-4]}."
                    except Exception:
                        pass

    try:
        subprocess.Popen(["cmd", "/c", "start", "", nombre_app], shell=False)
        return True, f"Intentando abrir {nombre_app}."
    except Exception as e:
        return False, f"No pude abrir {nombre_app}: {e}"


def _es_imagen_casi_vacia(img: "Image.Image") -> bool:
    stat = ImageStat.Stat(img.convert("L"))
    return (stat.stddev[0] if stat.stddev else 0.0) < 4.0


def _capturar_ventana_png_bytes(hwnd: int, bbox) -> bytes | None:
    if not PIL_DISPONIBLE:
        return None
    img = None

    if hwnd:
        user32 = ctypes.windll.user32
        gdi32 = ctypes.windll.gdi32
        rect = wintypes.RECT()
        if user32.GetWindowRect(hwnd, ctypes.byref(rect)):
            ancho = max(1, rect.right - rect.left)
            alto = max(1, rect.bottom - rect.top)
            hdc_screen = user32.GetDC(0)
            hdc_mem = gdi32.CreateCompatibleDC(hdc_screen)
            hbmp = gdi32.CreateCompatibleBitmap(hdc_screen, ancho, alto)
            old = gdi32.SelectObject(hdc_mem, hbmp)
            try:
                user32.PrintWindow(hwnd, hdc_mem, 2)

                class BITMAPINFOHEADER(ctypes.Structure):
                    _fields_ = [
                        ("biSize", wintypes.DWORD),
                        ("biWidth", ctypes.c_long),
                        ("biHeight", ctypes.c_long),
                        ("biPlanes", wintypes.WORD),
                        ("biBitCount", wintypes.WORD),
                        ("biCompression", wintypes.DWORD),
                        ("biSizeImage", wintypes.DWORD),
                        ("biXPelsPerMeter", ctypes.c_long),
                        ("biYPelsPerMeter", ctypes.c_long),
                        ("biClrUsed", wintypes.DWORD),
                        ("biClrImportant", wintypes.DWORD),
                    ]

                bmi = BITMAPINFOHEADER()
                bmi.biSize = ctypes.sizeof(BITMAPINFOHEADER)
                bmi.biWidth = ancho
                bmi.biHeight = -alto
                bmi.biPlanes = 1
                bmi.biBitCount = 32
                bmi.biCompression = 0
                buf = ctypes.create_string_buffer(ancho * alto * 4)
                gdi32.GetDIBits(hdc_mem, hbmp, 0, alto, buf, ctypes.byref(bmi), 0)
                cand = Image.frombytes("RGBA", (ancho, alto), buf.raw, "raw", "BGRA").convert("RGB")
                if not _es_imagen_casi_vacia(cand):
                    img = cand
            finally:
                gdi32.SelectObject(hdc_mem, old)
                gdi32.DeleteObject(hbmp)
                gdi32.DeleteDC(hdc_mem)
                user32.ReleaseDC(0, hdc_screen)

    if img is None:
        try:
            img = ImageGrab.grab(bbox=bbox, all_screens=True).convert("RGB")
        except Exception:
            try:
                img = ImageGrab.grab(all_screens=True).convert("RGB")
            except Exception:
                return None

    if max(img.size) > 1400:
        img.thumbnail((1400, 1400))
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def _leer_por_vision_gemini(png_bytes: bytes, titulo: str) -> tuple[str, str]:
    if not GENAI_DISPONIBLE:
        return "", "google-genai no disponible"
    if not png_bytes:
        return "", "no se pudo capturar imagen"

    api_key = ""
    try:
        import cerebro
        api_key = cerebro.obtener_gemini_api_key()
    except Exception as e:
        print(f"[Adaptador] Aviso obteniendo api_key: {e}")
    if not api_key:
        api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        return "", "sin clave de Gemini configurada"

    prompt = (
        f"Eres un lector accesible para una persona ciega. La ventana activa es '{titulo}'. "
        "Lee y resume en español natural y breve los mensajes o textos visibles más recientes, "
        "sin viñetas, sin asteriscos ni emojis. Si no ves mensajes, indica qué se ve en pantalla."
    )

    ultimo_err = "sin respuesta"
    try:
        cliente = genai.Client(api_key=api_key)
        parte_img = types.Part.from_bytes(data=png_bytes, mime_type="image/png")
        for modelo in MODELOS_VISION:
            try:
                resp = cliente.models.generate_content(
                    model=modelo,
                    contents=[parte_img, prompt],
                    config=types.GenerateContentConfig(temperature=0.2),
                )
                txt = re.sub(r"[*#`_~]+", "", (resp.text or "")).strip()
                txt = re.sub(r"\s+", " ", txt)
                if txt:
                    return txt[:900], "ok"
            except Exception as e:
                ultimo_err = f"{modelo}: {e}"
                print(f"[Adaptador] Vision ({modelo}) falló: {e}")
    except Exception as e:
        ultimo_err = str(e)
        print(f"[Adaptador] Error inicializando Gemini Vision: {e}")
    return "", ultimo_err


def leer_mensajes_ventana_activa(limite_chars: int = 900) -> str:
    global ULTIMO_DIAGNOSTICO_APP
    hwnd, titulo, proceso, bbox = _obtener_ventana_activa_info()
    _maximizar_ventana_activa(hwnd)
    hwnd, titulo, proceso, bbox = _obtener_ventana_activa_info()
    clave = "whatsapp" if "whatsapp" in f"{proceso} {titulo}".lower() else (proceso.replace(".exe", "") or "app_activa")

    png = _capturar_ventana_png_bytes(hwnd, bbox)
    texto, estado = _leer_por_vision_gemini(png, titulo)
    if texto:
        ULTIMO_DIAGNOSTICO_APP = "vision_ok"
        if MEMORIA_DISPONIBLE:
            memoria_apps.registrar_exito_automatico(clave, "vision_ventana", origen="auto")
        return texto[:limite_chars]

    ULTIMO_DIAGNOSTICO_APP = estado
    return ""
