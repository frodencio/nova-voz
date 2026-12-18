import win32api
import win32con
import win32gui
import win32process


def _clasificar_ventana(titulo: str, proceso: str) -> str:
    p = (proceso or "").lower()
    t = (titulo or "").lower()
    if "winword" in p or "word" in t:
        return "Word"
    if "excel" in p or "excel" in t:
        return "Excel"
    if "explorer" in p:
        return "Carpeta"
    if any(n in p for n in ("chrome", "msedge", "firefox", "brave", "opera")):
        return "Navegador"
    nombre = proceso.replace(".exe", "") if proceso else ""
    return nombre or "Ventana"


def listar_ventanas():
    ventanas = []

    def _callback(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        titulo = win32gui.GetWindowText(hwnd).strip()
        if not titulo or titulo in ("Program Manager", "Settings"):
            return
        exe = ""
        try:
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            hproc = win32api.OpenProcess(0x0400 | 0x0010, False, pid)
            if hproc:
                try:
                    exe = win32process.GetModuleFileNameEx(hproc, 0)
                finally:
                    win32api.CloseHandle(hproc)
        except Exception:
            exe = ""
        ventanas.append({
            "hwnd": hwnd,
            "titulo": titulo,
            "tipo": _clasificar_ventana(titulo, exe),
        })

    win32gui.EnumWindows(_callback, None)
    return ventanas


def resumir_ventanas_voz(ventanas):
    if not ventanas:
        return "No encontré ventanas abiertas."
    conteo = {}
    for v in ventanas:
        conteo[v["tipo"]] = conteo.get(v["tipo"], 0) + 1
    partes_resumen = [f"{n} de {k}" for k, n in conteo.items()]
    detalle = ". ".join(
        f"{i + 1}: {v['tipo']}, {v['titulo'][:45]}" for i, v in enumerate(ventanas)
    )
    return f"Tienes {len(ventanas)} ventanas: {', '.join(partes_resumen)}. {detalle}"


def enfocar_ventana(hwnd):
    if win32gui.IsIconic(hwnd):
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    else:
        win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        win32gui.keybd_event(win32con.VK_MENU, 0, 0, 0)
        win32gui.SetForegroundWindow(hwnd)
        win32gui.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
