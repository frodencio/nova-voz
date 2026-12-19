import ctypes
from ctypes import wintypes
import re
import unicodedata

user32 = ctypes.windll.user32
dwmapi = ctypes.windll.dwmapi
kernel32 = ctypes.windll.kernel32

WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

SW_RESTORE = 9
SW_SHOW = 5
GWL_EXSTYLE = -20
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_APPWINDOW = 0x00040000
DWMWA_CLOAKED = 14
KEYEVENTF_ALTKEY = 0x0001
KEYEVENTF_KEYUP = 0x0002
VK_MENU = 0x12

ALIAS_PROCESOS = {
    "excel": ["excel.exe", "xlmain"],
    "word": ["winword.exe", "opusapp"],
    "powerpoint": ["powerpnt.exe"],
    "chrome": ["chrome.exe"],
    "edge": ["msedge.exe"],
    "firefox": ["firefox.exe"],
    "notepad": ["notepad.exe"],
    "bloc": ["notepad.exe"],
    "notepad++": ["notepad++.exe"],
    "code": ["code.exe"],
    "vscode": ["code.exe"],
    "terminal": ["windowsterminal.exe", "openconsole.exe"],
    "explorer": ["explorer.exe"],
    "archivos": ["explorer.exe"],
}


def _normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFD", texto or "")
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", texto).strip().lower()


def _esta_oculta_dwm(hwnd: int) -> bool:
    cloaked = wintypes.DWORD(0)
    res = dwmapi.DwmGetWindowAttribute(
        hwnd, DWMWA_CLOAKED, ctypes.byref(cloaked), ctypes.sizeof(cloaked)
    )
    return res == 0 and cloaked.value != 0


def _obtener_titulo(hwnd: int) -> str:
    length = user32.GetWindowTextLengthW(hwnd)
    if length <= 0:
        return ""
    buf = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buf, length + 1)
    return buf.value.strip()


def _obtener_clase(hwnd: int) -> str:
    buf = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(hwnd, buf, 256)
    return buf.value.strip()


def _obtener_proceso(hwnd: int) -> str:
    pid = wintypes.DWORD(0)
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    if not pid.value:
        return ""
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid.value)
    if not handle:
        return ""
    try:
        size = wintypes.DWORD(260)
        buf = ctypes.create_unicode_buffer(size.value)
        if kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
            return buf.value.split("\\")[-1].lower()
        return ""
    finally:
        kernel32.CloseHandle(handle)


def listar_ventanas_abiertas(excluir_titulos=None, limite: int = 12):
    excluidos = {_normalizar(t) for t in (excluir_titulos or []) if t}
    excluidos.update({"nova", "program manager", "windows input experience"})

    ventanas = []
    vistas = set()

    def _callback(hwnd, _lparam):
        if hwnd in vistas or not user32.IsWindowVisible(hwnd):
            return True
        if _esta_oculta_dwm(hwnd):
            return True

        ex_style = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        if (ex_style & WS_EX_TOOLWINDOW) and not (ex_style & WS_EX_APPWINDOW):
            return True

        titulo = _obtener_titulo(hwnd)
        if not titulo:
            return True

        titulo_norm = _normalizar(titulo)
        if titulo_norm in excluidos or any(ex in titulo_norm for ex in ("nova voz",)):
            return True

        owner = user32.GetWindow(hwnd, 4)
        if owner and user32.IsWindowVisible(owner) and not (ex_style & WS_EX_APPWINDOW):
            return True

        vistas.add(hwnd)
        ventanas.append({
            "hwnd": hwnd,
            "titulo": titulo,
            "clase": _obtener_clase(hwnd).lower(),
            "proceso": _obtener_proceso(hwnd),
        })
        return True

    user32.EnumWindows(WNDENUMPROC(_callback), 0)
    return ventanas[:limite] if limite else ventanas


def describir_ventanas_abiertas() -> str:
    ventanas = listar_ventanas_abiertas()
    if not ventanas:
        return "No encontré ventanas abiertas visibles."
    nombres = [v["titulo"] for v in ventanas[:8]]
    if len(ventanas) > 8:
        return f"Tienes {len(ventanas)} ventanas abiertas. Algunas son: " + ", ".join(nombres) + "."
    return "Tienes abiertas: " + ", ".join(nombres) + "."


def _forzar_foco(hwnd: int) -> bool:
    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, SW_RESTORE)
    else:
        user32.ShowWindow(hwnd, SW_SHOW)

    fg_hwnd = user32.GetForegroundWindow()
    fg_tid = user32.GetWindowThreadProcessId(fg_hwnd, None) if fg_hwnd else 0
    target_tid = user32.GetWindowThreadProcessId(hwnd, None)
    my_tid = kernel32.GetCurrentThreadId()

    user32.keybd_event(VK_MENU, 0, KEYEVENTF_ALTKEY, 0)
    user32.keybd_event(VK_MENU, 0, KEYEVENTF_ALTKEY | KEYEVENTF_KEYUP, 0)

    attached_fg = False
    attached_target = False
    try:
        if fg_tid and fg_tid != my_tid:
            attached_fg = bool(user32.AttachThreadInput(my_tid, fg_tid, True))
        if target_tid and target_tid != my_tid and target_tid != fg_tid:
            attached_target = bool(user32.AttachThreadInput(my_tid, target_tid, True))

        user32.BringWindowToTop(hwnd)
        ok = bool(user32.SetForegroundWindow(hwnd))
        if not ok:
            user32.SetActiveWindow(hwnd)
        return True
    finally:
        if attached_fg:
            user32.AttachThreadInput(my_tid, fg_tid, False)
        if attached_target:
            user32.AttachThreadInput(my_tid, target_tid, False)


def enfocar_ventana(objetivo: str):
    obj_norm = _normalizar(objetivo)
    if not obj_norm:
        return None

    obj_limpio = re.sub(r"\b(la|el|ventana|ventanas|de|del|programa|aplicacion|app)\b", " ", obj_norm)
    obj_limpio = re.sub(r"\s+", " ", obj_limpio).strip() or obj_norm

    pistas = [obj_limpio]
    for clave, valores in ALIAS_PROCESOS.items():
        if clave in obj_limpio:
            pistas.extend(valores)

    ventanas = listar_ventanas_abiertas(limite=0)

    for v in ventanas:
        for p in pistas:
            if p.endswith(".exe") and v["proceso"] == p:
                _forzar_foco(v["hwnd"])
                return v
            if not p.endswith(".exe") and len(p) >= 4 and p in v["clase"]:
                _forzar_foco(v["hwnd"])
                return v

    for v in ventanas:
        titulo_norm = _normalizar(v["titulo"])
        if obj_limpio in titulo_norm or any(p in titulo_norm for p in pistas if not p.endswith(".exe")):
            _forzar_foco(v["hwnd"])
            return v

    return None