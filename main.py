import re
import sys
import time
from pathlib import Path
import winsound
import speech_recognition as sr
import acciones
import cerebro
from anti_eco import GuardiaAntiEco
from oido import OidoHibrido, hay_internet

NOMBRE_ASISTENTE = "nova"
VENTANA_SEGUIMIENTO_SEG = 6.0   # Segundos que espera tras responder por si hay otra pregunta
MAX_REPREGUNTAS = 3            # Máximo de turnos seguidos antes de volver a esperar "Oye Nova"
EXIGIR_WAKE_EN_SEGUIMIENTO = True  # Evita bucles por eco tras respuestas largas
PALABRAS_FIN = ("listo", "nada más", "nada mas", "eso es todo", "gracias", "chao", "adiós", "adios")

WAKE_RE = re.compile(r"\b(?:oye\s+nova|hola\s+nova|nova)\b", re.IGNORECASE)
guardia_eco = GuardiaAntiEco(cooldown_seg=1.8, ventana_seg=12.0)


def _resolver_ruta_modelo(nombre_carpeta="modelo_es"):
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).resolve().parent
    candidata = base / nombre_carpeta
    return str(candidata) if candidata.exists() else nombre_carpeta


def _esperar_fin_de_voz(timeout_max=300.0):
    """Espera a que termine de hablar y el cooldown anti-eco antes de abrir el micrófono."""
    inicio = time.monotonic()
    while getattr(acciones, "_hablando", False) or guardia_eco.debe_ignorar_audio():
        if timeout_max is not None and (time.monotonic() - inicio) > timeout_max:
            break
        time.sleep(0.05)


def _hablar_seguro(texto, esperar=True, timeout_voz=300.0):
    if not texto:
        return
    guardia_eco.iniciar_habla(texto)
    try:
        acciones.hablar(texto, esperar=True if esperar is None else esperar)
        if esperar:
            inicio = time.monotonic()
            while getattr(acciones, "_hablando", False):
                if timeout_voz is not None and (time.monotonic() - inicio) > timeout_voz:
                    break
                time.sleep(0.05)
    finally:
        guardia_eco.terminar_habla()


def _es_cierre_charla(texto):
    limpio = cerebro.limpiar_texto(texto)
    if not limpio:
        return False
    return any(limpio == p or limpio.startswith(p + " ") for p in PALABRAS_FIN)


def _tiene_wake_word(texto):
    return bool(WAKE_RE.search(texto or ""))


def _quitar_wake_word(texto, palabras_activacion=None):
    limpio = (texto or "").strip()
    if not limpio:
        return ""
    limpio = WAKE_RE.sub("", limpio, count=1).strip(" ,.:;!?¿¡-")
    if palabras_activacion:
        lower = limpio.lower()
        for palabra in palabras_activacion:
            pref = palabra.lower() + " "
            if lower.startswith(pref):
                limpio = limpio[len(pref):].strip(" ,.:;!?¿¡-")
                break
    return limpio


def _escuchar_repregunta(oido, modo_online, segundos=VENTANA_SEGUIMIENTO_SEG):
    """Escucha una repregunta respetando bloqueo TTS, anti-eco y wake word si está activa."""
    if not modo_online:
        return "", False

    _esperar_fin_de_voz()

    recon = oido.reconocedor_online
    print(f"[SEGUIMIENTO] Escuchando {segundos:.0f}s por si tienes otra pregunta...")
    try:
        with sr.Microphone() as fuente:
            if not getattr(oido, "_calibrado", False):
                recon.adjust_for_ambient_noise(fuente, duration=1.0)
                if recon.energy_threshold < 250:
                    recon.energy_threshold = 250
                oido._calibrado = True

            audio = recon.listen(fuente, timeout=segundos, phrase_time_limit=14)
            if getattr(acciones, "_hablando", False) or guardia_eco.debe_ignorar_audio():
                return "", False
            texto = recon.recognize_google(audio, language="es-CL")
            limpio = texto.lower().strip()
            if guardia_eco.es_eco_texto(limpio):
                print(f"[ANTI-ECO] Ignorada repregunta eco: {limpio}")
                return "", False
            if EXIGIR_WAKE_EN_SEGUIMIENTO and not _tiene_wake_word(limpio):
                print(f"[WAKE] Ignorada repregunta sin palabra de activación: {limpio}")
                return "", False
            print(f"Usuario (Seguimiento): {limpio}")
            return limpio, False
    except sr.WaitTimeoutError:
        return "", False
    except sr.UnknownValueError:
        return "", False
    except sr.RequestError:
        return "", True
    except Exception as e:
        print(f"[Aviso seguimiento]: {e}")
        return "", False


def _ejecutar_turno(oido, orden, modo_online):
    """Procesa una orden y devuelve (nuevo_modo_online, accion_especial)."""
    estado = cerebro.procesar_comando(orden, modo_online=modo_online)
    _esperar_fin_de_voz()

    if estado == "salir":
        return modo_online, "salir"
    if estado == "offline":
        _hablar_seguro("Cambiado a modo sin internet.")
        return False, "fin_seguimiento"
    if estado == "online":
        if hay_internet():
            _hablar_seguro("Cambiado a modo en línea.")
            return True, "fin_seguimiento"
        _hablar_seguro("No hay conexión a internet disponible.")
        return modo_online, "fin_seguimiento"

    return modo_online, "continuar"


def _bucle_principal():
    palabras_wake = [f"oye {NOMBRE_ASISTENTE}", f"hola {NOMBRE_ASISTENTE}", NOMBRE_ASISTENTE]
    oido = OidoHibrido(
        ruta_modelo=_resolver_ruta_modelo("modelo_es"),
        palabras_activacion=palabras_wake,
    )
    modo_online = hay_internet()

    estado_red = "en línea" if modo_online else "sin internet"
    _hablar_seguro(
        f"Asistente {NOMBRE_ASISTENTE} listo en modo {estado_red}. Di oye {NOMBRE_ASISTENTE} cuando me necesites."
    )

    while True:
        # 1. Espera en silencio hasta escuchar su nombre (evitando eco inmediato)
        _esperar_fin_de_voz()
        oido.esperar_activacion()
        acciones.detener_voz()
        _esperar_fin_de_voz()

        # 2. Una vez despierto, escucha la orden
        orden, fallo_red = oido.escuchar(modo_online=modo_online)

        if fallo_red and modo_online:
            modo_online = False
            _hablar_seguro("Se perdió la conexión. Cambiando a modo sin internet. Repite tu orden.")
            continue

        if not orden:
            winsound.Beep(400, 180)
            continue

        if guardia_eco.es_eco_texto(orden):
            print(f"[ANTI-ECO] Ignorada orden eco: {orden}")
            continue

        if _es_cierre_charla(orden):
            _hablar_seguro("De acuerdo, aquí quedo.")
            continue

        orden_limpia = _quitar_wake_word(orden, palabras_wake) or orden

        modo_online, senal = _ejecutar_turno(oido, orden_limpia, modo_online)
        if senal == "salir":
            return "salir"
        if senal == "fin_seguimiento":
            continue

        # 3. Ventana corta de conversación seguida
        _esperar_fin_de_voz()
        repreguntas = 0
        while repreguntas < MAX_REPREGUNTAS:
            seguimiento, fallo_seg = _escuchar_repregunta(oido, modo_online=modo_online)
            if fallo_seg and modo_online:
                modo_online = False
                break
            if not seguimiento:
                break
            if _es_cierre_charla(seguimiento):
                _hablar_seguro("Listo.")
                break

            seguimiento_limpio = _quitar_wake_word(seguimiento, palabras_wake) or seguimiento

            modo_online, senal_seg = _ejecutar_turno(oido, seguimiento_limpio, modo_online)
            if senal_seg == "salir":
                return "salir"
            if senal_seg == "fin_seguimiento":
                break

            _esperar_fin_de_voz()
            repreguntas += 1


def iniciar():
    while True:
        try:
            resultado = _bucle_principal()
            if resultado == "salir":
                break
        except KeyboardInterrupt:
            break
        except Exception as e:
            print(f"[Error crítico recuperado en Nova]: {e}")
            try:
                _hablar_seguro("Ocurrió un inconveniente técnico. Reiniciando escucha en 3 segundos.", esperar=True)
            except Exception:
                pass
            time.sleep(3)


if __name__ == "__main__":
    iniciar()