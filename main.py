import sys
import time
from pathlib import Path
import winsound
import speech_recognition as sr
import acciones
import cerebro
from oido import OidoHibrido, hay_internet

NOMBRE_ASISTENTE = "nova"
VENTANA_SEGUIMIENTO_SEG = 6.0  # Segundos que espera tras responder por si hay otra pregunta
MAX_REPREGUNTAS = 3           # Máximo de turnos seguidos antes de volver a esperar "Oye Nova"
PALABRAS_FIN = ("listo", "nada más", "nada mas", "eso es todo", "gracias", "chao", "adiós", "adios")


def _resolver_ruta_modelo(nombre_carpeta="modelo_es"):
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).resolve().parent
    candidata = base / nombre_carpeta
    return str(candidata) if candidata.exists() else nombre_carpeta


def _esperar_fin_de_voz(timeout_max=30.0):
    """Espera a que termine de hablar antes de abrir el micrófono para no captar su propia voz."""
    inicio = time.time()
    while getattr(acciones, "_hablando", False):
        if time.time() - inicio > timeout_max:
            break
        time.sleep(0.05)


def _es_cierre_charla(texto):
    limpio = cerebro.limpiar_texto(texto)
    if not limpio:
        return False
    return any(limpio == p or limpio.startswith(p + " ") for p in PALABRAS_FIN)


def _escuchar_repregunta(oido, modo_online, segundos=VENTANA_SEGUIMIENTO_SEG):
    """Escucha unos segundos sin exigir 'Oye Nova' para permitir repreguntas naturales."""
    if not modo_online:
        return "", False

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
            texto = recon.recognize_google(audio, language="es-CL")
            limpio = texto.lower().strip()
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

    if estado == "salir":
        return modo_online, "salir"
    if estado == "offline":
        acciones.hablar("Cambiado a modo sin internet.")
        return False, "fin_seguimiento"
    if estado == "online":
        if hay_internet():
            acciones.hablar("Cambiado a modo en línea.")
            return True, "fin_seguimiento"
        acciones.hablar("No hay conexión a internet disponible.")
        return modo_online, "fin_seguimiento"

    return modo_online, "continuar"


def _bucle_principal():
    oido = OidoHibrido(
        ruta_modelo=_resolver_ruta_modelo("modelo_es"),
        palabras_activacion=[f"oye {NOMBRE_ASISTENTE}", f"hola {NOMBRE_ASISTENTE}", NOMBRE_ASISTENTE]
    )
    modo_online = hay_internet()

    estado_red = "en línea" if modo_online else "sin internet"
    acciones.hablar(
        f"Asistente {NOMBRE_ASISTENTE} listo en modo {estado_red}. Di oye {NOMBRE_ASISTENTE} cuando me necesites."
    )

    while True:
        # 1. Espera en silencio hasta escuchar su nombre
        oido.esperar_activacion()
        acciones.detener_voz()

        # 2. Una vez despierto, escucha la orden
        orden, fallo_red = oido.escuchar(modo_online=modo_online)

        if fallo_red and modo_online:
            modo_online = False
            acciones.hablar("Se perdió la conexión. Cambiando a modo sin internet. Repite tu orden.")
            continue

        if not orden:
            # Pitido grave: avisa que no escuchó ninguna orden y vuelve a dormir
            winsound.Beep(400, 180)
            continue

        if _es_cierre_charla(orden):
            acciones.hablar("De acuerdo, aquí quedo.")
            continue

        modo_online, senal = _ejecutar_turno(oido, orden, modo_online)
        if senal == "salir":
            return "salir"
        if senal == "fin_seguimiento":
            continue

        # 3. Ventana corta de conversación seguida sin repetir "Oye Nova"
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
                acciones.hablar("Listo.")
                break

            for palabra in oido.palabras_activacion:
                if seguimiento.startswith(palabra + " "):
                    seguimiento = seguimiento[len(palabra):].strip()
                    break

            modo_online, senal_seg = _ejecutar_turno(oido, seguimiento, modo_online)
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
                acciones.hablar("Ocurrió un inconveniente técnico. Reiniciando escucha en 3 segundos.", esperar=True)
            except Exception:
                pass
            time.sleep(3)


if __name__ == "__main__":
    iniciar()
