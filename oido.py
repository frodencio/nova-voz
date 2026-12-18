import json
import os
import socket
import unicodedata
import winsound
import pyaudio
import speech_recognition as sr
from vosk import Model, KaldiRecognizer, SetLogLevel

SetLogLevel(-1)

def hay_internet(timeout=1.5):
    try:
        socket.create_connection(("8.8.8.8", 53), timeout=timeout).close()
        return True
    except OSError:
        return False

def limpiar_texto(texto):
    texto = texto.lower().strip()
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )

class OidoHibrido:
    def __init__(self, ruta_modelo="modelo_es", palabras_activacion=None):
        self.reconocedor_online = sr.Recognizer()
        self.reconocedor_online.pause_threshold = 1.2
        self.reconocedor_online.non_speaking_duration = 0.6
        self.reconocedor_online.phrase_threshold = 0.25
        self.reconocedor_online.dynamic_energy_threshold = True
        self._calibrado = False

        self.modelo_vosk = None
        self.palabras_activacion = palabras_activacion or ["oye nova", "hola nova", "nova"]

        if os.path.exists(ruta_modelo):
            print("Cargando modelo de voz offline (Vosk)...")
            self.modelo_vosk = Model(ruta_modelo)
        else:
            print("Aviso: No se encontro 'modelo_es'. Se requiere para la palabra de activacion.")

    def esperar_activacion(self):
        if not self.modelo_vosk:
            return True

        gramatica = json.dumps(self.palabras_activacion + ["[unk]"])
        rec = KaldiRecognizer(self.modelo_vosk, 16000, gramatica)

        pa = pyaudio.PyAudio()
        stream = pa.open(format=pyaudio.paInt16, channels=1, rate=16000, input=True, frames_per_buffer=4000)
        stream.start_stream()
        print(f"\n[EN ESPERA] Di '{self.palabras_activacion[0]}' para activar...")

        try:
            while True:
                data = stream.read(4000, exception_on_overflow=False)
                if rec.AcceptWaveform(data):
                    res = json.loads(rec.Result())
                    texto = res.get("text", "")
                    if any(palabra in texto for palabra in self.palabras_activacion):
                        winsound.Beep(600, 120)
                        winsound.Beep(900, 150)
                        return True
        finally:
            stream.stop_stream()
            stream.close()
            pa.terminate()

    def escuchar(self, modo_online=True):
        if modo_online:
            return self._escuchar_online()
        return self._escuchar_offline(), False

    def _escuchar_online(self):
        with sr.Microphone() as fuente:
            if not self._calibrado:
                print("[AUDIO] Calibrando ruido ambiente inicial...")
                self.reconocedor_online.adjust_for_ambient_noise(fuente, duration=1.0)
                if self.reconocedor_online.energy_threshold < 250:
                    self.reconocedor_online.energy_threshold = 250
                self._calibrado = True

            print("[ONLINE] Escuchando orden...")
            try:
                audio = self.reconocedor_online.listen(fuente, timeout=6, phrase_time_limit=14)
                texto = self.reconocedor_online.recognize_google(audio, language="es-CL")
                print(f"Usuario (Online): {texto}")
                return texto.lower().strip(), False
            except (sr.WaitTimeoutError, sr.UnknownValueError):
                return "", False
            except sr.RequestError:
                return "", True

    def _escuchar_offline(self):
        if not self.modelo_vosk:
            return ""

        rec = KaldiRecognizer(self.modelo_vosk, 16000)
        pa = pyaudio.PyAudio()
        stream = pa.open(format=pyaudio.paInt16, channels=1, rate=16000, input=True, frames_per_buffer=4000)
        stream.start_stream()
        print("[OFFLINE] Escuchando orden...")

        partes_texto = []
        bloques_silencio = 0
        ya_empezo_a_hablar = False

        try:
            for _ in range(0, 56):
                data = stream.read(4000, exception_on_overflow=False)
                if rec.AcceptWaveform(data):
                    res = json.loads(rec.Result())
                    fragmento = res.get("text", "").strip()
                    if fragmento:
                        partes_texto.append(fragmento)
                        ya_empezo_a_hablar = True
                        bloques_silencio = 0
                    elif ya_empezo_a_hablar:
                        bloques_silencio += 1
                else:
                    parcial = json.loads(rec.PartialResult()).get("partial", "").strip()
                    if parcial:
                        ya_empezo_a_hablar = True
                        bloques_silencio = 0
                    elif ya_empezo_a_hablar:
                        bloques_silencio += 1

                if ya_empezo_a_hablar and bloques_silencio >= 5:
                    break

            res_final = json.loads(rec.FinalResult())
            ultimo_frag = res_final.get("text", "").strip()
            if ultimo_frag:
                partes_texto.append(ultimo_frag)
        finally:
            stream.stop_stream()
            stream.close()
            pa.terminate()

        texto_final = " ".join(partes_texto).strip()
        if texto_final:
            print(f"Usuario (Offline): {texto_final}")
            return texto_final.lower().strip()
        return ""
