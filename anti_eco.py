import re
import threading
import time


class GuardiaAntiEco:
    def __init__(self, cooldown_seg: float = 0.65, ventana_seg: float = 8.0):
        self.cooldown_seg = cooldown_seg
        self.ventana_seg = ventana_seg
        self._lock = threading.Lock()
        self._hablando = False
        self._fin_habla_ts = 0.0
        self._ultimas_frases = []

    @staticmethod
    def _normalizar(texto: str) -> str:
        t = (texto or "").lower()
        t = re.sub(r"[^a-z0-9áéíóúüñ\s]", " ", t)
        t = re.sub(r"\s+", " ", t).strip()
        return t

    def iniciar_habla(self, texto: str = ""):
        with self._lock:
            self._hablando = True
            norm = self._normalizar(texto)
            if norm:
                self._ultimas_frases.append((time.monotonic(), norm))
                self._ultimas_frases = self._ultimas_frases[-8:]

    def terminar_habla(self):
        with self._lock:
            self._hablando = False
            self._fin_habla_ts = time.monotonic()

    def debe_ignorar_audio(self) -> bool:
        with self._lock:
            if self._hablando:
                return True
            return (time.monotonic() - self._fin_habla_ts) < self.cooldown_seg

    def es_eco_texto(self, transcripcion: str) -> bool:
        norm = self._normalizar(transcripcion)
        if not norm:
            return False
        ahora = time.monotonic()
        with self._lock:
            activas = [(ts, f) for ts, f in self._ultimas_frases if (ahora - ts) <= self.ventana_seg]
            self._ultimas_frases = activas
            palabras_in = set(norm.split())
            for _, frase in activas:
                if norm == frase or norm in frase or frase in norm:
                    return True
                palabras_tts = set(frase.split())
                if len(palabras_in) >= 2 and palabras_tts:
                    overlap = len(palabras_in & palabras_tts) / len(palabras_in)
                    if overlap >= 0.75:
                        return True
        return False
