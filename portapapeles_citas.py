from dataclasses import dataclass, field


@dataclass
class EstadoCita:
    historial: list = field(default_factory=list)
    indice_inicio: int = None
    indice_fin: int = None
    texto_seleccionado: str = ""

    def registrar_fragmento(self, texto: str):
        limpio = (texto or "").strip()
        if limpio:
            self.historial.append(limpio)

    def marcar_inicio(self, offset_retroceso: int = 0):
        if not self.historial:
            return None
        idx = max(0, len(self.historial) - 1 - offset_retroceso)
        self.indice_inicio = idx
        self.indice_fin = None
        return self.historial[idx]

    def marcar_fin(self, offset_retroceso: int = 0):
        if not self.historial or self.indice_inicio is None:
            return None
        idx = max(self.indice_inicio, len(self.historial) - 1 - offset_retroceso)
        self.indice_fin = idx
        self.texto_seleccionado = " ".join(
            self.historial[self.indice_inicio : self.indice_fin + 1]
        )
        return self.texto_seleccionado

    def ajustar_inicio(self, delta: int):
        if self.indice_inicio is None or self.indice_fin is None:
            return None
        nuevo = max(0, min(self.indice_fin, self.indice_inicio + delta))
        self.indice_inicio = nuevo
        self.texto_seleccionado = " ".join(
            self.historial[self.indice_inicio : self.indice_fin + 1]
        )
        return self.texto_seleccionado
