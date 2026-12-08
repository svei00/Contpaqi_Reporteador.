"""Panel de las pólizas del periodo: ejercicio y mes."""

import tkinter as tk

from reportes.catalogos_nomina import NOMBRES_MESES
from ui.tema import C


class FiltroPolizas:
    """Parte de App; no se usa por separado."""

    def _construir_panel_polizas(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        # Por omisión el mes anterior: es el que se está capturando y revisando.
        ejercicio, mes = self._mes_anterior_al_actual()
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 0)
        self.polizas_ejercicio_combo = self._crear_combo_de_filtro(
            panel, 0, self._update_default_filename, ancho=12, valores=[str(ejercicio)])
        self.polizas_ejercicio_combo.set(str(ejercicio))
        self._crear_etiqueta_de_filtro(panel, "Periodo:", 1)
        self.polizas_periodo_combo = self._crear_combo_de_filtro(
            panel, 1, self._update_default_filename, ancho=16, valores=NOMBRES_MESES)
        self.polizas_periodo_combo.current(mes - 1)
        self._crear_nota_de_filtro(
            panel, "En rojo, lo que no cuadra o repite folio; en amarillo, lo que está sin afectar o sin UUID.", 2)
        return panel

    def _periodo_de_polizas_elegido(self):
        """(ejercicio, periodo) de los combos."""
        return int(self.polizas_ejercicio_combo.get()), max(self.polizas_periodo_combo.current(), 0) + 1

    def _opciones_de_polizas(self):
        ejercicio, periodo = self._periodo_de_polizas_elegido()
        return {"ejercicio": ejercicio, "periodo": periodo}

    def _ofrecer_ejercicios_en_polizas(self, valores: list[str]):
        """Los ejercicios de la empresa contable elegida (los lee el panel de la balanza)."""
        self.polizas_ejercicio_combo["values"] = valores
        if valores and self.polizas_ejercicio_combo.get() not in valores:
            self.polizas_ejercicio_combo.set(valores[0])
