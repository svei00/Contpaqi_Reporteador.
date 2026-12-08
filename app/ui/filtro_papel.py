"""Panel de «Para el papel de trabajo»: ejercicio y mes."""

import tkinter as tk

from reportes.catalogos_nomina import NOMBRES_MESES
from ui.tema import C


class FiltroPapel:
    """Parte de App; no se usa por separado."""

    def _construir_panel_papel(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        # Por omisión el mes anterior: es el que se está cerrando.
        ejercicio, mes = self._mes_anterior_al_actual()
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 0)
        self.papel_ejercicio_combo = self._crear_combo_de_filtro(
            panel, 0, self._update_default_filename, ancho=12, valores=[str(ejercicio)])
        self.papel_ejercicio_combo.set(str(ejercicio))
        self._crear_etiqueta_de_filtro(panel, "Periodo:", 1)
        self.papel_periodo_combo = self._crear_combo_de_filtro(
            panel, 1, self._update_default_filename, ancho=16, valores=NOMBRES_MESES)
        self.papel_periodo_combo.current(mes - 1)
        self._crear_nota_de_filtro(
            panel, "La primera hoja del Excel dice qué se pega y en qué celda del papel.", 2)
        return panel

    def _periodo_del_papel_elegido(self):
        """(ejercicio, periodo) de los combos."""
        return int(self.papel_ejercicio_combo.get()), max(self.papel_periodo_combo.current(), 0) + 1

    def _opciones_del_papel(self):
        ejercicio, periodo = self._periodo_del_papel_elegido()
        return {"ejercicio": ejercicio, "periodo": periodo}

    def _ofrecer_ejercicios_en_papel(self, valores: list[str]):
        """Los ejercicios de la empresa contable elegida (los lee el panel de la balanza)."""
        self.papel_ejercicio_combo["values"] = valores
        if valores and self.papel_ejercicio_combo.get() not in valores:
            self.papel_ejercicio_combo.set(valores[0])
