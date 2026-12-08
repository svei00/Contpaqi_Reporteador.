"""Panel de la balanza de comprobación: ejercicio, periodo y comparación opcional con CONTPAQi."""

import os
import tkinter as tk
from tkinter import filedialog, messagebox

from acceso_datos.conexion import abrir_conexion
from reportes.catalogos_nomina import NOMBRES_MESES
from reportes.datasets.saldos_contables import listar_ejercicios
from reportes.predefinidos.balanza_comprobacion import (MENSAJE_MISMO_ARCHIVO, pisaria_un_archivo_ajeno,
                                                        son_el_mismo_archivo)
from ui.constantes import PASO_REPORTE, OpcionesInvalidasError
from ui.tema import C


def _leer_ejercicios(datos, base_de_datos):
    conexion = abrir_conexion(datos, base_de_datos)
    try:
        return listar_ejercicios(conexion)
    finally:
        conexion.close()


class FiltroBalanza:
    """Parte de App; no se usa por separado."""

    def _construir_panel_balanza(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        # Por omisión el mes anterior: la balanza se saca con el mes ya cerrado.
        ejercicio, mes = self._mes_anterior_al_actual()
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 0)
        self.balanza_ejercicio_combo = self._crear_combo_de_filtro(
            panel, 0, self._update_default_filename, ancho=12, valores=[str(ejercicio)])
        self.balanza_ejercicio_combo.set(str(ejercicio))
        self._crear_etiqueta_de_filtro(panel, "Periodo:", 1)
        self.balanza_periodo_combo = self._crear_combo_de_filtro(
            panel, 1, self._update_default_filename, ancho=16, valores=NOMBRES_MESES)
        self.balanza_periodo_combo.current(mes - 1)

        self._crear_etiqueta_de_filtro(panel, "Comparar con:", 2)
        fila = tk.Frame(panel, bg=C["card"])
        fila.grid(row=2, column=1, sticky="w", pady=3)
        self._balanza_comparar_var = tk.StringVar()
        self._crear_entrada_de_filtro(fila, 46, self._balanza_comparar_var).pack(side="left")
        self._mk_btn(fila, "\U0001f4c1 Examinar", self._elegir_balanza_de_contpaqi, "ghost").pack(side="left", padx=(6, 0))
        self._crear_nota_de_filtro(
            panel, "Opcional: el Excel de la balanza que exportaste de CONTPAQi. Se compara al centavo.", 3)
        return panel

    def _elegir_balanza_de_contpaqi(self):
        ruta = filedialog.askopenfilename(title="Balanza exportada de CONTPAQi",
                                          filetypes=[("Excel", "*.xlsx"), ("Todos los archivos", "*.*")])
        if ruta:
            self._balanza_comparar_var.set(os.path.normpath(ruta))

    def _periodo_de_balanza_elegido(self):
        """(ejercicio, periodo) de los combos."""
        return int(self.balanza_ejercicio_combo.get()), max(self.balanza_periodo_combo.current(), 0) + 1

    def _opciones_de_balanza(self):
        ejercicio, periodo = self._periodo_de_balanza_elegido()
        ruta_salida = self.file_entry.get().strip()
        ruta_comparar = self._balanza_comparar_var.get().strip() or None
        # Antes de preguntar por el reemplazo: este caso no se permite ni diciendo que sí.
        if ruta_comparar and ruta_salida and son_el_mismo_archivo(ruta_comparar, ruta_salida):
            raise OpcionesInvalidasError(MENSAJE_MISMO_ARCHIVO)
        reemplazar = False
        # El nombre sugerido es el mismo que usa CONTPAQi: no pisar su exportación sin preguntar.
        if pisaria_un_archivo_ajeno(ruta_salida):
            reemplazar = messagebox.askyesno(
                "¿Reemplazar el archivo?",
                f"Ya existe:\n{ruta_salida}\n\nNo lo generó este programa (parece la exportación de CONTPAQi).\n"
                "¿Reemplazarlo?", default="no", icon="warning")
            if not reemplazar:
                raise OpcionesInvalidasError("No se reemplazó nada. Cambia el nombre o la carpeta (Paso 5).")
        return {"ejercicio": ejercicio, "periodo": periodo, "reemplazar": reemplazar,
                "ruta_comparar": ruta_comparar}

    def _cargar_ejercicios_contables(self):
        """Empresa contable elegida: llena el combo con sus ejercicios (y olvida el Excel de otra empresa)."""
        self._balanza_comparar_var.set("")
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        self._ejecutar_en_hilo(lambda: _leer_ejercicios(datos, base_de_datos), self._ejercicios_contables_listos,
                               "cargar los ejercicios")

    def _ejercicios_contables_listos(self, ejercicios):
        valores = [str(e) for e in ejercicios]
        self.balanza_ejercicio_combo["values"] = valores
        if valores and self.balanza_ejercicio_combo.get() not in valores:
            self.balanza_ejercicio_combo.set(valores[0])
        self._ofrecer_ejercicios_en_polizas(valores)
        self._ofrecer_ejercicios_en_papel(valores)
        self._update_default_filename()
        self._set_step(PASO_REPORTE)
