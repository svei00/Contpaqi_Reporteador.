"""Panel del comparativo de periodos (tiene sus propios combos)."""

import datetime
import tkinter as tk

from config import perfiles
from reportes import catalogos_nomina
from reportes.predefinidos.comparativo_periodos import UMBRAL_POR_OMISION_PORCENTAJE
from ui.constantes import OpcionesInvalidasError
from ui.tema import C


class FiltroComparativo:
    """Parte de App; no se usa por separado."""

    # ---- panel del COMPARATIVO: tipo, ejercicio, periodo A, periodo B y umbral ----
    def _construir_panel_comparativo(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Tipo de periodo:", 0)
        self.comparativo_tipo_combo = self._crear_combo_de_filtro(panel, 0, self._al_elegir_tipo_comparativo)
        tk.Label(panel, text="  los dos periodos deben ser del mismo tipo", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=0, column=2, sticky="w")
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 1)
        self.comparativo_ejercicio_combo = self._crear_combo_de_filtro(panel, 1, self._al_elegir_ejercicio_comparativo, ancho=12)
        self._crear_etiqueta_de_filtro(panel, "Periodo A:", 2)
        self.comparativo_periodo_a_combo = self._crear_combo_de_filtro(panel, 2, self._update_default_filename, ancho=40)
        self._crear_etiqueta_de_filtro(panel, "Periodo B:", 3)
        self.comparativo_periodo_b_combo = self._crear_combo_de_filtro(panel, 3, self._update_default_filename, ancho=40)
        self._crear_etiqueta_de_filtro(panel, "Umbral de variación %:", 4)
        self.comparativo_umbral_entry = self._crear_entrada_de_filtro(panel, 8)
        self.comparativo_umbral_entry.insert(0, f"{UMBRAL_POR_OMISION_PORCENTAJE:g}")
        self.comparativo_umbral_entry.grid(row=4, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  se resaltan en rojo las variaciones mayores a este porcentaje", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=4, column=2, sticky="w")
        return panel

    @staticmethod
    def _periodo_del_combo(combo, periodos):
        """Fila (Series) del periodo elegido en un combo de periodos, o None si todavía no hay."""
        posicion = combo.current()
        if periodos is None or posicion < 0 or posicion >= len(periodos):
            return None
        return periodos.iloc[posicion]

    def _opciones_de_comparativo(self):
        id_tipo = self._id_del_tipo_en_combo(self.comparativo_tipo_combo)
        if id_tipo is None:
            raise OpcionesInvalidasError("Elige el tipo de periodo del comparativo (Paso 4). Los tipos vienen de ContpaqI.")
        periodo_a = self._periodo_del_combo(self.comparativo_periodo_a_combo, self._periodos_comparativo)
        periodo_b = self._periodo_del_combo(self.comparativo_periodo_b_combo, self._periodos_comparativo)
        if periodo_a is None or periodo_b is None:
            raise OpcionesInvalidasError("Elige los dos periodos del comparativo (Periodo A y Periodo B, Paso 4). "
                                         "Si las listas están vacías, espera a que carguen o revisa el ejercicio.")
        if int(periodo_a["IdPeriodo"]) == int(periodo_b["IdPeriodo"]):
            raise OpcionesInvalidasError("El Periodo A y el Periodo B son el mismo; elige dos periodos distintos para compararlos (Paso 4).")
        umbral = self._leer_numero_de_filtro(self.comparativo_umbral_entry, "el umbral de variación", 0, 100000, "20")
        return {"id_tipo_periodo": id_tipo, "id_periodo_a": int(periodo_a["IdPeriodo"]),
                "id_periodo_b": int(periodo_b["IdPeriodo"]), "umbral_porcentaje": umbral}

    def _memoria_de_comparativo(self, opciones):
        return {"ultimo_tipo_periodo": opciones["id_tipo_periodo"], "comparativo_umbral_porcentaje": opciones["umbral_porcentaje"]}

    def _restaurar_memoria_de_comparativo(self, servidor, base_de_datos):
        umbral = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("comparativo_umbral_porcentaje")
        self.comparativo_umbral_entry.delete(0, tk.END)
        self.comparativo_umbral_entry.insert(0, f"{umbral if umbral is not None else UMBRAL_POR_OMISION_PORCENTAJE:g}")

    def _asegurar_catalogos_del_comparativo(self):
        """El comparativo carga sus ejercicios y periodos solo cuando su reporte está elegido (no gasta consultas
        si nadie lo usa). Llamarlo al elegir el reporte y al terminar de cargar los tipos de periodo de la empresa."""
        if self._reporte_id != "comparativo_periodos" or self._tipos_periodo is None:
            return
        if self.comparativo_tipo_combo.get() or not len(self._tipos_periodo):
            return
        servidor, base_de_datos = self.server_combo.get().strip(), self._obtener_base_de_datos_elegida()
        self.comparativo_tipo_combo.current(self._posicion_del_tipo_recordado(servidor, base_de_datos))
        self._al_elegir_tipo_comparativo()

    def _al_elegir_tipo_comparativo(self):
        """Tipo elegido en el comparativo: trae sus ejercicios (años) en un hilo."""
        id_tipo = self._id_del_tipo_en_combo(self.comparativo_tipo_combo)
        if id_tipo is None:
            return
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        numero = self._nueva_solicitud("ejercicios_comparativo")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_ejercicios(datos, base_de_datos, id_tipo),
            lambda ejercicios: self._ejercicios_del_comparativo_listos(numero, ejercicios),
            "cargar los ejercicios del comparativo",
        )

    def _ejercicios_del_comparativo_listos(self, numero, ejercicios):
        if not self._solicitud_vigente("ejercicios_comparativo", numero):
            return
        self.comparativo_ejercicio_combo["values"] = [str(e) for e in ejercicios]
        self._vaciar_combos_del_comparativo()
        if not ejercicios:
            self.comparativo_ejercicio_combo.set("")
            self._update_default_filename()
            return
        hoy = datetime.date.today().year
        self.comparativo_ejercicio_combo.current(ejercicios.index(hoy) if hoy in ejercicios else 0)
        self._al_elegir_ejercicio_comparativo()

    def _vaciar_combos_del_comparativo(self):
        self._periodos_comparativo = None
        for combo in (self.comparativo_periodo_a_combo, self.comparativo_periodo_b_combo):
            combo["values"] = ()
            combo.set("")

    def _al_elegir_ejercicio_comparativo(self):
        """Ejercicio elegido en el comparativo: trae los periodos del tipo+año en un hilo."""
        id_tipo, ejercicio = self._id_del_tipo_en_combo(self.comparativo_tipo_combo), self.comparativo_ejercicio_combo.get().strip()
        if id_tipo is None or not ejercicio:
            return
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        numero = self._nueva_solicitud("periodos_comparativo")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_periodos(datos, base_de_datos, id_tipo, int(ejercicio)),
            lambda periodos: self._periodos_del_comparativo_listos(numero, periodos),
            "cargar los periodos del comparativo",
        )

    def _periodos_del_comparativo_listos(self, numero, periodos):
        """Llena A y B: B arranca en el periodo sugerido (el último que ya inició) y A en el anterior."""
        if not self._solicitud_vigente("periodos_comparativo", numero):
            return
        self._periodos_comparativo = periodos
        for combo in (self.comparativo_periodo_a_combo, self.comparativo_periodo_b_combo):
            combo["values"] = list(periodos["Etiqueta"])
        sugerido = catalogos_nomina.periodo_sugerido(periodos)
        if sugerido is not None:
            posicion_b = list(periodos["IdPeriodo"]).index(sugerido)
            self.comparativo_periodo_b_combo.current(posicion_b)
            self.comparativo_periodo_a_combo.current(max(posicion_b - 1, 0))
        self._update_default_filename()
