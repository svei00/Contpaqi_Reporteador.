"""Paneles de altas y bajas y de provision."""

import datetime
import tkinter as tk

from config import perfiles
from reportes.predefinidos.altas_bajas import TIPO_AMBAS, rango_del_mes_anterior
from reportes.predefinidos.provision_aguinaldo_vacaciones import (
    DIAS_DE_AGUINALDO_POR_OMISION,
    PORCENTAJE_PRIMA_POR_OMISION)
from ui.constantes import FORMATO_DE_FECHA_EN_PANTALLA, OPCIONES_DE_TIPO_MOVIMIENTO, OpcionesInvalidasError
from ui.tema import C


class FiltroFechasYProvision:
    """Parte de App; no se usa por separado."""

    # ---- panel de FECHAS (altas y bajas): desde / hasta y qué movimientos ----
    def _construir_panel_fechas(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        # Por omisión el mes ANTERIOR completo: las altas y bajas se concilian con el IMSS ya terminado el mes.
        desde, hasta = rango_del_mes_anterior(datetime.date.today())
        self._fecha_desde_var = self._crear_variable_que_define_el_nombre(desde.strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._fecha_hasta_var = self._crear_variable_que_define_el_nombre(hasta.strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._crear_etiqueta_de_filtro(panel, "Desde:", 0)
        self._crear_entrada_de_filtro(panel, 14, self._fecha_desde_var).grid(row=0, column=1, sticky="w", pady=3)
        self._crear_etiqueta_de_filtro(panel, "Hasta:", 1)
        self._crear_entrada_de_filtro(panel, 14, self._fecha_hasta_var).grid(row=1, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  formato DD/MM/AAAA (por omisión, el mes anterior completo)", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=0, column=2, rowspan=2, sticky="w")
        self._tipo_movimiento_var = tk.StringVar(value=TIPO_AMBAS)
        self._crear_radios_de_filtro(panel, 2, "Movimientos:", OPCIONES_DE_TIPO_MOVIMIENTO, self._tipo_movimiento_var,
                                     self._update_default_filename)
        return panel

    def _opciones_de_fechas(self):
        desde = self._leer_fecha_de_filtro(self._fecha_desde_var.get(), "la fecha inicial (Desde)")
        hasta = self._leer_fecha_de_filtro(self._fecha_hasta_var.get(), "la fecha final (Hasta)")
        if desde > hasta:
            raise OpcionesInvalidasError(
                f"La fecha inicial ({desde:{FORMATO_DE_FECHA_EN_PANTALLA}}) es posterior a la final "
                f"({hasta:{FORMATO_DE_FECHA_EN_PANTALLA}}). Intercámbialas (Paso 4).")
        return {"fecha_desde": desde, "fecha_hasta": hasta, "tipo_movimiento": self._tipo_movimiento_var.get()}

    def _memoria_de_fechas(self, opciones):
        """Las fechas NO se recuerdan (siempre arrancan en el mes anterior); sí qué movimientos se pidieron."""
        return {"altas_bajas_tipo_movimiento": opciones["tipo_movimiento"]}

    def _restaurar_memoria_de_fechas(self, servidor, base_de_datos):
        recordado = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("altas_bajas_tipo_movimiento")
        self._tipo_movimiento_var.set(recordado if recordado in dict(OPCIONES_DE_TIPO_MOVIMIENTO) else TIPO_AMBAS)

    # ---- panel de PROVISIÓN: fecha de corte, días de aguinaldo y % de prima vacacional ----
    def _construir_panel_provision(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._fecha_corte_var = self._crear_variable_que_define_el_nombre(datetime.date.today().strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._crear_etiqueta_de_filtro(panel, "Fecha de corte:", 0)
        self._crear_entrada_de_filtro(panel, 14, self._fecha_corte_var).grid(row=0, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  DD/MM/AAAA (por omisión, hoy)", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=0, column=2, sticky="w")
        self._crear_etiqueta_de_filtro(panel, "Días de aguinaldo:", 1)
        self.provision_dias_aguinaldo_entry = self._crear_entrada_de_filtro(panel, 8)
        self.provision_dias_aguinaldo_entry.insert(0, f"{DIAS_DE_AGUINALDO_POR_OMISION:g}")
        self.provision_dias_aguinaldo_entry.grid(row=1, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  la ley pide mínimo 15; tu empresa puede dar más", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=1, column=2, sticky="w")
        self._crear_etiqueta_de_filtro(panel, "% prima vacacional:", 2)
        self.provision_prima_entry = self._crear_entrada_de_filtro(panel, 8)
        self.provision_prima_entry.insert(0, f"{PORCENTAJE_PRIMA_POR_OMISION:g}")
        self.provision_prima_entry.grid(row=2, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  la ley pide mínimo 25 %", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=2, column=2, sticky="w")
        return panel

    def _opciones_de_provision(self):
        return {
            "fecha_corte": self._leer_fecha_de_filtro(self._fecha_corte_var.get(), "la fecha de corte"),
            "dias_aguinaldo": self._leer_numero_de_filtro(
                self.provision_dias_aguinaldo_entry, "los días de aguinaldo", 0, 365, "15", minimo_incluido=False),
            "porcentaje_prima_vacacional": self._leer_numero_de_filtro(
                self.provision_prima_entry, "el porcentaje de prima vacacional", 0, 100, "25"),
        }

    def _memoria_de_provision(self, opciones):
        return {"provision_dias_aguinaldo": opciones["dias_aguinaldo"],
                "provision_porcentaje_prima": opciones["porcentaje_prima_vacacional"]}

    def _restaurar_memoria_de_provision(self, servidor, base_de_datos):
        memoria = perfiles.obtener_memoria_empresa(servidor, base_de_datos)
        for entrada, llave, por_omision in ((self.provision_dias_aguinaldo_entry, "provision_dias_aguinaldo", DIAS_DE_AGUINALDO_POR_OMISION),
                                            (self.provision_prima_entry, "provision_porcentaje_prima", PORCENTAJE_PRIMA_POR_OMISION)):
            entrada.delete(0, tk.END)
            entrada.insert(0, f"{memoria.get(llave, por_omision):g}")
