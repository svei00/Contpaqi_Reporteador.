"""Panel del auxiliar de cuentas: rango de cuentas, fechas y hoja de conciliación bancaria."""

import datetime
import tkinter as tk
from tkinter import messagebox

from acceso_datos.conexion import abrir_conexion
from reportes.datasets.auxiliar import es_cuenta_completa, listar_cuentas_para_elegir
from reportes.datasets.movimientos_contables import leer_cuentas_con_movimientos, leer_cuentas_del_auxiliar
from reportes.datasets.saldos_contables import leer_jerarquia
from reportes.predefinidos.altas_bajas import rango_del_mes_anterior
from reportes.predefinidos.auxiliar_cuentas import perderia_capturas
from ui.constantes import FORMATO_DE_FECHA_EN_PANTALLA, OpcionesInvalidasError
from ui.tema import C

TODOS_LOS_BANCOS = "(todos los bancos)"


def _leer_cuentas(datos, base_de_datos):
    conexion = abrir_conexion(datos, base_de_datos)
    try:
        return listar_cuentas_para_elegir(leer_cuentas_del_auxiliar(conexion), leer_jerarquia(conexion),
                                          leer_cuentas_con_movimientos(conexion))
    finally:
        conexion.close()


class FiltroAuxiliar:
    """Parte de App; no se usa por separado."""

    def _construir_panel_auxiliar(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "De la cuenta:", 0)
        self.auxiliar_cuenta_inicial_combo = self._crear_combo_de_filtro(
            panel, 0, self._al_elegir_cuenta_inicial, ancho=52, valores=[TODOS_LOS_BANCOS])
        self._crear_etiqueta_de_filtro(panel, "A la cuenta:", 1)
        self.auxiliar_cuenta_final_combo = self._crear_combo_de_filtro(
            panel, 1, self._al_elegir_cuenta_final, ancho=52, valores=[TODOS_LOS_BANCOS])
        for combo, al_elegir in ((self.auxiliar_cuenta_inicial_combo, self._al_elegir_cuenta_inicial),
                                 (self.auxiliar_cuenta_final_combo, self._al_elegir_cuenta_final)):
            combo.current(0)
            # Editable: se puede teclear una cuenta que todavía no tiene movimientos.
            combo.configure(state="normal")
            combo.bind("<KeyRelease>", lambda e, accion=al_elegir: accion())

        # Por omisión el mes anterior: se concilia con el estado de cuenta ya cortado.
        desde, hasta = rango_del_mes_anterior(datetime.date.today())
        self._auxiliar_del_var = self._crear_variable_que_define_el_nombre(desde.strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._auxiliar_al_var = self._crear_variable_que_define_el_nombre(hasta.strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._crear_etiqueta_de_filtro(panel, "Del:", 2)
        self._crear_entrada_de_filtro(panel, 14, self._auxiliar_del_var).grid(row=2, column=1, sticky="w", pady=3)
        self._crear_etiqueta_de_filtro(panel, "Al:", 3)
        self._crear_entrada_de_filtro(panel, 14, self._auxiliar_al_var).grid(row=3, column=1, sticky="w", pady=3)

        self._auxiliar_conciliacion_var = tk.BooleanVar(value=True)
        self._crear_casilla_de_filtro(panel, "Agregar hoja de conciliación por cada banco",
                                      self._auxiliar_conciliacion_var, 4)
        self._crear_nota_de_filtro(panel, "Se listan las cuentas con movimientos; otra se puede teclear. Fechas DD/MM/AAAA, de un mismo ejercicio.", 5)
        return panel

    def _al_elegir_cuenta_inicial(self):
        """Elegir (o teclear) la primera cuenta pone la misma como última: lo usual es pedir una sola."""
        self.auxiliar_cuenta_final_combo.set(self.auxiliar_cuenta_inicial_combo.get())
        self._update_default_filename()

    def _al_elegir_cuenta_final(self):
        if self.auxiliar_cuenta_final_combo.get() == TODOS_LOS_BANCOS:
            self.auxiliar_cuenta_inicial_combo.set(TODOS_LOS_BANCOS)
        self._update_default_filename()

    def _cuentas_de_auxiliar_elegidas(self):
        """(cuenta inicial, cuenta final) como texto; vacías = todos los bancos."""
        elegidas = (self.auxiliar_cuenta_inicial_combo.get(), self.auxiliar_cuenta_final_combo.get())
        return tuple("" if texto == TODOS_LOS_BANCOS else texto for texto in elegidas)

    def _opciones_de_auxiliar(self):
        desde = self._leer_fecha_de_filtro(self._auxiliar_del_var.get(), "la fecha inicial (Del)")
        hasta = self._leer_fecha_de_filtro(self._auxiliar_al_var.get(), "la fecha final (Al)")
        if desde > hasta:
            raise OpcionesInvalidasError("La fecha inicial es posterior a la final. Intercámbialas (Paso 4).")
        cuenta_desde, cuenta_hasta = self._cuentas_de_auxiliar_elegidas()
        for texto in (cuenta_desde, cuenta_hasta):
            if texto and not es_cuenta_completa(texto):
                raise OpcionesInvalidasError(f"Escribe la cuenta completa, por ejemplo 205-01-001 (escribiste {texto}).")
        ruta_salida = self.file_entry.get().strip()
        reemplazar = False
        # Una conciliación ya marcada es trabajo de Svei: no se pisa sin preguntar.
        if ruta_salida and perderia_capturas(ruta_salida):
            reemplazar = messagebox.askyesno(
                "¿Reemplazar el archivo?",
                f"Ya existe:\n{ruta_salida}\n\nTiene una conciliación capturada (o no lo generó este programa).\n"
                "Si lo reemplazas se pierde lo capturado. ¿Reemplazarlo?", default="no", icon="warning")
            if not reemplazar:
                raise OpcionesInvalidasError("No se reemplazó nada. Cambia el nombre o la carpeta (Paso 5).")
        return {"fecha_desde": desde, "fecha_hasta": hasta, "cuenta_desde": cuenta_desde,
                "cuenta_hasta": cuenta_hasta, "con_conciliacion": bool(self._auxiliar_conciliacion_var.get()),
                "reemplazar": reemplazar}

    def _cargar_cuentas_contables(self):
        """Empresa contable elegida: llena los combos con su catálogo (y olvida las cuentas de otra empresa)."""
        self._cuentas_contables_listas([])
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        self._ejecutar_en_hilo(lambda: _leer_cuentas(datos, base_de_datos), self._cuentas_contables_listas,
                               "cargar el catálogo de cuentas")

    def _cuentas_contables_listas(self, cuentas):
        for combo in (self.auxiliar_cuenta_inicial_combo, self.auxiliar_cuenta_final_combo):
            combo["values"] = [TODOS_LOS_BANCOS, *cuentas]
            combo.current(0)
        self._update_default_filename()
