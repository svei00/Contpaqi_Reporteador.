"""Panel del auxiliar de cuentas: cuenta de mayor, cuenta, fechas y hoja de conciliación bancaria.

Los dos desplegables salen del catálogo de la empresa: al elegir la cuenta de mayor, el segundo
ofrece solo sus cuentas. No hay cuentas escritas en el código.
"""

import datetime
import tkinter as tk
from tkinter import messagebox

from acceso_datos.conexion import abrir_conexion
from reportes.datasets.auxiliar import PREFIJO_DE_BANCOS, agrupar_cuentas_para_elegir, es_cuenta_completa
from reportes.datasets.movimientos_contables import leer_cuentas_con_movimientos, leer_cuentas_del_auxiliar
from reportes.datasets.saldos_contables import leer_jerarquia
from reportes.predefinidos.altas_bajas import rango_del_mes_anterior
from reportes.predefinidos.auxiliar_cuentas import perderia_capturas
from ui.constantes import FORMATO_DE_FECHA_EN_PANTALLA, OpcionesInvalidasError
from ui.tema import C

TODOS_LOS_BANCOS = "(todos los bancos)"
TODAS_LAS_DEL_GRUPO = "(todas)"


def _leer_cuentas(datos, base_de_datos):
    conexion = abrir_conexion(datos, base_de_datos)
    try:
        return agrupar_cuentas_para_elegir(leer_cuentas_del_auxiliar(conexion), leer_jerarquia(conexion),
                                           leer_cuentas_con_movimientos(conexion))
    finally:
        conexion.close()


class FiltroAuxiliar:
    """Parte de App; no se usa por separado."""

    def _construir_panel_auxiliar(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._cuentas_por_grupo = {}
        self._crear_etiqueta_de_filtro(panel, "Cuenta de mayor:", 0)
        self.auxiliar_grupo_combo = self._crear_combo_de_filtro(
            panel, 0, self._al_elegir_grupo, ancho=52, valores=[TODOS_LOS_BANCOS])
        self.auxiliar_grupo_combo.current(0)
        self._crear_etiqueta_de_filtro(panel, "Cuenta:", 1)
        self.auxiliar_cuenta_combo = self._crear_combo_de_filtro(
            panel, 1, self._update_default_filename, ancho=52, valores=[TODAS_LAS_DEL_GRUPO])
        self.auxiliar_cuenta_combo.current(0)
        # Editable: se puede teclear una cuenta que todavía no tiene movimientos.
        self.auxiliar_cuenta_combo.configure(state="normal")
        self.auxiliar_cuenta_combo.bind("<KeyRelease>", lambda e: self._update_default_filename())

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
        self._crear_nota_de_filtro(panel, "Se listan las cuentas con movimientos; otra se puede teclear en Cuenta. Fechas DD/MM/AAAA, de un mismo ejercicio.", 5)
        return panel

    def _al_elegir_grupo(self):
        """Cambió la cuenta de mayor: el segundo desplegable ofrece solo sus cuentas."""
        grupo = self.auxiliar_grupo_combo.get()
        if grupo == TODOS_LOS_BANCOS:
            cuentas = [c for lista in self._cuentas_por_grupo.values() for c in lista
                       if c.startswith(PREFIJO_DE_BANCOS)]
        else:
            cuentas = self._cuentas_por_grupo.get(grupo, [])
        self.auxiliar_cuenta_combo["values"] = [TODAS_LAS_DEL_GRUPO, *cuentas]
        self.auxiliar_cuenta_combo.set(TODAS_LAS_DEL_GRUPO)
        self._update_default_filename()

    def _cuentas_de_auxiliar_elegidas(self):
        """(cuenta inicial, cuenta final) como texto; vacías = todos los bancos.

        Manda la cuenta elegida o tecleada; si dice "(todas)", la cuenta de mayor con sus subcuentas.
        """
        cuenta = self.auxiliar_cuenta_combo.get().strip()
        if cuenta and cuenta != TODAS_LAS_DEL_GRUPO:
            return cuenta, cuenta
        grupo = self.auxiliar_grupo_combo.get()
        return ("", "") if grupo == TODOS_LOS_BANCOS else (grupo, grupo)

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
        """Empresa contable elegida: llena los desplegables con su catálogo (y olvida el de otra empresa)."""
        self._cuentas_contables_listas({})
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        self._ejecutar_en_hilo(lambda: _leer_cuentas(datos, base_de_datos), self._cuentas_contables_listas,
                               "cargar el catálogo de cuentas")

    def _cuentas_contables_listas(self, cuentas_por_grupo):
        self._cuentas_por_grupo = cuentas_por_grupo
        self.auxiliar_grupo_combo["values"] = [TODOS_LOS_BANCOS, *cuentas_por_grupo]
        self.auxiliar_grupo_combo.current(0)
        self._al_elegir_grupo()
