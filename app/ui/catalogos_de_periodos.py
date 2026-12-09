"""Tipos de periodo, ejercicios y periodos que salen de la BD."""

import datetime
import tkinter as tk

from config import perfiles
from reportes import catalogos_nomina
from reportes.datasets.cobertura import COBERTURA_MES
from ui.paneles_registro import PANELES_DE_FILTROS


class CatalogosDePeriodos:
    """Parte de App; no se usa por separado."""

    def _nueva_solicitud(self, clave):
        self._numero_de_solicitud[clave] += 1
        return self._numero_de_solicitud[clave]

    def _solicitud_vigente(self, clave, numero):
        return self._numero_de_solicitud[clave] == numero

    def _limpiar_catalogos_de_periodos(self):
        """Vacía combos y listas que dependen de la empresa (al cambiar de empresa o de servidor)."""
        self._tipos_periodo = None
        self._periodos = None
        for clave in self._numero_de_solicitud:
            self._nueva_solicitud(clave)
        for combo in (self.periodo_tipo_combo, self.periodo_ejercicio_combo,
                      self.comparativo_tipo_combo, self.comparativo_ejercicio_combo):
            combo["values"] = ()
            combo.set("")
        self._vaciar_combos_de_periodo()
        self._vaciar_combos_del_comparativo()
        self.isn_tipos_listbox.delete(0, tk.END)
        self._habilitar_criterio_mes_contpaqi(True)

    def _cargar_catalogos_de_periodos(self):
        """Al elegir empresa: en un hilo trae tipos de periodo, ejercicios (para el ISN) y si existe la columna 'mes'."""
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        servidor = datos.servidor

        def _consultar():
            return (catalogos_nomina.listar_tipos_periodo(datos, base_de_datos),
                    catalogos_nomina.listar_ejercicios(datos, base_de_datos, None),
                    catalogos_nomina.existe_columna_mes_en_periodos(datos, base_de_datos))

        self._ejecutar_en_hilo(
            _consultar,
            lambda resultado: self._catalogos_de_periodos_listos(servidor, base_de_datos, *resultado),
            "cargar los tipos de periodo",
        )

    def _catalogos_de_periodos_listos(self, servidor, base_de_datos, tipos_periodo, ejercicios, existe_columna_mes):
        self._tipos_periodo = tipos_periodo
        nombres = [str(nombre) for nombre in tipos_periodo["Nombre"]]
        self.periodo_tipo_combo["values"] = nombres
        self.comparativo_tipo_combo["values"] = nombres
        self.isn_tipos_listbox.delete(0, tk.END)
        for nombre in nombres:
            self.isn_tipos_listbox.insert(tk.END, nombre)
        self._habilitar_criterio_mes_contpaqi(existe_columna_mes)
        self._llenar_ejercicios_isn(ejercicios)
        # Primero la memoria (cobertura, criterio, salida, tasa) y después la carga en cascada de
        # ejercicios y periodos, que depende de la cobertura recordada.
        self._restaurar_memoria_de_paneles(servidor, base_de_datos)
        if nombres:
            self.periodo_tipo_combo.current(self._posicion_del_tipo_recordado(servidor, base_de_datos))
            self._al_elegir_tipo_periodo()
        self._asegurar_catalogos_del_comparativo()
        self._cargar_tipos_del_mes()

    def _restaurar_memoria_de_paneles(self, servidor, base_de_datos):
        """Pide a cada panel de la tabla que repone lo que se recordó de ESTA empresa."""
        for panel in PANELES_DE_FILTROS:
            if panel.restaurar_memoria:
                getattr(self, panel.restaurar_memoria)(servidor, base_de_datos)

    def _posicion_del_tipo_recordado(self, servidor, base_de_datos):
        """Posición en el combo del último tipo de periodo usado en ESTA empresa; si no hay o ya no existe,
        la del tipo con más periodos."""
        recordado = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("ultimo_tipo_periodo")
        for posicion, id_tipo in enumerate(self._tipos_periodo["Id"]):
            if str(self._id_para_json(id_tipo)) == str(recordado):
                return posicion
        return catalogos_nomina.posicion_del_tipo_por_omision(self._tipos_periodo)

    # ---- lista de raya: tipo -> ejercicio -> periodo ----
    def _id_tipo_periodo_elegido(self):
        return self._id_del_tipo_en_combo(self.periodo_tipo_combo)

    def _id_del_tipo_en_combo(self, combo):
        """Id del tipo de periodo elegido en un combo de tipos (el de la cobertura o el del comparativo); None si no hay."""
        posicion = combo.current()
        if self._tipos_periodo is None or posicion < 0:
            return None
        return self._id_para_json(self._tipos_periodo.iloc[posicion]["Id"])

    def _al_elegir_tipo_periodo(self):
        """Tipo de periodo elegido: trae sus ejercicios (años) en un hilo."""
        id_tipo = self._id_tipo_periodo_elegido()
        if id_tipo is None:
            return
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        numero = self._nueva_solicitud("ejercicios")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_ejercicios(datos, base_de_datos, id_tipo),
            lambda ejercicios: self._ejercicios_de_periodo_listos(numero, ejercicios),
            "cargar los ejercicios",
        )

    def _ejercicios_de_periodo_listos(self, numero, ejercicios):
        if not self._solicitud_vigente("ejercicios", numero):
            return
        self.periodo_ejercicio_combo["values"] = [str(e) for e in ejercicios]
        self._vaciar_combos_de_periodo()
        self._periodos = None
        if not ejercicios:
            self.periodo_ejercicio_combo.set("")
            self._update_default_filename()
            return
        # Los ejercicios vienen del más reciente al más antiguo; se prefiere el año en curso (o, en
        # "Mes completo", el del mes anterior: en enero el mes a revisar es diciembre del año pasado).
        preferido = self._mes_anterior_al_actual()[0] if self._cobertura_modo_var.get() == COBERTURA_MES else datetime.date.today().year
        self.periodo_ejercicio_combo.current(ejercicios.index(preferido) if preferido in ejercicios else 0)
        self._al_elegir_ejercicio_periodo()

    def _vaciar_combos_de_periodo(self):
        """Los combos Periodo / Desde / Hasta comparten la lista de periodos del tipo+ejercicio."""
        for combo in (self.periodo_combo, self.periodo_hasta_combo):
            combo["values"] = ()
            combo.set("")

    def _al_elegir_ejercicio_periodo(self):
        """Ejercicio elegido: trae los periodos del tipo+año en un hilo."""
        id_tipo, ejercicio = self._id_tipo_periodo_elegido(), self.periodo_ejercicio_combo.get().strip()
        if id_tipo is None or not ejercicio:
            return
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        numero = self._nueva_solicitud("periodos")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_periodos(datos, base_de_datos, id_tipo, int(ejercicio)),
            lambda periodos: self._periodos_listos(numero, periodos),
            "cargar los periodos",
        )

    def _periodos_listos(self, numero, periodos):
        """Llena el combo de periodos y deja seleccionado el sugerido (el último que ya inició)."""
        if not self._solicitud_vigente("periodos", numero):
            return
        self._periodos = periodos
        # Un periodo / Desde / Hasta: los tres combos ofrecen los mismos periodos y arrancan en el sugerido.
        for combo in (self.periodo_combo, self.periodo_hasta_combo):
            combo["values"] = list(periodos["Etiqueta"])
        sugerido = catalogos_nomina.periodo_sugerido(periodos)
        if sugerido is not None:
            for combo in (self.periodo_combo, self.periodo_hasta_combo):
                combo.current(list(periodos["IdPeriodo"]).index(sugerido))
        self._update_default_filename()

    def _al_elegir_periodo(self):
        self._update_default_filename()

    def _periodo_elegido(self):
        """Fila (Series) del periodo elegido en el combo, o None si todavía no hay."""
        posicion = self.periodo_combo.current()
        if self._periodos is None or posicion < 0 or posicion >= len(self._periodos):
            return None
        return self._periodos.iloc[posicion]
