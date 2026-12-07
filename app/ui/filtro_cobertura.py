"""Paneles de cobertura de periodos y de acumulado."""

import tkinter as tk

from config import perfiles
from reportes.catalogos_nomina import NOMBRES_MESES
from reportes.datasets.cobertura import (
    COBERTURA_EJERCICIO,
    COBERTURA_MES,
    COBERTURA_RANGO,
    COBERTURA_UN_PERIODO,
    etiqueta_de_archivo_de_mes,
    resolver_cobertura_en_periodos)
from reportes.predefinidos.acumulado_conceptos import VER_POR_CONCEPTO
from ui.constantes import (
    CRITERIOS_DEL_MES,
    ETIQUETA_DEL_PERIODO_SEGUN_COBERTURA,
    OPCIONES_DE_COBERTURA,
    OPCIONES_DE_SALIDA,
    OPCIONES_DE_VER_POR,
    OpcionesInvalidasError)
from ui.tema import C


class FiltroCobertura:
    """Parte de App; no se usa por separado."""

    def _construir_panel_cobertura(self, padre):
        """
        Panel reutilizable: qué periodos cubre el reporte. Lo comparten la lista de raya y los
        reportes que trabajan sobre varios periodos. Las filas que no aplican a la cobertura
        elegida se ocultan (ver _actualizar_filas_de_cobertura).
        """
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Cobertura:", 0)
        marco_modos = tk.Frame(panel, bg=C["card"])
        marco_modos.grid(row=0, column=1, columnspan=2, sticky="w")
        self._cobertura_modo_var = tk.StringVar(value=COBERTURA_UN_PERIODO)
        self._radios_de_cobertura = {}
        for valor, texto in OPCIONES_DE_COBERTURA:
            self._radios_de_cobertura[valor] = self._crear_radio(
                marco_modos, texto, valor, self._cobertura_modo_var, self._al_cambiar_cobertura)

        # El tipo de periodo (semanal, quincenal, decenal...) NO se inventa aquí: sale del catálogo de ContpaqI.
        self._crear_etiqueta_de_filtro(panel, "Tipo de periodo:", 1)
        self.periodo_tipo_combo = self._crear_combo_de_filtro(panel, 1, self._al_elegir_tipo_periodo)
        tk.Label(panel, text="  semanal, quincenal... tal como están dados de alta en ContpaqI", bg=C["card"],
                 fg=C["text_mute"], font=("Segoe UI", 8)).grid(row=1, column=2, sticky="w")
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 2)
        self.periodo_ejercicio_combo = self._crear_combo_de_filtro(panel, 2, self._al_elegir_ejercicio_periodo, ancho=12)

        # Filas que cambian según la cobertura: se guardan como (etiqueta, widget) para ocultarlas juntas.
        self._etiqueta_del_periodo = tk.Label(panel, text="Periodo:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9))
        self._etiqueta_del_periodo.grid(row=3, column=0, sticky="w", padx=(0, 8), pady=3)
        self.periodo_combo = self._crear_combo_de_filtro(panel, 3, self._al_elegir_periodo, ancho=40)
        self._filas_de_cobertura = {"periodo": [self._etiqueta_del_periodo, self.periodo_combo]}

        etiqueta_hasta = tk.Label(panel, text="Hasta el periodo:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9))
        etiqueta_hasta.grid(row=4, column=0, sticky="w", padx=(0, 8), pady=3)
        self.periodo_hasta_combo = self._crear_combo_de_filtro(panel, 4, self._al_elegir_periodo, ancho=40)
        self._filas_de_cobertura["hasta"] = [etiqueta_hasta, self.periodo_hasta_combo]

        etiqueta_mes = tk.Label(panel, text="Mes:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9))
        etiqueta_mes.grid(row=5, column=0, sticky="w", padx=(0, 8), pady=3)
        self.cobertura_mes_combo = self._crear_combo_de_filtro(panel, 5, self._update_default_filename, ancho=16, valores=NOMBRES_MESES)
        # Por omisión el mes ANTERIOR al actual: la nómina del mes se revisa ya terminado el mes.
        self.cobertura_mes_combo.current(self._mes_anterior_al_actual()[1] - 1)
        self._filas_de_cobertura["mes"] = [etiqueta_mes, self.cobertura_mes_combo]

        etiqueta_criterio = tk.Label(panel, text="Criterio del mes:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9))
        etiqueta_criterio.grid(row=6, column=0, sticky="nw", padx=(0, 8), pady=3)
        marco_criterio = tk.Frame(panel, bg=C["card"])
        marco_criterio.grid(row=6, column=1, columnspan=2, sticky="w")
        self._cobertura_criterio_var = tk.StringVar(value=CRITERIOS_DEL_MES[0][0])
        self._radios_de_criterio_cobertura = {}
        for valor, texto in CRITERIOS_DEL_MES:
            radio = self._crear_radio(marco_criterio, texto, valor, self._cobertura_criterio_var, self._update_default_filename)
            radio.pack(anchor="w")
            self._radios_de_criterio_cobertura[valor] = radio
        self._filas_de_cobertura["criterio_mes"] = [etiqueta_criterio, marco_criterio]

        etiqueta_salida = tk.Label(panel, text="Salida:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9))
        etiqueta_salida.grid(row=7, column=0, sticky="nw", padx=(0, 8), pady=3)
        marco_salida = tk.Frame(panel, bg=C["card"])
        marco_salida.grid(row=7, column=1, columnspan=2, sticky="w")
        self._cobertura_salida_var = tk.StringVar(value=OPCIONES_DE_SALIDA[0][0])
        for valor, texto in OPCIONES_DE_SALIDA:
            self._crear_radio(marco_salida, texto, valor, self._cobertura_salida_var, lambda: None).pack(anchor="w")
        self._filas_de_cobertura["salida"] = [etiqueta_salida, marco_salida]

        self._actualizar_filas_de_cobertura()
        return panel

    def _configurar_modos_de_cobertura(self):
        """Muestra solo las coberturas que el reporte ofrece ('Ejercicio a la fecha' pide la bandera) y acomoda las filas."""
        ofrece_ejercicio = "cobertura_ejercicio" in self._filtros_del_reporte_elegido()
        for radio in self._radios_de_cobertura.values():
            radio.pack_forget()
        for valor, _ in OPCIONES_DE_COBERTURA:
            if valor != COBERTURA_EJERCICIO or ofrece_ejercicio:
                self._radios_de_cobertura[valor].pack(side="left", padx=(0, 10))
        if self._cobertura_modo_var.get() == COBERTURA_EJERCICIO and not ofrece_ejercicio:
            self._cobertura_modo_var.set(COBERTURA_UN_PERIODO)
        self._actualizar_filas_de_cobertura()

    def _actualizar_filas_de_cobertura(self):
        """Oculta las filas que la cobertura elegida no usa (p. ej. 'Mes' solo aparece en 'Mes completo')."""
        modo = self._cobertura_modo_var.get()
        pide_salida = "cobertura_salida" in self._filtros_del_reporte_elegido()
        visibles = {
            "periodo": modo != COBERTURA_MES,
            "hasta": modo == COBERTURA_RANGO,
            "mes": modo == COBERTURA_MES,
            "criterio_mes": modo == COBERTURA_MES,
            "salida": pide_salida and modo != COBERTURA_UN_PERIODO,
        }
        for fila, widgets in self._filas_de_cobertura.items():
            for widget in widgets:
                if visibles[fila]:
                    widget.grid()        # vuelve a su lugar (tkinter recuerda dónde estaba)
                else:
                    widget.grid_remove()
        self._etiqueta_del_periodo.configure(text=ETIQUETA_DEL_PERIODO_SEGUN_COBERTURA.get(modo, "Periodo:"))

    def _al_cambiar_cobertura(self):
        self._actualizar_filas_de_cobertura()
        self._update_default_filename()

    def _mes_cobertura_elegido(self):
        """Número de mes (1-12) del combo de la cobertura."""
        return max(self.cobertura_mes_combo.current(), 0) + 1

    def _periodo_hasta_elegido(self):
        """Fila (Series) del periodo 'Hasta' (rango), o None si todavía no hay."""
        posicion = self.periodo_hasta_combo.current()
        if self._periodos is None or posicion < 0 or posicion >= len(self._periodos):
            return None
        return self._periodos.iloc[posicion]

    def _opciones_de_cobertura(self):
        """
        Lee el panel de cobertura y devuelve las llaves de reportes/datasets/cobertura.py. Valida lo
        que se puede validar sin conectarse (rango al revés, periodo faltante...) con el mismo
        código que usará el generador, para que el mensaje sea idéntico y llegue antes de esperar.
        """
        modo = self._cobertura_modo_var.get()
        id_tipo = self._id_tipo_periodo_elegido()
        if id_tipo is None:
            raise OpcionesInvalidasError("Elige el tipo de periodo (Paso 4). Los tipos (semanal, quincenal...) vienen de ContpaqI.")
        ejercicio = self.periodo_ejercicio_combo.get().strip()
        if not ejercicio.isdigit():
            raise OpcionesInvalidasError("Elige el ejercicio (año) de la cobertura (Paso 4).")
        opciones = {"cobertura": modo, "id_tipo_periodo": id_tipo, "ejercicio": int(ejercicio)}
        if modo == COBERTURA_MES:
            opciones.update(mes=self._mes_cobertura_elegido(), criterio_mes=self._cobertura_criterio_var.get())
        else:
            self._agregar_periodos_elegidos(opciones, modo)
        if "cobertura_salida" in self._filtros_del_reporte_elegido():
            opciones["salida"] = self._cobertura_salida_var.get()
        return opciones

    def _agregar_periodos_elegidos(self, opciones, modo):
        """id_periodo (y id_periodo_hasta en rango) a partir de los combos; valida con la parte pura de cobertura."""
        periodo = self._periodo_elegido()
        if periodo is None:
            raise OpcionesInvalidasError("Elige el periodo de la cobertura (Paso 4).")
        opciones["id_periodo"] = int(periodo["IdPeriodo"])
        if modo == COBERTURA_RANGO:
            hasta = self._periodo_hasta_elegido()
            if hasta is None:
                raise OpcionesInvalidasError("Elige el periodo final del rango (Hasta, Paso 4).")
            opciones["id_periodo_hasta"] = int(hasta["IdPeriodo"])
        try:
            resolver_cobertura_en_periodos(self._periodos, opciones, self.periodo_tipo_combo.get().strip())
        except ValueError as problema:
            raise OpcionesInvalidasError(str(problema)) from None

    def _etiqueta_de_cobertura_para_archivo(self):
        """'Semanal 44-48-2026' / 'Semanal Noviembre 2026' con lo que ya esté elegido; None si falta algo (no se molesta al usuario)."""
        nombre_tipo, ejercicio = self.periodo_tipo_combo.get().strip(), self.periodo_ejercicio_combo.get().strip()
        if not nombre_tipo or not ejercicio.isdigit():
            return None
        modo = self._cobertura_modo_var.get()
        if modo == COBERTURA_MES:
            return etiqueta_de_archivo_de_mes(nombre_tipo, int(ejercicio), self._mes_cobertura_elegido())
        periodo, hasta = self._periodo_elegido(), self._periodo_hasta_elegido()
        if periodo is None or (modo == COBERTURA_RANGO and hasta is None):
            return None
        opciones = {"cobertura": modo, "id_periodo": int(periodo["IdPeriodo"])}
        if modo == COBERTURA_RANGO:
            opciones["id_periodo_hasta"] = int(hasta["IdPeriodo"])
        try:
            return resolver_cobertura_en_periodos(self._periodos, opciones, nombre_tipo).etiqueta_archivo
        except ValueError:
            return None  # p. ej. rango al revés: el aviso sale al generar, el nombre queda como estaba

    def _memoria_de_cobertura(self, opciones):
        """Lo que se recuerda de la empresa: tipo de periodo, cobertura, criterio del mes y salida."""
        memoria = {"ultimo_tipo_periodo": opciones["id_tipo_periodo"], "ultima_cobertura": opciones["cobertura"]}
        if "criterio_mes" in opciones:
            memoria["ultimo_criterio_mes"] = opciones["criterio_mes"]
        if "salida" in opciones:
            memoria["ultima_salida"] = opciones["salida"]
        return memoria

    def _restaurar_memoria_de_cobertura(self, servidor, base_de_datos):
        """Repone cobertura, criterio del mes y salida de la última vez en ESTA empresa (el tipo lo repone _catalogos_de_periodos_listos)."""
        memoria = perfiles.obtener_memoria_empresa(servidor, base_de_datos)
        if memoria.get("ultima_cobertura") in dict(OPCIONES_DE_COBERTURA):
            self._cobertura_modo_var.set(memoria["ultima_cobertura"])
        if memoria.get("ultimo_criterio_mes") in dict(CRITERIOS_DEL_MES):
            self._cobertura_criterio_var.set(memoria["ultimo_criterio_mes"])
        if memoria.get("ultima_salida") in dict(OPCIONES_DE_SALIDA):
            self._cobertura_salida_var.set(memoria["ultima_salida"])
        self._configurar_modos_de_cobertura()

    # ---- panel de ACUMULADO: ver por concepto o por trabajador (la cobertura la pone el panel "cobertura") ----
    def _construir_panel_acumulado(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._acumulado_ver_por_var = tk.StringVar(value=VER_POR_CONCEPTO)
        self._crear_radios_de_filtro(panel, 0, "Ver por:", OPCIONES_DE_VER_POR, self._acumulado_ver_por_var,
                                     self._update_default_filename)
        return panel

    def _opciones_de_acumulado(self):
        return {"ver_por": self._acumulado_ver_por_var.get()}

    def _memoria_de_acumulado(self, opciones):
        return {"acumulado_ver_por": opciones["ver_por"]}

    def _restaurar_memoria_de_acumulado(self, servidor, base_de_datos):
        recordado = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("acumulado_ver_por")
        self._acumulado_ver_por_var.set(recordado if recordado in dict(OPCIONES_DE_VER_POR) else VER_POR_CONCEPTO)
