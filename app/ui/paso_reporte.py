"""Paso 4: tarjetas de reportes y que paneles de filtros se ven."""

import tkinter as tk
from tkinter import ttk

from reportes.registro import AREA_NOMINA, CATALOGO_REPORTES, obtener_reporte, reportes_de_area
from ui.constantes import COLUMNAS_DE_TARJETAS_DE_REPORTE, OPCIONES_DE_AGRUPACION
from ui.paneles_registro import PANELES_DE_FILTROS
from ui.tema import C


class PasoReporte:
    """Parte de App; no se usa por separado."""

    def _set_filter(self, only_active: bool):
        """Cambia el estilo visual de las tarjetas de filtro cuando se les da clic."""
        self._filter_active = only_active
        for frame, is_act in [(self._tog_activos, True), (self._tog_todos, False)]:
            self._pintar_tarjeta(frame, only_active == is_act)

        self._update_default_filename()

    # ──────────────────────────────────────────────
    # PASO 4: SELECTOR DE REPORTE Y SUS PANELES DE FILTROS
    # ──────────────────────────────────────────────
    def _construir_paso_reporte(self, body):
        """
        Paso 4: una tarjeta por reporte (se generan recorriendo el catálogo, así un reporte
        nuevo aparece solo) y debajo los paneles de filtros; cada reporte muestra
        únicamente los paneles que su 'filtros_usados' pide. De las tarjetas solo se ven
        las de la pestaña activa (ver _acomodar_tarjetas).
        """
        s4 = ttk.LabelFrame(body, text="  \U0001f3af  Paso 4 — ¿Qué reporte generar?")
        s4.pack(fill="x", pady=(0, 8))

        fila_de_tarjetas = tk.Frame(s4, bg=C["card"])
        fila_de_tarjetas.pack(fill="x")
        fila_de_tarjetas.columnconfigure(tuple(range(COLUMNAS_DE_TARJETAS_DE_REPORTE)), weight=1, uniform="tarjetas")
        self._tarjetas_de_reporte = {}
        for reporte in CATALOGO_REPORTES:
            # Tarjeta compacta: solo el nombre (puede ocupar dos renglones). La descripción completa se ve
            # al pasar el mouse y, del reporte elegido, en la línea de abajo.
            tarjeta = self._mk_toggle(fila_de_tarjetas, reporte.nombre_visible, "", False,
                                      lambda id_reporte=reporte.id: self._set_reporte(id_reporte))
            tarjeta._title_lbl.configure(font=("Segoe UI", 10, "bold"), wraplength=230, justify="left")
            self._poner_tooltip(tarjeta, reporte.descripcion, wraplength=360)
            self._poner_tooltip(tarjeta._title_lbl, reporte.descripcion, wraplength=360)
            self._tarjetas_de_reporte[reporte.id] = tarjeta

        self._descripcion_del_reporte_label = tk.Label(s4, text="", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9),
                                                       anchor="w", justify="left", wraplength=760)
        self._descripcion_del_reporte_label.pack(fill="x", padx=4, pady=(6, 0))

        # Los paneles se crean todos y se muestran/ocultan según el reporte. La llave es el
        # filtro de 'filtros_usados' que hace aparecer el panel; el orden de PANELES_DE_FILTROS
        # (tabla al inicio de este archivo, con las instrucciones para agregar uno) es el orden en pantalla.
        contenedor = tk.Frame(s4, bg=C["card"])
        contenedor.pack(fill="x")
        self._paneles_por_filtro = {
            panel.clave: getattr(self, panel.construir)(contenedor) for panel in PANELES_DE_FILTROS}

    def _construir_panel_activos(self, padre):
        """Trabajadores: tarjetas Solo Activos / Todos (las de siempre)."""
        panel = tk.Frame(padre, bg=C["card"])
        self._tog_activos = self._mk_toggle(panel, "✔  Solo Activos", "Excluye bajas y suspendidos", True, lambda: self._set_filter(True))
        self._tog_activos.pack(side="left", fill="both", expand=True, padx=(0, 6), pady=4)
        self._tog_todos = self._mk_toggle(panel, "⊞  Todos los Empleados", "Incluye bajas, suspendidos e inactivos", False, lambda: self._set_filter(False))
        self._tog_todos.pack(side="left", fill="both", expand=True, pady=4)
        return panel

    def _filtros_del_reporte_elegido(self):
        """'filtros_usados' del reporte activo (vacío si todavía no hay uno)."""
        return obtener_reporte(self._reporte_id).filtros_usados if self._reporte_id else ()

    def _construir_panel_agrupacion(self, padre):
        """Lista de raya: cómo agrupar las filas e incluir o no las obligaciones patronales."""
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Agrupar por:", 0)
        self.agrupar_combo = self._crear_combo_de_filtro(panel, 0, lambda: None, valores=list(OPCIONES_DE_AGRUPACION))
        self.agrupar_combo.current(0)
        self._incluir_obligaciones_var = tk.BooleanVar(value=True)
        tk.Checkbutton(panel, text="Incluir obligaciones patronales", variable=self._incluir_obligaciones_var, bg=C["card"], fg=C["text"],
                       activebackground=C["card"], selectcolor=C["surface"], font=("Segoe UI", 9), relief="flat").grid(row=1, column=1, sticky="w")
        return panel

    def _acomodar_tarjetas(self):
        """Muestra en la rejilla solo las tarjetas de la pestaña activa."""
        for tarjeta in self._tarjetas_de_reporte.values():
            tarjeta.grid_remove()
        for posicion, reporte in enumerate(reportes_de_area(self._area)):
            self._tarjetas_de_reporte[reporte.id].grid(
                row=posicion // COLUMNAS_DE_TARJETAS_DE_REPORTE, column=posicion % COLUMNAS_DE_TARJETAS_DE_REPORTE,
                sticky="nsew", padx=3, pady=3)

    def _reporte_inicial(self):
        """Reporte con el que arranca la pestaña activa: el elegido antes en ella, o el recordado
        de la sesión pasada si es de Nómina, o el primero de la pestaña."""
        ids_del_area = [reporte.id for reporte in reportes_de_area(self._area)]
        for candidato in (self._reporte_por_area.get(self._area), self._ultimo_acceso.get("reporte")):
            if candidato in ids_del_area:
                return candidato
        return ids_del_area[0]

    def _set_reporte(self, id_reporte, recordar=True):
        """
        Elige el reporte: enciende su tarjeta, muestra solo sus paneles, actualiza el
        nombre de archivo sugerido y (si lo eligió el usuario) lo recuerda para el próximo arranque.
        """
        self._reporte_id = id_reporte
        for id_de_tarjeta, tarjeta in self._tarjetas_de_reporte.items():
            self._pintar_tarjeta(tarjeta, id_de_tarjeta == id_reporte)
        reporte = obtener_reporte(id_reporte)
        self._reporte_por_area[reporte.area] = id_reporte
        self._descripcion_del_reporte_label.configure(text=reporte.descripcion)
        self._mostrar_paneles_del_reporte(reporte.filtros_usados)
        self._asegurar_catalogos_del_comparativo()
        self._update_default_filename()
        if recordar and reporte.area == AREA_NOMINA:
            self._guardar_acceso_actual(reporte=id_reporte)

    def _mostrar_paneles_del_reporte(self, filtros_usados):
        """Oculta todos los paneles y vuelve a mostrar, en su orden, los que el reporte usa."""
        for panel in self._paneles_por_filtro.values():
            panel.pack_forget()
        for filtro, panel in self._paneles_por_filtro.items():
            if filtro in filtros_usados:
                panel.pack(fill="x", pady=(8, 0))
        # Las banderas del panel de cobertura ("cobertura_ejercicio", "cobertura_salida") dependen del reporte.
        self._configurar_modos_de_cobertura()
