"""Validar, armar las opciones del reporte y generarlo."""

import os
from tkinter import messagebox

from config import logos, perfiles
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError
from reportes.registro import AREA_NOMINA, obtener_reporte
from ui.constantes import OPCIONES_DE_AGRUPACION, OpcionesInvalidasError, STEPS
from ui.paneles_registro import PANELES_DE_FILTROS


class PasoExportar:
    """Parte de App; no se usa por separado."""

    # ──────────────────────────────────────────────
    # EXPORTACIÓN
    # ──────────────────────────────────────────────
    def _execute(self):
        """
        Valida lo indispensable, arma las opciones del reporte elegido y lo genera en un
        hilo. Todo lo que se lee de la pantalla se lee AQUÍ (hilo de la interfaz); el hilo
        solo recibe valores ya copiados, porque Tkinter no es seguro entre hilos.
        """
        server = self.server_combo.get().strip()
        db = self._obtener_base_de_datos_elegida()
        file_path = self.file_entry.get().strip()
        try:
            self._validar_antes_de_generar(db, file_path)
            ids_departamento = self._ids_de_departamentos_elegidos()
            opciones = self._armar_opciones(ids_departamento)
            opciones.update(self._opciones_de_encabezado(server, db))
            memoria_extra = self._armar_memoria_extra_del_reporte(opciones)
        except OpcionesInvalidasError as problema:
            self._log(str(problema), "warning")
            messagebox.showwarning("Falta un dato", str(problema))
            return

        self._avisar_del_filtro_de_departamentos(ids_departamento)
        reporte = obtener_reporte(self._reporte_id)
        generador = reporte.obtener_generador()
        datos = self._construir_datos_conexion()
        reporte_id = reporte.id

        self.progress.pack(fill="x", pady=(0, 6), before=self.gen_btn)
        self.progress.start(10)
        self.gen_btn.configure(state="disabled", text="  ⏳  Generando...")

        # depende_del_contexto=False: si el usuario cambia de empresa mientras se genera,
        # el archivo igual se termina y la barra de progreso se detiene (el resultado
        # no corresponde a la pantalla actual, pero sí a lo que se pidió).
        self._ejecutar_en_hilo(
            lambda: self._generar_con_pista_de_diagnostico(generador, datos, db, file_path, opciones),
            lambda resultado: self._export_done(resultado, file_path, server, db, ids_departamento, reporte_id, memoria_extra),
            f"generar el reporte \"{reporte.nombre_visible}\"",
            al_fallar_con_error=self._on_error,
            depende_del_contexto=False,
        )

    @staticmethod
    def _generar_con_pista_de_diagnostico(generador, datos, base_de_datos, ruta_salida, opciones):
        """
        Corre el generador. Si falta una tabla o columna del esquema de ContpaqI, el
        mensaje DEBE sugerir la herramienta de diagnóstico: el usuario no tiene por qué
        saber qué hacer con un "no se encontró la columna X".
        """
        try:
            return generador(datos, base_de_datos, ruta_salida, opciones)
        except EsquemaIncompletoError as error:
            if "diagnostico_esquema" in str(error):
                raise
            raise EsquemaIncompletoError(
                f"{error} Corre `python app\\herramientas\\diagnostico_esquema.py` para ver cómo se llaman "
                f"las tablas y columnas en esta base de datos.") from error

    def _validar_antes_de_generar(self, base_de_datos, ruta_archivo):
        """Lo mínimo sin lo cual no tiene caso lanzar el hilo; cada faltante lleva un mensaje claro."""
        if not self._active_driver:
            raise OpcionesInvalidasError("Primero conecta al servidor (Paso 1).")
        if not base_de_datos:
            raise OpcionesInvalidasError("Elige una empresa (Paso 2).")
        if not self._reporte_id:
            raise OpcionesInvalidasError("Elige un reporte (Paso 4).")
        if not ruta_archivo:
            raise OpcionesInvalidasError("Escribe o elige la ruta del archivo de salida (Paso 5).")

    def _ids_de_departamentos_elegidos(self):
        """Ids de los departamentos seleccionados en la lista; None = sin filtro (todos)."""
        posiciones = self.dept_listbox.curselection()
        return [self._id_para_json(self._dept_ids[i]) for i in posiciones] if posiciones else None

    def _avisar_del_filtro_de_departamentos(self, ids_departamento):
        """La selección se recuerda de la vez anterior: que no recorte cifras sin que se note."""
        if not ids_departamento or len(ids_departamento) == len(self._dept_ids):
            return
        nombres = [self.dept_listbox.get(i).split("│")[-1].strip() for i in self.dept_listbox.curselection()]
        self._log(f"OJO: solo se incluyen los departamentos {', '.join(nombres)}. "
                  "Para incluir a todos, quita la selección en el Paso 3.", "warning")

    def _armar_opciones(self, ids_departamento):
        """
        Diccionario 'opciones' que recibe el generador: los departamentos (aplican a todos
        los reportes) más lo que aporta cada panel que el reporte elegido usa (ver la tabla
        PANELES_DE_FILTROS: cada panel sabe leer sus propios widgets).
        """
        opciones = {"ids_departamento": ids_departamento}
        filtros_del_reporte = self._filtros_del_reporte_elegido()
        for panel in PANELES_DE_FILTROS:
            if panel.clave in filtros_del_reporte:
                opciones.update(getattr(self, panel.leer_opciones)())
        return opciones

    def _opciones_de_encabezado(self, servidor, base_de_datos):
        """Logo y nombre de la empresa para el encabezado de TODOS los reportes (si faltan, el generador usa la BD)."""
        opciones = {"ruta_logo": logos.ruta_logo_de_empresa(servidor, base_de_datos)}
        nombre = self._nombre_de_empresa_conocido(base_de_datos)
        if nombre:
            opciones["nombre_empresa"] = nombre
        return opciones

    def _nombre_de_empresa_conocido(self, base_de_datos):
        """Nombre de la empresa que el servidor reportó para esa BD; None si solo se conoce el nombre de la BD."""
        for empresa in self._empresas_descubiertas:
            if empresa.nombre_bd == base_de_datos and empresa.nombre_empresa != empresa.nombre_bd:
                return empresa.nombre_empresa
        return None

    def _opciones_de_trabajadores(self):
        return {"solo_activos": self._filter_active}

    def _opciones_de_agrupacion(self):
        return {
            "agrupar_por": OPCIONES_DE_AGRUPACION[self.agrupar_combo.get()],
            "incluir_obligaciones": bool(self._incluir_obligaciones_var.get()),
        }

    def _opciones_de_isn_mensual(self):
        ejercicio = self.isn_ejercicio_combo.get().strip()
        if not ejercicio.isdigit():
            raise OpcionesInvalidasError("Elige el ejercicio (año) del ISN (Paso 4).")
        posiciones = self.isn_tipos_listbox.curselection()
        # Por fecha de pago entran los recibos pagados en el mes, de cualquier tipo de periodo.
        if not posiciones and self._isn_criterio_var.get() != "fecha_pago":
            raise OpcionesInvalidasError("Elige al menos un tipo de periodo para el ISN. "
                                         "Si la lista está vacía, esa empresa no tiene periodos en el mes elegido.")
        return {
            "ejercicio": int(ejercicio),
            "mes": self._mes_isn_elegido(),
            "ids_tipos_periodo": [self._id_para_json(self._tipos_periodo.iloc[p]["Id"]) for p in posiciones],
            "criterio": self._isn_criterio_var.get(),
            "tasa_isn": self._leer_tasa_isn(),
        }

    def _leer_tasa_isn(self):
        """Tasa ISN en porcentaje (3.0 = 3%); None si el campo está vacío (= el generador usa 3%, la de Jalisco)."""
        texto = self.isn_tasa_entry.get().strip().replace(",", ".")
        if not texto:
            return None
        try:
            tasa = float(texto)
        except ValueError:
            raise OpcionesInvalidasError("La tasa del ISN debe ser un número, por ejemplo 3 o 2.5 "
                                         "(o déjala vacía para usar 3, la de Jalisco).") from None
        if not 0 <= tasa <= 100:
            raise OpcionesInvalidasError("La tasa del ISN debe estar entre 0 y 100 (es un porcentaje).")
        return tasa

    def _armar_memoria_extra_del_reporte(self, opciones):
        """
        Lo que este reporte debe recordar de la empresa además de carpeta y departamentos: cada
        panel que el reporte usa aporta lo suyo (la cobertura, el tipo de periodo; el ISN, la tasa...).
        """
        memoria = {}
        filtros_del_reporte = self._filtros_del_reporte_elegido()
        for panel in PANELES_DE_FILTROS:
            if panel.leer_memoria and panel.clave in filtros_del_reporte:
                memoria.update(getattr(self, panel.leer_memoria)(opciones))
        return memoria

    @staticmethod
    def _id_para_json(id_departamento):
        """Los ids de pandas/numpy no se pueden escribir en JSON: se pasan a int (o a texto si no son numéricos)."""
        try:
            return int(id_departamento)
        except (TypeError, ValueError):
            return str(id_departamento)

    def _recordar_resultado_de_exportacion(self, file_path, server, db, sel_ids, reporte_id, memoria_extra):
        """Tras exportar con éxito, recuerda carpeta, departamentos y datos propios del reporte de ESA empresa, y el reporte usado."""
        # La carpeta del mes del cierre no se vuelve la de los demás reportes (el paquete recuerda la suya).
        carpeta = {} if reporte_id == "paquete_de_cierre" else {
            "ultima_carpeta_guardado": os.path.dirname(os.path.abspath(file_path))}
        try:
            perfiles.guardar_memoria_empresa(
                server, db,
                **carpeta,
                ultimos_departamentos=[self._id_para_json(i) for i in (sel_ids or [])],
                **memoria_extra,
            )
        except Exception as error:
            self._log(f"No se pudo guardar la memoria de la empresa: {error}", "warning")
        area = obtener_reporte(reporte_id).area
        # El reporte recordado para el próximo arranque es el de Nómina (Contabilidad tiene el suyo fijo).
        self._guardar_acceso_actual(db, reporte=reporte_id if area == AREA_NOMINA else None, area_de_la_base=area)

    def _restaurar_boton_de_generar(self):
        self.progress.stop()
        self.progress.pack_forget()
        self.gen_btn.configure(state="normal", text="  ▶   Generar Reporte a Excel")

    def _escribir_resultado_en_log(self, resultado, file_path):
        """Resumen (cifras para cuadrar contra ContpaqI) y advertencias (en amarillo) del generador."""
        self._log(f"Reporte generado: {file_path}", "success")
        for ruta_adicional in resultado.archivos_adicionales:
            # Algunos generadores (dispersión) ya mencionan su archivo en el resumen: no se repite.
            if not any(ruta_adicional in linea for linea in resultado.resumen):
                self._log(f"Archivo adicional: {ruta_adicional}", "success")
        for linea in resultado.resumen:
            self._log(linea, "info")
        for advertencia in resultado.advertencias + resultado.pendientes:
            self._log(advertencia, "warning")

    def _export_done(self, resultado, file_path, server, db, sel_ids, reporte_id, memoria_extra):
        """Termina el proceso de Excel limpiamente, recuerda lo usado y muestra el cartel de éxito."""
        self._restaurar_boton_de_generar()
        self._set_step(len(STEPS))
        self._escribir_resultado_en_log(resultado, file_path)
        self._recordar_resultado_de_exportacion(file_path, server, db, sel_ids, reporte_id, memoria_extra)

        reporte = obtener_reporte(reporte_id)
        contados = resultado.trabajadores if reporte.area == AREA_NOMINA else resultado.filas_exportadas
        cantidad = f"{reporte.etiqueta_de_cantidad}: {contados}"
        texto = f"Exportacion exitosa\n\nReporte: {reporte.nombre_visible}\n{cantidad}\nArchivo: {file_path}"
        if resultado.archivos_adicionales:
            texto += "\n\nArchivos adicionales:\n" + "\n".join(resultado.archivos_adicionales)
        cantidad_de_avisos = len(resultado.advertencias) + len(resultado.pendientes)
        if cantidad_de_avisos:
            texto += f"\n\nAdvertencias: {cantidad_de_avisos} (están en el log)"
        messagebox.showinfo("Listo ✅", texto)

        if messagebox.askyesno("¿Abrir?", "¿Abrir el Excel ahora?"):
            self._abrir_en_el_explorador(file_path)
        # Con archivos extra (el CSV de la dispersión) conviene poder llegar a la carpeta de un clic.
        if resultado.archivos_adicionales and messagebox.askyesno(
                "¿Abrir la carpeta?", "Se generaron archivos adicionales junto al Excel.\n¿Abrir la carpeta donde quedaron?"):
            self._abrir_en_el_explorador(os.path.dirname(os.path.abspath(file_path)))

    def _abrir_en_el_explorador(self, ruta):
        """Abre un archivo o carpeta con el programa de Windows; si falla solo avisa en el log (el reporte ya se generó)."""
        try:
            os.startfile(ruta)
        except OSError as error:
            self._log(f"No se pudo abrir {ruta}: {error}", "warning")

    def _on_error(self, error):
        """
        Falló la generación. El hilo ya escribió "Error al generar...: <detalle>" en el
        log; aquí se restaura el botón y se avisa con un cuadro (es una acción que el
        usuario acaba de pedir y no debe pasar inadvertida).
        """
        self._restaurar_boton_de_generar()
        messagebox.showerror("Error", f"Ocurrio un error:\n\n{error}")
