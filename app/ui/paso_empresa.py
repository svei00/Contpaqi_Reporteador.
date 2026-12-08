"""Pasos 2 y 3: empresa, su logo y sus departamentos."""

import os
import tkinter as tk
from tkinter import filedialog, messagebox

from config import logos, perfiles
from acceso_datos.introspeccion import listar_bases_de_datos
from reportes import catalogos_nomina
from reportes.registro import AREA_CONTABILIDAD
from ui.constantes import PASO_DEPARTAMENTOS, PASO_EMPRESA, PASO_REPORTE, TIPO_DE_SISTEMA_DEL_AREA
from ui.tema import C


class PasoEmpresa:
    """Parte de App; no se usa por separado."""

    # ──────────────────────────────────────────────
    # LOGO DE LA EMPRESA (paso 2)
    # ──────────────────────────────────────────────
    def _construir_fila_de_logo(self, padre, fila):
        """Fila del paso 2: miniatura o nombre del logo actual y botones 'Logo...' / 'Quitar'."""
        marco = tk.Frame(padre, bg=C["card"])
        marco.grid(row=fila, column=0, columnspan=3, sticky="w", pady=(6, 0))
        tk.Label(marco, text="Logo:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).pack(side="left", padx=(0, 8))
        self._logo_miniatura_label = tk.Label(marco, bg=C["card"])
        self._logo_miniatura_label.pack(side="left")
        self._logo_texto_label = tk.Label(marco, text="", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9))
        self._logo_texto_label.pack(side="left", padx=(4, 8))
        self._mk_btn(marco, "Logo...", self._elegir_logo, "secondary").pack(side="left", padx=(0, 4))
        self._quitar_logo_btn = self._mk_btn(marco, "Quitar", self._quitar_logo, "ghost")
        self._quitar_logo_btn.pack(side="left")
        # Referencia a la imagen: si no se guarda, Tkinter la descarta y la miniatura desaparece.
        self._miniatura_logo = None
        self._actualizar_vista_del_logo()

    @staticmethod
    def _crear_miniatura_del_logo(ruta_logo):
        """Imagen de Tkinter de ~28 px de alto; None si Pillow no puede leerla (se muestra solo el nombre)."""
        try:
            from PIL import Image, ImageTk
            with Image.open(ruta_logo) as imagen:
                imagen.thumbnail((90, 28))
                return ImageTk.PhotoImage(imagen.copy())
        except Exception:
            return None

    def _actualizar_vista_del_logo(self):
        """Muestra el logo guardado de la empresa elegida (miniatura + nombre) o 'Sin logo'."""
        if not hasattr(self, "_logo_texto_label"):
            return
        servidor, base_de_datos = self.server_combo.get().strip(), self._obtener_base_de_datos_elegida()
        ruta_logo = logos.ruta_logo_de_empresa(servidor, base_de_datos) if base_de_datos else None
        self._miniatura_logo = self._crear_miniatura_del_logo(ruta_logo) if ruta_logo else None
        self._logo_miniatura_label.configure(image=self._miniatura_logo or "")
        if ruta_logo:
            self._logo_texto_label.configure(text=os.path.basename(ruta_logo), fg=C["success"])
            self._quitar_logo_btn.configure(state="normal")
        else:
            texto = "Sin logo (los reportes salen sin logo)" if base_de_datos else "Elige una empresa para ponerle logo"
            self._logo_texto_label.configure(text=texto, fg=C["text_dim"])
            self._quitar_logo_btn.configure(state="disabled")

    def _elegir_logo(self):
        """Botón 'Logo...': elige un PNG/JPG, lo valida y guarda una copia para ESTA empresa."""
        servidor, base_de_datos = self.server_combo.get().strip(), self._obtener_base_de_datos_elegida()
        if not base_de_datos:
            messagebox.showwarning("Falta la empresa", "Elige primero una empresa (Paso 2) para guardarle el logo.")
            return
        ruta_origen = filedialog.askopenfilename(
            title="Elige el logo de la empresa",
            filetypes=[("Imagen PNG o JPG", "*.png *.jpg *.jpeg"), ("Todos los archivos", "*.*")])
        if not ruta_origen:
            return
        try:
            logos.guardar_logo_de_empresa(servidor, base_de_datos, ruta_origen)
        except logos.LogoInvalidoError as problema:
            self._log(f"Logo no válido: {problema}", "warning")
            messagebox.showwarning("Logo no válido", str(problema))
            return
        except OSError as error:
            self._log(f"No se pudo guardar el logo: {error}", "error")
            return
        self._log(f"Logo guardado para esta empresa: {os.path.basename(ruta_origen)}", "success")
        self._actualizar_vista_del_logo()

    def _quitar_logo(self):
        """Botón 'Quitar': borra la copia del logo de la empresa elegida (los reportes salen sin logo)."""
        servidor, base_de_datos = self.server_combo.get().strip(), self._obtener_base_de_datos_elegida()
        if base_de_datos and logos.quitar_logo_de_empresa(servidor, base_de_datos):
            self._log("Logo quitado: los reportes de esta empresa saldrán sin logo.", "info")
        self._actualizar_vista_del_logo()

    # ──────────────────────────────────────────────
    # LIMPIEZA DE ESTADO (aislamiento entre servidores y empresas)
    # ──────────────────────────────────────────────
    def _limpiar_departamentos(self):
        """Vacía la lista de departamentos y sus ids."""
        self.dept_listbox.delete(0, tk.END)
        self._dept_ids = []

    # ──────────────────────────────────────────────
    # EMPRESAS Y DEPARTAMENTOS
    # ──────────────────────────────────────────────
    def _obtener_base_de_datos_elegida(self):
        """
        Nombre REAL de la BD seleccionada: el combo muestra "[Nóminas] Nombre (bd)" y
        aquí se traduce ese texto al nombre de la BD. Todo el código usa este método
        para saber con qué base trabajar.
        """
        texto_del_combo = self.db_combo.get().strip()
        return self._texto_a_base_de_datos.get(texto_del_combo, texto_del_combo)

    @staticmethod
    def _texto_de_empresa(empresa):
        """'[Nóminas] Nombre empresa (bd)'; si el nombre de la empresa es el de la BD, solo '[Nóminas] bd'."""
        if empresa.nombre_empresa == empresa.nombre_bd:
            return f"[{empresa.tipo_sistema}] {empresa.nombre_bd}"
        return f"[{empresa.tipo_sistema}] {empresa.nombre_empresa} ({empresa.nombre_bd})"

    def _load_databases(self):
        """Inicia la extracción de las bases de datos (Empresas)."""
        if not self._active_driver:
            self._log("Primero prueba la conexión (Paso 1).", "warning")
            return
        datos = self._construir_datos_conexion()
        self._ejecutar_en_hilo(
            lambda: listar_bases_de_datos(datos),
            self._dbs_loaded,
            "cargar las empresas",
        )

    def _dbs_loaded(self, empresas):
        """
        Recibe TODAS las empresas del servidor (lista de BaseDeDatosContpaqi), las guarda
        y llena el combo con las de la pestaña activa; elige la recordada (o la primera).
        """
        self._empresas_descubiertas = list(empresas)
        if not self._empresas_descubiertas:
            self._log("No se encontraron bases de datos válidas.", "warning")
            return
        self._refrescar_combo_de_empresas(self._base_recordada_del_area())

    def _empresas_visibles(self):
        """Las bases del sistema (Nóminas o Contabilidad) que corresponde a la pestaña activa."""
        tipo = TIPO_DE_SISTEMA_DEL_AREA[self._area]
        return [e for e in self._empresas_descubiertas if e.tipo_sistema == tipo]

    def _refrescar_combo_de_empresas(self, base_a_conservar):
        """
        Reconstruye el combo con las empresas visibles. Si la base a conservar sigue
        visible se queda seleccionada (y, si ya era la elegida, NO se recargan sus
        departamentos); si no, se elige la primera.
        """
        # Se lee ANTES de cambiar el diccionario texto->BD, que es lo que traduce el combo.
        base_ya_elegida = self._obtener_base_de_datos_elegida()
        visibles = self._empresas_visibles()
        self._texto_a_base_de_datos = {self._texto_de_empresa(e): e.nombre_bd for e in visibles}
        self.db_combo["values"] = list(self._texto_a_base_de_datos)
        if not visibles:
            # Sin empresas de este tipo no debe quedar nada de la pestaña anterior.
            self.db_combo.set("")
            self._generacion_contexto += 1
            self._limpiar_departamentos()
            self._limpiar_catalogos_de_periodos()
            self._actualizar_vista_del_logo()
            self._log(f"No hay empresas de {TIPO_DE_SISTEMA_DEL_AREA[self._area]} en este servidor.", "warning")
            return
        nombres = list(self._texto_a_base_de_datos.values())
        self.db_combo.current(nombres.index(base_a_conservar) if base_a_conservar in nombres else 0)
        if self._obtener_base_de_datos_elegida() != base_ya_elegida or not self._dept_ids:
            self._set_step(PASO_DEPARTAMENTOS)
            self._al_elegir_empresa()

    def _al_elegir_empresa(self):
        """
        Empresa elegida: limpia lo dependiente de la anterior, recuerda el acceso, sugiere la
        carpeta de ESA empresa y carga sus departamentos y periodos (o sus ejercicios contables).
        """
        self._generacion_contexto += 1
        self._limpiar_departamentos()
        self._limpiar_catalogos_de_periodos()
        self._guardar_acceso_actual(self._obtener_base_de_datos_elegida())
        self._update_default_filename(reemplazar_carpeta=True)
        self._actualizar_vista_del_logo()
        if self._area == AREA_CONTABILIDAD:
            # Departamentos y periodos son tablas de Nóminas: en una base contable no existen.
            self._set_step(PASO_EMPRESA)
            self._cargar_ejercicios_contables()
            self._cargar_cuentas_contables()
            self._cargar_datos_de_cierre()
            return
        self._load_departments()
        self._cargar_catalogos_de_periodos()

    def _load_departments(self):
        """Inicia la extracción de los departamentos de la empresa seleccionada."""
        datos = self._construir_datos_conexion()
        server = datos.servidor
        db = self._obtener_base_de_datos_elegida()

        self._limpiar_departamentos()

        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_departamentos(datos, db),
            lambda df: self._depts_loaded(df, server, db),
            "cargar los departamentos",
        )

    def _depts_loaded(self, df, server=None, db=None):
        """Dibuja los departamentos y restaura los últimos seleccionados de ESA empresa."""
        for _, row in df.iterrows():
            self._dept_ids.append(row["Id"])
            self.dept_listbox.insert(tk.END, f"  {str(row['Id']):>4}  \u2502  {row['Descripcion']}")
        self._restaurar_departamentos_recordados(server, db)
        self._set_step(PASO_REPORTE)

    def _restaurar_departamentos_recordados(self, server, db):
        """Vuelve a seleccionar los departamentos que se usaron la última vez en esta empresa."""
        if server is None or db is None:
            return
        recordados = perfiles.obtener_memoria_empresa(server, db).get("ultimos_departamentos", [])
        # Se compara como texto para que no importe si el id llegó como int, numpy.int64 o str.
        recordados_como_texto = {str(i) for i in recordados}
        for posicion, id_departamento in enumerate(self._dept_ids):
            if str(id_departamento) in recordados_como_texto:
                self.dept_listbox.selection_set(posicion)
