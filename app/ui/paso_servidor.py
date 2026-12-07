"""Paso 1: servidor, autenticacion, contrasena y conexion."""

import tkinter as tk
from tkinter import messagebox

from config import credenciales, perfiles
from acceso_datos.conexion import DatosConexion, detect_sql_servers, get_installed_sql_drivers, probar_conexion
from acceso_datos.introspeccion import listar_bases_de_datos
from reportes.registro import AREA_CONTABILIDAD
from ui.constantes import PASO_EMPRESA, PASO_SERVIDOR
from ui.tema import C


class PasoServidor:
    """Parte de App; no se usa por separado."""

    def _set_auth_mode(self, mode: str):
        """Cambia entre la vista de Configuración Windows o SQL."""
        self._auth_mode = mode
        self._reiniciar_conexion()
        
        dim  = {"bg": C["surface"], "fg": C["text_mute"], "font": ("Segoe UI", 9)}
        act  = {"bg": C["accent"],  "fg": C["white"],     "font": ("Segoe UI", 9, "bold")}
        
        self._auth_win_btn.configure(**(act if mode == "windows" else dim))
        self._auth_sql_btn.configure(**(act if mode == "sql" else dim))
        
        if mode == "sql": 
            self._sql_auth_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 2))
        else: 
            self._sql_auth_frame.grid_remove()
            
        self._actualizar_indicador_password()
        self._log(f"Modo de autenticacion: {mode.upper()}", "info")

    def _rebuild_password_menu(self):
        """Reconstruye el menú "Probar comunes" solo con las contraseñas default de ContpaqI."""
        self._pwd_menu.delete(0, tk.END)
        for pw in credenciales.CONTRASENAS_DEFAULT_CONTPAQI:
            self._pwd_menu.add_command(
                label="(en blanco)" if pw == "" else pw, 
                command=lambda p=pw: (self.pass_entry.delete(0, tk.END), self.pass_entry.insert(0, p))
            )

    def _toggle_pass_visibility(self): 
        """Muestra u oculta los asteriscos de la contraseña (solo revela lo que se tecleó en esta sesión)."""
        self.pass_entry.configure(show="" if self._show_pass_var.get() else "\u2022")

    def _get_credentials(self): 
        """
        Retorna el usuario y contraseña a usar. La contraseña tecleada tiene prioridad;
        si el campo está vacío se usa la guardada (Administrador de credenciales o,
        sin almacén seguro, la de memoria de esta sesión). Sin ninguna: "" (en blanco).
        """
        if self._auth_mode != "sql": 
            return None, None
        usuario = self.user_entry.get().strip()
        tecleada = self.pass_entry.get()
        if tecleada:
            return usuario, tecleada
        guardada = credenciales.leer_password(self.server_combo.get().strip(), usuario)
        return usuario, guardada if guardada is not None else ""

    # ──────────────────────────────────────────────
    # CONTRASEÑA GUARDADA: indicador, olvidar, tooltip
    # ──────────────────────────────────────────────
    def _construir_indicador_password(self, parent):
        """Crea la etiqueta "contraseña guardada", el botón Olvidar y el aviso de sin almacén seguro."""
        fila = tk.Frame(parent, bg=C["card"])
        fila.grid(row=2, column=0, columnspan=3, sticky="w", pady=(0, 2))

        self._pwd_saved_label = tk.Label(fila, text="", bg=C["card"], fg=C["success"], font=("Segoe UI", 9, "bold"))
        self._pwd_saved_label.pack(side="left")

        self._forget_pwd_btn = self._mk_btn(fila, "Olvidar contraseña", self._olvidar_password, "ghost")
        # Se muestra solo cuando hay una contraseña guardada (ver _actualizar_indicador_password).

        self._no_secure_store_label = tk.Label(parent, text="", bg=C["card"], fg=C["warning"], font=("Segoe UI", 8))
        self._no_secure_store_label.grid(row=3, column=0, columnspan=3, sticky="w")
        if not credenciales.hay_almacen_seguro():
            self._no_secure_store_label.configure(text="\u26a0 No hay almacén seguro de contraseñas: se pedirá la contraseña en cada sesión.")

    def _actualizar_indicador_password(self):
        """Muestra "contraseña guardada" si hay una para el servidor+usuario actuales."""
        if not hasattr(self, "_pwd_saved_label"):
            return
        servidor = self.server_combo.get().strip()
        usuario = self.user_entry.get().strip()
        hay_guardada = (self._auth_mode == "sql" and credenciales.leer_password(servidor, usuario) is not None)
        if hay_guardada:
            texto = ("\U0001f512 contraseña guardada \u2714" if credenciales.hay_almacen_seguro()
                     else "\U0001f512 contraseña en memoria (solo esta sesión)")
            self._pwd_saved_label.configure(text=texto)
            self._forget_pwd_btn.pack(side="left", padx=(8, 0))
        else:
            self._pwd_saved_label.configure(text="")
            self._forget_pwd_btn.pack_forget()

    def _olvidar_password(self):
        """Borra la contraseña guardada de este servidor+usuario y limpia el campo."""
        servidor = self.server_combo.get().strip()
        usuario = self.user_entry.get().strip()
        credenciales.olvidar_password(servidor, usuario)
        self.pass_entry.delete(0, tk.END)
        self._actualizar_indicador_password()
        self._log("Contraseña olvidada: se pedirá de nuevo la próxima vez.", "info")

    def _guardar_password_tecleada(self, servidor, usuario, password):
        """
        Guarda la contraseña SOLO después de conectar con éxito (no tiene caso
        guardar una clave que no sirvió) y deja el campo vacío; el indicador la
        reemplaza para no mostrarla de nuevo.
        """
        quedo_en_almacen_seguro = credenciales.guardar_password(servidor, usuario, password)
        self.pass_entry.delete(0, tk.END)
        if quedo_en_almacen_seguro:
            self._log("Contraseña guardada en el Administrador de credenciales de Windows", "success")
        else:
            self._log("Contraseña recordada solo en memoria (no hay almacén seguro); no se escribió a disco.", "warning")
        self._actualizar_indicador_password()

    # ──────────────────────────────────────────────
    # PERIODOS (lista de raya) Y MES (ISN): listas que salen de la BD
    # ──────────────────────────────────────────────
    def _construir_datos_conexion(self):
        """DatosConexion del servidor actual: servidor + driver activo + credenciales + modo de autenticación."""
        usuario, password = self._get_credentials()
        return DatosConexion(self.server_combo.get().strip(), self._active_driver, usuario, password, self._auth_mode)

    def _reiniciar_conexion(self):
        """
        Vuelve al paso 1: olvida driver, empresas y departamentos del servidor anterior.
        También invalida los hilos que sigan corriendo para el servidor anterior.
        """
        self._generacion_contexto += 1
        self._active_driver = None
        self._acceso_conectado = None
        self.conn_indicator.configure(text="\u25cf  Sin probar", fg=C["text_mute"])
        self.db_combo["values"] = ()
        self.db_combo.set("")
        self._empresas_descubiertas = []
        self._texto_a_base_de_datos = {}
        self._limpiar_departamentos()
        self._limpiar_catalogos_de_periodos()
        self._actualizar_vista_del_logo()
        self._set_step(PASO_SERVIDOR)

    def _al_terminar_de_editar_acceso(self):
        """Al salir del campo servidor/usuario: si cambió respecto a lo conectado, limpia; refresca el indicador."""
        acceso_actual = (self.server_combo.get().strip(), self.user_entry.get().strip())
        if self._acceso_conectado is not None and acceso_actual != self._acceso_conectado:
            self._reiniciar_conexion()
        self._actualizar_indicador_password()

    # ──────────────────────────────────────────────
    # MEMORIA DEL ÚLTIMO ACCESO
    # ──────────────────────────────────────────────
    def _guardar_acceso_actual(self, base_de_datos=None, reporte=None, area_de_la_base=None):
        """
        Guarda servidor, modo, usuario y driver. Si no se indica empresa, se conserva
        la recordada solo si el servidor es el mismo (otra empresa de otro servidor no aplica).
        El reporte elegido se guarda cuando se manda; si no, se conserva el anterior.
        La empresa de la pestaña Contabilidad se guarda aparte de la de Nómina;
        'area_de_la_base' la indica quien termina un reporte, porque el usuario pudo cambiar de pestaña.
        """
        servidor = self.server_combo.get().strip()
        base_contabilidad = None
        if (area_de_la_base or self._area) == AREA_CONTABILIDAD and base_de_datos is not None:
            base_contabilidad, base_de_datos = base_de_datos, None
        if base_de_datos is None:
            anterior = perfiles.obtener_ultimo_acceso()
            base_de_datos = anterior.get("base_de_datos", "") if anterior.get("servidor") == servidor else ""
        try:
            perfiles.guardar_ultimo_acceso(servidor, self._auth_mode, self.user_entry.get().strip(),
                                           self._active_driver or "", base_de_datos, reporte=reporte,
                                           area=self._area, base_contabilidad=base_contabilidad)
        except Exception as error:
            self._log(f"No se pudo guardar la memoria de último acceso: {error}", "warning")

    def _registrar_conexion_exitosa(self, servidor, usuario, driver):
        """Marca la conexión como lista (paso 2) y la recuerda para el próximo arranque."""
        self._active_driver = driver
        self._acceso_conectado = (servidor, usuario)
        self.conn_indicator.configure(text=f"\u25cf  Conectado \u2714 [{driver}]", fg=C["success"])
        self._set_step(PASO_EMPRESA)
        self._guardar_acceso_actual()

    # ──────────────────────────────────────────────
    # RUTINAS PRINCIPALES (Threads)
    # ──────────────────────────────────────────────
    def _auto_check_passwords(self):
        """Prueba las contraseñas default de ContpaqI contra el servidor elegido por el usuario."""
        server = self.server_combo.get().strip()
        user = self.user_entry.get().strip()
        
        if not server or not user: 
            messagebox.showwarning("Aviso", "Selecciona el servidor y escribe el usuario SQL primero.")
            return
            
        self._log("Probando las contraseñas default de ContpaqI en el servidor seleccionado...", "info")
        self.conn_indicator.configure(text="● Buscando password...", fg=C["warning"])
        self._auto_pwd_btn.configure(state="disabled")

        def _work():
            for pwd in credenciales.CONTRASENAS_DEFAULT_CONTPAQI:
                self._publicar_en_ui(self._log, f"Probando: '{pwd or '(en blanco)'}'...", "default")
                
                ok, driver, err = probar_conexion(server, user, pwd, "sql", timeout=3)
                if ok: 
                    return pwd, driver
            return None

        self._ejecutar_en_hilo(
            _work,
            lambda resultado: self._auto_check_terminado(server, user, resultado),
            "buscar la contraseña default",
            al_fallar=self._auto_check_fail,
        )

    def _auto_check_terminado(self, server, user, resultado):
        """Decide entre éxito y fallo según lo que devolvió el hilo de búsqueda."""
        if resultado is None:
            self._auto_check_fail()
        else:
            self._auto_check_success(server, user, *resultado)

    def _auto_check_success(self, server, user, pwd, driver):
        """Se ejecuta cuando la búsqueda encuentra la contraseña correcta: la guarda en el almacén seguro."""
        self._registrar_conexion_exitosa(server, user, driver)
        self._guardar_password_tecleada(server, user, pwd)
        self._auto_pwd_btn.configure(state="normal")
        self._log("Contraseña default de ContpaqI encontrada.", "success")

    def _auto_check_fail(self):
        """Se ejecuta si ninguna contraseña default funcionó (o si el hilo falló)."""
        self.conn_indicator.configure(text="● Fallo", fg=C["danger"])
        self._auto_pwd_btn.configure(state="normal")
        self._log("Ninguna contraseña default de ContpaqI funcionó.", "error")

    def _start_scan(self):
        """Inicia el escaneo de red en segundo plano para no congelar la app."""
        self.scan_btn.configure(text="\u23f3 Buscando...", state="disabled")
        self._ejecutar_en_hilo(detect_sql_servers, self._scan_done, "buscar servidores en la red",
                               al_fallar=self._scan_terminado_sin_resultado, depende_del_contexto=False)

    def _scan_terminado_sin_resultado(self):
        self.scan_btn.configure(text="\U0001f50d Buscar", state="normal")

    def _scan_done(self, servers):
        """
        Recibe la lista de servidores tras el escaneo. Solo llena el combo: NO pisa el
        servidor recordado ni el que el usuario ya haya escrito.
        """
        servidores = list(servers)
        recordado = self.server_combo.get().strip()
        if recordado and recordado not in servidores:
            servidores.insert(0, recordado)
        self.server_combo["values"] = servidores
        if servidores and not recordado:
            self.server_combo.set(servidores[0])
            self._actualizar_indicador_password()
        self.scan_btn.configure(text="\U0001f50d Buscar", state="normal")

    def _on_server_pick(self):
        """Resetea el estado si el usuario cambia el servidor del dropdown."""
        self._reiniciar_conexion()
        self._actualizar_indicador_password()

    def _test_conn(self):
        """Prueba la conexión SQL (o Windows) en un hilo."""
        server = self.server_combo.get().strip()
        user, password = self._get_credentials()
        password_tecleada = bool(self.pass_entry.get()) and self._auth_mode == "sql"
        self._ejecutar_en_hilo(
            lambda: probar_conexion(server, user, password, self._auth_mode),
            lambda resultado: self._test_done(server, user, password, password_tecleada, *resultado),
            "probar la conexión",
            al_fallar=lambda: self.conn_indicator.configure(text="\u25cf  Fallo", fg=C["danger"]),
        )

    def _test_done(self, server, user, password, password_tecleada, ok, driver, err):
        """Maneja el resultado de la conexión SQL."""
        if ok:
            self._registrar_conexion_exitosa(server, user or "", driver)
            if password_tecleada:
                self._guardar_password_tecleada(server, user, password)
        else: 
            self.conn_indicator.configure(text="\u25cf  Fallo", fg=C["danger"])
            self._log(f"Error al conectar: {err}", "error")

    # ──────────────────────────────────────────────
    # CONEXIÓN AUTOMÁTICA AL ARRANCAR
    # ──────────────────────────────────────────────
    def _conectar_automaticamente(self):
        """
        Si hay contraseña guardada para el último servidor+usuario, conecta y carga
        empresas sin que el usuario haga nada. Si falla, se queda en el paso 1 con el
        error en el log (sin ventanas emergentes).
        """
        servidor = self.server_combo.get().strip()
        usuario = self.user_entry.get().strip()
        if self._auth_mode != "sql" or not servidor or not usuario:
            return
        password = credenciales.leer_password(servidor, usuario)
        if password is None or self.pass_entry.get():
            return
        if not get_installed_sql_drivers():
            return

        self._actualizar_indicador_password()
        self.conn_indicator.configure(text="\u25cf  Conectando...", fg=C["warning"])
        self._log(f"Conectando automáticamente a {servidor}...", "info")

        def _conectar_y_listar_empresas():
            ok, driver, err = probar_conexion(servidor, usuario, password, "sql")
            if not ok:
                raise RuntimeError(err)
            datos = DatosConexion(servidor, driver, usuario, password, "sql")
            return driver, listar_bases_de_datos(datos)

        self._ejecutar_en_hilo(
            _conectar_y_listar_empresas,
            lambda resultado: self._conexion_automatica_lista(servidor, usuario, *resultado),
            "conectar automáticamente",
            al_fallar=self._conexion_automatica_fallo,
        )

    def _conexion_automatica_lista(self, servidor, usuario, driver, empresas):
        """Conexión automática exitosa: carga empresas y preselecciona la última usada."""
        self._registrar_conexion_exitosa(servidor, usuario, driver)
        self._dbs_loaded(empresas)

    def _conexion_automatica_fallo(self):
        """Falló la conexión automática: queda el paso 1 para que el usuario corrija."""
        self.conn_indicator.configure(text="\u25cf  Fallo", fg=C["danger"])
        self._set_step(PASO_SERVIDOR)
