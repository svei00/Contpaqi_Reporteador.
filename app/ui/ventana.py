"""Ventana principal: arma la pantalla y junta los pasos (un modulo por paso en app/ui/).

La conexion, las consultas y los reportes viven en acceso_datos/, mapeo_esquema/, reportes/
y exportacion/ (ninguno de ellos importa tkinter).
"""

import os
import tkinter as tk
from tkinter import ttk

from config import credenciales, perfiles
from acceso_datos.conexion import get_installed_sql_drivers
from reportes.registro import AREA_CONTABILIDAD, AREA_NOMINA
from ui.bitacora_e_hilos import BitacoraEHilos
from ui.catalogos_de_periodos import CatalogosDePeriodos
from ui.constantes import PASO_SERVIDOR, STEPS
from ui.controles import Controles
from ui.filtro_auxiliar import FiltroAuxiliar
from ui.filtro_papel import FiltroPapel
from ui.filtro_polizas import FiltroPolizas
from ui.filtro_balanza import FiltroBalanza
from ui.filtro_cierre import FiltroCierre
from ui.filtro_cobertura import FiltroCobertura
from ui.filtro_comparativo import FiltroComparativo
from ui.filtro_dispersion import FiltroDispersion
from ui.filtro_fechas_y_provision import FiltroFechasYProvision
from ui.filtro_isn import FiltroIsn
from ui.nombres_de_archivo import NombresDeArchivo
from ui.paso_empresa import PasoEmpresa
from ui.paso_exportar import PasoExportar
from ui.paso_reporte import PasoReporte
from ui.paso_servidor import PasoServidor
from ui.pestanas import PestanasDeArea
from ui.tema import C


# Los silenciadores de advertencias de pandas (SQLAlchemy/DBAPI2), la lista de drivers
# ODBC por prioridad, la cadena de conexión, la detección de servidores, la lectura de
# bases/departamentos y export_data ya no viven aquí: se movieron al motor
# (acceso_datos/ y reportes/), con sus comentarios.

# ──────────────────────────────────────────────
# CONTRASEÑAS Y MEMORIA DE ACCESO
# ──────────────────────────────────────────────
# Antes aquí vivían load_config/save_config/load_known_passwords/save_known_password,
# que guardaban la contraseña en config.json en texto plano. Ya no existen:
#   - la contraseña va al Administrador de credenciales de Windows (config/credenciales.py)
#   - servidor/usuario/empresa/carpeta van a profiles.json sin secretos (config/perfiles.py)

# Modo SDK retirado de la UI (hallazgo 1.7.a del HANDOFF): era una función muerta,
# sdk_test_connection siempre devolvía "fallo" porque el SDK de ContpaqI es de 32 bits
# y Python es de 64. Se eliminaron SDK_INSTALL_PATHS, detect_contpaqi_path y
# sdk_test_connection; la autenticación soportada es Windows o SQL Server.

# ──────────────────────────────────────────────
# INTERFAZ GRÁFICA PRINCIPAL
# ──────────────────────────────────────────────
class App(PestanasDeArea,
          BitacoraEHilos,
          Controles,
          PasoServidor,
          PasoEmpresa,
          PasoReporte,
          NombresDeArchivo,
          FiltroCobertura,
          FiltroDispersion,
          FiltroFechasYProvision,
          FiltroComparativo,
          FiltroIsn,
          FiltroBalanza,
          FiltroAuxiliar,
          FiltroPolizas,
          FiltroPapel,
          FiltroCierre,
          CatalogosDePeriodos,
          PasoExportar):
    def __init__(self, root):
        self.root = root
        self.root.title("Excel SolutionsV \u00b7 Reporteador ContpaqI")
        self.root.configure(bg=C["bg"])
        self.root.resizable(True, True)
        self.root.minsize(800, 820)

        # Memoria del último acceso (servidor, modo, usuario, empresa). Sin secretos.
        todos_los_perfiles, self._avisos_de_perfiles = perfiles.cargar_perfiles_con_avisos()
        self._ultimo_acceso = todos_los_perfiles["ultimo_acceso"]
        # Pestaña activa (Nómina o Contabilidad); se recuerda entre sesiones.
        recordada = self._ultimo_acceso.get("area")
        self._area = recordada if recordada in (AREA_NOMINA, AREA_CONTABILIDAD) else AREA_NOMINA
        self._dept_ids      = []
        self._filter_active = True
        self._active_driver = None
        self._auth_mode     = "sql"
        # (servidor, usuario) con el que se logró conectar; sirve para detectar que el
        # usuario cambió de servidor y limpiar todo lo que dependía del anterior.
        self._acceso_conectado = None
        # Se incrementa cada vez que cambia el servidor o la empresa. Los hilos
        # lentos que terminan después de un cambio comparan este número y, si ya
        # no coincide, descartan su resultado (aislamiento entre empresas).
        self._generacion_contexto = 0

        # Reporte elegido en el paso 4 (id del CATALOGO_REPORTES).
        self._reporte_id = None
        self._reporte_por_area = {}   # último reporte elegido en cada pestaña
        # Empresas que devolvió el servidor (TODAS, ya sin las BD del sistema) y el
        # diccionario "texto del combo" -> nombre real de la BD. Las pestañas re-filtran
        # esta lista por tipo de sistema SIN volver a consultar.
        self._empresas_descubiertas = []
        self._texto_a_base_de_datos = {}
        # Catálogos de periodos de la empresa activa (DataFrames de catalogos_nomina).
        self._tipos_periodo = None
        self._periodos = None
        # Cada vez que se pide una lista que depende de otra (ejercicios, periodos, tipos
        # del mes) se numera la solicitud: si el usuario cambia el combo otra vez antes de
        # que llegue la respuesta anterior, la respuesta vieja se descarta.
        self._numero_de_solicitud = {"ejercicios": 0, "periodos": 0, "tipos_del_mes": 0,
                                     "ejercicios_comparativo": 0, "periodos_comparativo": 0}
        # Periodos que ofrece el panel del comparativo (tiene sus propios combos de tipo/ejercicio/periodo).
        self._periodos_comparativo = None
        # Último concepto de pago que la propia aplicación sugirió (dispersión): sirve para saber si el
        # usuario lo editó (entonces no se pisa al cambiar de periodo).
        self._concepto_pago_automatico = ""

        self._apply_styles()
        self._build_ui()
        self._center_window(860, 980)
        self._aplicar_modo_recordado()

        self._registrar_mensajes_de_arranque()

        # Inicia la búsqueda automática de servidores en la red (solo llena el combo)
        self.root.after(400, self._start_scan)
        # Si hay contraseña guardada para el último acceso, conecta sola.
        self.root.after(700, self._conectar_automaticamente)

    def _registrar_mensajes_de_arranque(self):
        """Escribe en el log los avisos iniciales: drivers, perfiles dañados, config.json viejo, almacén seguro."""
        installed = get_installed_sql_drivers()
        if installed:
            self._log(f"Drivers ODBC encontrados: {', '.join(installed)}", "info")
        else:
            self._log("ERROR CRITICO: No hay ningún driver ODBC de SQL Server instalado.", "error")

        for aviso in self._avisos_de_perfiles:
            self._log(aviso, "warning")

        # Solo se AVISA de que existe; jamás se lee (podría traer una contraseña en claro).
        if os.path.exists(os.path.join(perfiles.RAIZ_DEL_PROYECTO, "config.json")):
            self._log("config.json ya no se usa; puedes borrarlo.", "warning")

        if not credenciales.hay_almacen_seguro():
            self._log("No hay almacén seguro de contraseñas: se pedirá la contraseña en cada sesión.", "warning")

    def _aplicar_modo_recordado(self):
        """Pone el modo de autenticación del último acceso (el modo SDK ya no existe)."""
        modo = self._ultimo_acceso.get("modo_auth", "sql")
        self._set_auth_mode(modo if modo in ("windows", "sql") else "sql")

    def _apply_styles(self):
        """Define los estilos globales usando ttk.Style"""
        s = ttk.Style()
        s.theme_use("clam")
        
        s.configure("TFrame", background=C["bg"])
        s.configure("TLabelframe", background=C["card"], foreground=C["text_dim"], bordercolor=C["border"], relief="flat", padding=10)
        s.configure("TLabelframe.Label", background=C["card"], foreground=C["accent2"], font=("Segoe UI", 9, "bold"))
        
        s.configure("TCombobox", fieldbackground=C["surface"], background=C["surface"], foreground=C["text"], selectbackground=C["accent"], selectforeground=C["white"], bordercolor=C["border"], arrowcolor=C["accent2"], insertcolor=C["white"])
        s.map("TCombobox", fieldbackground=[("readonly", C["surface"])], foreground=[("readonly", C["text"])], insertcolor=[("focus", C["white"])])
        
        s.configure("TEntry", fieldbackground=C["surface"], foreground=C["text"], bordercolor=C["border"], insertcolor=C["text"])
        s.configure("Vertical.TScrollbar", background=C["surface"], troughcolor=C["bg"], arrowcolor=C["text_dim"], bordercolor=C["border"])
        s.configure("TProgressbar", troughcolor=C["surface"], background=C["success"], bordercolor=C["border"])

    def _build_ui(self):
        """Construye todos los elementos visuales de la aplicación paso a paso."""
        root = self.root

        # --- CABECERA SUPERIOR ---
        hdr = tk.Frame(root, bg=C["accent"], height=52)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        
        tk.Label(hdr, text="  \u2b21  Excel SolutionsV", bg=C["accent"], fg=C["white"], font=("Segoe UI", 14, "bold")).pack(side="left", padx=18, pady=10)
        tk.Label(hdr, text="Reporteador ContpaqI", bg=C["accent"], fg="#BFD9FF", font=("Segoe UI", 10)).pack(side="left", pady=10)

        self._construir_pestanas(root)

        # --- BARRA DE PASOS ---
        self._step_labels = []
        step_bar = tk.Frame(root, bg=C["surface"], height=46)
        step_bar.pack(fill="x")
        step_bar.pack_propagate(False)
        
        inner = tk.Frame(step_bar, bg=C["surface"])
        inner.pack(fill="both", expand=True)
        
        for i, label in enumerate(STEPS):
            if i > 0: 
                tk.Label(inner, text=" \u203a ", bg=C["surface"], fg=C["text_mute"], font=("Segoe UI", 14, "bold")).pack(side="left")
            lbl = tk.Label(inner, text=f"  {label}  ", bg=C["step_idle"], fg=C["text_mute"], font=("Segoe UI", 9, "bold"), padx=4, pady=5)
            lbl.pack(side="left", fill="y", padx=2, pady=5)
            self._step_labels.append(lbl)
            
        self._set_step(PASO_SERVIDOR)

        # --- CONTENEDOR PRINCIPAL CON SCROLL ---
        wrap = tk.Frame(root, bg=C["bg"])
        wrap.pack(fill="both", expand=True)
        
        canvas = tk.Canvas(wrap, bg=C["bg"], highlightthickness=0)
        vscroll = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vscroll.set)
        vscroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        
        body = tk.Frame(canvas, bg=C["bg"], padx=16, pady=14)
        bid = canvas.create_window((0, 0), window=body, anchor="nw")
        
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(bid, width=e.width))
        body.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        # ==========================================
        # PASO 1: SERVIDOR
        # ==========================================
        s1 = ttk.LabelFrame(body, text="  \U0001f50c  Paso 1 \u2014 Servidor SQL")
        s1.pack(fill="x", pady=(0, 8))

        tk.Label(s1, text="Servidor:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=3)
        
        self.server_combo = ttk.Combobox(s1, width=34, state="normal", font=("Segoe UI", 10))
        self.server_combo.grid(row=0, column=1, sticky="ew", pady=3)
        self.server_combo.bind("<<ComboboxSelected>>", lambda e: self._on_server_pick())
        
        # Servidor recordado del último acceso (el escaneo de red NO lo pisa).
        if self._ultimo_acceso.get("servidor"): 
            self.server_combo.set(self._ultimo_acceso["servidor"])
        # Si el usuario teclea otro servidor a mano, al salir del campo se limpia lo dependiente.
        self.server_combo.bind("<FocusOut>", lambda e: self._al_terminar_de_editar_acceso())
        self.server_combo.bind("<Return>", lambda e: self._al_terminar_de_editar_acceso())

        self.scan_btn = self._mk_btn(s1, "\U0001f50d Buscar", self._start_scan, "secondary")
        self.scan_btn.grid(row=0, column=2, padx=(6, 0), pady=3)

        # Modos de Autenticación
        auth_frame = tk.Frame(s1, bg=C["card"])
        auth_frame.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(6, 2))
        
        tk.Label(auth_frame, text="Modo:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).pack(side="left", padx=(0, 8))

        self._auth_win_btn = tk.Button(auth_frame, text="🖥  Windows", command=lambda: self._set_auth_mode("windows"), bg=C["surface"], fg=C["text_mute"], activebackground=C["border"], activeforeground=C["white"], font=("Segoe UI", 9), relief="flat", cursor="hand2", padx=8, pady=3)
        self._auth_win_btn.pack(side="left", padx=(0, 3))

        self._auth_sql_btn = tk.Button(auth_frame, text="🔑  SQL Server", command=lambda: self._set_auth_mode("sql"), bg=C["accent"], fg=C["white"], activebackground="#255EAA", activeforeground=C["white"], font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=8, pady=3)
        self._auth_sql_btn.pack(side="left", padx=(0, 3))
        # (El botón "ContpaqI SDK" se retiró: era una función muerta, ver nota arriba.)

        # Configuración SQL
        self._sql_auth_frame = tk.Frame(s1, bg=C["card"])
        self._sql_auth_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 2))

        tk.Label(self._sql_auth_frame, text="Usuario:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=3)
        
        self.user_entry = tk.Entry(self._sql_auth_frame, width=20, font=("Segoe UI", 10), bg=C["surface"], fg=C["text"], insertbackground=C["white"], relief="flat", highlightthickness=1, highlightcolor=C["accent"], highlightbackground=C["border"])
        self.user_entry.grid(row=0, column=1, sticky="w", pady=3)
        self.user_entry.insert(0, self._ultimo_acceso.get("usuario_sql") or "sa")
        self.user_entry.bind("<FocusOut>", lambda e: self._al_terminar_de_editar_acceso())
        self.user_entry.bind("<Return>", lambda e: self._al_terminar_de_editar_acceso())

        tk.Label(self._sql_auth_frame, text="Password:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", padx=(0, 8), pady=3)
        
        self.pass_entry = tk.Entry(self._sql_auth_frame, width=20, font=("Segoe UI", 10), bg=C["surface"], fg=C["text"], insertbackground=C["white"], show="\u2022", relief="flat", highlightthickness=1, highlightcolor=C["accent"], highlightbackground=C["border"])
        self.pass_entry.grid(row=1, column=1, sticky="w", pady=3)

        pass_ctrl = tk.Frame(self._sql_auth_frame, bg=C["card"])
        pass_ctrl.grid(row=1, column=2, sticky="w", padx=(8, 0))

        self._show_pass_var = tk.BooleanVar(value=False)
        tk.Checkbutton(pass_ctrl, text="Mostrar", variable=self._show_pass_var, command=self._toggle_pass_visibility, bg=C["card"], fg=C["text_dim"], activebackground=C["card"], selectcolor=C["surface"], font=("Segoe UI", 8), relief="flat").pack(side="left")

        self._pwd_menu_btn = tk.Menubutton(pass_ctrl, text="\u25be Probar comunes (default ContpaqI)", bg=C["surface"], fg=C["accent2"], font=("Segoe UI", 8), relief="flat", cursor="hand2", activebackground=C["border"], activeforeground=C["white"])
        self._pwd_menu_btn.pack(side="left", padx=(6, 0))
        
        self._pwd_menu = tk.Menu(self._pwd_menu_btn, tearoff=0, bg=C["surface"], fg=C["text"], activebackground=C["accent"], activeforeground=C["white"], font=("Consolas", 9))
        self._pwd_menu_btn["menu"] = self._pwd_menu
        self._rebuild_password_menu()

        # El Boton Magico de Auto-Busqueda
        self._auto_pwd_btn = tk.Button(pass_ctrl, text="⚡ Auto-Buscar", command=self._auto_check_passwords, bg=C["accent"], fg=C["white"], activebackground="#255EAA", activeforeground=C["white"], font=("Segoe UI", 8, "bold"), relief="flat", cursor="hand2", padx=6, pady=2)
        self._auto_pwd_btn.pack(side="left", padx=(6, 0))
        self._poner_tooltip(self._auto_pwd_btn, "Prueba las contraseñas default de ContpaqI en el servidor seleccionado")

        # Indicador de contraseña guardada + botón para olvidarla + aviso de sin almacén seguro
        self._construir_indicador_password(self._sql_auth_frame)

        # Indicador de conexión
        self.conn_indicator = tk.Label(s1, text="\u25cf  Sin probar", bg=C["card"], fg=C["text_mute"], font=("Segoe UI", 9, "bold"))
        self.conn_indicator.grid(row=3, column=1, sticky="w", pady=(4, 2))
        
        self._mk_btn(s1, "\u26a1 Probar conexion", self._test_conn, "ghost").grid(row=3, column=2, padx=(6, 0), pady=(4, 2))
        s1.columnconfigure(1, weight=1)

        # ==========================================
        # PASO 2: EMPRESA
        # ==========================================
        s2 = ttk.LabelFrame(body, text="  \U0001f3e2  Paso 2 \u2014 Empresa (base de datos)")
        s2.pack(fill="x", pady=(0, 8))
        
        tk.Label(s2, text="Empresa:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", padx=(0, 8))
        
        # El combo muestra "[N\u00f3minas] Nombre empresa (bd)"; _obtener_base_de_datos_elegida()
        # traduce ese texto al nombre real de la BD.
        self.db_combo = ttk.Combobox(s2, width=50, state="readonly", font=("Segoe UI", 10))
        self.db_combo.grid(row=0, column=1, sticky="ew", pady=4)
        self.db_combo.bind("<<ComboboxSelected>>", lambda e: self._al_elegir_empresa())

        self.load_db_btn = self._mk_btn(s2, "\u21bb Cargar empresas", self._load_databases, "primary")
        self.load_db_btn.grid(row=0, column=2, padx=(8, 0))

        self._construir_fila_de_logo(s2, fila=1)
        s2.columnconfigure(1, weight=1)

        # ==========================================
        # PASO 3: DEPARTAMENTOS
        # ==========================================
        s3 = ttk.LabelFrame(body, text="  \U0001f4c2  Paso 3 \u2014 Departamentos (Clic = multiple)")
        s3.pack(fill="x", pady=(0, 8))
        
        # La pestaña Contabilidad cambia la lista por esta nota (ver pestanas._mostrar_area).
        self._nota_sin_departamentos = tk.Label(
            s3, text="No aplica en Contabilidad: las cuentas se eligen en el paso 4.", bg=C["card"],
            fg=C["text_dim"], font=("Segoe UI", 9), anchor="w")
        self._marco_de_departamentos = lw = tk.Frame(s3, bg=C["card"])
        lw.pack(fill="x")
        
        self.dept_listbox = tk.Listbox(lw, selectmode=tk.MULTIPLE, bg=C["surface"], fg=C["text"], selectbackground=C["accent"], selectforeground=C["white"], font=("Consolas", 10), height=5, relief="flat", bd=0, activestyle="none", highlightthickness=1, highlightcolor=C["border"], highlightbackground=C["border"])
        self.dept_listbox.pack(side="left", fill="both", expand=True)
        
        sb = ttk.Scrollbar(lw, orient="vertical", command=self.dept_listbox.yview)
        sb.pack(side="right", fill="y")
        self.dept_listbox.configure(yscrollcommand=sb.set)

        # ==========================================
        # PASO 4: FILTROS
        # ==========================================
        self._construir_paso_reporte(body)

        # ==========================================
        # PASO 5: ARCHIVO Y EXPORTACION
        # ==========================================
        s5 = ttk.LabelFrame(body, text="  \U0001f4be  Paso 5 \u2014 Archivo de salida")
        s5.pack(fill="x", pady=(0, 10))
        
        tk.Label(s5, text="Ruta:", bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", padx=(0, 8))
        
        self.file_entry = tk.Entry(s5, width=38, font=("Segoe UI", 10), bg=C["surface"], fg=C["text"], insertbackground=C["white"], relief="flat", highlightthickness=1, highlightcolor=C["accent"], highlightbackground=C["border"])
        self.file_entry.grid(row=0, column=1, sticky="ew", pady=4)
        
        self._mk_btn(s5, "\U0001f4c1 Examinar", self._select_file, "ghost").grid(row=0, column=2, padx=(8, 0))
        s5.columnconfigure(1, weight=1)

        self.progress = ttk.Progressbar(body, mode="indeterminate")

        self.gen_btn = tk.Button(body, text="  \u25b6   Generar Reporte a Excel", command=self._execute, bg=C["success"], fg=C["white"], activebackground="#189B52", activeforeground=C["white"], font=("Segoe UI", 12, "bold"), relief="flat", cursor="hand2", pady=14)
        self.gen_btn.pack(fill="x", pady=(0, 10))

        # ==========================================
        # PANEL DE LOGS (Con botones funcionales)
        # ==========================================
        log_hdr = tk.Frame(body, bg=C["bg"])
        log_hdr.pack(fill="x", pady=(0, 4))
        
        tk.Label(log_hdr, text="\U0001f4cb  Log de actividad", bg=C["bg"], fg=C["text_dim"], font=("Segoe UI", 9, "bold")).pack(side="left")
        
        self._mk_btn(log_hdr, "\U0001f4cb Copiar log", self._copy_log, "ghost").pack(side="right")
        self._mk_btn(log_hdr, "\u2715 Limpiar", self._clear_log, "ghost").pack(side="right", padx=(0, 6))

        self.log_box = tk.Text(body, bg=C["log_bg"], fg="#A8F0C6", font=("Consolas", 9), height=12, relief="flat", bd=0, state="disabled", wrap="word", highlightthickness=1, highlightcolor=C["border"], highlightbackground=C["border"])
        self.log_box.pack(fill="x", pady=(0, 6))
        
        self.log_box.tag_config("info", foreground="#5BA3FF")
        self.log_box.tag_config("success", foreground=C["success"])
        self.log_box.tag_config("warning", foreground=C["warning"])
        self.log_box.tag_config("error", foreground="#FF6B6B")
        self.log_box.tag_config("default", foreground="#A8F0C6")
        self.log_box.tag_config("ts", foreground=C["text_mute"])

        self._status_var = tk.StringVar(value="Listo.")
        
        # Restaura el último reporte elegido (o el primero de la pestaña) y con eso asigna el nombre
        # inicial del archivo. Va al final porque necesita que ya exista la caja de ruta.
        self._mostrar_area()

    def _set_step(self, step):
        """Actualiza el color de la barra de pasos en la parte superior."""
        for i, lbl in enumerate(self._step_labels):
            if i < step: 
                lbl.configure(bg=C["step_done"], fg=C["success"])
            elif i == step: 
                lbl.configure(bg=C["step_act"], fg=C["accent2"])
            else: 
                lbl.configure(bg=C["step_idle"], fg=C["text_mute"])

    def _center_window(self, w, h):
        """Centra la ventana principal en el monitor del usuario."""
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
