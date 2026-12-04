# =====================================================================
# contpaqi_export_pro.py (ULTRA PRO v15 - Filtros y Totales Ajustados)
# Excel SolutionsV — Reporteador de Nominas ContpaqI
#
# Este archivo es SOLO la interfaz gráfica (Tkinter). La conexión, las consultas
# y los reportes viven en los paquetes acceso_datos/, mapeo_esquema/, reportes/
# y exportacion/ (ninguno de ellos importa tkinter).
# =====================================================================

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import re
import datetime
import os

from config import perfiles, credenciales
from acceso_datos.conexion import DatosConexion, detect_sql_servers, get_installed_sql_drivers, probar_conexion
from acceso_datos.introspeccion import TIPO_NOMINAS, listar_bases_de_datos
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError
from reportes import catalogos_nomina
from reportes.catalogos_nomina import NOMBRES_MESES
from reportes.registro import CATALOGO_REPORTES, obtener_reporte

# Los silenciadores de advertencias de pandas (SQLAlchemy/DBAPI2), la lista de drivers
# ODBC por prioridad, la cadena de conexión, la detección de servidores, la lectura de
# bases/departamentos y export_data ya no viven aquí: se movieron al motor
# (acceso_datos/ y reportes/), con sus comentarios.


# ──────────────────────────────────────────────
# COLORES Y ESTILOS DE LA INTERFAZ
# ──────────────────────────────────────────────
C = {
    "bg":        "#0F1117", 
    "surface":   "#1A1D27", 
    "card":      "#22263A",
    "border":    "#2E3250", 
    "accent":    "#3182DF", 
    "accent2":   "#5BA3FF",
    "success":   "#21B868", 
    "danger":    "#E74C3C", 
    "warning":   "#F4A62A",
    "text":      "#E8ECF0", 
    "text_dim":  "#7B8499", 
    "text_mute": "#454B63",
    "white":     "#FFFFFF", 
    "step_done": "#1A3A22", 
    "step_act":  "#0D2340",
    "step_idle": "#181B2A", 
    "log_bg":    "#0A0D14",
}
# El paso 4 es nuevo: elegir QUÉ reporte generar (trabajadores, lista de raya, ISN, validación).
STEPS = ["1  Servidor", "2  Empresa", "3  Departamentos", "4  Reporte", "5  Exportar"]
# Índices de STEPS para no andar escribiendo números sueltos en el código.
PASO_SERVIDOR, PASO_EMPRESA, PASO_DEPARTAMENTOS, PASO_REPORTE, PASO_EXPORTAR = range(5)

class OpcionesInvalidasError(Exception):
    """Falta o está mal un dato que el usuario debe corregir antes de generar (el mensaje ya viene en español claro)."""


# Texto del combo "Agrupar por" -> valor que entiende el generador de la lista de raya.
OPCIONES_DE_AGRUPACION = {
    "Departamento": "departamento",
    "Tipo de contrato": "tipo_contrato",
    "Sin agrupar": "ninguno",
}
# Criterios de asignación de periodos al mes (ISN): texto visible -> valor del generador.
CRITERIOS_ISN = [
    ("fecha_fin", "Fecha fin del periodo dentro del mes"),
    ("mes_contpaqi", "Mes asignado por ContpaqI"),
    ("proporcional", "Proporcional por días naturales"),
]
# Cómo se reconoce un nombre de archivo que la propia aplicación sugirió (y que por
# tanto se puede reemplazar sin pisar un nombre que el usuario personalizó).
PATRONES_DE_NOMBRE_SUGERIDO = [
    r"^(Trabajadores Activos|Todos los Trabajadores) al \d{2}-\d{2}-\d{4}\.xlsx$",
    r"^Lista de raya( .+ \d+-\d{4} \(\d{2}-\d{2} al \d{2}-\d{2}\))?\.xlsx$",
    r"^ISN \S+ \d{4}\.xlsx$",
    r"^Validacion de datos al \d{2}-\d{2}-\d{4}\.xlsx$",
]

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
class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel SolutionsV \u00b7 Reporteador de N\u00f3minas ContpaqI")
        self.root.configure(bg=C["bg"])
        self.root.resizable(True, True)
        self.root.minsize(800, 820)

        # Memoria del último acceso (servidor, modo, usuario, empresa). Sin secretos.
        todos_los_perfiles, self._avisos_de_perfiles = perfiles.cargar_perfiles_con_avisos()
        self._ultimo_acceso = todos_los_perfiles["ultimo_acceso"]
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
        # Empresas que devolvió el servidor (TODAS, ya sin las BD del sistema) y el
        # diccionario "texto del combo" -> nombre real de la BD. El checkbox "Mostrar
        # también bases que no son de Nóminas" re-filtra esta lista SIN volver a consultar.
        self._empresas_descubiertas = []
        self._texto_a_base_de_datos = {}
        # Catálogos de periodos de la empresa activa (DataFrames de catalogos_nomina).
        self._tipos_periodo = None
        self._periodos = None
        # Cada vez que se pide una lista que depende de otra (ejercicios, periodos, tipos
        # del mes) se numera la solicitud: si el usuario cambia el combo otra vez antes de
        # que llegue la respuesta anterior, la respuesta vieja se descarta.
        self._numero_de_solicitud = {"ejercicios": 0, "periodos": 0, "tipos_del_mes": 0}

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
        carpeta_del_script = os.path.dirname(os.path.abspath(__file__))
        if os.path.exists(os.path.join(carpeta_del_script, "config.json")):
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
        tk.Label(hdr, text="Reporteador de Nóminas ContpaqI", bg=C["accent"], fg="#BFD9FF", font=("Segoe UI", 10)).pack(side="left", pady=10)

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

        # Por omisi\u00f3n solo se ven las empresas de N\u00f3minas; este checkbox deja ver tambi\u00e9n
        # Contabilidad, Comercial y otras bases (re-filtra la lista ya descargada).
        self._mostrar_otras_bases_var = tk.BooleanVar(value=False)
        tk.Checkbutton(s2, text="Mostrar tambi\u00e9n bases que no son de N\u00f3minas", variable=self._mostrar_otras_bases_var,
                       command=self._al_cambiar_filtro_de_bases, bg=C["card"], fg=C["text_dim"], activebackground=C["card"],
                       selectcolor=C["surface"], font=("Segoe UI", 8), relief="flat").grid(row=1, column=1, sticky="w")
        s2.columnconfigure(1, weight=1)

        # ==========================================
        # PASO 3: DEPARTAMENTOS
        # ==========================================
        s3 = ttk.LabelFrame(body, text="  \U0001f4c2  Paso 3 \u2014 Departamentos (Clic = multiple)")
        s3.pack(fill="x", pady=(0, 8))
        
        lw = tk.Frame(s3, bg=C["card"])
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
        
        # Restaura el último reporte elegido (o Trabajadores) y con eso asigna el nombre
        # inicial del archivo. Va al final porque necesita que ya exista la caja de ruta.
        self._set_reporte(self._reporte_inicial(), recordar=False)

    # ──────────────────────────────────────────────
    # METODOS DE LOG Y ASISTENCIA UI
    # ──────────────────────────────────────────────
    def _copy_log(self):
        """Copia el contenido del recuadro de texto al portapapeles."""
        self.root.clipboard_clear()
        self.root.clipboard_append(self.log_box.get("1.0", "end"))

    def _clear_log(self):
        """Limpia todo el texto del recuadro de actividad."""
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    # ──────────────────────────────────────────────
    # NOMBRE DE ARCHIVO SUGERIDO (uno por reporte)
    # ──────────────────────────────────────────────
    def _nombre_archivo_sugerido(self):
        """Nombre de archivo del reporte elegido: cada reporte arma el suyo (ver _nombres_sugeridos_por_reporte)."""
        construir_nombre = self._nombres_sugeridos_por_reporte().get(self._reporte_id, self._nombre_sugerido_trabajadores)
        return construir_nombre()

    def _nombres_sugeridos_por_reporte(self):
        """id de reporte -> función que arma su nombre. Un reporte nuevo agrega aquí su línea."""
        return {
            "trabajadores": self._nombre_sugerido_trabajadores,
            "lista_de_raya": self._nombre_sugerido_lista_de_raya,
            "isn_mensual": self._nombre_sugerido_isn_mensual,
            "validacion_datos": self._nombre_sugerido_validacion_datos,
        }

    @staticmethod
    def _fecha_de_hoy_para_nombre():
        return datetime.datetime.now().strftime("%d-%m-%Y")

    def _nombre_sugerido_trabajadores(self):
        estado = "Trabajadores Activos" if self._filter_active else "Todos los Trabajadores"
        return f"{estado} al {self._fecha_de_hoy_para_nombre()}.xlsx"

    def _nombre_sugerido_lista_de_raya(self):
        """'Lista de raya Semanal 48-2026 (28-11 al 04-12).xlsx'; sin periodo elegido todavía, solo 'Lista de raya.xlsx'."""
        periodo = self._periodo_elegido()
        if periodo is None:
            return "Lista de raya.xlsx"
        nombre_tipo = self.periodo_tipo_combo.get().strip()
        inicio = periodo["FechaInicio"].strftime("%d-%m")
        fin = periodo["FechaFin"].strftime("%d-%m")
        return f"Lista de raya {nombre_tipo} {int(periodo['Numero'])}-{int(periodo['Ejercicio'])} ({inicio} al {fin}).xlsx"

    def _nombre_sugerido_isn_mensual(self):
        """'ISN Noviembre 2026.xlsx'"""
        mes, ejercicio = self._mes_isn_elegido(), self.isn_ejercicio_combo.get().strip()
        return f"ISN {NOMBRES_MESES[mes - 1]} {ejercicio}.xlsx".replace("  ", " ")

    def _nombre_sugerido_validacion_datos(self):
        return f"Validacion de datos al {self._fecha_de_hoy_para_nombre()}.xlsx"

    @staticmethod
    def _es_nombre_sugerido(ruta_actual):
        """
        True si el archivo de la caja de ruta tiene la forma de alguno de los nombres
        que sugiere la aplicación (de cualquier reporte o fecha). Así, cambiar de
        reporte o de periodo reemplaza el nombre, pero uno que el usuario escribió o
        editó a mano se respeta.
        """
        nombre_de_archivo = os.path.basename(ruta_actual)
        return any(re.match(patron, nombre_de_archivo) for patron in PATRONES_DE_NOMBRE_SUGERIDO)

    def _carpeta_sugerida_de_salida(self):
        """
        Carpeta propuesta para guardar: la recordada de la empresa activa o, si ya no
        existe, Documentos/Escritorio/directorio actual (con aviso en el log, sin modal).
        """
        servidor = self.server_combo.get().strip()
        base_de_datos = self._obtener_base_de_datos_elegida()
        carpeta, mensaje = perfiles.carpeta_sugerida(servidor, base_de_datos)
        if mensaje:
            self._log(mensaje, "warning")
        return carpeta

    def _update_default_filename(self, reemplazar_carpeta=False):
        """
        Asigna un nombre de archivo dinámico basándose en la fecha actual y el filtro.
        Con reemplazar_carpeta=True (al elegir otra empresa) también cambia la carpeta
        a la recordada de ESA empresa; solo si el nombre sigue siendo uno sugerido.
        """
        sug_name = self._nombre_archivo_sugerido()
        
        current_path = self.file_entry.get().strip()
        
        # Sobrescribe sólo si está vacío o si ya es un nombre sugerido previamente
        if not current_path or self._es_nombre_sugerido(current_path):
            dir_name = os.path.dirname(current_path) if current_path else ""
            if reemplazar_carpeta or not dir_name:
                dir_name = self._carpeta_sugerida_de_salida()
            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, os.path.join(dir_name, sug_name) if dir_name else sug_name)

    def _select_file(self):
        """Abre el diálogo de guardar archivo, inyectando el nombre dinámico."""
        current_path = self.file_entry.get().strip()
        sug_name = os.path.basename(current_path) if current_path else "Reporte_Empleados.xlsx"
        
        carpeta_inicial = os.path.dirname(current_path) if current_path else ""
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", 
            filetypes=[("Excel", "*.xlsx")],
            initialfile=sug_name, 
            initialdir=carpeta_inicial if os.path.isdir(carpeta_inicial) else None,
            title="Guardar reporte como..."
        )
        if path: 
            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, path)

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

    def _poner_tooltip(self, widget, texto):
        """Globo de ayuda mínimo: Tkinter no trae tooltips, así que se crea uno al pasar el mouse."""
        globo = {"ventana": None}

        def mostrar(evento):
            ventana = tk.Toplevel(widget)
            ventana.wm_overrideredirect(True)
            ventana.wm_geometry(f"+{evento.x_root + 12}+{evento.y_root + 12}")
            tk.Label(ventana, text=texto, bg=C["card"], fg=C["text"], font=("Segoe UI", 8), relief="solid", bd=1, padx=6, pady=3).pack()
            globo["ventana"] = ventana

        def ocultar(evento):
            if globo["ventana"] is not None:
                globo["ventana"].destroy()
                globo["ventana"] = None

        widget.bind("<Enter>", mostrar)
        widget.bind("<Leave>", ocultar)

    def _mk_btn(self, parent, text, command, kind="primary"):
        """Fábrica para crear botones consistentes."""
        cfg = {
            "primary": (C["accent"], C["white"], "#255EAA"), 
            "secondary": (C["surface"], C["accent2"], C["border"]), 
            "ghost": (C["card"], C["text_dim"], C["border"])
        }
        return tk.Button(parent, text=text, command=command, bg=cfg[kind][0], fg=cfg[kind][1], 
                         activebackground=cfg[kind][2], activeforeground=C["white"], 
                         font=("Segoe UI", 9, "bold" if kind == "primary" else "normal"), 
                         relief="flat", cursor="hand2", padx=10, pady=5)

    def _mk_toggle(self, parent, label, sublabel, selected, command):
        """Fábrica para crear las tarjetas clicables de los filtros."""
        frame = tk.Frame(parent, bg=C["card"], cursor="hand2", highlightthickness=2, highlightbackground=C["accent"] if selected else C["border"])
        t = tk.Label(frame, text=label, bg=C["card"], fg=C["accent2"] if selected else C["text_dim"], font=("Segoe UI", 11, "bold"), anchor="w", padx=10)
        t.pack(fill="x", pady=(8, 1))
        s = tk.Label(frame, text=sublabel, bg=C["card"], fg=C["text_dim"] if selected else C["text_mute"], font=("Segoe UI", 8), anchor="w", padx=12)
        s.pack(fill="x", pady=(0, 8))
        frame._title_lbl = t
        frame._sub_lbl = s
        for w in (frame, t, s): 
            w.bind("<Button-1>", lambda e: command())
        return frame

    @staticmethod
    def _pintar_tarjeta(tarjeta, seleccionada):
        """Resalta (o apaga) una tarjeta creada con _mk_toggle."""
        tarjeta.configure(highlightbackground=C["accent"] if seleccionada else C["border"])
        tarjeta._title_lbl.configure(fg=C["accent2"] if seleccionada else C["text_dim"])
        tarjeta._sub_lbl.configure(fg=C["text_dim"] if seleccionada else C["text_mute"])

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
        Paso 4: una tarjeta por reporte (se generan recorriendo CATALOGO_REPORTES, así un
        reporte nuevo aparece solo) y debajo los paneles de filtros; cada reporte muestra
        únicamente los paneles que su 'filtros_usados' pide.
        """
        s4 = ttk.LabelFrame(body, text="  \U0001f3af  Paso 4 — ¿Qué reporte generar?")
        s4.pack(fill="x", pady=(0, 8))

        fila_de_tarjetas = tk.Frame(s4, bg=C["card"])
        fila_de_tarjetas.pack(fill="x")
        fila_de_tarjetas.columnconfigure((0, 1), weight=1, uniform="tarjetas")
        self._tarjetas_de_reporte = {}
        for posicion, reporte in enumerate(CATALOGO_REPORTES):
            tarjeta = self._mk_toggle(fila_de_tarjetas, reporte.nombre_visible, reporte.descripcion, False,
                                      lambda id_reporte=reporte.id: self._set_reporte(id_reporte))
            tarjeta._sub_lbl.configure(wraplength=360, justify="left")
            tarjeta.grid(row=posicion // 2, column=posicion % 2, sticky="nsew", padx=3, pady=3)
            self._tarjetas_de_reporte[reporte.id] = tarjeta

        # Los paneles se crean todos y se muestran/ocultan según el reporte. La llave es el
        # filtro de 'filtros_usados' que hace aparecer el panel (el orden del diccionario
        # es el orden en pantalla).
        contenedor = tk.Frame(s4, bg=C["card"])
        contenedor.pack(fill="x")
        self._paneles_por_filtro = {
            "solo_activos": self._construir_panel_activos(contenedor),
            "tipo_periodo": self._construir_panel_periodo(contenedor),
            "agrupar_por": self._construir_panel_agrupacion(contenedor),
            "mes": self._construir_panel_isn(contenedor),
        }

    def _construir_panel_activos(self, padre):
        """Trabajadores: tarjetas Solo Activos / Todos (las de siempre)."""
        panel = tk.Frame(padre, bg=C["card"])
        self._tog_activos = self._mk_toggle(panel, "✔  Solo Activos", "Excluye bajas y suspendidos", True, lambda: self._set_filter(True))
        self._tog_activos.pack(side="left", fill="both", expand=True, padx=(0, 6), pady=4)
        self._tog_todos = self._mk_toggle(panel, "⊞  Todos los Empleados", "Incluye bajas, suspendidos e inactivos", False, lambda: self._set_filter(False))
        self._tog_todos.pack(side="left", fill="both", expand=True, pady=4)
        return panel

    def _crear_etiqueta_de_filtro(self, padre, texto, fila):
        tk.Label(padre, text=texto, bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=fila, column=0, sticky="w", padx=(0, 8), pady=3)

    def _crear_combo_de_filtro(self, padre, fila, al_elegir, ancho=34, valores=()):
        """Combo de solo lectura en la columna 1 de la fila indicada."""
        combo = ttk.Combobox(padre, width=ancho, state="readonly", font=("Segoe UI", 10), values=list(valores))
        combo.grid(row=fila, column=1, sticky="w", pady=3)
        combo.bind("<<ComboboxSelected>>", lambda e: al_elegir())
        return combo

    def _construir_panel_periodo(self, padre):
        """Lista de raya: Tipo de periodo / Ejercicio / Periodo (se llenan desde la BD en un hilo)."""
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Tipo de periodo:", 0)
        self.periodo_tipo_combo = self._crear_combo_de_filtro(panel, 0, self._al_elegir_tipo_periodo)
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 1)
        self.periodo_ejercicio_combo = self._crear_combo_de_filtro(panel, 1, self._al_elegir_ejercicio_periodo, ancho=12)
        self._crear_etiqueta_de_filtro(panel, "Periodo:", 2)
        self.periodo_combo = self._crear_combo_de_filtro(panel, 2, self._al_elegir_periodo, ancho=40)
        return panel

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

    def _construir_panel_isn(self, padre):
        """ISN mensual: ejercicio, mes, tipos de periodo, criterio de asignación y tasa."""
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 0)
        self.isn_ejercicio_combo = self._crear_combo_de_filtro(panel, 0, self._al_cambiar_mes_isn, ancho=12)
        self._crear_etiqueta_de_filtro(panel, "Mes:", 1)
        self.isn_mes_combo = self._crear_combo_de_filtro(panel, 1, self._al_cambiar_mes_isn, ancho=16, valores=NOMBRES_MESES)

        # Por omisión el mes ANTERIOR al actual: el ISN se declara ya terminado el mes.
        ejercicio_por_omision, mes_por_omision = self._mes_anterior_al_actual()
        self.isn_ejercicio_combo["values"] = [str(ejercicio_por_omision)]
        self.isn_ejercicio_combo.set(str(ejercicio_por_omision))
        self.isn_mes_combo.current(mes_por_omision - 1)

        self._crear_etiqueta_de_filtro(panel, "Tipos de periodo:", 2)
        self.isn_tipos_listbox = tk.Listbox(panel, selectmode=tk.MULTIPLE, exportselection=False, height=3, width=34, bg=C["surface"], fg=C["text"],
                                            selectbackground=C["accent"], selectforeground=C["white"], font=("Segoe UI", 9), relief="flat", bd=0,
                                            activestyle="none", highlightthickness=1, highlightcolor=C["border"], highlightbackground=C["border"])
        self.isn_tipos_listbox.grid(row=2, column=1, sticky="w", pady=3)

        self._crear_etiqueta_de_filtro(panel, "Criterio:", 3)
        marco_criterios = tk.Frame(panel, bg=C["card"])
        marco_criterios.grid(row=3, column=1, sticky="w")
        self._isn_criterio_var = tk.StringVar(value=CRITERIOS_ISN[0][0])
        self._radios_de_criterio = {}
        for valor, texto in CRITERIOS_ISN:
            radio = tk.Radiobutton(marco_criterios, text=texto, value=valor, variable=self._isn_criterio_var, bg=C["card"], fg=C["text"],
                                   activebackground=C["card"], activeforeground=C["white"], selectcolor=C["surface"],
                                   disabledforeground=C["text_mute"], font=("Segoe UI", 9), relief="flat", anchor="w")
            radio.pack(anchor="w")
            self._radios_de_criterio[valor] = radio

        self._crear_etiqueta_de_filtro(panel, "Tasa ISN %:", 4)
        marco_tasa = tk.Frame(panel, bg=C["card"])
        marco_tasa.grid(row=4, column=1, sticky="w", pady=3)
        self.isn_tasa_entry = tk.Entry(marco_tasa, width=8, font=("Segoe UI", 10), bg=C["surface"], fg=C["text"], insertbackground=C["white"], relief="flat",
                                       highlightthickness=1, highlightcolor=C["accent"], highlightbackground=C["border"])
        self.isn_tasa_entry.pack(side="left")
        tk.Label(marco_tasa, text="  vacío = usar la tasa efectiva que calculó ContpaqI (la fija la Ley de Ingresos de cada estado)", bg=C["card"],
                 fg=C["text_mute"], font=("Segoe UI", 8)).pack(side="left")
        return panel

    @staticmethod
    def _mes_anterior_al_actual(hoy=None):
        """(ejercicio, mes) del mes pasado; en enero es diciembre del año anterior."""
        hoy = hoy or datetime.date.today()
        if hoy.month == 1:
            return hoy.year - 1, 12
        return hoy.year, hoy.month - 1

    def _reporte_inicial(self):
        """Último reporte recordado si todavía existe en el catálogo; si no, Trabajadores."""
        recordado = self._ultimo_acceso.get("reporte")
        ids_validos = [reporte.id for reporte in CATALOGO_REPORTES]
        return recordado if recordado in ids_validos else "trabajadores"

    def _set_reporte(self, id_reporte, recordar=True):
        """
        Elige el reporte: enciende su tarjeta, muestra solo sus paneles, actualiza el
        nombre de archivo sugerido y (si lo eligió el usuario) lo recuerda para el próximo arranque.
        """
        self._reporte_id = id_reporte
        for id_de_tarjeta, tarjeta in self._tarjetas_de_reporte.items():
            self._pintar_tarjeta(tarjeta, id_de_tarjeta == id_reporte)
        self._mostrar_paneles_del_reporte(obtener_reporte(id_reporte).filtros_usados)
        self._update_default_filename()
        if recordar:
            self._guardar_acceso_actual(reporte=id_reporte)

    def _mostrar_paneles_del_reporte(self, filtros_usados):
        """Oculta todos los paneles y vuelve a mostrar, en su orden, los que el reporte usa."""
        for panel in self._paneles_por_filtro.values():
            panel.pack_forget()
        for filtro, panel in self._paneles_por_filtro.items():
            if filtro in filtros_usados:
                panel.pack(fill="x", pady=(8, 0))

    # ──────────────────────────────────────────────
    # PERIODOS (lista de raya) Y MES (ISN): listas que salen de la BD
    # ──────────────────────────────────────────────
    def _construir_datos_conexion(self):
        """DatosConexion del servidor actual: servidor + driver activo + credenciales + modo de autenticación."""
        usuario, password = self._get_credentials()
        return DatosConexion(self.server_combo.get().strip(), self._active_driver, usuario, password, self._auth_mode)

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
        for combo in (self.periodo_tipo_combo, self.periodo_ejercicio_combo, self.periodo_combo):
            combo["values"] = ()
            combo.set("")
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
        self.isn_tipos_listbox.delete(0, tk.END)
        for nombre in nombres:
            self.isn_tipos_listbox.insert(tk.END, nombre)
        self._habilitar_criterio_mes_contpaqi(existe_columna_mes)
        self._llenar_ejercicios_isn(ejercicios)
        if nombres:
            self.periodo_tipo_combo.current(self._posicion_del_tipo_recordado(servidor, base_de_datos))
            self._al_elegir_tipo_periodo()
        self._restaurar_tasa_isn_recordada(servidor, base_de_datos)
        self._cargar_tipos_del_mes()

    def _posicion_del_tipo_recordado(self, servidor, base_de_datos):
        """Posición en el combo del último tipo de periodo usado en ESTA empresa (0 si no hay o ya no existe)."""
        recordado = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("ultimo_tipo_periodo")
        for posicion, id_tipo in enumerate(self._tipos_periodo["Id"]):
            if str(self._id_para_json(id_tipo)) == str(recordado):
                return posicion
        return 0

    def _restaurar_tasa_isn_recordada(self, servidor, base_de_datos):
        tasa = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("tasa_isn")
        self.isn_tasa_entry.delete(0, tk.END)
        if tasa is not None:
            self.isn_tasa_entry.insert(0, f"{tasa:g}")

    def _habilitar_criterio_mes_contpaqi(self, habilitado):
        """Sin la columna 'mes' en los periodos, el criterio "Mes asignado por ContpaqI" no se puede calcular."""
        self._radios_de_criterio["mes_contpaqi"].configure(state="normal" if habilitado else "disabled")
        if not habilitado and self._isn_criterio_var.get() == "mes_contpaqi":
            self._isn_criterio_var.set(CRITERIOS_ISN[0][0])

    def _llenar_ejercicios_isn(self, ejercicios):
        """Años disponibles para el ISN; siempre incluye el que está elegido para no perder el default."""
        elegido = self.isn_ejercicio_combo.get().strip()
        valores = [str(e) for e in ejercicios]
        if elegido and elegido not in valores:
            valores.insert(0, elegido)
        self.isn_ejercicio_combo["values"] = valores

    # ---- lista de raya: tipo -> ejercicio -> periodo ----
    def _id_tipo_periodo_elegido(self):
        posicion = self.periodo_tipo_combo.current()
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
        self.periodo_combo["values"] = ()
        self.periodo_combo.set("")
        self._periodos = None
        if not ejercicios:
            self.periodo_ejercicio_combo.set("")
            self._update_default_filename()
            return
        # Los ejercicios vienen del más reciente al más antiguo; se prefiere el año en curso.
        anio_actual = datetime.date.today().year
        self.periodo_ejercicio_combo.current(ejercicios.index(anio_actual) if anio_actual in ejercicios else 0)
        self._al_elegir_ejercicio_periodo()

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
        self.periodo_combo["values"] = list(periodos["Etiqueta"])
        sugerido = catalogos_nomina.periodo_sugerido(periodos)
        if sugerido is not None:
            self.periodo_combo.current(list(periodos["IdPeriodo"]).index(sugerido))
        self._update_default_filename()

    def _al_elegir_periodo(self):
        self._update_default_filename()

    def _periodo_elegido(self):
        """Fila (Series) del periodo elegido en el combo, o None si todavía no hay."""
        posicion = self.periodo_combo.current()
        if self._periodos is None or posicion < 0 or posicion >= len(self._periodos):
            return None
        return self._periodos.iloc[posicion]

    # ---- ISN: ejercicio + mes -> tipos de periodo que tienen periodos ese mes ----
    def _mes_isn_elegido(self):
        """Número de mes (1-12) del combo del ISN."""
        return max(self.isn_mes_combo.current(), 0) + 1

    def _al_cambiar_mes_isn(self):
        self._cargar_tipos_del_mes()
        self._update_default_filename()

    def _cargar_tipos_del_mes(self):
        """Marca en la lista los tipos de periodo que tienen periodos en el ejercicio+mes (default del ISN)."""
        ejercicio = self.isn_ejercicio_combo.get().strip()
        if self._tipos_periodo is None or not ejercicio:
            return
        datos, base_de_datos, mes = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida(), self._mes_isn_elegido()
        numero = self._nueva_solicitud("tipos_del_mes")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_tipos_periodo_del_mes(datos, base_de_datos, int(ejercicio), mes),
            lambda ids_tipos: self._tipos_del_mes_listos(numero, ids_tipos),
            "buscar los tipos de periodo del mes",
        )

    def _tipos_del_mes_listos(self, numero, ids_tipos):
        if not self._solicitud_vigente("tipos_del_mes", numero):
            return
        self.isn_tipos_listbox.selection_clear(0, tk.END)
        ids_del_mes = {str(i) for i in ids_tipos}
        for posicion, id_tipo in enumerate(self._tipos_periodo["Id"]):
            if str(self._id_para_json(id_tipo)) in ids_del_mes:
                self.isn_tipos_listbox.selection_set(posicion)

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

    def _log(self, msg, level="default"):
        """Imprime un mensaje formateado en el recuadro negro de Actividad."""
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        prefix = {"info": "[INFO]", "success": "[OK]  ", "warning": "[WARN]", "error": "[ERR] "}.get(level, "[LOG] ")
        
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"{ts}  ", "ts")
        self.log_box.insert("end", f"{prefix}  ", level)
        self.log_box.insert("end", msg + "\n", level)
        self.log_box.configure(state="disabled")
        self.log_box.see("end")

    # ──────────────────────────────────────────────
    # HILOS: ayudantes comunes (captura de errores + aislamiento)
    # ──────────────────────────────────────────────
    def _publicar_en_ui(self, funcion, *argumentos):
        """Manda una función al hilo de la interfaz; si la ventana ya se cerró, no hace nada."""
        try:
            self.root.after(0, funcion, *argumentos)
        except (RuntimeError, tk.TclError):
            pass

    def _ejecutar_en_hilo(self, trabajo, al_terminar, descripcion, al_fallar=None, depende_del_contexto=True,
                          al_fallar_con_error=None):
        """
        Corre 'trabajo' en un hilo para no congelar la ventana.

        - Si lanza excepción, NO muere en silencio: se escribe en el log (sin modal)
          como "Error al <descripcion>: ..." y se llama a 'al_fallar' si existe
          (o a 'al_fallar_con_error(error)' si quien llama necesita el detalle).
        - Si el servidor o la empresa cambiaron mientras el hilo trabajaba, su
          resultado se descarta (depende_del_contexto): nunca se mezclan empresas.
        """
        generacion = self._generacion_contexto if depende_del_contexto else None

        def _hilo():
            try:
                resultado = trabajo()
            except Exception as error:
                self._publicar_en_ui(self._reportar_error_de_hilo, generacion, descripcion, error, al_fallar, al_fallar_con_error)
                return
            self._publicar_en_ui(self._entregar_resultado_de_hilo, generacion, resultado, al_terminar)

        threading.Thread(target=_hilo, daemon=True).start()

    def _contexto_sigue_vigente(self, generacion):
        """True si el resultado de un hilo todavía corresponde al servidor/empresa en pantalla."""
        return generacion is None or generacion == self._generacion_contexto

    def _entregar_resultado_de_hilo(self, generacion, resultado, al_terminar):
        if self._contexto_sigue_vigente(generacion):
            al_terminar(resultado)

    def _reportar_error_de_hilo(self, generacion, descripcion, error, al_fallar, al_fallar_con_error=None):
        if not self._contexto_sigue_vigente(generacion):
            return
        self._log(f"Error al {descripcion}: {error}", "error")
        if al_fallar:
            al_fallar()
        if al_fallar_con_error:
            al_fallar_con_error(error)

    # ──────────────────────────────────────────────
    # LIMPIEZA DE ESTADO (aislamiento entre servidores y empresas)
    # ──────────────────────────────────────────────
    def _limpiar_departamentos(self):
        """Vacía la lista de departamentos y sus ids."""
        self.dept_listbox.delete(0, tk.END)
        self._dept_ids = []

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
    def _guardar_acceso_actual(self, base_de_datos=None, reporte=None):
        """
        Guarda servidor, modo, usuario y driver. Si no se indica empresa, se conserva
        la recordada solo si el servidor es el mismo (otra empresa de otro servidor no aplica).
        El reporte elegido se guarda cuando se manda; si no, se conserva el anterior.
        """
        servidor = self.server_combo.get().strip()
        if base_de_datos is None:
            anterior = perfiles.obtener_ultimo_acceso()
            base_de_datos = anterior.get("base_de_datos", "") if anterior.get("servidor") == servidor else ""
        try:
            perfiles.guardar_ultimo_acceso(servidor, self._auth_mode, self.user_entry.get().strip(),
                                           self._active_driver or "", base_de_datos, reporte=reporte)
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
        self._dbs_loaded(empresas, self._ultimo_acceso.get("base_de_datos"))

    def _conexion_automatica_fallo(self):
        """Falló la conexión automática: queda el paso 1 para que el usuario corrija."""
        self.conn_indicator.configure(text="\u25cf  Fallo", fg=C["danger"])
        self._set_step(PASO_SERVIDOR)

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

    def _dbs_loaded(self, empresas, base_recordada=None):
        """
        Recibe TODAS las empresas del servidor (lista de BaseDeDatosContpaqi), las guarda
        y llena el combo con las que toca mostrar; elige la recordada (o la primera).
        """
        self._empresas_descubiertas = list(empresas)
        if not self._empresas_descubiertas:
            self._log("No se encontraron bases de datos válidas.", "warning")
            return
        # Si la empresa recordada no es de Nóminas, se enciende el checkbox para poder verla.
        recordada = next((e for e in self._empresas_descubiertas if e.nombre_bd == base_recordada), None)
        if recordada is not None and recordada.tipo_sistema != TIPO_NOMINAS:
            self._mostrar_otras_bases_var.set(True)
        self._refrescar_combo_de_empresas(base_recordada)

    def _empresas_visibles(self):
        """Solo las de Nóminas, salvo que el checkbox pida ver también las demás."""
        if self._mostrar_otras_bases_var.get():
            return list(self._empresas_descubiertas)
        return [e for e in self._empresas_descubiertas if e.tipo_sistema == TIPO_NOMINAS]

    def _al_cambiar_filtro_de_bases(self):
        """Checkbox "Mostrar también bases que no son de Nóminas": re-filtra sin volver a consultar al servidor."""
        self._refrescar_combo_de_empresas(self._obtener_base_de_datos_elegida())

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
            self.db_combo.set("")
            self._log("No hay empresas de Nóminas en este servidor. Marca \"Mostrar también bases que no son de Nóminas\" para ver las demás.", "warning")
            return
        nombres = list(self._texto_a_base_de_datos.values())
        self.db_combo.current(nombres.index(base_a_conservar) if base_a_conservar in nombres else 0)
        if self._obtener_base_de_datos_elegida() != base_ya_elegida or not self._dept_ids:
            self._set_step(PASO_DEPARTAMENTOS)
            self._al_elegir_empresa()

    def _al_elegir_empresa(self):
        """
        Empresa elegida: limpia lo dependiente de la anterior, recuerda el acceso,
        sugiere la carpeta de ESA empresa y carga sus departamentos y periodos.
        """
        self._generacion_contexto += 1
        self._limpiar_departamentos()
        self._limpiar_catalogos_de_periodos()
        self._guardar_acceso_actual(self._obtener_base_de_datos_elegida())
        self._update_default_filename(reemplazar_carpeta=True)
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
            memoria_extra = self._armar_memoria_extra_del_reporte(opciones)
        except OpcionesInvalidasError as problema:
            self._log(str(problema), "warning")
            messagebox.showwarning("Falta un dato", str(problema))
            return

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
                f"{error} Corre `python -m herramientas.diagnostico_esquema` para ver cómo se llaman "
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

    def _armar_opciones(self, ids_departamento):
        """
        Diccionario 'opciones' que recibe el generador: los departamentos (aplican a todos
        los reportes) más lo propio del reporte elegido.
        """
        constructores_de_opciones = {
            "trabajadores": self._opciones_de_trabajadores,
            "lista_de_raya": self._opciones_de_lista_de_raya,
            "isn_mensual": self._opciones_de_isn_mensual,
            "validacion_datos": dict,
        }
        opciones = {"ids_departamento": ids_departamento}
        opciones.update(constructores_de_opciones[self._reporte_id]())
        return opciones

    def _opciones_de_trabajadores(self):
        return {"solo_activos": self._filter_active}

    def _opciones_de_lista_de_raya(self):
        periodo = self._periodo_elegido()
        if periodo is None:
            raise OpcionesInvalidasError("Elige el tipo de periodo, el ejercicio y el periodo de la lista de raya (Paso 4).")
        return {
            "id_periodo": int(periodo["IdPeriodo"]),
            "agrupar_por": OPCIONES_DE_AGRUPACION[self.agrupar_combo.get()],
            "incluir_obligaciones": bool(self._incluir_obligaciones_var.get()),
        }

    def _opciones_de_isn_mensual(self):
        ejercicio = self.isn_ejercicio_combo.get().strip()
        if not ejercicio.isdigit():
            raise OpcionesInvalidasError("Elige el ejercicio (año) del ISN (Paso 4).")
        posiciones = self.isn_tipos_listbox.curselection()
        if not posiciones:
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
        """Tasa ISN en porcentaje (3.0 = 3%); None si el campo está vacío (= usar la tasa efectiva de ContpaqI)."""
        texto = self.isn_tasa_entry.get().strip().replace(",", ".")
        if not texto:
            return None
        try:
            tasa = float(texto)
        except ValueError:
            raise OpcionesInvalidasError("La tasa del ISN debe ser un número, por ejemplo 3 o 2.5 "
                                         "(o déjala vacía para usar la tasa que calculó ContpaqI).") from None
        if not 0 <= tasa <= 100:
            raise OpcionesInvalidasError("La tasa del ISN debe estar entre 0 y 100 (es un porcentaje).")
        return tasa

    def _armar_memoria_extra_del_reporte(self, opciones):
        """
        Lo que este reporte debe recordar de la empresa además de carpeta y departamentos:
        la lista de raya, su tipo de periodo; el ISN, la tasa SOLO si el usuario tecleó una
        (si estaba vacío se pidió "la de ContpaqI" y no hay nada que recordar).
        """
        if self._reporte_id == "lista_de_raya":
            return {"ultimo_tipo_periodo": self._id_tipo_periodo_elegido()}
        if self._reporte_id == "isn_mensual" and opciones.get("tasa_isn") is not None:
            return {"tasa_isn": opciones["tasa_isn"]}
        return {}

    @staticmethod
    def _id_para_json(id_departamento):
        """Los ids de pandas/numpy no se pueden escribir en JSON: se pasan a int (o a texto si no son numéricos)."""
        try:
            return int(id_departamento)
        except (TypeError, ValueError):
            return str(id_departamento)

    def _recordar_resultado_de_exportacion(self, file_path, server, db, sel_ids, reporte_id, memoria_extra):
        """Tras exportar con éxito, recuerda carpeta, departamentos y datos propios del reporte de ESA empresa, y el reporte usado."""
        try:
            perfiles.guardar_memoria_empresa(
                server, db,
                ultima_carpeta_guardado=os.path.dirname(os.path.abspath(file_path)),
                ultimos_departamentos=[self._id_para_json(i) for i in (sel_ids or [])],
                **memoria_extra,
            )
        except Exception as error:
            self._log(f"No se pudo guardar la memoria de la empresa: {error}", "warning")
        self._guardar_acceso_actual(db, reporte=reporte_id)

    def _restaurar_boton_de_generar(self):
        self.progress.stop()
        self.progress.pack_forget()
        self.gen_btn.configure(state="normal", text="  ▶   Generar Reporte a Excel")

    def _escribir_resultado_en_log(self, resultado, file_path):
        """Resumen (cifras para cuadrar contra ContpaqI) y advertencias (en amarillo) del generador."""
        self._log(f"Reporte generado: {file_path}", "success")
        for linea in resultado.resumen:
            self._log(linea, "info")
        for advertencia in resultado.advertencias:
            self._log(advertencia, "warning")

    def _export_done(self, resultado, file_path, server, db, sel_ids, reporte_id, memoria_extra):
        """Termina el proceso de Excel limpiamente, recuerda lo usado y muestra el cartel de éxito."""
        self._restaurar_boton_de_generar()
        self._set_step(len(STEPS))
        self._escribir_resultado_en_log(resultado, file_path)
        self._recordar_resultado_de_exportacion(file_path, server, db, sel_ids, reporte_id, memoria_extra)

        texto = (f"Exportacion exitosa\n\nReporte: {obtener_reporte(reporte_id).nombre_visible}\n"
                 f"Trabajadores: {resultado.trabajadores}\nArchivo: {file_path}")
        if resultado.advertencias:
            texto += f"\n\nAdvertencias: {len(resultado.advertencias)} (están en el log)"
        messagebox.showinfo("Listo ✅", texto)

        if messagebox.askyesno("¿Abrir?", "¿Abrir el Excel ahora?"):
            os.startfile(file_path)

    def _on_error(self, error):
        """
        Falló la generación. El hilo ya escribió "Error al generar...: <detalle>" en el
        log; aquí se restaura el botón y se avisa con un cuadro (es una acción que el
        usuario acaba de pedir y no debe pasar inadvertida).
        """
        self._restaurar_boton_de_generar()
        messagebox.showerror("Error", f"Ocurrio un error:\n\n{error}")

if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
