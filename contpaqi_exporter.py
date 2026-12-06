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
from dataclasses import dataclass

from config import perfiles, credenciales, logos
from acceso_datos.conexion import DatosConexion, detect_sql_servers, get_installed_sql_drivers, probar_conexion
from acceso_datos.introspeccion import TIPO_NOMINAS, listar_bases_de_datos
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError
from reportes import catalogos_nomina
from reportes.catalogos_nomina import NOMBRES_MESES
from reportes.datasets.cobertura import (
    COBERTURA_EJERCICIO, COBERTURA_MES, COBERTURA_RANGO, COBERTURA_UN_PERIODO, etiqueta_de_archivo_de_mes,
    resolver_cobertura_en_periodos)
from reportes.datasets.contexto_de_generacion import CoberturaResuelta
from reportes.datasets.fechas_laborales import convertir_a_fecha
from reportes.dispersion.layouts_banco import listar_bancos_disponibles
from reportes.predefinidos.acumulado_conceptos import VER_POR_CONCEPTO, VER_POR_TRABAJADOR
from reportes.predefinidos.altas_bajas import TIPO_ALTAS, TIPO_AMBAS, TIPO_BAJAS, rango_del_mes_anterior
from reportes.predefinidos.comparativo_periodos import UMBRAL_POR_OMISION_PORCENTAJE
from reportes.predefinidos.dispersion_bancaria import LONGITUD_MAXIMA_CONCEPTO_POR_OMISION, concepto_de_pago_por_omision
from reportes.predefinidos.provision_aguinaldo_vacaciones import (
    DIAS_DE_AGUINALDO_POR_OMISION, PORCENTAJE_PRIMA_POR_OMISION)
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
# Cobertura de periodos (panel "cobertura"): valor del generador -> texto del botón de opción.
# "Ejercicio a la fecha" solo se ofrece a los reportes que declaran la bandera "cobertura_ejercicio".
OPCIONES_DE_COBERTURA = [
    (COBERTURA_UN_PERIODO, "Un periodo"),
    (COBERTURA_RANGO, "Rango de periodos"),
    (COBERTURA_MES, "Mes completo"),
    (COBERTURA_EJERCICIO, "Ejercicio a la fecha"),
]
# Salida de los reportes con varios periodos: valor del generador -> texto del botón de opción.
OPCIONES_DE_SALIDA = [
    ("concentrado", "Concentrado (una fila por trabajador, importes sumados)"),
    ("por_periodo", "Un bloque (hoja) por periodo"),
]
# Texto de la etiqueta del combo de periodo según la cobertura elegida.
ETIQUETA_DEL_PERIODO_SEGUN_COBERTURA = {
    COBERTURA_UN_PERIODO: "Periodo:",
    COBERTURA_RANGO: "Desde el periodo:",
    COBERTURA_EJERCICIO: "Hasta el periodo:",
}
# Tasa ISN con la que arranca el campo (Jalisco). Se recuerda por empresa.
TASA_ISN_INICIAL = "3"
# Panel "acumulado": valor del generador -> texto del botón de opción.
OPCIONES_DE_VER_POR = [
    (VER_POR_CONCEPTO, "Por concepto (una fila por concepto, subtotal por departamento)"),
    (VER_POR_TRABAJADOR, "Por trabajador (una columna por concepto)"),
]
# Panel "fechas" (altas y bajas): valor del generador -> texto del botón de opción.
OPCIONES_DE_TIPO_MOVIMIENTO = [
    (TIPO_AMBAS, "Altas y bajas"),
    (TIPO_ALTAS, "Solo altas"),
    (TIPO_BAJAS, "Solo bajas"),
]
# Panel "dispersion": nombre interno del layout (reportes/dispersion/layouts_banco.py) -> texto del combo.
# Un banco nuevo solo necesita su línea en LAYOUTS_DE_BANCO; si aquí no tiene nombre bonito se muestra su clave.
NOMBRES_DE_BANCO_EN_PANTALLA = {"generico": "Genérico (CSV para banca electrónica)"}
# Las fechas se teclean como se acostumbra en México (DD/MM/AAAA); en el nombre del archivo van con guiones.
FORMATO_DE_FECHA_EN_PANTALLA = "%d/%m/%Y"
FORMATO_DE_FECHA_EN_NOMBRE_DE_ARCHIVO = "%d-%m-%Y"
# Con 10 reportes, dos columnas de tarjetas con descripción ocupaban media pantalla: ahora son tarjetas
# compactas (solo el nombre, la descripción sale en una línea debajo y al pasar el mouse).
COLUMNAS_DE_TARJETAS_DE_REPORTE = 3

# Criterios de asignación de periodos al mes (ISN): texto visible -> valor del generador.
CRITERIOS_ISN = [
    ("fecha_fin", "Fecha fin del periodo dentro del mes"),
    ("mes_contpaqi", "Mes asignado por ContpaqI"),
    ("proporcional", "Proporcional por días naturales"),
]
# Cómo se reconoce un nombre de archivo que la propia aplicación sugirió (y que por
# tanto se puede reemplazar sin pisar un nombre que el usuario personalizó).
# Un reporte nuevo agrega aquí SU patrón (junto con su línea en _nombres_sugeridos_por_reporte).
PATRONES_DE_NOMBRE_SUGERIDO = [
    r"^(Trabajadores Activos|Todos los Trabajadores) al \d{2}-\d{2}-\d{4}\.xlsx$",
    # Lista de raya: "Lista de raya.xlsx", "... Semanal 48-2026", "... Semanal 44-48-2026" (rango),
    # "... Semanal Acumulado 1-48-2026", "... Semanal Noviembre 2026" (mes) y el formato anterior
    # "... Semanal 48-2026 (28-11 al 04-12)". El tipo de periodo (Semanal...) es texto libre.
    r"^Lista de raya( .+ (Acumulado )?\d+(-\d+)?-\d{4}( \(\d{2}-\d{2} al \d{2}-\d{2}\))?| .+ [^\W\d_]+ \d{4})?\.xlsx$",
    r"^ISN \S+ \d{4}\.xlsx$",
    r"^Validacion de datos al \d{2}-\d{2}-\d{4}\.xlsx$",
    # Reportes de la iteración 2. Sin cobertura/fechas todavía elegidas, el nombre es solo el prefijo.
    r"^Dispersion( .+[ -]\d{4})?\.xlsx$",                                  # "Dispersion Semanal 48-2026" / "... Noviembre 2026"
    r"^Comparativo periodos( \d+ vs \d+ \d{4})?\.xlsx$",                  # "Comparativo periodos 47 vs 48 2026"
    r"^Acumulado por (concepto|trabajador)( .+[ -]\d{4})?\.xlsx$",        # "Acumulado por concepto Noviembre 2026"
    r"^(Altas y bajas|Altas|Bajas)( \d{2}-\d{2}-\d{4} al \d{2}-\d{2}-\d{4})?\.xlsx$",
    r"^Obligaciones patronales( .+[ -]\d{4})?\.xlsx$",                    # "Obligaciones patronales Semanal Noviembre 2026"
    r"^Provision aguinaldo y vacaciones( al \d{2}-\d{2}-\d{4})?\.xlsx$",
]

# ══════════════════════════════════════════════════════════════════════
# TABLA DE PANELES DE FILTROS  —  LÉEME ANTES DE AGREGAR UN REPORTE NUEVO
# ══════════════════════════════════════════════════════════════════════
# El paso 4 de la ventana muestra, debajo de las tarjetas de reportes, los paneles de filtros
# que el reporte elegido pide en su `filtros_usados` (reportes/registro.py). Cada panel es una
# fila de la tabla PANELES_DE_FILTROS de abajo; la lógica de la ventana (mostrar/ocultar,
# armar `opciones`, recordar y restaurar la memoria por empresa) recorre la tabla y NO sabe
# nada de reportes concretos. Por eso, para agregar un reporte con filtros propios:
#
#   1. En reportes/registro.py: agrega el ReporteDisponible con `filtros_usados` que incluya
#      la CLAVE de su panel. Si usa un panel que ya existe, ahí termina el trabajo de la tabla:
#        "solo_activos" ..... tarjetas Solo activos / Todos (trabajadores)
#        "cobertura" ........ un periodo / rango / mes completo (lista de raya, dispersión...)
#          + bandera "cobertura_ejercicio" -> ofrece además "Ejercicio a la fecha"
#          + bandera "cobertura_salida"    -> ofrece "Salida: concentrado / un bloque por periodo"
#        "agrupar_por" ...... agrupar por departamento/contrato + incluir obligaciones
#        "isn" .............. ejercicio, mes, tipos de periodo, criterio y tasa del ISN
#        "dispersion" ....... concepto de pago, solo neto > 0, hoja de efectivo, CSV y banco/layout
#        "comparativo" ...... tipo de periodo, ejercicio, Periodo A, Periodo B y umbral % (NO usa "cobertura")
#        "acumulado" ........ "Ver por": concepto / trabajador (se combina con "cobertura")
#        "fechas" ........... fecha desde / hasta (default: mes anterior) y Altas / Bajas / Ambas
#        "provision" ........ fecha de corte (default hoy), días de aguinaldo y % de prima vacacional
#      (las banderas y claves sin panel, como "departamentos", solo documentan qué usa el reporte).
#   2. Si necesita un panel NUEVO, escribe en la clase App estos métodos (nombres en español):
#        _construir_panel_<algo>(self, padre) -> tk.Frame   crea los widgets (usa
#                                  _crear_etiqueta_de_filtro / _crear_combo_de_filtro) y devuelve el panel.
#        _opciones_de_<algo>(self) -> dict                  lee los widgets y devuelve lo que el generador
#                                  espera en `opciones`; si falta un dato lanza OpcionesInvalidasError("mensaje claro").
#        _memoria_de_<algo>(self, opciones) -> dict         (opcional) qué recordar de la empresa tras exportar
#                                  con éxito; las llaves se guardan en profiles.json (config/perfiles.py).
#        _restaurar_memoria_de_<algo>(self, servidor, bd)   (opcional) vuelve a poner lo recordado cuando
#                                  se cargan los catálogos de la empresa elegida.
#      y agrega UNA línea a PANELES_DE_FILTROS con esos nombres de método (como texto). El orden
#      de la tabla es el orden en pantalla. No hay que tocar _armar_opciones ni _mostrar_paneles.
#   3. Nombre de archivo sugerido: agrega su línea en App._nombres_sugeridos_por_reporte y su patrón
#      en PATRONES_DE_NOMBRE_SUGERIDO (para que un nombre que el usuario editó a mano no se pise).
#   4. Si el reporte usa la cobertura, ya recibes en `opciones` las llaves de
#      reportes/datasets/cobertura.py (cobertura, id_tipo_periodo, ejercicio, id_periodo,
#      id_periodo_hasta, mes, criterio_mes, salida); pásalas a resolver_periodos_de_cobertura.
#   `opciones` siempre trae además: ids_departamento, ruta_logo y nombre_empresa (los llena _execute).
@dataclass(frozen=True)
class PanelDeFiltros:
    clave: str                               # la que aparece en `filtros_usados` del reporte
    construir: str                           # método de App que crea el panel y devuelve su Frame
    leer_opciones: str                       # método de App -> dict de `opciones` (puede lanzar OpcionesInvalidasError)
    leer_memoria: str | None = None          # método de App(opciones) -> dict a recordar por empresa
    restaurar_memoria: str | None = None     # método de App(servidor, bd) que repone lo recordado


PANELES_DE_FILTROS = [
    PanelDeFiltros("solo_activos", "_construir_panel_activos", "_opciones_de_trabajadores"),
    PanelDeFiltros("cobertura", "_construir_panel_cobertura", "_opciones_de_cobertura",
                   "_memoria_de_cobertura", "_restaurar_memoria_de_cobertura"),
    PanelDeFiltros("comparativo", "_construir_panel_comparativo", "_opciones_de_comparativo",
                   "_memoria_de_comparativo", "_restaurar_memoria_de_comparativo"),
    PanelDeFiltros("acumulado", "_construir_panel_acumulado", "_opciones_de_acumulado",
                   "_memoria_de_acumulado", "_restaurar_memoria_de_acumulado"),
    PanelDeFiltros("dispersion", "_construir_panel_dispersion", "_opciones_de_dispersion",
                   "_memoria_de_dispersion", "_restaurar_memoria_de_dispersion"),
    PanelDeFiltros("agrupar_por", "_construir_panel_agrupacion", "_opciones_de_agrupacion"),
    PanelDeFiltros("isn", "_construir_panel_isn", "_opciones_de_isn_mensual",
                   "_memoria_de_isn", "_restaurar_memoria_de_isn"),
    PanelDeFiltros("fechas", "_construir_panel_fechas", "_opciones_de_fechas",
                   "_memoria_de_fechas", "_restaurar_memoria_de_fechas"),
    PanelDeFiltros("provision", "_construir_panel_provision", "_opciones_de_provision",
                   "_memoria_de_provision", "_restaurar_memoria_de_provision"),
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
        self._construir_fila_de_logo(s2, fila=2)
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
    # NOMBRE DE ARCHIVO SUGERIDO (uno por reporte)
    # ──────────────────────────────────────────────
    def _nombre_archivo_sugerido(self):
        """Nombre de archivo del reporte elegido: cada reporte arma el suyo (ver _nombres_sugeridos_por_reporte)."""
        construir_nombre = self._nombres_sugeridos_por_reporte().get(self._reporte_id, self._nombre_sugerido_trabajadores)
        return construir_nombre()

    def _nombres_sugeridos_por_reporte(self):
        """id de reporte -> función que arma su nombre. Un reporte nuevo agrega aquí su línea
        (y su patrón en PATRONES_DE_NOMBRE_SUGERIDO). Si usa la cobertura, su función puede apoyarse
        en _nombre_con_cobertura("Prefijo")."""
        return {
            "trabajadores": self._nombre_sugerido_trabajadores,
            "lista_de_raya": self._nombre_sugerido_lista_de_raya,
            "isn_mensual": self._nombre_sugerido_isn_mensual,
            "validacion_datos": self._nombre_sugerido_validacion_datos,
            "dispersion_bancaria": self._nombre_sugerido_dispersion,
            "comparativo_periodos": self._nombre_sugerido_comparativo,
            "acumulado_conceptos": self._nombre_sugerido_acumulado,
            "altas_bajas": self._nombre_sugerido_altas_bajas,
            "obligaciones_patronales": self._nombre_sugerido_obligaciones,
            "provision_aguinaldo_vacaciones": self._nombre_sugerido_provision,
        }

    @staticmethod
    def _fecha_de_hoy_para_nombre():
        return datetime.datetime.now().strftime("%d-%m-%Y")

    def _nombre_sugerido_trabajadores(self):
        estado = "Trabajadores Activos" if self._filter_active else "Todos los Trabajadores"
        return f"{estado} al {self._fecha_de_hoy_para_nombre()}.xlsx"

    def _nombre_con_cobertura(self, prefijo):
        """'<prefijo> Semanal 44-48-2026.xlsx' (rango), '... Semanal Noviembre 2026.xlsx' (mes); sin cobertura completa, '<prefijo>.xlsx'."""
        etiqueta = self._etiqueta_de_cobertura_para_archivo()
        return f"{prefijo} {etiqueta}.xlsx" if etiqueta else f"{prefijo}.xlsx"

    def _nombre_sugerido_lista_de_raya(self):
        """'Lista de raya Semanal 48-2026.xlsx'; sin periodo elegido todavía, solo 'Lista de raya.xlsx'."""
        return self._nombre_con_cobertura("Lista de raya")

    def _nombre_sugerido_isn_mensual(self):
        """'ISN Noviembre 2026.xlsx'"""
        mes, ejercicio = self._mes_isn_elegido(), self.isn_ejercicio_combo.get().strip()
        return f"ISN {NOMBRES_MESES[mes - 1]} {ejercicio}.xlsx".replace("  ", " ")

    def _nombre_sugerido_validacion_datos(self):
        return f"Validacion de datos al {self._fecha_de_hoy_para_nombre()}.xlsx"

    def _nombre_sugerido_dispersion(self):
        """'Dispersion Semanal 48-2026.xlsx' (el CSV de la dispersión lleva el mismo nombre con extensión .csv)."""
        return self._nombre_con_cobertura("Dispersion")

    def _nombre_sugerido_obligaciones(self):
        """'Obligaciones patronales Semanal Noviembre 2026.xlsx'"""
        return self._nombre_con_cobertura("Obligaciones patronales")

    def _nombre_sugerido_comparativo(self):
        """'Comparativo periodos 47 vs 48 2026.xlsx'; sin los dos periodos elegidos todavía, solo 'Comparativo periodos.xlsx'."""
        periodo_a = self._periodo_del_combo(self.comparativo_periodo_a_combo, self._periodos_comparativo)
        periodo_b = self._periodo_del_combo(self.comparativo_periodo_b_combo, self._periodos_comparativo)
        ejercicio = self.comparativo_ejercicio_combo.get().strip()
        if periodo_a is None or periodo_b is None or not ejercicio.isdigit():
            return "Comparativo periodos.xlsx"
        return f"Comparativo periodos {int(periodo_a['Numero'])} vs {int(periodo_b['Numero'])} {ejercicio}.xlsx"

    def _nombre_sugerido_acumulado(self):
        """'Acumulado por concepto Noviembre 2026.xlsx' (mes completo, sin el tipo de periodo) o
        'Acumulado por trabajador Semanal 44-48-2026.xlsx' (rango o ejercicio a la fecha)."""
        prefijo = f"Acumulado por {self._acumulado_ver_por_var.get()}"
        ejercicio = self.periodo_ejercicio_combo.get().strip()
        if self._cobertura_modo_var.get() == COBERTURA_MES and ejercicio.isdigit():
            return f"{prefijo} {NOMBRES_MESES[self._mes_cobertura_elegido() - 1]} {ejercicio}.xlsx"
        return self._nombre_con_cobertura(prefijo)

    def _nombre_sugerido_altas_bajas(self):
        """'Altas y bajas 01-11-2026 al 30-11-2026.xlsx'; con una fecha mal escrita, solo 'Altas y bajas.xlsx' (el aviso sale al generar)."""
        prefijo = {TIPO_AMBAS: "Altas y bajas", TIPO_ALTAS: "Altas", TIPO_BAJAS: "Bajas"}[self._tipo_movimiento_var.get()]
        try:
            desde = convertir_a_fecha(self._fecha_desde_var.get())
            hasta = convertir_a_fecha(self._fecha_hasta_var.get())
        except ValueError:
            return f"{prefijo}.xlsx"
        formato = FORMATO_DE_FECHA_EN_NOMBRE_DE_ARCHIVO
        return f"{prefijo} {desde.strftime(formato)} al {hasta.strftime(formato)}.xlsx"

    def _nombre_sugerido_provision(self):
        """'Provision aguinaldo y vacaciones al 03-12-2026.xlsx' (la fecha de corte)."""
        try:
            corte = convertir_a_fecha(self._fecha_corte_var.get())
        except ValueError:
            return "Provision aguinaldo y vacaciones.xlsx"
        return f"Provision aguinaldo y vacaciones al {corte.strftime(FORMATO_DE_FECHA_EN_NOMBRE_DE_ARCHIVO)}.xlsx"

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
        # Cualquier cambio de cobertura/periodo pasa por aquí; aprovecha para refrescar el concepto de pago
        # de la dispersión, que se arma con esa misma cobertura.
        self._actualizar_concepto_de_pago_sugerido()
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

    def _poner_tooltip(self, widget, texto, wraplength=0):
        """Globo de ayuda mínimo: Tkinter no trae tooltips, así que se crea uno al pasar el mouse."""
        globo = {"ventana": None}

        def mostrar(evento):
            ventana = tk.Toplevel(widget)
            ventana.wm_overrideredirect(True)
            ventana.wm_geometry(f"+{evento.x_root + 12}+{evento.y_root + 12}")
            tk.Label(ventana, text=texto, bg=C["card"], fg=C["text"], font=("Segoe UI", 8), relief="solid", bd=1, padx=6, pady=3,
                     wraplength=wraplength, justify="left").pack()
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
        # Sin subtítulo (tarjetas compactas del selector de reportes) la etiqueta existe pero no ocupa lugar.
        if sublabel:
            s.pack(fill="x", pady=(0, 8))
        else:
            t.pack_configure(pady=(8, 8))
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
        fila_de_tarjetas.columnconfigure(tuple(range(COLUMNAS_DE_TARJETAS_DE_REPORTE)), weight=1, uniform="tarjetas")
        self._tarjetas_de_reporte = {}
        for posicion, reporte in enumerate(CATALOGO_REPORTES):
            # Tarjeta compacta: solo el nombre (puede ocupar dos renglones). La descripción completa se ve
            # al pasar el mouse y, del reporte elegido, en la línea de abajo.
            tarjeta = self._mk_toggle(fila_de_tarjetas, reporte.nombre_visible, "", False,
                                      lambda id_reporte=reporte.id: self._set_reporte(id_reporte))
            tarjeta._title_lbl.configure(font=("Segoe UI", 10, "bold"), wraplength=230, justify="left")
            self._poner_tooltip(tarjeta, reporte.descripcion, wraplength=360)
            self._poner_tooltip(tarjeta._title_lbl, reporte.descripcion, wraplength=360)
            tarjeta.grid(row=posicion // COLUMNAS_DE_TARJETAS_DE_REPORTE, column=posicion % COLUMNAS_DE_TARJETAS_DE_REPORTE,
                         sticky="nsew", padx=3, pady=3)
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

    def _crear_etiqueta_de_filtro(self, padre, texto, fila):
        tk.Label(padre, text=texto, bg=C["card"], fg=C["text_dim"], font=("Segoe UI", 9)).grid(row=fila, column=0, sticky="w", padx=(0, 8), pady=3)

    def _crear_combo_de_filtro(self, padre, fila, al_elegir, ancho=34, valores=()):
        """Combo de solo lectura en la columna 1 de la fila indicada."""
        combo = ttk.Combobox(padre, width=ancho, state="readonly", font=("Segoe UI", 10), values=list(valores))
        combo.grid(row=fila, column=1, sticky="w", pady=3)
        combo.bind("<<ComboboxSelected>>", lambda e: al_elegir())
        return combo

    def _crear_entrada_de_filtro(self, padre, ancho, variable=None):
        """Campo de texto con el estilo de la ventana (opcionalmente ligado a una variable de Tk)."""
        return tk.Entry(padre, width=ancho, textvariable=variable, font=("Segoe UI", 10), bg=C["surface"], fg=C["text"],
                        insertbackground=C["white"], relief="flat", highlightthickness=1, highlightcolor=C["accent"],
                        highlightbackground=C["border"])

    def _crear_casilla_de_filtro(self, padre, texto, variable, fila, al_cambiar=None):
        """Casilla (Checkbutton) en la columna 1 de la fila indicada."""
        casilla = tk.Checkbutton(padre, text=texto, variable=variable, command=al_cambiar, bg=C["card"], fg=C["text"],
                                 activebackground=C["card"], selectcolor=C["surface"], font=("Segoe UI", 9), relief="flat")
        casilla.grid(row=fila, column=1, columnspan=2, sticky="w")
        return casilla

    def _crear_nota_de_filtro(self, padre, texto, fila, columna=1):
        """Texto chico de ayuda debajo (o junto) a un campo."""
        etiqueta = tk.Label(padre, text=texto, bg=C["card"], fg=C["text_mute"], font=("Segoe UI", 8), anchor="w", justify="left")
        etiqueta.grid(row=fila, column=columna, columnspan=2, sticky="w")
        return etiqueta

    def _crear_variable_que_define_el_nombre(self, valor_inicial):
        """Variable de texto que, al cambiar (por el usuario o por código), vuelve a sugerir el nombre del archivo."""
        variable = tk.StringVar(value=valor_inicial)
        variable.trace_add("write", lambda *_: self._al_cambiar_texto_que_define_el_nombre())
        return variable

    def _al_cambiar_texto_que_define_el_nombre(self):
        # La caja de ruta se crea después de los paneles; antes de eso no hay nombre que actualizar.
        if hasattr(self, "file_entry"):
            self._update_default_filename()

    def _crear_radios_de_filtro(self, padre, fila, etiqueta, opciones, variable, al_elegir):
        """Fila 'Etiqueta: (•) opción 1  ( ) opción 2' en vertical; devuelve el marco que contiene los radios."""
        self._crear_etiqueta_de_filtro(padre, etiqueta, fila)
        marco = tk.Frame(padre, bg=C["card"])
        marco.grid(row=fila, column=1, columnspan=2, sticky="w")
        for valor, texto in opciones:
            self._crear_radio(marco, texto, valor, variable, al_elegir).pack(anchor="w")
        return marco

    def _leer_numero_de_filtro(self, entrada, nombre, minimo, maximo, ejemplo, minimo_incluido=True):
        """Número de un campo de texto (acepta coma decimal). Mensaje claro si no es número o se sale del rango.
        La comparación se escribe 'minimo <= x <= maximo' a propósito: un NaN ('nan') la hace falsa y se rechaza."""
        texto = entrada.get().strip().replace(",", ".")
        if not texto:
            raise OpcionesInvalidasError(f"Escribe {nombre} (Paso 4), por ejemplo {ejemplo}.")
        try:
            valor = float(texto)
        except ValueError:
            raise OpcionesInvalidasError(f"No entiendo {nombre}: '{texto}'. Escribe un número, por ejemplo {ejemplo}.") from None
        dentro_del_minimo = minimo <= valor if minimo_incluido else minimo < valor
        if not (dentro_del_minimo and valor <= maximo):
            rango = (f"entre {minimo:g} y {maximo:g}" if minimo_incluido
                     else f"mayor que {minimo:g} y, como máximo, {maximo:g}")
            raise OpcionesInvalidasError(f"Revisa {nombre}: debe estar {rango} (escribiste {texto}).")
        return valor

    @staticmethod
    def _leer_fecha_de_filtro(texto, nombre):
        """Fecha tecleada como DD/MM/AAAA; mensaje claro si falta o no existe (p. ej. 31/02/2026)."""
        texto = texto.strip()
        if not texto:
            raise OpcionesInvalidasError(f"Escribe {nombre} (Paso 4) con el formato DD/MM/AAAA.")
        try:
            return convertir_a_fecha(texto)
        except ValueError:
            raise OpcionesInvalidasError(
                f"{nombre[0].upper() + nombre[1:]} '{texto}' no es una fecha válida; usa el formato DD/MM/AAAA, "
                f"por ejemplo 31/12/2026.") from None

    # ---- panel de COBERTURA: un periodo / rango / mes completo / ejercicio a la fecha ----
    def _crear_radio(self, padre, texto, valor, variable, al_elegir):
        """Botón de opción con el estilo de la ventana."""
        return tk.Radiobutton(padre, text=texto, value=valor, variable=variable, command=al_elegir, bg=C["card"], fg=C["text"],
                              activebackground=C["card"], activeforeground=C["white"], selectcolor=C["surface"],
                              disabledforeground=C["text_mute"], font=("Segoe UI", 9), relief="flat", anchor="w")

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
        self._cobertura_criterio_var = tk.StringVar(value=CRITERIOS_ISN[0][0])
        self._radios_de_criterio_cobertura = {}
        for valor, texto in CRITERIOS_ISN:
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

    def _filtros_del_reporte_elegido(self):
        """'filtros_usados' del reporte activo (vacío si todavía no hay uno)."""
        return obtener_reporte(self._reporte_id).filtros_usados if self._reporte_id else ()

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
        if memoria.get("ultimo_criterio_mes") in dict(CRITERIOS_ISN):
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

    # ---- panel de DISPERSIÓN BANCARIA: concepto de pago, qué incluir y banco/layout ----
    def _construir_panel_dispersion(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Concepto de pago:", 0)
        marco_concepto = tk.Frame(panel, bg=C["card"])
        marco_concepto.grid(row=0, column=1, columnspan=2, sticky="w", pady=3)
        self._concepto_pago_var = tk.StringVar()
        self.concepto_pago_entry = self._crear_entrada_de_filtro(marco_concepto, 38, self._concepto_pago_var)
        self.concepto_pago_entry.pack(side="left")
        self._mk_btn(marco_concepto, "Automático", self._poner_concepto_de_pago_automatico, "ghost").pack(side="left", padx=(6, 0))
        self._crear_nota_de_filtro(
            panel, f"Es lo que el trabajador ve en su banco. Se arma solo con el periodo (NOMINA ...); puedes editarlo "
                   f"(máximo {LONGITUD_MAXIMA_CONCEPTO_POR_OMISION} caracteres).", 1)

        self._dispersion_solo_neto_positivo_var = tk.BooleanVar(value=True)
        self._crear_casilla_de_filtro(panel, "Incluir solo trabajadores con neto mayor a 0", self._dispersion_solo_neto_positivo_var, 2)
        self._dispersion_incluir_efectivo_var = tk.BooleanVar(value=True)
        self._crear_casilla_de_filtro(panel, "Incluir hoja de efectivo (reparto de billetes y monedas de quien no tiene CLABE)",
                                      self._dispersion_incluir_efectivo_var, 3)
        self._dispersion_generar_csv_var = tk.BooleanVar(value=True)
        self._crear_casilla_de_filtro(panel, "Generar también el archivo CSV para subir a la banca electrónica",
                                      self._dispersion_generar_csv_var, 4, self._al_cambiar_generar_csv)

        self._crear_etiqueta_de_filtro(panel, "Banco / layout:", 5)
        self._claves_de_banco_por_texto = {NOMBRES_DE_BANCO_EN_PANTALLA.get(clave, clave.capitalize()): clave
                                           for clave in listar_bancos_disponibles()}
        self.dispersion_banco_combo = self._crear_combo_de_filtro(panel, 5, lambda: None, ancho=38,
                                                                  valores=list(self._claves_de_banco_por_texto))
        self.dispersion_banco_combo.current(0)
        self._crear_nota_de_filtro(panel, "Los layouts de cada banco se agregan cuando se tiene su formato oficial.", 6)
        return panel

    def _al_cambiar_generar_csv(self):
        """Sin CSV no hay layout que elegir: el combo de banco se apaga."""
        self.dispersion_banco_combo.configure(state="readonly" if self._dispersion_generar_csv_var.get() else "disabled")

    def _concepto_de_pago_automatico(self):
        """'NOMINA SEMANAL 48-2026' con lo que ya esté elegido en la cobertura; solo 'NOMINA' si aún no hay periodo."""
        etiqueta = self._etiqueta_de_cobertura_para_archivo()
        if not etiqueta:
            return "NOMINA"
        return concepto_de_pago_por_omision(CoberturaResuelta(descripcion="", etiqueta_archivo=etiqueta))

    def _actualizar_concepto_de_pago_sugerido(self):
        """Pone el concepto sugerido salvo que el usuario ya lo haya editado (distinto del último sugerido)."""
        if not hasattr(self, "_concepto_pago_var"):
            return
        actual = self._concepto_pago_var.get().strip()
        if actual and actual != self._concepto_pago_automatico:
            return
        self._concepto_pago_automatico = self._concepto_de_pago_automatico()
        self._concepto_pago_var.set(self._concepto_pago_automatico)

    def _poner_concepto_de_pago_automatico(self):
        """Botón 'Automático': descarta lo escrito y vuelve a armar el concepto con el periodo."""
        self._concepto_pago_automatico = ""
        self._concepto_pago_var.set("")
        self._actualizar_concepto_de_pago_sugerido()

    def _clave_de_banco_elegida(self):
        return self._claves_de_banco_por_texto.get(self.dispersion_banco_combo.get())

    def _opciones_de_dispersion(self):
        concepto = self._concepto_pago_var.get().strip()
        if len(concepto) > LONGITUD_MAXIMA_CONCEPTO_POR_OMISION:
            raise OpcionesInvalidasError(
                f"El concepto de pago tiene {len(concepto)} caracteres y muchos bancos rechazan más de "
                f"{LONGITUD_MAXIMA_CONCEPTO_POR_OMISION}. Acórtalo o usa el botón 'Automático' (Paso 4).")
        banco = self._clave_de_banco_elegida()
        if banco is None:
            raise OpcionesInvalidasError("Elige el banco / layout del archivo de dispersión (Paso 4).")
        return {
            "concepto_pago": concepto,
            "solo_neto_positivo": bool(self._dispersion_solo_neto_positivo_var.get()),
            "incluir_efectivo": bool(self._dispersion_incluir_efectivo_var.get()),
            "generar_csv": bool(self._dispersion_generar_csv_var.get()),
            "banco_layout": banco,
        }

    def _memoria_de_dispersion(self, opciones):
        """Se recuerda el concepto solo si el usuario lo personalizó (uno automático cambia con cada periodo)."""
        concepto_personalizado = "" if opciones["concepto_pago"] == self._concepto_pago_automatico else opciones["concepto_pago"]
        return {
            "dispersion_concepto_pago": concepto_personalizado,
            "dispersion_solo_neto_positivo": opciones["solo_neto_positivo"],
            "dispersion_incluir_efectivo": opciones["incluir_efectivo"],
            "dispersion_generar_csv": opciones["generar_csv"],
            "dispersion_banco_layout": opciones["banco_layout"],
        }

    def _restaurar_memoria_de_dispersion(self, servidor, base_de_datos):
        memoria = perfiles.obtener_memoria_empresa(servidor, base_de_datos)
        self._concepto_pago_automatico = ""
        self._concepto_pago_var.set(str(memoria.get("dispersion_concepto_pago") or ""))
        self._dispersion_solo_neto_positivo_var.set(bool(memoria.get("dispersion_solo_neto_positivo", True)))
        self._dispersion_incluir_efectivo_var.set(bool(memoria.get("dispersion_incluir_efectivo", True)))
        self._dispersion_generar_csv_var.set(bool(memoria.get("dispersion_generar_csv", True)))
        for texto, clave in self._claves_de_banco_por_texto.items():
            if clave == memoria.get("dispersion_banco_layout"):
                self.dispersion_banco_combo.set(texto)
        self._al_cambiar_generar_csv()

    # ---- panel de FECHAS (altas y bajas): desde / hasta y qué movimientos ----
    def _construir_panel_fechas(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        # Por omisión el mes ANTERIOR completo: las altas y bajas se concilian con el IMSS ya terminado el mes.
        desde, hasta = rango_del_mes_anterior(datetime.date.today())
        self._fecha_desde_var = self._crear_variable_que_define_el_nombre(desde.strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._fecha_hasta_var = self._crear_variable_que_define_el_nombre(hasta.strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._crear_etiqueta_de_filtro(panel, "Desde:", 0)
        self._crear_entrada_de_filtro(panel, 14, self._fecha_desde_var).grid(row=0, column=1, sticky="w", pady=3)
        self._crear_etiqueta_de_filtro(panel, "Hasta:", 1)
        self._crear_entrada_de_filtro(panel, 14, self._fecha_hasta_var).grid(row=1, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  formato DD/MM/AAAA (por omisión, el mes anterior completo)", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=0, column=2, rowspan=2, sticky="w")
        self._tipo_movimiento_var = tk.StringVar(value=TIPO_AMBAS)
        self._crear_radios_de_filtro(panel, 2, "Movimientos:", OPCIONES_DE_TIPO_MOVIMIENTO, self._tipo_movimiento_var,
                                     self._update_default_filename)
        return panel

    def _opciones_de_fechas(self):
        desde = self._leer_fecha_de_filtro(self._fecha_desde_var.get(), "la fecha inicial (Desde)")
        hasta = self._leer_fecha_de_filtro(self._fecha_hasta_var.get(), "la fecha final (Hasta)")
        if desde > hasta:
            raise OpcionesInvalidasError(
                f"La fecha inicial ({desde:{FORMATO_DE_FECHA_EN_PANTALLA}}) es posterior a la final "
                f"({hasta:{FORMATO_DE_FECHA_EN_PANTALLA}}). Intercámbialas (Paso 4).")
        return {"fecha_desde": desde, "fecha_hasta": hasta, "tipo_movimiento": self._tipo_movimiento_var.get()}

    def _memoria_de_fechas(self, opciones):
        """Las fechas NO se recuerdan (siempre arrancan en el mes anterior); sí qué movimientos se pidieron."""
        return {"altas_bajas_tipo_movimiento": opciones["tipo_movimiento"]}

    def _restaurar_memoria_de_fechas(self, servidor, base_de_datos):
        recordado = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("altas_bajas_tipo_movimiento")
        self._tipo_movimiento_var.set(recordado if recordado in dict(OPCIONES_DE_TIPO_MOVIMIENTO) else TIPO_AMBAS)

    # ---- panel de PROVISIÓN: fecha de corte, días de aguinaldo y % de prima vacacional ----
    def _construir_panel_provision(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._fecha_corte_var = self._crear_variable_que_define_el_nombre(datetime.date.today().strftime(FORMATO_DE_FECHA_EN_PANTALLA))
        self._crear_etiqueta_de_filtro(panel, "Fecha de corte:", 0)
        self._crear_entrada_de_filtro(panel, 14, self._fecha_corte_var).grid(row=0, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  DD/MM/AAAA (por omisión, hoy)", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=0, column=2, sticky="w")
        self._crear_etiqueta_de_filtro(panel, "Días de aguinaldo:", 1)
        self.provision_dias_aguinaldo_entry = self._crear_entrada_de_filtro(panel, 8)
        self.provision_dias_aguinaldo_entry.insert(0, f"{DIAS_DE_AGUINALDO_POR_OMISION:g}")
        self.provision_dias_aguinaldo_entry.grid(row=1, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  la ley pide mínimo 15; tu empresa puede dar más", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=1, column=2, sticky="w")
        self._crear_etiqueta_de_filtro(panel, "% prima vacacional:", 2)
        self.provision_prima_entry = self._crear_entrada_de_filtro(panel, 8)
        self.provision_prima_entry.insert(0, f"{PORCENTAJE_PRIMA_POR_OMISION:g}")
        self.provision_prima_entry.grid(row=2, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  la ley pide mínimo 25 %", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=2, column=2, sticky="w")
        return panel

    def _opciones_de_provision(self):
        return {
            "fecha_corte": self._leer_fecha_de_filtro(self._fecha_corte_var.get(), "la fecha de corte"),
            "dias_aguinaldo": self._leer_numero_de_filtro(
                self.provision_dias_aguinaldo_entry, "los días de aguinaldo", 0, 365, "15", minimo_incluido=False),
            "porcentaje_prima_vacacional": self._leer_numero_de_filtro(
                self.provision_prima_entry, "el porcentaje de prima vacacional", 0, 100, "25"),
        }

    def _memoria_de_provision(self, opciones):
        return {"provision_dias_aguinaldo": opciones["dias_aguinaldo"],
                "provision_porcentaje_prima": opciones["porcentaje_prima_vacacional"]}

    def _restaurar_memoria_de_provision(self, servidor, base_de_datos):
        memoria = perfiles.obtener_memoria_empresa(servidor, base_de_datos)
        for entrada, llave, por_omision in ((self.provision_dias_aguinaldo_entry, "provision_dias_aguinaldo", DIAS_DE_AGUINALDO_POR_OMISION),
                                            (self.provision_prima_entry, "provision_porcentaje_prima", PORCENTAJE_PRIMA_POR_OMISION)):
            entrada.delete(0, tk.END)
            entrada.insert(0, f"{memoria.get(llave, por_omision):g}")

    # ---- panel del COMPARATIVO: tipo, ejercicio, periodo A, periodo B y umbral ----
    def _construir_panel_comparativo(self, padre):
        panel = tk.Frame(padre, bg=C["card"])
        self._crear_etiqueta_de_filtro(panel, "Tipo de periodo:", 0)
        self.comparativo_tipo_combo = self._crear_combo_de_filtro(panel, 0, self._al_elegir_tipo_comparativo)
        tk.Label(panel, text="  los dos periodos deben ser del mismo tipo", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=0, column=2, sticky="w")
        self._crear_etiqueta_de_filtro(panel, "Ejercicio:", 1)
        self.comparativo_ejercicio_combo = self._crear_combo_de_filtro(panel, 1, self._al_elegir_ejercicio_comparativo, ancho=12)
        self._crear_etiqueta_de_filtro(panel, "Periodo A:", 2)
        self.comparativo_periodo_a_combo = self._crear_combo_de_filtro(panel, 2, self._update_default_filename, ancho=40)
        self._crear_etiqueta_de_filtro(panel, "Periodo B:", 3)
        self.comparativo_periodo_b_combo = self._crear_combo_de_filtro(panel, 3, self._update_default_filename, ancho=40)
        self._crear_etiqueta_de_filtro(panel, "Umbral de variación %:", 4)
        self.comparativo_umbral_entry = self._crear_entrada_de_filtro(panel, 8)
        self.comparativo_umbral_entry.insert(0, f"{UMBRAL_POR_OMISION_PORCENTAJE:g}")
        self.comparativo_umbral_entry.grid(row=4, column=1, sticky="w", pady=3)
        tk.Label(panel, text="  se resaltan en rojo las variaciones mayores a este porcentaje", bg=C["card"], fg=C["text_mute"],
                 font=("Segoe UI", 8)).grid(row=4, column=2, sticky="w")
        return panel

    @staticmethod
    def _periodo_del_combo(combo, periodos):
        """Fila (Series) del periodo elegido en un combo de periodos, o None si todavía no hay."""
        posicion = combo.current()
        if periodos is None or posicion < 0 or posicion >= len(periodos):
            return None
        return periodos.iloc[posicion]

    def _opciones_de_comparativo(self):
        id_tipo = self._id_del_tipo_en_combo(self.comparativo_tipo_combo)
        if id_tipo is None:
            raise OpcionesInvalidasError("Elige el tipo de periodo del comparativo (Paso 4). Los tipos vienen de ContpaqI.")
        periodo_a = self._periodo_del_combo(self.comparativo_periodo_a_combo, self._periodos_comparativo)
        periodo_b = self._periodo_del_combo(self.comparativo_periodo_b_combo, self._periodos_comparativo)
        if periodo_a is None or periodo_b is None:
            raise OpcionesInvalidasError("Elige los dos periodos del comparativo (Periodo A y Periodo B, Paso 4). "
                                         "Si las listas están vacías, espera a que carguen o revisa el ejercicio.")
        if int(periodo_a["IdPeriodo"]) == int(periodo_b["IdPeriodo"]):
            raise OpcionesInvalidasError("El Periodo A y el Periodo B son el mismo; elige dos periodos distintos para compararlos (Paso 4).")
        umbral = self._leer_numero_de_filtro(self.comparativo_umbral_entry, "el umbral de variación", 0, 100000, "20")
        return {"id_tipo_periodo": id_tipo, "id_periodo_a": int(periodo_a["IdPeriodo"]),
                "id_periodo_b": int(periodo_b["IdPeriodo"]), "umbral_porcentaje": umbral}

    def _memoria_de_comparativo(self, opciones):
        return {"ultimo_tipo_periodo": opciones["id_tipo_periodo"], "comparativo_umbral_porcentaje": opciones["umbral_porcentaje"]}

    def _restaurar_memoria_de_comparativo(self, servidor, base_de_datos):
        umbral = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("comparativo_umbral_porcentaje")
        self.comparativo_umbral_entry.delete(0, tk.END)
        self.comparativo_umbral_entry.insert(0, f"{umbral if umbral is not None else UMBRAL_POR_OMISION_PORCENTAJE:g}")

    def _asegurar_catalogos_del_comparativo(self):
        """El comparativo carga sus ejercicios y periodos solo cuando su reporte está elegido (no gasta consultas
        si nadie lo usa). Llamarlo al elegir el reporte y al terminar de cargar los tipos de periodo de la empresa."""
        if self._reporte_id != "comparativo_periodos" or self._tipos_periodo is None:
            return
        if self.comparativo_tipo_combo.get() or not len(self._tipos_periodo):
            return
        servidor, base_de_datos = self.server_combo.get().strip(), self._obtener_base_de_datos_elegida()
        self.comparativo_tipo_combo.current(self._posicion_del_tipo_recordado(servidor, base_de_datos))
        self._al_elegir_tipo_comparativo()

    def _al_elegir_tipo_comparativo(self):
        """Tipo elegido en el comparativo: trae sus ejercicios (años) en un hilo."""
        id_tipo = self._id_del_tipo_en_combo(self.comparativo_tipo_combo)
        if id_tipo is None:
            return
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        numero = self._nueva_solicitud("ejercicios_comparativo")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_ejercicios(datos, base_de_datos, id_tipo),
            lambda ejercicios: self._ejercicios_del_comparativo_listos(numero, ejercicios),
            "cargar los ejercicios del comparativo",
        )

    def _ejercicios_del_comparativo_listos(self, numero, ejercicios):
        if not self._solicitud_vigente("ejercicios_comparativo", numero):
            return
        self.comparativo_ejercicio_combo["values"] = [str(e) for e in ejercicios]
        self._vaciar_combos_del_comparativo()
        if not ejercicios:
            self.comparativo_ejercicio_combo.set("")
            self._update_default_filename()
            return
        hoy = datetime.date.today().year
        self.comparativo_ejercicio_combo.current(ejercicios.index(hoy) if hoy in ejercicios else 0)
        self._al_elegir_ejercicio_comparativo()

    def _vaciar_combos_del_comparativo(self):
        self._periodos_comparativo = None
        for combo in (self.comparativo_periodo_a_combo, self.comparativo_periodo_b_combo):
            combo["values"] = ()
            combo.set("")

    def _al_elegir_ejercicio_comparativo(self):
        """Ejercicio elegido en el comparativo: trae los periodos del tipo+año en un hilo."""
        id_tipo, ejercicio = self._id_del_tipo_en_combo(self.comparativo_tipo_combo), self.comparativo_ejercicio_combo.get().strip()
        if id_tipo is None or not ejercicio:
            return
        datos, base_de_datos = self._construir_datos_conexion(), self._obtener_base_de_datos_elegida()
        numero = self._nueva_solicitud("periodos_comparativo")
        self._ejecutar_en_hilo(
            lambda: catalogos_nomina.listar_periodos(datos, base_de_datos, id_tipo, int(ejercicio)),
            lambda periodos: self._periodos_del_comparativo_listos(numero, periodos),
            "cargar los periodos del comparativo",
        )

    def _periodos_del_comparativo_listos(self, numero, periodos):
        """Llena A y B: B arranca en el periodo sugerido (el último que ya inició) y A en el anterior."""
        if not self._solicitud_vigente("periodos_comparativo", numero):
            return
        self._periodos_comparativo = periodos
        for combo in (self.comparativo_periodo_a_combo, self.comparativo_periodo_b_combo):
            combo["values"] = list(periodos["Etiqueta"])
        sugerido = catalogos_nomina.periodo_sugerido(periodos)
        if sugerido is not None:
            posicion_b = list(periodos["IdPeriodo"]).index(sugerido)
            self.comparativo_periodo_b_combo.current(posicion_b)
            self.comparativo_periodo_a_combo.current(max(posicion_b - 1, 0))
        self._update_default_filename()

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
        # Jalisco = 3%. Arranca en 3 (ya no vacío); la tasa que realmente aplicó ContpaqI se muestra en el reporte.
        self.isn_tasa_entry.insert(0, TASA_ISN_INICIAL)
        tk.Label(marco_tasa, text="  Jalisco: 3 (la fija la Ley de Ingresos de cada estado; se recuerda por empresa)", bg=C["card"],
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
        reporte = obtener_reporte(id_reporte)
        self._descripcion_del_reporte_label.configure(text=reporte.descripcion)
        self._mostrar_paneles_del_reporte(reporte.filtros_usados)
        self._asegurar_catalogos_del_comparativo()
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
        # Las banderas del panel de cobertura ("cobertura_ejercicio", "cobertura_salida") dependen del reporte.
        self._configurar_modos_de_cobertura()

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
        """Posición en el combo del último tipo de periodo usado en ESTA empresa (0 si no hay o ya no existe)."""
        recordado = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("ultimo_tipo_periodo")
        for posicion, id_tipo in enumerate(self._tipos_periodo["Id"]):
            if str(self._id_para_json(id_tipo)) == str(recordado):
                return posicion
        return 0

    def _restaurar_memoria_de_isn(self, servidor, base_de_datos):
        """Tasa ISN recordada de esta empresa; si no hay, la de Jalisco (3)."""
        tasa = perfiles.obtener_memoria_empresa(servidor, base_de_datos).get("tasa_isn")
        self.isn_tasa_entry.delete(0, tk.END)
        self.isn_tasa_entry.insert(0, f"{tasa:g}" if tasa is not None else TASA_ISN_INICIAL)

    def _memoria_de_isn(self, opciones):
        """La tasa ISN se recuerda por empresa (si el campo quedó vacío se usó la de Jalisco: nada que recordar)."""
        return {"tasa_isn": opciones["tasa_isn"]} if opciones.get("tasa_isn") is not None else {}

    def _habilitar_criterio_mes_contpaqi(self, habilitado):
        """Sin la columna 'mes' en los periodos, el criterio "Mes asignado por ContpaqI" no se puede calcular (ni en el ISN ni en la cobertura)."""
        for radios, variable in ((self._radios_de_criterio, self._isn_criterio_var),
                                 (self._radios_de_criterio_cobertura, self._cobertura_criterio_var)):
            radios["mes_contpaqi"].configure(state="normal" if habilitado else "disabled")
            if not habilitado and variable.get() == "mes_contpaqi":
                variable.set(CRITERIOS_ISN[0][0])

    def _llenar_ejercicios_isn(self, ejercicios):
        """Años disponibles para el ISN; siempre incluye el que está elegido para no perder el default."""
        elegido = self.isn_ejercicio_combo.get().strip()
        valores = [str(e) for e in ejercicios]
        if elegido and elegido not in valores:
            valores.insert(0, elegido)
        self.isn_ejercicio_combo["values"] = valores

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
        self._actualizar_vista_del_logo()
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
            opciones.update(self._opciones_de_encabezado(server, db))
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
        for ruta_adicional in resultado.archivos_adicionales:
            # Algunos generadores (dispersión) ya mencionan su archivo en el resumen: no se repite.
            if not any(ruta_adicional in linea for linea in resultado.resumen):
                self._log(f"Archivo adicional: {ruta_adicional}", "success")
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
        if resultado.archivos_adicionales:
            texto += "\n\nArchivos adicionales:\n" + "\n".join(resultado.archivos_adicionales)
        if resultado.advertencias:
            texto += f"\n\nAdvertencias: {len(resultado.advertencias)} (están en el log)"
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

ARCHIVO_DE_ERRORES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "error_log.txt")


def _registrar_error_fatal(tipo_error, error, traza):
    """Guarda en error_log.txt un error que tumbaría la app y avisa con un cuadro de dialogo.

    Por qué existe: la app se abre con pythonw.exe (sin consola, ver Reporteador.vbs). Sin
    consola, un error al arrancar no se vería en ningún lado y la ventana simplemente no
    abriría. Así el usuario recibe un mensaje y el error queda guardado para revisarlo.
    """
    import traceback
    texto = "".join(traceback.format_exception(tipo_error, error, traza))
    try:
        with open(ARCHIVO_DE_ERRORES, "a", encoding="utf-8") as archivo:
            archivo.write(f"--- {datetime.datetime.now():%Y-%m-%d %H:%M:%S} ---\n{texto}\n")
    except OSError:
        pass  # carpeta sin permiso de escritura: al menos se muestra el aviso
    try:
        messagebox.showerror(
            "Error inesperado",
            f"La aplicacion tuvo un error:\n\n{error}\n\nEl detalle quedo guardado en:\n{ARCHIVO_DE_ERRORES}")
    except Exception:
        pass


if __name__ == "__main__":
    import sys
    sys.excepthook = _registrar_error_fatal  # cubre errores al arrancar y en la ventana principal
    root = tk.Tk()
    root.report_callback_exception = _registrar_error_fatal  # errores dentro de botones y eventos
    App(root)
    root.mainloop()
