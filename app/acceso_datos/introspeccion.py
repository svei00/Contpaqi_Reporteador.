"""Descubrir qué hay en el servidor: empresas (bases de datos), tablas y columnas."""

from dataclasses import dataclass

from acceso_datos.conexion import DatosConexion, abrir_conexion

TIPO_NOMINAS = "Nóminas"
TIPO_CONTABILIDAD = "Contabilidad"
TIPO_COMERCIAL = "Comercial"
TIPO_OTRO = "Otro"

# Bases propias de SQL Server (como en el monolito).
BASES_DEL_SISTEMA_SQL = {"master", "tempdb", "model", "msdb", "reportserver", "reportservertempdb"}
# Bases de apoyo de ContpaqI: no son empresas y asustan al usuario si aparecen.
BASES_DEL_SISTEMA_CONTPAQI = {"nomgenerales", "generalessql", "compacwadmin", "db_directory"}

# Tablas de la BD de configuración general de Nóminas donde vive el nombre de la empresa.
BASE_GENERAL_NOMINAS = "nomGenerales"
TABLA_EMPRESAS_NOMINAS = "NOM10000"
COLUMNAS_NOMBRE_EMPRESA = ["nombreempresa", "nombre"]
COLUMNAS_RUTA_EMPRESA = ["rutaempresa", "basedatos", "nombrebasedatos"]


@dataclass
class BaseDeDatosContpaqi:
    nombre_bd: str
    tipo_sistema: str      # "Nóminas" | "Contabilidad" | "Comercial" | "Otro"
    nombre_empresa: str    # nombre legible (Nóminas y Contabilidad); si no se sabe, el nombre de la BD


def corchetes(nombre: str) -> str:
    """Encierra un identificador en [ ] duplicando cualquier ']' interno (QUOTENAME en Python)."""
    return "[" + nombre.replace("]", "]]") + "]"


def clasificar_tipo_sistema(nombres_de_tablas) -> str:
    """Deduce a qué sistema de ContpaqI pertenece una BD según las tablas que tiene."""
    tablas = {t.lower() for t in nombres_de_tablas}
    if "nom10001" in tablas or "nomempleado" in tablas:
        return TIPO_NOMINAS
    if "cuentas" in tablas and ("polizas" in tablas or "saldoscuentas" in tablas):
        return TIPO_CONTABILIDAD
    if "admdocumentos" in tablas:
        return TIPO_COMERCIAL
    return TIPO_OTRO


def es_base_del_sistema(nombre_bd: str) -> bool:
    nombre = nombre_bd.lower()
    return nombre in BASES_DEL_SISTEMA_SQL or nombre in BASES_DEL_SISTEMA_CONTPAQI


def _validar_nombre_bd(nombre_bd: str, nombres_validos: list[str]) -> str:
    """Solo se interpola en SQL un nombre de BD que el propio servidor nos dio."""
    if nombre_bd not in nombres_validos:
        raise ValueError(f"Base de datos desconocida: {nombre_bd!r}")
    return corchetes(nombre_bd)


def _leer_tablas_de_otra_bd(cursor, nombre_bd: str, nombres_validos: list[str]) -> list[str]:
    """Una consulta por BD a [bd].sys.tables. Sin permisos -> lista vacía (tipo 'Otro')."""
    try:
        cursor.execute(f"SELECT name FROM {_validar_nombre_bd(nombre_bd, nombres_validos)}.sys.tables")
        return [fila[0] for fila in cursor.fetchall()]
    except Exception:
        return []


def listar_bases_de_datos(datos: DatosConexion) -> list[BaseDeDatosContpaqi]:
    """Lista las empresas/BD del servidor con su tipo de sistema y nombre legible.

    Oculta SIEMPRE las BD del sistema (SQL Server y las de apoyo de ContpaqI).
    No filtra por tipo: la GUI lo hace según la pestaña (Nómina o Contabilidad).
    """
    conexion = abrir_conexion(datos, timeout=15)
    try:
        cursor = conexion.cursor()
        cursor.execute("SELECT name FROM sys.databases WHERE state_desc = 'ONLINE' ORDER BY name")
        nombres = [fila[0] for fila in cursor.fetchall()]
        resultado = []
        for nombre_bd in nombres:
            if es_base_del_sistema(nombre_bd):
                continue
            tipo = clasificar_tipo_sistema(_leer_tablas_de_otra_bd(cursor, nombre_bd, nombres))
            leer_nombre = {TIPO_NOMINAS: obtener_nombre_empresa,
                           TIPO_CONTABILIDAD: obtener_nombre_empresa_contable}.get(tipo)
            nombre_empresa = leer_nombre(conexion, nombre_bd) if leer_nombre else nombre_bd
            resultado.append(BaseDeDatosContpaqi(nombre_bd, tipo, nombre_empresa))
        return resultado
    finally:
        conexion.close()


# ──────────────────────────────────────────────
# NOMBRE DE LA EMPRESA (nomGenerales.NOM10000)
# ──────────────────────────────────────────────
def _puntaje_de_coincidencia(texto_ruta: str, nombre_bd: str) -> int:
    """2 = el texto ES la BD (o termina en ella); 1 = solo la contiene; 0 = nada."""
    ruta = str(texto_ruta or "").strip().lower().replace("\\", "/").rstrip("/")
    bd = nombre_bd.lower()
    if not ruta:
        return 0
    ultimo_tramo = ruta.split("/")[-1]
    if ultimo_tramo == bd:
        return 2
    return 1 if bd in ruta else 0


def elegir_nombre_empresa(filas: list[tuple], nombre_bd: str) -> str | None:
    """De las filas (nombre, ruta1, ruta2...) elige el nombre cuya ruta/BD apunta a `nombre_bd`."""
    mejor_puntaje, mejor_nombre = 0, None
    for fila in filas:
        nombre, rutas = fila[0], fila[1:]
        puntaje = max((_puntaje_de_coincidencia(r, nombre_bd) for r in rutas), default=0)
        if puntaje > mejor_puntaje and str(nombre or "").strip():
            mejor_puntaje, mejor_nombre = puntaje, str(nombre).strip()
    return mejor_nombre


def _buscar_nombre_en_nomgenerales(conexion, nombre_bd: str) -> str | None:
    cursor = conexion.cursor()
    base = corchetes(BASE_GENERAL_NOMINAS)

    cursor.execute(f"SELECT name FROM {base}.sys.tables")
    tabla_real = next((f[0] for f in cursor.fetchall()
                       if f[0].lower() == TABLA_EMPRESAS_NOMINAS.lower()), None)
    if tabla_real is None:
        return None

    cursor.execute(f"SELECT COLUMN_NAME FROM {base}.INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = ?",
                   tabla_real)
    columnas = {f[0].lower(): f[0] for f in cursor.fetchall()}
    columna_nombre = next((columnas[c] for c in COLUMNAS_NOMBRE_EMPRESA if c in columnas), None)
    columnas_ruta = [columnas[c] for c in COLUMNAS_RUTA_EMPRESA if c in columnas]
    if not columna_nombre or not columnas_ruta:
        return None

    lista_columnas = ", ".join(corchetes(c) for c in [columna_nombre] + columnas_ruta)
    cursor.execute(f"SELECT {lista_columnas} FROM {base}.dbo.{corchetes(tabla_real)}")
    return elegir_nombre_empresa([tuple(f) for f in cursor.fetchall()], nombre_bd)


def obtener_nombre_empresa(conexion, base_de_datos: str) -> str:
    """Nombre legible de la empresa; si algo falla devuelve el nombre de la BD. Nunca lanza.

    El encabezado de un reporte no debe fallar por no poder leer un nombre.
    """
    try:
        return _buscar_nombre_en_nomgenerales(conexion, base_de_datos) or base_de_datos
    except Exception:
        return base_de_datos


# ──────────────────────────────────────────────
# NOMBRE DE LA EMPRESA CONTABLE (GeneralesSQL.ListaEmpresas)
# ──────────────────────────────────────────────
def obtener_nombre_empresa_contable(conexion, base_de_datos: str) -> str:
    """Razón social que CONTPAQi Contabilidad imprime; si algo falla, el nombre de la BD. Nunca lanza.

    La base contable no la guarda (Parametros.RazonSocial viene vacía): está en la lista de
    empresas de GeneralesSQL, ligada por AliasBDD.
    """
    try:
        cursor = conexion.cursor()
        cursor.execute("SELECT Nombre FROM GeneralesSQL.dbo.ListaEmpresas WHERE AliasBDD = ?", base_de_datos)
        fila = cursor.fetchone()
        return str(fila[0]).strip() if fila and str(fila[0] or "").strip() else base_de_datos
    except Exception:
        return base_de_datos


# ──────────────────────────────────────────────
# TABLAS Y COLUMNAS (insumo del mapeo de esquema)
# ──────────────────────────────────────────────
def leer_nombres_de_tablas(conexion) -> list[str]:
    cursor = conexion.cursor()
    cursor.execute("SELECT name FROM sys.tables")
    return [fila[0] for fila in cursor.fetchall()]


def leer_columnas_por_tabla(conexion, nombres_de_tablas: list[str]) -> dict[str, list[str]]:
    """{tabla: [columnas]} solo para las tablas pedidas (nombres que vienen de sys.tables)."""
    if not nombres_de_tablas:
        return {}
    marcadores = ",".join("?" * len(nombres_de_tablas))
    cursor = conexion.cursor()
    cursor.execute("SELECT TABLE_NAME, COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS "
                   f"WHERE TABLE_NAME IN ({marcadores}) ORDER BY TABLE_NAME, ORDINAL_POSITION",
                   *nombres_de_tablas)
    resultado: dict[str, list[str]] = {t: [] for t in nombres_de_tablas}
    for tabla, columna in cursor.fetchall():
        resultado.setdefault(tabla, []).append(columna)
    return resultado
