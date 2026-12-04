"""Conexión a SQL Server: drivers ODBC, cadena de conexión y búsqueda de servidores.

Esta capa no importa tkinter ni conoce reportes: solo sabe abrir conexiones.
"""

import re
import subprocess
from dataclasses import dataclass, field

import pyodbc

# ──────────────────────────────────────────────
# ODBC DRIVERS: Prioridad de conexión
# ──────────────────────────────────────────────
ODBC_DRIVERS_PRIORITY = [
    "ODBC Driver 17 for SQL Server",
    "ODBC Driver 18 for SQL Server",
    "ODBC Driver 13 for SQL Server",
    "SQL Server Native Client 11.0",
    "SQL Server Native Client 10.0",
    "SQL Server",
]

MODO_AUTH_SQL = "sql"
MODO_AUTH_WINDOWS = "windows"


@dataclass
class DatosConexion:
    """Todo lo necesario para abrir una conexión (sin base de datos: esa se pasa aparte).

    La contraseña se excluye del repr para que nunca aparezca por accidente en
    un log o en un traceback.
    """
    servidor: str
    driver: str
    usuario: str | None = None
    password: str | None = field(default=None, repr=False)
    modo_auth: str = MODO_AUTH_SQL  # "sql" o "windows"


def get_installed_sql_drivers():
    """Busca en el sistema Windows qué drivers de SQL Server están instalados."""
    return [d for d in pyodbc.drivers() if "sql server" in d.lower()]


def ordenar_drivers_por_prioridad(instalados: list[str]) -> list[str]:
    """Primero los de la lista de prioridad (en ese orden), luego cualquier otro instalado."""
    return ([d for d in ODBC_DRIVERS_PRIORITY if d in instalados]
            + [d for d in instalados if d not in ODBC_DRIVERS_PRIORITY])


def _escapar_valor_odbc(valor: str) -> str:
    """Encierra en llaves un valor con caracteres que romperían la cadena ODBC.

    Una contraseña con ';' (o '{', '}') cortaría la cadena de conexión y la
    autenticación fallaría con un error confuso.
    """
    if any(caracter in valor for caracter in ";{}") or valor != valor.strip():
        return "{" + valor.replace("}", "}}") + "}"
    return valor


def construir_cadena_conexion(datos: DatosConexion, base_de_datos: str | None = None) -> str:
    """Construye la cadena de conexión ODBC.

    Se decide por `modo_auth` y no por "hay usuario y contraseña": en el código
    original una contraseña en blanco (que es una de las default de ContpaqI)
    caía por error en autenticación de Windows.
    """
    if datos.modo_auth == MODO_AUTH_SQL:
        autenticacion = (f"UID={_escapar_valor_odbc(datos.usuario or '')};"
                         f"PWD={_escapar_valor_odbc(datos.password or '')};")
    else:
        autenticacion = "Trusted_Connection=yes;"

    cadena = f"DRIVER={{{datos.driver}}};SERVER={datos.servidor};{autenticacion}"
    if base_de_datos:
        cadena += f"DATABASE={base_de_datos};"
    return cadena


def abrir_conexion(datos: DatosConexion, base_de_datos: str | None = None, timeout: int = 30):
    """Abre y devuelve una conexión pyodbc. Quien la pide es responsable de cerrarla."""
    return pyodbc.connect(construir_cadena_conexion(datos, base_de_datos), timeout=timeout)


def probar_conexion(servidor: str, usuario: str | None = None, password: str | None = None,
                    modo_auth: str = MODO_AUTH_SQL, timeout: int = 8):
    """Prueba conectar al SQL Server iterando por todos los drivers disponibles.

    Devuelve (ok, driver_que_funcionó, mensaje_de_error).
    """
    instalados = get_installed_sql_drivers()
    if not instalados:
        return False, None, "No hay ningún driver ODBC de SQL Server instalado."

    ultimo_error = ""
    for driver in ordenar_drivers_por_prioridad(instalados):
        datos = DatosConexion(servidor, driver, usuario, password, modo_auth)
        try:
            abrir_conexion(datos, timeout=timeout).close()
            return True, driver, None
        except Exception as error:
            ultimo_error = str(error)
    return False, None, ultimo_error


# ──────────────────────────────────────────────
# DETECCION AUTOMATICA DE SERVIDORES EN LA RED
# ──────────────────────────────────────────────
def _net_use_hosts():
    """Busca recursos compartidos en red que puedan ser el servidor."""
    hosts = set()
    try:
        r = subprocess.run(["net", "use"], capture_output=True, text=True, timeout=6,
                           encoding="cp850", errors="replace")
        for m in re.finditer(r"\\\\([^\\]+)\\", r.stdout):
            if m.group(1).strip():
                hosts.add(m.group(1).strip())
    except Exception:
        pass
    return hosts


def detect_sql_servers():
    """Compila una lista de posibles servidores SQL (Prioridad a \\COMPAC)."""
    found = set()
    for host in _net_use_hosts():
        found.update([f"{host}\\COMPAC", host, f"{host}\\SQLEXPRESS", f"{host}\\MSSQLSERVER"])
    for d in ["(local)\\COMPAC", "(local)", "localhost\\COMPAC", "localhost", r".\COMPAC", r".\SQLEXPRESS"]:
        found.add(d)

    def key(s):
        sl = s.lower()
        if "compac" in sl and not sl.startswith("(") and not sl.startswith(".") and not sl.startswith("local"):
            return (0, sl)
        if not sl.startswith("(") and not sl.startswith(".") and not sl.startswith("local"):
            return (1, sl)
        return (2, sl)

    return sorted(found, key=key)


# Nombres descriptivos (los de arriba se conservan como los usaba el monolito).
detectar_servidores_sql = detect_sql_servers
