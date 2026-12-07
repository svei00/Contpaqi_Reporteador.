"""Diagnóstico del esquema de ContpaqI Nóminas.

Uso:
    python app\\herramientas\\diagnostico_esquema.py --servidor SERVER\\COMPAC --usuario sa --bd ctECA [--salida esquema.txt]

Escribe un .txt con: las tablas nom* y su número de filas, las columnas (nombre, tipo) de
las tablas que usan los reportes, el catálogo de conceptos, los tipos de periodo y los
últimos 10 periodos. NUNCA escribe datos de empleados (ni nombres, ni RFC, ni NSS, ni
sueldos): el archivo se puede compartir sin riesgo.

La contraseña se pide con getpass (o se toma de keyring si ya se guardó desde la app).
"""

import argparse
import getpass
import os
import sys

# Se corre como archivo suelto desde la raíz del proyecto: hay que poner app/ en la ruta de búsqueda
# para que `from acceso_datos...` funcione igual que dentro de la aplicación.
if __package__ in (None, ""):
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from acceso_datos.conexion import DatosConexion, abrir_conexion, get_installed_sql_drivers, ordenar_drivers_por_prioridad
from mapeo_esquema.mapeo_columnas import CANDIDATOS_TABLAS, EsquemaNominas

SERVICIO_KEYRING = "contpaqi_reporteador"


def _password_desde_keyring(servidor: str, usuario: str) -> str | None:
    """Misma convención que config/credenciales.py: servicio fijo y usuario 'servidor|usuario'."""
    try:
        import keyring
        return keyring.get_password(SERVICIO_KEYRING, f"{servidor}|{usuario}")
    except Exception:
        return None


def _seccion(titulo: str) -> list[str]:
    return ["", "=" * 70, titulo, "=" * 70]


def listar_tablas_nom_con_filas(conexion) -> list[str]:
    cursor = conexion.cursor()
    cursor.execute("SELECT t.name, SUM(p.rows) FROM sys.tables t "
                   "JOIN sys.partitions p ON p.object_id = t.object_id AND p.index_id IN (0, 1) "
                   "WHERE t.name LIKE 'nom%' GROUP BY t.name ORDER BY t.name")
    return _seccion("Tablas nom* (nombre / filas)") + [f"{n}\t{f}" for n, f in cursor.fetchall()]


def describir_columnas_de_tablas_clave(conexion, esquema: EsquemaNominas) -> list[str]:
    lineas = _seccion("Columnas de las tablas que usan los reportes")
    cursor = conexion.cursor()
    for tabla_logica in CANDIDATOS_TABLAS:
        tabla_real = esquema.tabla_opcional(tabla_logica)
        if tabla_real is None:
            lineas.append(f"\n[{tabla_logica}] NO ENCONTRADA (candidatas: {', '.join(CANDIDATOS_TABLAS[tabla_logica])})")
            continue
        lineas.append(f"\n[{tabla_logica}] = {tabla_real}")
        cursor.execute("SELECT COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS "
                       "WHERE TABLE_NAME = ? ORDER BY ORDINAL_POSITION", tabla_real)
        lineas += [f"  {columna}\t{tipo}" for columna, tipo in cursor.fetchall()]
    return lineas


def _consultar_si_se_puede(conexion, sql: str) -> list[tuple]:
    cursor = conexion.cursor()
    cursor.execute(sql)
    return [tuple(f) for f in cursor.fetchall()]


def describir_conceptos(conexion, esquema: EsquemaNominas) -> list[str]:
    lineas = _seccion("Catálogo de conceptos (número, tipo, descripción)")
    if esquema.tabla_opcional("conceptos") is None:
        return lineas + ["(sin tabla de conceptos)"]
    sql = (f"SELECT {esquema.sql_columna('conceptos', 'numero', 'C')}, {esquema.sql_columna('conceptos', 'tipo', 'C')}, "
           f"{esquema.sql_columna('conceptos', 'descripcion', 'C')} FROM {esquema.sql_tabla('conceptos')} C "
           f"ORDER BY {esquema.sql_columna('conceptos', 'numero', 'C')}")
    return lineas + [f"{n}\t{t}\t{d}" for n, t, d in _consultar_si_se_puede(conexion, sql)]


def describir_tipos_de_periodo(conexion, esquema: EsquemaNominas) -> list[str]:
    lineas = _seccion("Tipos de periodo")
    if esquema.tabla_opcional("tipos_periodo") is None:
        return lineas + ["(sin tabla de tipos de periodo)"]
    nombre = esquema.sql_columna_opcional("tipos_periodo", "nombre", "T") or "NULL"
    sql = (f"SELECT {esquema.sql_columna('tipos_periodo', 'id', 'T')}, {nombre} "
           f"FROM {esquema.sql_tabla('tipos_periodo')} T")
    return lineas + [f"{i}\t{n}" for i, n in _consultar_si_se_puede(conexion, sql)]


def describir_ultimos_periodos(conexion, esquema: EsquemaNominas) -> list[str]:
    lineas = _seccion("Últimos 10 periodos (id, tipo, número, ejercicio, mes, inicio, fin, afectado)")
    if esquema.tabla_opcional("periodos") is None:
        return lineas + ["(sin tabla de periodos)"]
    campos = [esquema.sql_columna_opcional("periodos", logica, "P") or "NULL"
              for logica in ("id", "id_tipo_periodo", "numero", "ejercicio", "mes",
                             "fecha_inicio", "fecha_fin", "afectado")]
    orden = esquema.sql_columna_opcional("periodos", "fecha_inicio", "P") or campos[0]
    sql = f"SELECT TOP 10 {', '.join(campos)} FROM {esquema.sql_tabla('periodos')} P ORDER BY {orden} DESC"
    return lineas + ["\t".join(str(v) for v in fila) for fila in _consultar_si_se_puede(conexion, sql)]


def describir_catalogo_de_bancos(conexion, esquema: EsquemaNominas) -> list[str]:
    """Volcado del catálogo de bancos (si existe) para saber cómo se llaman sus columnas.

    La dispersión bancaria resuelve el nombre del banco con esta tabla cuando el empleado guarda
    el banco como número. Un catálogo de bancos (nombre y clave) no es información personal.
    """
    lineas = _seccion("Catálogo de bancos (para la dispersión bancaria)")
    if esquema.tabla_opcional("bancos") is None:
        return lineas + ["(sin tabla de bancos: la dispersión mostrará el valor guardado en el empleado)"]
    cursor = conexion.cursor()
    cursor.execute(f"SELECT TOP 60 * FROM {esquema.sql_tabla('bancos')}")
    lineas.append("	".join(columna[0] for columna in cursor.description))
    return lineas + ["	".join(str(valor) for valor in fila) for fila in cursor.fetchall()]


def construir_reporte_de_diagnostico(conexion) -> str:
    esquema = EsquemaNominas.descubrir(conexion)
    lineas = ["Diagnóstico de esquema de ContpaqI Nóminas (sin datos personales)"]
    for seccion in (listar_tablas_nom_con_filas(conexion),
                    describir_columnas_de_tablas_clave(conexion, esquema),
                    describir_conceptos(conexion, esquema),
                    describir_tipos_de_periodo(conexion, esquema),
                    describir_ultimos_periodos(conexion, esquema),
                    describir_catalogo_de_bancos(conexion, esquema)):
        lineas += seccion
    return "\n".join(lineas) + "\n"


def _abrir_conexion_probando_drivers(servidor: str, usuario: str, password: str, base_de_datos: str):
    ultimo_error = None
    for driver in ordenar_drivers_por_prioridad(get_installed_sql_drivers()):
        try:
            return abrir_conexion(DatosConexion(servidor, driver, usuario, password), base_de_datos, timeout=15)
        except Exception as error:
            ultimo_error = error
    raise SystemExit(f"No se pudo conectar: {ultimo_error or 'no hay drivers ODBC de SQL Server'}")


def main(argumentos: list[str] | None = None):
    parser = argparse.ArgumentParser(description="Vuelca el esquema de Nóminas a un .txt (sin datos personales).")
    parser.add_argument("--servidor", required=True)
    parser.add_argument("--usuario", required=True)
    parser.add_argument("--bd", required=True, help="Base de datos de la empresa (p. ej. ctECA)")
    parser.add_argument("--salida", default="esquema.txt")
    opciones = parser.parse_args(argumentos)

    password = _password_desde_keyring(opciones.servidor, opciones.usuario)
    if password is None:
        password = getpass.getpass(f"Contraseña de {opciones.usuario}@{opciones.servidor}: ")

    conexion = _abrir_conexion_probando_drivers(opciones.servidor, opciones.usuario, password, opciones.bd)
    try:
        texto = construir_reporte_de_diagnostico(conexion)
    finally:
        conexion.close()
    with open(opciones.salida, "w", encoding="utf-8") as archivo:
        archivo.write(texto)
    print(f"Listo: {opciones.salida}")


if __name__ == "__main__":
    main()
