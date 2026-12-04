"""Datos bancarios de los empleados (banco, cuenta, CLABE) para la dispersión.

Banco, cuenta y CLABE son opcionales en el esquema porque cada versión de ContpaqI
los nombra distinto (o no los trae). Para dispersar se exige al menos CLABE o cuenta;
si no hay ninguna de las dos columnas se lanza EsquemaIncompletoError con la pista del
diagnóstico, en vez de generar un archivo vacío que parezca "nadie tiene datos".

El nombre del banco se resuelve en PANDAS y no con un JOIN: si la columna guarda el
nombre como texto, un JOIN contra un id numérico haría que SQL Server intentara
convertir texto a número y fallara en toda la consulta.
"""

import pandas as pd

from acceso_datos.ejecutar_consulta import ejecutar_consulta
from mapeo_esquema.mapeo_columnas import MENSAJE_DIAGNOSTICO, EsquemaIncompletoError, EsquemaNominas

COLUMNAS_DATOS_BANCARIOS = ["IdEmpleado", "Banco", "Cuenta", "CLABE"]


def _sql_texto_o_vacio(esquema: EsquemaNominas, columna_logica: str, longitud: int = 40) -> str:
    columna = esquema.sql_columna_opcional("empleados", columna_logica, "E")
    return f"ISNULL(LTRIM(RTRIM(CAST({columna} AS varchar({longitud})))), '')" if columna else "''"


def construir_consulta_datos_bancarios(esquema: EsquemaNominas) -> str:
    """SQL sin parámetros (no filtra: el filtro de departamento se aplica al unir con los empleados)."""
    if esquema.columna_opcional("empleados", "clabe") is None and esquema.columna_opcional("empleados", "cuenta") is None:
        raise EsquemaIncompletoError(
            "No se encontró ninguna columna de CLABE ni de cuenta bancaria en la tabla de empleados "
            "(se buscó clabeinterbancaria, clabe, cuentapagoelectronico, numerocuenta). " + MENSAJE_DIAGNOSTICO)
    return f"""
    SELECT
        {esquema.sql_columna('empleados', 'id', 'E')} AS IdEmpleado,
        {_sql_texto_o_vacio(esquema, 'banco')}  AS Banco,
        {_sql_texto_o_vacio(esquema, 'cuenta')} AS Cuenta,
        {_sql_texto_o_vacio(esquema, 'clabe')}  AS CLABE
    FROM {esquema.sql_tabla('empleados')} E
    """


def construir_consulta_catalogo_bancos(esquema: EsquemaNominas) -> str | None:
    """SQL del catálogo de bancos; None si la BD no trae esa tabla o le faltan columnas."""
    if esquema.tabla_opcional("bancos") is None:
        return None
    columna_id = esquema.sql_columna_opcional("bancos", "id", "B")
    columna_nombre = esquema.sql_columna_opcional("bancos", "nombre", "B")
    if not columna_id or not columna_nombre:
        return None
    return (f"SELECT CAST({columna_id} AS varchar(20)) AS IdBanco, "
            f"CAST({columna_nombre} AS varchar(100)) AS NombreBanco "
            f"FROM {esquema.sql_tabla('bancos')} B")


def _como_texto_de_id(valor) -> str:
    """'12', 12, 12.0 -> '12' (para que el id del empleado y el del catálogo se puedan comparar)."""
    texto = str(valor).strip()
    return texto[:-2] if texto.endswith(".0") else texto


def resolver_nombre_de_banco(valor_en_empleado, catalogo_de_bancos: dict[str, str]) -> str:
    """Si el valor es un id del catálogo devuelve el nombre; si no, devuelve el valor tal cual."""
    texto = _como_texto_de_id(valor_en_empleado) if valor_en_empleado is not None else ""
    return catalogo_de_bancos.get(texto, texto)


def aplicar_nombres_de_banco(df_datos: pd.DataFrame, catalogo_de_bancos: dict[str, str]) -> pd.DataFrame:
    resultado = df_datos.copy()
    resultado["Banco"] = [resolver_nombre_de_banco(b, catalogo_de_bancos) for b in resultado["Banco"]]
    return resultado


def consultar_catalogo_de_bancos(conexion, esquema: EsquemaNominas) -> dict[str, str]:
    """{id: nombre}; vacío si no hay catálogo (entonces la hoja mostrará el id o el nombre guardado)."""
    sql = construir_consulta_catalogo_bancos(esquema)
    if sql is None:
        return {}
    catalogo = ejecutar_consulta(conexion, sql)
    return {_como_texto_de_id(i): str(n).strip() for i, n in zip(catalogo["IdBanco"], catalogo["NombreBanco"])}


def consultar_datos_bancarios(conexion, esquema: EsquemaNominas) -> pd.DataFrame:
    """Columnas COLUMNAS_DATOS_BANCARIOS, con el banco ya resuelto a nombre cuando se puede."""
    datos = ejecutar_consulta(conexion, construir_consulta_datos_bancarios(esquema))
    return aplicar_nombres_de_banco(datos, consultar_catalogo_de_bancos(conexion, esquema))
