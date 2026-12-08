"""Dataset de movimientos (percepciones, deducciones y obligaciones) de uno o varios periodos.

ContpaqI guarda los movimientos de periodos YA AFECTADOS en la tabla histórica y
los del periodo ABIERTO en la actual. Se consultan las dos (si existen) y se
combinan; un mismo periodo no debería estar en ambas.
"""

import pandas as pd

from acceso_datos.ejecutar_consulta import construir_marcadores_in, ejecutar_consulta
from mapeo_esquema.mapeo_columnas import EsquemaIncompletoError, EsquemaNominas

COLUMNAS_MOVIMIENTOS = ["IdPeriodo", "IdEmpleado", "IdConcepto", "NumeroConcepto",
                        "TipoConcepto", "DescripcionConcepto", "Valor", "Importe"]
# La consulta trae además estas dos del catálogo de conceptos; quien arma datos a mano puede omitirlas.
#   EnEspecie: el concepto no suma (desglose o informativo).  Formula: de ella se deduce qué total desglosa.
COLUMNAS_DE_DESGLOSE = ["EnEspecie", "Formula"]


def construir_consulta_movimientos(esquema: EsquemaNominas, tabla_logica: str,
                                   cantidad_periodos: int) -> str:
    """SQL de una de las dos tablas de movimientos (los ids de periodo van como `?`)."""
    valor = esquema.sql_columna_opcional(tabla_logica, "valor", "M") or "NULL"
    en_especie = esquema.sql_columna_opcional("conceptos", "en_especie", "C") or "0"
    formula = esquema.sql_columna_opcional("conceptos", "formula", "C") or "NULL"
    return f"""
    SELECT
        {esquema.sql_columna(tabla_logica, 'id_periodo', 'M')}  AS IdPeriodo,
        {esquema.sql_columna(tabla_logica, 'id_empleado', 'M')} AS IdEmpleado,
        {esquema.sql_columna(tabla_logica, 'id_concepto', 'M')} AS IdConcepto,
        {esquema.sql_columna('conceptos', 'numero', 'C')}       AS NumeroConcepto,
        {esquema.sql_columna('conceptos', 'tipo', 'C')}         AS TipoConcepto,
        {esquema.sql_columna('conceptos', 'descripcion', 'C')}  AS DescripcionConcepto,
        {valor}                                                 AS Valor,
        {esquema.sql_columna(tabla_logica, 'importe', 'M')}     AS Importe,
        {en_especie}                                            AS EnEspecie,
        {formula}                                               AS Formula
    FROM {esquema.sql_tabla(tabla_logica)} M
    INNER JOIN {esquema.sql_tabla('conceptos')} C
        ON {esquema.sql_columna(tabla_logica, 'id_concepto', 'M')} = {esquema.sql_columna('conceptos', 'id', 'C')}
    WHERE {esquema.sql_columna(tabla_logica, 'id_periodo', 'M')} IN ({construir_marcadores_in(cantidad_periodos)})
    """


def combinar_historicos_y_actuales(historicos: pd.DataFrame | None,
                                   actuales: pd.DataFrame | None) -> tuple[pd.DataFrame, list[str]]:
    """UNION ALL de ambas tablas; si un periodo aparece en las dos, gana la actual + advertencia."""
    advertencias = []
    historicos = historicos if historicos is not None else pd.DataFrame(columns=COLUMNAS_MOVIMIENTOS)
    actuales = actuales if actuales is not None else pd.DataFrame(columns=COLUMNAS_MOVIMIENTOS)

    periodos_en_ambas = set(historicos["IdPeriodo"]) & set(actuales["IdPeriodo"])
    if periodos_en_ambas:
        historicos = historicos[~historicos["IdPeriodo"].isin(periodos_en_ambas)]
        advertencias.append(
            "Los periodos con id " + ", ".join(str(int(p)) for p in sorted(periodos_en_ambas))
            + " aparecen en la tabla de movimientos históricos y en la actual; "
              "se usaron solo los de la actual para no duplicar importes.")

    # Se descartan los vacíos antes de concatenar: pandas avisa (y cambiará de comportamiento)
    # cuando se concatenan DataFrames sin filas.
    con_datos = [tabla for tabla in (historicos, actuales) if not tabla.empty]
    combinados = (pd.concat(con_datos, ignore_index=True) if con_datos
                  else pd.DataFrame(columns=COLUMNAS_MOVIMIENTOS))
    return combinados, advertencias


def normalizar_movimientos(movimientos: pd.DataFrame) -> pd.DataFrame:
    """Importe/Valor numéricos, tipo de concepto en mayúscula sin espacios, sin importes nulos."""
    movimientos = movimientos.copy()
    movimientos["Importe"] = pd.to_numeric(movimientos["Importe"], errors="coerce")
    movimientos["Valor"] = pd.to_numeric(movimientos["Valor"], errors="coerce")
    movimientos["TipoConcepto"] = movimientos["TipoConcepto"].astype(str).str.strip().str.upper()
    if "EnEspecie" in movimientos.columns:
        movimientos["EnEspecie"] = pd.to_numeric(movimientos["EnEspecie"], errors="coerce").fillna(0).astype(bool)
    if "Formula" in movimientos.columns:
        movimientos["Formula"] = movimientos["Formula"].fillna("").astype(str)
    return movimientos.dropna(subset=["Importe"]).reset_index(drop=True)


def _consultar_tabla_si_existe(conexion, esquema: EsquemaNominas, tabla_logica: str,
                               ids_periodo: list[int]) -> pd.DataFrame | None:
    if esquema.tabla_opcional(tabla_logica) is None:
        return None
    sql = construir_consulta_movimientos(esquema, tabla_logica, len(ids_periodo))
    return ejecutar_consulta(conexion, sql, ids_periodo)


def consultar_movimientos(conexion, esquema: EsquemaNominas,
                          ids_periodo: list[int]) -> tuple[pd.DataFrame, list[str]]:
    """Movimientos de los periodos pedidos -> (DataFrame COLUMNAS_MOVIMIENTOS, advertencias)."""
    ids_periodo = [int(i) for i in ids_periodo]
    if not ids_periodo:
        return pd.DataFrame(columns=COLUMNAS_MOVIMIENTOS), []
    historicos = _consultar_tabla_si_existe(conexion, esquema, "movimientos_historicos", ids_periodo)
    actuales = _consultar_tabla_si_existe(conexion, esquema, "movimientos_actuales", ids_periodo)
    if historicos is None and actuales is None:
        raise EsquemaIncompletoError(
            "No se encontró ninguna tabla de movimientos (ni histórica ni actual). "
            "Corre `python app\\herramientas\\diagnostico_esquema.py` para ver cómo se llaman.")
    combinados, advertencias = combinar_historicos_y_actuales(historicos, actuales)
    return normalizar_movimientos(combinados), advertencias
