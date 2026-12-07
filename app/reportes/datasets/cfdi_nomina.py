"""Recibos de nómina timbrados (CFDI): qué se pagó de verdad en un mes.

El ISN grava lo PAGADO en el mes. La fecha que manda es la FechaPago del recibo timbrado
(tabla nom10043), que no siempre coincide con la del periodo. Solo cuentan los recibos
timbrados y vigentes; los de trabajadores dados de baja entran igual.

Un recibo se identifica por (periodo, empleado): con esa llave se toman sus movimientos.
"""

import datetime

import pandas as pd

from acceso_datos.ejecutar_consulta import construir_marcadores_in, ejecutar_consulta
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.catalogos_nomina import calcular_limites_del_mes

ESTADO_TIMBRADO_VIGENTE = 3
LLAVE_DEL_RECIBO = ["IdPeriodo", "IdEmpleado"]
COLUMNAS_RECIBOS = LLAVE_DEL_RECIBO + ["Estado", "FechaPago"]


def construir_consulta_recibos(esquema: EsquemaNominas, cantidad_periodos: int) -> str:
    """Recibos con fecha de pago en un rango, más todos los de ciertos periodos (los ids van como `?`)."""
    id_periodo = esquema.sql_columna("recibos", "id_periodo", "R")
    fecha = esquema.sql_columna("recibos", "fecha_pago", "R")
    condicion = f"({fecha} >= ? AND {fecha} < ?)"
    if cantidad_periodos:
        condicion += f" OR {id_periodo} IN ({construir_marcadores_in(cantidad_periodos)})"
    return (f"SELECT {id_periodo} AS IdPeriodo, "
            f"{esquema.sql_columna('recibos', 'id_empleado', 'R')} AS IdEmpleado, "
            f"{esquema.sql_columna('recibos', 'estado', 'R')} AS Estado, "
            f"{fecha} AS FechaPago "
            f"FROM {esquema.sql_tabla('recibos')} R WHERE {condicion}")


def consultar_recibos(conexion, esquema: EsquemaNominas, ejercicio: int, mes: int,
                      ids_periodo: list[int] | None = None) -> pd.DataFrame:
    """Recibos (COLUMNAS_RECIBOS) pagados en el mes y los de `ids_periodo`, en cualquier estado."""
    primer_dia, ultimo_dia = calcular_limites_del_mes(ejercicio, mes)
    ids_periodo = [int(i) for i in ids_periodo or []]
    sql = construir_consulta_recibos(esquema, len(ids_periodo))
    return ejecutar_consulta(conexion, sql, [primer_dia, ultimo_dia + datetime.timedelta(days=1)] + ids_periodo)


def _solo_vigentes(recibos: pd.DataFrame) -> pd.DataFrame:
    return recibos[pd.to_numeric(recibos["Estado"], errors="coerce") == ESTADO_TIMBRADO_VIGENTE]


def recibos_pagados_en_el_mes(recibos: pd.DataFrame, ejercicio: int, mes: int) -> pd.DataFrame:
    """Un renglón por (periodo, empleado) con recibo vigente pagado en el mes."""
    vigentes = _solo_vigentes(recibos)
    fechas = pd.to_datetime(vigentes["FechaPago"])
    del_mes = vigentes[(fechas.dt.year == ejercicio) & (fechas.dt.month == mes)]
    return del_mes[LLAVE_DEL_RECIBO + ["FechaPago"]].drop_duplicates(LLAVE_DEL_RECIBO).reset_index(drop=True)


def movimientos_de_los_recibos(movimientos: pd.DataFrame, pagados: pd.DataFrame) -> pd.DataFrame:
    """Los movimientos que amparan esos recibos y ninguno más."""
    if movimientos.empty or pagados.empty:
        return movimientos.iloc[0:0]
    return movimientos.merge(pagados[LLAVE_DEL_RECIBO], on=LLAVE_DEL_RECIBO, how="inner")


def describir_recibos_repetidos(recibos: pd.DataFrame, pagados: pd.DataFrame) -> list[str]:
    """Aviso si un mismo periodo y empleado tiene más de un recibo vigente (se suma una sola vez)."""
    vigentes = _solo_vigentes(recibos)
    repetidos = vigentes[vigentes.duplicated(LLAVE_DEL_RECIBO, keep=False)]
    afectados = repetidos.drop_duplicates(LLAVE_DEL_RECIBO).merge(pagados[LLAVE_DEL_RECIBO], on=LLAVE_DEL_RECIBO)
    if afectados.empty:
        return []
    return [f"{len(afectados)} recibo(s) del mes tienen más de un CFDI vigente para el mismo periodo y "
            "trabajador; la nómina se sumó una sola vez. Revísalo en CONTPAQi."]


def describir_percepciones_sin_timbrar(movimientos: pd.DataFrame, recibos: pd.DataFrame,
                                       ids_periodos_que_terminan_en_el_mes: list[int]) -> list[str]:
    """Aviso de la nómina calculada que no tiene CFDI vigente: por fecha de pago no se ve."""
    percepciones = movimientos[(movimientos["TipoConcepto"] == "P")
                               & movimientos["IdPeriodo"].isin(ids_periodos_que_terminan_en_el_mes)]
    por_recibo = percepciones.groupby(LLAVE_DEL_RECIBO)["Importe"].sum()
    timbrados = set(_solo_vigentes(recibos)[LLAVE_DEL_RECIBO].itertuples(index=False, name=None))
    faltan = [importe for llave, importe in por_recibo.items() if round(importe, 2) and llave not in timbrados]
    if not faltan:
        return []
    return [f"{len(faltan)} recibo(s) de periodos que terminan en el mes no están timbrados: "
            f"${sum(faltan):,.2f} de percepciones NO entran en la base por fecha de pago."]
