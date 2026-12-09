"""Catálogos de nómina que alimentan los combos de la GUI y los reportes.

Funciones públicas (las que la GUI llama) reciben (datos_conexion, base_de_datos),
abren su propia conexión y la cierran. Las funciones `consultar_*` y `leer_*`
reciben una conexión ya abierta y un EsquemaNominas, para reutilizarlas dentro
de un generador sin abrir muchas conexiones.
"""

import datetime
from contextlib import contextmanager

import pandas as pd

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.ejecutar_consulta import construir_marcadores_in, ejecutar_consulta
from exportacion.formato_fechas import NOMBRES_MESES, formatear_fecha_numerica
from mapeo_esquema.mapeo_columnas import EsquemaNominas

__all__ = ["NOMBRES_MESES"]


@contextmanager
def _conexion_con_esquema(datos: DatosConexion, base_de_datos: str):
    conexion = abrir_conexion(datos, base_de_datos)
    try:
        yield conexion, EsquemaNominas.descubrir(conexion)
    finally:
        conexion.close()


# ──────────────────────────────────────────────
# DEPARTAMENTOS
# ──────────────────────────────────────────────
def listar_departamentos(datos: DatosConexion, base_de_datos: str) -> pd.DataFrame:
    """DataFrame con columnas ['Id', 'Descripcion'], ordenado por descripción."""
    with _conexion_con_esquema(datos, base_de_datos) as (conexion, esquema):
        return consultar_departamentos(conexion, esquema)


def consultar_departamentos(conexion, esquema: EsquemaNominas) -> pd.DataFrame:
    if esquema.tabla_opcional("departamentos") is None:
        return pd.DataFrame(columns=["Id", "Descripcion"])
    sql = (f"SELECT {esquema.sql_columna('departamentos', 'id', 'D')} AS Id, "
           f"{esquema.sql_columna('departamentos', 'descripcion', 'D')} AS Descripcion "
           f"FROM {esquema.sql_tabla('departamentos')} D "
           f"ORDER BY {esquema.sql_columna('departamentos', 'descripcion', 'D')}")
    return ejecutar_consulta(conexion, sql)


# ──────────────────────────────────────────────
# TIPOS DE PERIODO, EJERCICIOS Y PERIODOS
# ──────────────────────────────────────────────
def listar_tipos_periodo(datos: DatosConexion, base_de_datos: str) -> pd.DataFrame:
    """DataFrame ['Id', 'Nombre', 'Periodos'] (Semanal, Quincenal...). Si no hay nombre: 'Tipo <id>'.

    'Periodos' es cuántos periodos tiene dados de alta cada tipo (para proponer el de uso diario).
    """
    with _conexion_con_esquema(datos, base_de_datos) as (conexion, esquema):
        tipos = consultar_tipos_periodo(conexion, esquema)
        columna = esquema.sql_columna("periodos", "id_tipo_periodo", "P")
        conteo = ejecutar_consulta(conexion, f"SELECT {columna} AS Id, COUNT(*) AS Periodos "
                                             f"FROM {esquema.sql_tabla('periodos')} P GROUP BY {columna}")
    cuantos = dict(zip(conteo["Id"], conteo["Periodos"]))
    tipos["Periodos"] = [int(cuantos.get(i, 0)) for i in tipos["Id"]]
    return tipos


def posicion_del_tipo_por_omision(tipos: pd.DataFrame) -> int:
    """El tipo con más periodos: el semanal o quincenal de siempre.

    No sirve el primero de la lista: suele ser "Periodo Extraordinario", que puede estar vacío y
    dejaría a los reportes sin ejercicio que elegir.
    """
    if "Periodos" not in tipos.columns or tipos.empty:
        return 0
    return max(range(len(tipos)), key=lambda posicion: tipos["Periodos"].iloc[posicion])


def consultar_tipos_periodo(conexion, esquema: EsquemaNominas) -> pd.DataFrame:
    if esquema.tabla_opcional("tipos_periodo") is None:
        return pd.DataFrame(columns=["Id", "Nombre"])
    columna_id = esquema.sql_columna("tipos_periodo", "id", "T")
    columna_nombre = esquema.sql_columna_opcional("tipos_periodo", "nombre", "T")
    nombre_sql = columna_nombre if columna_nombre else "NULL"
    sql = (f"SELECT {columna_id} AS Id, {nombre_sql} AS Nombre "
           f"FROM {esquema.sql_tabla('tipos_periodo')} T ORDER BY {columna_id}")
    tipos = ejecutar_consulta(conexion, sql)
    tipos["Nombre"] = [n if isinstance(n, str) and n.strip() else f"Tipo {i}"
                       for i, n in zip(tipos["Id"], tipos["Nombre"])]
    return tipos


def listar_ejercicios(datos: DatosConexion, base_de_datos: str,
                      id_tipo_periodo: int | None = None) -> list[int]:
    """Años (ejercicios) con periodos, del más reciente al más antiguo."""
    with _conexion_con_esquema(datos, base_de_datos) as (conexion, esquema):
        columna_ejercicio = esquema.sql_columna("periodos", "ejercicio", "P")
        sql = f"SELECT DISTINCT {columna_ejercicio} AS Ejercicio FROM {esquema.sql_tabla('periodos')} P"
        parametros = []
        if id_tipo_periodo is not None:
            sql += f" WHERE {esquema.sql_columna('periodos', 'id_tipo_periodo', 'P')} = ?"
            parametros.append(id_tipo_periodo)
        sql += f" ORDER BY {columna_ejercicio} DESC"
        return [int(e) for e in ejecutar_consulta(conexion, sql, parametros)["Ejercicio"].dropna()]


def _columnas_select_de_periodos(esquema: EsquemaNominas) -> str:
    """SELECT común de periodos con alias fijos; 'mes' es opcional (NULL si no existe)."""
    columna_mes = esquema.sql_columna_opcional("periodos", "mes", "P") or "NULL"
    return (f"{esquema.sql_columna('periodos', 'id', 'P')} AS IdPeriodo, "
            f"{esquema.sql_columna('periodos', 'id_tipo_periodo', 'P')} AS IdTipoPeriodo, "
            f"{esquema.sql_columna('periodos', 'numero', 'P')} AS Numero, "
            f"{esquema.sql_columna('periodos', 'ejercicio', 'P')} AS Ejercicio, "
            f"{columna_mes} AS Mes, "
            f"{esquema.sql_columna('periodos', 'fecha_inicio', 'P')} AS FechaInicio, "
            f"{esquema.sql_columna('periodos', 'fecha_fin', 'P')} AS FechaFin")


def normalizar_periodos(periodos: pd.DataFrame) -> pd.DataFrame:
    """Fechas como datetime, y la etiqueta '48 · 28/11/2026 – 04/12/2026' para el combo."""
    periodos = periodos.copy()
    periodos["FechaInicio"] = pd.to_datetime(periodos["FechaInicio"])
    periodos["FechaFin"] = pd.to_datetime(periodos["FechaFin"])
    periodos["Etiqueta"] = [
        f"{numero} · {formatear_fecha_numerica(inicio)} – {formatear_fecha_numerica(fin)}"
        for numero, inicio, fin in zip(periodos["Numero"], periodos["FechaInicio"], periodos["FechaFin"])]
    return periodos


def listar_periodos(datos: DatosConexion, base_de_datos: str, id_tipo_periodo: int,
                    ejercicio: int) -> pd.DataFrame:
    """Periodos del tipo y año, por número. Columnas: IdPeriodo, IdTipoPeriodo, Numero,
    Ejercicio, Mes, FechaInicio, FechaFin, Etiqueta y ConMovimientos (ya tiene nómina calculada)."""
    with _conexion_con_esquema(datos, base_de_datos) as (conexion, esquema):
        periodos = consultar_periodos(conexion, esquema, id_tipo_periodo, ejercicio)
        calculados = _consultar_periodos_con_movimientos(conexion, esquema)
    periodos["ConMovimientos"] = periodos["IdPeriodo"].isin(calculados)
    return periodos


def _consultar_periodos_con_movimientos(conexion, esquema: EsquemaNominas) -> set:
    """Ids de periodo con algún importe, en la tabla histórica o en la del periodo abierto."""
    calculados = set()
    for tabla in ("movimientos_historicos", "movimientos_actuales"):
        if esquema.tabla_opcional(tabla) is None:
            continue
        sql = (f"SELECT DISTINCT {esquema.sql_columna(tabla, 'id_periodo', 'M')} AS IdPeriodo "
               f"FROM {esquema.sql_tabla(tabla)} M WHERE {esquema.sql_columna(tabla, 'importe', 'M')} <> 0")
        calculados.update(ejecutar_consulta(conexion, sql)["IdPeriodo"])
    return calculados


def consultar_periodos(conexion, esquema: EsquemaNominas, id_tipo_periodo: int, ejercicio: int) -> pd.DataFrame:
    """Lo mismo que listar_periodos pero con una conexión ya abierta (la usan los generadores)."""
    sql = (f"SELECT {_columnas_select_de_periodos(esquema)} FROM {esquema.sql_tabla('periodos')} P "
           f"WHERE {esquema.sql_columna('periodos', 'id_tipo_periodo', 'P')} = ? "
           f"AND {esquema.sql_columna('periodos', 'ejercicio', 'P')} = ? "
           f"ORDER BY {esquema.sql_columna('periodos', 'numero', 'P')}")
    return normalizar_periodos(ejecutar_consulta(conexion, sql, [id_tipo_periodo, ejercicio]))


def periodo_sugerido(periodos: pd.DataFrame, hoy: datetime.date | None = None) -> int | None:
    """IdPeriodo del último periodo cuya fecha de inicio ya llegó (<= hoy) y que ya tiene nómina.

    El periodo en curso suele estar sin calcular: proponerlo deja los reportes vacíos. Si ninguno
    tiene movimientos (o no se sabe), el último que ya inició. Si todos son futuros, el primero;
    si no hay periodos, None.
    """
    if periodos.empty:
        return None
    hoy_ts = pd.Timestamp(hoy or datetime.date.today())
    ya_iniciados = periodos[pd.to_datetime(periodos["FechaInicio"]) <= hoy_ts]
    if ya_iniciados.empty:
        return int(periodos.iloc[0]["IdPeriodo"])
    if "ConMovimientos" in ya_iniciados.columns and ya_iniciados["ConMovimientos"].any():
        ya_iniciados = ya_iniciados[ya_iniciados["ConMovimientos"]]
    ultimo = ya_iniciados.sort_values("FechaInicio").iloc[-1]
    return int(ultimo["IdPeriodo"])


def leer_periodo_por_id(conexion, esquema: EsquemaNominas, id_periodo: int) -> dict:
    """Datos de un periodo + nombre de su tipo: IdPeriodo, IdTipoPeriodo, NombreTipoPeriodo,
    Numero, Ejercicio, Mes, FechaInicio, FechaFin (fechas como pd.Timestamp)."""
    sql = (f"SELECT {_columnas_select_de_periodos(esquema)} FROM {esquema.sql_tabla('periodos')} P "
           f"WHERE {esquema.sql_columna('periodos', 'id', 'P')} = ?")
    periodos = ejecutar_consulta(conexion, sql, [id_periodo])
    if periodos.empty:
        raise ValueError(f"No existe el periodo con id {id_periodo}.")
    periodo = normalizar_periodos(periodos).iloc[0].to_dict()
    tipos = consultar_tipos_periodo(conexion, esquema)
    nombres = dict(zip(tipos["Id"], tipos["Nombre"]))
    periodo["NombreTipoPeriodo"] = nombres.get(periodo["IdTipoPeriodo"], f"Tipo {periodo['IdTipoPeriodo']}")
    return periodo


def consultar_periodos_por_ids(conexion, esquema: EsquemaNominas, ids_periodo: list[int]) -> pd.DataFrame:
    """Los periodos pedidos, con NombreTipoPeriodo. Lista vacía -> tabla vacía."""
    columna_id = esquema.sql_columna("periodos", "id", "P")
    condicion = f"{columna_id} IN ({construir_marcadores_in(len(ids_periodo))})" if ids_periodo else "1 = 0"
    sql = (f"SELECT {_columnas_select_de_periodos(esquema)} FROM {esquema.sql_tabla('periodos')} P "
           f"WHERE {condicion} ORDER BY {esquema.sql_columna('periodos', 'fecha_inicio', 'P')}")
    periodos = normalizar_periodos(ejecutar_consulta(conexion, sql, [int(i) for i in ids_periodo]))
    return _agregar_nombre_del_tipo(conexion, esquema, periodos)


def _agregar_nombre_del_tipo(conexion, esquema: EsquemaNominas, periodos: pd.DataFrame) -> pd.DataFrame:
    tipos = consultar_tipos_periodo(conexion, esquema)
    nombres = dict(zip(tipos["Id"], tipos["Nombre"]))
    periodos["NombreTipoPeriodo"] = [nombres.get(i, f"Tipo {i}") for i in periodos["IdTipoPeriodo"]]
    return periodos


# ──────────────────────────────────────────────
# PERIODOS QUE TOCAN UN MES (para el ISN mensual)
# ──────────────────────────────────────────────
def calcular_limites_del_mes(ejercicio: int, mes: int) -> tuple[datetime.date, datetime.date]:
    primer_dia = datetime.date(ejercicio, mes, 1)
    primer_dia_mes_siguiente = (datetime.date(ejercicio + 1, 1, 1) if mes == 12
                                else datetime.date(ejercicio, mes + 1, 1))
    return primer_dia, primer_dia_mes_siguiente - datetime.timedelta(days=1)


def consultar_periodos_que_tocan_el_mes(conexion, esquema: EsquemaNominas, ejercicio: int, mes: int,
                                        ids_tipos_periodo: list[int] | None = None) -> pd.DataFrame:
    """Periodos con algún día dentro del mes, o asignados al mes por ContpaqI.

    Se traen ambos casos porque los tres criterios del ISN necesitan verlos:
    el que cruza de mes (fecha) y el que ContpaqI asignó a ese mes (columna mes).
    Incluye NombreTipoPeriodo.
    """
    primer_dia, ultimo_dia = calcular_limites_del_mes(ejercicio, mes)
    col_inicio = esquema.sql_columna("periodos", "fecha_inicio", "P")
    col_fin = esquema.sql_columna("periodos", "fecha_fin", "P")
    condiciones = [f"({col_inicio} <= ? AND {col_fin} >= ?)"]
    parametros: list = [ultimo_dia, primer_dia]
    columna_mes = esquema.sql_columna_opcional("periodos", "mes", "P")
    if columna_mes:
        condiciones.append(f"({esquema.sql_columna('periodos', 'ejercicio', 'P')} = ? AND {columna_mes} = ?)")
        parametros += [ejercicio, mes]
    where = "(" + " OR ".join(condiciones) + ")"
    if ids_tipos_periodo:
        where += (f" AND {esquema.sql_columna('periodos', 'id_tipo_periodo', 'P')} "
                  f"IN ({construir_marcadores_in(len(ids_tipos_periodo))})")
        parametros += list(ids_tipos_periodo)
    sql = (f"SELECT {_columnas_select_de_periodos(esquema)} FROM {esquema.sql_tabla('periodos')} P "
           f"WHERE {where} ORDER BY {col_inicio}")
    periodos = normalizar_periodos(ejecutar_consulta(conexion, sql, parametros))
    return _agregar_nombre_del_tipo(conexion, esquema, periodos)


def listar_tipos_periodo_del_mes(datos: DatosConexion, base_de_datos: str, ejercicio: int,
                                 mes: int) -> list[int]:
    """Ids de tipos de periodo que tienen periodos en ese mes (default del ISN)."""
    with _conexion_con_esquema(datos, base_de_datos) as (conexion, esquema):
        periodos = consultar_periodos_que_tocan_el_mes(conexion, esquema, ejercicio, mes)
        return sorted(int(i) for i in periodos["IdTipoPeriodo"].unique())


def existe_columna_mes_en_periodos(datos: DatosConexion, base_de_datos: str) -> bool:
    """False -> la GUI debe deshabilitar el criterio 'Mes asignado por ContpaqI'."""
    with _conexion_con_esquema(datos, base_de_datos) as (_, esquema):
        return esquema.columna_opcional("periodos", "mes") is not None
