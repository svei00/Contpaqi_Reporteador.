"""Fechas laborales de los empleados (alta, baja, reingreso, estado) y cálculos de antigüedad.

Alimenta el reporte de altas y bajas y la provisión de aguinaldo/vacaciones. Las
columnas de fecha son opcionales en el esquema: si no existen vienen como nulo y cada
reporte decide cómo avisar.

Dato curioso de ContpaqI que se cubre aquí: una fecha "vacía" se guarda como
1899-12-30 o 1900-01-01 en vez de NULL. `normalizar_fechas_contpaqi` las vuelve NaT
para que un empleado activo no aparezca con "baja en 1899".
"""

import datetime
import re

import pandas as pd

from acceso_datos.ejecutar_consulta import ejecutar_consulta
from mapeo_esquema.mapeo_columnas import EsquemaNominas

COLUMNAS_FECHAS_LABORALES = ["IdEmpleado", "FechaAlta", "FechaBaja", "FechaReingreso", "Estado", "EsActivo"]
FECHA_MINIMA_REAL = pd.Timestamp("1900-01-02")


def _sql_columna_o_nulo(esquema: EsquemaNominas, columna_logica: str) -> str:
    return esquema.sql_columna_opcional("empleados", columna_logica, "E") or "NULL"


def _sql_es_activo(esquema: EsquemaNominas) -> str:
    """1 si el empleado está activo; NULL si no hay columna de estado.

    Mismo criterio que datasets/empleados.py: las columnas llamadas "estado" guardan letras
    (A activo, R reingreso, B baja); las demás guardan 1/0.
    """
    nombre_real = esquema.columna_opcional("empleados", "estado")
    if not nombre_real:
        return "NULL"
    columna = esquema.sql_columna("empleados", "estado", "E")
    if "estado" in nombre_real.lower():
        return f"CASE WHEN {columna} IN ('A', 'R') THEN 1 ELSE 0 END"
    return f"CASE WHEN {columna} = 1 THEN 1 ELSE 0 END"


def construir_consulta_fechas_laborales(esquema: EsquemaNominas) -> str:
    columna_estado = esquema.sql_columna_opcional("empleados", "estado", "E")
    estado_como_texto = f"CAST({columna_estado} AS varchar(10))" if columna_estado else "NULL"
    return f"""
    SELECT
        {esquema.sql_columna('empleados', 'id', 'E')} AS IdEmpleado,
        {_sql_columna_o_nulo(esquema, 'fecha_alta')}      AS FechaAlta,
        {_sql_columna_o_nulo(esquema, 'fecha_baja')}      AS FechaBaja,
        {_sql_columna_o_nulo(esquema, 'fecha_reingreso')} AS FechaReingreso,
        {estado_como_texto}                               AS Estado,
        {_sql_es_activo(esquema)}                         AS EsActivo
    FROM {esquema.sql_tabla('empleados')} E
    """


def normalizar_fechas_contpaqi(serie: pd.Series) -> pd.Series:
    """Fechas como datetime64; las vacías de ContpaqI (<= 1900-01-01) y las ilegibles quedan en NaT."""
    fechas = pd.to_datetime(serie, errors="coerce")
    return fechas.where(fechas >= FECHA_MINIMA_REAL)


def normalizar_fechas_laborales(df_fechas: pd.DataFrame) -> pd.DataFrame:
    resultado = df_fechas.copy()
    for columna in ("FechaAlta", "FechaBaja", "FechaReingreso"):
        resultado[columna] = normalizar_fechas_contpaqi(resultado[columna])
    return resultado


def consultar_fechas_laborales(conexion, esquema: EsquemaNominas) -> pd.DataFrame:
    """Columnas COLUMNAS_FECHAS_LABORALES, con las fechas vacías de ContpaqI ya como NaT."""
    return normalizar_fechas_laborales(ejecutar_consulta(conexion, construir_consulta_fechas_laborales(esquema)))


def esquema_tiene_fecha_de_baja(esquema: EsquemaNominas) -> bool:
    return esquema.columna_opcional("empleados", "fecha_baja") is not None


def esquema_tiene_fecha_de_alta(esquema: EsquemaNominas) -> bool:
    return esquema.columna_opcional("empleados", "fecha_alta") is not None


# ──────────────────────────────────────────────
# FECHAS CAPTURADAS POR EL USUARIO (opciones de la GUI)
# ──────────────────────────────────────────────
def convertir_a_fecha(valor) -> datetime.date:
    """Acepta date, datetime, Timestamp o texto 'AAAA-MM-DD' / 'DD/MM/AAAA'."""
    if isinstance(valor, pd.Timestamp):
        return valor.date()
    if isinstance(valor, datetime.datetime):
        return valor.date()
    if isinstance(valor, datetime.date):
        return valor
    texto = str(valor).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}.*", texto):
        return datetime.date.fromisoformat(texto[:10])
    coincidencia = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", texto)
    if coincidencia:
        dia, mes, anio = (int(g) for g in coincidencia.groups())
        return datetime.date(anio, mes, dia)
    raise ValueError(f"No se entiende la fecha '{valor}'. Usa el formato DD/MM/AAAA.")


# ──────────────────────────────────────────────
# ANTIGÜEDAD
# ──────────────────────────────────────────────
def sumar_anios(fecha: datetime.date, anios: int) -> datetime.date:
    """El aniversario de `fecha`; un 29-feb cae el 28-feb en año no bisiesto (igual que EDATE de Excel)."""
    try:
        return fecha.replace(year=fecha.year + anios)
    except ValueError:
        return fecha.replace(year=fecha.year + anios, day=28)


def calcular_antiguedad(fecha_ingreso: datetime.date, fecha_corte: datetime.date) -> tuple[int, int]:
    """(años completos, días desde el último aniversario). Si el corte es anterior al ingreso: (0, 0)."""
    if fecha_corte < fecha_ingreso:
        return 0, 0
    anios = fecha_corte.year - fecha_ingreso.year
    if sumar_anios(fecha_ingreso, anios) > fecha_corte:
        anios -= 1
    return anios, (fecha_corte - sumar_anios(fecha_ingreso, anios)).days


def formatear_antiguedad(anios: int, dias: int) -> str:
    """'2 años, 15 días' (con singular correcto)."""
    texto_anios = f"{anios} año" + ("" if anios == 1 else "s")
    texto_dias = f"{dias} día" + ("" if dias == 1 else "s")
    return f"{texto_anios}, {texto_dias}"
