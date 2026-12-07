"""Lecturas de CONTPAQi Contabilidad (solo SELECT). Las tablas y sus trampas están descritas y
verificadas en docs/esquema-contabilidad.md."""

import datetime
from dataclasses import dataclass

import pandas as pd

from acceso_datos.ejecutar_consulta import ejecutar_consulta

# Los periodos 13 y 14 (ajustes del cierre) todavía no se han podido comparar contra CONTPAQi.
PERIODOS_DE_LA_BALANZA = range(1, 13)

_COLUMNAS_DE_IMPORTES = ", ".join(f"({n}, x.Importes{n})" for n in PERIODOS_DE_LA_BALANZA)

# SaldosCuentas.Ejercicio guarda Ejercicios.Id (1, 2...), NO el año: por eso el JOIN con Ejercicios.
# Tipo 1 = saldo al cierre de cada periodo, 2 = cargos del periodo, 3 = abonos del periodo.
# Parámetros: año, periodo.
SQL_SALDOS_DEL_PERIODO = f"""
WITH p AS (SELECT CAST(? AS int) AS anio, CAST(? AS int) AS periodo),
s AS (
    SELECT x.IdCuenta, x.Tipo, x.SaldoIni, v.Periodo, v.Importe
    FROM SaldosCuentas x
    JOIN Ejercicios e ON e.Id = x.Ejercicio
    JOIN p ON p.anio = e.Ejercicio
    CROSS APPLY (VALUES {_COLUMNAS_DE_IMPORTES}) v(Periodo, Importe)
    WHERE x.Tipo IN (1, 2, 3)
)
SELECT s.IdCuenta,
    SUM(CASE WHEN s.Tipo = 1 AND p.periodo = 1 AND s.Periodo = 1 THEN s.SaldoIni
             WHEN s.Tipo = 1 AND s.Periodo = p.periodo - 1 THEN s.Importe ELSE 0 END) AS Inicial,
    SUM(CASE WHEN s.Tipo = 2 AND s.Periodo = p.periodo THEN s.Importe ELSE 0 END) AS Cargos,
    SUM(CASE WHEN s.Tipo = 3 AND s.Periodo = p.periodo THEN s.Importe ELSE 0 END) AS Abonos,
    SUM(CASE WHEN s.Tipo = 1 AND s.Periodo = p.periodo THEN s.Importe ELSE 0 END) AS Final
FROM s CROSS JOIN p
GROUP BY s.IdCuenta
"""
SQL_CUENTAS = "SELECT Id, Codigo, Nombre, Tipo, CtaMayor, Afectable FROM Cuentas"
# IdCtaSup es la cuenta padre e IdSubCtade la hija.
SQL_JERARQUIA = "SELECT IdCtaSup AS IdPadre, IdSubCtade AS IdHijo FROM Asociaciones WHERE TipoRel = 1"
# TipoMovto: 0 = cargo, 1 = abono. Sirve para comprobar que SaldosCuentas está al día.
SQL_MOVIMIENTOS_DEL_PERIODO = """
SELECT COALESCE(SUM(CASE WHEN TipoMovto = 0 THEN Importe ELSE 0 END), 0) AS Cargos,
       COALESCE(SUM(CASE WHEN TipoMovto = 1 THEN Importe ELSE 0 END), 0) AS Abonos
FROM MovimientosPoliza WHERE Ejercicio = ? AND Periodo = ?
"""


@dataclass(frozen=True)
class PeriodoContable:
    ejercicio: int
    periodo: int
    fecha_corte: datetime.date


def listar_ejercicios(conexion) -> list[int]:
    """Años dados de alta en la empresa, del más reciente al más antiguo."""
    filas = ejecutar_consulta(conexion, "SELECT Ejercicio FROM Ejercicios ORDER BY Ejercicio DESC")
    return [int(valor) for valor in filas["Ejercicio"]]


def leer_periodo_contable(conexion, ejercicio: int, periodo: int) -> PeriodoContable:
    """Fecha de corte del periodo: la víspera del siguiente; en el último, el fin del ejercicio.

    (El periodo 13, de ajustes, empieza el mismo 31 de diciembre: no sirve para calcular el corte
    de diciembre.)
    """
    filas = ejecutar_consulta(conexion, "SELECT * FROM Ejercicios WHERE Ejercicio = ?", [ejercicio])
    if filas.empty:
        raise ValueError(f"La empresa no tiene dado de alta el ejercicio {ejercicio}.")
    fila = filas.iloc[0]
    if periodo >= int(fila["Periodos"]):
        corte = pd.Timestamp(fila["FecFinEje"])
    else:
        corte = pd.Timestamp(fila[f"FecIniPer{periodo + 1}"]) - pd.Timedelta(days=1)
    return PeriodoContable(ejercicio, periodo, corte.date())


def leer_cuentas(conexion) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_CUENTAS)


def leer_jerarquia(conexion) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_JERARQUIA)


def leer_saldos_del_periodo(conexion, ejercicio: int, periodo: int) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_SALDOS_DEL_PERIODO, [ejercicio, periodo])


def leer_totales_de_movimientos(conexion, ejercicio: int, periodo: int) -> tuple[float, float]:
    fila = ejecutar_consulta(conexion, SQL_MOVIMIENTOS_DEL_PERIODO, [ejercicio, periodo]).iloc[0]
    return round(float(fila["Cargos"]), 2), round(float(fila["Abonos"]), 2)
