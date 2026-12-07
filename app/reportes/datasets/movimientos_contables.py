"""Lecturas para el auxiliar de cuentas (solo SELECT). Las trampas de estas tablas están
descritas en docs/esquema-contabilidad.md."""

import datetime

import pandas as pd

from acceso_datos.ejecutar_consulta import ejecutar_consulta

SQL_CUENTAS_DEL_AUXILIAR = "SELECT Id, Codigo, Nombre, Tipo, CtaMayor, Afectable, IdMoneda FROM Cuentas"
SQL_MONEDAS = "SELECT Id, Nombre, CodigoSAT FROM Monedas"
SQL_EJERCICIOS = "SELECT * FROM Ejercicios"
# Saldo con el que arranca el ejercicio: Tipo 1 en pesos y Tipo 4 en moneda extranjera.
# Parámetro: año.
SQL_SALDOS_INICIALES = """
SELECT s.IdCuenta, s.Tipo, s.SaldoIni
FROM SaldosCuentas s JOIN Ejercicios e ON e.Id = s.Ejercicio
WHERE e.Ejercicio = ? AND s.Tipo IN (1, 4)
"""
# Desde que empieza el ejercicio (para acumular el saldo inicial) hasta antes del día siguiente al
# corte. Trae también las pólizas sin afectar (Clase 2): se separan después para recordarlas.
# Parámetros: año, día siguiente a la fecha final.
SQL_MOVIMIENTOS_DEL_EJERCICIO = """
SELECT m.IdCuenta, p.Fecha, p.Clase, p.TipoPol, t.Nombre AS TipoPoliza, p.Folio, m.NumMovto, m.TipoMovto,
       m.Importe, m.ImporteME, m.Referencia, m.Concepto, p.Concepto AS ConceptoPoliza,
       m.Guid AS GuidMovimiento, p.Guid AS GuidPoliza
FROM MovimientosPoliza m
JOIN Polizas p ON p.Id = m.IdPoliza
JOIN TiposPolizas t ON t.Id = p.TipoPol
WHERE p.Ejercicio = ? AND p.Fecha < ?
"""
# Un UUID puede estar ligado al movimiento o a la póliza. Parámetros: año, año.
SQL_UUIDS_DEL_EJERCICIO = """
SELECT a.GuidRef, a.UUID FROM AsocCFDIs a
WHERE a.GuidRef IN (SELECT m.Guid FROM MovimientosPoliza m WHERE m.Ejercicio = ?)
   OR a.GuidRef IN (SELECT p.Guid FROM Polizas p WHERE p.Ejercicio = ?)
"""


def leer_cuentas_con_movimientos(conexion) -> set[int]:
    filas = ejecutar_consulta(conexion, "SELECT DISTINCT IdCuenta FROM MovimientosPoliza")
    return {int(valor) for valor in filas["IdCuenta"]}


def leer_cuentas_del_auxiliar(conexion) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_CUENTAS_DEL_AUXILIAR)


def leer_monedas(conexion) -> dict[int, tuple[str, str]]:
    """Id de moneda -> (nombre, clave SAT)."""
    filas = ejecutar_consulta(conexion, SQL_MONEDAS)
    return {int(f.Id): (str(f.Nombre).strip(), str(f.CodigoSAT or "").strip()) for f in filas.itertuples(index=False)}


def buscar_ejercicio(conexion, desde: datetime.date, hasta: datetime.date) -> pd.Series:
    """El renglón de Ejercicios que contiene todo el rango; el auxiliar no cruza de un año a otro."""
    for _, fila in ejecutar_consulta(conexion, SQL_EJERCICIOS).iterrows():
        inicio, fin = pd.Timestamp(fila["FecIniEje"]).date(), pd.Timestamp(fila["FecFinEje"]).date()
        if inicio <= desde and hasta <= fin:
            return fila
    raise ValueError("Las fechas del auxiliar deben caer dentro de un mismo ejercicio dado de alta en la empresa.")


def leer_saldos_iniciales(conexion, ejercicio: int) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_SALDOS_INICIALES, [ejercicio])


def leer_movimientos(conexion, ejercicio: int, hasta: datetime.date) -> pd.DataFrame:
    dia_siguiente = datetime.datetime.combine(hasta + datetime.timedelta(days=1), datetime.time())
    return ejecutar_consulta(conexion, SQL_MOVIMIENTOS_DEL_EJERCICIO, [ejercicio, dia_siguiente])


def leer_uuids(conexion, ejercicio: int) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_UUIDS_DEL_EJERCICIO, [ejercicio, ejercicio])
