"""Pólizas de un periodo con sus movimientos y lo que hay que revisar en cada una.

Las consultas son de SOLO LECTURA. El armado no toca la base ni Excel: solo reglas.
"""

import datetime
from collections import Counter
from dataclasses import dataclass

import pandas as pd

from acceso_datos.ejecutar_consulta import ejecutar_consulta
from reportes.datasets.auxiliar import TIPO_MOVIMIENTO_CARGO, agrupar_uuids
from reportes.datasets.balanza import formatear_cuenta
from reportes.datasets.saldos_contables import CLASE_POLIZA_AFECTADA

# Parámetros de las dos consultas: año, periodo.
SQL_POLIZAS = """
SELECT p.Id, p.Fecha, p.TipoPol, t.Nombre AS TipoPoliza, p.Folio, p.Concepto, p.Cargos, p.Abonos, p.Clase, p.Guid
FROM Polizas p JOIN TiposPolizas t ON t.Id = p.TipoPol
WHERE p.Ejercicio = ? AND p.Periodo = ?
"""
SQL_MOVIMIENTOS = """
SELECT m.IdPoliza, m.NumMovto, c.Codigo, c.Nombre AS NombreCuenta, m.TipoMovto, m.Importe,
       m.Referencia, m.Concepto, m.Guid
FROM MovimientosPoliza m
JOIN Polizas p ON p.Id = m.IdPoliza
JOIN Cuentas c ON c.Id = m.IdCuenta
WHERE p.Ejercicio = ? AND p.Periodo = ?
"""

# Problemas: ponen en duda la póliza.
NO_CUADRA = "No cuadra"
ENCABEZADO_DISTINTO = "El total de la póliza no es el de sus movimientos"
SIN_MOVIMIENTOS = "Sin movimientos"
FOLIO_REPETIDO = "Folio repetido"
# Recordatorios: pueden estar bien así.
SIN_AFECTAR = "Sin afectar"
SIN_UUID = "Sin UUID"


@dataclass(frozen=True)
class MovimientoDePoliza:
    numero: int
    cuenta: str
    nombre_de_cuenta: str
    referencia: str
    concepto: str
    cargo: float
    abono: float
    uuids: str


@dataclass(frozen=True)
class PolizaRevisada:
    fecha: datetime.date
    tipo: str
    folio: int
    concepto: str
    afectada: bool
    movimientos: list[MovimientoDePoliza]
    uuids: list[str]               # los ligados a la póliza o a cualquiera de sus movimientos
    problemas: list[str]

    @property
    def cargos(self) -> float:
        return round(sum(m.cargo for m in self.movimientos), 2)

    @property
    def abonos(self) -> float:
        return round(sum(m.abono for m in self.movimientos), 2)

    @property
    def observaciones(self) -> list[str]:
        recordatorios = [] if self.afectada else [SIN_AFECTAR]
        if not self.uuids:
            recordatorios.append(SIN_UUID)
        return self.problemas + recordatorios


def _texto(valor) -> str:
    return "" if valor is None or pd.isna(valor) else str(valor).strip()


def _movimiento(fila, uuids: dict) -> MovimientoDePoliza:
    importe = round(float(fila.Importe), 2)
    es_cargo = int(fila.TipoMovto) == TIPO_MOVIMIENTO_CARGO
    return MovimientoDePoliza(
        numero=int(fila.NumMovto), cuenta=formatear_cuenta(_texto(fila.Codigo)),
        nombre_de_cuenta=_texto(fila.NombreCuenta), referencia=_texto(fila.Referencia),
        concepto=_texto(fila.Concepto), cargo=importe if es_cargo else 0.0, abono=0.0 if es_cargo else importe,
        uuids=uuids.get(_texto(fila.Guid).upper(), ""))


def _problemas(poliza, movimientos: list, repetido: bool) -> list[str]:
    cargos = round(sum(m.cargo for m in movimientos), 2)
    abonos = round(sum(m.abono for m in movimientos), 2)
    problemas = []
    if not movimientos:
        problemas.append(SIN_MOVIMIENTOS)
    if cargos != abonos:
        problemas.append(NO_CUADRA)
    if movimientos and (round(float(poliza.Cargos), 2), round(float(poliza.Abonos), 2)) != (cargos, abonos):
        problemas.append(ENCABEZADO_DISTINTO)
    if repetido:
        problemas.append(FOLIO_REPETIDO)
    return problemas


def armar_polizas(polizas: pd.DataFrame, movimientos: pd.DataFrame, uuids: pd.DataFrame) -> list[PolizaRevisada]:
    """Las pólizas del periodo, por fecha, tipo y folio."""
    uuids_por_guid = agrupar_uuids(uuids)
    guid_de_movimiento = {}
    movimientos_de = {}
    for fila in movimientos.sort_values(["IdPoliza", "NumMovto"]).itertuples(index=False):
        movimientos_de.setdefault(int(fila.IdPoliza), []).append(_movimiento(fila, uuids_por_guid))
        guid_de_movimiento.setdefault(int(fila.IdPoliza), []).append(_texto(fila.Guid).upper())

    # El folio se numera por tipo de póliza y vuelve a empezar cada periodo.
    veces = Counter((int(f.TipoPol), int(f.Folio)) for f in polizas.itertuples(index=False))

    revisadas = []
    for fila in polizas.sort_values(["Fecha", "TipoPol", "Folio"], kind="mergesort").itertuples(index=False):
        propios = movimientos_de.get(int(fila.Id), [])
        guids = [_texto(fila.Guid).upper()] + guid_de_movimiento.get(int(fila.Id), [])
        ligados = sorted({uuid for guid in guids for uuid in uuids_por_guid.get(guid, "").split(", ") if uuid})
        revisadas.append(PolizaRevisada(
            fecha=pd.Timestamp(fila.Fecha).date(), tipo=_texto(fila.TipoPoliza), folio=int(fila.Folio),
            concepto=_texto(fila.Concepto), afectada=int(fila.Clase) == CLASE_POLIZA_AFECTADA,
            movimientos=propios, uuids=ligados,
            problemas=_problemas(fila, propios, veces[(int(fila.TipoPol), int(fila.Folio))] > 1)))
    return revisadas


def leer_polizas_del_periodo(conexion, ejercicio: int, periodo: int) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_POLIZAS, [ejercicio, periodo])


def leer_movimientos_del_periodo(conexion, ejercicio: int, periodo: int) -> pd.DataFrame:
    return ejecutar_consulta(conexion, SQL_MOVIMIENTOS, [ejercicio, periodo])
