"""Arma el auxiliar de cuentas: saldo inicial, cada movimiento y su saldo corriente.

Aquí no hay base de datos ni Excel: solo reglas.
"""

import datetime
from dataclasses import dataclass

import pandas as pd

from reportes.datasets.balanza import (CUENTA_DE_MAYOR, PREFIJO_DE_AGRUPADOR_INTERNO, TIPOS_DE_CUENTA_DEUDORA,
                                       formatear_cuenta, ordenar_por_jerarquia)
from reportes.datasets.saldos_contables import CLASE_POLIZA_AFECTADA, CLASE_POLIZA_SIN_AFECTAR

# Agrupador SAT 102 = Bancos (el mismo criterio que usa el importador de XML).
PREFIJO_DE_BANCOS = "102"
MONEDA_NACIONAL = 1                        # Cuentas.IdMoneda
TIPO_MOVIMIENTO_CARGO = 0                  # MovimientosPoliza.TipoMovto (1 = abono)
SALDO_INICIAL_EN_PESOS, SALDO_INICIAL_EN_MONEDA_EXTRANJERA = 1, 4     # SaldosCuentas.Tipo


@dataclass(frozen=True)
class CuentaElegida:
    id: int
    codigo: str
    nombre: str
    deudora: bool
    id_moneda: int

    @property
    def es_de_banco(self) -> bool:
        return self.codigo.startswith(PREFIJO_DE_BANCOS)

    @property
    def en_moneda_extranjera(self) -> bool:
        return self.id_moneda != MONEDA_NACIONAL


@dataclass(frozen=True)
class MovimientoDeAuxiliar:
    fecha: datetime.date
    tipo_poliza: str
    folio: int
    concepto: str
    referencia: str
    cargo: float
    abono: float
    saldo: float
    cargo_extranjero: float
    abono_extranjero: float
    saldo_extranjero: float
    uuids: str


@dataclass(frozen=True)
class CuentaDeAuxiliar:
    datos: CuentaElegida
    saldo_inicial: float
    saldo_inicial_extranjero: float
    movimientos: list[MovimientoDeAuxiliar]

    @property
    def cuenta(self) -> str:
        return formatear_cuenta(self.datos.codigo)

    @property
    def saldo_final(self) -> float:
        return self.movimientos[-1].saldo if self.movimientos else self.saldo_inicial

    @property
    def saldo_final_extranjero(self) -> float:
        return self.movimientos[-1].saldo_extranjero if self.movimientos else self.saldo_inicial_extranjero

    @property
    def total_cargos(self) -> float:
        return round(sum(m.cargo for m in self.movimientos), 2)

    @property
    def total_abonos(self) -> float:
        return round(sum(m.abono for m in self.movimientos), 2)


def es_cuenta_completa(texto: str | None) -> bool:
    """True para '205-01-001' (con o sin guiones y nombre); False para algo a medio teclear."""
    codigo = limpiar_codigo(texto)
    return len(codigo) == 8 and codigo.isdigit()


def limpiar_codigo(texto: str | None) -> str:
    """'102-01-001  BBVA...' o '102-01-001' -> '10201001'; vacío -> ''."""
    partes = str(texto or "").split()
    return partes[0].replace("-", "") if partes else ""


def elegir_cuentas(cuentas: pd.DataFrame, jerarquia: pd.DataFrame, desde: str, hasta: str) -> list[CuentaElegida]:
    """Las cuentas afectables del rango, en el orden de CONTPAQi.

    `desde` y `hasta` son códigos sin guiones; vacíos los dos = todas las de banco. Si se pide una
    cuenta de mayor, entran sus subcuentas (que numéricamente quedarían después del rango).
    """
    fila_por_id = {int(f.Id): f for f in cuentas.itertuples(index=False)}
    codigo_por_id = {i: str(f.Codigo).strip() for i, f in fila_por_id.items()}
    relaciones = [(int(f.IdPadre), int(f.IdHijo)) for f in jerarquia.itertuples(index=False)]
    hijas = {}
    for padre, hija in relaciones:
        hijas.setdefault(padre, []).append(hija)

    desde, hasta = desde or hasta, hasta or desde
    if desde and hasta < desde:
        desde, hasta = hasta, desde
    if desde:
        pendientes = [i for i, codigo in codigo_por_id.items() if codigo in (desde, hasta)]
        if len({codigo_por_id[i] for i in pendientes}) < len({desde, hasta}):
            raise ValueError(f"No existe la cuenta {formatear_cuenta(desde)} o {formatear_cuenta(hasta)} en el catálogo.")
        dentro = {i for i, codigo in codigo_por_id.items() if desde <= codigo <= hasta}
        while pendientes:
            actual = pendientes.pop()
            for hija in hijas.get(actual, []):
                if hija not in dentro:
                    dentro.add(hija)
                    pendientes.append(hija)
    else:
        dentro = {i for i, codigo in codigo_por_id.items() if codigo.startswith(PREFIJO_DE_BANCOS)}

    elegidas = []
    for id_cuenta, _ in ordenar_por_jerarquia(codigo_por_id, relaciones):
        fila, codigo = fila_por_id[id_cuenta], codigo_por_id[id_cuenta]
        if id_cuenta not in dentro or codigo.startswith(PREFIJO_DE_AGRUPADOR_INTERNO) or int(fila.Afectable) != 1:
            continue
        elegidas.append(CuentaElegida(id_cuenta, codigo, str(fila.Nombre).strip(),
                                      str(fila.Tipo).strip() in TIPOS_DE_CUENTA_DEUDORA, int(fila.IdMoneda)))
    return elegidas


def agrupar_cuentas_para_elegir(cuentas: pd.DataFrame, jerarquia: pd.DataFrame,
                                con_movimientos: set) -> dict[str, list[str]]:
    """{'205-00-000  Acreedores': ['205-01-001  ...', '205-01-002  ...']}, en el orden de CONTPAQi.

    Alimenta los dos desplegables de la ventana. El grupo es la cuenta de mayor de cada cuenta (o su
    cuenta padre si no tiene). El catálogo trae más de mil cuentas: solo entran las que han tenido
    movimientos; cualquier otra se puede teclear.
    """
    fila_por_id = {int(f.Id): f for f in cuentas.itertuples(index=False)}
    codigo_por_id = {i: str(f.Codigo).strip() for i, f in fila_por_id.items()}
    relaciones = [(int(f.IdPadre), int(f.IdHijo)) for f in jerarquia.itertuples(index=False)]
    padre_de = {hija: padre for padre, hija in relaciones}

    def etiqueta(id_cuenta):
        return f"{formatear_cuenta(codigo_por_id[id_cuenta])}  {str(fila_por_id[id_cuenta].Nombre).strip()}"

    def su_mayor(id_cuenta):
        actual, vistas = id_cuenta, set()
        while actual in fila_por_id and actual not in vistas:
            if int(fila_por_id[actual].CtaMayor) == CUENTA_DE_MAYOR:
                return actual
            vistas.add(actual)
            actual = padre_de.get(actual)
        return padre_de.get(id_cuenta, id_cuenta)

    grupos = {}
    for id_cuenta, _ in ordenar_por_jerarquia(codigo_por_id, relaciones):
        if id_cuenta in con_movimientos:
            grupos.setdefault(etiqueta(su_mayor(id_cuenta)), []).append(etiqueta(id_cuenta))
    return grupos


def _texto(valor) -> str:
    return "" if valor is None or pd.isna(valor) else str(valor).strip()


def agrupar_uuids(uuids: pd.DataFrame) -> dict[str, str]:
    """Guid (de póliza o movimiento) -> sus UUID juntos en un solo texto."""
    por_guid = {}
    for fila in uuids.itertuples(index=False):
        por_guid.setdefault(_texto(fila.GuidRef).upper(), set()).add(_texto(fila.UUID).upper())
    return {guid: ", ".join(sorted(lista)) for guid, lista in por_guid.items()}


def _repartir(fila) -> tuple[float, float, float, float]:
    """(cargo, abono, cargo en moneda extranjera, abono en moneda extranjera)."""
    importe = round(float(fila.Importe), 2)
    extranjero = 0.0 if pd.isna(fila.ImporteME) else round(float(fila.ImporteME), 2)
    if int(fila.TipoMovto) == TIPO_MOVIMIENTO_CARGO:
        return importe, 0.0, extranjero, 0.0
    return 0.0, importe, 0.0, extranjero


def _armar_cuenta(cuenta: CuentaElegida, saldos: dict, filas: pd.DataFrame, uuids: dict,
                  desde: datetime.date) -> CuentaDeAuxiliar:
    signo = 1 if cuenta.deudora else -1
    saldo = saldos.get((cuenta.id, SALDO_INICIAL_EN_PESOS), 0.0)
    extranjero = saldos.get((cuenta.id, SALDO_INICIAL_EN_MONEDA_EXTRANJERA), 0.0)
    saldo_inicial, inicial_extranjero, movimientos = saldo, extranjero, []
    for fila in filas.itertuples(index=False):
        cargo, abono, cargo_me, abono_me = _repartir(fila)
        saldo = round(saldo + signo * (cargo - abono), 2)
        extranjero = round(extranjero + signo * (cargo_me - abono_me), 2)
        fecha = pd.Timestamp(fila.Fecha).date()
        if fecha < desde:
            # Todo lo anterior al rango solo mueve el saldo inicial.
            saldo_inicial, inicial_extranjero = saldo, extranjero
            continue
        movimientos.append(MovimientoDeAuxiliar(
            fecha=fecha, tipo_poliza=_texto(fila.TipoPoliza), folio=int(fila.Folio),
            concepto=_texto(fila.Concepto) or _texto(fila.ConceptoPoliza), referencia=_texto(fila.Referencia),
            cargo=cargo, abono=abono, saldo=saldo,
            cargo_extranjero=cargo_me, abono_extranjero=abono_me, saldo_extranjero=extranjero,
            uuids=(uuids.get(_texto(fila.GuidMovimiento).upper())
                   or uuids.get(_texto(fila.GuidPoliza).upper()) or "")))
    return CuentaDeAuxiliar(cuenta, saldo_inicial, inicial_extranjero, movimientos)


def armar_auxiliar(elegidas: list[CuentaElegida], saldos_iniciales: pd.DataFrame, movimientos: pd.DataFrame,
                   uuids: pd.DataFrame, desde: datetime.date) -> list[CuentaDeAuxiliar]:
    """Solo las cuentas con saldo o movimientos. Las pólizas sin afectar no cuentan."""
    saldos = {(int(f.IdCuenta), int(f.Tipo)): round(float(f.SaldoIni), 2)
              for f in saldos_iniciales.itertuples(index=False)}
    uuids_por_guid = agrupar_uuids(uuids)
    afectados = movimientos[movimientos["Clase"] == CLASE_POLIZA_AFECTADA].sort_values(
        ["Fecha", "TipoPol", "Folio", "NumMovto"], kind="mergesort")

    cuentas = []
    for elegida in elegidas:
        cuenta = _armar_cuenta(elegida, saldos, afectados[afectados["IdCuenta"] == elegida.id], uuids_por_guid, desde)
        if cuenta.movimientos or cuenta.saldo_inicial or cuenta.saldo_inicial_extranjero:
            cuentas.append(cuenta)
    return cuentas


def describir_movimientos_sin_afectar(elegidas: list[CuentaElegida], movimientos: pd.DataFrame) -> list[str]:
    """Recordatorio: lo capturado en pólizas sin afectar (hasta la fecha final) que no está en el auxiliar."""
    sin_afectar = movimientos[movimientos["Clase"] == CLASE_POLIZA_SIN_AFECTAR]
    detalle, total = [], 0
    for cuenta in elegidas:
        filas = sin_afectar[sin_afectar["IdCuenta"] == cuenta.id]
        if filas.empty:
            continue
        repartidos = [_repartir(f) for f in filas.itertuples(index=False)]
        total += len(repartidos)
        detalle.append(f"{formatear_cuenta(cuenta.codigo)}: cargos {sum(r[0] for r in repartidos):,.2f}, "
                       f"abonos {sum(r[1] for r in repartidos):,.2f}")
    if not total:
        return []
    return [f"Hay {total} movimiento(s) de pólizas SIN AFECTAR que no están en este auxiliar ({'; '.join(detalle)})."]


def revisar_contra_saldos_guardados(cuentas: list[CuentaDeAuxiliar], saldos_del_periodo: pd.DataFrame) -> list[str]:
    """Avisa si el saldo final no es el que CONTPAQi tiene guardado al cierre de ese periodo."""
    guardados = {int(f.IdCuenta): round(float(f.Final), 2) for f in saldos_del_periodo.itertuples(index=False)}
    malas = [f"{c.cuenta} (auxiliar {c.saldo_final:,.2f}, CONTPAQi {guardados.get(c.datos.id, 0.0):,.2f})"
             for c in cuentas if round(c.saldo_final - guardados.get(c.datos.id, 0.0), 2)]
    if not malas:
        return []
    return [f"El saldo final NO coincide con el que guarda CONTPAQi en: {'; '.join(malas[:10])}. "
            "Recalcula saldos en CONTPAQi y vuelve a generar."]
