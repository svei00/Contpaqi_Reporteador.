"""Arma los renglones de la balanza de comprobación a partir de cuentas, jerarquía y saldos.

Reproduce la balanza de CONTPAQi con las opciones "movimientos o saldo no cero", todos los
niveles, incluyendo cuentas de orden. Aquí no hay base de datos ni Excel: solo reglas.
"""

from dataclasses import dataclass

import pandas as pd

from reportes.catalogos_nomina import NOMBRES_MESES

# La letra de Cuentas.Tipo da la naturaleza; las de esta lista son deudoras y las demás acreedoras.
TIPOS_DE_CUENTA_DEUDORA = "ACEGIK"
CUENTA_DE_MAYOR = 1                      # Cuentas.CtaMayor
PREFIJO_DE_AGRUPADOR_INTERNO = "_"       # "_ACTIVO", "_GLOBAL"...: CONTPAQi no las imprime
NOMBRES_DE_LOS_SEIS_IMPORTES = ("inicial_deudor", "inicial_acreedor", "cargos", "abonos",
                                "actual_deudor", "actual_acreedor")


@dataclass(frozen=True)
class RenglonDeBalanza:
    """Una cuenta impresa. El lado que no le toca por naturaleza queda en None (sale en blanco)."""
    cuenta: str
    nombre: str
    nivel: int
    es_de_mayor: bool
    es_afectable: bool
    inicial_deudor: float | None
    inicial_acreedor: float | None
    cargos: float
    abonos: float
    actual_deudor: float | None
    actual_acreedor: float | None

    def importes(self) -> tuple:
        return tuple(getattr(self, nombre) for nombre in NOMBRES_DE_LOS_SEIS_IMPORTES)


def formatear_cuenta(codigo: str) -> str:
    """'10201001' -> '102-01-001' (mascarilla 3-2-3 de la empresa)."""
    return f"{codigo[:3]}-{codigo[3:5]}-{codigo[5:]}" if len(codigo) == 8 else codigo


def ordenar_por_jerarquia(codigo_por_id: dict, relaciones: list[tuple]) -> list[tuple]:
    """[(id_cuenta, nivel)] en el orden en que CONTPAQi imprime: cada cuenta seguida de sus hijas.

    No es el orden numérico: "100-02-000 Activo a largo plazo" va después de las cuentas 119,
    porque estas cuelgan de "100-01-000". El nivel no cuenta los agrupadores internos.
    """
    hijas = {}
    for padre, hija in relaciones:
        hijas.setdefault(padre, []).append(hija)
    con_padre = {hija for _, hija in relaciones}

    def por_codigo(ids):
        return sorted((i for i in ids if i in codigo_por_id), key=lambda i: codigo_por_id[i])

    recorrido, visitadas = [], set()

    def visitar(id_cuenta, nivel):
        if id_cuenta in visitadas:        # protege de una jerarquía dañada (ciclos)
            return
        visitadas.add(id_cuenta)
        recorrido.append((id_cuenta, nivel))
        es_agrupador = codigo_por_id[id_cuenta].startswith(PREFIJO_DE_AGRUPADOR_INTERNO)
        for hija in por_codigo(hijas.get(id_cuenta, [])):
            visitar(hija, nivel if es_agrupador else nivel + 1)

    for raiz in por_codigo(i for i in codigo_por_id if i not in con_padre):
        visitar(raiz, 1)
    for suelta in por_codigo(set(codigo_por_id) - visitadas):
        visitar(suelta, 1)
    return recorrido


def armar_renglones(cuentas: pd.DataFrame, jerarquia: pd.DataFrame, saldos: pd.DataFrame) -> list[RenglonDeBalanza]:
    """Cuentas con algún importe distinto de cero, en orden de jerarquía."""
    cuenta_por_id = {int(fila.Id): fila for fila in cuentas.itertuples(index=False)}
    saldo_por_id = {int(fila.IdCuenta): fila for fila in saldos.itertuples(index=False)}
    codigo_por_id = {i: str(fila.Codigo).strip() for i, fila in cuenta_por_id.items()}
    relaciones = [(int(fila.IdPadre), int(fila.IdHijo)) for fila in jerarquia.itertuples(index=False)]

    renglones = []
    for id_cuenta, nivel in ordenar_por_jerarquia(codigo_por_id, relaciones):
        codigo, saldo = codigo_por_id[id_cuenta], saldo_por_id.get(id_cuenta)
        if saldo is None or codigo.startswith(PREFIJO_DE_AGRUPADOR_INTERNO):
            continue
        inicial, cargos, abonos, final = (round(float(v), 2)
                                          for v in (saldo.Inicial, saldo.Cargos, saldo.Abonos, saldo.Final))
        if not any((inicial, cargos, abonos, final)):
            continue
        cuenta = cuenta_por_id[id_cuenta]
        deudora = str(cuenta.Tipo).strip() in TIPOS_DE_CUENTA_DEUDORA
        renglones.append(RenglonDeBalanza(
            cuenta=formatear_cuenta(codigo), nombre=str(cuenta.Nombre).strip(), nivel=nivel,
            es_de_mayor=int(cuenta.CtaMayor) == CUENTA_DE_MAYOR, es_afectable=int(cuenta.Afectable) == 1,
            inicial_deudor=inicial if deudora else None, inicial_acreedor=None if deudora else inicial,
            cargos=cargos, abonos=abonos,
            actual_deudor=final if deudora else None, actual_acreedor=None if deudora else final))
    return renglones


def calcular_sumas_iguales(renglones: list[RenglonDeBalanza]) -> dict[str, float]:
    """Solo se suman las cuentas afectables: las de mayor y título ya traen acumuladas a sus hijas."""
    afectables = [r for r in renglones if r.es_afectable]
    return {nombre: round(sum(getattr(r, nombre) or 0 for r in afectables), 2)
            for nombre in NOMBRES_DE_LOS_SEIS_IMPORTES}


def cuentas_con_saldo_incongruente(renglones: list[RenglonDeBalanza]) -> list[str]:
    """Cuentas cuyo saldo actual no sale de su saldo inicial más los movimientos del periodo.

    Las Sumas Iguales pueden cuadrar aunque un saldo guardado esté mal (por ejemplo, un saldo que
    no se arrastró al periodo siguiente), así que cada cuenta se revisa por separado.
    """
    malas = []
    for r in renglones:
        deudora = r.inicial_deudor is not None
        inicial, actual = (r.inicial_deudor, r.actual_deudor) if deudora else (r.inicial_acreedor, r.actual_acreedor)
        movimiento = r.cargos - r.abonos if deudora else r.abonos - r.cargos
        if round(inicial + movimiento - actual, 2):
            malas.append(r.cuenta)
    return malas


def describir_polizas_sin_afectar(por_periodo: list[tuple[int, int, float]]) -> list[str]:
    """Recordatorio (no es un error): CONTPAQi tampoco las incluye en su balanza."""
    if not por_periodo:
        return []
    total = sum(cuantas for _, cuantas, _ in por_periodo)
    detalle = "; ".join(f"{NOMBRES_MESES[periodo - 1]}: {cuantas} con cargos por {cargos:,.2f}"
                        for periodo, cuantas, cargos in por_periodo)
    return [f"Hay {total} póliza(s) SIN AFECTAR que no están en esta balanza ({detalle})."]


def revisar_cuadre(renglones: list[RenglonDeBalanza], totales_de_movimientos: tuple[float, float] | None) -> list[str]:
    """Avisos si la balanza no es de fiar: no cuadra o los saldos guardados no están al día."""
    sumas, avisos = calcular_sumas_iguales(renglones), []
    incongruentes = cuentas_con_saldo_incongruente(renglones)
    if incongruentes:
        mas = f" y {len(incongruentes) - 10} más" if len(incongruentes) > 10 else ""
        avisos.append(f"En {len(incongruentes)} cuenta(s) el saldo actual no es el inicial más los movimientos: "
                      f"{', '.join(incongruentes[:10])}{mas}. Recalcula saldos en CONTPAQi y vuelve a generar.")
    for texto, izquierda, derecha in (("los saldos iniciales", "inicial_deudor", "inicial_acreedor"),
                                      ("los cargos y abonos", "cargos", "abonos"),
                                      ("los saldos actuales", "actual_deudor", "actual_acreedor")):
        if round(sumas[izquierda] - sumas[derecha], 2):
            avisos.append(f"NO cuadran {texto}: {sumas[izquierda]:,.2f} contra {sumas[derecha]:,.2f}.")
    if totales_de_movimientos is not None:
        cargos, abonos = totales_de_movimientos
        if round(sumas["cargos"] - cargos, 2) or round(sumas["abonos"] - abonos, 2):
            avisos.append(f"Los saldos guardados no coinciden con las pólizas afectadas del periodo (pólizas: cargos "
                          f"{cargos:,.2f}, abonos {abonos:,.2f}). Recalcula saldos en CONTPAQi y vuelve a generar.")
    return avisos
