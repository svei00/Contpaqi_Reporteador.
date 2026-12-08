"""Catálogo de cuentas de CONTPAQi Contabilidad, en el mismo orden en que CONTPAQi lo exporta.

Las consultas son de SOLO LECTURA. El armado no toca la base ni Excel: solo reglas.
"""

from dataclasses import dataclass
import datetime

import pandas as pd

from acceso_datos.ejecutar_consulta import ejecutar_consulta
from reportes.datasets.balanza import PREFIJO_DE_AGRUPADOR_INTERNO

SQL_CATALOGO = """
SELECT c.Id, c.Codigo, c.Nombre, c.NomIdioma, c.Tipo, c.EsBaja, c.CtaMayor, c.CtaEfectivo,
       c.FechaRegistro, c.SistOrigen, c.IdMoneda, c.DigAgrup, c.IdSegNeg, c.SegNegMovtos,
       c.Consume, c.Afectable, a.Codigo AS Agrupador, r.Codigo AS Rubro
FROM Cuentas c
LEFT JOIN AgrupadoresSAT a ON a.Id = c.IdAgrupadorSAT
LEFT JOIN RubrosNIF r ON r.Id = c.IdRubro
"""
# El orden de las relaciones es el orden en que salen las cuentas hijas.
SQL_RELACIONES = "SELECT IdCtaSup AS IdPadre, IdSubCtade AS IdHijo FROM Asociaciones WHERE TipoRel = 1 ORDER BY Id"
SQL_CUENTA_DE_FLUJO = "SELECT CtaFlujo FROM Parametros"


@dataclass(frozen=True)
class CuentaDelCatalogo:
    codigo: str
    nombre: str
    nombre_en_otro_idioma: str
    codigo_padre: str              # puros ceros si es de primer nivel
    nivel: int                     # 1 = primer nivel
    tipo: str                      # letra que da la naturaleza
    es_baja: bool
    cuenta_de_mayor: int           # 1 = de mayor, 2 = no, 3 = título
    es_de_efectivo: bool
    fecha_de_alta: datetime.date
    sistema_de_origen: int
    moneda: int
    afectable: bool
    agrupador_sat: str
    rubro_nif: str
    usa_columnas_sin_comparar: bool    # ver describir_lo_no_comparado


def _texto(valor) -> str:
    """Nulos como texto vacío y sin saltos de línea, que romperían el archivo de ancho fijo."""
    if valor is None or pd.isna(valor):
        return ""
    return " ".join(str(valor).splitlines()).replace("\t", " ")


def _entero(valor) -> int:
    return 0 if valor is None or pd.isna(valor) else int(valor)


def _recorrer_como_contpaqi(codigo_por_id: dict, relaciones: list[tuple]) -> list[tuple]:
    """[(id, id_padre, nivel)] sin los agrupadores internos.

    No es el orden numérico ni el de la balanza: los grupos van del último al primero (las
    cuentas de orden encabezan el archivo) y las hijas en el orden en que se dieron de alta.
    """
    hijas = {}
    for padre, hija in relaciones:
        hijas.setdefault(padre, []).append(hija)
    con_padre = {hija for _, hija in relaciones}
    recorrido, visitadas = [], set()

    def visitar(id_cuenta, id_padre, nivel):
        if id_cuenta in visitadas or id_cuenta not in codigo_por_id:   # protege de ciclos
            return
        visitadas.add(id_cuenta)
        es_agrupador = codigo_por_id[id_cuenta].startswith(PREFIJO_DE_AGRUPADOR_INTERNO)
        if not es_agrupador:
            recorrido.append((id_cuenta, id_padre, nivel))
        for hija in hijas.get(id_cuenta, []):
            visitar(hija, id_cuenta, nivel if es_agrupador else nivel + 1)

    for raiz in sorted((i for i in codigo_por_id if i not in con_padre), reverse=True):
        visitar(raiz, None, 1)
    for suelta in sorted(set(codigo_por_id) - visitadas):             # ninguna cuenta se pierde
        visitar(suelta, None, 1)
    return recorrido


def _codigo_del_padre(codigo_por_id: dict, id_padre, codigo_hija: str) -> str:
    padre = codigo_por_id.get(id_padre, PREFIJO_DE_AGRUPADOR_INTERNO)
    return "0" * len(codigo_hija) if padre.startswith(PREFIJO_DE_AGRUPADOR_INTERNO) else padre


def armar_catalogo(cuentas: pd.DataFrame, relaciones: pd.DataFrame) -> list[CuentaDelCatalogo]:
    filas = {int(f.Id): f for f in cuentas.itertuples(index=False)}
    codigo_por_id = {i: _texto(f.Codigo) for i, f in filas.items()}
    pares = [(int(r.IdPadre), int(r.IdHijo)) for r in relaciones.itertuples(index=False)]

    catalogo = []
    for id_cuenta, id_padre, nivel in _recorrer_como_contpaqi(codigo_por_id, pares):
        f = filas[id_cuenta]
        catalogo.append(CuentaDelCatalogo(
            codigo=codigo_por_id[id_cuenta], nombre=_texto(f.Nombre), nombre_en_otro_idioma=_texto(f.NomIdioma),
            codigo_padre=_codigo_del_padre(codigo_por_id, id_padre, codigo_por_id[id_cuenta]), nivel=nivel,
            tipo=_texto(f.Tipo), es_baja=bool(f.EsBaja), cuenta_de_mayor=_entero(f.CtaMayor),
            es_de_efectivo=bool(f.CtaEfectivo), fecha_de_alta=pd.Timestamp(f.FechaRegistro).date(),
            sistema_de_origen=_entero(f.SistOrigen), moneda=_entero(f.IdMoneda), afectable=_entero(f.Afectable) == 1,
            agrupador_sat=_texto(f.Agrupador), rubro_nif=_texto(f.Rubro),
            usa_columnas_sin_comparar=any(_entero(v) for v in (f.DigAgrup, f.IdSegNeg, f.SegNegMovtos, f.Consume))))
    return catalogo


def describir_lo_no_comparado(catalogo: list[CuentaDelCatalogo]) -> list[str]:
    """Avisos cuando la empresa usa algo que no se ha podido comparar contra un cuentas.txt de CONTPAQi."""
    avisos = []
    con_extras = sum(c.usa_columnas_sin_comparar for c in catalogo)
    if con_extras:
        avisos.append(f"{con_extras} cuenta(s) usan dígito agrupador, segmento de negocio o consumo: esas columnas "
                      "salen en 0. Compara contra el TXT de CONTPAQi antes de usar el archivo.")
    de_baja = sum(c.es_baja for c in catalogo)
    if de_baja:
        avisos.append(f"{de_baja} cuenta(s) dadas de baja: cómo las marca CONTPAQi en el TXT no se ha comparado.")
    return avisos


def leer_catalogo(conexion) -> list[CuentaDelCatalogo]:
    return armar_catalogo(ejecutar_consulta(conexion, SQL_CATALOGO), ejecutar_consulta(conexion, SQL_RELACIONES))


def leer_cuenta_de_flujo(conexion) -> str:
    """La cuenta de flujo de efectivo de la empresa (primera línea del TXT); vacía si no tiene."""
    filas = ejecutar_consulta(conexion, SQL_CUENTA_DE_FLUJO)
    return "" if filas.empty else _texto(filas.iloc[0]["CtaFlujo"]).strip()
