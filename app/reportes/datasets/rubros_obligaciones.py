"""Clasificación de conceptos en RUBROS de pago (IMSS, RCV/Infonavit, ISN).

Quien paga la nómina entera cuatro "recibos" distintos cada mes: IMSS, RCV/Infonavit
(bimestral, vía SUA), e Impuesto Sobre Nómina (estatal). Pero ContpaqI no guarda esos
rubros: guarda CONCEPTOS ("I.M.S.S. empresa", "SAR", "Guardería", "2% Impuesto
estatal"...). Esta clasificación agrupa los conceptos por su descripción para que el
reporte de obligaciones pueda decir "total a pagar de IMSS: $X".

Reglas (texto sin acentos, en minúsculas y sin puntos, así 'I.M.S.S.' queda 'imss'):
  * Obligación patronal (tipo O):
      - ISN         : impuesto estatal, sobre nómina, ISN, educación, asistencia
      - RCV/Infonavit: Infonavit, SAR, retiro, cesantía, vejez, RCV
      - IMSS        : IMSS, riesgo de trabajo, guardería, enfermedad, invalidez, cuota fija, excedente
      - lo demás    : "Otras obligaciones" (aparece para que nada se pierda en silencio)
    Se prueba en ese orden: "Impuesto estatal" debe ganar a cualquier otra coincidencia.
  * Deducción (tipo D) que SÍ es una obligación con terceros:
      - cuota obrera del IMSS (descripción con IMSS)        -> rubro IMSS, origen Trabajador
      - retención del crédito Infonavit (descripción con Infonavit) -> rubro RCV/Infonavit, origen Trabajador
  Los "Rubros IMSS" desglosados de ContpaqI (cuotas por ramo) viven en tablas que no conocemos:
  no se prometen; solo se agrupan conceptos.

TOTALES Y SU DESGLOSE: "I.M.S.S." e "I.M.S.S. empresa" ya son la suma de otros conceptos marcados
"en especie" (invalidez y vida, cesantía y vejez, enfermedades). Nunca se suman los dos. Aquí se
usa el desglose, porque la cesantía y vejez se paga cada dos meses con el RCV y no con el IMSS
del mes. Qué total desglosa cada concepto se deduce de las variables `Cuota...` de sus fórmulas.
"""

import re

import pandas as pd

from reportes.datasets.neto_empleados import (
    CLASE_DEDUCCION, CLASE_OBLIGACION, agregar_clase_de_concepto, normalizar_texto)

RUBRO_IMSS = "IMSS"
RUBRO_RCV_INFONAVIT = "RCV / Infonavit"
RUBRO_ISN = "ISN"
RUBRO_OTRAS = "Otras obligaciones"
ORDEN_DE_RUBROS = [RUBRO_IMSS, RUBRO_RCV_INFONAVIT, RUBRO_ISN, RUBRO_OTRAS]

ORIGEN_PATRON = "Patrón"
ORIGEN_TRABAJADOR = "Trabajador"

PATRON_VARIABLE_DE_CUOTA = r"cuota\w+"
TOLERANCIA_DEL_DESGLOSE = 0.02  # centavos de redondeo entre el total y la suma de sus partes

PATRON_ISN = r"impuesto estatal|sobre nomina|\bisn\b|impuesto nomina|educacion|asistencia"
PATRON_RCV_INFONAVIT = r"infonavit|\bsar\b|retiro|cesantia|vejez|\brcv\b"
PATRON_IMSS = r"imss|riesgo de trabajo|guarderia|enfermedad|invalidez|cuota fija|excedente"

# Orden de prueba de las obligaciones patronales (ver docstring del módulo).
_PATRONES_DE_OBLIGACION = [(RUBRO_ISN, PATRON_ISN), (RUBRO_RCV_INFONAVIT, PATRON_RCV_INFONAVIT),
                           (RUBRO_IMSS, PATRON_IMSS)]

COLUMNAS_OBLIGACIONES = ["IdEmpleado", "IdConcepto", "NumeroConcepto", "DescripcionConcepto",
                         "Rubro", "Origen", "Importe"]


def _texto_para_clasificar(descripcion: str) -> str:
    return normalizar_texto(descripcion).replace(".", "")


def totales_con_desglose(conceptos: pd.DataFrame) -> dict:
    """{IdConcepto de un total: [IdConcepto de sus partes]}.

    Es total el concepto que suma y cuyas variables de cuota son exactamente las de dos o más
    conceptos "en especie" del mismo tipo, sin repetirse ninguna.
    """
    variables = {f.IdConcepto: set(re.findall(PATRON_VARIABLE_DE_CUOTA, str(f.Formula).lower()))
                 for f in conceptos.itertuples(index=False)}
    totales = {}
    for total in conceptos[~conceptos["EnEspecie"]].itertuples(index=False):
        partes = [p.IdConcepto for p in conceptos[conceptos["EnEspecie"]].itertuples(index=False)
                  if p.TipoConcepto == total.TipoConcepto and variables[p.IdConcepto]
                  and variables[p.IdConcepto] <= variables[total.IdConcepto]]
        cubiertas = [v for parte in partes for v in variables[parte]]
        if len(partes) >= 2 and sorted(cubiertas) == sorted(variables[total.IdConcepto]):
            totales[total.IdConcepto] = partes
    return totales


def usar_el_desglose(df_movimientos: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """Cambia cada total por sus partes, recibo por recibo -> (movimientos, advertencias).

    Solo se cambia donde las partes suman lo mismo que el total; si no, se queda el total (es lo
    que Nóminas cobró) y se avisa. Las partes usadas dejan de estar "en especie" y anotan en
    `DescripcionDelTotal` de qué total vienen.
    """
    if df_movimientos.empty or not {"EnEspecie", "Formula"} <= set(df_movimientos.columns):
        return df_movimientos, []
    movimientos = df_movimientos.copy()
    movimientos["DescripcionDelTotal"] = ""
    conceptos = movimientos.drop_duplicates(subset=["IdConcepto"])
    descripcion_de = dict(zip(conceptos["IdConcepto"], conceptos["DescripcionConcepto"]))
    recibo = ["IdPeriodo", "IdEmpleado"]
    advertencias = []
    for id_total, ids_partes in totales_con_desglose(conceptos).items():
        es_total = movimientos["IdConcepto"] == id_total
        es_parte = movimientos["IdConcepto"].isin(ids_partes)
        comparados = pd.concat([movimientos[es_total].groupby(recibo)["Importe"].sum().rename("total"),
                                movimientos[es_parte].groupby(recibo)["Importe"].sum().rename("partes")],
                               axis=1).fillna(0.0)
        coinciden = comparados.index[(comparados["total"] - comparados["partes"]).abs() <= TOLERANCIA_DEL_DESGLOSE]
        usa_desglose = movimientos.set_index(recibo).index.isin(coinciden)
        movimientos.loc[es_parte & usa_desglose, "EnEspecie"] = False
        movimientos.loc[es_parte & usa_desglose, "DescripcionDelTotal"] = descripcion_de[id_total]
        movimientos = movimientos[~(es_total & usa_desglose)]
        distintos = len(comparados) - len(coinciden)
        if distintos:
            advertencias.append(f"«{descripcion_de[id_total]}» no coincide con la suma de su desglose en "
                                f"{distintos} recibo(s): ahí se usó el total, sin separar cesantía y vejez.")
    return movimientos.reset_index(drop=True), advertencias


def clasificar_rubro(clase_concepto: str | None, descripcion: str,
                     descripcion_del_total: str = "") -> tuple[str, str] | None:
    """(rubro, origen) del concepto; None si no es una obligación (p. ej. una percepción).

    Una parte de un desglose hereda el rubro de su total ("Enf. y Mat." es IMSS porque su total
    lo es), salvo las de retiro, cesantía y vejez, que van al RCV.
    """
    if descripcion_del_total:
        del_total = clasificar_rubro(clase_concepto, descripcion_del_total)
        if del_total and re.search(PATRON_RCV_INFONAVIT, _texto_para_clasificar(descripcion)):
            return RUBRO_RCV_INFONAVIT, del_total[1]
        return del_total
    texto = _texto_para_clasificar(descripcion)
    if clase_concepto == CLASE_OBLIGACION:
        for rubro, patron in _PATRONES_DE_OBLIGACION:
            if re.search(patron, texto):
                return rubro, ORIGEN_PATRON
        return RUBRO_OTRAS, ORIGEN_PATRON
    if clase_concepto == CLASE_DEDUCCION:
        if "imss" in texto:
            return RUBRO_IMSS, ORIGEN_TRABAJADOR
        if "infonavit" in texto:
            return RUBRO_RCV_INFONAVIT, ORIGEN_TRABAJADOR
    return None


def extraer_obligaciones(df_movimientos: pd.DataFrame) -> pd.DataFrame:
    """Solo los movimientos que son obligaciones o cuotas con terceros, con su Rubro y Origen.

    Columnas COLUMNAS_OBLIGACIONES. Se clasifica una vez por concepto distinto, no por fila.
    """
    clasificados = agregar_clase_de_concepto(df_movimientos)
    if clasificados.empty:
        return pd.DataFrame(columns=COLUMNAS_OBLIGACIONES)
    if "DescripcionDelTotal" not in clasificados.columns:
        clasificados["DescripcionDelTotal"] = ""
    llaves = list(zip(clasificados["ClaseConcepto"], clasificados["DescripcionConcepto"],
                      clasificados["DescripcionDelTotal"]))
    rubro_de = {llave: clasificar_rubro(*llave) for llave in set(llaves)}
    clasificados["_rubro_y_origen"] = pd.Series([rubro_de[llave] for llave in llaves], index=clasificados.index)
    obligaciones = clasificados[clasificados["_rubro_y_origen"].notna()].copy()
    obligaciones["Rubro"] = [r[0] for r in obligaciones["_rubro_y_origen"]]
    obligaciones["Origen"] = [r[1] for r in obligaciones["_rubro_y_origen"]]
    return obligaciones[COLUMNAS_OBLIGACIONES].reset_index(drop=True)


def orden_de_rubro_y_origen(rubro: str, origen: str) -> tuple[int, int]:
    """Llave para ordenar: rubros en el orden de ORDEN_DE_RUBROS y, dentro, primero lo del patrón."""
    return ORDEN_DE_RUBROS.index(rubro), 0 if origen == ORIGEN_PATRON else 1
