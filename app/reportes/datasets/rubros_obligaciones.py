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


def clasificar_rubro(clase_concepto: str | None, descripcion: str) -> tuple[str, str] | None:
    """(rubro, origen) del concepto; None si no es una obligación (p. ej. una percepción)."""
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
    conceptos = clasificados.drop_duplicates(subset=["IdConcepto"])
    rubro_por_concepto = {f.IdConcepto: clasificar_rubro(f.ClaseConcepto, f.DescripcionConcepto)
                          for f in conceptos.itertuples(index=False)}
    clasificados["_rubro_y_origen"] = clasificados["IdConcepto"].map(rubro_por_concepto)
    obligaciones = clasificados[clasificados["_rubro_y_origen"].notna()].copy()
    obligaciones["Rubro"] = [r[0] for r in obligaciones["_rubro_y_origen"]]
    obligaciones["Origen"] = [r[1] for r in obligaciones["_rubro_y_origen"]]
    return obligaciones[COLUMNAS_OBLIGACIONES].reset_index(drop=True)


def orden_de_rubro_y_origen(rubro: str, origen: str) -> tuple[int, int]:
    """Llave para ordenar: rubros en el orden de ORDEN_DE_RUBROS y, dentro, primero lo del patrón."""
    return ORDEN_DE_RUBROS.index(rubro), 0 if origen == ORIGEN_PATRON else 1
