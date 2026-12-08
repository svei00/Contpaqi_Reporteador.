"""Neto por empleado, calculado a partir del DataFrame de movimientos.

Es la MISMA regla de negocio de la lista de raya, pero independiente de ella (no abre
Excel ni toca la BD) para que la dispersión bancaria, el comparativo y el acumulado
calculen el neto igual que la lista que el usuario ya conoce:

    Neto = percepciones - deducciones

  * Las obligaciones patronales (tipo `O`) NO son parte del neto: las paga la empresa.
  * Los conceptos INFORMATIVOS ("I.S.R. antes de Subs al Empleo", "Subs al Empleo
    acreditado") NO restan: son el desglose de cómo se llegó al ISR realmente retenido
    y, si se sumaran, el ISR se descontaría dos veces. La lista de patrones vive en
    `lista_de_raya.PATRONES_CONCEPTOS_INFORMATIVOS` (única fuente de verdad); aquí solo se importa.
  * Tampoco suman las deducciones y obligaciones marcadas "en especie" en Nóminas: son el desglose
    de un total que ya está ("Ret. Cesantía" dentro de "I.M.S.S.") y sumarlas lo contaría dos veces.
"""

import re
import unicodedata

import pandas as pd

from reportes.predefinidos.lista_de_raya import PATRONES_CONCEPTOS_INFORMATIVOS

CLASE_PERCEPCION = "percepcion"
CLASE_DEDUCCION = "deduccion"
CLASE_INFORMATIVO = "informativo"
CLASE_OBLIGACION = "obligacion"

COLUMNAS_NETO = ["IdEmpleado", "Percepciones", "Deducciones", "Neto", "Obligaciones"]


def normalizar_texto(texto) -> str:
    """Minúsculas y sin acentos: las descripciones de ContpaqI no son consistentes."""
    descompuesto = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in descompuesto if unicodedata.category(c) != "Mn").lower()


def es_concepto_informativo(descripcion: str) -> bool:
    texto = normalizar_texto(descripcion)
    return any(re.search(patron, texto) for patron in PATRONES_CONCEPTOS_INFORMATIVOS)


def clasificar_concepto(tipo_concepto: str, descripcion: str, en_especie: bool = False) -> str | None:
    """'percepcion' | 'deduccion' | 'informativo' | 'obligacion'; None si el tipo no se reconoce."""
    if tipo_concepto == "P":
        return CLASE_PERCEPCION
    if tipo_concepto == "D":
        return CLASE_INFORMATIVO if en_especie or es_concepto_informativo(descripcion) else CLASE_DEDUCCION
    if tipo_concepto == "O":
        return CLASE_INFORMATIVO if en_especie else CLASE_OBLIGACION
    return None


def agregar_clase_de_concepto(df_movimientos: pd.DataFrame) -> pd.DataFrame:
    """Copia de los movimientos con la columna `ClaseConcepto`.

    Se clasifica una vez por concepto distinto (son pocas decenas) y no una vez por fila
    (pueden ser decenas de miles).
    """
    movimientos = df_movimientos.copy()
    if movimientos.empty:
        movimientos["ClaseConcepto"] = pd.Series(dtype=object)
        return movimientos
    if "EnEspecie" not in movimientos.columns:
        movimientos["EnEspecie"] = False
    conceptos = movimientos.drop_duplicates(subset=["IdConcepto", "EnEspecie"])
    clase_de = {(f.IdConcepto, f.EnEspecie): clasificar_concepto(f.TipoConcepto, f.DescripcionConcepto, f.EnEspecie)
                for f in conceptos.itertuples(index=False)}
    movimientos["ClaseConcepto"] = [clase_de[llave] for llave in
                                    zip(movimientos["IdConcepto"], movimientos["EnEspecie"])]
    return movimientos


def calcular_neto_por_empleado(df_movimientos: pd.DataFrame) -> pd.DataFrame:
    """Una fila por empleado con columnas COLUMNAS_NETO (suma TODOS los periodos recibidos).

    Si el DataFrame trae varios periodos (rango o mes completo) el resultado es el
    concentrado: lo que el trabajador cobró en total.
    """
    if df_movimientos.empty:
        # IdEmpleado como entero aunque no haya filas: así un merge posterior contra los empleados no falla.
        return pd.DataFrame({columna: pd.Series(dtype="int64" if columna == "IdEmpleado" else "float64")
                             for columna in COLUMNAS_NETO})
    clasificados = agregar_clase_de_concepto(df_movimientos)
    por_clase = clasificados.pivot_table(index="IdEmpleado", columns="ClaseConcepto", values="Importe",
                                         aggfunc="sum", fill_value=0.0)
    for clase in (CLASE_PERCEPCION, CLASE_DEDUCCION, CLASE_OBLIGACION):
        if clase not in por_clase.columns:
            por_clase[clase] = 0.0
    resultado = pd.DataFrame({
        "IdEmpleado": por_clase.index,
        "Percepciones": por_clase[CLASE_PERCEPCION].round(2).to_numpy(),
        "Deducciones": por_clase[CLASE_DEDUCCION].round(2).to_numpy(),
        "Obligaciones": por_clase[CLASE_OBLIGACION].round(2).to_numpy(),
    })
    resultado["Neto"] = (resultado["Percepciones"] - resultado["Deducciones"]).round(2)
    return resultado[COLUMNAS_NETO].reset_index(drop=True)
