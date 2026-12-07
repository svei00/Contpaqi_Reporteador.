"""Reporte: Impuesto Sobre Nómina (ISN) del mes completo.

POR QUÉ HAY DIFERENCIAS (28 vs 35 días) — léelo antes de tocar este archivo:
El ISN es MENSUAL y grava las remuneraciones PAGADAS en el mes. Una nómina
semanal paga 4 o 5 veces por mes (28 o 35 días). ContpaqI asigna cada periodo a
un mes con su propio calendario (campo `mes` / banderas iniciomes, finmes del
periodo), que no siempre coincide con el mes en que realmente se pagó (periodos
que cruzan de un mes a otro). Además ContpaqI calcula su concepto de ISN por
empleado y por periodo, con redondeo en cada uno, mientras que aquí se calcula
una sola vez sobre la base mensual. Este reporte muestra los criterios de
asignación lado a lado para que se vea de dónde sale la diferencia.

El criterio por omisión es la FECHA DE PAGO DEL CFDI: entra lo que se pagó en el
mes según los recibos timbrados, incluidas las bajas, sin importar a qué mes
asignó ContpaqI el periodo (ver reportes/datasets/cfdi_nomina.py). Los otros tres
reparten PERIODOS completos o prorrateados y sirven para comparar.

Estructura: funciones puras de cálculo (sin SQL ni Excel) -> construcción del
libro (sin BD, se prueba con DataFrames inventados) -> generar_isn_mensual() que
consulta la BD.
"""

import datetime
import re
import unicodedata
from dataclasses import dataclass, field

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import obtener_nombre_empresa
from exportacion.estilos_excel import (
    AMARILLO_ENTRADA, FONDO_TOTAL, FORMATO_IMPORTE, ajustar_ancho_automatico, color_de_banda,
    estilizar_celda_de_datos, estilizar_encabezado, relleno_solido)
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro, escribir_encabezado_reporte
from exportacion.formato_fechas import NOMBRES_MESES, formatear_fecha_hora, formatear_fecha_numerica
from exportacion.tabla_reporte import ROJO_CLARO
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.catalogos_nomina import (
    calcular_limites_del_mes, consultar_periodos_por_ids, consultar_periodos_que_tocan_el_mes)
from reportes.datasets import cfdi_nomina
# Los criterios de asignación de periodos a un mes (y asignar_periodos_al_mes) viven ahora en
# reportes/datasets/cobertura.py, porque también los usa la cobertura "mes completo" de la lista
# de raya. Se importan aquí con los mismos nombres para que quien los pida a este módulo siga igual.
from reportes.datasets.cobertura import (  # noqa: F401  (re-exportados a propósito)
    CRITERIO_FECHA_FIN, CRITERIO_MES_CONTPAQI, CRITERIO_PROPORCIONAL, NOMBRES_DE_CRITERIO,
    asignar_periodos_al_mes)
from reportes.datasets.empleados import ENTIDAD_DEL_ISN, consultar_empleados, es_otra_entidad
from reportes.datasets.movimientos import consultar_movimientos
from reportes.registro import ResultadoReporte

# Este criterio es solo del ISN: reparte recibos pagados, no periodos, y por eso no está en cobertura.py.
CRITERIO_FECHA_PAGO = "fecha_pago"
NOMBRES_DE_CRITERIO_DEL_ISN = {CRITERIO_FECHA_PAGO: "Fecha de pago del CFDI (lo pagado en el mes)",
                               **NOMBRES_DE_CRITERIO}

# ContpaqI puede traer el ISN PARTIDO en varios conceptos de tipo 'O' (por ejemplo uno de 2% y
# otro de 1%, o un "2% Impuesto estatal" que en realidad calcula 3%). Por eso se detectan TODOS los
# conceptos de obligación cuya descripción coincida con este patrón y se SUMAN. El texto se compara
# sin acentos y sin distinguir mayúsculas (por eso aquí no hay [oó]).
PATRON_CONCEPTO_ISN = r"impuesto estatal|sobre nomina|\bisn\b|impuesto nomina|educacion|asistencia"

# Jalisco cobra 3% de ISN. Es el punto de partida de la celda amarilla (editable: la fija la Ley de
# Ingresos de cada estado). La tasa EFECTIVA que ContpaqI aplicó ya NO es el valor inicial; se sigue
# mostrando como dato para que se note cuando ContpaqI calcula con una tasa distinta.
TASA_ISN_POR_OMISION_PORCENTAJE = 3.00
# Diferencia mínima (en puntos porcentuales) para avisar que ContpaqI aplicó otra tasa: evita avisar por redondeo.
TOLERANCIA_DE_TASA_EN_PUNTOS = 0.005

FILA_TASA = 5
CELDA_TASA = f"$B${FILA_TASA}"
FILA_ENCABEZADO_PERIODOS = 8
NOMBRE_HOJA_ISN = "ISN mensual"
NOMBRE_HOJA_BASE = "Base por concepto"
NOMBRE_HOJA_EMPLEADOS = "Por empleado"
SI, NO = "Sí", "No"
NOMBRES_EN_EL_AVISO = 3  # el aviso nombra a pocos; la pestaña por empleado los marca a todos


# ──────────────────────────────────────────────
# 1. CÁLCULO PURO
# ──────────────────────────────────────────────
def _sin_acentos_en_minusculas(texto: str) -> str:
    descompuesto = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in descompuesto if unicodedata.category(c) != "Mn").lower()


def es_concepto_de_isn(descripcion: str) -> bool:
    return re.search(PATRON_CONCEPTO_ISN, _sin_acentos_en_minusculas(descripcion)) is not None


def _renglones_de_isn(movimientos: pd.DataFrame) -> pd.Series:
    """Máscara de los movimientos que son ISN de ContpaqI (obligación con descripción de ISN).

    Es una Series booleana a propósito: con una lista vacía pandas elegiría columnas, no renglones.
    """
    return pd.Series([(t == "O" and es_concepto_de_isn(d)) for t, d in
                      zip(movimientos["TipoConcepto"], movimientos["DescripcionConcepto"])],
                     index=movimientos.index, dtype=bool)


def calcular_base_e_isn_por_periodo(df_movimientos: pd.DataFrame) -> pd.DataFrame:
    """Por IdPeriodo: BaseCompleta (total percepciones) e IsnContpaqi (suma del concepto de ISN).

    Sin aplicar todavía el factor proporcional ni el criterio.
    """
    percepciones = df_movimientos[df_movimientos["TipoConcepto"] == "P"]
    base = percepciones.groupby("IdPeriodo")["Importe"].sum().rename("BaseCompleta")
    isn = df_movimientos[_renglones_de_isn(df_movimientos)].groupby("IdPeriodo")["Importe"].sum().rename("IsnContpaqi")
    combinado = pd.concat([base, isn], axis=1).fillna(0.0)
    combinado.index.name = "IdPeriodo"
    return combinado.reset_index()


def calcular_tasa_efectiva_porcentaje(isn_contpaqi: float, base: float) -> float | None:
    """ISN de ContpaqI / base, en porcentaje con 2 decimales; None si no se puede deducir."""
    if not base or not isn_contpaqi:
        return None
    return round(isn_contpaqi / base * 100, 2)


def detallar_conceptos_de_isn(movimientos_ponderados: pd.DataFrame) -> pd.DataFrame:
    """Una fila por concepto de ISN de ContpaqI: NumeroConcepto, DescripcionConcepto, ImporteMes.

    Sirve para el bloque "Conceptos de ISN en ContpaqI": si ContpaqI partió el ISN en varios
    conceptos (2% + 1%) se ve cada uno y cuánto aporta a la tasa total.
    """
    del_isn = movimientos_ponderados[_renglones_de_isn(movimientos_ponderados)]
    agrupado = (del_isn.groupby(["NumeroConcepto", "DescripcionConcepto"], as_index=False)["ImporteMes"]
                .sum().sort_values("NumeroConcepto"))
    return agrupado[agrupado["ImporteMes"].round(2) != 0].reset_index(drop=True)


def formatear_pesos(importe: float) -> str:
    """'$40.00' o '-$20.00' (el signo va antes del $, como se lee en español)."""
    signo = "-" if round(importe, 2) < 0 else ""
    return f"{signo}${abs(importe):,.2f}"


def advertir_si_la_tasa_no_coincide(isn_contpaqi: float, base: float, tasa_porcentaje: float) -> list[str]:
    """Avisos sobre el ISN de ContpaqI frente a la tasa que se usa para calcular.

    - Sin ningún concepto de ISN con importe: avisa que no hay contra qué comparar.
    - Con conceptos pero cuya suma de tasas implícitas (importe / base) no es la tasa elegida
      (p. ej. ContpaqI aplicó 2% y Jalisco cobra 3%): avisa con la diferencia en pesos, que es
      lo que importa: ISN calculado a la tasa elegida MENOS ISN que calculó ContpaqI.
    """
    if not isn_contpaqi:
        return ["No se encontró un concepto de ISN con importe entre las obligaciones; "
                f"se usa la tasa {tasa_porcentaje:.2f}% como punto de partida (editable en la celda amarilla)."]
    tasa_aplicada = calcular_tasa_efectiva_porcentaje(isn_contpaqi, base)
    if tasa_aplicada is None or abs(tasa_aplicada - tasa_porcentaje) <= TOLERANCIA_DE_TASA_EN_PUNTOS:
        return []
    diferencia_en_pesos = round(base * tasa_porcentaje / 100, 2) - isn_contpaqi
    quien_fija_la_tasa = "Jalisco" if tasa_porcentaje == TASA_ISN_POR_OMISION_PORCENTAJE else "la tasa elegida"
    return [f"ContpaqI aplicó {tasa_aplicada:.2f} %; {quien_fija_la_tasa} es {tasa_porcentaje:.2f} %. "
            f"Diferencia: {formatear_pesos(diferencia_en_pesos)}"]


@dataclass
class ResumenDeCriterio:
    criterio: str
    dias: int
    base: float
    isn_contpaqi: float


def resumir_criterio(df_periodos: pd.DataFrame, base_isn_por_periodo: pd.DataFrame, ejercicio: int,
                     mes: int, criterio: str) -> ResumenDeCriterio:
    """Días, base e ISN de ContpaqI del mes bajo un criterio (para la tabla comparativa)."""
    asignados = asignar_periodos_al_mes(df_periodos, ejercicio, mes, criterio)
    return _resumir_asignados(criterio, asignados, base_isn_por_periodo)


def _resumir_asignados(criterio: str, asignados: pd.DataFrame,
                       base_isn_por_periodo: pd.DataFrame) -> ResumenDeCriterio:
    """El resumen a partir de periodos que ya traen Incluido y Factor."""
    unidos = asignados.merge(base_isn_por_periodo, on="IdPeriodo", how="left").fillna(
        {"BaseCompleta": 0.0, "IsnContpaqi": 0.0})
    incluidos = unidos[unidos["Incluido"]]
    dias = incluidos["DiasEnMes"].sum() if criterio == CRITERIO_PROPORCIONAL else incluidos["DiasPeriodo"].sum()
    return ResumenDeCriterio(
        criterio, int(dias),
        round(float((incluidos["BaseCompleta"] * incluidos["Factor"]).sum()), 2),
        round(float((incluidos["IsnContpaqi"] * incluidos["Factor"]).sum()), 2))


def ponderar_movimientos_por_factor(df_movimientos: pd.DataFrame, df_asignados: pd.DataFrame) -> pd.DataFrame:
    """Importe * Factor del periodo; los periodos no incluidos quedan fuera."""
    factores = df_asignados[df_asignados["Incluido"]][["IdPeriodo", "Factor"]]
    unidos = df_movimientos.merge(factores, on="IdPeriodo", how="inner")
    unidos["ImporteMes"] = unidos["Importe"] * unidos["Factor"]
    return unidos


@dataclass
class PagadoEnElMes:
    """Lo que de verdad se pagó en el mes según los recibos timbrados."""
    periodos: pd.DataFrame      # periodos con algún recibo pagado en el mes (de cualquier tipo)
    movimientos: pd.DataFrame   # SOLO los movimientos de esos recibos
    recibos: pd.DataFrame       # IdPeriodo, IdEmpleado, FechaPago
    advertencias: list[str] = field(default_factory=list)


def preparar_periodos_pagados(df_periodos: pd.DataFrame, df_movimientos: pd.DataFrame, pagado: PagadoEnElMes,
                              ejercicio: int, mes: int) -> tuple[pd.DataFrame, pd.DataFrame]:
    """(periodos con Incluido y Factor, base e ISN por periodo) para el criterio por fecha de pago.

    Entran los periodos con recibos pagados en el mes, con la base de ESOS recibos. Los demás
    periodos que tocan el mes se muestran en gris, con su base completa, para que se vea qué quedó fuera.
    """
    ids_pagados = set(pagado.periodos["IdPeriodo"])
    otros = df_periodos[~df_periodos["IdPeriodo"].isin(ids_pagados)]
    todos = pd.concat([t for t in (pagado.periodos, otros) if not t.empty], ignore_index=True)
    asignados = asignar_periodos_al_mes(todos, ejercicio, mes, CRITERIO_FECHA_FIN)  # calcula los días
    asignados["Incluido"] = asignados["IdPeriodo"].isin(ids_pagados)
    asignados["Factor"] = asignados["Incluido"].astype(float)

    base_pagada = calcular_base_e_isn_por_periodo(pagado.movimientos)
    base_de_los_otros = calcular_base_e_isn_por_periodo(
        df_movimientos[~df_movimientos["IdPeriodo"].isin(ids_pagados)])
    bases = [t for t in (base_pagada, base_de_los_otros) if not t.empty]
    return asignados, pd.concat(bases, ignore_index=True) if bases else base_pagada


def describir_otras_entidades(movimientos_ponderados: pd.DataFrame, df_empleados: pd.DataFrame) -> list[str]:
    """Aviso con quienes tienen percepciones en la base y no son de la entidad del ISN."""
    if "Entidad" not in df_empleados.columns:
        return []
    percepciones = movimientos_ponderados[movimientos_ponderados["TipoConcepto"] == "P"]
    en_la_base = df_empleados[df_empleados["IdEmpleado"].isin(percepciones["IdEmpleado"])]
    otros = [f"{e.Codigo} {e.Nombre} ({e.Entidad or 'sin capturar'})"
             for e in en_la_base.itertuples(index=False) if es_otra_entidad(e.Entidad)]
    if not otros:
        return []
    nombrados = "; ".join(otros[:NOMBRES_EN_EL_AVISO])
    if len(otros) > NOMBRES_EN_EL_AVISO:
        nombrados += f"; y {len(otros) - NOMBRES_EN_EL_AVISO} más (en rojo en la pestaña '{NOMBRE_HOJA_EMPLEADOS}')"
    return [f"{len(otros)} trabajador(es) de la base no tienen {ENTIDAD_DEL_ISN} como entidad: "
            f"{nombrados}. Confírmalo en CONTPAQi antes de declarar."]


# ──────────────────────────────────────────────
# 2. CONSTRUCCIÓN DEL LIBRO (sin BD)
# ──────────────────────────────────────────────
@dataclass
class EncabezadoIsn:
    empresa: str
    ejercicio: int
    mes: int
    generado: datetime.datetime = field(default_factory=datetime.datetime.now)


def _escribir_celdas(hoja, fila: int, valores: list, color: str, formatos: list | None = None, **estilo):
    for columna, valor in enumerate(valores, start=1):
        formato = formatos[columna - 1] if formatos else None
        estilizar_celda_de_datos(hoja.cell(row=fila, column=columna, value=valor), color,
                                 formato_numero=formato, **estilo)


def _escribir_titulos_de_hoja_isn(hoja, encabezado: EncabezadoIsn, criterio: str, tasa_porcentaje: float,
                                 ruta_logo: str | None = None):
    # Filas 1-4: empresa, título y subtítulos (con logo si hay) las escribe el helper común de
    # todos los reportes. La fila 5 queda para la tasa y la 6 para el criterio, justo debajo.
    escribir_encabezado_reporte(
        hoja, encabezado.empresa,
        f"Impuesto sobre nómina — {NOMBRES_MESES[encabezado.mes - 1]} {encabezado.ejercicio}",
        [f"Generado: {formatear_fecha_hora(encabezado.generado)}"], ruta_logo)
    hoja.cell(row=FILA_TASA, column=1, value="Tasa ISN:").font = Font(bold=True, name="Calibri", size=10)
    celda_tasa = hoja.cell(row=FILA_TASA, column=2, value=tasa_porcentaje / 100)
    celda_tasa.number_format = "0.00%"
    celda_tasa.fill = relleno_solido(AMARILLO_ENTRADA)  # celda de entrada: alimenta todas las fórmulas
    celda_tasa.font = Font(bold=True, name="Calibri", size=11)
    hoja.cell(row=FILA_TASA, column=3,
              value="Editable. Jalisco: 3%. La fija la Ley de Ingresos del Estado de cada año.").font = Font(
        italic=True, size=9, name="Calibri")
    hoja.cell(row=6, column=1, value="Criterio:").font = Font(bold=True, name="Calibri", size=10)
    hoja.cell(row=6, column=2, value=NOMBRES_DE_CRITERIO_DEL_ISN[criterio]).font = Font(name="Calibri", size=10)


FILA_ADVERTENCIA = 7


def _escribir_advertencia_visible(hoja, advertencias: list[str]):
    """Las advertencias importantes (tasa, entidad, sin timbrar) se ven en la hoja, en rojo, no solo en el log."""
    if not advertencias:
        return
    celda = hoja.cell(row=FILA_ADVERTENCIA, column=1, value="⚠ " + "   ⚠ ".join(advertencias))
    celda.font = Font(bold=True, color="C00000", name="Calibri", size=10)


TITULOS_PERIODOS = ["Tipo de periodo", "Número", "Fecha inicio", "Fecha fin", "Días del periodo",
                    "Días dentro del mes", "Mes asignado por ContpaqI", "¿Incluido?", "Base",
                    "ISN según ContpaqI", "ISN calculado", "Diferencia"]


def _escribir_tabla_de_periodos(hoja, df_filas: pd.DataFrame, criterio: str) -> tuple[int, int]:
    """Una fila por periodo considerado. Devuelve (primera_fila, última_fila).

    Los periodos que tocan el mes pero quedan fuera con el criterio elegido van
    en gris con 'No': así se ve de dónde sale la diferencia 28/35.
    """
    for columna, titulo in enumerate(TITULOS_PERIODOS, start=1):
        estilizar_encabezado(hoja.cell(row=FILA_ENCABEZADO_PERIODOS, column=columna, value=titulo),
                             ajustar_texto=True)
    hoja.row_dimensions[FILA_ENCABEZADO_PERIODOS].height = 32
    primera = FILA_ENCABEZADO_PERIODOS + 1
    fila = primera
    for numero, p in enumerate(df_filas.itertuples(index=False), start=1):
        factor = p.Factor if criterio == CRITERIO_PROPORCIONAL else 1.0
        base, isn = round(p.BaseCompleta * factor, 2), round(p.IsnContpaqi * factor, 2)
        incluido = SI if p.Incluido else NO
        color = color_de_banda(numero) if p.Incluido else "E7E6E6"
        valores = [p.NombreTipoPeriodo, int(p.Numero), p.FechaInicio.to_pydatetime(), p.FechaFin.to_pydatetime(),
                   int(p.DiasPeriodo), int(p.DiasEnMes), None if pd.isna(p.Mes) else int(p.Mes), incluido,
                   base, isn, f"=ROUND(I{fila}*{CELDA_TASA},2)", f"=K{fila}-J{fila}"]
        formatos = [None, None, "dd/mm/yyyy", "dd/mm/yyyy", None, None, None, None,
                    FORMATO_IMPORTE, FORMATO_IMPORTE, FORMATO_IMPORTE, FORMATO_IMPORTE]
        _escribir_celdas(hoja, fila, valores, color, formatos,
                         color_texto=None if p.Incluido else "7F7F7F")
        fila += 1
    return primera, fila - 1


def _escribir_bloque_de_resultados(hoja, primera: int, ultima: int, criterio: str, filas_base: int,
                                   resumenes: dict[str, ResumenDeCriterio], fila_inicio: int,
                                   detalle_conceptos_isn: pd.DataFrame) -> int:
    """Bloque final: días, base del mes (SUMIF a la hoja 2), ISN ContpaqI y comparación de criterios."""
    rango_incluido = f"$H${primera}:$H${ultima}"
    columna_dias = "F" if criterio == CRITERIO_PROPORCIONAL else "E"
    base_mes = (f"=SUMIF('{NOMBRE_HOJA_BASE}'!$D$2:$D${filas_base + 1},\"{SI}\","
                f"'{NOMBRE_HOJA_BASE}'!$C$2:$C${filas_base + 1})")
    lineas = [
        ("Días totales considerados", f'=SUMIF({rango_incluido},"{SI}",{columna_dias}{primera}:{columna_dias}{ultima})', "0"),
        ("Base del mes", base_mes, FORMATO_IMPORTE),
        ("ISN según ContpaqI", f'=SUMIF({rango_incluido},"{SI}",J{primera}:J{ultima})', FORMATO_IMPORTE),
    ]
    fila = fila_inicio
    posiciones = {}
    for etiqueta, formula, formato in lineas:
        hoja.cell(row=fila, column=1, value=etiqueta).font = Font(bold=True, name="Calibri", size=10)
        celda = hoja.cell(row=fila, column=2, value=formula)
        celda.number_format, celda.font = formato, Font(bold=True, name="Calibri", size=10)
        posiciones[etiqueta] = fila
        fila += 1
    # Redondeo UNA sola vez sobre la base mensual (ContpaqI redondea por empleado y periodo).
    hoja.cell(row=fila, column=1, value="ISN calculado sobre la base mensual").font = Font(
        bold=True, name="Calibri", size=10)
    celda = hoja.cell(row=fila, column=2, value=f"=ROUND(B{posiciones['Base del mes']}*{CELDA_TASA},2)")
    celda.number_format, celda.font = FORMATO_IMPORTE, Font(bold=True, name="Calibri", size=10)
    fila_calculado = fila
    fila += 1
    hoja.cell(row=fila, column=1, value="Diferencia (calculado - ContpaqI)").font = Font(
        bold=True, name="Calibri", size=10)
    celda = hoja.cell(row=fila, column=2, value=f"=B{fila_calculado}-B{posiciones['ISN según ContpaqI']}")
    celda.number_format, celda.font = FORMATO_IMPORTE, Font(bold=True, name="Calibri", size=10)
    fila_siguiente = _escribir_tabla_comparativa(hoja, fila + 2, criterio, resumenes)
    return _escribir_bloque_de_conceptos_de_isn(
        hoja, fila_siguiente + 1, detalle_conceptos_isn, f"$B${posiciones['Base del mes']}")


def _escribir_tabla_comparativa(hoja, fila_inicial: int, criterio_elegido: str,
                                resumenes: dict[str, ResumenDeCriterio]) -> int:
    """Base e ISN bajo cada criterio, para explicar la discrepancia."""
    titulos = ["Comparación de criterios", "Días", "Base", "ISN ContpaqI", "ISN calculado"]
    for columna, titulo in enumerate(titulos, start=1):
        estilizar_encabezado(hoja.cell(row=fila_inicial, column=columna, value=titulo), ajustar_texto=True)
    fila = fila_inicial + 1
    for criterio, resumen in resumenes.items():
        nombre = NOMBRES_DE_CRITERIO_DEL_ISN[criterio] + (" (elegido)" if criterio == criterio_elegido else "")
        _escribir_celdas(hoja, fila, [nombre, resumen.dias, resumen.base, resumen.isn_contpaqi,
                                      f"=ROUND(C{fila}*{CELDA_TASA},2)"],
                         FONDO_TOTAL if criterio == criterio_elegido else "FFFFFF",
                         [None, "0", FORMATO_IMPORTE, FORMATO_IMPORTE, FORMATO_IMPORTE])
        fila += 1
    return fila


def _escribir_bloque_de_conceptos_de_isn(hoja, fila_inicial: int, detalle: pd.DataFrame, celda_base_del_mes: str) -> int:
    """Bloque "Conceptos de ISN en ContpaqI": una fila por concepto y su suma.

    La tasa implícita de cada concepto es importe / base del mes; la suma de tasas es la que
    ContpaqI realmente aplicó. Si no es la tasa de la celda amarilla, el reporte lo avisa arriba.
    """
    titulos = ["Conceptos de ISN en ContpaqI", "Número", "Tasa implícita", "Importe"]
    for columna, titulo in enumerate(titulos, start=1):
        estilizar_encabezado(hoja.cell(row=fila_inicial, column=columna, value=titulo), ajustar_texto=True)
    formatos = [None, None, "0.00%", FORMATO_IMPORTE]
    fila = fila_inicial + 1
    if detalle.empty:
        _escribir_celdas(hoja, fila, ["(ContpaqI no tiene conceptos de ISN con importe)", None, None, None], "FFFFFF")
        return fila + 1
    primera = fila
    for numero, concepto in enumerate(detalle.itertuples(index=False), start=1):
        _escribir_celdas(hoja, fila, [concepto.DescripcionConcepto, int(concepto.NumeroConcepto),
                                      f"=IF({celda_base_del_mes}=0,0,D{fila}/{celda_base_del_mes})",
                                      round(float(concepto.ImporteMes), 2)],
                         color_de_banda(numero), formatos)
        fila += 1
    _escribir_celdas(hoja, fila, ["Suma de conceptos de ISN", None, f"=SUM(C{primera}:C{fila - 1})",
                                  f"=SUM(D{primera}:D{fila - 1})"], FONDO_TOTAL, formatos, negrita=True)
    return fila + 1


def _agrupar_base_por_concepto(movimientos_ponderados: pd.DataFrame) -> pd.DataFrame:
    """Percepciones del mes por concepto: NumeroConcepto, DescripcionConcepto, ImporteMes."""
    percepciones = movimientos_ponderados[movimientos_ponderados["TipoConcepto"] == "P"]
    agrupado = (percepciones.groupby(["NumeroConcepto", "DescripcionConcepto"], as_index=False)["ImporteMes"]
                .sum().sort_values("NumeroConcepto"))
    return agrupado[agrupado["ImporteMes"].round(2) != 0]


def _escribir_hoja_base_por_concepto(libro: Workbook, base_por_concepto: pd.DataFrame) -> int:
    """Hoja 2: la columna '¿Grava ISN?' alimenta la base del mes vía SUMIF. Devuelve filas de datos."""
    hoja = libro.create_sheet(NOMBRE_HOJA_BASE)
    for columna, titulo in enumerate(["Número", "Descripción", "Importe del mes", "¿Grava ISN?"], start=1):
        estilizar_encabezado(hoja.cell(row=1, column=columna, value=titulo))
    for numero, fila in enumerate(base_por_concepto.itertuples(index=False), start=1):
        _escribir_celdas(hoja, numero + 1, [int(fila.NumeroConcepto), fila.DescripcionConcepto,
                                            round(float(fila.ImporteMes), 2), SI],
                         color_de_banda(numero), [None, None, FORMATO_IMPORTE, None])
    cantidad = len(base_por_concepto)
    # Por default todo grava; el usuario pone 'No' en los exentos sin tocar código.
    validacion = DataValidation(type="list", formula1=f'"{SI},{NO}"', allow_blank=False)
    hoja.add_data_validation(validacion)
    validacion.add(f"D2:D{max(cantidad + 1, 2)}")
    hoja.freeze_panes = "A2"
    ajustar_ancho_automatico(hoja)
    return cantidad


def _filas_por_empleado(movimientos_ponderados: pd.DataFrame, df_empleados: pd.DataFrame) -> list[dict]:
    """Base e ISN de cada trabajador con sus datos de catálogo, ordenados por código."""
    es_percepcion = movimientos_ponderados["TipoConcepto"] == "P"
    base = movimientos_ponderados[es_percepcion].groupby("IdEmpleado")["ImporteMes"].sum()
    isn = movimientos_ponderados[_renglones_de_isn(movimientos_ponderados)].groupby("IdEmpleado")["ImporteMes"].sum()
    por_empleado = pd.concat([base.rename("Base"), isn.rename("Isn")], axis=1).fillna(0.0)
    catalogo = df_empleados.set_index("IdEmpleado")
    filas = []
    for id_empleado, fila in por_empleado.iterrows():
        datos = {"id": id_empleado, "codigo": f"ID {id_empleado}", "nombre": "(sin datos en el catálogo)",
                 "departamento": "", "entidad": None, "base": fila["Base"], "isn": fila["Isn"]}
        if id_empleado in catalogo.index:
            e = catalogo.loc[id_empleado]
            datos.update(codigo=e["Codigo"], nombre=e["Nombre"], departamento=e["Departamento"],
                         entidad=e.get("Entidad"))
        filas.append(datos)
    return sorted(filas, key=lambda f: str(f["codigo"]))


def _textos_de_fechas_de_pago(recibos: pd.DataFrame) -> dict:
    """{IdEmpleado: '06/11/2026, 13/11/2026'}."""
    return {id_empleado: ", ".join(formatear_fecha_numerica(f)
                                   for f in sorted(pd.to_datetime(suyos["FechaPago"]).unique()))
            for id_empleado, suyos in recibos.groupby("IdEmpleado")}


def _escribir_hoja_por_empleado(libro: Workbook, movimientos_ponderados: pd.DataFrame,
                                df_empleados: pd.DataFrame, fechas_de_pago: dict | None = None):
    """Hoja 3: una fila por trabajador. En rojo quien no es de la entidad del ISN.

    fechas_de_pago (solo con el criterio por fecha de pago) agrega la columna con sus fechas.
    """
    hoja = libro.create_sheet(NOMBRE_HOJA_EMPLEADOS)
    titulos = ["Código", "Nombre", "Departamento", "Entidad", "Base del mes (todas las percepciones)",
               "ISN según ContpaqI", "ISN calculado"]
    if fechas_de_pago is not None:
        titulos.append("Fechas de pago")
    for columna, titulo in enumerate(titulos, start=1):
        estilizar_encabezado(hoja.cell(row=1, column=columna, value=titulo), ajustar_texto=True)
    hoja.row_dimensions[1].height = 32

    filas = _filas_por_empleado(movimientos_ponderados, df_empleados)
    for numero, datos in enumerate(filas, start=1):
        fila_excel = numero + 1
        valores = [datos["codigo"], datos["nombre"], datos["departamento"], datos["entidad"],
                   round(float(datos["base"]), 2), round(float(datos["isn"]), 2),
                   f"=ROUND(E{fila_excel}*'{NOMBRE_HOJA_ISN}'!{CELDA_TASA},2)"]
        formatos = [None, None, None, None, FORMATO_IMPORTE, FORMATO_IMPORTE, FORMATO_IMPORTE]
        if fechas_de_pago is not None:
            valores.append(fechas_de_pago.get(datos["id"], ""))
            formatos.append(None)
        color = ROJO_CLARO if es_otra_entidad(datos["entidad"]) else color_de_banda(numero)
        _escribir_celdas(hoja, fila_excel, valores, color, formatos)
    ultima = len(filas) + 1
    fila_total = ultima + 2
    hoja.cell(row=fila_total, column=2, value="TOTAL").font = Font(bold=True, name="Calibri", size=10)
    for columna in (5, 6, 7):
        letra = get_column_letter(columna)
        celda = hoja.cell(row=fila_total, column=columna, value=f"=SUBTOTAL(9,{letra}2:{letra}{ultima})")
        estilizar_celda_de_datos(celda, FONDO_TOTAL, negrita=True, formato_numero=FORMATO_IMPORTE)
    hoja.auto_filter.ref = f"A1:{get_column_letter(len(titulos))}{ultima}"
    hoja.freeze_panes = "C2"
    ajustar_ancho_automatico(hoja, ancho_maximo=40)
    return len(filas)


def _filas_para_tabla_de_periodos(df_asignados: pd.DataFrame, base_isn: pd.DataFrame) -> pd.DataFrame:
    unidos = df_asignados.merge(base_isn, on="IdPeriodo", how="left").fillna(
        {"BaseCompleta": 0.0, "IsnContpaqi": 0.0})
    return unidos.sort_values(["FechaInicio", "IdTipoPeriodo"])


def _decidir_tasa_inicial(opciones: dict) -> float:
    """Tasa (en %) que arranca en la celda amarilla: la que pide el usuario o, si no, la de Jalisco (3%)."""
    if opciones.get("tasa_isn") is not None:
        return float(opciones["tasa_isn"])
    return TASA_ISN_POR_OMISION_PORCENTAJE


def construir_libro_isn(df_periodos: pd.DataFrame, df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                        encabezado: EncabezadoIsn, opciones: dict, ruta_salida: str,
                        pagado: PagadoEnElMes | None = None) -> ResultadoReporte:
    """Arma el .xlsx de ISN a partir de DataFrames (no toca la BD).

    df_periodos: periodos que tocan el mes (columnas de consultar_periodos_que_tocan_el_mes).
    df_movimientos: movimientos de esos periodos (columnas de COLUMNAS_MOVIMIENTOS).
    opciones: criterio (CRITERIO_*), tasa_isn (% opcional; si falta, 3% de Jalisco),
    ruta_logo (opcional; si no existe o está dañado el reporte sale sin logo).
    pagado: recibos pagados en el mes; sin él no existe el criterio por fecha de pago.
    """
    hay_pagos = pagado is not None and not pagado.periodos.empty
    criterio = opciones.get("criterio") or (CRITERIO_FECHA_PAGO if pagado is not None else CRITERIO_FECHA_FIN)
    advertencias: list[str] = []
    if criterio == CRITERIO_FECHA_PAGO:
        if not hay_pagos:
            raise ValueError("No hay recibos de nómina timbrados con fecha de pago en ese mes.")
    elif df_periodos.empty:
        raise ValueError("No hay periodos que toquen ese mes con los tipos de periodo elegidos.")
    if criterio == CRITERIO_MES_CONTPAQI and df_periodos["Mes"].isna().all():
        raise ValueError("Este esquema no tiene la columna 'mes' en los periodos; elige otro criterio.")

    resumenes_por_periodo = calcular_base_e_isn_por_periodo(df_movimientos)
    resumenes = {}
    if hay_pagos:
        asignados_por_pago, base_por_pago = preparar_periodos_pagados(
            df_periodos, df_movimientos, pagado, encabezado.ejercicio, encabezado.mes)
        resumenes[CRITERIO_FECHA_PAGO] = _resumir_asignados(CRITERIO_FECHA_PAGO, asignados_por_pago, base_por_pago)
    if not df_periodos.empty:
        resumenes.update(
            {c: resumir_criterio(df_periodos, resumenes_por_periodo, encabezado.ejercicio, encabezado.mes, c)
             for c in NOMBRES_DE_CRITERIO
             if not (c == CRITERIO_MES_CONTPAQI and df_periodos["Mes"].isna().all())})

    if criterio == CRITERIO_FECHA_PAGO:
        asignados, base_de_la_tabla, movimientos = asignados_por_pago, base_por_pago, pagado.movimientos
    else:
        asignados = asignar_periodos_al_mes(df_periodos, encabezado.ejercicio, encabezado.mes, criterio)
        base_de_la_tabla, movimientos = resumenes_por_periodo, df_movimientos
    ponderados = ponderar_movimientos_por_factor(movimientos, asignados)

    tasa = _decidir_tasa_inicial(opciones)
    elegido = resumenes[criterio]
    advertencias += advertir_si_la_tasa_no_coincide(elegido.isn_contpaqi, elegido.base, tasa)
    advertencias += describir_otras_entidades(ponderados, df_empleados)
    if criterio == CRITERIO_FECHA_PAGO:
        advertencias += pagado.advertencias
    visibles = list(advertencias)
    if asignados[asignados["Incluido"]]["IdTipoPeriodo"].nunique() > 1:
        advertencias.append("Hay varios tipos de periodo incluidos: los 'días totales' suman los días de todos "
                            "ellos (no es un solo calendario).")

    base_por_concepto = _agrupar_base_por_concepto(ponderados)
    detalle_conceptos_isn = detallar_conceptos_de_isn(ponderados)

    libro = Workbook()
    hoja = libro.active
    hoja.title = NOMBRE_HOJA_ISN
    _escribir_titulos_de_hoja_isn(hoja, encabezado, criterio, tasa, opciones.get("ruta_logo"))
    _escribir_advertencia_visible(hoja, visibles or advertencias[:1])
    filas = _filas_para_tabla_de_periodos(asignados, base_de_la_tabla)
    primera, ultima = _escribir_tabla_de_periodos(hoja, filas, criterio)
    filas_base = len(base_por_concepto)
    _escribir_bloque_de_resultados(hoja, primera, ultima, criterio, max(filas_base, 1), resumenes, ultima + 2,
                                   detalle_conceptos_isn)
    ajustar_ancho_automatico(hoja, ancho_maximo=40, fila_inicial=FILA_ENCABEZADO_PERIODOS)
    hoja.column_dimensions["A"].width = 52
    hoja.freeze_panes = f"A{FILA_ENCABEZADO_PERIODOS + 1}"

    _escribir_hoja_base_por_concepto(libro, base_por_concepto)
    fechas_de_pago = _textos_de_fechas_de_pago(pagado.recibos) if criterio == CRITERIO_FECHA_PAGO else None
    trabajadores = _escribir_hoja_por_empleado(libro, ponderados, df_empleados, fechas_de_pago)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    resumen = [f"Criterio: {NOMBRES_DE_CRITERIO_DEL_ISN[criterio]}", f"Días considerados: {elegido.dias}",
               f"Base del mes: ${elegido.base:,.2f}", f"ISN según ContpaqI: ${elegido.isn_contpaqi:,.2f}",
               f"Tasa usada: {tasa:.2f}%", f"ISN calculado: ${round(elegido.base * tasa / 100, 2):,.2f}"]
    efectiva = calcular_tasa_efectiva_porcentaje(elegido.isn_contpaqi, elegido.base)
    if efectiva is not None:
        resumen.append(f"Tasa efectiva de ContpaqI: {efectiva:.2f}%")
        resumen.append(f"Diferencia (ISN calculado - ISN ContpaqI): "
                       f"{formatear_pesos(round(elegido.base * tasa / 100, 2) - elegido.isn_contpaqi)}")
    return ResultadoReporte(filas_exportadas=len(filas), trabajadores=trabajadores,
                            resumen=resumen, advertencias=advertencias)


# ──────────────────────────────────────────────
# 3. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def _consultar_pagado_en_el_mes(conexion, esquema: EsquemaNominas, ejercicio: int, mes: int,
                                ids_empleado: set | None) -> PagadoEnElMes:
    """Trae los recibos pagados en el mes y sus movimientos, de TODOS los tipos de periodo.

    No se filtra por tipo de periodo: un finiquito o una nómina extraordinaria pagada en el mes
    también causa el impuesto. ids_empleado limita a los departamentos elegidos (None = todos).
    """
    primer_dia, ultimo_dia = calcular_limites_del_mes(ejercicio, mes)
    del_mes = consultar_periodos_que_tocan_el_mes(conexion, esquema, ejercicio, mes)
    terminan_en_el_mes = [int(i) for i, fin in zip(del_mes["IdPeriodo"], del_mes["FechaFin"])
                          if primer_dia <= fin.date() <= ultimo_dia]
    recibos = cfdi_nomina.consultar_recibos(conexion, esquema, ejercicio, mes, terminan_en_el_mes)
    if ids_empleado is not None:
        recibos = recibos[recibos["IdEmpleado"].isin(ids_empleado)]
    pagados = cfdi_nomina.recibos_pagados_en_el_mes(recibos, ejercicio, mes)
    ids_pagados = sorted(int(i) for i in pagados["IdPeriodo"].unique())
    movimientos, advertencias = consultar_movimientos(
        conexion, esquema, sorted(set(ids_pagados) | set(terminan_en_el_mes)))
    if ids_empleado is not None:
        movimientos = movimientos[movimientos["IdEmpleado"].isin(ids_empleado)]
    advertencias += cfdi_nomina.describir_recibos_repetidos(recibos, pagados)
    advertencias += cfdi_nomina.describir_percepciones_sin_timbrar(movimientos, recibos, terminan_en_el_mes)
    return PagadoEnElMes(consultar_periodos_por_ids(conexion, esquema, ids_pagados),
                         cfdi_nomina.movimientos_de_los_recibos(movimientos, pagados), pagados, advertencias)


def generar_isn_mensual(datos_conexion: DatosConexion, base_de_datos: str,
                        ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """opciones: ejercicio, mes (obligatorios); ids_tipos_periodo (lista, opcional = todos),
    criterio (CRITERIO_*; por omisión la fecha de pago), tasa_isn (% opcional, default 3),
    ids_departamento (lista, opcional), nombre_empresa y ruta_logo (opcionales; los llena la GUI)."""
    if opciones.get("ejercicio") is None or opciones.get("mes") is None:
        raise ValueError("Falta elegir el ejercicio y el mes del ISN.")
    ejercicio, mes = int(opciones["ejercicio"]), int(opciones["mes"])
    opciones = {**opciones, "criterio": opciones.get("criterio") or CRITERIO_FECHA_PAGO}

    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        esquema = EsquemaNominas.descubrir(conexion)
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        # Solo los empleados de los departamentos elegidos entran al ISN.
        ids_empleado = set(empleados["IdEmpleado"]) if opciones.get("ids_departamento") else None
        pagado = None
        if esquema.tabla_opcional("recibos"):
            pagado = _consultar_pagado_en_el_mes(conexion, esquema, ejercicio, mes, ids_empleado)
        elif opciones["criterio"] == CRITERIO_FECHA_PAGO:
            raise ValueError("Esta base no tiene la tabla de recibos timbrados (nom10043); elige otro criterio.")
        periodos = consultar_periodos_que_tocan_el_mes(conexion, esquema, ejercicio, mes,
                                                       opciones.get("ids_tipos_periodo"))
        movimientos, advertencias_movimientos = consultar_movimientos(
            conexion, esquema, [int(i) for i in periodos["IdPeriodo"]])
        empresa = opciones.get("nombre_empresa") or obtener_nombre_empresa(conexion, base_de_datos)
    finally:
        conexion.close()

    if ids_empleado is not None:
        movimientos = movimientos[movimientos["IdEmpleado"].isin(ids_empleado)]
    resultado = construir_libro_isn(periodos, movimientos, empleados,
                                    EncabezadoIsn(empresa, ejercicio, mes), opciones, ruta_salida, pagado)
    resultado.advertencias = list(dict.fromkeys(advertencias_movimientos + resultado.advertencias))
    return resultado
