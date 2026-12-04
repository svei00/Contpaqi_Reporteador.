"""Reporte: Comparativo de dos periodos (A contra B) por trabajador y por concepto.

Sirve para auditar la nómina antes de timbrar: "¿por qué subió el neto de esta
semana?", "¿quién entró o salió entre un periodo y otro?", "¿apareció un concepto que
antes no estaba?".

Estructura del archivo (para depurar sin contexto previo):
  1. Preparación (funciones puras): importes por trabajador y por concepto de cada periodo.
  2. Escritura de las hojas: "Resumen por concepto", "Por trabajador", "Detalle trabajador-concepto".
  3. construir_libro_comparativo_periodos(): une todo SIN base de datos.
  4. generar_comparativo_periodos(): consulta la BD y llama al constructor.

Qué se resalta en rojo claro:
  * Variaciones mayores al UMBRAL (celda amarilla editable; regla de formato condicional,
    así que al cambiar el umbral en Excel el resaltado se recalcula solo).
  * Trabajadores que están en un periodo y no en el otro ("Alta" / "Baja" entre periodos).
  * Conceptos que aparecen o desaparecen entre los dos periodos.

opciones que lee este generador:
  id_periodo_a, id_periodo_b (obligatorios; del mismo tipo de periodo) · umbral_porcentaje (default 20)
  ids_departamento (lista, opcional) · nombre_empresa · ruta_logo
"""

import datetime
from dataclasses import dataclass

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from acceso_datos.conexion import DatosConexion
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.estilos_excel import relleno_solido
from exportacion.formato_fechas import formatear_fecha_con_mes_abreviado
from exportacion.tabla_reporte import (
    ROJO_CLARO, ColumnaDeTabla, GrupoDeFilas, escribir_encabezado_del_reporte, escribir_nota,
    escribir_parametro_editable, escribir_tabla_completa)
from reportes.catalogos_nomina import leer_periodo_por_id
from reportes.datasets.contexto_de_generacion import (
    conexion_con_esquema, nombre_de_empresa_para_encabezado, opciones_con_nombre_de_empresa)
from reportes.datasets.empleados import consultar_empleados
from reportes.datasets.movimientos import consultar_movimientos
from reportes.datasets.neto_empleados import (
    CLASE_DEDUCCION, CLASE_INFORMATIVO, CLASE_OBLIGACION, CLASE_PERCEPCION, agregar_clase_de_concepto,
    calcular_neto_por_empleado)
from reportes.registro import ResultadoReporte

HOJA_CONCEPTOS = "Resumen por concepto"
HOJA_TRABAJADORES = "Por trabajador"
HOJA_DETALLE = "Detalle trabajador-concepto"
FILA_ENCABEZADO_TABLA = 6
FILA_UMBRAL = 5
UMBRAL_POR_OMISION_PORCENTAJE = 20.0

SITUACION_ALTA = "Alta"
SITUACION_BAJA = "Baja"
SITUACION_EN_AMBOS = "En ambos"
NOMBRE_DE_CLASE = {CLASE_PERCEPCION: "Percepción", CLASE_DEDUCCION: "Deducción",
                   CLASE_INFORMATIVO: "Informativo", CLASE_OBLIGACION: "Obligación"}
ORDEN_DE_CLASE = [CLASE_PERCEPCION, CLASE_DEDUCCION, CLASE_INFORMATIVO, CLASE_OBLIGACION]


@dataclass(frozen=True)
class PeriodoComparado:
    id_periodo: int
    etiqueta: str          # texto largo para el encabezado: "Semanal 47/2026 (21/Nov/2026 al 27/Nov/2026)"
    etiqueta_corta: str    # para títulos de columna: "Per. 47/2026"


# ──────────────────────────────────────────────
# 1. PREPARACIÓN (funciones puras)
# ──────────────────────────────────────────────
def calcular_variacion_porcentual(importe_a: float, importe_b: float) -> float | None:
    """(B - A) / |A| como fracción (0.25 = +25 %); None si A es cero (no hay base contra qué comparar)."""
    if importe_a == 0:
        return None
    return (importe_b - importe_a) / abs(importe_a)


def supera_el_umbral(importe_a: float, importe_b: float, umbral_fraccion: float) -> bool:
    """Misma regla del formato condicional de Excel, para el conteo del log y las pruebas."""
    variacion = calcular_variacion_porcentual(importe_a, importe_b)
    return variacion is not None and abs(variacion) > umbral_fraccion


def _movimientos_del_periodo(df_movimientos: pd.DataFrame, id_periodo: int) -> pd.DataFrame:
    return df_movimientos[df_movimientos["IdPeriodo"] == id_periodo]


def comparar_trabajadores(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                          id_periodo_a: int, id_periodo_b: int) -> tuple[pd.DataFrame, int]:
    """Una fila por trabajador que aparezca en A o en B.

    Columnas: Codigo, Nombre, Departamento, Situacion, PercepcionesA/B, NetoA/B.
    Devuelve también cuántos trabajadores con movimientos no están en el catálogo de empleados.
    """
    netos_a = calcular_neto_por_empleado(_movimientos_del_periodo(df_movimientos, id_periodo_a))
    netos_b = calcular_neto_por_empleado(_movimientos_del_periodo(df_movimientos, id_periodo_b))
    unidos = netos_a.merge(netos_b, on="IdEmpleado", how="outer", suffixes=("A", "B"), indicator=True)
    unidos["Situacion"] = unidos["_merge"].map({"both": SITUACION_EN_AMBOS, "left_only": SITUACION_BAJA,
                                                "right_only": SITUACION_ALTA})
    for columna in ("PercepcionesA", "PercepcionesB", "NetoA", "NetoB"):
        unidos[columna] = unidos[columna].fillna(0.0)
    con_datos = unidos.merge(df_empleados[["IdEmpleado", "Codigo", "Nombre", "Departamento"]],
                             on="IdEmpleado", how="inner")
    sin_catalogo = len(unidos) - len(con_datos)
    columnas = ["IdEmpleado", "Codigo", "Nombre", "Departamento", "Situacion",
                "PercepcionesA", "PercepcionesB", "NetoA", "NetoB"]
    ordenados = con_datos.assign(_orden=con_datos["Codigo"].astype(str).str.zfill(12)).sort_values("_orden")
    return ordenados[columnas].reset_index(drop=True), sin_catalogo


def comparar_conceptos(df_movimientos: pd.DataFrame, id_periodo_a: int, id_periodo_b: int) -> pd.DataFrame:
    """Una fila por concepto con importe distinto de cero en A o en B.

    Columnas: IdConcepto, Clase, Numero, Descripcion, ImporteA, ImporteB, Observacion
    ('Concepto nuevo' si solo está en B; 'Ya no aparece' si solo estaba en A).
    """
    clasificados = agregar_clase_de_concepto(df_movimientos)
    clasificados = clasificados[clasificados["ClaseConcepto"].notna()]
    por_concepto = clasificados.pivot_table(index="IdConcepto", columns="IdPeriodo", values="Importe",
                                            aggfunc="sum", fill_value=0.0)
    for id_periodo in (id_periodo_a, id_periodo_b):
        if id_periodo not in por_concepto.columns:
            por_concepto[id_periodo] = 0.0
    catalogo = clasificados.drop_duplicates(subset=["IdConcepto"]).set_index("IdConcepto")
    filas = []
    for id_concepto, importes in por_concepto.iterrows():
        importe_a, importe_b = round(float(importes[id_periodo_a]), 2), round(float(importes[id_periodo_b]), 2)
        if importe_a == 0 and importe_b == 0:
            continue
        datos = catalogo.loc[id_concepto]
        filas.append({"IdConcepto": id_concepto, "Clase": datos["ClaseConcepto"],
                      "Numero": int(datos["NumeroConcepto"]), "Descripcion": str(datos["DescripcionConcepto"]),
                      "ImporteA": importe_a, "ImporteB": importe_b,
                      "Observacion": _observacion_de_concepto(importe_a, importe_b)})
    columnas = ["IdConcepto", "Clase", "Numero", "Descripcion", "ImporteA", "ImporteB", "Observacion"]
    resultado = pd.DataFrame(filas, columns=columnas)
    resultado["_orden_clase"] = resultado["Clase"].map({c: i for i, c in enumerate(ORDEN_DE_CLASE)})
    return resultado.sort_values(["_orden_clase", "Numero"]).drop(columns=["_orden_clase"]).reset_index(drop=True)


def _observacion_de_concepto(importe_a: float, importe_b: float) -> str:
    if importe_a == 0:
        return "Concepto nuevo"
    if importe_b == 0:
        return "Ya no aparece"
    return ""


def comparar_detalle(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                     id_periodo_a: int, id_periodo_b: int) -> pd.DataFrame:
    """Una fila por trabajador x concepto con importe en A o en B (lo que explica cada diferencia)."""
    clasificados = agregar_clase_de_concepto(df_movimientos)
    clasificados = clasificados[clasificados["ClaseConcepto"].notna()]
    pivote = clasificados.pivot_table(index=["IdEmpleado", "IdConcepto"], columns="IdPeriodo", values="Importe",
                                      aggfunc="sum", fill_value=0.0)
    for id_periodo in (id_periodo_a, id_periodo_b):
        if id_periodo not in pivote.columns:
            pivote[id_periodo] = 0.0
    detalle = pivote[[id_periodo_a, id_periodo_b]].round(2).reset_index()
    detalle.columns = ["IdEmpleado", "IdConcepto", "ImporteA", "ImporteB"]
    detalle = detalle[(detalle["ImporteA"] != 0) | (detalle["ImporteB"] != 0)]
    conceptos = clasificados.drop_duplicates(subset=["IdConcepto"])[
        ["IdConcepto", "ClaseConcepto", "NumeroConcepto", "DescripcionConcepto"]]
    detalle = (detalle.merge(conceptos, on="IdConcepto")
                      .merge(df_empleados[["IdEmpleado", "Codigo", "Nombre"]], on="IdEmpleado"))
    detalle["_orden_codigo"] = detalle["Codigo"].astype(str).str.zfill(12)
    return (detalle.sort_values(["_orden_codigo", "NumeroConcepto"]).drop(columns=["_orden_codigo"])
                   .reset_index(drop=True))


# ──────────────────────────────────────────────
# 2. ESCRITURA DE HOJAS
# ──────────────────────────────────────────────
FORMULA_DIFERENCIA = "={b}{{fila}}-{a}{{fila}}"
FORMULA_VARIACION = '=IF({a}{{fila}}=0,"",({b}{{fila}}-{a}{{fila}})/ABS({a}{{fila}}))'


def _columnas_de_comparacion(titulo_base: str, letra_a: str, letra_b: str) -> list[ColumnaDeTabla]:
    """Cuatro columnas: importe A, importe B, diferencia y % de variación (con sus fórmulas de total)."""
    diferencia = FORMULA_DIFERENCIA.format(a=letra_a, b=letra_b)
    variacion = FORMULA_VARIACION.format(a=letra_a, b=letra_b)
    return [ColumnaDeTabla(f"{titulo_base} A", 15, "importe", suma_en_totales=True),
            ColumnaDeTabla(f"{titulo_base} B", 15, "importe", suma_en_totales=True),
            ColumnaDeTabla("Diferencia", 15, "importe", formula_en_totales=diferencia),
            ColumnaDeTabla("% variación", 12, "porcentaje", formula_en_totales=variacion)]


def _con_titulos_de_periodo(columnas: list[ColumnaDeTabla], titulo_base: str, a: PeriodoComparado,
                            b: PeriodoComparado) -> list[ColumnaDeTabla]:
    columnas[0].titulo = f"{titulo_base} {a.etiqueta_corta}"
    columnas[1].titulo = f"{titulo_base} {b.etiqueta_corta}"
    return columnas


def _poner_formulas_de_fila(filas: list[list], posiciones_pares: list[tuple[int, int, int, int]]):
    """Agrega en cada fila las fórmulas de diferencia y % en las posiciones (a, b, diferencia, %) dadas."""
    for fila in filas:
        for indice_a, indice_b, indice_dif, indice_pct in posiciones_pares:
            letra_a, letra_b = get_column_letter(indice_a + 1), get_column_letter(indice_b + 1)
            fila[indice_dif] = FORMULA_DIFERENCIA.format(a=letra_a, b=letra_b)
            fila[indice_pct] = FORMULA_VARIACION.format(a=letra_a, b=letra_b)


def _agregar_resaltado_por_umbral(hoja, rango: str, celda_porcentaje_primera_fila: str, celda_umbral: str):
    """Formato condicional: rojo claro si |% variación| > umbral (regla viva: sigue al umbral de la hoja)."""
    formula = f"AND(ISNUMBER({celda_porcentaje_primera_fila}),ABS({celda_porcentaje_primera_fila})>{celda_umbral})"
    relleno = PatternFill(start_color=ROJO_CLARO, end_color=ROJO_CLARO, fill_type="solid")
    hoja.conditional_formatting.add(rango, FormulaRule(formula=[formula], fill=relleno))


def _escribir_umbral(hoja, columna_etiqueta: int, valor, es_editable: bool) -> str:
    return escribir_parametro_editable(hoja, FILA_UMBRAL, columna_etiqueta, "Umbral de variación:", valor,
                                       formato="porcentaje", editable=es_editable)


def _resaltar_celdas_que_coinciden(hoja, ubicacion, columna: int, textos: set[str]):
    for fila in ubicacion.filas_de_datos:
        celda = hoja.cell(row=fila, column=columna)
        if celda.value in textos:
            celda.fill = relleno_solido(ROJO_CLARO)


def _escribir_hoja_conceptos(hoja, opciones: dict, a: PeriodoComparado, b: PeriodoComparado,
                             df_conceptos: pd.DataFrame, umbral_fraccion: float) -> str:
    """Devuelve la referencia de la celda del umbral (las otras hojas la leen de aquí)."""
    escribir_encabezado_del_reporte(hoja, opciones, "Comparativo de periodos — por concepto",
                                    [f"A: {a.etiqueta}", f"B: {b.etiqueta}"])
    referencia_umbral = _escribir_umbral(hoja, 3, umbral_fraccion, es_editable=True)
    columnas = ([ColumnaDeTabla("Tipo", 13), ColumnaDeTabla("Número", 9, "entero"),
                 ColumnaDeTabla("Concepto", 34)]
                + _con_titulos_de_periodo(_columnas_de_comparacion("Importe", "D", "E"), "Importe", a, b)
                + [ColumnaDeTabla("Observación", 20)])
    filas = [[NOMBRE_DE_CLASE[f.Clase], f.Numero, f.Descripcion, f.ImporteA, f.ImporteB, None, None, f.Observacion]
             for f in df_conceptos.itertuples(index=False)]
    _poner_formulas_de_fila(filas, [(3, 4, 5, 6)])
    ubicacion = escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, columnas, [GrupoDeFilas(filas)], None,
                                        congelar_en=f"D{FILA_ENCABEZADO_TABLA + 1}")
    _resaltar_celdas_que_coinciden(hoja, ubicacion, 8, {"Concepto nuevo", "Ya no aparece"})
    if ubicacion.filas_de_datos:
        _agregar_resaltado_por_umbral(hoja, f"F{ubicacion.primera_fila_datos}:G{ubicacion.ultima_fila_cuerpo}",
                                      f"$G{ubicacion.primera_fila_datos}", referencia_umbral)
    return referencia_umbral


def _escribir_hoja_trabajadores(hoja, opciones: dict, a: PeriodoComparado, b: PeriodoComparado,
                                df_trabajadores: pd.DataFrame, referencia_umbral: str):
    escribir_encabezado_del_reporte(hoja, opciones, "Comparativo de periodos — por trabajador",
                                    [f"A: {a.etiqueta}", f"B: {b.etiqueta}"])
    _escribir_umbral(hoja, 2, f"='{HOJA_CONCEPTOS}'!{referencia_umbral}", es_editable=False)
    columnas = ([ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 32), ColumnaDeTabla("Departamento", 20),
                 ColumnaDeTabla("Situación", 12)]
                + _con_titulos_de_periodo(_columnas_de_comparacion("Percepciones", "E", "F"), "Percepciones", a, b)
                + _con_titulos_de_periodo(_columnas_de_comparacion("Neto", "I", "J"), "Neto", a, b))
    filas = [[f.Codigo, f.Nombre, f.Departamento, f.Situacion, f.PercepcionesA, f.PercepcionesB, None, None,
              f.NetoA, f.NetoB, None, None] for f in df_trabajadores.itertuples(index=False)]
    _poner_formulas_de_fila(filas, [(4, 5, 6, 7), (8, 9, 10, 11)])
    ubicacion = escribir_tabla_completa(
        hoja, FILA_ENCABEZADO_TABLA, columnas, [GrupoDeFilas(filas)],
        f"TOTAL — {len(filas)} trabajador" + ("" if len(filas) == 1 else "es"), congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}")
    _resaltar_celdas_que_coinciden(hoja, ubicacion, 4, {SITUACION_ALTA, SITUACION_BAJA})
    if ubicacion.filas_de_datos:
        primera, ultima = ubicacion.primera_fila_datos, ubicacion.ultima_fila_cuerpo
        _agregar_resaltado_por_umbral(hoja, f"G{primera}:H{ultima}", f"$H{primera}", "$C$5")
        _agregar_resaltado_por_umbral(hoja, f"K{primera}:L{ultima}", f"$L{primera}", "$C$5")


def _escribir_hoja_detalle(hoja, opciones: dict, a: PeriodoComparado, b: PeriodoComparado,
                           df_detalle: pd.DataFrame, referencia_umbral: str):
    escribir_encabezado_del_reporte(hoja, opciones, "Comparativo de periodos — detalle por trabajador y concepto",
                                    [f"A: {a.etiqueta}", f"B: {b.etiqueta}"])
    _escribir_umbral(hoja, 2, f"='{HOJA_CONCEPTOS}'!{referencia_umbral}", es_editable=False)
    columnas = ([ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 32), ColumnaDeTabla("Tipo", 13),
                 ColumnaDeTabla("Concepto", 34)]
                + _con_titulos_de_periodo(_columnas_de_comparacion("Importe", "E", "F"), "Importe", a, b))
    filas = [[f.Codigo, f.Nombre, NOMBRE_DE_CLASE[f.ClaseConcepto], f"{f.NumeroConcepto} {f.DescripcionConcepto}",
              f.ImporteA, f.ImporteB, None, None] for f in df_detalle.itertuples(index=False)]
    _poner_formulas_de_fila(filas, [(4, 5, 6, 7)])
    ubicacion = escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, columnas, [GrupoDeFilas(filas)], None,
                                        congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}")
    if ubicacion.filas_de_datos:
        _agregar_resaltado_por_umbral(hoja, f"G{ubicacion.primera_fila_datos}:H{ubicacion.ultima_fila_cuerpo}",
                                      f"$H{ubicacion.primera_fila_datos}", "$C$5")


# ──────────────────────────────────────────────
# 3. CONSTRUCTOR PRINCIPAL (sin base de datos)
# ──────────────────────────────────────────────
def _lineas_de_resumen_para_el_log(a: PeriodoComparado, b: PeriodoComparado, df_trabajadores: pd.DataFrame,
                                   df_conceptos: pd.DataFrame, umbral_fraccion: float) -> list[str]:
    altas = int((df_trabajadores["Situacion"] == SITUACION_ALTA).sum())
    bajas = int((df_trabajadores["Situacion"] == SITUACION_BAJA).sum())
    # Las altas y bajas ya se cuentan aparte; aquí solo quienes estuvieron en los dos periodos.
    sobre_umbral = sum(supera_el_umbral(f.NetoA, f.NetoB, umbral_fraccion)
                       for f in df_trabajadores.itertuples(index=False) if f.Situacion == SITUACION_EN_AMBOS)
    nuevos = int((df_conceptos["Observacion"] == "Concepto nuevo").sum())
    desaparecidos = int((df_conceptos["Observacion"] == "Ya no aparece").sum())
    neto_a, neto_b = df_trabajadores["NetoA"].sum(), df_trabajadores["NetoB"].sum()
    return [f"Neto {a.etiqueta_corta}: ${neto_a:,.2f}",
            f"Neto {b.etiqueta_corta}: ${neto_b:,.2f}  (diferencia ${neto_b - neto_a:,.2f})",
            f"Trabajadores que son Alta entre periodos: {altas} · Baja: {bajas}",
            f"Trabajadores con variación de neto mayor a {umbral_fraccion:.0%}: {sobre_umbral}",
            f"Conceptos nuevos: {nuevos} · que ya no aparecen: {desaparecidos}"]


def construir_libro_comparativo_periodos(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                                         periodo_a: PeriodoComparado, periodo_b: PeriodoComparado,
                                         ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Arma el .xlsx a partir de DataFrames (no toca la BD).

    df_movimientos: columnas de COLUMNAS_MOVIMIENTOS con los movimientos de AMBOS periodos
                    (la columna IdPeriodo dice a cuál pertenece cada fila).
    df_empleados:   columnas de COLUMNAS_EMPLEADOS.
    """
    if df_movimientos.empty:
        raise ValueError("Ninguno de los dos periodos tiene movimientos. Verifica los periodos elegidos.")
    umbral_fraccion = float(opciones.get("umbral_porcentaje", UMBRAL_POR_OMISION_PORCENTAJE)) / 100

    df_trabajadores, sin_catalogo = comparar_trabajadores(
        df_movimientos, df_empleados, periodo_a.id_periodo, periodo_b.id_periodo)
    if df_trabajadores.empty:
        raise ValueError("Ningún empleado del filtro tiene movimientos en los periodos elegidos.")
    df_conceptos = comparar_conceptos(df_movimientos, periodo_a.id_periodo, periodo_b.id_periodo)
    ids_permitidos = set(df_trabajadores["IdEmpleado"])
    df_detalle = comparar_detalle(df_movimientos[df_movimientos["IdEmpleado"].isin(ids_permitidos)],
                                  df_empleados, periodo_a.id_periodo, periodo_b.id_periodo)

    libro = Workbook()
    hoja_conceptos = libro.active
    hoja_conceptos.title = HOJA_CONCEPTOS
    referencia_umbral = _escribir_hoja_conceptos(hoja_conceptos, opciones, periodo_a, periodo_b,
                                                 df_conceptos, umbral_fraccion)
    _escribir_hoja_trabajadores(libro.create_sheet(HOJA_TRABAJADORES), opciones, periodo_a, periodo_b,
                                df_trabajadores, referencia_umbral)
    _escribir_hoja_detalle(libro.create_sheet(HOJA_DETALLE), opciones, periodo_a, periodo_b, df_detalle,
                           referencia_umbral)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    advertencias = []
    if sin_catalogo:
        advertencias.append(f"{sin_catalogo} empleado(s) con movimientos no se encontraron en el catálogo de "
                            f"empleados (o quedaron fuera del filtro de departamentos) y no se incluyeron.")
    return ResultadoReporte(
        filas_exportadas=len(df_trabajadores), trabajadores=len(df_trabajadores),
        resumen=_lineas_de_resumen_para_el_log(periodo_a, periodo_b, df_trabajadores, df_conceptos, umbral_fraccion),
        advertencias=advertencias)


# ──────────────────────────────────────────────
# 4. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def _describir_periodo(periodo: dict) -> PeriodoComparado:
    """Texto de un periodo leído por catalogos_nomina.leer_periodo_por_id."""
    inicio = formatear_fecha_con_mes_abreviado(periodo["FechaInicio"])
    fin = formatear_fecha_con_mes_abreviado(periodo["FechaFin"])
    return PeriodoComparado(
        id_periodo=int(periodo["IdPeriodo"]),
        etiqueta=f"{periodo['NombreTipoPeriodo']} {periodo['Numero']}/{periodo['Ejercicio']} ({inicio} al {fin})",
        etiqueta_corta=f"Per. {periodo['Numero']}/{periodo['Ejercicio']}")


def generar_comparativo_periodos(datos_conexion: DatosConexion, base_de_datos: str,
                                 ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Consulta los dos periodos y arma el libro."""
    id_a, id_b = opciones.get("id_periodo_a"), opciones.get("id_periodo_b")
    if id_a is None or id_b is None:
        raise ValueError("Falta elegir los dos periodos (A y B) del comparativo.")
    if int(id_a) == int(id_b):
        raise ValueError("Los periodos A y B son el mismo; elige dos periodos distintos para compararlos.")

    with conexion_con_esquema(datos_conexion, base_de_datos) as (conexion, esquema):
        datos_a = leer_periodo_por_id(conexion, esquema, int(id_a))
        datos_b = leer_periodo_por_id(conexion, esquema, int(id_b))
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        movimientos, advertencias_movimientos = consultar_movimientos(conexion, esquema, [int(id_a), int(id_b)])
        nombre_empresa = nombre_de_empresa_para_encabezado(conexion, base_de_datos, opciones)

    resultado = construir_libro_comparativo_periodos(
        movimientos, empleados, _describir_periodo(datos_a), _describir_periodo(datos_b), ruta_salida,
        opciones_con_nombre_de_empresa(opciones, nombre_empresa))
    avisos_de_tipo = []
    if datos_a["IdTipoPeriodo"] != datos_b["IdTipoPeriodo"]:
        avisos_de_tipo.append(f"Los periodos son de tipos distintos ({datos_a['NombreTipoPeriodo']} y "
                              f"{datos_b['NombreTipoPeriodo']}); las diferencias pueden venir de la duración.")
    resultado.advertencias = avisos_de_tipo + advertencias_movimientos + resultado.advertencias
    return resultado
