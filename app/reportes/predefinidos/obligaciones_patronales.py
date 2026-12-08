"""Reporte: Obligaciones patronales y cuotas por rubro (IMSS, RCV/Infonavit, ISN).

Responde "¿cuánto tengo que pagar este periodo/mes por IMSS, Infonavit e ISN?" y sirve
para cruzar contra el SUA y para provisionar. Une dos fuentes de ContpaqI:
  * los conceptos de tipo O (cuotas patronales), y
  * las deducciones que son cuotas con terceros (IMSS obrero, retención de crédito Infonavit).
La clasificación en rubros vive en reportes/datasets/rubros_obligaciones.py.

Estructura del archivo (para depurar sin contexto previo):
  1. Preparación (funciones puras): resumen por concepto y matriz por trabajador.
  2. Escritura de hojas: "Resumen por rubro", "Por concepto", "Por trabajador".
  3. construir_libro_obligaciones_patronales(): une todo SIN base de datos.
  4. generar_obligaciones_patronales(): consulta la BD y llama al constructor.

opciones que lee este generador:
  cobertura / id_tipo_periodo / ejercicio / id_periodo / id_periodo_hasta / mes / criterio_mes
      -> las consume reportes.datasets.cobertura.resolver_periodos_de_cobertura
  ids_departamento (lista, opcional) · nombre_empresa · ruta_logo
"""

from dataclasses import dataclass

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from acceso_datos.conexion import DatosConexion
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.tabla_reporte import (
    ColumnaDeTabla, GrupoDeFilas, escribir_encabezado_del_reporte, escribir_tabla_completa)
from reportes.datasets.contexto_de_generacion import (
    CoberturaResuelta, conexion_con_esquema, describir_cobertura, nombre_de_empresa_para_encabezado,
    opciones_con_nombre_de_empresa, resolver_cobertura)
from reportes.datasets.empleados import consultar_empleados
from reportes.datasets.movimientos import consultar_movimientos
from reportes.datasets.rubros_obligaciones import (
    ORIGEN_PATRON, ORIGEN_TRABAJADOR, extraer_obligaciones, orden_de_rubro_y_origen, usar_el_desglose)
from reportes.registro import ResultadoReporte

HOJA_RESUMEN = "Resumen por rubro"
HOJA_POR_CONCEPTO = "Por concepto"
HOJA_POR_TRABAJADOR = "Por trabajador"
FILA_ENCABEZADO_TABLA = 6
COLUMNAS_RESUMEN_POR_CONCEPTO = ["Rubro", "Origen", "IdConcepto", "Numero", "Descripcion", "Importe", "Trabajadores"]


# ──────────────────────────────────────────────
# 1. PREPARACIÓN (funciones puras)
# ──────────────────────────────────────────────
def unir_con_empleados(obligaciones: pd.DataFrame, df_empleados: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Agrega código, nombre y departamento; devuelve cuántos empleados no estaban en el catálogo."""
    empleados = df_empleados[["IdEmpleado", "Codigo", "Nombre", "Departamento"]]
    unidas = obligaciones.merge(empleados, on="IdEmpleado", how="inner")
    return unidas, int(obligaciones["IdEmpleado"].nunique() - unidas["IdEmpleado"].nunique())


def resumir_por_concepto(obligaciones: pd.DataFrame) -> pd.DataFrame:
    """Una fila por concepto con importe acumulado distinto de cero. Columnas COLUMNAS_RESUMEN_POR_CONCEPTO."""
    filas = []
    for id_concepto, del_concepto in obligaciones.groupby("IdConcepto"):
        importe = round(float(del_concepto["Importe"].sum()), 2)
        if importe == 0:
            continue
        primera = del_concepto.iloc[0]
        filas.append({"Rubro": primera["Rubro"], "Origen": primera["Origen"], "IdConcepto": id_concepto,
                      "Numero": int(primera["NumeroConcepto"]), "Descripcion": str(primera["DescripcionConcepto"]),
                      "Importe": importe,
                      "Trabajadores": int(del_concepto.loc[del_concepto["Importe"] != 0, "IdEmpleado"].nunique())})
    resumen = pd.DataFrame(filas, columns=COLUMNAS_RESUMEN_POR_CONCEPTO)
    resumen["_orden"] = [orden_de_rubro_y_origen(r, o) + (n,) for r, o, n in
                         zip(resumen["Rubro"], resumen["Origen"], resumen["Numero"])]
    return resumen.sort_values("_orden").drop(columns=["_orden"]).reset_index(drop=True)


def rubros_presentes(resumen_por_concepto: pd.DataFrame) -> list[str]:
    """Rubros que tienen al menos un concepto, en el orden de presentación (IMSS, RCV/Infonavit, ISN, otras)."""
    return list(dict.fromkeys(resumen_por_concepto["Rubro"]))


def calcular_totales_por_rubro(resumen_por_concepto: pd.DataFrame) -> dict[str, dict[str, float]]:
    """{rubro: {'patron': x, 'trabajador': y, 'total': z}} para el log y las pruebas."""
    totales = {}
    for rubro in rubros_presentes(resumen_por_concepto):
        del_rubro = resumen_por_concepto[resumen_por_concepto["Rubro"] == rubro]
        patron = round(float(del_rubro.loc[del_rubro["Origen"] == ORIGEN_PATRON, "Importe"].sum()), 2)
        trabajador = round(float(del_rubro.loc[del_rubro["Origen"] == ORIGEN_TRABAJADOR, "Importe"].sum()), 2)
        totales[rubro] = {"patron": patron, "trabajador": trabajador, "total": round(patron + trabajador, 2)}
    return totales


# ──────────────────────────────────────────────
# 2a. HOJA "POR CONCEPTO"
# ──────────────────────────────────────────────
def _escribir_hoja_por_concepto(hoja, opciones: dict, cobertura: CoberturaResuelta, resumen: pd.DataFrame):
    escribir_encabezado_del_reporte(
        hoja, opciones, "Obligaciones patronales y cuotas — por concepto",
        [cobertura.descripcion, "Origen 'Trabajador' = cuota obrera / retención descontada al trabajador"])
    columnas = [ColumnaDeTabla("Rubro", 18), ColumnaDeTabla("Origen", 12), ColumnaDeTabla("Número", 9, "entero"),
                ColumnaDeTabla("Concepto", 36),
                ColumnaDeTabla("Importe acumulado", 18, "importe", suma_en_totales=True, en_negrita=True),
                ColumnaDeTabla("Trabajadores", 13, "entero")]
    grupos = []
    for rubro in rubros_presentes(resumen):
        del_rubro = resumen[resumen["Rubro"] == rubro]
        filas = [[f.Rubro, f.Origen, f.Numero, f.Descripcion, f.Importe, f.Trabajadores]
                 for f in del_rubro.itertuples(index=False)]
        grupos.append(GrupoDeFilas(filas, nombre=rubro, titulo=f"Rubro: {rubro}"))
    return escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, columnas, grupos,
                                   "TOTAL A PAGAR (patrón + trabajador)", congelar_en=f"A{FILA_ENCABEZADO_TABLA + 1}",
                                   indice_columna_texto=3, singular="concepto", plural="conceptos")


# ──────────────────────────────────────────────
# 2b. HOJA "RESUMEN POR RUBRO"
# ──────────────────────────────────────────────
def _escribir_hoja_resumen(hoja, opciones: dict, cobertura: CoberturaResuelta, resumen: pd.DataFrame,
                           ubicacion_conceptos):
    """Total a pagar por rubro: SUMIFS sobre la hoja 'Por concepto' (si allá se corrige algo, aquí se actualiza)."""
    escribir_encabezado_del_reporte(hoja, opciones, "Obligaciones patronales — total a pagar por rubro",
                                    [cobertura.descripcion,
                                     "IMSS se paga cada mes; RCV (con cesantía y vejez) e Infonavit, cada dos meses"])
    primera, ultima = ubicacion_conceptos.primera_fila_datos, ubicacion_conceptos.ultima_fila_cuerpo
    rubros_en_hoja = f"'{HOJA_POR_CONCEPTO}'!$A${primera}:$A${ultima}"
    origenes_en_hoja = f"'{HOJA_POR_CONCEPTO}'!$B${primera}:$B${ultima}"
    importes_en_hoja = f"'{HOJA_POR_CONCEPTO}'!$E${primera}:$E${ultima}"

    def suma_de(origen: str) -> str:
        return f'=SUMIFS({importes_en_hoja},{rubros_en_hoja},$A{{fila}},{origenes_en_hoja},"{origen}")'

    columnas = [ColumnaDeTabla("Rubro", 28),
                ColumnaDeTabla("Cuota patronal", 18, "importe", suma_en_totales=True),
                ColumnaDeTabla("Cuota obrera / retención", 22, "importe", suma_en_totales=True),
                ColumnaDeTabla("Total a pagar", 18, "importe", suma_en_totales=True, en_negrita=True)]
    filas = [[rubro, suma_de(ORIGEN_PATRON), suma_de(ORIGEN_TRABAJADOR), "=B{fila}+C{fila}"]
             for rubro in rubros_presentes(resumen)]
    escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, columnas, [GrupoDeFilas(filas)], "TOTAL",
                            con_autofiltro=False, indice_columna_texto=0)
    hoja.freeze_panes = None


# ──────────────────────────────────────────────
# 2c. HOJA "POR TRABAJADOR" (un concepto por columna, ordenado por rubro)
# ──────────────────────────────────────────────
@dataclass
class PlanPorTrabajador:
    """Columnas de la hoja por trabajador y qué lleva cada posición (0-based)."""
    columnas: list[ColumnaDeTabla]
    id_de_concepto_por_posicion: dict[int, int]       # solo las columnas de concepto
    formula_por_posicion: dict[int, str]              # solo las columnas de total (con {fila})


def _formula_de_suma_de_fila(primera_posicion: int, ultima_posicion: int) -> str:
    return f"=SUM({get_column_letter(primera_posicion + 1)}{{fila}}:{get_column_letter(ultima_posicion + 1)}{{fila}})"


def construir_plan_por_trabajador(resumen: pd.DataFrame) -> PlanPorTrabajador:
    """Código, Nombre, Departamento; luego los conceptos agrupados por rubro; luego un total por rubro y el total a pagar.

    Los conceptos de un mismo rubro quedan en columnas contiguas para que 'Total <rubro>'
    sea un simple SUM de esa franja, y los totales por rubro también contiguos para el total final.
    """
    plan = PlanPorTrabajador(
        [ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 32), ColumnaDeTabla("Departamento", 20)], {}, {})
    franja_de_cada_rubro = {}
    for rubro in rubros_presentes(resumen):
        primera = len(plan.columnas)
        for f in resumen[resumen["Rubro"] == rubro].itertuples(index=False):
            sufijo = " (obrero)" if f.Origen == ORIGEN_TRABAJADOR else ""
            plan.id_de_concepto_por_posicion[len(plan.columnas)] = f.IdConcepto
            plan.columnas.append(ColumnaDeTabla(f"{rubro} · {f.Numero} {f.Descripcion}{sufijo}", 16, "importe",
                                                suma_en_totales=True))
        franja_de_cada_rubro[rubro] = (primera, len(plan.columnas) - 1)
    primera_de_totales = len(plan.columnas)
    for rubro, (primera, ultima) in franja_de_cada_rubro.items():
        plan.formula_por_posicion[len(plan.columnas)] = _formula_de_suma_de_fila(primera, ultima)
        plan.columnas.append(ColumnaDeTabla(f"Total {rubro}", 16, "importe", suma_en_totales=True, en_negrita=True))
    plan.formula_por_posicion[len(plan.columnas)] = _formula_de_suma_de_fila(primera_de_totales,
                                                                             len(plan.columnas) - 1)
    plan.columnas.append(ColumnaDeTabla("Total a pagar", 18, "importe", suma_en_totales=True, en_negrita=True))
    return plan


def _filas_por_trabajador(obligaciones: pd.DataFrame, plan: PlanPorTrabajador) -> list[list]:
    importes = obligaciones.pivot_table(index="IdEmpleado", columns="IdConcepto", values="Importe",
                                        aggfunc="sum", fill_value=0.0)
    trabajadores = (obligaciones.drop_duplicates(subset=["IdEmpleado"])[["IdEmpleado", "Codigo", "Nombre", "Departamento"]]
                    .assign(_orden=lambda t: t["Codigo"].astype(str).str.zfill(12)).sort_values("_orden"))
    filas = []
    for registro in trabajadores.itertuples(index=False):
        fila = [registro.Codigo, registro.Nombre, registro.Departamento]
        for posicion in range(3, len(plan.columnas)):
            if posicion in plan.formula_por_posicion:
                fila.append(plan.formula_por_posicion[posicion])
            else:
                id_concepto = plan.id_de_concepto_por_posicion[posicion]
                fila.append(round(float(importes.at[registro.IdEmpleado, id_concepto]), 2)
                            if id_concepto in importes.columns else 0.0)
        filas.append(fila)
    return filas


def _escribir_hoja_por_trabajador(hoja, opciones: dict, cobertura: CoberturaResuelta,
                                  obligaciones: pd.DataFrame, resumen: pd.DataFrame):
    plan = construir_plan_por_trabajador(resumen)
    filas = _filas_por_trabajador(obligaciones, plan)
    escribir_encabezado_del_reporte(hoja, opciones, "Obligaciones patronales y cuotas — por trabajador",
                                    [cobertura.descripcion])
    escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, plan.columnas, [GrupoDeFilas(filas)],
                            f"TOTAL — {len(filas)} trabajador" + ("" if len(filas) == 1 else "es"),
                            congelar_en=f"D{FILA_ENCABEZADO_TABLA + 1}")


# ──────────────────────────────────────────────
# 3. CONSTRUCTOR PRINCIPAL (sin base de datos)
# ──────────────────────────────────────────────
def _lineas_de_resumen_para_el_log(resumen: pd.DataFrame, cantidad_trabajadores: int,
                                   cobertura: CoberturaResuelta) -> list[str]:
    totales = calcular_totales_por_rubro(resumen)
    lineas = [f"Cobertura: {cobertura.descripcion}", f"Trabajadores con cuotas: {cantidad_trabajadores}"]
    lineas += [f"{rubro}: ${t['total']:,.2f} (patrón ${t['patron']:,.2f} + trabajador ${t['trabajador']:,.2f})"
               for rubro, t in totales.items()]
    lineas.append(f"TOTAL A PAGAR: ${sum(t['total'] for t in totales.values()):,.2f}")
    return lineas


def construir_libro_obligaciones_patronales(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                                            cobertura: CoberturaResuelta, ruta_salida: str,
                                            opciones: dict) -> ResultadoReporte:
    """Arma el .xlsx a partir de DataFrames (no toca la BD).

    df_movimientos: columnas de COLUMNAS_MOVIMIENTOS con TODOS los periodos de la cobertura.
    df_empleados:   columnas de COLUMNAS_EMPLEADOS.
    """
    if df_movimientos.empty:
        raise ValueError("La cobertura elegida no tiene movimientos. Verifica los periodos y los departamentos.")
    movimientos, avisos_del_desglose = usar_el_desglose(df_movimientos)
    obligaciones, descartados = unir_con_empleados(extraer_obligaciones(movimientos), df_empleados)
    resumen = resumir_por_concepto(obligaciones)
    if resumen.empty:
        raise ValueError("No se encontraron obligaciones patronales (conceptos tipo O), cuotas IMSS ni "
                         "retenciones de Infonavit con importe en la cobertura y el filtro elegidos.")

    libro = Workbook()
    hoja_resumen = libro.active
    hoja_resumen.title = HOJA_RESUMEN
    ubicacion_conceptos = _escribir_hoja_por_concepto(libro.create_sheet(HOJA_POR_CONCEPTO), opciones,
                                                      cobertura, resumen)
    _escribir_hoja_resumen(hoja_resumen, opciones, cobertura, resumen, ubicacion_conceptos)
    _escribir_hoja_por_trabajador(libro.create_sheet(HOJA_POR_TRABAJADOR), opciones, cobertura, obligaciones, resumen)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    advertencias = list(avisos_del_desglose)
    if descartados:
        advertencias.append(f"{descartados} empleado(s) con movimientos no se encontraron en el catálogo de "
                            f"empleados (o quedaron fuera del filtro de departamentos) y no se incluyeron.")
    cantidad = int(obligaciones["IdEmpleado"].nunique())
    return ResultadoReporte(filas_exportadas=cantidad, trabajadores=cantidad,
                            resumen=_lineas_de_resumen_para_el_log(resumen, cantidad, cobertura),
                            advertencias=advertencias)


# ──────────────────────────────────────────────
# 4. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def generar_obligaciones_patronales(datos_conexion: DatosConexion, base_de_datos: str,
                                    ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Resuelve la cobertura, consulta movimientos y empleados, y arma el libro."""
    resultado_cobertura = resolver_cobertura(datos_conexion, base_de_datos, opciones)
    with conexion_con_esquema(datos_conexion, base_de_datos) as (conexion, esquema):
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        movimientos, advertencias_movimientos = consultar_movimientos(conexion, esquema,
                                                                      resultado_cobertura.ids_periodo)
        nombre_empresa = nombre_de_empresa_para_encabezado(conexion, base_de_datos, opciones)
    resultado = construir_libro_obligaciones_patronales(
        movimientos, empleados, describir_cobertura(resultado_cobertura), ruta_salida,
        opciones_con_nombre_de_empresa(opciones, nombre_empresa))
    avisos_de_cobertura = list(getattr(resultado_cobertura, "advertencias", []))
    resultado.advertencias = avisos_de_cobertura + advertencias_movimientos + resultado.advertencias
    return resultado
