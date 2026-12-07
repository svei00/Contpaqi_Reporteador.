"""Reporte: Acumulado de conceptos (mensual, de un rango de periodos o anual "a la fecha").

Suma TODO lo pagado en la cobertura elegida (rango de periodos, mes completo o "del
1-Ene al periodo X") y lo muestra de dos maneras, según la opción `ver_por`:

  * "concepto"   -> una fila por concepto y una columna por DEPARTAMENTO (el subtotal por
                    departamento es cada columna). Responde "¿cuánto llevamos de sueldo,
                    de IMSS, de ISR...?". Se cierra con el neto.
  * "trabajador" -> una fila por trabajador y una columna por concepto, agrupado por
                    departamento con su subtotal. Es el acumulado que se pide para
                    prima de antigüedad, PTU, ajuste anual de ISR, etc.

Estructura del archivo (para depurar sin contexto previo):
  1. Preparación (funciones puras): clasificar, juntar el departamento y pivotear.
  2. Escritura: hoja por concepto o por trabajador.
  3. construir_libro_acumulado_conceptos(): une todo SIN base de datos.
  4. generar_acumulado_conceptos(): consulta la BD y llama al constructor.

opciones que lee este generador:
  cobertura / id_tipo_periodo / ejercicio / id_periodo / id_periodo_hasta / mes / criterio_mes
      -> las consume reportes.datasets.cobertura.resolver_periodos_de_cobertura
  ver_por ("concepto" | "trabajador", default "concepto") · ids_departamento (lista, opcional)
  nombre_empresa · ruta_logo
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from acceso_datos.conexion import DatosConexion
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.estilos_excel import FORMATO_IMPORTE, GRIS_INFORMATIVO, color_suave_del_azul, estilizar_celda_de_datos
from exportacion.tabla_reporte import (
    ColumnaDeTabla, GrupoDeFilas, escribir_encabezado_del_reporte, escribir_tabla_completa)
from reportes.datasets.contexto_de_generacion import (
    CoberturaResuelta, conexion_con_esquema, describir_cobertura, nombre_de_empresa_para_encabezado,
    opciones_con_nombre_de_empresa, resolver_cobertura)
from reportes.datasets.empleados import consultar_empleados
from reportes.datasets.movimientos import consultar_movimientos
from reportes.datasets.neto_empleados import (
    CLASE_DEDUCCION, CLASE_INFORMATIVO, CLASE_OBLIGACION, CLASE_PERCEPCION, agregar_clase_de_concepto,
    calcular_neto_por_empleado)
from reportes.registro import ResultadoReporte

VER_POR_CONCEPTO = "concepto"
VER_POR_TRABAJADOR = "trabajador"
HOJA_POR_CONCEPTO = "Acumulado por concepto"
HOJA_POR_TRABAJADOR = "Acumulado por trabajador"
FILA_ENCABEZADO_TABLA = 6
SIN_DEPARTAMENTO = "(Sin departamento)"

TITULO_DE_CLASE = {CLASE_PERCEPCION: "Percepciones", CLASE_DEDUCCION: "Deducciones",
                   CLASE_INFORMATIVO: "Informativos (no suman al neto)", CLASE_OBLIGACION: "Obligaciones patronales"}
NOMBRE_DE_TIPO = {CLASE_PERCEPCION: "Percepción", CLASE_DEDUCCION: "Deducción",
                  CLASE_INFORMATIVO: "Informativo", CLASE_OBLIGACION: "Obligación"}
ORDEN_DE_CLASES = [CLASE_PERCEPCION, CLASE_DEDUCCION, CLASE_INFORMATIVO, CLASE_OBLIGACION]


# ──────────────────────────────────────────────
# 1. PREPARACIÓN (funciones puras)
# ──────────────────────────────────────────────
def nombre_de_departamento(valor) -> str:
    texto = str(valor).strip() if pd.notna(valor) else ""
    return texto or SIN_DEPARTAMENTO


def preparar_movimientos_con_departamento(df_movimientos: pd.DataFrame,
                                          df_empleados: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Movimientos clasificados (percepción/deducción/...) y con el departamento y código del empleado.

    Devuelve también cuántos empleados con movimientos no están en el catálogo (se descartan).
    """
    clasificados = agregar_clase_de_concepto(df_movimientos)
    clasificados = clasificados[clasificados["ClaseConcepto"].notna()]
    empleados = df_empleados[["IdEmpleado", "Codigo", "Nombre", "Departamento"]].copy()
    empleados["Departamento"] = [nombre_de_departamento(d) for d in empleados["Departamento"]]
    unidos = clasificados.merge(empleados, on="IdEmpleado", how="inner")
    descartados = clasificados["IdEmpleado"].nunique() - unidos["IdEmpleado"].nunique()
    return unidos, int(descartados)


def listar_conceptos_por_clase(movimientos: pd.DataFrame) -> dict[str, list[tuple[int, int, str]]]:
    """{clase: [(IdConcepto, número, descripción)]} solo de conceptos con importe distinto de cero.

    Un concepto que suma cero en todo el acumulado no genera fila ni columna (igual que en la lista de raya).
    """
    totales = movimientos.groupby("IdConcepto")["Importe"].sum()
    con_importe = movimientos[movimientos["IdConcepto"].map(totales).round(2) != 0]
    unicos = con_importe.drop_duplicates(subset=["IdConcepto"]).sort_values("NumeroConcepto")
    por_clase = {clase: [] for clase in ORDEN_DE_CLASES}
    for fila in unicos.itertuples(index=False):
        por_clase[fila.ClaseConcepto].append((int(fila.IdConcepto), int(fila.NumeroConcepto),
                                              str(fila.DescripcionConcepto)))
    return por_clase


# ──────────────────────────────────────────────
# 2a. HOJA "POR CONCEPTO" (departamentos en columnas)
# ──────────────────────────────────────────────
def _columnas_por_concepto(departamentos: list[str]) -> list[ColumnaDeTabla]:
    columnas = [ColumnaDeTabla("Tipo", 13), ColumnaDeTabla("Número", 9, "entero"), ColumnaDeTabla("Concepto", 36)]
    columnas += [ColumnaDeTabla(d, 16, "importe", suma_en_totales=True) for d in departamentos]
    columnas.append(ColumnaDeTabla("Total acumulado", 18, "importe", suma_en_totales=True, en_negrita=True))
    columnas.append(ColumnaDeTabla("Trabajadores", 13, "entero"))
    return columnas


def _filas_de_clase_por_concepto(movimientos: pd.DataFrame, clase: str, conceptos: list[tuple[int, int, str]],
                                 departamentos: list[str]) -> list[list]:
    primera_letra, ultima_letra = "D", get_column_letter(3 + len(departamentos))
    de_la_clase = movimientos[movimientos["ClaseConcepto"] == clase]
    por_departamento = de_la_clase.pivot_table(index="IdConcepto", columns="Departamento", values="Importe",
                                               aggfunc="sum", fill_value=0.0)
    trabajadores = de_la_clase[de_la_clase["Importe"] != 0].groupby("IdConcepto")["IdEmpleado"].nunique()
    filas = []
    for id_concepto, numero, descripcion in conceptos:
        importes = [round(float(por_departamento.at[id_concepto, d]), 2)
                    if d in por_departamento.columns else 0.0 for d in departamentos]
        filas.append([NOMBRE_DE_TIPO[clase], numero, descripcion] + importes
                     + [f"=SUM({primera_letra}{{fila}}:{ultima_letra}{{fila}})", int(trabajadores.get(id_concepto, 0))])
    return filas


def _escribir_fila_de_neto(hoja, ubicacion, cantidad_columnas: int):
    """'NETO' = subtotal de percepciones - subtotal de deducciones, columna por columna."""
    subtotales = ubicacion.fila_subtotal_por_grupo   # llave: título de la clase ("Percepciones")
    fila_percepcion = subtotales.get(TITULO_DE_CLASE[CLASE_PERCEPCION])
    if fila_percepcion is None:
        return
    fila = ubicacion.ultima_fila_cuerpo + 1
    fila_deduccion = subtotales.get(TITULO_DE_CLASE[CLASE_DEDUCCION])
    for columna in range(1, cantidad_columnas + 1):
        letra = get_column_letter(columna)
        valor = None
        if columna == 3:
            valor = "NETO (percepciones − deducciones)"
        elif 4 <= columna <= cantidad_columnas - 1:
            resta = f"-{letra}{fila_deduccion}" if fila_deduccion else ""
            valor = f"={letra}{fila_percepcion}{resta}"
        celda = hoja.cell(row=fila, column=columna, value=valor)
        estilizar_celda_de_datos(celda, color_suave_del_azul(0.60), negrita=True,
                                 formato_numero=FORMATO_IMPORTE if columna > 3 else None)


def _escribir_hoja_por_concepto(hoja, opciones: dict, cobertura: CoberturaResuelta, movimientos: pd.DataFrame):
    departamentos = sorted(movimientos["Departamento"].unique())
    conceptos_por_clase = listar_conceptos_por_clase(movimientos)
    columnas = _columnas_por_concepto(departamentos)
    grupos = []
    for clase in ORDEN_DE_CLASES:
        if conceptos_por_clase[clase]:
            grupos.append(GrupoDeFilas(
                _filas_de_clase_por_concepto(movimientos, clase, conceptos_por_clase[clase], departamentos),
                nombre=TITULO_DE_CLASE[clase], titulo=TITULO_DE_CLASE[clase]))
    escribir_encabezado_del_reporte(hoja, opciones, "Acumulado de conceptos — por concepto",
                                    [cobertura.descripcion, "Una columna por departamento"])
    # Cada grupo es un tipo de concepto; su fila de subtotal alimenta después la fila de NETO.
    ubicacion = escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, columnas, grupos, None, congelar_en=f"D{FILA_ENCABEZADO_TABLA + 1}",
                                        indice_columna_texto=2, singular="concepto", plural="conceptos")
    _escribir_fila_de_neto(hoja, ubicacion, len(columnas))


# ──────────────────────────────────────────────
# 2b. HOJA "POR TRABAJADOR" (conceptos en columnas, agrupado por departamento)
# ──────────────────────────────────────────────
class PlanDeColumnasPorTrabajador:
    """Columnas de la vista por trabajador y en qué posición cae cada total (para las fórmulas)."""

    def __init__(self, conceptos_por_clase: dict[str, list[tuple[int, int, str]]]):
        self.columnas: list[ColumnaDeTabla] = [ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 32)]
        self.ids_de_concepto: list[int | None] = [None, None]
        self.inicio_y_fin: dict[str, tuple[int, int]] = {}      # clase -> (primera, última) posición 0-based
        self.posicion_total: dict[str, int] = {}
        for clase in (CLASE_PERCEPCION, CLASE_DEDUCCION, CLASE_INFORMATIVO):
            self._agregar_conceptos(clase, conceptos_por_clase[clase])
            if clase == CLASE_PERCEPCION:
                self._agregar_total("total_percepciones", "Total percepciones")
            elif clase == CLASE_DEDUCCION:
                self._agregar_total("total_deducciones", "Total deducciones")
        self._agregar_total("neto", "Neto acumulado")
        self._agregar_conceptos(CLASE_OBLIGACION, conceptos_por_clase[CLASE_OBLIGACION])
        if conceptos_por_clase[CLASE_OBLIGACION]:
            self._agregar_total("total_obligaciones", "Total obligaciones")

    def _agregar_conceptos(self, clase: str, conceptos: list[tuple[int, int, str]]):
        if not conceptos:
            return
        inicio = len(self.columnas)
        for id_concepto, numero, descripcion in conceptos:
            es_informativo = clase == CLASE_INFORMATIVO
            self.columnas.append(ColumnaDeTabla(
                f"{numero} {descripcion}" + (" (informativo)" if es_informativo else ""), 15, "importe",
                suma_en_totales=True, color_encabezado=GRIS_INFORMATIVO if es_informativo else "3182DF",
                color_texto="7F7F7F" if es_informativo else None))
            self.ids_de_concepto.append(id_concepto)
        self.inicio_y_fin[clase] = (inicio, len(self.columnas) - 1)

    def _agregar_total(self, clave: str, titulo: str):
        self.posicion_total[clave] = len(self.columnas)
        self.columnas.append(ColumnaDeTabla(titulo, 17, "importe", suma_en_totales=True, en_negrita=True))
        self.ids_de_concepto.append(None)

    def formula_de_total(self, clave: str) -> str:
        """Fórmula (con {fila}) del total/neto: suma el bloque de conceptos o resta deducciones."""
        letra = get_column_letter
        if clave == "neto":
            percepciones = letra(self.posicion_total["total_percepciones"] + 1)
            deducciones = (letra(self.posicion_total["total_deducciones"] + 1)
                           if "total_deducciones" in self.posicion_total else None)
            return f"={percepciones}{{fila}}" + (f"-{deducciones}{{fila}}" if deducciones else "")
        clase = {"total_percepciones": CLASE_PERCEPCION, "total_deducciones": CLASE_DEDUCCION,
                 "total_obligaciones": CLASE_OBLIGACION}[clave]
        inicio, fin = self.inicio_y_fin[clase]
        return f"=SUM({letra(inicio + 1)}{{fila}}:{letra(fin + 1)}{{fila}})"


def _fila_de_trabajador(plan: PlanDeColumnasPorTrabajador, registro, importes: pd.Series) -> list:
    posiciones_de_total = {posicion: clave for clave, posicion in plan.posicion_total.items()}
    fila = [registro.Codigo, registro.Nombre]
    for posicion in range(2, len(plan.columnas)):
        if posicion in posiciones_de_total:
            fila.append(plan.formula_de_total(posiciones_de_total[posicion]))
        else:
            fila.append(round(float(importes.get(plan.ids_de_concepto[posicion], 0.0)), 2))
    return fila


def _grupos_por_departamento(plan: PlanDeColumnasPorTrabajador, movimientos: pd.DataFrame) -> list[GrupoDeFilas]:
    importes_por_trabajador = movimientos.pivot_table(index="IdEmpleado", columns="IdConcepto", values="Importe",
                                                      aggfunc="sum", fill_value=0.0)
    trabajadores = (movimientos.drop_duplicates(subset=["IdEmpleado"])[["IdEmpleado", "Codigo", "Nombre", "Departamento"]]
                    .assign(_orden=lambda t: t["Codigo"].astype(str).str.zfill(12)).sort_values("_orden"))
    grupos = []
    for departamento in sorted(trabajadores["Departamento"].unique()):
        del_departamento = trabajadores[trabajadores["Departamento"] == departamento]
        filas = [_fila_de_trabajador(plan, r, importes_por_trabajador.loc[r.IdEmpleado])
                 for r in del_departamento.itertuples(index=False)]
        grupos.append(GrupoDeFilas(filas, nombre=departamento, titulo=f"Departamento: {departamento}"))
    return grupos


def _escribir_hoja_por_trabajador(hoja, opciones: dict, cobertura: CoberturaResuelta, movimientos: pd.DataFrame):
    plan = PlanDeColumnasPorTrabajador(listar_conceptos_por_clase(movimientos))
    grupos = _grupos_por_departamento(plan, movimientos)
    cantidad = movimientos["IdEmpleado"].nunique()
    escribir_encabezado_del_reporte(hoja, opciones, "Acumulado de conceptos — por trabajador",
                                    [cobertura.descripcion, "Agrupado por departamento"])
    escribir_tabla_completa(
        hoja, FILA_ENCABEZADO_TABLA, plan.columnas, grupos,
        f"TOTAL GENERAL — {cantidad} trabajador" + ("" if cantidad == 1 else "es"),
        congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}")


# ──────────────────────────────────────────────
# 3. CONSTRUCTOR PRINCIPAL (sin base de datos)
# ──────────────────────────────────────────────
def _lineas_de_resumen_para_el_log(movimientos: pd.DataFrame, cobertura: CoberturaResuelta) -> list[str]:
    totales = calcular_neto_por_empleado(movimientos)
    return [f"Cobertura: {cobertura.descripcion}",
            f"Trabajadores: {len(totales)}",
            f"Total percepciones: ${totales['Percepciones'].sum():,.2f}",
            f"Total deducciones: ${totales['Deducciones'].sum():,.2f}",
            f"Neto acumulado: ${totales['Neto'].sum():,.2f}",
            f"Total obligaciones: ${totales['Obligaciones'].sum():,.2f}"]


def construir_libro_acumulado_conceptos(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                                        cobertura: CoberturaResuelta, ruta_salida: str,
                                        opciones: dict) -> ResultadoReporte:
    """Arma el .xlsx a partir de DataFrames (no toca la BD).

    df_movimientos: columnas de COLUMNAS_MOVIMIENTOS con TODOS los periodos de la cobertura.
    df_empleados:   columnas de COLUMNAS_EMPLEADOS.
    """
    ver_por = opciones.get("ver_por", VER_POR_CONCEPTO)
    if ver_por not in (VER_POR_CONCEPTO, VER_POR_TRABAJADOR):
        raise ValueError(f"'ver_por' debe ser '{VER_POR_CONCEPTO}' o '{VER_POR_TRABAJADOR}', no '{ver_por}'.")
    if df_movimientos.empty:
        raise ValueError("La cobertura elegida no tiene movimientos. Verifica los periodos y los departamentos.")
    movimientos, descartados = preparar_movimientos_con_departamento(df_movimientos, df_empleados)
    if movimientos.empty:
        raise ValueError("Ningún empleado del filtro tiene movimientos en la cobertura elegida.")

    libro = Workbook()
    hoja = libro.active
    if ver_por == VER_POR_CONCEPTO:
        hoja.title = HOJA_POR_CONCEPTO
        _escribir_hoja_por_concepto(hoja, opciones, cobertura, movimientos)
    else:
        hoja.title = HOJA_POR_TRABAJADOR
        _escribir_hoja_por_trabajador(hoja, opciones, cobertura, movimientos)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    advertencias = []
    if descartados:
        advertencias.append(f"{descartados} empleado(s) con movimientos no se encontraron en el catálogo de "
                            f"empleados (o quedaron fuera del filtro de departamentos) y no se incluyeron.")
    cantidad = int(movimientos["IdEmpleado"].nunique())
    return ResultadoReporte(filas_exportadas=cantidad, trabajadores=cantidad,
                            resumen=_lineas_de_resumen_para_el_log(movimientos, cobertura),
                            advertencias=advertencias)


# ──────────────────────────────────────────────
# 4. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def generar_acumulado_conceptos(datos_conexion: DatosConexion, base_de_datos: str,
                                ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Resuelve la cobertura, consulta movimientos y empleados, y arma el libro."""
    resultado_cobertura = resolver_cobertura(datos_conexion, base_de_datos, opciones)
    with conexion_con_esquema(datos_conexion, base_de_datos) as (conexion, esquema):
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        movimientos, advertencias_movimientos = consultar_movimientos(conexion, esquema,
                                                                      resultado_cobertura.ids_periodo)
        nombre_empresa = nombre_de_empresa_para_encabezado(conexion, base_de_datos, opciones)
    resultado = construir_libro_acumulado_conceptos(
        movimientos, empleados, describir_cobertura(resultado_cobertura), ruta_salida,
        opciones_con_nombre_de_empresa(opciones, nombre_empresa))
    avisos_de_cobertura = list(getattr(resultado_cobertura, "advertencias", []))
    resultado.advertencias = avisos_de_cobertura + advertencias_movimientos + resultado.advertencias
    return resultado
