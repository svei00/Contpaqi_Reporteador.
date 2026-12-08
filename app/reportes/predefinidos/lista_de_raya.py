"""Reporte: Lista de raya horizontal (una fila por trabajador, una columna por concepto).

Estructura del archivo (para depurar sin contexto previo):
  1. Preparación (funciones puras, sin Excel ni SQL): clasificar conceptos,
     pivotear importes, armar grupos y calcular los totales en Python.
  2. Plan de columnas: en qué columna cae cada cosa.
  3. Escritura de la hoja "Lista de raya" y de la hoja "Resumen".
  4. construir_libro_lista_de_raya(): une todo SIN base de datos (se prueba con un DataFrame inventado).
     construir_libro_lista_de_raya_por_periodo(): lo mismo pero con una hoja por periodo + "Concentrado".
  5. generar_lista_de_raya(): resuelve la cobertura (un periodo, rango o mes), consulta la BD y
     llama a uno de los dos constructores.

COBERTURA: la lista puede cubrir un periodo, un rango de periodos o el mes completo. Con varios
periodos hay dos salidas: "concentrado" (una fila por trabajador con los importes y los días SUMADOS
de todos los periodos; es lo que se usa para el ISN y la nómina mensual) o "por_periodo" (una hoja por
periodo más la hoja "Concentrado"). La suma sale sola: el pivote suma los importes de cada empleado y
concepto, vengan de uno o de varios periodos.
"""

import datetime
import re
import unicodedata
from dataclasses import dataclass, field

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import obtener_nombre_empresa
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro, escribir_encabezado_reporte
from exportacion.estilos_excel import (
    AZUL_ENCABEZADO, FONDO_TOTAL, FORMATO_IMPORTE, GRIS_INFORMATIVO, VERDE_NETO, color_de_banda,
    color_neto_de_banda, color_neto_de_totales,
    color_suave_del_azul, configurar_impresion_horizontal, estilizar_celda_de_datos,
    estilizar_encabezado)
from exportacion.formato_fechas import NOMBRES_MESES, formatear_fecha_con_mes_abreviado, formatear_fecha_hora
from exportacion.formato_nss import agregar_control_nss, escribir_nss_en_fila
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.datasets.cobertura import (
    COBERTURA_EJERCICIO, COBERTURA_MES, ResultadoCobertura, resolver_periodos_de_cobertura_con_conexion,
    texto_de_numeros_de_periodo)
from reportes.datasets.empleados import consultar_empleados
from reportes.datasets.movimientos import consultar_movimientos
from reportes.registro import ResultadoReporte

NOMBRE_HOJA_PRINCIPAL = "Lista de raya"
NOMBRE_HOJA_RESUMEN = "Resumen"
NOMBRE_HOJA_CONCENTRADO = "Concentrado"
FILA_ENCABEZADO_TABLA = 6
PRIMERA_FILA_DE_DATOS = 7

# Salida cuando la cobertura trae más de un periodo.
SALIDA_CONCENTRADO = "concentrado"
SALIDA_POR_PERIODO = "por_periodo"

AGRUPAR_POR_DEPARTAMENTO = "departamento"
AGRUPAR_POR_TIPO_CONTRATO = "tipo_contrato"
SIN_AGRUPAR = "ninguno"

# Conceptos INFORMATIVOS: aparecen en el recibo de ContpaqI pero NO restan del neto.
# Validado contra la lista de raya de ContpaqI de Svei: "I.S.R. antes de Subs al
# Empleo" y "Subs al Empleo acreditado" (importe negativo) no entran en "Total
# deducciones"; son el desglose de cómo se llegó al ISR realmente retenido, y si
# se sumaran, el ISR se descontaría dos veces. Se comparan sin acentos y sin
# distinguir mayúsculas.
PATRONES_CONCEPTOS_INFORMATIVOS = [
    r"antes de subs",
    r"subs.* al empleo acreditado",
    r"subsidio.*causado",
]
PATRON_CONCEPTO_SUELDO = r"^\s*sueldo\b"

ROLES_CON_IMPORTE_SUMABLE = {"percepcion", "total_percepciones", "deduccion", "total_deducciones",
                             "informativo", "neto", "obligacion", "total_obligaciones", "costo_total"}
ROLES_CON_FORMATO_IMPORTE = ROLES_CON_IMPORTE_SUMABLE | {"salario", "sdi"}
ROLES_EN_NEGRITA = {"total_percepciones", "total_deducciones", "neto", "total_obligaciones", "costo_total"}
ROLES_DE_CONCEPTO = ("percepcion", "deduccion", "informativo", "obligacion")


# ──────────────────────────────────────────────
# 1. PREPARACIÓN (funciones puras)
# ──────────────────────────────────────────────
@dataclass
class EncabezadoListaDeRaya:
    empresa: str
    nombre_tipo_periodo: str
    numero_periodo: int
    ejercicio: int
    fecha_inicio: datetime.date
    fecha_fin: datetime.date
    generado: datetime.datetime = field(default_factory=datetime.datetime.now)
    # Con varios periodos: "Periodos Semanal 44–48 · Ejercicio 2026". Si es None se usa el texto de
    # un solo periodo ("Periodo Semanal No. 48 · Ejercicio 2026"). En ese caso fecha_inicio/fecha_fin
    # son las del primer y último periodo cubiertos.
    texto_periodos: str | None = None


@dataclass(frozen=True)
class ConceptoDeRaya:
    id_concepto: int
    numero: int
    descripcion: str


@dataclass
class ConceptosClasificados:
    percepciones: list[ConceptoDeRaya] = field(default_factory=list)
    deducciones: list[ConceptoDeRaya] = field(default_factory=list)
    informativos: list[ConceptoDeRaya] = field(default_factory=list)
    obligaciones: list[ConceptoDeRaya] = field(default_factory=list)


@dataclass
class GrupoDeTrabajadores:
    nombre: str | None           # "Administrativo"; None si no se agrupa
    titulo: str | None           # "Departamento: Administrativo"
    trabajadores: pd.DataFrame


def _sin_acentos_en_minusculas(texto: str) -> str:
    descompuesto = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in descompuesto if unicodedata.category(c) != "Mn").lower()


def es_concepto_informativo(descripcion: str) -> bool:
    texto = _sin_acentos_en_minusculas(descripcion)
    return any(re.search(patron, texto) for patron in PATRONES_CONCEPTOS_INFORMATIVOS)


def clasificar_conceptos(df_movimientos: pd.DataFrame) -> ConceptosClasificados:
    """Agrupa en percepciones / deducciones / informativos / obligaciones los conceptos con importe != 0.

    Un concepto cuyo importe es 0 para todos en el periodo no genera columna.
    Cada lista queda ordenada por número de concepto (ahí cae 'Séptimo día').
    Lo marcado "en especie" en Nóminas no suma: en deducciones se muestra como informativo y en
    obligaciones se omite (es el desglose de "I.M.S.S. empresa", que ya sale con su total).
    """
    clasificados = ConceptosClasificados()
    con_importe = df_movimientos[df_movimientos["Importe"] != 0]
    unicos = con_importe.drop_duplicates(subset=["IdConcepto"]).sort_values("NumeroConcepto")
    for fila in unicos.itertuples(index=False):
        concepto = ConceptoDeRaya(int(fila.IdConcepto), int(fila.NumeroConcepto), str(fila.DescripcionConcepto))
        en_especie = bool(getattr(fila, "EnEspecie", False))
        if fila.TipoConcepto == "P":
            clasificados.percepciones.append(concepto)
        elif fila.TipoConcepto == "D":
            destino = (clasificados.informativos if en_especie or es_concepto_informativo(concepto.descripcion)
                       else clasificados.deducciones)
            destino.append(concepto)
        elif fila.TipoConcepto == "O" and not en_especie:
            clasificados.obligaciones.append(concepto)
    return clasificados


def detectar_concepto_de_sueldo(percepciones: list[ConceptoDeRaya]) -> ConceptoDeRaya | None:
    """El concepto 'Sueldo' (su `valor` son los días pagados)."""
    for concepto in percepciones:
        if re.search(PATRON_CONCEPTO_SUELDO, _sin_acentos_en_minusculas(concepto.descripcion)):
            return concepto
    return None


def pivotear_importes(df_movimientos: pd.DataFrame) -> pd.DataFrame:
    """Importes sumados: una fila por IdEmpleado, una columna por IdConcepto."""
    return df_movimientos.pivot_table(index="IdEmpleado", columns="IdConcepto", values="Importe",
                                      aggfunc="sum", fill_value=0.0)


def calcular_dias_pagados(df_movimientos: pd.DataFrame, concepto_sueldo: ConceptoDeRaya | None) -> dict:
    """{IdEmpleado: días}; vacío si no hay concepto de sueldo o no trae `valor`."""
    if concepto_sueldo is None:
        return {}
    del_sueldo = df_movimientos[(df_movimientos["IdConcepto"] == concepto_sueldo.id_concepto)
                                & df_movimientos["Valor"].notna()]
    return del_sueldo.groupby("IdEmpleado")["Valor"].sum().to_dict()


def _nombre_de_grupo(registro, agrupar_por: str) -> str:
    if agrupar_por == AGRUPAR_POR_DEPARTAMENTO:
        texto = registro.Departamento
        return str(texto).strip() if pd.notna(texto) and str(texto).strip() else "(Sin departamento)"
    # Tipo de contrato: valor crudo de ContpaqI, sin traducir (aún no tenemos su catálogo).
    return str(registro.TipoContrato) if pd.notna(registro.TipoContrato) else "(Sin tipo de contrato)"


def armar_grupos(df_trabajadores: pd.DataFrame, agrupar_por: str) -> list[GrupoDeTrabajadores]:
    """Grupos por orden alfabético; dentro de cada uno, trabajadores por código."""
    ordenados = df_trabajadores.copy()
    ordenados["_orden_codigo"] = ordenados["Codigo"].astype(str).str.zfill(12)
    ordenados = ordenados.sort_values("_orden_codigo").drop(columns=["_orden_codigo"])
    if agrupar_por not in (AGRUPAR_POR_DEPARTAMENTO, AGRUPAR_POR_TIPO_CONTRATO):
        return [GrupoDeTrabajadores(None, None, ordenados)]
    prefijo = "Departamento" if agrupar_por == AGRUPAR_POR_DEPARTAMENTO else "Tipo de contrato"
    nombres = pd.Series([_nombre_de_grupo(r, agrupar_por) for r in ordenados.itertuples(index=False)],
                        index=ordenados.index)
    return [GrupoDeTrabajadores(nombre, f"{prefijo}: {nombre}", ordenados[nombres == nombre])
            for nombre in sorted(nombres.unique())]


def _suma_de_conceptos(pivote: pd.DataFrame, conceptos: list[ConceptoDeRaya], ids_empleado: list) -> float:
    columnas = [c.id_concepto for c in conceptos if c.id_concepto in pivote.columns]
    if not columnas:
        return 0.0
    return float(pivote.loc[ids_empleado, columnas].to_numpy().sum())


def calcular_totales(pivote: pd.DataFrame, clasificados: ConceptosClasificados, ids_empleado: list) -> dict:
    """Totales de un conjunto de trabajadores calculados en Python (para el log y las pruebas).

    Los informativos NO entran en deducciones (ver PATRONES_CONCEPTOS_INFORMATIVOS).
    """
    ids_empleado = list(ids_empleado)
    percepciones = _suma_de_conceptos(pivote, clasificados.percepciones, ids_empleado)
    deducciones = _suma_de_conceptos(pivote, clasificados.deducciones, ids_empleado)
    obligaciones = _suma_de_conceptos(pivote, clasificados.obligaciones, ids_empleado)
    return {"trabajadores": len(ids_empleado),
            "percepciones": round(percepciones, 2), "deducciones": round(deducciones, 2),
            "neto": round(percepciones - deducciones, 2), "obligaciones": round(obligaciones, 2)}


# ──────────────────────────────────────────────
# 2. PLAN DE COLUMNAS
# ──────────────────────────────────────────────
@dataclass
class ColumnaDeReporte:
    titulo: str
    rol: str                          # ver ROLES_* arriba
    id_concepto: int | None = None    # solo para columnas de concepto


def construir_plan_de_columnas(clasificados: ConceptosClasificados, agrupa_por_departamento: bool,
                               incluir_obligaciones: bool) -> list[ColumnaDeReporte]:
    """Orden fijo del layout (sección 3.2 de la especificación)."""
    def de_concepto(concepto: ConceptoDeRaya, rol: str, sufijo: str = "") -> ColumnaDeReporte:
        return ColumnaDeReporte(f"{concepto.numero} {concepto.descripcion}{sufijo}", rol, concepto.id_concepto)

    columnas = [ColumnaDeReporte("Código", "codigo"), ColumnaDeReporte("Nombre", "nombre"),
                ColumnaDeReporte("NSS", "nss"), ColumnaDeReporte("RFC", "rfc")]
    if not agrupa_por_departamento:  # si se agrupa por departamento, la columna sobra
        columnas.append(ColumnaDeReporte("Departamento", "departamento"))
    columnas += [ColumnaDeReporte("Salario diario", "salario"), ColumnaDeReporte("SDI", "sdi"),
                 ColumnaDeReporte("Días pagados", "dias")]
    columnas += [de_concepto(c, "percepcion") for c in clasificados.percepciones]
    columnas.append(ColumnaDeReporte("Total percepciones", "total_percepciones"))
    columnas += [de_concepto(c, "deduccion") for c in clasificados.deducciones]
    columnas.append(ColumnaDeReporte("Total deducciones", "total_deducciones"))
    columnas += [de_concepto(c, "informativo", " (informativo)") for c in clasificados.informativos]
    columnas.append(ColumnaDeReporte("Neto a pagar", "neto"))
    if incluir_obligaciones:
        columnas += [de_concepto(c, "obligacion") for c in clasificados.obligaciones]
        columnas.append(ColumnaDeReporte("Total obligaciones", "total_obligaciones"))
        columnas.append(ColumnaDeReporte("Costo total", "costo_total"))
    return columnas


class PlanDeColumnas:
    """Responde '¿en qué letra cae X?' para armar fórmulas sin números mágicos."""

    def __init__(self, columnas: list[ColumnaDeReporte]):
        self.columnas = columnas

    def letra_de_indice(self, indice: int) -> str:
        return get_column_letter(indice + 1)

    def indices_de_rol(self, rol: str) -> list[int]:
        return [i for i, c in enumerate(self.columnas) if c.rol == rol]

    def letra_del_rol(self, rol: str) -> str:
        return self.letra_de_indice(self.indices_de_rol(rol)[0])

    def rango_de_rol(self, rol: str) -> tuple[str, str] | None:
        """(primera_letra, última_letra) de las columnas de ese rol (siempre contiguas)."""
        indices = self.indices_de_rol(rol)
        return (self.letra_de_indice(indices[0]), self.letra_de_indice(indices[-1])) if indices else None

    @property
    def cantidad(self) -> int:
        return len(self.columnas)


def _formula_suma_de_fila(plan: PlanDeColumnas, rol_de_conceptos: str, fila: int) -> str:
    rango = plan.rango_de_rol(rol_de_conceptos)
    return f"=SUM({rango[0]}{fila}:{rango[1]}{fila})" if rango else "=0"


def construir_formula_de_columna_calculada(plan: PlanDeColumnas, rol: str, fila: int) -> str | None:
    """Fórmulas de totales/neto por fila; None si la columna no es calculada.

    Son fórmulas y no valores pegados para que, si el usuario corrige una celda,
    el reporte recalcule.
    """
    if rol == "total_percepciones":
        return _formula_suma_de_fila(plan, "percepcion", fila)
    if rol == "total_deducciones":
        return _formula_suma_de_fila(plan, "deduccion", fila)
    if rol == "neto":
        return f"={plan.letra_del_rol('total_percepciones')}{fila}-{plan.letra_del_rol('total_deducciones')}{fila}"
    if rol == "total_obligaciones":
        return _formula_suma_de_fila(plan, "obligacion", fila)
    if rol == "costo_total":
        return f"={plan.letra_del_rol('total_percepciones')}{fila}+{plan.letra_del_rol('total_obligaciones')}{fila}"
    return None


# ──────────────────────────────────────────────
# 3. ESCRITURA DE LA HOJA PRINCIPAL
# ──────────────────────────────────────────────
@dataclass
class ContextoDeEscritura:
    hoja: object
    plan: PlanDeColumnas
    pivote: pd.DataFrame
    dias_pagados: dict
    columna_nss_crudo: int
    control_nss: str


@dataclass
class UbicacionesEscritas:
    """Dónde quedó cada cosa, para que la hoja Resumen pueda apuntar con fórmulas."""
    primera_fila_datos: int = PRIMERA_FILA_DE_DATOS
    ultima_fila_trabajador: int = PRIMERA_FILA_DE_DATOS
    fila_total_general: int = 0
    fila_subtotal_por_grupo: dict = field(default_factory=dict)


def _escribir_encabezado_del_reporte(hoja, encabezado: EncabezadoListaDeRaya, ruta_logo: str | None = None):
    """Filas 1-4: empresa, título y subtítulos con logo, a través del helper común de todos los reportes."""
    titulo = (f"Lista de raya del {formatear_fecha_con_mes_abreviado(encabezado.fecha_inicio)} al "
              f"{formatear_fecha_con_mes_abreviado(encabezado.fecha_fin)}")
    texto_periodos = encabezado.texto_periodos or (
        f"Periodo {encabezado.nombre_tipo_periodo} No. {encabezado.numero_periodo} · "
        f"Ejercicio {encabezado.ejercicio}")
    escribir_encabezado_reporte(
        hoja, encabezado.empresa, titulo,
        [texto_periodos, f"Generado: {formatear_fecha_hora(encabezado.generado)}"], ruta_logo)


def _escribir_encabezados_de_columnas(hoja, plan: PlanDeColumnas):
    for indice, columna in enumerate(plan.columnas, start=1):
        # Los informativos llevan encabezado gris para que se note que no suman.
        color = {"informativo": GRIS_INFORMATIVO, "neto": VERDE_NETO}.get(columna.rol, AZUL_ENCABEZADO)
        estilizar_encabezado(hoja.cell(row=FILA_ENCABEZADO_TABLA, column=indice, value=columna.titulo),
                             color_fondo=color, ajustar_texto=True)
    hoja.row_dimensions[FILA_ENCABEZADO_TABLA].height = 45


def _valor_de_trabajador(contexto: ContextoDeEscritura, columna: ColumnaDeReporte, registro):
    """Valor (no fórmula) de una columna para un trabajador."""
    if columna.rol in ROLES_DE_CONCEPTO:
        pivote = contexto.pivote
        if columna.id_concepto not in pivote.columns:
            return 0.0
        return float(pivote.at[registro.IdEmpleado, columna.id_concepto])
    if columna.rol == "dias":
        return contexto.dias_pagados.get(registro.IdEmpleado)
    por_rol = {"codigo": registro.Codigo, "nombre": registro.Nombre, "rfc": registro.RFC,
               "departamento": registro.Departamento, "salario": registro.SalarioDiario, "sdi": registro.SDI}
    valor = por_rol.get(columna.rol)
    return None if valor is not None and pd.isna(valor) else valor


def _escribir_fila_de_trabajador(contexto: ContextoDeEscritura, fila: int, registro, color_banda: str):
    hoja, plan = contexto.hoja, contexto.plan
    # El neto va en verde pero siguiendo la misma alternancia de banda que el resto de la fila.
    color_neto = color_neto_de_banda(color_banda)
    for indice, columna in enumerate(plan.columnas):
        numero_columna = indice + 1
        if columna.rol == "nss":
            escribir_nss_en_fila(hoja, fila, numero_columna, contexto.columna_nss_crudo,
                                 contexto.control_nss, registro.NSS)
            celda = hoja.cell(row=fila, column=numero_columna)
        else:
            formula = construir_formula_de_columna_calculada(plan, columna.rol, fila)
            celda = hoja.cell(row=fila, column=numero_columna,
                              value=formula if formula else _valor_de_trabajador(contexto, columna, registro))
        estilizar_celda_de_datos(
            celda, color_neto if columna.rol == "neto" else color_banda,
            negrita=columna.rol in ROLES_EN_NEGRITA,
            formato_numero=FORMATO_IMPORTE if columna.rol in ROLES_CON_FORMATO_IMPORTE else None,
            color_texto="7F7F7F" if columna.rol == "informativo" else None)


def _escribir_fila_de_totales(hoja, plan: PlanDeColumnas, fila: int, rango_filas: tuple[int, int],
                              texto_en_nombre: str, color_fondo: str):
    """Fila de 'Subtotal ...' o 'TOTAL GENERAL' con SUBTOTAL(9, ...) en cada columna sumable.

    El texto va en la columna Nombre (no en Código) para no engordar la cuenta
    SUBTOTAL(103) de trabajadores, que cuenta celdas llenas de la columna A.
    SUBTOTAL(9) ignora a otros SUBTOTAL dentro de su rango; por eso el total
    general puede abarcar también las filas de subtotal sin duplicar importes.
    """
    inicio, fin = rango_filas
    for indice, columna in enumerate(plan.columnas):
        letra = plan.letra_de_indice(indice)
        valor = None
        if indice == 1:
            valor = texto_en_nombre
        elif columna.rol in ROLES_CON_IMPORTE_SUMABLE:
            valor = f"=SUBTOTAL(9,{letra}{inicio}:{letra}{fin})"
        celda = hoja.cell(row=fila, column=indice + 1, value=valor)
        estilizar_celda_de_datos(
            celda, color_neto_de_totales() if columna.rol == "neto" else color_fondo, negrita=True,
            formato_numero=FORMATO_IMPORTE if columna.rol in ROLES_CON_IMPORTE_SUMABLE else None)


def _escribir_titulo_de_grupo(hoja, plan: PlanDeColumnas, fila: int, texto: str):
    for indice in range(plan.cantidad):
        celda = hoja.cell(row=fila, column=indice + 1, value=texto if indice == 1 else None)
        estilizar_celda_de_datos(celda, color_suave_del_azul(0.80), negrita=True)


def _texto_de_trabajadores(cantidad: int) -> str:
    return f"{cantidad} trabajador" + ("" if cantidad == 1 else "es")


def _escribir_cuerpo(contexto: ContextoDeEscritura, grupos: list[GrupoDeTrabajadores]) -> UbicacionesEscritas:
    hoja, plan = contexto.hoja, contexto.plan
    ubicaciones = UbicacionesEscritas()
    fila = PRIMERA_FILA_DE_DATOS
    for grupo in grupos:
        if grupo.titulo:
            _escribir_titulo_de_grupo(hoja, plan, fila, grupo.titulo)
            fila += 1
        primera_del_grupo = fila
        # La banda se reinicia en cada grupo: la primera fila de cada grupo es blanca.
        for numero_en_grupo, registro in enumerate(grupo.trabajadores.itertuples(index=False), start=1):
            _escribir_fila_de_trabajador(contexto, fila, registro, color_de_banda(numero_en_grupo))
            fila += 1
        ubicaciones.ultima_fila_trabajador = fila - 1
        if grupo.titulo:
            _escribir_fila_de_totales(
                hoja, plan, fila, (primera_del_grupo, fila - 1),
                f"Subtotal {grupo.nombre} — {_texto_de_trabajadores(len(grupo.trabajadores))}", FONDO_TOTAL)
            ubicaciones.fila_subtotal_por_grupo[grupo.nombre] = fila
            fila += 1
    ubicaciones.fila_total_general = fila
    return ubicaciones


def _escribir_total_general(contexto: ContextoDeEscritura, ubicaciones: UbicacionesEscritas,
                            cantidad_trabajadores: int):
    hoja, plan = contexto.hoja, contexto.plan
    fila = ubicaciones.fila_total_general
    _escribir_fila_de_totales(
        hoja, plan, fila, (ubicaciones.primera_fila_datos, ubicaciones.ultima_fila_trabajador),
        f"TOTAL GENERAL — {_texto_de_trabajadores(cantidad_trabajadores)}", color_suave_del_azul(0.60))

    letra_codigo, letra_neto = plan.letra_de_indice(0), plan.letra_del_rol("neto")
    bloque = [("Trabajadores procesados:",
               f"=SUBTOTAL(103,{letra_codigo}{ubicaciones.primera_fila_datos}:"
               f"{letra_codigo}{ubicaciones.ultima_fila_trabajador})", "0"),
              ("Neto a pagar total:", f"={letra_neto}{fila}", FORMATO_IMPORTE)]
    for desplazamiento, (etiqueta, formula, formato) in enumerate(bloque, start=2):
        etiqueta_celda = hoja.cell(row=fila + desplazamiento, column=2, value=etiqueta)
        etiqueta_celda.font = Font(bold=True, name="Calibri", size=10)
        etiqueta_celda.alignment = Alignment(horizontal="right")
        valor = hoja.cell(row=fila + desplazamiento, column=3, value=formula)
        valor.font = Font(bold=True, name="Calibri", size=10)
        valor.number_format = formato
        valor.alignment = Alignment(horizontal="right")


def _aplicar_anchos(hoja, plan: PlanDeColumnas):
    anchos_por_rol = {"codigo": 10, "nombre": 32, "nss": 16, "rfc": 16, "departamento": 20, "dias": 9}
    for indice, columna in enumerate(plan.columnas):
        hoja.column_dimensions[plan.letra_de_indice(indice)].width = anchos_por_rol.get(columna.rol, 14)


def _preparar_hoja_principal(libro: Workbook, nombre_hoja: str, encabezado: EncabezadoListaDeRaya,
                             plan: PlanDeColumnas, nss_con_guiones: bool, ruta_logo: str | None = None):
    hoja = libro.create_sheet(nombre_hoja)
    _escribir_encabezado_del_reporte(hoja, encabezado, ruta_logo)
    _escribir_encabezados_de_columnas(hoja, plan)
    # Columna auxiliar oculta con el NSS crudo, justo después de la tabla; el switch Sí/No va
    # en la fila 2, a la derecha de la tabla (donde no estorba al autofiltro).
    columna_nss_crudo = plan.cantidad + 1
    hoja.cell(row=FILA_ENCABEZADO_TABLA, column=columna_nss_crudo, value="NSS (crudo)")
    hoja.column_dimensions[get_column_letter(columna_nss_crudo)].hidden = True
    control_nss = agregar_control_nss(hoja, fila=2, columna_etiqueta=plan.cantidad + 2,
                                      con_guiones=nss_con_guiones)
    return hoja, columna_nss_crudo, control_nss


def _agrupar_columnas_para_mostrar_solo_el_neto(hoja, plan: PlanDeColumnas):
    """Agrupadores (outline) de Excel para poder ocultar el detalle y dejar a la vista solo el neto.

    Quedan DOS grupos: lo que está entre Nombre y Neto (NSS, RFC, sueldos, percepciones y
    deducciones) y lo que está después del Neto (obligaciones patronales y costo). Al pulsar el
    botón "1" arriba a la izquierda de la hoja, solo se ve Código, Nombre y Neto: justo lo que se
    le enseña al representante legal. El botón "2" vuelve a mostrar todo.

    OJO: no se usa `column_dimensions.group(...)` de openpyxl porque fusiona las dimensiones y
    pierde el ancho individual de cada columna; se marca el nivel columna por columna.
    """
    posicion_del_neto = plan.indices_de_rol("neto")
    if not posicion_del_neto:
        return
    indice_neto = posicion_del_neto[0]
    columnas_de_detalle = list(range(2, indice_neto)) + list(range(indice_neto + 1, plan.cantidad))
    for indice in columnas_de_detalle:
        hoja.column_dimensions[plan.letra_de_indice(indice)].outlineLevel = 1
    # El botón +/- de cada grupo queda a su IZQUIERDA (en Nombre y en Neto), no a su derecha:
    # así el de las obligaciones no cae en una columna vacía fuera de la tabla.
    hoja.sheet_properties.outlinePr.summaryRight = False
    nota = hoja.cell(row=FILA_ENCABEZADO_TABLA - 1, column=1,
                     value="Botones 1 / 2 (arriba a la izquierda): 1 = solo el neto, 2 = todo el detalle.")
    nota.font = Font(italic=True, size=9, color="7F7F7F", name="Calibri")


def _terminar_hoja_principal(hoja, plan: PlanDeColumnas, ubicaciones: UbicacionesEscritas):
    _agrupar_columnas_para_mostrar_solo_el_neto(hoja, plan)
    # Autofiltro sobre encabezado + trabajadores (sin las filas de total general).
    ultima_letra = plan.letra_de_indice(plan.cantidad - 1)
    hoja.auto_filter.ref = f"A{FILA_ENCABEZADO_TABLA}:{ultima_letra}{ubicaciones.ultima_fila_trabajador}"
    # Congela hasta la columna Nombre (B) y debajo del encabezado de la tabla.
    hoja.freeze_panes = f"C{PRIMERA_FILA_DE_DATOS}"
    configurar_impresion_horizontal(hoja, fila_titulos=FILA_ENCABEZADO_TABLA)


# ──────────────────────────────────────────────
# HOJA RESUMEN
# ──────────────────────────────────────────────
def _referencia_a_hoja_principal(letra: str, fila: int, nombre_hoja: str = NOMBRE_HOJA_PRINCIPAL) -> str:
    return f"'{nombre_hoja}'!{letra}{fila}"


def _escribir_tabla(hoja, fila_inicial: int, titulos: list[str], filas: list[list]) -> int:
    """Tabla con encabezado azul y banda; cada celda es (valor, formato). Devuelve la siguiente fila libre."""
    for columna, titulo in enumerate(titulos, start=1):
        estilizar_encabezado(hoja.cell(row=fila_inicial, column=columna, value=titulo), ajustar_texto=True)
    fila = fila_inicial + 1
    for numero, valores in enumerate(filas, start=1):
        for columna, (valor, formato) in enumerate(valores, start=1):
            estilizar_celda_de_datos(hoja.cell(row=fila, column=columna, value=valor),
                                     color_de_banda(numero), formato_numero=formato)
        fila += 1
    return fila + 1


def _filas_resumen_por_concepto(plan: PlanDeColumnas, ubicaciones: UbicacionesEscritas,
                                pivote: pd.DataFrame, ids_empleado: list,
                                nombre_hoja: str = NOMBRE_HOJA_PRINCIPAL) -> list[list]:
    nombres_de_tipo = {"percepcion": "Percepción", "deduccion": "Deducción",
                       "informativo": "Informativo", "obligacion": "Obligación"}
    filas = []
    for indice, columna in enumerate(plan.columnas):
        if columna.rol not in nombres_de_tipo:
            continue
        con_el_concepto = int((pivote.loc[ids_empleado, columna.id_concepto] != 0).sum())
        numero, _, descripcion = columna.titulo.partition(" ")
        formula = "=" + _referencia_a_hoja_principal(plan.letra_de_indice(indice), ubicaciones.fila_total_general,
                                                      nombre_hoja)
        filas.append([(nombres_de_tipo[columna.rol], None), (int(numero), None),
                      (descripcion.replace(" (informativo)", ""), None),
                      (formula, FORMATO_IMPORTE), (con_el_concepto, "0")])
    return filas


def _filas_resumen_por_grupo(plan: PlanDeColumnas, ubicaciones: UbicacionesEscritas,
                             grupos: list[GrupoDeTrabajadores], roles: list[str],
                             nombre_hoja: str = NOMBRE_HOJA_PRINCIPAL) -> list[list]:
    filas = []
    for grupo in grupos:
        fila_origen = ubicaciones.fila_subtotal_por_grupo.get(grupo.nombre, ubicaciones.fila_total_general)
        celdas = [(grupo.nombre or "Todos", None), (len(grupo.trabajadores), "0")]
        celdas += [("=" + _referencia_a_hoja_principal(plan.letra_del_rol(rol), fila_origen, nombre_hoja),
                    FORMATO_IMPORTE) for rol in roles]
        filas.append(celdas)
    return filas


def construir_hoja_resumen(libro: Workbook, plan: PlanDeColumnas, ubicaciones: UbicacionesEscritas,
                           pivote: pd.DataFrame, grupos: list[GrupoDeTrabajadores],
                           ids_empleado: list, incluir_obligaciones: bool,
                           nombre_hoja_principal: str = NOMBRE_HOJA_PRINCIPAL):
    """Réplica vertical de la sección 'Total General' de ContpaqI, para cuadrar.

    Los importes son fórmulas que apuntan a la hoja principal: si alguien corrige
    una celda allá, el resumen se actualiza. Con la salida "por periodo" la hoja principal
    del resumen es "Concentrado" (por eso el nombre se recibe como parámetro).
    """
    hoja = libro.create_sheet(NOMBRE_HOJA_RESUMEN)
    hoja.cell(row=1, column=1, value="Resumen de la lista de raya").font = Font(bold=True, size=14, name="Calibri")

    siguiente = _escribir_tabla(
        hoja, 3, ["Tipo", "Número", "Descripción", "Importe total", "Nº de trabajadores con el concepto"],
        _filas_resumen_por_concepto(plan, ubicaciones, pivote, ids_empleado, nombre_hoja_principal))

    roles = ["total_percepciones", "total_deducciones", "neto"] + (["total_obligaciones"] if incluir_obligaciones else [])
    titulos = ["Grupo", "Trabajadores", "Total percepciones", "Total deducciones", "Neto"] + \
              (["Total obligaciones"] if incluir_obligaciones else [])
    siguiente = _escribir_tabla(hoja, siguiente + 1, titulos,
                                _filas_resumen_por_grupo(plan, ubicaciones, grupos, roles, nombre_hoja_principal))

    total_general = [[("TOTAL GENERAL", None), (len(ids_empleado), "0")]
                     + [("=" + _referencia_a_hoja_principal(plan.letra_del_rol(rol), ubicaciones.fila_total_general,
                                                             nombre_hoja_principal),
                         FORMATO_IMPORTE) for rol in roles]]
    _escribir_tabla(hoja, siguiente + 1, titulos, total_general)

    for columna, ancho in zip("ABCDEF", (22, 14, 42, 18, 20, 18)):
        hoja.column_dimensions[columna].width = ancho
    hoja.row_dimensions[3].height = 32


# ──────────────────────────────────────────────
# 4. CONSTRUCTOR PRINCIPAL (sin base de datos)
# ──────────────────────────────────────────────
def _preparar_trabajadores(df_empleados: pd.DataFrame, pivote: pd.DataFrame,
                           opciones: dict) -> tuple[pd.DataFrame, list[str]]:
    """Solo entra quien tenga movimientos en el periodo.

    NO se filtra por estado: un empleado dado de baja dentro del periodo sí cobró.
    """
    advertencias = []
    con_movimientos = df_empleados[df_empleados["IdEmpleado"].isin(pivote.index)]
    faltantes = set(pivote.index) - set(df_empleados["IdEmpleado"])
    if faltantes and not opciones.get("ids_departamento"):
        advertencias.append(f"{len(faltantes)} empleado(s) con movimientos no se encontraron en el "
                            f"catálogo de empleados y no se incluyeron.")
    return con_movimientos, advertencias


def _lineas_de_resumen_para_el_log(totales: dict, incluir_obligaciones: bool,
                                   totales_por_grupo: list[tuple[str, dict]]) -> list[str]:
    lineas = [f"Trabajadores: {totales['trabajadores']}",
              f"Total percepciones: ${totales['percepciones']:,.2f}",
              f"Total deducciones: ${totales['deducciones']:,.2f}",
              f"Neto general: ${totales['neto']:,.2f}"]
    if incluir_obligaciones:
        lineas.append(f"Total obligaciones: ${totales['obligaciones']:,.2f}")
    if len(totales_por_grupo) > 1:
        lineas += [f"  {nombre}: {t['trabajadores']} trabajador(es), neto ${t['neto']:,.2f}"
                   for nombre, t in totales_por_grupo]
    return lineas


@dataclass
class ListaEscrita:
    """Lo que quedó escrito en una hoja de lista de raya, para armar el resumen y el log después."""
    nombre_hoja: str
    trabajadores: pd.DataFrame
    grupos: list[GrupoDeTrabajadores]
    plan: PlanDeColumnas
    ubicaciones: UbicacionesEscritas
    pivote: pd.DataFrame
    clasificados: ConceptosClasificados
    advertencias: list[str]
    incluir_obligaciones: bool

    @property
    def ids_empleado(self) -> list:
        return list(self.trabajadores["IdEmpleado"])

    def totales(self) -> dict:
        return calcular_totales(self.pivote, self.clasificados, self.ids_empleado)

    def totales_por_grupo(self) -> list[tuple[str, dict]]:
        return [(g.nombre, calcular_totales(self.pivote, self.clasificados, list(g.trabajadores["IdEmpleado"])))
                for g in self.grupos if g.nombre]


def _crear_libro_sin_hojas() -> Workbook:
    """openpyxl crea una hoja 'Sheet' de fábrica; se quita para que TODAS las hojas se creen con nombre."""
    libro = Workbook()
    libro.remove(libro.active)
    return libro


def _escribir_lista_en_hoja(libro: Workbook, nombre_hoja: str, df_movimientos: pd.DataFrame,
                            df_empleados: pd.DataFrame, encabezado: EncabezadoListaDeRaya,
                            opciones: dict) -> ListaEscrita:
    """Escribe UNA hoja completa de lista de raya (encabezado, tabla, subtotales y total general).

    Es lo que antes hacía construir_libro_lista_de_raya por dentro; se separó para poder
    repetirlo una vez por periodo (salida "por periodo") y una más para el concentrado.
    """
    agrupar_por = opciones.get("agrupar_por", AGRUPAR_POR_DEPARTAMENTO)
    incluir_obligaciones = opciones.get("incluir_obligaciones", True)
    clasificados = clasificar_conceptos(df_movimientos)
    pivote = pivotear_importes(df_movimientos)
    trabajadores, advertencias = _preparar_trabajadores(df_empleados, pivote, opciones)
    if trabajadores.empty:
        raise ValueError("Ningún empleado del filtro tiene movimientos en este periodo.")

    grupos = armar_grupos(trabajadores, agrupar_por)
    plan = PlanDeColumnas(construir_plan_de_columnas(
        clasificados, agrupa_por_departamento=agrupar_por == AGRUPAR_POR_DEPARTAMENTO,
        incluir_obligaciones=incluir_obligaciones))

    hoja, columna_nss_crudo, control_nss = _preparar_hoja_principal(
        libro, nombre_hoja, encabezado, plan, opciones.get("nss_con_guiones", True), opciones.get("ruta_logo"))
    dias_pagados = calcular_dias_pagados(df_movimientos, detectar_concepto_de_sueldo(clasificados.percepciones))
    contexto = ContextoDeEscritura(hoja, plan, pivote, dias_pagados, columna_nss_crudo, control_nss)

    ubicaciones = _escribir_cuerpo(contexto, grupos)
    _escribir_total_general(contexto, ubicaciones, len(trabajadores))
    _aplicar_anchos(hoja, plan)
    _terminar_hoja_principal(hoja, plan, ubicaciones)
    return ListaEscrita(nombre_hoja, trabajadores, grupos, plan, ubicaciones, pivote, clasificados,
                        advertencias, incluir_obligaciones)


def _agregar_hoja_resumen(libro: Workbook, lista: ListaEscrita):
    construir_hoja_resumen(libro, lista.plan, lista.ubicaciones, lista.pivote, lista.grupos, lista.ids_empleado,
                           lista.incluir_obligaciones, lista.nombre_hoja)


def construir_libro_lista_de_raya(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                                  encabezado: EncabezadoListaDeRaya, opciones: dict,
                                  ruta_salida: str) -> ResultadoReporte:
    """Arma el .xlsx a partir de DataFrames (no toca la BD).

    df_movimientos: columnas de reportes.datasets.movimientos.COLUMNAS_MOVIMIENTOS. Pueden venir
                    de varios periodos: la hoja resultante es el CONCENTRADO (importes y días sumados).
    df_empleados:   columnas de reportes.datasets.empleados.COLUMNAS_EMPLEADOS.
    opciones: agrupar_por ('departamento'|'tipo_contrato'|'ninguno'), incluir_obligaciones (bool),
              nss_con_guiones (bool), ids_departamento (lista; solo afecta a las advertencias),
              ruta_logo (opcional; sin logo o con logo dañado el libro sale igual).
    """
    if df_movimientos.empty:
        raise ValueError("El periodo no tiene movimientos. Verifica el periodo y los departamentos elegidos.")

    libro = _crear_libro_sin_hojas()
    lista = _escribir_lista_en_hoja(libro, NOMBRE_HOJA_PRINCIPAL, df_movimientos, df_empleados, encabezado, opciones)
    _agregar_hoja_resumen(libro, lista)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    return ResultadoReporte(
        filas_exportadas=len(lista.trabajadores), trabajadores=len(lista.trabajadores),
        resumen=_lineas_de_resumen_para_el_log(lista.totales(), lista.incluir_obligaciones, lista.totales_por_grupo()),
        advertencias=lista.advertencias)


def _nombre_de_hoja_del_periodo(encabezado: EncabezadoListaDeRaya, nombres_usados: set[str]) -> str:
    """'Periodo 48'; si ya existe (mismo número en dos ejercicios) se le agrega el año: 'Periodo 1-2027'."""
    nombre = f"Periodo {encabezado.numero_periodo}"
    if nombre in nombres_usados:
        nombre = f"{nombre}-{encabezado.ejercicio}"
    return nombre


def construir_libro_lista_de_raya_por_periodo(
        df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
        encabezados_por_periodo: list[tuple[int, EncabezadoListaDeRaya]],
        encabezado_concentrado: EncabezadoListaDeRaya, opciones: dict, ruta_salida: str) -> ResultadoReporte:
    """Salida "por periodo": una hoja por periodo, luego la hoja "Concentrado" y su "Resumen".

    encabezados_por_periodo: [(id_periodo, encabezado)] en orden de fecha; el id es el IdPeriodo
    de df_movimientos. Un periodo sin movimientos no genera hoja (se avisa en las advertencias).
    El "Resumen" describe el concentrado, que es la cifra que se compara contra ContpaqI.
    """
    if df_movimientos.empty:
        raise ValueError("El periodo no tiene movimientos. Verifica el periodo y los departamentos elegidos.")

    libro = _crear_libro_sin_hojas()
    advertencias: list[str] = []
    resumen_por_periodo: list[str] = []
    nombres_usados: set[str] = set()
    for id_periodo, encabezado in encabezados_por_periodo:
        movimientos_del_periodo = df_movimientos[df_movimientos["IdPeriodo"] == id_periodo]
        if movimientos_del_periodo.empty:
            advertencias.append(f"El periodo {encabezado.numero_periodo} no tiene movimientos; se omitió su hoja.")
            continue
        nombre_hoja = _nombre_de_hoja_del_periodo(encabezado, nombres_usados)
        nombres_usados.add(nombre_hoja)
        del_periodo = _escribir_lista_en_hoja(libro, nombre_hoja, movimientos_del_periodo, df_empleados,
                                              encabezado, opciones)
        advertencias += del_periodo.advertencias
        totales = del_periodo.totales()
        resumen_por_periodo.append(f"  {nombre_hoja}: {totales['trabajadores']} trabajador(es), "
                                   f"neto ${totales['neto']:,.2f}")

    concentrado = _escribir_lista_en_hoja(libro, NOMBRE_HOJA_CONCENTRADO, df_movimientos, df_empleados,
                                          encabezado_concentrado, opciones)
    _agregar_hoja_resumen(libro, concentrado)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    lineas = _lineas_de_resumen_para_el_log(concentrado.totales(), concentrado.incluir_obligaciones,
                                            concentrado.totales_por_grupo())
    return ResultadoReporte(
        filas_exportadas=len(concentrado.trabajadores), trabajadores=len(concentrado.trabajadores),
        resumen=lineas + ["Por periodo:"] + resumen_por_periodo,
        advertencias=advertencias + concentrado.advertencias)


# ──────────────────────────────────────────────
# 5. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def _texto_de_periodos_del_encabezado(cobertura: ResultadoCobertura, opciones: dict) -> str | None:
    """'Periodos Semanal 44–48 · Ejercicio 2026' (con el mes al frente si la cobertura es un mes); None si es un periodo."""
    periodos = cobertura.df_periodos
    if len(periodos) == 1:
        return None
    nombre_tipo = str(periodos["NombreTipoPeriodo"].iloc[0]) if "NombreTipoPeriodo" in periodos.columns else ""
    numeros = texto_de_numeros_de_periodo([int(n) for n in periodos["Numero"]])
    ejercicios = ", ".join(str(e) for e in sorted({int(e) for e in periodos["Ejercicio"]}))
    texto = f"Periodos {nombre_tipo} {numeros} · Ejercicio {ejercicios}".replace("  ", " ")
    if opciones.get("cobertura") == COBERTURA_MES:
        texto = f"{NOMBRES_MESES[int(opciones['mes']) - 1]} {int(opciones['ejercicio'])} · {texto}"
    elif opciones.get("cobertura") == COBERTURA_EJERCICIO:
        texto = f"Acumulado del ejercicio · {texto}"
    return texto


def _encabezado_de_periodos(empresa: str, periodos: pd.DataFrame,
                            texto_periodos: str | None = None) -> EncabezadoListaDeRaya:
    """Encabezado que abarca los periodos dados (uno solo: sus datos tal cual; varios: del primero al último)."""
    primero = periodos.iloc[0]
    tiene_nombre_del_tipo = "NombreTipoPeriodo" in periodos.columns
    nombre_tipo = str(primero["NombreTipoPeriodo"]) if tiene_nombre_del_tipo else f"Tipo {int(primero['IdTipoPeriodo'])}"
    return EncabezadoListaDeRaya(
        empresa=empresa, nombre_tipo_periodo=nombre_tipo, numero_periodo=int(primero["Numero"]),
        ejercicio=int(primero["Ejercicio"]), fecha_inicio=periodos["FechaInicio"].min(),
        fecha_fin=periodos["FechaFin"].max(), texto_periodos=texto_periodos)


def _encabezados_por_periodo(empresa: str, cobertura: ResultadoCobertura) -> list[tuple[int, EncabezadoListaDeRaya]]:
    return [(int(fila["IdPeriodo"]), _encabezado_de_periodos(empresa, cobertura.df_periodos.loc[[indice]]))
            for indice, fila in cobertura.df_periodos.iterrows()]


def generar_lista_de_raya(datos_conexion: DatosConexion, base_de_datos: str,
                          ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """opciones: la cobertura (ver reportes.datasets.cobertura: cobertura, id_tipo_periodo, ejercicio,
    id_periodo, id_periodo_hasta, mes, criterio_mes; si solo viene id_periodo es "un periodo"),
    salida ("concentrado" por omisión | "por_periodo"), ids_departamento (lista, opcional),
    agrupar_por, incluir_obligaciones, nss_con_guiones, nombre_empresa y ruta_logo (los llena la GUI)."""
    if opciones.get("cobertura", "periodo") == "periodo" and opciones.get("id_periodo") is None:
        raise ValueError("Falta elegir el periodo de la lista de raya.")

    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        esquema = EsquemaNominas.descubrir(conexion)
        cobertura = resolver_periodos_de_cobertura_con_conexion(conexion, esquema, opciones)
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        movimientos, advertencias_movimientos = consultar_movimientos(conexion, esquema, cobertura.ids_periodo)
        empresa = opciones.get("nombre_empresa") or obtener_nombre_empresa(conexion, base_de_datos)
    finally:
        conexion.close()

    encabezado = _encabezado_de_periodos(empresa, cobertura.df_periodos,
                                         _texto_de_periodos_del_encabezado(cobertura, opciones))
    if opciones.get("salida") == SALIDA_POR_PERIODO and len(cobertura.ids_periodo) > 1:
        resultado = construir_libro_lista_de_raya_por_periodo(
            movimientos, empleados, _encabezados_por_periodo(empresa, cobertura), encabezado, opciones, ruta_salida)
    else:
        resultado = construir_libro_lista_de_raya(movimientos, empleados, encabezado, opciones, ruta_salida)
    resultado.resumen.insert(0, f"Cobertura: {cobertura.descripcion}")
    resultado.advertencias = advertencias_movimientos + cobertura.advertencias + resultado.advertencias
    return resultado
