"""Reporte: Provisión de aguinaldo, vacaciones y prima vacacional (ESTIMACIÓN al corte).

Para el cierre contable mensual: cuánto se ha "devengado" a la fecha de corte por
aguinaldo, vacaciones y prima vacacional de cada trabajador activo. Es una ESTIMACIÓN
con la regla general de la ley; NO sustituye el cálculo de ContpaqI (que considera
faltas, incapacidades, SDI, etc.).

Reglas (las mismas que las fórmulas de Excel de la hoja; los PARÁMETROS son celdas amarillas
que el usuario puede cambiar y todo se recalcula):
  * Aguinaldo proporcional = días de aguinaldo (15) x días trabajados del año / 365 x salario diario.
    "Días trabajados del año" cuenta desde el 1-Ene (o desde el ingreso, si fue este año) hasta el corte.
  * Vacaciones devengadas = días de vacaciones del año de servicio en curso (tabla LFT 2023) x días
    transcurridos desde el último aniversario / 365 x salario diario. Solo se provisiona lo DEVENGADO;
    el saldo de días ya disfrutados no se conoce y no se descuenta.
  * Prima vacacional = vacaciones devengadas x 25 %.

Tabla LFT 2023 (reforma "vacaciones dignas"): año de servicio 1 = 12 días, 2 = 14, 3 = 16, 4 = 18,
5 = 20, 6 a 10 = 22 y de ahí +2 días cada 5 años (11-15 = 24, 16-20 = 26...).

Estructura del archivo (para depurar sin contexto previo):
  1. Preparación (funciones puras): tabla LFT, cálculo Python (espejo de las fórmulas) y filtro de trabajadores.
  2. Escritura de la hoja "Provisión" con parámetros amarillos y fórmulas.
  3. construir_libro_provision_aguinaldo_vacaciones(): une todo SIN base de datos.
  4. generar_provision_aguinaldo_vacaciones(): consulta la BD y llama al constructor.

opciones que lee este generador:
  fecha_corte (date o texto; default hoy) · dias_aguinaldo (default 15) · porcentaje_prima_vacacional (default 25)
  ids_departamento (lista, opcional) · nombre_empresa · ruta_logo
"""

import datetime
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font

from acceso_datos.conexion import DatosConexion
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.formato_fechas import formatear_fecha_con_mes_abreviado
from exportacion.tabla_reporte import (
    ColumnaDeTabla, GrupoDeFilas, escribir_encabezado_del_reporte, escribir_parametro_editable,
    escribir_tabla_completa)
from mapeo_esquema.mapeo_columnas import MENSAJE_DIAGNOSTICO, EsquemaIncompletoError
from reportes.datasets.contexto_de_generacion import (
    conexion_con_esquema, nombre_de_empresa_para_encabezado, opciones_con_nombre_de_empresa)
from reportes.datasets.empleados import consultar_empleados
from reportes.datasets.fechas_laborales import (
    calcular_antiguedad, consultar_fechas_laborales, convertir_a_fecha, esquema_tiene_fecha_de_alta, sumar_anios)
from reportes.registro import ResultadoReporte

NOMBRE_HOJA = "Provisión"
FILA_PARAMETROS = 6
FILA_ENCABEZADO_TABLA = 12
DIAS_DE_AGUINALDO_POR_OMISION = 15.0
PORCENTAJE_PRIMA_POR_OMISION = 25.0
DIAS_DEL_ANIO = 365
LEYENDA_ESTIMACION = "ESTIMACIÓN: no sustituye el cálculo de ContpaqI."

# Referencias absolutas de las celdas de parámetros (columna C, filas 6 a 9); las fórmulas apuntan a ellas.
CELDA_FECHA_CORTE = f"$C${FILA_PARAMETROS}"
CELDA_DIAS_AGUINALDO = f"$C${FILA_PARAMETROS + 1}"
CELDA_PORCENTAJE_PRIMA = f"$C${FILA_PARAMETROS + 2}"
CELDA_DIAS_DEL_ANIO = f"$C${FILA_PARAMETROS + 3}"


# ──────────────────────────────────────────────
# 1. PREPARACIÓN (funciones puras)
# ──────────────────────────────────────────────
def dias_de_vacaciones_lft(anio_de_servicio: int) -> int:
    """Días de vacaciones de la LFT (reforma 2023) para el año de servicio 1, 2, 3...

    Años 1 a 5: 12, 14, 16, 18, 20 (10 + 2 por año). A partir del 6.º: 22 y +2 cada 5 años.
    """
    if anio_de_servicio < 1:
        return 0
    if anio_de_servicio <= 5:
        return 10 + 2 * anio_de_servicio
    return 22 + 2 * ((anio_de_servicio - 6) // 5)


def redondear_a_centavos(valor: float) -> float:
    """Redondeo "de Excel" (mitad hacia arriba) a 2 decimales.

    round() de Python usa binario y mitad-al-par: 109.2775 puede salir 109.27 mientras que la
    función ROUND de Excel da 109.28. Como este cálculo es el espejo de las fórmulas de la hoja,
    debe redondear igual para que el log y el Excel coincidan al centavo.
    """
    return float(Decimal(repr(float(valor))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


@dataclass(frozen=True)
class ProvisionDeTrabajador:
    anios_cumplidos: int
    dias_trabajados_en_el_anio: int
    aguinaldo: float
    dias_de_vacaciones: int
    dias_desde_el_aniversario: int
    vacaciones: float
    prima_vacacional: float

    @property
    def total(self) -> float:
        return redondear_a_centavos(self.aguinaldo + self.vacaciones + self.prima_vacacional)


def calcular_provision_de_trabajador(fecha_ingreso: datetime.date, salario_diario: float,
                                     fecha_corte: datetime.date, dias_aguinaldo: float,
                                     porcentaje_prima: float) -> ProvisionDeTrabajador:
    """Espejo en Python de las fórmulas de la hoja (para el log y para verificar el Excel)."""
    anios = calcular_antiguedad(fecha_ingreso, fecha_corte)[0] if fecha_ingreso <= fecha_corte else 0
    inicio_del_anio = max(fecha_ingreso, datetime.date(fecha_corte.year, 1, 1))
    dias_trabajados = max(0, (fecha_corte - inicio_del_anio).days + 1)
    aguinaldo = redondear_a_centavos(dias_aguinaldo * dias_trabajados / DIAS_DEL_ANIO * salario_diario)

    dias_vacaciones = dias_de_vacaciones_lft(anios + 1)
    dias_desde_aniversario = max(0, min(DIAS_DEL_ANIO, (fecha_corte - sumar_anios(fecha_ingreso, anios)).days + 1))
    vacaciones = redondear_a_centavos(dias_vacaciones * dias_desde_aniversario / DIAS_DEL_ANIO * salario_diario)
    prima = redondear_a_centavos(vacaciones * (porcentaje_prima / 100))
    return ProvisionDeTrabajador(anios, dias_trabajados, aguinaldo, dias_vacaciones, dias_desde_aniversario,
                                 vacaciones, prima)


def seleccionar_trabajadores_a_provisionar(df_empleados: pd.DataFrame, df_fechas: pd.DataFrame,
                                           fecha_corte: datetime.date) -> tuple[pd.DataFrame, list[str]]:
    """Trabajadores activos al corte con fecha de ingreso válida. Devuelve también las advertencias.

    "Activo": si la BD trae estado, se confía en él; si no, se descarta a quien tenga una fecha de baja
    anterior o igual al corte.
    """
    advertencias = []
    unidos = df_empleados.merge(df_fechas, on="IdEmpleado", how="left")
    hay_estado = unidos["EsActivo"].notna().any()
    activos = unidos[unidos["EsActivo"] == 1] if hay_estado else unidos[
        ~(unidos["FechaBaja"].notna() & (unidos["FechaBaja"] <= pd.Timestamp(fecha_corte)))]

    sin_ingreso = activos[activos["FechaAlta"].isna()]
    if len(sin_ingreso):
        codigos = ", ".join(str(c) for c in sin_ingreso["Codigo"].head(8)) + ("…" if len(sin_ingreso) > 8 else "")
        advertencias.append(f"{len(sin_ingreso)} trabajador(es) activos no tienen fecha de ingreso y no se "
                            f"incluyeron: {codigos}.")
    con_ingreso = activos[activos["FechaAlta"].notna()]
    ingresan_despues = con_ingreso[con_ingreso["FechaAlta"] > pd.Timestamp(fecha_corte)]
    if len(ingresan_despues):
        advertencias.append(f"{len(ingresan_despues)} trabajador(es) ingresan después de la fecha de corte "
                            f"({fecha_corte:%d/%m/%Y}) y no se incluyeron.")
    elegibles = con_ingreso[con_ingreso["FechaAlta"] <= pd.Timestamp(fecha_corte)]
    sin_salario = int((elegibles["SalarioDiario"].fillna(0) <= 0).sum())
    if sin_salario:
        advertencias.append(f"{sin_salario} trabajador(es) no tienen salario diario; su provisión sale en cero.")
    return elegibles.assign(_orden=elegibles["Codigo"].astype(str).str.zfill(12)).sort_values("_orden").drop(
        columns=["_orden"]).reset_index(drop=True), advertencias


# ──────────────────────────────────────────────
# 2. ESCRITURA DE LA HOJA
# ──────────────────────────────────────────────
def _columnas_de_la_hoja() -> list[ColumnaDeTabla]:
    return [ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 32), ColumnaDeTabla("Departamento", 20),
            ColumnaDeTabla("Fecha de ingreso", 13, "fecha", alineacion="center"),
            ColumnaDeTabla("Salario diario", 13, "importe"),
            ColumnaDeTabla("Antigüedad (años cumplidos)", 13, "entero"),
            ColumnaDeTabla("Días trabajados en el año", 13, "entero"),
            ColumnaDeTabla("Aguinaldo proporcional", 16, "importe", suma_en_totales=True),
            ColumnaDeTabla("Días de vacaciones (LFT)", 13, "entero"),
            ColumnaDeTabla("Días desde el último aniversario", 14, "entero"),
            ColumnaDeTabla("Vacaciones devengadas", 16, "importe", suma_en_totales=True),
            ColumnaDeTabla("Prima vacacional", 16, "importe", suma_en_totales=True),
            ColumnaDeTabla("Total provisión", 17, "importe", suma_en_totales=True, en_negrita=True)]


def _fila_con_formulas(registro) -> list:
    """Una fila: datos del trabajador + las fórmulas de provisión (usan {fila} y los parámetros amarillos)."""
    ingreso = "D{fila}"
    return [
        registro.Codigo, registro.Nombre, registro.Departamento, registro.FechaAlta,
        None if pd.isna(registro.SalarioDiario) else float(registro.SalarioDiario),
        # F: años cumplidos. DATEDIF falla si el corte es anterior al ingreso; el IF lo evita al editar la fecha.
        f'=IF({ingreso}>{CELDA_FECHA_CORTE},0,DATEDIF({ingreso},{CELDA_FECHA_CORTE},"Y"))',
        # G: días del año en curso en que el trabajador ya estaba contratado (inclusive).
        f"=MAX(0,{CELDA_FECHA_CORTE}-MAX({ingreso},DATE(YEAR({CELDA_FECHA_CORTE}),1,1))+1)",
        # H: aguinaldo proporcional.
        f"=ROUND({CELDA_DIAS_AGUINALDO}*G{{fila}}/{CELDA_DIAS_DEL_ANIO}*E{{fila}},2)",
        # I: días de vacaciones del año de servicio en curso (= años cumplidos + 1), tabla LFT 2023.
        "=IF(F{fila}+1<=5,10+2*(F{fila}+1),22+2*INT((F{fila}+1-6)/5))",
        # J: días transcurridos desde el último aniversario (inclusive), con tope de un año.
        f"=MAX(0,MIN({CELDA_DIAS_DEL_ANIO},{CELDA_FECHA_CORTE}-EDATE({ingreso},12*F{{fila}})+1))",
        # K: vacaciones devengadas.
        f"=ROUND(I{{fila}}*J{{fila}}/{CELDA_DIAS_DEL_ANIO}*E{{fila}},2)",
        # L: prima vacacional sobre lo devengado.
        f"=ROUND(K{{fila}}*{CELDA_PORCENTAJE_PRIMA},2)",
        # M: total.
        "=H{fila}+K{fila}+L{fila}",
    ]


def _escribir_parametros(hoja, fecha_corte: datetime.date, dias_aguinaldo: float, porcentaje_prima: float):
    """Las 4 celdas amarillas: lo único que el usuario necesita tocar."""
    escribir_parametro_editable(hoja, FILA_PARAMETROS, 2, "Fecha de corte:", fecha_corte, formato="fecha")
    escribir_parametro_editable(hoja, FILA_PARAMETROS + 1, 2, "Días de aguinaldo:", dias_aguinaldo, formato="0.##")
    escribir_parametro_editable(hoja, FILA_PARAMETROS + 2, 2, "Prima vacacional:", porcentaje_prima / 100,
                                formato="porcentaje")
    escribir_parametro_editable(hoja, FILA_PARAMETROS + 3, 2, "Días del año:", DIAS_DEL_ANIO, formato="0")
    hoja.cell(row=FILA_PARAMETROS + 4, column=2, value=LEYENDA_ESTIMACION + " Vacaciones LFT 2023: año 1 = 12 días, "
              "2 = 14, 3 = 16, 4 = 18, 5 = 20, 6 a 10 = 22 y +2 cada 5 años.").font = Font(
        name="Calibri", size=9, bold=True, color="C00000")


def _escribir_hoja(hoja, opciones: dict, fecha_corte: datetime.date, dias_aguinaldo: float,
                   porcentaje_prima: float, trabajadores: pd.DataFrame):
    escribir_encabezado_del_reporte(
        hoja, opciones, "Provisión de aguinaldo, vacaciones y prima vacacional",
        [f"Estimación al corte del {formatear_fecha_con_mes_abreviado(fecha_corte)}", LEYENDA_ESTIMACION])
    _escribir_parametros(hoja, fecha_corte, dias_aguinaldo, porcentaje_prima)
    filas = [_fila_con_formulas(r) for r in trabajadores.itertuples(index=False)]
    escribir_tabla_completa(
        hoja, FILA_ENCABEZADO_TABLA, _columnas_de_la_hoja(), [GrupoDeFilas(filas)],
        f"TOTAL PROVISIÓN — {len(filas)} trabajador" + ("" if len(filas) == 1 else "es"),
        congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}")
    hoja.row_dimensions[FILA_ENCABEZADO_TABLA].height = 45


# ──────────────────────────────────────────────
# 3. CONSTRUCTOR PRINCIPAL (sin base de datos)
# ──────────────────────────────────────────────
def calcular_totales_de_provision(trabajadores: pd.DataFrame, fecha_corte: datetime.date, dias_aguinaldo: float,
                                  porcentaje_prima: float) -> dict[str, float]:
    """Totales calculados en Python (el log y las pruebas los comparan contra lo que Excel recalcula)."""
    calculos = [calcular_provision_de_trabajador(
        r.FechaAlta.date(), 0.0 if pd.isna(r.SalarioDiario) else float(r.SalarioDiario), fecha_corte,
        dias_aguinaldo, porcentaje_prima) for r in trabajadores.itertuples(index=False)]
    return {"aguinaldo": round(sum(c.aguinaldo for c in calculos), 2),
            "vacaciones": round(sum(c.vacaciones for c in calculos), 2),
            "prima": round(sum(c.prima_vacacional for c in calculos), 2),
            "total": round(sum(c.total for c in calculos), 2)}


def _lineas_de_resumen_para_el_log(totales: dict, cantidad: int, fecha_corte: datetime.date) -> list[str]:
    return [f"{LEYENDA_ESTIMACION} Corte: {fecha_corte:%d/%m/%Y}",
            f"Trabajadores incluidos: {cantidad}",
            f"Aguinaldo proporcional: ${totales['aguinaldo']:,.2f}",
            f"Vacaciones devengadas: ${totales['vacaciones']:,.2f}",
            f"Prima vacacional: ${totales['prima']:,.2f}",
            f"Total provisión: ${totales['total']:,.2f}"]


def construir_libro_provision_aguinaldo_vacaciones(df_empleados: pd.DataFrame, df_fechas: pd.DataFrame,
                                                   ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Arma el .xlsx a partir de DataFrames (no toca la BD).

    df_empleados: columnas de COLUMNAS_EMPLEADOS. df_fechas: columnas de COLUMNAS_FECHAS_LABORALES.
    """
    fecha_corte = convertir_a_fecha(opciones["fecha_corte"]) if opciones.get("fecha_corte") else datetime.date.today()
    dias_aguinaldo = float(opciones.get("dias_aguinaldo", DIAS_DE_AGUINALDO_POR_OMISION))
    porcentaje_prima = float(opciones.get("porcentaje_prima_vacacional", PORCENTAJE_PRIMA_POR_OMISION))
    trabajadores, advertencias = seleccionar_trabajadores_a_provisionar(df_empleados, df_fechas, fecha_corte)
    if trabajadores.empty:
        raise ValueError("No hay trabajadores activos con fecha de ingreso para provisionar al "
                         f"{fecha_corte:%d/%m/%Y}.")

    libro = Workbook()
    hoja = libro.active
    hoja.title = NOMBRE_HOJA
    _escribir_hoja(hoja, opciones, fecha_corte, dias_aguinaldo, porcentaje_prima, trabajadores)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    totales = calcular_totales_de_provision(trabajadores, fecha_corte, dias_aguinaldo, porcentaje_prima)
    return ResultadoReporte(filas_exportadas=len(trabajadores), trabajadores=len(trabajadores),
                            resumen=_lineas_de_resumen_para_el_log(totales, len(trabajadores), fecha_corte),
                            advertencias=advertencias)


# ──────────────────────────────────────────────
# 4. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def generar_provision_aguinaldo_vacaciones(datos_conexion: DatosConexion, base_de_datos: str,
                                           ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Consulta empleados y fechas de ingreso, y arma el libro."""
    with conexion_con_esquema(datos_conexion, base_de_datos) as (conexion, esquema):
        if not esquema_tiene_fecha_de_alta(esquema):
            raise EsquemaIncompletoError(
                "No se encontró la columna de fecha de ingreso de los empleados (se buscó fechaalta, "
                "fechaingreso); sin ella no se puede calcular la antigüedad. " + MENSAJE_DIAGNOSTICO)
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        fechas = consultar_fechas_laborales(conexion, esquema)
        nombre_empresa = nombre_de_empresa_para_encabezado(conexion, base_de_datos, opciones)
    return construir_libro_provision_aguinaldo_vacaciones(
        empleados, fechas, ruta_salida, opciones_con_nombre_de_empresa(opciones, nombre_empresa))
