"""Reporte: Altas y bajas de personal dentro de un rango de fechas.

Pensado para conciliar contra los avisos al IMSS (movimientos afiliatorios) y contra
la plantilla: "¿quién entró y quién salió el mes pasado?".

Estructura del archivo (para depurar sin contexto previo):
  1. Preparación (funciones puras): fechas, detección de cada movimiento y antigüedad.
  2. Escritura de la hoja "Altas y bajas".
  3. construir_libro_altas_bajas(): une todo SIN base de datos.
  4. generar_altas_bajas(): consulta la BD y llama al constructor.

Tipos de movimiento (columna "Tipo de movimiento"):
  * Alta       -> la fecha de alta cae dentro del rango.
  * Reingreso  -> la fecha de reingreso (si la BD la trae) cae dentro del rango y es posterior al alta.
  * Baja       -> la fecha de baja cae dentro del rango.
  Un mismo empleado puede aparecer en dos filas (p. ej. entró y salió en el mismo mes).
  * "Baja (sin fecha)" -> SOLO cuando la BD no trae columna de fecha de baja: se usa el estado del
    empleado (inactivo) y se avisa, porque sin la fecha no se puede saber si salió dentro del rango.

opciones que lee este generador:
  fecha_desde, fecha_hasta (date o texto 'AAAA-MM-DD' / 'DD/MM/AAAA'; default: el mes anterior completo)
  tipo_movimiento ("ambas" | "altas" | "bajas", default "ambas") · ids_departamento (lista, opcional)
  nombre_empresa · ruta_logo
"""

import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from acceso_datos.conexion import DatosConexion
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.formato_fechas import formatear_fecha_con_mes_abreviado
from exportacion.formato_nss import dar_formato_con_guiones, limpiar_nss
from exportacion.tabla_reporte import (
    ColumnaDeTabla, GrupoDeFilas, escribir_encabezado_del_reporte, escribir_tabla_completa)
from mapeo_esquema.mapeo_columnas import MENSAJE_DIAGNOSTICO, EsquemaIncompletoError
from reportes.datasets.contexto_de_generacion import (
    conexion_con_esquema, nombre_de_empresa_para_encabezado, opciones_con_nombre_de_empresa)
from reportes.datasets.empleados import consultar_empleados
from reportes.datasets.fechas_laborales import (
    calcular_antiguedad, consultar_fechas_laborales, convertir_a_fecha, esquema_tiene_fecha_de_alta, esquema_tiene_fecha_de_baja,
    formatear_antiguedad)
from reportes.registro import ResultadoReporte

NOMBRE_HOJA = "Altas y bajas"
FILA_ENCABEZADO_TABLA = 6
TIPO_ALTAS, TIPO_BAJAS, TIPO_AMBAS = "altas", "bajas", "ambas"
MOVIMIENTO_ALTA, MOVIMIENTO_BAJA, MOVIMIENTO_REINGRESO = "Alta", "Baja", "Reingreso"
MOVIMIENTO_BAJA_SIN_FECHA = "Baja (sin fecha)"
COLUMNAS_MOVIMIENTOS_DE_PERSONAL = ["Codigo", "Nombre", "NSS", "RFC", "Departamento", "FechaAlta", "FechaBaja",
                                    "SalarioDiario", "SDI", "TipoMovimiento", "FechaMovimiento", "Antiguedad"]


# ──────────────────────────────────────────────
# 1. PREPARACIÓN (funciones puras)
# ──────────────────────────────────────────────
def rango_del_mes_anterior(hoy: datetime.date) -> tuple[datetime.date, datetime.date]:
    """Del día 1 al último día del mes anterior a `hoy` (el rango por omisión del reporte)."""
    ultimo_dia = hoy.replace(day=1) - datetime.timedelta(days=1)
    return ultimo_dia.replace(day=1), ultimo_dia


def resolver_rango_de_fechas(opciones: dict, hoy: datetime.date | None = None) -> tuple[datetime.date, datetime.date]:
    hoy = hoy or datetime.date.today()
    por_omision_desde, por_omision_hasta = rango_del_mes_anterior(hoy)
    desde = convertir_a_fecha(opciones["fecha_desde"]) if opciones.get("fecha_desde") else por_omision_desde
    hasta = convertir_a_fecha(opciones["fecha_hasta"]) if opciones.get("fecha_hasta") else por_omision_hasta
    if desde > hasta:
        raise ValueError(f"La fecha inicial ({desde:%d/%m/%Y}) es posterior a la final ({hasta:%d/%m/%Y}).")
    return desde, hasta


def _en_rango(fecha, desde: datetime.date, hasta: datetime.date) -> bool:
    return pd.notna(fecha) and desde <= fecha.date() <= hasta


def _movimientos_de_un_empleado(registro, desde: datetime.date, hasta: datetime.date,
                                hay_fecha_de_baja: bool) -> list[tuple[str, pd.Timestamp]]:
    """[(tipo, fecha)] de los movimientos de ese empleado dentro del rango."""
    movimientos = []
    if _en_rango(registro.FechaAlta, desde, hasta):
        movimientos.append((MOVIMIENTO_ALTA, registro.FechaAlta))
    reingreso_posterior_al_alta = pd.isna(registro.FechaAlta) or (
        pd.notna(registro.FechaReingreso) and registro.FechaReingreso > registro.FechaAlta)
    if _en_rango(registro.FechaReingreso, desde, hasta) and reingreso_posterior_al_alta:
        movimientos.append((MOVIMIENTO_REINGRESO, registro.FechaReingreso))
    if _en_rango(registro.FechaBaja, desde, hasta):
        movimientos.append((MOVIMIENTO_BAJA, registro.FechaBaja))
    elif not hay_fecha_de_baja and registro.EsActivo == 0:
        movimientos.append((MOVIMIENTO_BAJA_SIN_FECHA, pd.NaT))
    return movimientos


def _texto_de_antiguedad(registro, tipo: str, fecha_movimiento, hasta: datetime.date, hoy: datetime.date) -> str:
    """Antigüedad al día de la baja; para altas y reingresos, al corte del reporte (nunca en el futuro)."""
    if pd.isna(registro.FechaAlta):
        return ""
    if tipo == MOVIMIENTO_BAJA and pd.notna(fecha_movimiento):
        corte = fecha_movimiento.date()
    else:
        corte = min(hasta, hoy)
    return formatear_antiguedad(*calcular_antiguedad(registro.FechaAlta.date(), corte))


def _tipos_pedidos(tipo_movimiento: str) -> set[str]:
    if tipo_movimiento == TIPO_ALTAS:
        return {MOVIMIENTO_ALTA, MOVIMIENTO_REINGRESO}
    if tipo_movimiento == TIPO_BAJAS:
        return {MOVIMIENTO_BAJA, MOVIMIENTO_BAJA_SIN_FECHA}
    return {MOVIMIENTO_ALTA, MOVIMIENTO_REINGRESO, MOVIMIENTO_BAJA, MOVIMIENTO_BAJA_SIN_FECHA}


def construir_movimientos_de_personal(df_empleados: pd.DataFrame, df_fechas: pd.DataFrame,
                                      desde: datetime.date, hasta: datetime.date, tipo_movimiento: str,
                                      hay_fecha_de_baja: bool = True,
                                      hoy: datetime.date | None = None) -> pd.DataFrame:
    """Una fila por movimiento (alta, reingreso o baja) dentro de [desde, hasta], columnas COLUMNAS_MOVIMIENTOS_DE_PERSONAL."""
    hoy = hoy or datetime.date.today()
    unidos = df_empleados.merge(df_fechas, on="IdEmpleado", how="left")
    pedidos = _tipos_pedidos(tipo_movimiento)
    filas = []
    for registro in unidos.itertuples(index=False):
        for tipo, fecha_movimiento in _movimientos_de_un_empleado(registro, desde, hasta, hay_fecha_de_baja):
            if tipo not in pedidos:
                continue
            filas.append([registro.Codigo, registro.Nombre, registro.NSS, registro.RFC, registro.Departamento,
                          registro.FechaAlta, registro.FechaBaja, registro.SalarioDiario, registro.SDI, tipo,
                          fecha_movimiento, _texto_de_antiguedad(registro, tipo, fecha_movimiento, hasta, hoy)])
    resultado = pd.DataFrame(filas, columns=COLUMNAS_MOVIMIENTOS_DE_PERSONAL)
    resultado["_codigo"] = resultado["Codigo"].astype(str).str.zfill(12)
    return (resultado.sort_values(["FechaMovimiento", "_codigo"], na_position="last")
                     .drop(columns=["_codigo"]).reset_index(drop=True))


# ──────────────────────────────────────────────
# 2. ESCRITURA DE LA HOJA
# ──────────────────────────────────────────────
def _columnas_de_la_hoja() -> list[ColumnaDeTabla]:
    return [ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 34),
            ColumnaDeTabla("NSS", 15, "texto"), ColumnaDeTabla("RFC", 17), ColumnaDeTabla("Departamento", 20),
            ColumnaDeTabla("Fecha de alta", 13, "fecha", alineacion="center"),
            ColumnaDeTabla("Fecha de baja", 13, "fecha", alineacion="center"),
            ColumnaDeTabla("Salario diario", 13, "importe"), ColumnaDeTabla("SDI", 13, "importe"),
            ColumnaDeTabla("Tipo de movimiento", 18, en_negrita=True),
            ColumnaDeTabla("Fecha del movimiento", 14, "fecha", alineacion="center"),
            ColumnaDeTabla("Antigüedad", 18)]


def _fila_de_la_hoja(f) -> list:
    nss = dar_formato_con_guiones(limpiar_nss(f.NSS))
    return [f.Codigo, f.Nombre, nss, f.RFC, f.Departamento, f.FechaAlta, f.FechaBaja, f.SalarioDiario, f.SDI,
            f.TipoMovimiento, f.FechaMovimiento, f.Antiguedad]


def _escribir_conteos_por_tipo(hoja, ubicacion, columna_tipo: int = 10):
    """Bajo la tabla: cuántas altas, reingresos y bajas hay (se actualizan si se filtra la tabla)."""
    letra = get_column_letter(columna_tipo)
    rango = f"{letra}{ubicacion.primera_fila_datos}:{letra}{ubicacion.ultima_fila_cuerpo}"
    fila = ubicacion.fila_total_general + 2
    for desplazamiento, tipo in enumerate((MOVIMIENTO_ALTA, MOVIMIENTO_REINGRESO, MOVIMIENTO_BAJA)):
        etiqueta = hoja.cell(row=fila + desplazamiento, column=2, value=f"{tipo}s:")
        etiqueta.font = Font(bold=True, name="Calibri", size=10)
        etiqueta.alignment = Alignment(horizontal="right")
        valor = hoja.cell(row=fila + desplazamiento, column=3, value=f'=COUNTIF({rango},"{tipo}")')
        valor.font = Font(bold=True, name="Calibri", size=10)
        valor.number_format = "0"


def _escribir_hoja(hoja, opciones: dict, desde: datetime.date, hasta: datetime.date, tipo_movimiento: str,
                   movimientos: pd.DataFrame):
    nombre_de_tipo = {TIPO_ALTAS: "Altas", TIPO_BAJAS: "Bajas", TIPO_AMBAS: "Altas y bajas"}[tipo_movimiento]
    escribir_encabezado_del_reporte(
        hoja, opciones, "Altas y bajas de personal",
        [f"Del {formatear_fecha_con_mes_abreviado(desde)} al {formatear_fecha_con_mes_abreviado(hasta)}",
         f"Movimientos incluidos: {nombre_de_tipo}"])
    filas = [_fila_de_la_hoja(f) for f in movimientos.itertuples(index=False)]
    ubicacion = escribir_tabla_completa(
        hoja, FILA_ENCABEZADO_TABLA, _columnas_de_la_hoja(), [GrupoDeFilas(filas)],
        f"TOTAL — {len(filas)} movimiento" + ("" if len(filas) == 1 else "s"),
        congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}", singular="movimiento", plural="movimientos")
    _escribir_conteos_por_tipo(hoja, ubicacion)


# ──────────────────────────────────────────────
# 3. CONSTRUCTOR PRINCIPAL (sin base de datos)
# ──────────────────────────────────────────────
def _advertencias_de_bajas(df_empleados: pd.DataFrame, df_fechas: pd.DataFrame, hay_fecha_de_baja: bool,
                           tipo_movimiento: str) -> list[str]:
    if tipo_movimiento == TIPO_ALTAS:
        return []
    inactivos = df_empleados.merge(df_fechas, on="IdEmpleado", how="left")
    inactivos = inactivos[inactivos["EsActivo"] == 0]
    if not hay_fecha_de_baja:
        return [f"La base de datos no trae una columna de fecha de baja: las bajas se tomaron del estado del "
                f"empleado ({len(inactivos)} inactivo(s)) y NO se pudo comprobar que cayeran dentro del rango. "
                f"{MENSAJE_DIAGNOSTICO}"]
    sin_fecha = int(inactivos["FechaBaja"].isna().sum())
    return ([f"{sin_fecha} empleado(s) inactivo(s) no tienen fecha de baja capturada y no pueden ubicarse en "
             f"el rango."] if sin_fecha else [])


def construir_libro_altas_bajas(df_empleados: pd.DataFrame, df_fechas: pd.DataFrame, desde: datetime.date,
                                hasta: datetime.date, ruta_salida: str, opciones: dict,
                                hay_fecha_de_baja: bool = True) -> ResultadoReporte:
    """Arma el .xlsx a partir de DataFrames (no toca la BD).

    df_empleados: columnas de COLUMNAS_EMPLEADOS. df_fechas: columnas de COLUMNAS_FECHAS_LABORALES.
    hay_fecha_de_baja: False si el esquema no trae columna de fecha de baja (se usa el estado y se avisa).
    """
    tipo_movimiento = opciones.get("tipo_movimiento", TIPO_AMBAS)
    if tipo_movimiento not in (TIPO_ALTAS, TIPO_BAJAS, TIPO_AMBAS):
        raise ValueError(f"'tipo_movimiento' debe ser 'altas', 'bajas' o 'ambas', no '{tipo_movimiento}'.")
    movimientos = construir_movimientos_de_personal(df_empleados, df_fechas, desde, hasta, tipo_movimiento,
                                                    hay_fecha_de_baja)
    libro = Workbook()
    hoja = libro.active
    hoja.title = NOMBRE_HOJA
    _escribir_hoja(hoja, opciones, desde, hasta, tipo_movimiento, movimientos)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    conteo = movimientos["TipoMovimiento"].value_counts()
    resumen = [f"Rango: {desde:%d/%m/%Y} al {hasta:%d/%m/%Y}",
               f"Altas: {int(conteo.get(MOVIMIENTO_ALTA, 0))} · Reingresos: {int(conteo.get(MOVIMIENTO_REINGRESO, 0))} · "
               f"Bajas: {int(conteo.get(MOVIMIENTO_BAJA, 0) + conteo.get(MOVIMIENTO_BAJA_SIN_FECHA, 0))}"]
    advertencias = _advertencias_de_bajas(df_empleados, df_fechas, hay_fecha_de_baja, tipo_movimiento)
    if movimientos.empty:
        advertencias.append("No hay movimientos de personal en el rango elegido; el archivo se generó vacío.")
    return ResultadoReporte(filas_exportadas=len(movimientos), trabajadores=int(movimientos["Codigo"].nunique()),
                            resumen=resumen, advertencias=advertencias)


# ──────────────────────────────────────────────
# 4. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def generar_altas_bajas(datos_conexion: DatosConexion, base_de_datos: str,
                        ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Consulta empleados + fechas laborales y arma el libro."""
    desde, hasta = resolver_rango_de_fechas(opciones)
    with conexion_con_esquema(datos_conexion, base_de_datos) as (conexion, esquema):
        if not esquema_tiene_fecha_de_alta(esquema):
            raise EsquemaIncompletoError(
                "No se encontró la columna de fecha de alta de los empleados (se buscó fechaalta, "
                "fechaingreso). " + MENSAJE_DIAGNOSTICO)
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        fechas = consultar_fechas_laborales(conexion, esquema)
        hay_fecha_de_baja = esquema_tiene_fecha_de_baja(esquema)
        nombre_empresa = nombre_de_empresa_para_encabezado(conexion, base_de_datos, opciones)
    return construir_libro_altas_bajas(empleados, fechas, desde, hasta, ruta_salida,
                                       opciones_con_nombre_de_empresa(opciones, nombre_empresa), hay_fecha_de_baja)
