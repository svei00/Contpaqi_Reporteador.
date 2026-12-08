"""Pólizas del periodo con sus movimientos, para revisar lo capturado o importado por TXT.

La usan la ventana (pestaña Contabilidad) y el comando `app/consola.py`.
"""

import datetime

from openpyxl import Workbook

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import (TIPO_CONTABILIDAD, clasificar_tipo_sistema, leer_nombres_de_tablas,
                                        obtener_nombre_empresa_contable)
from exportacion import tabla_reporte
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.estilos_excel import AMARILLO_ENTRADA, relleno_solido
from exportacion.formato_fechas import NOMBRES_MESES, formatear_fecha_hora
from reportes.datasets import movimientos_contables
from reportes.datasets import polizas as datos_de_polizas
from reportes.datasets.saldos_contables import PERIODOS_DE_LA_BALANZA
from reportes.registro import ResultadoReporte

POLIZAS_QUE_SE_NOMBRAN = 6

_COLUMNA = tabla_reporte.ColumnaDeTabla
COLUMNAS_DE_POLIZAS = [
    _COLUMNA("Fecha", 11, "fecha"), _COLUMNA("Tipo", 11), _COLUMNA("Folio", 8, "entero", "center"),
    _COLUMNA("Concepto", 52), _COLUMNA("Cargos", 15, "importe", suma_en_totales=True),
    _COLUMNA("Abonos", 15, "importe", suma_en_totales=True),
    _COLUMNA("Diferencia", 12, "importe", suma_en_totales=True),
    _COLUMNA("Movs.", 7, "entero", "center"), _COLUMNA("UUID", 7, "entero", "center"),
    _COLUMNA("Afectada", 9, alineacion="center"), _COLUMNA("Observaciones", 46),
]
COLUMNAS_DE_MOVIMIENTOS = [
    _COLUMNA("Fecha", 11, "fecha"), _COLUMNA("Tipo", 11), _COLUMNA("Folio", 8, "entero", "center"),
    _COLUMNA("#", 5, "entero", "center"), _COLUMNA("Cuenta", 13, "texto"), _COLUMNA("Nombre de la cuenta", 36),
    _COLUMNA("Referencia", 16, "texto"), _COLUMNA("Concepto", 44),
    _COLUMNA("Cargo", 15, "importe", suma_en_totales=True), _COLUMNA("Abono", 15, "importe", suma_en_totales=True),
    _COLUMNA("UUID", 40),
]
COLUMNA_DE_UUID, COLUMNA_DE_OBSERVACIONES = 9, 11


def nombre_de_archivo_de_polizas(ejercicio: int, periodo: int) -> str:
    return f"Polizas {periodo:02d}-{ejercicio}.xlsx"


def _nombre_corto(poliza) -> str:
    return f"{poliza.tipo} {poliza.folio} del {poliza.fecha:%d/%m}"


def _enumerar(polizas: list) -> str:
    nombradas = ", ".join(_nombre_corto(p) for p in polizas[:POLIZAS_QUE_SE_NOMBRAN])
    return nombradas + (", ..." if len(polizas) > POLIZAS_QUE_SE_NOMBRAN else "")


def describir_problemas(polizas: list) -> list[str]:
    """Una línea por clase de problema, nombrando las primeras pólizas que lo tienen."""
    avisos = []
    for problema in (datos_de_polizas.NO_CUADRA, datos_de_polizas.ENCABEZADO_DISTINTO,
                     datos_de_polizas.SIN_MOVIMIENTOS, datos_de_polizas.FOLIO_REPETIDO):
        con_el = [p for p in polizas if problema in p.problemas]
        if con_el:
            avisos.append(f"{problema}: {len(con_el)} póliza(s) ({_enumerar(con_el)}).")
    return avisos


def describir_recordatorios(polizas: list) -> list[str]:
    avisos = []
    sin_afectar = [p for p in polizas if not p.afectada]
    if sin_afectar:
        avisos.append(f"Sin afectar: {len(sin_afectar)} póliza(s), que no suman en la balanza ({_enumerar(sin_afectar)}).")
    sin_uuid = [p for p in polizas if not p.uuids]
    if sin_uuid:
        avisos.append(f"Sin UUID asociado: {len(sin_uuid)} de {len(polizas)} póliza(s).")
    return avisos


def _escribir_hoja(hoja, opciones: dict, titulo: str, columnas: list, filas: list, columna_de_texto: int):
    inicio = tabla_reporte.escribir_encabezado_del_reporte(
        hoja, opciones, titulo, [f"Generado: {formatear_fecha_hora(datetime.datetime.now())}"])
    return tabla_reporte.escribir_tabla_completa(
        hoja, inicio, columnas, [tabla_reporte.GrupoDeFilas(filas)], "Total",
        indice_columna_texto=columna_de_texto, singular="póliza", plural="pólizas")


def _hoja_de_polizas(hoja, polizas: list, periodo_en_texto: str, opciones: dict):
    filas = [[p.fecha, p.tipo, p.folio, p.concepto, p.cargos, p.abonos, "=E{fila}-F{fila}", len(p.movimientos),
              len(p.uuids), "Sí" if p.afectada else "No", ", ".join(p.observaciones)] for p in polizas]
    ubicacion = _escribir_hoja(hoja, opciones, f"Pólizas de {periodo_en_texto}", COLUMNAS_DE_POLIZAS, filas, 3)
    # Rojo: hay un problema. Amarillo: sin afectar (observaciones) o sin UUID (su celda).
    for numero_de_fila, poliza in zip(ubicacion.filas_de_datos, polizas):
        observaciones = hoja.cell(row=numero_de_fila, column=COLUMNA_DE_OBSERVACIONES)
        if poliza.problemas:
            observaciones.fill = relleno_solido(tabla_reporte.ROJO_CLARO)
        elif not poliza.afectada:
            observaciones.fill = relleno_solido(AMARILLO_ENTRADA)
        if not poliza.uuids:
            hoja.cell(row=numero_de_fila, column=COLUMNA_DE_UUID).fill = relleno_solido(AMARILLO_ENTRADA)


def _hoja_de_movimientos(hoja, polizas: list, periodo_en_texto: str, opciones: dict):
    filas = [[p.fecha, p.tipo, p.folio, m.numero, m.cuenta, m.nombre_de_cuenta, m.referencia,
              m.concepto or p.concepto, m.cargo, m.abono, m.uuids] for p in polizas for m in p.movimientos]
    _escribir_hoja(hoja, opciones, f"Movimientos de {periodo_en_texto}", COLUMNAS_DE_MOVIMIENTOS, filas, 7)


def construir_libro_de_polizas(polizas: list, ejercicio: int, periodo: int, ruta_salida: str,
                               opciones: dict) -> ResultadoReporte:
    """Escribe el Excel a partir de datos ya leídos (se puede probar sin base de datos)."""
    if not polizas:
        raise ValueError("Ese periodo no tiene pólizas.")
    periodo_en_texto = f"{NOMBRES_MESES[periodo - 1]} {ejercicio}"
    libro = Workbook()
    libro.active.title = "Pólizas"
    _hoja_de_polizas(libro.active, polizas, periodo_en_texto, opciones)
    _hoja_de_movimientos(libro.create_sheet("Movimientos"), polizas, periodo_en_texto, opciones)
    acomodar_encabezados_del_libro(libro)
    libro.save(ruta_salida)

    afectadas = [p for p in polizas if p.afectada]
    movimientos = sum(len(p.movimientos) for p in polizas)
    return ResultadoReporte(
        filas_exportadas=len(polizas), trabajadores=0,
        resumen=[f"{periodo_en_texto}: {len(polizas)} pólizas, {movimientos} movimientos",
                 f"Afectadas: {len(afectadas)} · cargos {sum(p.cargos for p in afectadas):,.2f} · "
                 f"abonos {sum(p.abonos for p in afectadas):,.2f}"],
        advertencias=describir_problemas(polizas), pendientes=describir_recordatorios(polizas))


def generar_polizas_del_periodo(datos_conexion: DatosConexion, base_de_datos: str, ruta_salida: str,
                                opciones: dict) -> ResultadoReporte:
    """opciones: ejercicio, periodo (1-12), ruta_logo, nombre_empresa."""
    ejercicio, periodo = int(opciones["ejercicio"]), int(opciones["periodo"])
    if periodo not in PERIODOS_DE_LA_BALANZA:
        raise ValueError("El periodo de las pólizas va de 1 a 12.")
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        if clasificar_tipo_sistema(leer_nombres_de_tablas(conexion)) != TIPO_CONTABILIDAD:
            raise ValueError(f"{base_de_datos} no es una base de CONTPAQi Contabilidad.")
        opciones = {**opciones, "nombre_empresa": (opciones.get("nombre_empresa")
                                                   or obtener_nombre_empresa_contable(conexion, base_de_datos))}
        polizas = datos_de_polizas.armar_polizas(
            datos_de_polizas.leer_polizas_del_periodo(conexion, ejercicio, periodo),
            datos_de_polizas.leer_movimientos_del_periodo(conexion, ejercicio, periodo),
            movimientos_contables.leer_uuids(conexion, ejercicio))
    finally:
        conexion.close()
    return construir_libro_de_polizas(polizas, ejercicio, periodo, ruta_salida, opciones)
