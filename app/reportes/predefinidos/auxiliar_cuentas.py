"""Auxiliar de cuentas (CONTPAQi Contabilidad), con conciliación bancaria para las cuentas de banco.

Lo usan la ventana (pestaña Contabilidad) y el comando `app/consola.py`.
"""

import datetime
import os
import warnings

from openpyxl import load_workbook

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import (TIPO_CONTABILIDAD, clasificar_tipo_sistema, leer_nombres_de_tablas,
                                        obtener_nombre_empresa_contable)
from exportacion import auxiliar_excel, conciliacion_excel
from reportes.datasets import movimientos_contables, saldos_contables
from reportes.datasets.auxiliar import (armar_auxiliar, describir_movimientos_sin_afectar, elegir_cuentas,
                                        limpiar_codigo, revisar_contra_saldos_guardados)
from reportes.datasets.balanza import formatear_cuenta
from reportes.datasets.fechas_laborales import convertir_a_fecha
from reportes.registro import ResultadoReporte

FORMATO_DE_FECHA_EN_NOMBRE = "%d-%m-%Y"


def nombre_de_archivo_de_auxiliar(cuenta_desde: str, cuenta_hasta: str, desde: datetime.date | None,
                                  hasta: datetime.date | None) -> str:
    """'Auxiliar de bancos 01-10-2026 al 31-10-2026.xlsx' o 'Auxiliar 205-01-001 a 205-01-002 ....xlsx'."""
    primera, ultima = limpiar_codigo(cuenta_desde), limpiar_codigo(cuenta_hasta)
    primera, ultima = primera or ultima, ultima or primera
    if not primera:
        nombre = "Auxiliar de bancos"
    elif primera == ultima:
        nombre = f"Auxiliar {formatear_cuenta(primera)}"
    else:
        nombre = f"Auxiliar {formatear_cuenta(primera)} a {formatear_cuenta(ultima)}"
    if desde and hasta:
        nombre += f" {desde.strftime(FORMATO_DE_FECHA_EN_NOMBRE)} al {hasta.strftime(FORMATO_DE_FECHA_EN_NOMBRE)}"
    return f"{nombre}.xlsx"


def perderia_capturas(ruta: str) -> bool:
    """True si ya hay ahí un archivo que no es un auxiliar nuestro o una conciliación ya trabajada."""
    if not os.path.exists(ruta):
        return False
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            libro = load_workbook(ruta)
        if auxiliar_excel.NOMBRE_HOJA_AUXILIAR not in libro.sheetnames:
            return True
        return any(conciliacion_excel.tiene_capturas(libro[nombre]) for nombre in libro.sheetnames
                   if nombre.startswith(conciliacion_excel.PREFIJO_DE_HOJA))
    except Exception:
        return True


MENSAJE_PERDERIA_CAPTURAS = ("Ya existe {ruta} y tiene una conciliación capturada (o no lo generó este programa). "
                             "Guarda con otro nombre o carpeta, o confirma que se reemplace.")


def construir_libro_auxiliar(cuentas, desde: datetime.date, hasta: datetime.date, monedas: dict, ruta_salida: str,
                             opciones: dict, pendientes: list | None = None,
                             advertencias: list | None = None) -> ResultadoReporte:
    """Escribe el Excel a partir de datos ya leídos (se puede probar sin base de datos)."""
    pendientes = pendientes or []
    if not cuentas:
        raise ValueError(" ".join(["Esas cuentas no tienen saldo ni movimientos en las fechas elegidas."] + pendientes))
    if perderia_capturas(ruta_salida) and not opciones.get("reemplazar"):
        raise ValueError(MENSAJE_PERDERIA_CAPTURAS.format(ruta=ruta_salida))
    auxiliar_excel.guardar_libro_auxiliar(ruta_salida, cuentas, desde, hasta, monedas,
                                          {**opciones, "nota_del_auxiliar": pendientes[0] if pendientes else None})

    movimientos = sum(len(c.movimientos) for c in cuentas)
    resumen = [f"Auxiliar del {desde:%d/%m/%Y} al {hasta:%d/%m/%Y}: {len(cuentas)} cuenta(s), "
               f"{movimientos} movimiento(s)"]
    for c in cuentas:
        linea = (f"{c.cuenta} {c.datos.nombre}: inicial {c.saldo_inicial:,.2f} · cargos {c.total_cargos:,.2f} · "
                 f"abonos {c.total_abonos:,.2f} · final {c.saldo_final:,.2f}")
        if c.datos.en_moneda_extranjera:
            linea += f" (en moneda extranjera: {c.saldo_final_extranjero:,.2f})"
        resumen.append(linea)
    return ResultadoReporte(filas_exportadas=movimientos, trabajadores=0, resumen=resumen,
                            advertencias=advertencias or [], pendientes=pendientes)


def _periodo_que_cierra_en(fila_del_ejercicio, fecha: datetime.date) -> int | None:
    """El periodo (1-12) cuyo último día es `fecha`; None si la fecha cae a medio periodo."""
    return next((p for p in saldos_contables.PERIODOS_DE_LA_BALANZA
                 if saldos_contables.calcular_fecha_de_corte(fila_del_ejercicio, p) == fecha), None)


def generar_auxiliar_cuentas(datos_conexion: DatosConexion, base_de_datos: str, ruta_salida: str,
                             opciones: dict) -> ResultadoReporte:
    """opciones: fecha_desde y fecha_hasta (date o 'DD/MM/AAAA'); cuenta_desde y cuenta_hasta (vacías =
    todos los bancos); con_conciliacion y reemplazar (bool); ruta_logo, nombre_empresa."""
    desde, hasta = convertir_a_fecha(opciones["fecha_desde"]), convertir_a_fecha(opciones["fecha_hasta"])
    if hasta < desde:
        raise ValueError("La fecha final del auxiliar es anterior a la inicial.")
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        if clasificar_tipo_sistema(leer_nombres_de_tablas(conexion)) != TIPO_CONTABILIDAD:
            raise ValueError(f"{base_de_datos} no es una base de CONTPAQi Contabilidad.")
        opciones = {**opciones, "nombre_empresa": (opciones.get("nombre_empresa")
                                                   or obtener_nombre_empresa_contable(conexion, base_de_datos))}
        fila_del_ejercicio = movimientos_contables.buscar_ejercicio(conexion, desde, hasta)
        ejercicio = int(fila_del_ejercicio["Ejercicio"])
        elegidas = elegir_cuentas(movimientos_contables.leer_cuentas_del_auxiliar(conexion),
                                  saldos_contables.leer_jerarquia(conexion),
                                  limpiar_codigo(opciones.get("cuenta_desde")),
                                  limpiar_codigo(opciones.get("cuenta_hasta")))
        if not elegidas:
            raise ValueError("No hay cuentas afectables en el rango elegido.")
        movimientos = movimientos_contables.leer_movimientos(conexion, ejercicio, hasta)
        cuentas = armar_auxiliar(elegidas, movimientos_contables.leer_saldos_iniciales(conexion, ejercicio),
                                 movimientos, movimientos_contables.leer_uuids(conexion, ejercicio), desde)
        advertencias = []
        periodo = _periodo_que_cierra_en(fila_del_ejercicio, hasta)
        if periodo:
            advertencias = revisar_contra_saldos_guardados(
                cuentas, saldos_contables.leer_saldos_del_periodo(conexion, ejercicio, periodo))
        monedas = movimientos_contables.leer_monedas(conexion)
    finally:
        conexion.close()
    return construir_libro_auxiliar(cuentas, desde, hasta, monedas, ruta_salida, opciones,
                                    describir_movimientos_sin_afectar(elegidas, movimientos), advertencias)
