"""Formato de fechas en español independiente del idioma de Windows.

strftime("%b") depende de la configuración regional de la máquina; aquí se usan
tablas fijas para que el reporte salga igual en cualquier computadora.
"""

import datetime

NOMBRES_MESES = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
]
ABREVIATURAS_MESES = [
    "Ene", "Feb", "Mar", "Abr", "May", "Jun",
    "Jul", "Ago", "Sep", "Oct", "Nov", "Dic",
]


def formatear_fecha_con_mes_abreviado(fecha) -> str:
    """28/Nov/2026"""
    return f"{fecha.day:02d}/{ABREVIATURAS_MESES[fecha.month - 1]}/{fecha.year}"


def formatear_fecha_numerica(fecha) -> str:
    """28/11/2026"""
    return f"{fecha.day:02d}/{fecha.month:02d}/{fecha.year}"


def formatear_fecha_hora(momento: datetime.datetime) -> str:
    """28/11/2026 14:35"""
    return momento.strftime("%d/%m/%Y %H:%M")
