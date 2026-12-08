"""Lo que se captura a mano en el papel de trabajo, listo para copiar y pegar.

Un Excel con:
  - "Instrucciones": qué hoja se pega dónde;
  - "Balanza": las ocho columnas de la balanza del mes, sin encabezados ni formato (hoja MM-AAAA del papel);
  - una hoja por banco: Fecha, Concepto, Tipo e Importe (partidas de Conciliacion_Bancaria).

Este programa no puede saber qué movimiento sigue en tránsito: entrega todos los del mes y se pegan
solo los que NO aparezcan en el estado de cuenta. El papel de trabajo no se abre ni se modifica.
La usan la ventana (pestaña Contabilidad), el paquete de cierre y `app/consola.py`.
"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import (TIPO_CONTABILIDAD, clasificar_tipo_sistema, leer_nombres_de_tablas)
from exportacion.balanza_excel import CELDA_EN_BLANCO, FORMATO_DE_IMPORTE_CONTPAQI
from exportacion.estilos_excel import estilizar_encabezado
from exportacion.formato_fechas import NOMBRES_MESES
from reportes.catalogos_nomina import calcular_limites_del_mes
from reportes.datasets import movimientos_contables, saldos_contables
from reportes.datasets.auxiliar import armar_auxiliar, describir_movimientos_sin_afectar, elegir_cuentas
from reportes.datasets.balanza import armar_renglones, describir_polizas_sin_afectar, revisar_cuadre
from reportes.registro import ResultadoReporte

HOJA_INSTRUCCIONES = "Instrucciones"
HOJA_BALANZA = "Balanza"
# Los textos deben ser EXACTOS: el papel suma las partidas por este nombre.
DEPOSITO_EN_TRANSITO = "Depósito en tránsito"
CHEQUE_EN_CIRCULACION = "Cheque en circulación"
CELDA_DE_PARTIDAS = "A25"
RENGLONES_DE_PARTIDAS = 15          # el papel suma de A25 a D39
FORMATO_DE_FECHA = "dd/mm/yyyy"


def nombre_de_archivo_para_el_papel(ejercicio: int, periodo: int) -> str:
    return f"Para el papel {periodo:02d}-{ejercicio}.xlsx"


# ──────────────────────────────────────────────
# 1. LOS DATOS (sin Excel)
# ──────────────────────────────────────────────
def renglones_para_pegar_balanza(renglones: list) -> list[list]:
    """Cuenta, nombre y los seis importes; un espacio en el lado que no aplica, como CONTPAQi."""
    return [[r.cuenta, r.nombre, *[CELDA_EN_BLANCO if i is None else i for i in r.importes()]] for r in renglones]


def partidas_de_banco(cuenta) -> list[list]:
    """[fecha, concepto, tipo, importe] de cada movimiento del mes, en pesos como los libros.

    Cargo en libros = dinero que entró (depósito); abono = dinero que salió (cheque o transferencia).
    """
    partidas = []
    for m in cuenta.movimientos:
        concepto = " · ".join(t for t in (f"{m.tipo_poliza} {m.folio}", m.concepto, m.referencia) if t)
        extranjero = m.cargo_extranjero or m.abono_extranjero
        if cuenta.datos.en_moneda_extranjera and extranjero:
            concepto += f" (moneda extranjera {extranjero:,.2f})"
        es_cargo = bool(m.cargo)
        partidas.append([m.fecha, concepto, DEPOSITO_EN_TRANSITO if es_cargo else CHEQUE_EN_CIRCULACION,
                         m.cargo if es_cargo else m.abono])
    return partidas


# ──────────────────────────────────────────────
# 2. EL EXCEL
# ──────────────────────────────────────────────
def _escribir_datos(hoja, filas: list[list], anchos: tuple):
    """Solo valores, desde A1: así se pega sin arrastrar formato ni encabezados al papel."""
    for numero_de_fila, valores in enumerate(filas, start=1):
        for numero_de_columna, valor in enumerate(valores, start=1):
            celda = hoja.cell(row=numero_de_fila, column=numero_de_columna, value=valor)
            if isinstance(valor, str):
                celda.number_format = "@"
            elif isinstance(valor, float):
                celda.number_format = FORMATO_DE_IMPORTE_CONTPAQI
            else:
                celda.number_format = FORMATO_DE_FECHA
    for letra, ancho in zip("ABCDEFGH", anchos):
        hoja.column_dimensions[letra].width = ancho


def _escribir_instrucciones(hoja, titulo: str, filas: list[tuple]):
    hoja.cell(row=1, column=1, value=titulo).font = Font(bold=True, size=13)
    hoja.cell(row=2, column=1, value="En cada hoja: selecciona todo (Ctrl+E), copia y usa «Pegar valores» en el papel.")
    for columna, texto in enumerate(("Hoja de este archivo", "Dónde se pega en el papel", "Antes de pegar"), start=1):
        estilizar_encabezado(hoja.cell(row=4, column=columna, value=texto))
    for numero, valores in enumerate(filas, start=5):
        for columna, valor in enumerate(valores, start=1):
            hoja.cell(row=numero, column=columna, value=valor).alignment = Alignment(wrap_text=True, vertical="top")
    for letra, ancho in (("A", 26), ("B", 46), ("C", 70)):
        hoja.column_dimensions[letra].width = ancho
    hoja.page_setup.orientation = "landscape"
    hoja.sheet_properties.pageSetUpPr.fitToPage = True
    hoja.page_setup.fitToHeight = 0


def construir_libro_para_el_papel(renglones: list, bancos: list, ejercicio: int, periodo: int,
                                  ruta_salida: str, advertencias: list | None = None,
                                  pendientes: list | None = None) -> ResultadoReporte:
    """renglones: los de la balanza; bancos: CuentaDeAuxiliar de las cuentas de banco del mes."""
    if not renglones:
        raise ValueError("Ese periodo no tiene cuentas con saldo ni movimientos.")
    mes = f"{NOMBRES_MESES[periodo - 1]} {ejercicio}"
    pendientes = list(pendientes or [])
    libro = Workbook()
    instrucciones = libro.active
    instrucciones.title = HOJA_INSTRUCCIONES

    _escribir_datos(libro.create_sheet(HOJA_BALANZA), renglones_para_pegar_balanza(renglones),
                    (13.7, 46, 14, 14, 14, 14, 14, 14))
    guia = [(HOJA_BALANZA, f"Hoja {periodo:02d}-{ejercicio}, celda A2",
             f"Borra antes A2:H hasta abajo. Son {len(renglones)} cuentas.")]

    for cuenta in (c for c in bancos if c.movimientos):
        nombre_de_hoja = f"Banco {cuenta.cuenta}"
        partidas = partidas_de_banco(cuenta)
        _escribir_datos(libro.create_sheet(nombre_de_hoja), partidas, (12, 70, 24, 15))
        guia.append((nombre_de_hoja, f"Conciliacion_Bancaria, celda {CELDA_DE_PARTIDAS} (elige {cuenta.datos.nombre})",
                     f"Son {len(partidas)} movimientos. Pega solo los que NO estén en el estado de cuenta; "
                     "borra antes A25:D39."))
        if len(partidas) > RENGLONES_DE_PARTIDAS:
            pendientes.append(f"{cuenta.cuenta} tiene {len(partidas)} movimientos y el papel admite "
                              f"{RENGLONES_DE_PARTIDAS} partidas: pega solo las que estén en tránsito.")

    _escribir_instrucciones(instrucciones, f"Para el papel de trabajo — {mes}", guia)
    libro.save(ruta_salida)
    con_movimientos = [c for c in bancos if c.movimientos]
    return ResultadoReporte(
        filas_exportadas=len(renglones), trabajadores=0,
        resumen=[f"{mes}: balanza de {len(renglones)} cuentas",
                 f"Bancos con movimientos: {len(con_movimientos)} · "
                 f"{sum(len(c.movimientos) for c in con_movimientos)} movimientos"],
        advertencias=list(advertencias or []), pendientes=pendientes)


# ──────────────────────────────────────────────
# 3. GENERADOR
# ──────────────────────────────────────────────
def generar_para_el_papel(datos_conexion: DatosConexion, base_de_datos: str, ruta_salida: str,
                          opciones: dict) -> ResultadoReporte:
    """opciones: ejercicio, periodo (1-12)."""
    ejercicio, periodo = int(opciones["ejercicio"]), int(opciones["periodo"])
    if periodo not in saldos_contables.PERIODOS_DE_LA_BALANZA:
        raise ValueError("El periodo va de 1 a 12.")
    desde, hasta = calcular_limites_del_mes(ejercicio, periodo)
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        if clasificar_tipo_sistema(leer_nombres_de_tablas(conexion)) != TIPO_CONTABILIDAD:
            raise ValueError(f"{base_de_datos} no es una base de CONTPAQi Contabilidad.")
        jerarquia = saldos_contables.leer_jerarquia(conexion)
        renglones = armar_renglones(saldos_contables.leer_cuentas(conexion), jerarquia,
                                    saldos_contables.leer_saldos_del_periodo(conexion, ejercicio, periodo))
        advertencias = revisar_cuadre(renglones,
                                      saldos_contables.leer_totales_de_movimientos(conexion, ejercicio, periodo))
        pendientes = describir_polizas_sin_afectar(
            saldos_contables.leer_polizas_sin_afectar(conexion, ejercicio, periodo))
        movimientos_contables.buscar_ejercicio(conexion, desde, hasta)
        de_banco = elegir_cuentas(movimientos_contables.leer_cuentas_del_auxiliar(conexion), jerarquia, "", "")
        movimientos = movimientos_contables.leer_movimientos(conexion, ejercicio, hasta)
        pendientes += [aviso.replace("en este auxiliar", "en las hojas de bancos")
                       for aviso in describir_movimientos_sin_afectar(de_banco, movimientos)]
        bancos = armar_auxiliar(de_banco, movimientos_contables.leer_saldos_iniciales(conexion, ejercicio), movimientos,
                                movimientos_contables.leer_uuids(conexion, ejercicio), desde)
    finally:
        conexion.close()
    return construir_libro_para_el_papel(renglones, bancos, ejercicio, periodo, ruta_salida, advertencias, pendientes)
