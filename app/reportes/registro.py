"""Catálogo simple de reportes: la GUI lo recorre para armar el selector.

Agregar un reporte = agregar una línea al CATALOGO_REPORTES. El generador se
guarda como texto "módulo:función" y se importa hasta que se necesita; así este
archivo no importa a los generadores (que a su vez importan ResultadoReporte de
aquí) y se evita un import circular.
"""

import importlib
from dataclasses import dataclass, field

# Pestaña de la ventana donde aparece el reporte (y tipo de base de datos sobre la que corre).
AREA_NOMINA = "nomina"
AREA_CONTABILIDAD = "contabilidad"


@dataclass
class ResultadoReporte:
    """Lo que devuelve todo generador, para que la GUI lo muestre en el log."""
    filas_exportadas: int
    trabajadores: int
    resumen: list[str] = field(default_factory=list)       # líneas para el log (p. ej. "Neto general: $12,605.40")
    advertencias: list[str] = field(default_factory=list)
    # Rutas de otros archivos que el generador creó además del .xlsx (p. ej. el .csv de la
    # dispersión bancaria). La GUI puede listarlos en el log; si no se usa queda vacío.
    archivos_adicionales: list[str] = field(default_factory=list)
    # Cosas por atender que NO ponen en duda el reporte (p. ej. pólizas sin afectar). La ventana las
    # muestra como advertencia; la consola las imprime sin cambiar su código de salida.
    pendientes: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class ReporteDisponible:
    id: str
    nombre_visible: str
    descripcion: str
    ruta_generador: str            # "reportes.predefinidos.lista_de_raya:generar_lista_de_raya"
    filtros_usados: tuple[str, ...]  # qué paneles de filtros debe mostrar la GUI
    area: str = AREA_NOMINA          # en qué pestaña aparece
    etiqueta_de_cantidad: str = "Trabajadores"   # qué cuenta el aviso de "Listo"

    def obtener_generador(self):
        """Importa y devuelve la función generar_<reporte>(datos, bd, ruta, opciones)."""
        modulo, nombre_funcion = self.ruta_generador.split(":")
        return getattr(importlib.import_module(modulo), nombre_funcion)


# `filtros_usados` son claves de los paneles de la GUI (ver PANELES_DE_FILTROS en
# app/ui/paneles_registro.py): "solo_activos", "cobertura", "agrupar_por", "isn"... Algunas claves
# no son un panel sino una BANDERA que ajusta otro panel, y otras ("departamentos",
# "incluir_obligaciones", "nss_con_guiones") solo documentan qué usa el reporte:
#   "cobertura_ejercicio" -> el panel de cobertura ofrece también "Ejercicio a la fecha".
#   "cobertura_salida"    -> el panel de cobertura muestra "Salida" (Concentrado / Un bloque por periodo).
#
# Claves de panel que traen los 6 reportes de la iteración 2 (ya tienen su panel en la GUI, en
# PANELES_DE_FILTROS de app/ui/paneles_registro.py) y las `opciones` que espera cada generador. Las
# llaves de "cobertura" son las de reportes/datasets/cobertura.py.
#   "dispersion"  -> concepto_pago (texto; vacío = "NOMINA <etiqueta de la cobertura>"),
#                    solo_neto_positivo (bool, default True), incluir_efectivo (bool, default True),
#                    generar_csv (bool, default True), banco_layout (str, default "generico").
#   "comparativo" -> id_periodo_a, id_periodo_b (obligatorios, mismo tipo de periodo),
#                    umbral_porcentaje (número, default 20). NO usa "cobertura".
#   "acumulado"   -> ver_por ("concepto" | "trabajador", default "concepto"). Se combina con "cobertura"
#                    (+ bandera "cobertura_ejercicio" para ofrecer "Ejercicio a la fecha").
#   "fechas"      -> fecha_desde, fecha_hasta (date o 'DD/MM/AAAA'; default el mes anterior) y
#                    tipo_movimiento ("ambas" | "altas" | "bajas", default "ambas").
#   "provision"   -> fecha_corte (date o 'DD/MM/AAAA'; default hoy), dias_aguinaldo (default 15) y
#                    porcentaje_prima_vacacional (número, default 25).
#   obligaciones_patronales solo usa "cobertura" y "departamentos".
#   "departamentos" -> ids_departamento (lista) en todos; ruta_logo y nombre_empresa siempre llegan.
CATALOGO_REPORTES = [
    ReporteDisponible(
        id="trabajadores",
        nombre_visible="Trabajadores (activos / todos)",
        descripcion="Listado de empleados con NSS, RFC, CURP, salario y departamento.",
        ruta_generador="reportes.predefinidos.trabajadores:generar_trabajadores",
        filtros_usados=("solo_activos", "departamentos", "nss_con_guiones"),
    ),
    ReporteDisponible(
        id="lista_de_raya",
        nombre_visible="Lista de raya",
        descripcion="Percepciones, deducciones y neto por trabajador de un periodo, un rango o el mes completo.",
        ruta_generador="reportes.predefinidos.lista_de_raya:generar_lista_de_raya",
        filtros_usados=("cobertura", "cobertura_salida", "departamentos",
                        "agrupar_por", "incluir_obligaciones"),
    ),
    ReporteDisponible(
        id="isn_mensual",
        nombre_visible="ISN mensual",
        descripcion="Impuesto sobre nómina de lo pagado en el mes (fecha del CFDI), con comparación de criterios.",
        ruta_generador="reportes.predefinidos.isn_mensual:generar_isn_mensual",
        filtros_usados=("isn", "departamentos"),
    ),
    ReporteDisponible(
        id="validacion_datos",
        nombre_visible="Validación de datos (RFC/CURP/NSS)",
        descripcion="Empleados activos con RFC, CURP o NSS mal capturado, o entidad distinta de JAL, antes de timbrar.",
        ruta_generador="reportes.predefinidos.validacion_datos:generar_validacion_datos",
        filtros_usados=("departamentos",),
    ),
    ReporteDisponible(
        id="dispersion_bancaria",
        nombre_visible="Dispersión bancaria",
        descripcion="Layout para pagar la nómina por transferencia: neto por trabajador con CLABE válida, "
                    "quienes no tienen datos bancarios y el reparto de efectivo; además un CSV genérico.",
        ruta_generador="reportes.predefinidos.dispersion_bancaria:generar_dispersion_bancaria",
        filtros_usados=("cobertura", "departamentos", "dispersion"),
    ),
    ReporteDisponible(
        id="comparativo_periodos",
        nombre_visible="Comparativo de periodos",
        descripcion="Periodo A contra periodo B por trabajador y por concepto, con variaciones, altas/bajas "
                    "entre periodos y conceptos nuevos resaltados.",
        ruta_generador="reportes.predefinidos.comparativo_periodos:generar_comparativo_periodos",
        filtros_usados=("comparativo", "departamentos"),
    ),
    ReporteDisponible(
        id="acumulado_conceptos",
        nombre_visible="Acumulado de conceptos",
        descripcion="Totales por concepto (con subtotal por departamento) o por trabajador de un rango, "
                    "el mes completo o el ejercicio a la fecha.",
        ruta_generador="reportes.predefinidos.acumulado_conceptos:generar_acumulado_conceptos",
        filtros_usados=("cobertura", "cobertura_ejercicio", "acumulado", "departamentos"),
    ),
    ReporteDisponible(
        id="altas_bajas",
        nombre_visible="Altas y bajas de personal",
        descripcion="Empleados con alta, reingreso o baja dentro de un rango de fechas, con salario y antigüedad.",
        ruta_generador="reportes.predefinidos.altas_bajas:generar_altas_bajas",
        filtros_usados=("fechas", "departamentos"),
    ),
    ReporteDisponible(
        id="obligaciones_patronales",
        nombre_visible="Obligaciones patronales (IMSS / Infonavit / ISN)",
        descripcion="Cuotas patronales y obreras por rubro (IMSS, RCV/Infonavit, ISN) de un periodo, rango o mes, "
                    "para cruzar con el SUA y provisionar.",
        ruta_generador="reportes.predefinidos.obligaciones_patronales:generar_obligaciones_patronales",
        filtros_usados=("cobertura", "departamentos"),
    ),
    ReporteDisponible(
        id="provision_aguinaldo_vacaciones",
        nombre_visible="Provisión de aguinaldo y vacaciones",
        descripcion="Estimación al corte de aguinaldo proporcional, vacaciones devengadas (LFT 2023) y prima "
                    "vacacional por trabajador activo; parámetros editables en el Excel.",
        ruta_generador="reportes.predefinidos.provision_aguinaldo_vacaciones:generar_provision_aguinaldo_vacaciones",
        filtros_usados=("provision", "departamentos"),
    ),
    # ---- Contabilidad ----
    ReporteDisponible(
        id="balanza_comprobacion",
        nombre_visible="Balanza de comprobación",
        descripcion="Cuentas con movimientos o saldo, igual a la de CONTPAQi; opcionalmente la compara al centavo "
                    "contra el Excel que exportaste de CONTPAQi.",
        ruta_generador="reportes.predefinidos.balanza_comprobacion:generar_balanza_comprobacion",
        filtros_usados=("balanza",),
        area=AREA_CONTABILIDAD,
        etiqueta_de_cantidad="Cuentas",
    ),
    ReporteDisponible(
        id="auxiliar_cuentas",
        nombre_visible="Auxiliar y conciliación",
        descripcion="Cada movimiento de las cuentas elegidas con su saldo y UUID; para los bancos agrega "
                    "una hoja de conciliación contra el estado de cuenta.",
        ruta_generador="reportes.predefinidos.auxiliar_cuentas:generar_auxiliar_cuentas",
        filtros_usados=("auxiliar",),
        area=AREA_CONTABILIDAD,
        etiqueta_de_cantidad="Movimientos",
    ),
    ReporteDisponible(
        id="polizas_del_periodo",
        nombre_visible="Pólizas del periodo",
        descripcion="Pólizas del mes con sus movimientos; marca las que no cuadran, repiten folio, están sin "
                    "afectar o no tienen UUID.",
        ruta_generador="reportes.predefinidos.polizas_del_periodo:generar_polizas_del_periodo",
        filtros_usados=("polizas",),
        area=AREA_CONTABILIDAD,
        etiqueta_de_cantidad="Pólizas",
    ),
    ReporteDisponible(
        id="catalogo_cuentas",
        nombre_visible="Catálogo de cuentas",
        descripcion="Todas las cuentas en Excel, y junto a él el cuentas.txt que lee el importador de XML.",
        ruta_generador="reportes.predefinidos.catalogo_cuentas:generar_catalogo_cuentas",
        filtros_usados=(),
        area=AREA_CONTABILIDAD,
        etiqueta_de_cantidad="Cuentas",
    ),
    ReporteDisponible(
        id="para_el_papel",
        nombre_visible="Para el papel de trabajo",
        descripcion="La balanza del mes y los movimientos de cada banco, listos para copiar y pegar en el "
                    "papel de trabajo.",
        ruta_generador="reportes.predefinidos.para_el_papel:generar_para_el_papel",
        filtros_usados=("papel",),
        area=AREA_CONTABILIDAD,
        etiqueta_de_cantidad="Cuentas",
    ),
    ReporteDisponible(
        id="paquete_de_cierre",
        nombre_visible="Paquete de cierre",
        descripcion="De una vez: balanza del mes anterior, auxiliar de 205-01, ISN, lista de raya y obligaciones "
                    "patronales del mes, con un índice de lo que hay que revisar.",
        ruta_generador="reportes.predefinidos.paquete_de_cierre:generar_paquete_de_cierre",
        filtros_usados=("cierre",),
        area=AREA_CONTABILIDAD,
        etiqueta_de_cantidad="Archivos",
    ),
]


def reportes_de_area(area: str) -> list[ReporteDisponible]:
    return [reporte for reporte in CATALOGO_REPORTES if reporte.area == area]


def obtener_reporte(id_reporte: str) -> ReporteDisponible:
    for reporte in CATALOGO_REPORTES:
        if reporte.id == id_reporte:
            return reporte
    raise KeyError(f"No existe el reporte {id_reporte!r}")
