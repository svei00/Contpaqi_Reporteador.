"""Tabla de paneles de filtros del paso 4. Leer antes de agregar un reporte."""

from dataclasses import dataclass


# ══════════════════════════════════════════════════════════════════════
# TABLA DE PANELES DE FILTROS  —  LÉEME ANTES DE AGREGAR UN REPORTE NUEVO
# ══════════════════════════════════════════════════════════════════════
# El paso 4 de la ventana muestra, debajo de las tarjetas de reportes, los paneles de filtros
# que el reporte elegido pide en su `filtros_usados` (reportes/registro.py). Cada panel es una
# fila de la tabla PANELES_DE_FILTROS de abajo; la lógica de la ventana (mostrar/ocultar,
# armar `opciones`, recordar y restaurar la memoria por empresa) recorre la tabla y NO sabe
# nada de reportes concretos. Por eso, para agregar un reporte con filtros propios:
#
#   1. En reportes/registro.py: agrega el ReporteDisponible con `filtros_usados` que incluya
#      la CLAVE de su panel. Si usa un panel que ya existe, ahí termina el trabajo de la tabla:
#        "solo_activos" ..... tarjetas Solo activos / Todos (trabajadores)
#        "cobertura" ........ un periodo / rango / mes completo (lista de raya, dispersión...)
#          + bandera "cobertura_ejercicio" -> ofrece además "Ejercicio a la fecha"
#          + bandera "cobertura_salida"    -> ofrece "Salida: concentrado / un bloque por periodo"
#        "agrupar_por" ...... agrupar por departamento/contrato + incluir obligaciones
#        "isn" .............. ejercicio, mes, tipos de periodo, criterio y tasa del ISN
#        "dispersion" ....... concepto de pago, solo neto > 0, hoja de efectivo, CSV y banco/layout
#        "comparativo" ...... tipo de periodo, ejercicio, Periodo A, Periodo B y umbral % (NO usa "cobertura")
#        "acumulado" ........ "Ver por": concepto / trabajador (se combina con "cobertura")
#        "fechas" ........... fecha desde / hasta (default: mes anterior) y Altas / Bajas / Ambas
#        "provision" ........ fecha de corte (default hoy), días de aguinaldo y % de prima vacacional
#        "balanza" .......... (Contabilidad) ejercicio, periodo y Excel de CONTPAQi para comparar
#        "auxiliar" ......... (Contabilidad) rango de cuentas, fechas y hoja de conciliación
#        "polizas" .......... (Contabilidad) ejercicio y mes de las pólizas a revisar
#        "cierre" ........... (Contabilidad) mes, empresa de Nóminas, cuenta y carpeta del paquete de cierre
#      (las banderas y claves sin panel, como "departamentos", solo documentan qué usa el reporte).
#   2. Si necesita un panel NUEVO, escribe en una clase de app/ui/ (ver ventana.py) estos métodos:
#        _construir_panel_<algo>(self, padre) -> tk.Frame   crea los widgets (usa
#                                  _crear_etiqueta_de_filtro / _crear_combo_de_filtro) y devuelve el panel.
#        _opciones_de_<algo>(self) -> dict                  lee los widgets y devuelve lo que el generador
#                                  espera en `opciones`; si falta un dato lanza OpcionesInvalidasError("mensaje claro").
#        _memoria_de_<algo>(self, opciones) -> dict         (opcional) qué recordar de la empresa tras exportar
#                                  con éxito; las llaves se guardan en profiles.json (config/perfiles.py).
#        _restaurar_memoria_de_<algo>(self, servidor, bd)   (opcional) vuelve a poner lo recordado cuando
#                                  se cargan los catálogos de la empresa elegida.
#      y agrega UNA línea a PANELES_DE_FILTROS con esos nombres de método (como texto). El orden
#      de la tabla es el orden en pantalla. No hay que tocar _armar_opciones ni _mostrar_paneles.
#   3. Nombre de archivo sugerido: agrega su línea en App._nombres_sugeridos_por_reporte y su patrón
#      en PATRONES_DE_NOMBRE_SUGERIDO (para que un nombre que el usuario editó a mano no se pise).
#   4. Si el reporte usa la cobertura, ya recibes en `opciones` las llaves de
#      reportes/datasets/cobertura.py (cobertura, id_tipo_periodo, ejercicio, id_periodo,
#      id_periodo_hasta, mes, criterio_mes, salida); pásalas a resolver_periodos_de_cobertura.
#   `opciones` siempre trae además: ids_departamento, ruta_logo y nombre_empresa (los llena _execute).
@dataclass(frozen=True)
class PanelDeFiltros:
    clave: str                               # la que aparece en `filtros_usados` del reporte
    construir: str                           # método de App que crea el panel y devuelve su Frame
    leer_opciones: str                       # método de App -> dict de `opciones` (puede lanzar OpcionesInvalidasError)
    leer_memoria: str | None = None          # método de App(opciones) -> dict a recordar por empresa
    restaurar_memoria: str | None = None     # método de App(servidor, bd) que repone lo recordado


PANELES_DE_FILTROS = [
    PanelDeFiltros("solo_activos", "_construir_panel_activos", "_opciones_de_trabajadores"),
    PanelDeFiltros("cobertura", "_construir_panel_cobertura", "_opciones_de_cobertura",
                   "_memoria_de_cobertura", "_restaurar_memoria_de_cobertura"),
    PanelDeFiltros("comparativo", "_construir_panel_comparativo", "_opciones_de_comparativo",
                   "_memoria_de_comparativo", "_restaurar_memoria_de_comparativo"),
    PanelDeFiltros("acumulado", "_construir_panel_acumulado", "_opciones_de_acumulado",
                   "_memoria_de_acumulado", "_restaurar_memoria_de_acumulado"),
    PanelDeFiltros("dispersion", "_construir_panel_dispersion", "_opciones_de_dispersion",
                   "_memoria_de_dispersion", "_restaurar_memoria_de_dispersion"),
    PanelDeFiltros("agrupar_por", "_construir_panel_agrupacion", "_opciones_de_agrupacion"),
    PanelDeFiltros("isn", "_construir_panel_isn", "_opciones_de_isn_mensual",
                   "_memoria_de_isn", "_restaurar_memoria_de_isn"),
    PanelDeFiltros("fechas", "_construir_panel_fechas", "_opciones_de_fechas",
                   "_memoria_de_fechas", "_restaurar_memoria_de_fechas"),
    PanelDeFiltros("provision", "_construir_panel_provision", "_opciones_de_provision",
                   "_memoria_de_provision", "_restaurar_memoria_de_provision"),
    PanelDeFiltros("balanza", "_construir_panel_balanza", "_opciones_de_balanza"),
    PanelDeFiltros("auxiliar", "_construir_panel_auxiliar", "_opciones_de_auxiliar"),
    PanelDeFiltros("polizas", "_construir_panel_polizas", "_opciones_de_polizas"),
    PanelDeFiltros("papel", "_construir_panel_papel", "_opciones_del_papel"),
    # Su memoria se repone al elegir la empresa contable (_cargar_datos_de_cierre).
    PanelDeFiltros("cierre", "_construir_panel_cierre", "_opciones_de_cierre", "_memoria_de_cierre"),
]
