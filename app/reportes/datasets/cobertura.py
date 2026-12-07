"""Cobertura de periodos: ¿qué periodos entran en el reporte? (uno, un rango, un mes o el ejercicio a la fecha).

Lo comparten la lista de raya y los reportes que trabajan sobre varios periodos
(dispersión, obligaciones patronales, acumulados...). Quien lo use solo llama a
`resolver_periodos_de_cobertura` y recibe los ids de periodo listos para pasarlos a
`consultar_movimientos`, más un texto para el encabezado y otro para el nombre del archivo.

Estructura (para depurar sin contexto previo):
  1. Criterios de asignación de periodos a un mes (antes vivían en isn_mensual.py; se
     movieron aquí porque ahora los usan el ISN Y la cobertura "mes completo").
  2. PARTE PURA: `resolver_cobertura_en_periodos(df_periodos, opciones)` recibe un
     DataFrame de periodos y devuelve el resultado. No toca la base de datos, así que
     se prueba con datos inventados y la GUI la usa para validar sin conectarse.
  3. PARTE QUE CONSULTA: `resolver_periodos_de_cobertura(...)` trae de la BD los periodos
     que hacen falta y llama a la parte pura.

Opciones que se leen (todas opcionales salvo las que cada modo exige):
  cobertura        "periodo" (default) | "rango" | "mes" | "ejercicio"
  id_tipo_periodo  tipo de periodo (semanal, quincenal...); si falta se deduce de id_periodo
  ejercicio        año; si falta se deduce de id_periodo
  id_periodo       el periodo ("periodo"), el primero ("rango") o el de corte ("ejercicio")
  id_periodo_hasta el último periodo del rango
  mes              1-12 (modo "mes")
  criterio_mes     "fecha_fin" (default) | "mes_contpaqi" | "proporcional" (modo "mes")
"""

import datetime
from dataclasses import dataclass, field

import pandas as pd

from acceso_datos.conexion import DatosConexion, abrir_conexion
from exportacion.formato_fechas import NOMBRES_MESES, formatear_fecha_con_mes_abreviado
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.catalogos_nomina import (
    calcular_limites_del_mes, consultar_periodos, consultar_periodos_que_tocan_el_mes,
    consultar_tipos_periodo, leer_periodo_por_id)

COBERTURA_UN_PERIODO = "periodo"
COBERTURA_RANGO = "rango"
COBERTURA_MES = "mes"
COBERTURA_EJERCICIO = "ejercicio"
COBERTURAS_VALIDAS = (COBERTURA_UN_PERIODO, COBERTURA_RANGO, COBERTURA_MES, COBERTURA_EJERCICIO)

CRITERIO_FECHA_FIN = "fecha_fin"
CRITERIO_MES_CONTPAQI = "mes_contpaqi"
CRITERIO_PROPORCIONAL = "proporcional"
NOMBRES_DE_CRITERIO = {
    CRITERIO_FECHA_FIN: "Fecha fin del periodo dentro del mes",
    CRITERIO_MES_CONTPAQI: "Mes asignado por ContpaqI",
    CRITERIO_PROPORCIONAL: "Proporcional por días naturales",
}

# Caracteres que Windows no permite en un nombre de archivo (el tipo de periodo es texto libre de ContpaqI).
_CARACTERES_PROHIBIDOS_EN_ARCHIVO = '\\/:*?"<>|'


@dataclass
class ResultadoCobertura:
    ids_periodo: list[int]          # listos para consultar_movimientos
    df_periodos: pd.DataFrame       # columnas de catalogos_nomina.listar_periodos (+ NombreTipoPeriodo)
    descripcion: str                # "Periodos 44–48 · 28/Nov/2026 al 31/Dic/2026" (para el encabezado)
    etiqueta_archivo: str           # "Semanal 44-48-2026" (para el nombre del archivo)
    # Avisos para el log (por ejemplo, que el criterio proporcional no prorratea importes).
    advertencias: list[str] = field(default_factory=list)


# ──────────────────────────────────────────────
# 1. ASIGNACIÓN DE PERIODOS A UN MES
# ──────────────────────────────────────────────
def _dias_de_traslape(inicio, fin, primer_dia_mes, ultimo_dia_mes) -> int:
    """Cuántos días del periodo [inicio, fin] caen dentro del mes (0 si ninguno)."""
    desde = max(pd.Timestamp(inicio), pd.Timestamp(primer_dia_mes))
    hasta = min(pd.Timestamp(fin), pd.Timestamp(ultimo_dia_mes))
    return max((hasta - desde).days + 1, 0)


def asignar_periodos_al_mes(df_periodos: pd.DataFrame, ejercicio: int, mes: int,
                            criterio: str) -> pd.DataFrame:
    """Agrega al DataFrame de periodos: DiasPeriodo, DiasEnMes, Incluido (bool) y Factor.

    Factor es la fracción del periodo que se atribuye al mes: 1 o 0 con los criterios
    1 y 2; DiasEnMes/DiasPeriodo con el proporcional.
    Columnas requeridas: FechaInicio, FechaFin, Mes, Ejercicio.
    """
    primer_dia, ultimo_dia = calcular_limites_del_mes(ejercicio, mes)
    resultado = df_periodos.copy()
    resultado["FechaInicio"] = pd.to_datetime(resultado["FechaInicio"])
    resultado["FechaFin"] = pd.to_datetime(resultado["FechaFin"])
    resultado["DiasPeriodo"] = (resultado["FechaFin"] - resultado["FechaInicio"]).dt.days + 1
    resultado["DiasEnMes"] = [_dias_de_traslape(i, f, primer_dia, ultimo_dia)
                              for i, f in zip(resultado["FechaInicio"], resultado["FechaFin"])]

    if criterio == CRITERIO_FECHA_FIN:
        resultado["Incluido"] = [(primer_dia <= f.date() <= ultimo_dia) for f in resultado["FechaFin"]]
        resultado["Factor"] = resultado["Incluido"].astype(float)
    elif criterio == CRITERIO_MES_CONTPAQI:
        resultado["Incluido"] = [(m == mes and e == ejercicio)
                                 for m, e in zip(resultado["Mes"], resultado["Ejercicio"])]
        resultado["Factor"] = resultado["Incluido"].astype(float)
    elif criterio == CRITERIO_PROPORCIONAL:
        resultado["Incluido"] = resultado["DiasEnMes"] > 0
        resultado["Factor"] = resultado["DiasEnMes"] / resultado["DiasPeriodo"]
    else:
        raise ValueError(f"Criterio de asignación desconocido: {criterio!r}")
    return resultado


# ──────────────────────────────────────────────
# 2. PARTE PURA (sin base de datos)
# ──────────────────────────────────────────────
def _limpiar_para_nombre_de_archivo(texto: str) -> str:
    return "".join(c for c in str(texto) if c not in _CARACTERES_PROHIBIDOS_EN_ARCHIVO).strip()


def _nombre_del_tipo_de_periodo(df_periodos: pd.DataFrame, nombre_tipo_periodo: str) -> str:
    """Nombre del tipo ('Semanal'): el que se pida, o el de la columna, o 'Tipo <id>' como último recurso."""
    if nombre_tipo_periodo:
        return nombre_tipo_periodo
    if "NombreTipoPeriodo" in df_periodos.columns and not df_periodos.empty:
        return str(df_periodos["NombreTipoPeriodo"].iloc[0])
    if not df_periodos.empty:
        return f"Tipo {int(df_periodos['IdTipoPeriodo'].iloc[0])}"
    return "Periodos"


def etiqueta_de_archivo_de_mes(nombre_tipo_periodo: str, ejercicio: int, mes: int) -> str:
    """'Semanal Noviembre 2026'. No necesita la BD, así la GUI puede sugerir el nombre sin consultar."""
    return _limpiar_para_nombre_de_archivo(f"{nombre_tipo_periodo} {NOMBRES_MESES[mes - 1]} {ejercicio}")


def _ordenar_por_fecha(df_periodos: pd.DataFrame) -> pd.DataFrame:
    ordenados = df_periodos.copy()
    ordenados["FechaInicio"] = pd.to_datetime(ordenados["FechaInicio"])
    ordenados["FechaFin"] = pd.to_datetime(ordenados["FechaFin"])
    return ordenados.sort_values(["FechaInicio", "Numero"]).reset_index(drop=True)


def texto_de_numeros_de_periodo(numeros: list[int]) -> str:
    """'44–48' si son consecutivos; si no (p. ej. cruzan de año: 52 y 1), '52, 1'."""
    if len(numeros) == 1:
        return str(numeros[0])
    consecutivos = all(b == a + 1 for a, b in zip(numeros, numeros[1:]))
    return f"{numeros[0]}–{numeros[-1]}" if consecutivos else ", ".join(str(n) for n in numeros)


def _describir_periodos(elegidos: pd.DataFrame) -> str:
    """'Periodos 44–48 · 28/Nov/2026 al 31/Dic/2026' (o 'Periodo 48 · ...' si es uno solo)."""
    numeros = [int(n) for n in elegidos["Numero"]]
    palabra = "Periodo" if len(numeros) == 1 else "Periodos"
    inicio = formatear_fecha_con_mes_abreviado(elegidos["FechaInicio"].min())
    fin = formatear_fecha_con_mes_abreviado(elegidos["FechaFin"].max())
    return f"{palabra} {texto_de_numeros_de_periodo(numeros)} · {inicio} al {fin}"


def _armar_resultado(elegidos: pd.DataFrame, descripcion_previa: str, etiqueta: str,
                     advertencias: list[str] | None = None) -> ResultadoCobertura:
    elegidos = elegidos.reset_index(drop=True)
    descripcion = descripcion_previa + _describir_periodos(elegidos)
    return ResultadoCobertura([int(i) for i in elegidos["IdPeriodo"]], elegidos, descripcion,
                              _limpiar_para_nombre_de_archivo(etiqueta), advertencias or [])


def _exigir_valor(opciones: dict, clave: str, mensaje_si_falta: str):
    valor = opciones.get(clave)
    if valor is None or valor == "":
        raise ValueError(mensaje_si_falta)
    return valor


def _posicion_del_periodo(df_ordenado: pd.DataFrame, id_periodo, nombre_tipo: str) -> int:
    """Posición del periodo dentro del DataFrame ordenado; error claro si no está."""
    ids = [int(i) for i in df_ordenado["IdPeriodo"]]
    if int(id_periodo) not in ids:
        ejercicios = sorted({int(e) for e in df_ordenado["Ejercicio"]})
        raise ValueError(f"El periodo con id {int(id_periodo)} no existe entre los periodos {nombre_tipo} "
                         f"del ejercicio {', '.join(str(e) for e in ejercicios) or '(ninguno)'}.")
    return ids.index(int(id_periodo))


def _cobertura_de_un_periodo(df_ordenado: pd.DataFrame, opciones: dict, nombre_tipo: str) -> ResultadoCobertura:
    id_periodo = _exigir_valor(opciones, "id_periodo", "Falta elegir el periodo.")
    elegido = df_ordenado.iloc[[_posicion_del_periodo(df_ordenado, id_periodo, nombre_tipo)]]
    fila = elegido.iloc[0]
    return _armar_resultado(elegido, "", f"{nombre_tipo} {int(fila['Numero'])}-{int(fila['Ejercicio'])}")


def _cobertura_de_rango(df_ordenado: pd.DataFrame, opciones: dict, nombre_tipo: str) -> ResultadoCobertura:
    id_desde = _exigir_valor(opciones, "id_periodo", "Falta elegir el periodo inicial del rango (Desde).")
    id_hasta = _exigir_valor(opciones, "id_periodo_hasta", "Falta elegir el periodo final del rango (Hasta).")
    posicion_desde = _posicion_del_periodo(df_ordenado, id_desde, nombre_tipo)
    posicion_hasta = _posicion_del_periodo(df_ordenado, id_hasta, nombre_tipo)
    if posicion_desde > posicion_hasta:
        numero_desde, numero_hasta = (int(df_ordenado.iloc[p]["Numero"]) for p in (posicion_desde, posicion_hasta))
        raise ValueError(f"El rango está al revés: el periodo inicial (No. {numero_desde}) es posterior al "
                         f"final (No. {numero_hasta}). Intercámbialos.")
    elegidos = df_ordenado.iloc[posicion_desde:posicion_hasta + 1]
    primero, ultimo = int(elegidos.iloc[0]["Numero"]), int(elegidos.iloc[-1]["Numero"])
    ejercicio = int(elegidos.iloc[0]["Ejercicio"])
    if len(elegidos) == 1:
        return _armar_resultado(elegidos, "", f"{nombre_tipo} {primero}-{ejercicio}")
    return _armar_resultado(elegidos, "", f"{nombre_tipo} {primero}-{ultimo}-{ejercicio}")


def _cobertura_de_ejercicio_a_la_fecha(df_ordenado: pd.DataFrame, opciones: dict, nombre_tipo: str,
                                       hoy: datetime.date | None) -> ResultadoCobertura:
    """Del primer periodo del ejercicio hasta el de corte (id_periodo; si falta, el último que ya inició)."""
    if opciones.get("id_periodo") is not None:
        posicion_corte = _posicion_del_periodo(df_ordenado, opciones["id_periodo"], nombre_tipo)
    else:
        ya_iniciados = df_ordenado[df_ordenado["FechaInicio"] <= pd.Timestamp(hoy or datetime.date.today())]
        if ya_iniciados.empty:
            raise ValueError("Ningún periodo de este ejercicio ha iniciado todavía.")
        posicion_corte = int(ya_iniciados.index[-1])
    elegidos = df_ordenado.iloc[:posicion_corte + 1]
    primero, ultimo = int(elegidos.iloc[0]["Numero"]), int(elegidos.iloc[-1]["Numero"])
    ejercicio = int(elegidos.iloc[0]["Ejercicio"])
    return _armar_resultado(elegidos, f"Acumulado del ejercicio {ejercicio} · ",
                            f"{nombre_tipo} Acumulado {primero}-{ultimo}-{ejercicio}")


def _cobertura_de_mes(df_periodos: pd.DataFrame, opciones: dict, nombre_tipo: str) -> ResultadoCobertura:
    """df_periodos debe traer los periodos que TOCAN el mes (consultar_periodos_que_tocan_el_mes)."""
    ejercicio = int(_exigir_valor(opciones, "ejercicio", "Falta elegir el ejercicio (año) del mes."))
    mes = int(_exigir_valor(opciones, "mes", "Falta elegir el mes."))
    if not 1 <= mes <= 12:
        raise ValueError(f"El mes debe estar entre 1 y 12 (llegó {mes}).")
    criterio = opciones.get("criterio_mes") or CRITERIO_FECHA_FIN
    if criterio not in NOMBRES_DE_CRITERIO:
        raise ValueError(f"Criterio de asignación del mes desconocido: {criterio!r}.")
    if criterio == CRITERIO_MES_CONTPAQI and df_periodos["Mes"].isna().all():
        raise ValueError("Este esquema no tiene la columna 'mes' en los periodos; elige otro criterio del mes.")

    asignados = asignar_periodos_al_mes(df_periodos, ejercicio, mes, criterio)
    incluidos = asignados[asignados["Incluido"]]
    nombre_del_mes = f"{NOMBRES_MESES[mes - 1]} {ejercicio}"
    if incluidos.empty:
        raise ValueError(f"No hay periodos {nombre_tipo} en {nombre_del_mes} con el criterio "
                         f"«{NOMBRES_DE_CRITERIO[criterio]}».")
    advertencias = []
    if criterio == CRITERIO_PROPORCIONAL:
        advertencias.append("Criterio proporcional: se incluyeron COMPLETOS los periodos que tocan el mes "
                            "(los importes no se prorratean en este reporte).")
    return _armar_resultado(_ordenar_por_fecha(incluidos), f"{nombre_del_mes} · ",
                            etiqueta_de_archivo_de_mes(nombre_tipo, ejercicio, mes), advertencias)


def resolver_cobertura_en_periodos(df_periodos: pd.DataFrame, opciones: dict, nombre_tipo_periodo: str = "",
                                   hoy: datetime.date | None = None) -> ResultadoCobertura:
    """PARTE PURA: elige los periodos de la cobertura a partir de un DataFrame de periodos.

    df_periodos:
      - modos "periodo", "rango" y "ejercicio": todos los periodos del tipo + ejercicio
        (lo que devuelve catalogos_nomina.listar_periodos);
      - modo "mes": los periodos del tipo que tocan el mes
        (consultar_periodos_que_tocan_el_mes), de cualquier ejercicio.
    Lanza ValueError con un mensaje claro si falta un dato, el rango está al revés o un periodo no existe.
    """
    cobertura = opciones.get("cobertura") or COBERTURA_UN_PERIODO
    if cobertura not in COBERTURAS_VALIDAS:
        raise ValueError(f"Cobertura desconocida: {cobertura!r}. Opciones: {', '.join(COBERTURAS_VALIDAS)}.")
    if df_periodos.empty:
        raise ValueError("No hay periodos que toquen ese mes con el tipo de periodo elegido."
                         if cobertura == COBERTURA_MES else "No hay periodos del tipo y ejercicio elegidos.")
    nombre_tipo = _nombre_del_tipo_de_periodo(df_periodos, nombre_tipo_periodo)
    if cobertura == COBERTURA_MES:
        return _cobertura_de_mes(df_periodos, opciones, nombre_tipo)

    df_ordenado = _ordenar_por_fecha(df_periodos)
    if cobertura == COBERTURA_UN_PERIODO:
        return _cobertura_de_un_periodo(df_ordenado, opciones, nombre_tipo)
    if cobertura == COBERTURA_RANGO:
        return _cobertura_de_rango(df_ordenado, opciones, nombre_tipo)
    return _cobertura_de_ejercicio_a_la_fecha(df_ordenado, opciones, nombre_tipo, hoy)


# ──────────────────────────────────────────────
# 3. PARTE QUE CONSULTA LA BD
# ──────────────────────────────────────────────
def _deducir_tipo_y_ejercicio(conexion, esquema: EsquemaNominas, opciones: dict) -> tuple[int, int]:
    """Tipo de periodo y ejercicio: los que pidan las opciones o, si faltan, los del periodo indicado.

    Así quien solo conoce `id_periodo` (como la lista de raya de la primera iteración)
    no tiene que averiguar el tipo y el año por su cuenta.
    """
    id_tipo, ejercicio = opciones.get("id_tipo_periodo"), opciones.get("ejercicio")
    if (id_tipo is None or ejercicio is None) and opciones.get("id_periodo") is not None:
        periodo = leer_periodo_por_id(conexion, esquema, opciones["id_periodo"])
        id_tipo = periodo["IdTipoPeriodo"] if id_tipo is None else id_tipo
        ejercicio = periodo["Ejercicio"] if ejercicio is None else ejercicio
    if id_tipo is None:
        raise ValueError("Falta elegir el tipo de periodo (semanal, quincenal...).")
    if ejercicio is None:
        raise ValueError("Falta elegir el ejercicio (año).")
    return int(id_tipo), int(ejercicio)


def _agregar_nombre_del_tipo(df_periodos: pd.DataFrame, conexion, esquema: EsquemaNominas) -> pd.DataFrame:
    tipos = consultar_tipos_periodo(conexion, esquema)
    nombres = dict(zip(tipos["Id"], tipos["Nombre"]))
    con_nombre = df_periodos.copy()
    con_nombre["NombreTipoPeriodo"] = [nombres.get(i, f"Tipo {i}") for i in con_nombre["IdTipoPeriodo"]]
    return con_nombre


def resolver_periodos_de_cobertura_con_conexion(conexion, esquema: EsquemaNominas,
                                                opciones: dict) -> ResultadoCobertura:
    """Igual que resolver_periodos_de_cobertura pero reutilizando una conexión ya abierta."""
    cobertura = opciones.get("cobertura") or COBERTURA_UN_PERIODO
    if cobertura == COBERTURA_MES:
        ejercicio = int(_exigir_valor(opciones, "ejercicio", "Falta elegir el ejercicio (año) del mes."))
        mes = int(_exigir_valor(opciones, "mes", "Falta elegir el mes."))
        id_tipo = _exigir_valor(opciones, "id_tipo_periodo", "Falta elegir el tipo de periodo (semanal, quincenal...).")
        df_periodos = consultar_periodos_que_tocan_el_mes(conexion, esquema, ejercicio, mes, [int(id_tipo)])
    else:
        id_tipo, ejercicio = _deducir_tipo_y_ejercicio(conexion, esquema, opciones)
        df_periodos = _agregar_nombre_del_tipo(consultar_periodos(conexion, esquema, id_tipo, ejercicio),
                                               conexion, esquema)
    return resolver_cobertura_en_periodos(df_periodos, opciones)


def resolver_periodos_de_cobertura(datos_conexion: DatosConexion, base_de_datos: str,
                                   opciones: dict) -> ResultadoCobertura:
    """Abre su propia conexión, resuelve los periodos de la cobertura pedida y la cierra."""
    conexion = abrir_conexion(datos_conexion, base_de_datos)
    try:
        esquema = EsquemaNominas.descubrir(conexion)
        return resolver_periodos_de_cobertura_con_conexion(conexion, esquema, opciones)
    finally:
        conexion.close()
