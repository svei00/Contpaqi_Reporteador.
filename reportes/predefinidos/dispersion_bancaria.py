"""Reporte: Dispersión bancaria (layout para pagar la nómina por transferencia).

Estructura del archivo (para depurar sin contexto previo):
  1. Preparación (funciones puras): neto por empleado + datos bancarios + validación de CLABE.
  2. Escritura de las hojas: "Dispersión", "Sin datos bancarios", "Efectivo" y "Resumen".
  3. construir_libro_dispersion_bancaria(): une todo SIN base de datos (se prueba con DataFrames inventados)
     y además escribe el .csv genérico.
  4. generar_dispersion_bancaria(): consulta la BD y llama al constructor.

Regla de negocio central: solo entra a la hoja "Dispersión" quien tiene una CLABE VÁLIDA
(18 dígitos + dígito verificador). Todos los demás van a "Sin datos bancarios" con el
motivo y su dinero se reparte en la hoja "Efectivo" (se pagan en caja o hay que corregir
el dato antes de dispersar).

opciones que lee este generador:
  cobertura / id_tipo_periodo / ejercicio / id_periodo / id_periodo_hasta / mes / criterio_mes
      -> las consume reportes.datasets.cobertura.resolver_periodos_de_cobertura
  ids_departamento (lista, opcional) · concepto_pago (texto; default "NOMINA <etiqueta>")
  solo_neto_positivo (bool, default True) · incluir_efectivo (bool, default True)
  generar_csv (bool, default True) · banco_layout (str, default "generico")
  nombre_empresa · ruta_logo
"""

import re
import unicodedata

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from acceso_datos.conexion import DatosConexion
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.tabla_reporte import (
    ColumnaDeTabla, GrupoDeFilas, escribir_encabezado_del_reporte, escribir_nota, escribir_tabla_completa)
from reportes.datasets.contexto_de_generacion import (
    CoberturaResuelta, conexion_con_esquema, describir_cobertura, nombre_de_empresa_para_encabezado,
    opciones_con_nombre_de_empresa, resolver_cobertura)
from reportes.datasets.dispersion_datos import consultar_datos_bancarios
from reportes.datasets.empleados import consultar_empleados
from reportes.datasets.movimientos import consultar_movimientos
from reportes.datasets.neto_empleados import calcular_neto_por_empleado
from reportes.dispersion.clabe import validar_clabe
from reportes.dispersion.efectivo import DENOMINACIONES_EN_CENTAVOS, formatear_denominacion, repartir_efectivo
from reportes.dispersion.layouts_banco import (
    FilaDeDispersion, construir_layout_banco, guardar_layout, ruta_sin_extension)
from reportes.registro import ResultadoReporte

HOJA_DISPERSION = "Dispersión"
HOJA_SIN_DATOS = "Sin datos bancarios"
HOJA_EFECTIVO = "Efectivo"
HOJA_RESUMEN = "Resumen"
FILA_ENCABEZADO_TABLA = 6
LONGITUD_MAXIMA_CONCEPTO_POR_OMISION = 40
COLUMNA_PRIMERA_DENOMINACION = 4   # Código, Nombre, Neto en efectivo y luego una columna por denominación


# ──────────────────────────────────────────────
# 1. PREPARACIÓN (funciones puras)
# ──────────────────────────────────────────────
def concepto_de_pago_por_omision(cobertura: CoberturaResuelta) -> str:
    """'NOMINA SEMANAL 48-2026': mayúsculas, sin acentos ni signos raros (muchos bancos los rechazan)."""
    texto = unicodedata.normalize("NFD", f"NOMINA {cobertura.etiqueta_archivo}")
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    texto = re.sub(r"[^A-Za-z0-9 \-/]", " ", texto)
    return re.sub(r"\s+", " ", texto).strip().upper()[:LONGITUD_MAXIMA_CONCEPTO_POR_OMISION]


def _orden_por_codigo(df: pd.DataFrame) -> pd.DataFrame:
    """Orden por código, con ceros a la izquierda para que '10' no quede antes de '2'."""
    return (df.assign(_orden=df["Codigo"].astype(str).str.zfill(12))
              .sort_values("_orden").drop(columns=["_orden"]).reset_index(drop=True))


def _motivo_sin_clabe_valida(clabe: str, cuenta: str, motivo_de_validacion: str | None) -> str:
    """Explica por qué ese trabajador no entra a la dispersión (para corregirlo o pagarle en caja)."""
    if clabe:
        return motivo_de_validacion or "CLABE inválida"
    if cuenta:
        return "Tiene número de cuenta pero no CLABE (no se puede dispersar por transferencia)"
    return "Sin CLABE ni cuenta"


def armar_filas_de_pago(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                        df_datos_bancarios: pd.DataFrame,
                        solo_neto_positivo: bool) -> tuple[pd.DataFrame, list[str]]:
    """Una fila por trabajador: datos de identificación + banco + neto + si su CLABE es válida.

    Entra quien tiene movimientos en la cobertura; NO se filtra por estado (un trabajador dado
    de baja dentro del periodo sí cobró su finiquito/nómina).
    """
    advertencias = []
    netos = calcular_neto_por_empleado(df_movimientos)
    con_empleado = netos.merge(df_empleados[["IdEmpleado", "Codigo", "Nombre", "RFC", "Departamento"]],
                               on="IdEmpleado", how="inner")
    sin_catalogo = len(netos) - len(con_empleado)
    if sin_catalogo:
        advertencias.append(f"{sin_catalogo} empleado(s) con movimientos no se encontraron en el catálogo "
                            f"de empleados (o quedaron fuera del filtro de departamentos) y no se incluyeron.")
    pagos = con_empleado.merge(df_datos_bancarios, on="IdEmpleado", how="left")
    for columna in ("Banco", "Cuenta", "CLABE"):
        pagos[columna] = pagos[columna].fillna("").astype(str).str.strip()

    if solo_neto_positivo:
        no_positivos = int((pagos["Neto"] <= 0).sum())
        if no_positivos:
            advertencias.append(f"{no_positivos} trabajador(es) con neto en cero o negativo no se incluyeron "
                                f"(opción 'solo neto mayor a 0').")
        pagos = pagos[pagos["Neto"] > 0]
    return _orden_por_codigo(_agregar_validacion_de_clabe(pagos)), advertencias


def _agregar_validacion_de_clabe(pagos: pd.DataFrame) -> pd.DataFrame:
    pagos = pagos.copy()
    validaciones = [validar_clabe(c) for c in pagos["CLABE"]]
    pagos["CLABE"] = [v.clabe_limpia for v in validaciones]
    pagos["ClabeValida"] = [v.es_valida for v in validaciones]
    pagos["Motivo"] = [
        "" if v.es_valida else _motivo_sin_clabe_valida(v.clabe_limpia, cuenta, v.motivo)
        for v, cuenta in zip(validaciones, pagos["Cuenta"])]
    return pagos


def separar_por_clabe_valida(pagos: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """(con CLABE válida -> se dispersan, sin CLABE válida -> efectivo / corregir)."""
    return pagos[pagos["ClabeValida"]].reset_index(drop=True), pagos[~pagos["ClabeValida"]].reset_index(drop=True)


def convertir_a_filas_de_layout(con_clabe: pd.DataFrame, concepto: str) -> list[FilaDeDispersion]:
    return [FilaDeDispersion(str(f.Codigo), str(f.Nombre), str(f.RFC or ""), str(f.Banco), str(f.Cuenta),
                             str(f.CLABE), float(f.Neto), concepto)
            for f in con_clabe.itertuples(index=False)]


# ──────────────────────────────────────────────
# 2. ESCRITURA DE HOJAS
# ──────────────────────────────────────────────
def _columnas_hoja_dispersion() -> list[ColumnaDeTabla]:
    return [ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 34), ColumnaDeTabla("RFC", 17),
            ColumnaDeTabla("Banco", 20), ColumnaDeTabla("Cuenta", 18, "texto"),
            ColumnaDeTabla("CLABE", 22, "texto"),
            ColumnaDeTabla("Neto a pagar", 16, "importe", suma_en_totales=True, en_negrita=True),
            ColumnaDeTabla("Concepto de pago", 30)]


def _filas_hoja_dispersion(con_clabe: pd.DataFrame, concepto: str) -> list[list]:
    return [[f.Codigo, f.Nombre, f.RFC, f.Banco, f.Cuenta, f.CLABE, float(f.Neto), concepto]
            for f in con_clabe.itertuples(index=False)]


def _escribir_hoja_dispersion(hoja, opciones: dict, cobertura: CoberturaResuelta, concepto: str,
                              con_clabe: pd.DataFrame):
    escribir_encabezado_del_reporte(hoja, opciones, "Dispersión bancaria de nómina",
                                    [cobertura.descripcion, f"Concepto de pago: {concepto}"])
    columnas = _columnas_hoja_dispersion()
    texto_total = f"TOTAL A DISPERSAR — {len(con_clabe)} trabajador" + ("" if len(con_clabe) == 1 else "es")
    return escribir_tabla_completa(
        hoja, FILA_ENCABEZADO_TABLA, columnas, [GrupoDeFilas(_filas_hoja_dispersion(con_clabe, concepto))],
        texto_total, congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}")


def _columnas_hoja_sin_datos() -> list[ColumnaDeTabla]:
    return [ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 34), ColumnaDeTabla("RFC", 17),
            ColumnaDeTabla("Departamento", 20), ColumnaDeTabla("Banco", 18),
            ColumnaDeTabla("Cuenta", 18, "texto"), ColumnaDeTabla("CLABE capturada", 22, "texto"),
            ColumnaDeTabla("Neto a pagar", 16, "importe", suma_en_totales=True, en_negrita=True),
            ColumnaDeTabla("Motivo", 60)]


def _escribir_hoja_sin_datos(hoja, opciones: dict, cobertura: CoberturaResuelta, sin_datos: pd.DataFrame):
    escribir_encabezado_del_reporte(
        hoja, opciones, "Trabajadores sin datos bancarios válidos",
        [cobertura.descripcion, "Se pagan en efectivo o hay que corregir su CLABE antes de dispersar."])
    filas = [[f.Codigo, f.Nombre, f.RFC, f.Departamento, f.Banco, f.Cuenta, f.CLABE, float(f.Neto), f.Motivo]
             for f in sin_datos.itertuples(index=False)]
    texto_total = f"TOTAL SIN DATOS BANCARIOS — {len(sin_datos)} trabajador" + ("" if len(sin_datos) == 1 else "es")
    ubicacion = escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, _columnas_hoja_sin_datos(),
                                        [GrupoDeFilas(filas)], texto_total,
                                        congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}")
    if sin_datos.empty:
        escribir_nota(hoja, ubicacion.fila_total_general + 2, 2,
                      "Todos los trabajadores tienen una CLABE válida.", negrita=True)
    return ubicacion


def _columnas_hoja_efectivo() -> list[ColumnaDeTabla]:
    columnas = [ColumnaDeTabla("Código", 10), ColumnaDeTabla("Nombre", 34),
                ColumnaDeTabla("Neto en efectivo", 16, "importe", suma_en_totales=True, en_negrita=True)]
    columnas += [ColumnaDeTabla(formatear_denominacion(d), 9, "entero", suma_en_totales=True)
                 for d in DENOMINACIONES_EN_CENTAVOS]
    columnas.append(ColumnaDeTabla("Resto menor a $0.50", 12, "importe", suma_en_totales=True))
    return columnas


def _fila_de_reparto(registro) -> list:
    reparto = repartir_efectivo(registro.Neto)
    piezas = [reparto.piezas_por_denominacion[d] for d in DENOMINACIONES_EN_CENTAVOS]
    return [registro.Codigo, registro.Nombre, float(registro.Neto)] + piezas + [reparto.resto_en_centavos / 100]


def _escribir_valor_por_denominacion(hoja, ubicacion):
    """Fila 'Valor en pesos' bajo el total: piezas de cada denominación x su valor (para cuadrar contra el neto)."""
    fila = ubicacion.fila_total_general + 1
    escribir_nota(hoja, fila, 2, "Valor en pesos de las piezas")
    for desplazamiento, denominacion in enumerate(DENOMINACIONES_EN_CENTAVOS):
        columna = COLUMNA_PRIMERA_DENOMINACION + desplazamiento
        letra = get_column_letter(columna)
        celda = hoja.cell(row=fila, column=columna,
                          value=f"={letra}{ubicacion.fila_total_general}*{denominacion / 100}")
        celda.number_format = "#,##0.00"
        celda.font = Font(name="Calibri", size=9, italic=True)


def _escribir_hoja_efectivo(hoja, opciones: dict, cobertura: CoberturaResuelta, sin_datos: pd.DataFrame):
    escribir_encabezado_del_reporte(
        hoja, opciones, "Reparto de efectivo por denominación",
        [cobertura.descripcion, "Algoritmo voraz: la menor cantidad de billetes y monedas por trabajador."])
    columnas = _columnas_hoja_efectivo()
    texto_total = f"TOTAL EN EFECTIVO — {len(sin_datos)} trabajador" + ("" if len(sin_datos) == 1 else "es")
    ubicacion = escribir_tabla_completa(
        hoja, FILA_ENCABEZADO_TABLA, columnas,
        [GrupoDeFilas([_fila_de_reparto(f) for f in sin_datos.itertuples(index=False)])], texto_total,
        congelar_en=f"C{FILA_ENCABEZADO_TABLA + 1}")
    _escribir_valor_por_denominacion(hoja, ubicacion)
    return ubicacion


def _escribir_hoja_resumen(hoja, opciones: dict, cobertura: CoberturaResuelta, con_clabe: pd.DataFrame,
                           ubic_dispersion, ubic_sin_datos):
    """Cuadre: lo dispersado + lo que va en efectivo = neto total; y cuánto fondear en cada banco."""
    escribir_encabezado_del_reporte(hoja, opciones, "Resumen de la dispersión", [cobertura.descripcion])
    referencia_dispersado = f"'{HOJA_DISPERSION}'!G{ubic_dispersion.fila_total_general}"
    referencia_efectivo = f"'{HOJA_SIN_DATOS}'!H{ubic_sin_datos.fila_total_general}"
    columnas = [ColumnaDeTabla("Concepto", 44), ColumnaDeTabla("Importe", 18, "importe", en_negrita=True)]
    filas = [["Total a dispersar por transferencia", f"={referencia_dispersado}"],
             ["Total sin datos bancarios (efectivo / por corregir)", f"={referencia_efectivo}"],
             ["Neto total de la nómina considerada", "=B7+B8"]]
    escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA, columnas, [GrupoDeFilas(filas)], None,
                            con_autofiltro=False, indice_columna_texto=0)
    _escribir_tabla_por_banco(hoja, con_clabe, ubic_dispersion)


def _escribir_tabla_por_banco(hoja, con_clabe: pd.DataFrame, ubic_dispersion):
    """Cuánto hay que fondear en cada banco (SUMIF sobre la hoja Dispersión)."""
    primera, ultima = ubic_dispersion.primera_fila_datos, ubic_dispersion.ultima_fila_cuerpo
    bancos = sorted({str(b) if str(b) else "(Sin nombre de banco)" for b in con_clabe["Banco"]})
    filas = []
    for banco in bancos:
        criterio = "" if banco == "(Sin nombre de banco)" else banco
        rango_bancos = f"'{HOJA_DISPERSION}'!D{primera}:D{ultima}"
        rango_importes = f"'{HOJA_DISPERSION}'!G{primera}:G{ultima}"
        filas.append([banco, f'=SUMIF({rango_bancos},"{criterio}",{rango_importes})',
                      f'=COUNTIF({rango_bancos},"{criterio}")'])
    columnas = [ColumnaDeTabla("Banco", 44), ColumnaDeTabla("Importe", 18, "importe", en_negrita=True),
                ColumnaDeTabla("Trabajadores", 14, "entero")]
    # La tabla por banco queda debajo del cuadre (3 filas + encabezado + 2 de aire).
    escribir_tabla_completa(hoja, FILA_ENCABEZADO_TABLA + 6, columnas, [GrupoDeFilas(filas)], None,
                            con_autofiltro=False, indice_columna_texto=0)
    hoja.freeze_panes = None


# ──────────────────────────────────────────────
# 3. CONSTRUCTOR PRINCIPAL (sin base de datos)
# ──────────────────────────────────────────────
def _lineas_de_resumen_para_el_log(con_clabe: pd.DataFrame, sin_datos: pd.DataFrame,
                                   ruta_csv: str | None) -> list[str]:
    lineas = [f"Trabajadores: {len(con_clabe) + len(sin_datos)}",
              f"Total a dispersar: ${con_clabe['Neto'].sum():,.2f} ({len(con_clabe)} trabajador(es) con CLABE válida)"]
    if len(sin_datos):
        lineas.append(f"Sin datos bancarios válidos: {len(sin_datos)} trabajador(es), ${sin_datos['Neto'].sum():,.2f}")
    if ruta_csv:
        lineas.append(f"Archivo de dispersión (CSV): {ruta_csv}")
    return lineas


def _advertencias_de_clabe(sin_datos: pd.DataFrame) -> list[str]:
    """Avisa de quienes SÍ capturaron una CLABE pero está mal (un error de captura que conviene corregir)."""
    con_clabe_invalida = int((sin_datos["CLABE"] != "").sum())
    if not con_clabe_invalida:
        return []
    return [f"{con_clabe_invalida} trabajador(es) tienen una CLABE capturada pero inválida; "
            f"revisa la hoja '{HOJA_SIN_DATOS}'."]


def construir_libro_dispersion_bancaria(df_movimientos: pd.DataFrame, df_empleados: pd.DataFrame,
                                        df_datos_bancarios: pd.DataFrame, cobertura: CoberturaResuelta,
                                        ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Arma el .xlsx (y el .csv genérico) a partir de DataFrames (no toca la BD).

    df_movimientos: columnas de reportes.datasets.movimientos.COLUMNAS_MOVIMIENTOS (uno o varios periodos).
    df_empleados:   columnas de reportes.datasets.empleados.COLUMNAS_EMPLEADOS.
    df_datos_bancarios: columnas de reportes.datasets.dispersion_datos.COLUMNAS_DATOS_BANCARIOS.
    """
    if df_movimientos.empty:
        raise ValueError("La cobertura elegida no tiene movimientos. Verifica el periodo y los departamentos.")
    concepto = (opciones.get("concepto_pago") or "").strip() or concepto_de_pago_por_omision(cobertura)
    pagos, advertencias = armar_filas_de_pago(df_movimientos, df_empleados, df_datos_bancarios,
                                              opciones.get("solo_neto_positivo", True))
    if pagos.empty:
        raise ValueError("Ningún trabajador del filtro tiene un neto por pagar en la cobertura elegida.")
    con_clabe, sin_datos = separar_por_clabe_valida(pagos)

    libro = Workbook()
    hoja = libro.active
    hoja.title = HOJA_DISPERSION
    ubic_dispersion = _escribir_hoja_dispersion(hoja, opciones, cobertura, concepto, con_clabe)
    ubic_sin_datos = _escribir_hoja_sin_datos(libro.create_sheet(HOJA_SIN_DATOS), opciones, cobertura, sin_datos)
    if opciones.get("incluir_efectivo", True) and not sin_datos.empty:
        _escribir_hoja_efectivo(libro.create_sheet(HOJA_EFECTIVO), opciones, cobertura, sin_datos)
    _escribir_hoja_resumen(libro.create_sheet(HOJA_RESUMEN), opciones, cobertura, con_clabe, ubic_dispersion,
                           ubic_sin_datos)
    acomodar_encabezados_del_libro(libro)  # con los anchos ya definitivos, el texto no queda bajo el logo
    libro.save(ruta_salida)

    ruta_csv = _escribir_csv_si_se_pidio(ruta_salida, con_clabe, concepto, opciones)
    resultado = ResultadoReporte(
        filas_exportadas=len(pagos), trabajadores=len(pagos),
        resumen=_lineas_de_resumen_para_el_log(con_clabe, sin_datos, ruta_csv),
        advertencias=advertencias + _advertencias_de_clabe(sin_datos),
        archivos_adicionales=[ruta_csv] if ruta_csv else [])
    return resultado


def _escribir_csv_si_se_pidio(ruta_xlsx: str, con_clabe: pd.DataFrame, concepto: str, opciones: dict) -> str | None:
    if not opciones.get("generar_csv", True) or con_clabe.empty:
        return None
    archivo = construir_layout_banco(opciones.get("banco_layout", "generico"),
                                     convertir_a_filas_de_layout(con_clabe, concepto))
    return guardar_layout(ruta_sin_extension(ruta_xlsx), archivo)


# ──────────────────────────────────────────────
# 4. GENERADOR (usa la BD)
# ──────────────────────────────────────────────
def generar_dispersion_bancaria(datos_conexion: DatosConexion, base_de_datos: str,
                                ruta_salida: str, opciones: dict) -> ResultadoReporte:
    """Consulta la BD (cobertura, movimientos, empleados, datos bancarios) y arma el libro."""
    resultado_cobertura = resolver_cobertura(datos_conexion, base_de_datos, opciones)
    with conexion_con_esquema(datos_conexion, base_de_datos) as (conexion, esquema):
        empleados = consultar_empleados(conexion, esquema, solo_activos=False,
                                        ids_departamento=opciones.get("ids_departamento"))
        movimientos, advertencias_movimientos = consultar_movimientos(conexion, esquema,
                                                                      resultado_cobertura.ids_periodo)
        datos_bancarios = consultar_datos_bancarios(conexion, esquema)
        nombre_empresa = nombre_de_empresa_para_encabezado(conexion, base_de_datos, opciones)

    resultado = construir_libro_dispersion_bancaria(
        movimientos, empleados, datos_bancarios, describir_cobertura(resultado_cobertura), ruta_salida,
        opciones_con_nombre_de_empresa(opciones, nombre_empresa))
    avisos_de_cobertura = list(getattr(resultado_cobertura, "advertencias", []))
    resultado.advertencias = avisos_de_cobertura + advertencias_movimientos + resultado.advertencias
    return resultado
