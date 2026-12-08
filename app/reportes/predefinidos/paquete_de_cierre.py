"""Paquete de cierre mensual: de una vez los reportes que pide el cierre.

Lee de DOS bases (Contabilidad y Nóminas) y deja en la carpeta del mes ("11. Noviembre"):
  - la balanza del mes ANTERIOR (el punto de partida del mes que se cierra);
  - el auxiliar de la cuenta 205-01 de enero al fin del mes;
  - el ISN del mes (por fecha de pago del CFDI);
  - la lista de raya y las obligaciones patronales del mes, una por tipo de periodo;
  - lo que se pega en el papel de trabajo (balanza y bancos del mes que se cierra);
más un Excel índice con lo que se generó, las cifras y lo que hay que revisar.

Si una pieza falla, las demás se generan igual y el índice dice por qué.

Estructura: qué piezas van (sin BD salvo los tipos de periodo) -> generarlas -> escribir el índice.
"""

import datetime
import os
from dataclasses import dataclass

from openpyxl import Workbook

from acceso_datos.conexion import DatosConexion, abrir_conexion
from acceso_datos.introspeccion import obtener_nombre_empresa
from config import logos, perfiles
from exportacion import tabla_reporte
from exportacion.encabezado_reporte import acomodar_encabezados_del_libro
from exportacion.estilos_excel import color_de_banda, estilizar_celda_de_datos
from exportacion.formato_fechas import NOMBRES_MESES, formatear_fecha_hora
from mapeo_esquema.mapeo_columnas import EsquemaNominas
from reportes.catalogos_nomina import calcular_limites_del_mes, consultar_periodos_que_tocan_el_mes
from reportes.datasets.auxiliar import limpiar_codigo
from reportes.datasets.cobertura import (COBERTURA_MES, CRITERIO_FECHA_FIN, asignar_periodos_al_mes,
                                         etiqueta_de_archivo_de_mes)
from reportes.datasets.movimientos import consultar_movimientos
from reportes.predefinidos.auxiliar_cuentas import generar_auxiliar_cuentas, nombre_de_archivo_de_auxiliar
from reportes.predefinidos.balanza_comprobacion import (generar_balanza_comprobacion, nombre_de_archivo_de_balanza,
                                                        pisaria_un_archivo_ajeno)
from reportes.predefinidos.isn_mensual import generar_isn_mensual
from reportes.predefinidos.lista_de_raya import generar_lista_de_raya
from reportes.predefinidos.obligaciones_patronales import generar_obligaciones_patronales
from reportes.predefinidos.para_el_papel import generar_para_el_papel, nombre_de_archivo_para_el_papel
from reportes.registro import ResultadoReporte

CUENTA_DE_CIERRE = "205-01-000"
SUFIJO_DE_NUESTRA_BALANZA = " (reporteador)"
NOMBRE_HOJA_INDICE = "Cierre"
GENERADO, POR_REVISAR, NO_GENERADO = "Generado", "Revisar", "No se generó"


@dataclass
class Pieza:
    """Un reporte del paquete, todavía sin generar."""
    nombre: str
    archivo: str          # solo el nombre; la carpeta es la del paquete
    base_de_datos: str
    generador: object
    opciones: dict


@dataclass
class PiezaGenerada:
    nombre: str
    ruta: str | None = None
    resultado: ResultadoReporte | None = None
    error: str = ""

    @property
    def estado(self) -> str:
        if self.resultado is None:
            return NO_GENERADO
        return POR_REVISAR if self.resultado.advertencias else GENERADO


# ──────────────────────────────────────────────
# 1. NOMBRES Y PIEZAS
# ──────────────────────────────────────────────
def mes_anterior(ejercicio: int, mes: int) -> tuple[int, int]:
    return (ejercicio - 1, 12) if mes == 1 else (ejercicio, mes - 1)


def nombre_de_carpeta_del_mes(mes: int) -> str:
    """'11. Noviembre', como están las carpetas del cliente."""
    return f"{mes:02d}. {NOMBRES_MESES[mes - 1]}"


def nombre_de_archivo_del_paquete(ejercicio: int, mes: int) -> str:
    return f"Paquete de cierre {mes:02d}-{ejercicio}.xlsx"


def ruta_sugerida_del_paquete(carpeta_del_cliente: str, ejercicio: int, mes: int) -> str:
    return os.path.join(carpeta_del_cliente, nombre_de_carpeta_del_mes(mes),
                        nombre_de_archivo_del_paquete(ejercicio, mes))


def pieza_de_balanza(carpeta: str, base_contabilidad: str, ejercicio: int, mes: int) -> Pieza:
    """Balanza del mes anterior. Si ahí ya está la que exportó CONTPAQi, no se toca: se compara contra ella."""
    ejercicio_anterior, periodo = mes_anterior(ejercicio, mes)
    archivo = nombre_de_archivo_de_balanza(ejercicio_anterior, periodo)
    opciones = {"ejercicio": ejercicio_anterior, "periodo": periodo}
    de_contpaqi = os.path.join(carpeta, archivo)
    if pisaria_un_archivo_ajeno(de_contpaqi):
        opciones["ruta_comparar"] = de_contpaqi
        raiz, extension = os.path.splitext(archivo)
        archivo = raiz + SUFIJO_DE_NUESTRA_BALANZA + extension
    return Pieza(f"Balanza {periodo:02d}-{ejercicio_anterior}", archivo, base_contabilidad,
                 generar_balanza_comprobacion, opciones)


def pieza_de_auxiliar(base_contabilidad: str, ejercicio: int, mes: int, cuenta: str) -> Pieza:
    """Auxiliar de la cuenta (con sus subcuentas) de enero al último día del mes."""
    desde, hasta = datetime.date(ejercicio, 1, 1), calcular_limites_del_mes(ejercicio, mes)[1]
    codigo = limpiar_codigo(cuenta)
    return Pieza(f"Auxiliar {cuenta}", nombre_de_archivo_de_auxiliar(codigo, codigo, desde, hasta),
                 base_contabilidad, generar_auxiliar_cuentas,
                 {"fecha_desde": desde, "fecha_hasta": hasta, "cuenta_desde": codigo, "cuenta_hasta": codigo,
                  "con_conciliacion": False})


def pieza_para_el_papel(base_contabilidad: str, ejercicio: int, mes: int) -> Pieza:
    return Pieza("Para el papel de trabajo", nombre_de_archivo_para_el_papel(ejercicio, mes), base_contabilidad,
                 generar_para_el_papel, {"ejercicio": ejercicio, "periodo": mes})


def pieza_de_isn(base_nomina: str, ejercicio: int, mes: int, tasa_isn: float | None) -> Pieza:
    return Pieza("ISN del mes", f"ISN {NOMBRES_MESES[mes - 1]} {ejercicio}.xlsx", base_nomina, generar_isn_mensual,
                 {"ejercicio": ejercicio, "mes": mes, "tasa_isn": tasa_isn})


def piezas_por_tipo_de_periodo(base_nomina: str, ejercicio: int, mes: int, criterio_mes: str,
                               tipos: list[tuple[int, str]]) -> list[Pieza]:
    """Lista de raya y obligaciones patronales del mes, una de cada una por tipo de periodo."""
    piezas = []
    for id_tipo, nombre_tipo in tipos:
        opciones = {"cobertura": COBERTURA_MES, "id_tipo_periodo": id_tipo, "ejercicio": ejercicio, "mes": mes,
                    "criterio_mes": criterio_mes}
        etiqueta = etiqueta_de_archivo_de_mes(nombre_tipo, ejercicio, mes)
        for titulo, generador in (("Lista de raya", generar_lista_de_raya),
                                  ("Obligaciones patronales", generar_obligaciones_patronales)):
            piezas.append(Pieza(f"{titulo} {nombre_tipo}", f"{titulo} {etiqueta}.xlsx", base_nomina, generador,
                                opciones))
    return piezas


def consultar_tipos_con_nomina(datos: DatosConexion, base_nomina: str, ejercicio: int, mes: int,
                               criterio_mes: str) -> list[tuple[int, str]]:
    """[(id, nombre)] de los tipos de periodo que tienen movimientos en los periodos del mes."""
    conexion = abrir_conexion(datos, base_nomina)
    try:
        esquema = EsquemaNominas.descubrir(conexion)
        periodos = consultar_periodos_que_tocan_el_mes(conexion, esquema, ejercicio, mes)
        if periodos.empty:
            return []
        asignados = asignar_periodos_al_mes(periodos, ejercicio, mes, criterio_mes)
        del_mes = asignados[asignados["Incluido"]]
        movimientos, _ = consultar_movimientos(conexion, esquema, [int(i) for i in del_mes["IdPeriodo"]])
    finally:
        conexion.close()
    con_nomina = del_mes[del_mes["IdPeriodo"].isin(movimientos["IdPeriodo"])]
    return sorted({(int(i), str(n)) for i, n in zip(con_nomina["IdTipoPeriodo"], con_nomina["NombreTipoPeriodo"])})


# ──────────────────────────────────────────────
# 2. GENERAR CADA PIEZA
# ──────────────────────────────────────────────
def generar_pieza(datos: DatosConexion, carpeta: str, pieza: Pieza) -> PiezaGenerada:
    """Corre un reporte del paquete. Un error se anota y no detiene a los demás."""
    ruta = os.path.join(carpeta, pieza.archivo)
    opciones = {**pieza.opciones, "ruta_logo": logos.ruta_logo_de_empresa(datos.servidor, pieza.base_de_datos)}
    try:
        resultado = pieza.generador(datos, pieza.base_de_datos, ruta, opciones)
    except PermissionError:
        return PiezaGenerada(pieza.nombre, error=f"{pieza.archivo} está abierto en Excel: ciérralo y vuelve a generar.")
    except Exception as error:
        return PiezaGenerada(pieza.nombre, error=str(error))
    return PiezaGenerada(pieza.nombre, ruta, resultado)


# ──────────────────────────────────────────────
# 3. EL ÍNDICE
# ──────────────────────────────────────────────
def _renglones_de_detalle(generada: PiezaGenerada) -> list[tuple[str, str, str]]:
    """(reporte, qué es, texto): primero lo que hay que atender y al final las cifras."""
    if generada.resultado is None:
        return [(generada.nombre, NO_GENERADO, generada.error)]
    resultado = generada.resultado
    return ([(generada.nombre, POR_REVISAR, t) for t in resultado.advertencias]
            + [(generada.nombre, "Pendiente", t) for t in resultado.pendientes]
            + [(generada.nombre, "Cifra", t) for t in resultado.resumen])


def _escribir_tabla(hoja, fila: int, titulos: list[str], filas: list[tuple]) -> int:
    """Tabla sencilla; las filas por atender van resaltadas. Devuelve la fila que sigue."""
    tabla_reporte.escribir_encabezados_de_tabla(
        hoja, fila, [tabla_reporte.ColumnaDeTabla(t) for t in titulos], alto_fila=20)
    for numero, valores in enumerate(filas, start=1):
        color = tabla_reporte.ROJO_CLARO if valores[1] in (NO_GENERADO, POR_REVISAR) else color_de_banda(numero)
        for columna, valor in enumerate(valores, start=1):
            estilizar_celda_de_datos(hoja.cell(row=fila + numero, column=columna, value=valor), color)
    return fila + len(filas) + 1


def escribir_indice(ruta: str, generadas: list[PiezaGenerada], ejercicio: int, mes: int, opciones: dict):
    libro = Workbook()
    hoja = libro.active
    hoja.title = NOMBRE_HOJA_INDICE
    fila = tabla_reporte.escribir_encabezado_del_reporte(
        hoja, opciones, f"Paquete de cierre — {NOMBRES_MESES[mes - 1]} {ejercicio}",
        [f"Generado: {formatear_fecha_hora(datetime.datetime.now())}"])
    archivos = [(g.nombre, g.estado, os.path.basename(g.ruta) if g.ruta else None) for g in generadas]
    siguiente = _escribir_tabla(hoja, fila, ["Reporte", "Estado", "Archivo (clic para abrir)"], archivos)
    for numero, (_, _, archivo) in enumerate(archivos, start=1):
        if archivo:
            hoja.cell(row=fila + numero, column=3).hyperlink = archivo  # relativo: la carpeta se puede mover
    # Los archivos de la propia carpeta se nombran sin la ruta, para que el renglón no se salga de la hoja.
    carpeta = os.path.dirname(os.path.abspath(ruta)) + os.sep
    detalle = [(nombre, que_es, texto.replace(carpeta, ""))
               for generada in generadas for nombre, que_es, texto in _renglones_de_detalle(generada)]
    _escribir_tabla(hoja, siguiente + 1, ["Reporte", "Qué es", "Detalle"], detalle)
    for letra, ancho in (("A", 38), ("B", 16), ("C", 90)):
        hoja.column_dimensions[letra].width = ancho
    hoja.page_setup.orientation = "landscape"
    hoja.page_setup.fitToHeight = 0
    hoja.sheet_properties.pageSetUpPr.fitToPage = True
    acomodar_encabezados_del_libro(libro)
    libro.save(ruta)


def _resultado_del_paquete(generadas: list[PiezaGenerada]) -> ResultadoReporte:
    """Junta lo de todas las piezas; cada aviso dice de cuál viene."""
    hechas = [g for g in generadas if g.resultado is not None]
    advertencias = [f"{g.nombre}: NO se generó. {g.error}" for g in generadas if g.resultado is None]
    advertencias += [f"{g.nombre}: {t}" for g in hechas for t in g.resultado.advertencias]
    return ResultadoReporte(
        filas_exportadas=len(hechas), trabajadores=0,
        resumen=[f"{g.nombre}: {g.estado.lower()}" for g in generadas],
        advertencias=advertencias,
        pendientes=[f"{g.nombre}: {t}" for g in hechas for t in g.resultado.pendientes],
        archivos_adicionales=[g.ruta for g in hechas])


# ──────────────────────────────────────────────
# 4. GENERADOR
# ──────────────────────────────────────────────
def _preparar_carpeta(ruta_salida: str) -> str:
    """Crea la subcarpeta del mes si falta; la carpeta del cliente debe existir ya."""
    carpeta = os.path.dirname(os.path.abspath(ruta_salida))
    if not os.path.isdir(os.path.dirname(carpeta)):
        raise ValueError(f"No existe la carpeta del cliente: {os.path.dirname(carpeta)}")
    os.makedirs(carpeta, exist_ok=True)
    return carpeta


def generar_paquete_de_cierre(datos_conexion: DatosConexion, base_de_datos: str, ruta_salida: str,
                              opciones: dict) -> ResultadoReporte:
    """base_de_datos es la de Contabilidad; ruta_salida es el Excel índice (su carpeta recibe todo).

    opciones: ejercicio, mes y base_de_nomina (obligatorios); cuenta_de_cierre, tasa_isn y criterio_mes
    (opcionales: si faltan se usan los recordados de la empresa de Nóminas); ruta_logo, nombre_empresa.
    """
    base_nomina = opciones.get("base_de_nomina")
    if not base_nomina:
        raise ValueError("Falta elegir la empresa de Nóminas del paquete de cierre.")
    ejercicio, mes = int(opciones["ejercicio"]), int(opciones["mes"])
    recordado = perfiles.obtener_memoria_empresa(datos_conexion.servidor, base_nomina)
    tasa = opciones.get("tasa_isn") or recordado.get("tasa_isn")
    criterio = opciones.get("criterio_mes") or recordado.get("ultimo_criterio_mes") or CRITERIO_FECHA_FIN
    carpeta = _preparar_carpeta(ruta_salida)

    piezas = [pieza_de_balanza(carpeta, base_de_datos, ejercicio, mes),
              pieza_de_auxiliar(base_de_datos, ejercicio, mes, opciones.get("cuenta_de_cierre") or CUENTA_DE_CIERRE),
              pieza_de_isn(base_nomina, ejercicio, mes, tasa),
              pieza_para_el_papel(base_de_datos, ejercicio, mes)]
    sin_piezas = []
    try:
        tipos = consultar_tipos_con_nomina(datos_conexion, base_nomina, ejercicio, mes, criterio)
        if not tipos:
            raise ValueError("No hay nómina calculada en los periodos del mes.")
        piezas += piezas_por_tipo_de_periodo(base_nomina, ejercicio, mes, criterio, tipos)
    except Exception as error:
        sin_piezas.append(PiezaGenerada("Lista de raya y obligaciones patronales", error=str(error)))

    generadas = [generar_pieza(datos_conexion, carpeta, pieza) for pieza in piezas] + sin_piezas
    if not any(g.resultado for g in generadas):
        raise ValueError("No se pudo generar ningún reporte del cierre. " +
                         " | ".join(f"{g.nombre}: {g.error}" for g in generadas))
    if not opciones.get("nombre_empresa"):
        conexion = abrir_conexion(datos_conexion, base_nomina)
        try:
            opciones = {**opciones, "nombre_empresa": obtener_nombre_empresa(conexion, base_nomina)}
        finally:
            conexion.close()
    escribir_indice(ruta_salida, generadas, ejercicio, mes, opciones)
    return _resultado_del_paquete(generadas)
