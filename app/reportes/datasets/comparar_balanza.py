"""Compara nuestra balanza, renglón por renglón y al centavo, con el Excel que exporta CONTPAQi.

Es la prueba de que el reporte es de fiar (hace falta repetirla en enero, con saldos iniciales).
"""

import re
import warnings
from dataclasses import dataclass

from openpyxl import load_workbook

from reportes.datasets.balanza import NOMBRES_DE_LOS_SEIS_IMPORTES, RenglonDeBalanza, calcular_sumas_iguales

_PATRON_DE_CUENTA = re.compile(r"^\d{3}-\d{2}-\d{3}$")
_PATRON_DE_TITULO = re.compile(r"al\s+(\d{1,2}/[A-Za-z]{3}/\d{4})")
_TEXTOS_DE_LOS_IMPORTES = ("saldo inicial deudor", "saldo inicial acreedor", "cargos", "abonos",
                           "saldo actual deudor", "saldo actual acreedor")


@dataclass
class BalanzaLeida:
    fecha_corte: str | None                    # '31/Oct/2026'
    cuentas: dict                              # cuenta -> (nombre, [seis importes en centavos])
    sumas: list | None                         # seis importes en centavos


def _centavos(valor) -> int:
    """Celda vacía, con un espacio o en cero valen lo mismo."""
    return int(round(valor * 100)) if isinstance(valor, (int, float)) else 0


def leer_balanza_de_excel(ruta: str) -> BalanzaLeida:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")        # el Excel de CONTPAQi no trae estilo base: es inofensivo
        libro = load_workbook(ruta, data_only=True)
    filas = [list(fila) + [None] * (8 - len(fila)) for fila in libro.worksheets[0].iter_rows(values_only=True)]
    fecha, cuentas, sumas = None, {}, None
    for numero, fila in enumerate(filas):
        primera = str(fila[0] or "").strip()
        if fecha is None and numero < 6:
            coincidencia = _PATRON_DE_TITULO.search(primera)
            fecha = coincidencia.group(1) if coincidencia else None
        if _PATRON_DE_CUENTA.match(primera):
            cuentas[primera] = (str(fila[1] or "").strip(), [_centavos(v) for v in fila[2:8]])
        elif str(fila[1] or "").strip().startswith("Sumas Iguales") and numero + 1 < len(filas):
            siguiente = filas[numero + 1]       # las sumas acreedoras van en el renglón de abajo
            sumas = [_centavos(v) for v in (fila[2], siguiente[3], fila[4], fila[5], fila[6], siguiente[7])]
    if not cuentas:
        raise ValueError("Ese archivo no trae cuentas NNN-NN-NNN: no es una balanza exportada de CONTPAQi.")
    return BalanzaLeida(fecha, cuentas, sumas)


def _describir_importes_distintos(cuenta: str, nuestros: list, de_contpaqi: list) -> list[str]:
    return [f"{cuenta} {texto}: aquí {a / 100:,.2f}, CONTPAQi {b / 100:,.2f}"
            for texto, a, b in zip(_TEXTOS_DE_LOS_IMPORTES, nuestros, de_contpaqi) if a != b]


def comparar_balanzas(renglones: list[RenglonDeBalanza], fecha_corte: str, referencia: BalanzaLeida) -> list[str]:
    """Lista de diferencias en español; vacía = coinciden al centavo."""
    if referencia.fecha_corte and referencia.fecha_corte.lower() != fecha_corte.lower():
        return [f"El Excel de CONTPAQi está cortado al {referencia.fecha_corte} y esta balanza al {fecha_corte}."]
    nuestras = {r.cuenta: (r.nombre, [_centavos(v) for v in r.importes()]) for r in renglones}
    diferencias = [f"{c} solo está aquí" for c in nuestras if c not in referencia.cuentas]
    diferencias += [f"{c} solo está en CONTPAQi" for c in referencia.cuentas if c not in nuestras]
    for cuenta, (nombre, importes) in nuestras.items():
        if cuenta not in referencia.cuentas:
            continue
        otro_nombre, otros_importes = referencia.cuentas[cuenta]
        if nombre != otro_nombre:
            diferencias.append(f"{cuenta} se llama '{nombre}' aquí y '{otro_nombre}' en CONTPAQi")
        diferencias += _describir_importes_distintos(cuenta, importes, otros_importes)
    sumas = calcular_sumas_iguales(renglones)
    if referencia.sumas is None:
        diferencias.append("El Excel de CONTPAQi no trae el renglón de Sumas Iguales.")
    else:
        diferencias += _describir_importes_distintos(
            "Sumas iguales,", [_centavos(sumas[n]) for n in NOMBRES_DE_LOS_SEIS_IMPORTES], referencia.sumas)
    return diferencias
