"""Suavizado de color ("tint") para los rellenos de Excel.

Excel no soporta transparencia real en el relleno de una celda. Si usamos un
color institucional fuerte para bandear filas, cansa la vista y compite con el
texto. La solución es mezclar el color con blanco en un porcentaje, que es lo
que hace esta función (HANDOFF.md, Sección 7).
"""

import re

_PATRON_COLOR_HEX = re.compile(r"^#?([0-9A-Fa-f]{6})$")


def _separar_canales(color_hex: str) -> tuple[int, int, int]:
    """Convierte 'RRGGBB' o '#RRGGBB' en tres enteros (rojo, verde, azul)."""
    coincidencia = _PATRON_COLOR_HEX.match(color_hex.strip())
    if coincidencia is None:
        raise ValueError(f"Color hexadecimal inválido: {color_hex!r} (se espera #RRGGBB)")
    texto = coincidencia.group(1)
    return int(texto[0:2], 16), int(texto[2:4], 16), int(texto[4:6], 16)


def _mezclar_canal_con_blanco(canal: int, fraccion_blanco: float) -> int:
    """Acerca un canal (0-255) al blanco; redondea hacia arriba en el .5.

    Se usa int(x + 0.5) en lugar de round() porque round() de Python redondea
    "al par" (banker's rounding) y los ejemplos verificados del handoff
    esperan el redondeo escolar.
    """
    return int(canal + (255 - canal) * fraccion_blanco + 0.5)


def tint(color_hex: str, p: float, con_almohadilla: bool = True) -> str:
    """Devuelve el color mezclado con blanco una fracción `p` (0 = igual, 1 = blanco).

    Ejemplo verificado: tint("#99763c", 0.88) -> "#F3EFE8".
    `con_almohadilla=False` devuelve "F3EFE8" (openpyxl acepta ambos formatos).
    """
    if not 0 <= p <= 1:
        raise ValueError(f"La fracción de mezcla debe estar entre 0 y 1, llegó {p}")
    rojo, verde, azul = _separar_canales(color_hex)
    canales_nuevos = [_mezclar_canal_con_blanco(c, p) for c in (rojo, verde, azul)]
    texto = "".join(f"{c:02X}" for c in canales_nuevos)
    return f"#{texto}" if con_almohadilla else texto
