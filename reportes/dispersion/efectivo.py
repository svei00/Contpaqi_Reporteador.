"""Reparto de efectivo por denominaciones (billetes y monedas) para pagar en caja.

ContpaqI ya imprime este desglose en su lista de raya; aquí se reproduce para el
dinero que NO se dispersa por banco (trabajadores sin CLABE válida).

Algoritmo VORAZ: se toma de cada denominación, de mayor a menor, todas las piezas
que caben. Con la serie 500, 200, 100, 50, 20, 10, 5, 2, 1, 0.5 el voraz da siempre
el menor número de piezas. Todo se calcula en CENTAVOS enteros para evitar los
errores de redondeo de los decimales (0.1 + 0.2 != 0.3 en coma flotante).
"""

from dataclasses import dataclass

DENOMINACIONES_EN_CENTAVOS = (50000, 20000, 10000, 5000, 2000, 1000, 500, 200, 100, 50)


def formatear_denominacion(centavos: int) -> str:
    """'$500', '$0.50'."""
    return f"${centavos // 100}" if centavos % 100 == 0 else f"${centavos / 100:.2f}"


@dataclass(frozen=True)
class RepartoDeEfectivo:
    piezas_por_denominacion: dict[int, int]   # {centavos de la denominación: cantidad de piezas}
    resto_en_centavos: int                    # lo que queda por debajo de la moneda más chica ($0.50)


def convertir_a_centavos(importe: float) -> int:
    return int(round(float(importe) * 100))


def repartir_efectivo(importe: float) -> RepartoDeEfectivo:
    """Desglosa `importe` (en pesos) en piezas; el sobrante menor a $0.50 queda en `resto_en_centavos`."""
    pendiente = max(convertir_a_centavos(importe), 0)
    piezas = {}
    for denominacion in DENOMINACIONES_EN_CENTAVOS:
        piezas[denominacion], pendiente = divmod(pendiente, denominacion)
    return RepartoDeEfectivo(piezas, pendiente)
