"""Validación de la CLABE interbancaria (18 dígitos con dígito verificador).

La CLABE la define Banxico: 3 dígitos de banco + 3 de plaza + 11 de cuenta + 1 dígito
verificador. El verificador se calcula así (se usa para detectar capturas mal hechas
ANTES de mandar una dispersión, porque un banco rechaza el archivo completo o, peor,
abona a otra cuenta):

  1. A cada uno de los primeros 17 dígitos se le asigna un peso que se repite 3, 7, 1, 3, 7, 1...
  2. Se multiplica dígito por peso y de cada producto se conserva SOLO la última cifra (módulo 10).
  3. Se suman esos 17 residuos.
  4. Verificador = (10 - (suma módulo 10)) módulo 10.
"""

import re
from dataclasses import dataclass

LONGITUD_CLABE = 18
PESOS_CLABE = (3, 7, 1)


@dataclass(frozen=True)
class ResultadoValidacionClabe:
    es_valida: bool
    clabe_limpia: str            # solo los dígitos (si venía con espacios o guiones)
    motivo: str | None = None    # texto en español para la hoja "Sin datos bancarios"


def limpiar_clabe(valor) -> str:
    """Quita espacios y guiones (se capturan a veces como '0121 8000 ...'). No toca letras."""
    if valor is None:
        return ""
    texto = str(valor).strip()
    if re.fullmatch(r"\d+\.0", texto):   # pandas convierte 1234 en "1234.0" cuando hay nulos
        texto = texto[:-2]
    return re.sub(r"[\s\-]", "", texto)


def calcular_digito_verificador_clabe(primeros_diecisiete: str) -> int:
    suma_de_residuos = sum((int(digito) * PESOS_CLABE[posicion % 3]) % 10
                           for posicion, digito in enumerate(primeros_diecisiete))
    return (10 - suma_de_residuos % 10) % 10


def validar_clabe(valor) -> ResultadoValidacionClabe:
    """Valida longitud, que sean solo dígitos y el dígito verificador."""
    clabe = limpiar_clabe(valor)
    if not clabe:
        return ResultadoValidacionClabe(False, clabe, "Sin CLABE")
    if not clabe.isdigit():
        return ResultadoValidacionClabe(False, clabe, "La CLABE contiene caracteres que no son dígitos")
    if len(clabe) != LONGITUD_CLABE:
        return ResultadoValidacionClabe(
            False, clabe, f"La CLABE debe tener {LONGITUD_CLABE} dígitos (tiene {len(clabe)})")
    if calcular_digito_verificador_clabe(clabe[:17]) != int(clabe[17]):
        return ResultadoValidacionClabe(False, clabe, "CLABE inválida: el dígito verificador no coincide")
    return ResultadoValidacionClabe(True, clabe)
