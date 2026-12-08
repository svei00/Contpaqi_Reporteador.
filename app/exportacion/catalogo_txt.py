"""El `cuentas.txt` de ancho fijo de CONTPAQi, que lee el importador de XML.

Tres clases de renglón, separados por CRLF y en la codificación de Windows:
    F   la cuenta de flujo de efectivo (uno, al principio)
    C   una cuenta (228 caracteres)
    RF  el rubro NIF de la cuenta de arriba, si tiene
"""

CODIFICACION = "cp1252"
FIN_DE_LINEA = "\r\n"
SIN_AGRUPADOR = "0"            # así lo escribe CONTPAQi cuando la cuenta no tiene código del SAT


def _linea_de_cuenta(cuenta) -> str:
    banderas = (f"{cuenta.tipo} {int(cuenta.es_baja)} {cuenta.cuenta_de_mayor} {int(cuenta.es_de_efectivo)} "
                f"{cuenta.fecha_de_alta:%Y%m%d} {cuenta.sistema_de_origen:2d} {cuenta.moneda:4d} "
                # Dígito agrupador, segmentos y consumo: en cero (ver describir_lo_no_comparado).
                "   0 0    0  0 ")
    return ("C  " + cuenta.codigo.ljust(31)
            + cuenta.nombre[:50].ljust(51)
            + cuenta.nombre_en_otro_idioma[:50].ljust(51)
            + cuenta.codigo_padre.ljust(31)
            + banderas + (cuenta.agrupador_sat or SIN_AGRUPADOR).ljust(21))


def texto_del_catalogo(catalogo: list, cuenta_de_flujo: str) -> bytes:
    """El contenido completo del archivo."""
    lineas = [f"F  {cuenta_de_flujo.ljust(31)}"] if cuenta_de_flujo else []
    for cuenta in catalogo:
        lineas.append(_linea_de_cuenta(cuenta))
        if cuenta.rubro_nif:
            lineas.append(f"RF {cuenta.rubro_nif.ljust(11)}")
    return (FIN_DE_LINEA.join(lineas) + FIN_DE_LINEA).encode(CODIFICACION, errors="replace")


def cuentas_de_un_txt(contenido: bytes) -> dict[str, str]:
    """{código: renglón} de un cuentas.txt ya escrito, para saber qué cambió."""
    lineas = contenido.decode(CODIFICACION, errors="replace").splitlines()
    return {linea[3:34].strip(): linea.rstrip() for linea in lineas if linea.startswith("C  ")}
