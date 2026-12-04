"""Datos INVENTADOS que reproducen las cifras de la lista de raya de referencia (spec 3.4).

Periodo Semanal 48 (28/Nov/2026 - 04/Dic/2026): 7 trabajadores; Administrativo 3
(neto 8,195.00) y Temporales 4 (neto 4,410.40); percepciones 13,231.68;
deducciones 626.28; neto 12,605.40; obligaciones 5,032.56.
Todos los nombres, RFC y NSS son inventados.
"""

import datetime

import pandas as pd

from reportes.predefinidos.validacion_datos import calcular_digito_verificador_nss

ID_PERIODO = 4801

CONCEPTOS = {  # id: (numero, tipo, descripcion)
    1: (1, "P", "Sueldo"),
    5: (5, "P", "Séptimo día"),
    45: (45, "D", "I.S.R. (sp)"),
    52: (52, "D", "I.M.S.S."),
    99: (99, "D", "Ajuste al neto"),
    107: (107, "D", "I.S.R. antes de Subs al Empleo"),
    108: (108, "D", "Subs al Empleo acreditado"),
    250: (250, "O", "SAR"),
    251: (251, "O", "2% Impuesto estatal"),
    252: (252, "O", "Riesgo de trabajo"),
    253: (253, "O", "I.M.S.S. empresa"),
    254: (254, "O", "Infonavit empresa"),
    255: (255, "O", "Guardería"),
}
OBLIGACIONES_TOTALES = {250: 290.92, 251: 396.96, 252: 872.72, 253: 2599.24, 254: 727.28, 255: 145.44}

# id_empleado: (codigo, nombre, departamento, sueldo, septimo, isr, imss, ajuste)
TRABAJADORES = {
    1: ("A01", "Ana Demo Pruebas", "Administrativo", 2500.00, 440.37, 150.00, 58.70, 0.00),
    2: ("A02", "Beto Ficticio Uno", "Administrativo", 2500.00, 440.37, 150.00, 58.70, 0.01),
    3: ("A03", "Carla Inventada Dos", "Administrativo", 2500.00, 440.38, 150.00, 58.70, 0.01),
    4: ("T01", "Diego Temporal Tres", "Temporales", 1000.00, 102.64, 0.0, 0.0, 0.04),
    5: ("T02", "Elena Temporal Cuatro", "Temporales", 1000.00, 102.64, 0.0, 0.0, 0.04),
    6: ("T03", "Fabio Temporal Cinco", "Temporales", 1000.00, 102.64, 0.0, 0.0, 0.04),
    7: ("T04", "Gina Temporal Seis", "Temporales", 1000.00, 102.64, 0.0, 0.0, 0.04),
}


def _nss_valido_inventado(semilla: int) -> str:
    primeros_diez = f"{4800000000 + semilla * 7919:010d}"
    return primeros_diez + str(calcular_digito_verificador_nss(primeros_diez))


def construir_empleados_falsos() -> pd.DataFrame:
    filas = []
    for id_empleado, (codigo, nombre, depto, *_resto) in TRABAJADORES.items():
        filas.append({"IdEmpleado": id_empleado, "Codigo": codigo, "Nombre": nombre,
                      "NSS": _nss_valido_inventado(id_empleado), "RFC": f"DEMO90010{id_empleado}AB1",
                      "CURP": f"DEMO90010{id_empleado}HJCXXX01", "SalarioDiario": 400.0 + id_empleado,
                      "SDI": 420.0 + id_empleado, "IdDepartamento": 1 if depto == "Administrativo" else 2,
                      "Departamento": depto, "TipoContrato": "1"})
    return pd.DataFrame(filas)


def _repartir_exacto(total: float, partes: int) -> list[float]:
    """Divide en `partes` importes de 2 decimales que suman EXACTO el total (el último absorbe el resto)."""
    base = round(total / partes, 2)
    reparto = [base] * (partes - 1)
    reparto.append(round(total - sum(reparto), 2))
    return reparto


def construir_movimientos_falsos() -> pd.DataFrame:
    importes_por_empleado = {i: {} for i in TRABAJADORES}
    for id_empleado, (_c, _n, _d, sueldo, septimo, isr, imss, ajuste) in TRABAJADORES.items():
        importes_por_empleado[id_empleado].update({1: sueldo, 5: septimo, 45: isr, 52: imss, 99: ajuste})
        if isr:
            importes_por_empleado[id_empleado].update({107: 160.00, 108: -10.00})
    for id_concepto, total in OBLIGACIONES_TOTALES.items():
        for id_empleado, parte in zip(TRABAJADORES, _repartir_exacto(total, len(TRABAJADORES))):
            importes_por_empleado[id_empleado][id_concepto] = parte

    filas = []
    for id_empleado, importes in importes_por_empleado.items():
        for id_concepto, importe in importes.items():
            if importe == 0:
                continue  # los importes en cero no generan columna (spec 3.2)
            numero, tipo, descripcion = CONCEPTOS[id_concepto]
            filas.append({"IdPeriodo": ID_PERIODO, "IdEmpleado": id_empleado, "IdConcepto": id_concepto,
                          "NumeroConcepto": numero, "TipoConcepto": tipo, "DescripcionConcepto": descripcion,
                          "Valor": 7.0 if id_concepto == 1 else None, "Importe": importe})
    return pd.DataFrame(filas)


def construir_encabezado_falso():
    from reportes.predefinidos.lista_de_raya import EncabezadoListaDeRaya
    return EncabezadoListaDeRaya(
        empresa="Empresa Demo SA de CV", nombre_tipo_periodo="Semanal", numero_periodo=48, ejercicio=2026,
        fecha_inicio=datetime.date(2026, 11, 28), fecha_fin=datetime.date(2026, 12, 4),
        generado=datetime.datetime(2026, 12, 5, 9, 30))
