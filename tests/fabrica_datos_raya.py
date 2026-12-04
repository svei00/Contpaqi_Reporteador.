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


# ══════════════════════════════════════════════════════════════════════
# Iteración 2 (reportes nuevos: dispersión, comparativo, altas y bajas, provisión...)
# Solo se AGREGAN funciones; las de arriba no se tocan. Todo inventado.
# ══════════════════════════════════════════════════════════════════════
ID_PERIODO_A = 4701          # semana 47 (la anterior a ID_PERIODO = 4801, semana 48)
ID_PERIODO_B = ID_PERIODO    # semana 48


def construir_cobertura_falsa():
    from reportes.datasets.contexto_de_generacion import CoberturaResuelta
    return CoberturaResuelta(descripcion="Lista de raya del 28/Nov/2026 al 04/Dic/2026 · Periodo 48",
                             etiqueta_archivo="Semanal 48-2026", cantidad_periodos=1)


def _clabe_valida_inventada(banco: str, semilla: int) -> str:
    """CLABE de 18 dígitos con dígito verificador correcto (banco de 3 dígitos + plaza + cuenta inventada)."""
    from reportes.dispersion.clabe import calcular_digito_verificador_clabe
    diecisiete = f"{banco}180{semilla:011d}"
    return diecisiete + str(calcular_digito_verificador_clabe(diecisiete))


def construir_datos_bancarios_falsos() -> pd.DataFrame:
    """Para los 7 trabajadores de la lista de raya: 3 con CLABE válida, 1 inválida, 1 solo cuenta, 1 nada, 1 corta."""
    valida_1 = _clabe_valida_inventada("012", 123456)
    valida_2 = _clabe_valida_inventada("072", 654321)
    valida_6 = _clabe_valida_inventada("012", 111222)
    invalida_3 = valida_1[:-1] + str((int(valida_1[-1]) + 1) % 10)   # mismo número con el verificador cambiado
    filas = [
        (1, "BBVA", "0123456789", valida_1),
        (2, "Banorte", "0987654321", valida_2),
        (3, "BBVA", "", invalida_3),
        (4, "", "00112233", ""),
        (5, "", "", ""),
        (6, "BBVA", "", valida_6),
        (7, "Banorte", "", valida_2[:17]),
    ]
    return pd.DataFrame(filas, columns=["IdEmpleado", "Banco", "Cuenta", "CLABE"])


def construir_empleados_con_alta_falsos() -> pd.DataFrame:
    """Los 7 empleados de siempre + el 8, que SOLO cobra en el periodo B del comparativo (un alta)."""
    empleados = construir_empleados_falsos()
    nuevo = {"IdEmpleado": 8, "Codigo": "N01", "Nombre": "Hugo Nuevo Siete", "NSS": _nss_valido_inventado(8),
             "RFC": "DEMO900108AB1", "CURP": "DEMO900108HJCXXX08", "SalarioDiario": 408.0, "SDI": 428.0,
             "IdDepartamento": 2, "Departamento": "Temporales", "TipoContrato": "1"}
    return pd.concat([empleados, pd.DataFrame([nuevo])], ignore_index=True)


def _fila_de_movimiento(id_periodo: int, id_empleado: int, id_concepto: int, numero: int, tipo: str,
                        descripcion: str, importe: float) -> dict:
    return {"IdPeriodo": id_periodo, "IdEmpleado": id_empleado, "IdConcepto": id_concepto,
            "NumeroConcepto": numero, "TipoConcepto": tipo, "DescripcionConcepto": descripcion,
            "Valor": 7.0 if id_concepto == 1 else 0.0, "Importe": importe}


def construir_movimientos_de_dos_periodos_falsos() -> pd.DataFrame:
    """Periodo A (47) = la lista de raya base; periodo B (48) = la misma con cambios conocidos:

      * Empleado 1: sueldo 2,500 -> 3,500 (+40 %): variación mayor al umbral de 20 %.
      * Empleado 7: NO está en B (una baja entre periodos).
      * Empleado 8: SOLO está en B (un alta entre periodos).
      * Concepto 60 'Bono de puntualidad' (empleado 2): solo en B -> concepto nuevo.
      * Concepto 70 'Prima dominical' (empleado 3): solo en A -> ya no aparece.
    Las obligaciones de B se calculan igual que en A para los empleados que siguen.
    """
    base = construir_movimientos_falsos()
    periodo_a = base.assign(IdPeriodo=ID_PERIODO_A)
    periodo_b = base[base["IdEmpleado"] != 7].copy()
    periodo_b.loc[(periodo_b["IdEmpleado"] == 1) & (periodo_b["IdConcepto"] == 1), "Importe"] = 3500.00
    extras_b = [
        _fila_de_movimiento(ID_PERIODO_B, 8, 1, 1, "P", "Sueldo", 1000.00),
        _fila_de_movimiento(ID_PERIODO_B, 8, 5, 5, "P", "Séptimo día", 102.64),
        _fila_de_movimiento(ID_PERIODO_B, 2, 60, 60, "P", "Bono de puntualidad", 200.00),
    ]
    extras_a = [_fila_de_movimiento(ID_PERIODO_A, 3, 70, 70, "P", "Prima dominical", 150.00)]
    return pd.concat([periodo_a, pd.DataFrame(extras_a), periodo_b, pd.DataFrame(extras_b)], ignore_index=True)


def construir_fechas_laborales_falsas() -> pd.DataFrame:
    """Fechas para los empleados 1 a 8 (ver la tabla); el 'ahora' de las pruebas es diciembre de 2026.

    id  alta        baja        reingreso   activo  qué prueba
    1   2020-03-15  -           -           sí      antiguo, sin movimientos en noviembre
    2   2026-11-10  -           -           sí      ALTA en noviembre
    3   2019-01-01  2026-11-20  -           no      BAJA en noviembre
    4   2026-11-25  2026-11-30  -           no      alta Y baja en noviembre (dos filas)
    5   2021-06-01  -           2026-11-05  sí      REINGRESO en noviembre
    6   2015-02-28  -           -           sí      antiguo; aniversario cerca del 28-feb
    7   2025-12-04  -           -           sí      ingreso hace casi un año (provisión)
    8   2026-01-01  -           -           sí      ingreso a inicio del año (provisión)
    """
    ts = pd.Timestamp
    filas = [
        (1, ts("2020-03-15"), pd.NaT, pd.NaT, "A", 1),
        (2, ts("2026-11-10"), pd.NaT, pd.NaT, "A", 1),
        (3, ts("2019-01-01"), ts("2026-11-20"), pd.NaT, "B", 0),
        (4, ts("2026-11-25"), ts("2026-11-30"), pd.NaT, "B", 0),
        (5, ts("2021-06-01"), pd.NaT, ts("2026-11-05"), "R", 1),
        (6, ts("2015-02-28"), pd.NaT, pd.NaT, "A", 1),
        (7, ts("2025-12-04"), pd.NaT, pd.NaT, "A", 1),
        (8, ts("2026-01-01"), pd.NaT, pd.NaT, "A", 1),
    ]
    return pd.DataFrame(filas, columns=["IdEmpleado", "FechaAlta", "FechaBaja", "FechaReingreso", "Estado", "EsActivo"])


# ──────────────────────────────────────────────
# Ayudas compartidas por las pruebas de los reportes de la iteración 2
# ──────────────────────────────────────────────
RUTA_SOFFICE_WINDOWS = r"C:\Program Files\LibreOffice\program\soffice.exe"


def buscar_libreoffice():
    """Ruta de soffice si está instalado (para recalcular fórmulas); None si no."""
    import shutil
    from pathlib import Path
    return shutil.which("soffice") or (RUTA_SOFFICE_WINDOWS if Path(RUTA_SOFFICE_WINDOWS).exists() else None)


def recalcular_con_libreoffice(ruta_xlsx, carpeta_destino):
    """Convierte el .xlsx con LibreOffice (recalcula todas las fórmulas) y devuelve la ruta del recalculado."""
    import subprocess
    from pathlib import Path
    subprocess.run([buscar_libreoffice(), "--headless", "--convert-to", "xlsx", "--outdir", str(carpeta_destino),
                    str(ruta_xlsx)], check=True, capture_output=True, timeout=180)
    return Path(carpeta_destino) / Path(ruta_xlsx).name


def crear_logo_png(ruta, ancho: int = 200, alto: int = 100):
    """Un PNG real (Pillow) para probar el encabezado con logo."""
    from PIL import Image
    Image.new("RGB", (ancho, alto), (49, 130, 223)).save(str(ruta))
    return str(ruta)


def columna_del_texto_del_encabezado(hoja) -> int:
    """Número de la primera columna con texto en la fila 1 (donde el helper de encabezado puso el nombre de la empresa)."""
    return next(c.column for c in hoja[1] if c.value is not None)


def ancho_acumulado_en_pixeles(hoja, hasta_columna: int) -> float:
    """Suma (en píxeles, ~7 por unidad) de los anchos de las columnas 1..hasta_columna, con 8.43 por omisión."""
    from openpyxl.utils import get_column_letter
    total = 0.0
    for numero in range(1, hasta_columna + 1):
        dimension = hoja.column_dimensions.get(get_column_letter(numero))
        if dimension is not None and dimension.hidden:
            continue
        total += (dimension.width if dimension is not None and dimension.width else 8.43) * 7
    return total


def comprobar_texto_junto_al_logo(hoja, texto_de_empresa: str, ancho_logo_pixeles: int = 144):
    """El texto de la empresa existe, NO queda debajo del logo (las columnas anteriores cubren su ancho) y
    tampoco se corre más de lo necesario (una columna menos ya no alcanzaría a cubrirlo)."""
    columna = columna_del_texto_del_encabezado(hoja)
    assert hoja.cell(row=1, column=columna).value == texto_de_empresa
    assert columna >= 2
    assert ancho_acumulado_en_pixeles(hoja, columna - 1) >= ancho_logo_pixeles, "el texto quedó encima del logo"
    assert columna == 2 or ancho_acumulado_en_pixeles(hoja, columna - 2) < ancho_logo_pixeles + 8, "el texto está más lejos de lo necesario"


def instalar_cobertura_falsa(monkeypatch, ids_periodo, descripcion="Lista de raya del 28/Nov/2026 al 04/Dic/2026",
                             etiqueta_archivo="Semanal 48-2026"):
    """Reemplaza `reportes.datasets.cobertura.resolver_periodos_de_cobertura` por una función sin BD.

    Los generadores la importan al ejecutarse, así que basta con parchear el atributo del módulo.
    Si el módulo todavía no existe (lo escribe otro ingeniero) se inyecta uno mínimo.
    """
    import sys
    import types
    from dataclasses import dataclass, field

    try:
        import reportes.datasets.cobertura as modulo_cobertura
    except ImportError:
        modulo_cobertura = types.ModuleType("reportes.datasets.cobertura")

        @dataclass
        class ResultadoCoberturaMinimo:
            ids_periodo: list
            df_periodos: object
            descripcion: str
            etiqueta_archivo: str
            advertencias: list = field(default_factory=list)

        modulo_cobertura.ResultadoCobertura = ResultadoCoberturaMinimo
        monkeypatch.setitem(sys.modules, "reportes.datasets.cobertura", modulo_cobertura)

    resultado = modulo_cobertura.ResultadoCobertura(
        ids_periodo=list(ids_periodo), df_periodos=pd.DataFrame(), descripcion=descripcion,
        etiqueta_archivo=etiqueta_archivo)
    llamadas = []

    def resolver_falso(datos_conexion, base_de_datos, opciones):
        llamadas.append(opciones)
        return resultado

    monkeypatch.setattr(modulo_cobertura, "resolver_periodos_de_cobertura", resolver_falso, raising=False)
    return llamadas
