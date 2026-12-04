# Especificación — Iteración 2: ISN 3%, logo, rangos de periodos y más reportes

> Autor: Opus/Sonnet (arquitecto de la sesión). Implementan: Sonnet (subagentes).
> Parte de `docs/espec-iteracion-lista-raya.md` (iteración 1, ya commiteada en
> `eb64603`). **Todo debe quedar accesible desde la GUI** (requisito explícito de
> Svei): cada reporte nuevo aparece como tarjeta en el selector, con sus filtros.
> Reglas de estilo: `HANDOFF.md` Sección 11. Sin BD real: lo no verificable contra
> servidor se resuelve por candidatos + `EsquemaIncompletoError` con pista a
> `python -m herramientas.diagnostico_esquema`.

## 1. ISN Jalisco = 3 % (corrige la Sección 4 de la iteración 1)
- La tasa por defecto es **3.00 %** (Jalisco). Ya no se infiere "la efectiva de
  ContpaqI" como valor inicial; la efectiva se sigue **mostrando** como dato.
- ContpaqI puede traer el ISN partido en **varios conceptos de tipo `O`** (p. ej.
  uno de 2 % y otro de 1 %, o un "2% Impuesto estatal" que en realidad calcula
  3 %). El reporte debe **detectar TODOS los conceptos de obligación cuya
  descripción coincida con el patrón ISN** (`impuesto estatal|sobre n[oó]mina|\bisn\b|
  impuesto n[oó]mina|educaci[oó]n|asistencia`, sin acentos, insensible a mayúsculas)
  y **sumarlos**. Hoja "ISN mensual": bloque "Conceptos de ISN en ContpaqI" con una
  fila por concepto (número, descripción, tasa implícita = importe/base, importe) y
  su suma; si la suma de tasas implícitas ≠ 3 % → advertencia visible en el reporte
  y en el log ("ContpaqI aplicó 2.00 %; Jalisco es 3.00 %. Diferencia: $X").
- La diferencia que importa es **ISN calculado al 3 % − ISN en ContpaqI**.
- La hoja "Base por concepto" (columna "¿Grava ISN?") se conserva.
- GUI: campo "Tasa ISN %" con valor inicial 3 (ya no vacío). Se recuerda por empresa.

## 2. Logo por empresa (en el Excel de TODOS los reportes)
- `exportacion/encabezado_reporte.py` YA EXISTE (contrato fijo, no cambiarlo sin
  avisar): `escribir_encabezado_reporte(hoja, nombre_empresa, titulo, subtitulos,
  ruta_logo, primera_columna_texto) -> int` (devuelve la primera fila libre = 6).
  Todos los reportes lo usan y reciben el logo por `opciones["ruta_logo"]` y el
  nombre por `opciones["nombre_empresa"]` (si falta, la BD).
- Memoria por empresa (`config/perfiles.py`): campo `ruta_logo`.
- `config/logos.py` (nuevo): `guardar_logo_de_empresa(servidor, bd, ruta_origen) ->
  ruta_guardada` COPIA el archivo a `logos/` junto a `profiles.json` (carpeta
  `logos/` en `.gitignore`) con nombre saneado (`servidor_bd.ext`), para que siga
  funcionando aunque el original se mueva; valida extensión (png, jpg, jpeg),
  tamaño ≤ 5 MB y que Pillow lo abra. `quitar_logo_de_empresa(...)`,
  `ruta_logo_de_empresa(...) -> str|None` (None si el archivo ya no existe).
- GUI: en el paso "Empresa" (o junto al nombre del archivo) botón **"Logo…"**
  (selector de archivo png/jpg), miniatura/nombre del logo actual, botón
  "Quitar". Al exportar, `opciones["ruta_logo"]` se llena desde la memoria de la
  empresa. Pillow ya está instalado; agregar `Pillow>=10.0` a `requirements.txt`.
- Los 4 reportes existentes dejan de escribir su propio bloque de título y llaman
  al helper (la lista de raya ya reserva filas 1-4; el switch de NSS de la fila 2
  debe seguir funcionando a la derecha de la tabla).

## 3. Lista de raya: un periodo, un rango o el mes completo
- Periodicidad: **ya la distingue** — el tipo de periodo (semanal, quincenal,
  decenal, mensual…) sale del catálogo de ContpaqI, y los periodos listados son
  solo los de ese tipo. Documentarlo en la GUI (etiqueta "Tipo de periodo").
- Nuevo selector "Cobertura": **Un periodo** (hoy) · **Rango de periodos** (Desde /
  Hasta, ambos del mismo tipo y ejercicio) · **Mes completo** (ejercicio + mes;
  incluye los periodos cuya fecha fin cae en el mes — mismo criterio por defecto
  del ISN; selector del criterio igual que en el ISN).
- Con más de un periodo, opción "Salida": **Concentrado** (una fila por trabajador
  con los importes SUMADOS de todos los periodos; días pagados sumados; es lo que se
  usa para el ISN y la nómina mensual) o **Un bloque por periodo** (una hoja por
  periodo + hoja "Concentrado"). Default: Concentrado. Un trabajador que solo
  aparece en algunos periodos entra con lo que cobró.
- Encabezado: "Lista de raya del 28/Nov/2026 al 31/Dic/2026 · Periodos 48–52".
- `consultar_movimientos` ya acepta una lista de `ids_periodo`.
- Nombre de archivo sugerido: `Lista de raya Semanal 44-48-2026.xlsx` (rango) /
  `Lista de raya Semanal Noviembre 2026.xlsx` (mes).
- Opciones nuevas del generador: `cobertura` (`"periodo"|"rango"|"mes"`),
  `id_periodo` (ya), `id_periodo_hasta`, `ejercicio`, `mes`, `criterio_mes`,
  `salida` (`"concentrado"|"por_periodo"`).

## 4. Reportes nuevos (todos con tarjeta + filtros en la GUI y logo)
Ids nuevos en `reportes/registro.py` y generador `generar_<id>` con la misma firma.

1. **`dispersion_bancaria`** — layout para pagar por transferencia. Reutiliza el
   cálculo de neto de la lista de raya (extraerlo a `reportes/datasets/neto_empleados.py`
   si hace falta, sin duplicar lógica). Columnas: Código, Nombre, RFC, Banco,
   Cuenta, CLABE, Neto a pagar, Concepto de pago (texto fijo editable en GUI,
   default "NOMINA <periodo>"). Hoja principal con trabajadores **con CLABE válida**
   (18 dígitos + dígito verificador: pesos 3,7,1 repetidos, módulo 10) y total a
   dispersar; hoja **"Sin datos bancarios"** con quien no tiene CLABE/cuenta o
   la tiene inválida (se pagan en efectivo o hay que corregirlos); hoja
   "Efectivo" opcional con el reparto de denominaciones del total en efectivo
   (500, 200, 100, 50, 20, 10, 5, 2, 1, 0.5; algoritmo voraz) — ContpaqI ya lo
   hace en su lista. Además un archivo **`.csv` de dispersión genérico** (mismo
   nombre, extensión .csv, UTF-8 con BOM) para subir a banca electrónica. Layouts
   fijos por banco (TXT de ancho fijo) quedan como **costura**: función
   `construir_layout_banco(banco, filas)` con un registro de bancos vacío salvo
   "generico"; Svei pasará el formato de su banco después. Filtros: periodo o
   rango/mes (misma cobertura que la lista de raya), departamentos, concepto de
   pago, "Incluir solo neto > 0".
   Columnas candidatas: banco `bancopagoelectronico`,`idbanco`; cuenta
   `cuentapagoelectronico`,`numerocuenta`; clabe `clabeinterbancaria`,`clabe`.
   Si el banco es un id numérico y existe tabla de bancos (`nom10036`,`NomBanco`,
   `nombanco`) → resolver el nombre; si no, mostrar el id.
2. **`comparativo_periodos`** — periodo A vs periodo B (mismo tipo): por trabajador
   y por concepto: importe A, importe B, diferencia, % variación; resalta (rojo
   claro) variaciones > umbral editable (default 20 %), trabajadores que solo
   están en uno de los dos ("Alta"/"Baja" entre periodos) y conceptos nuevos.
   Hoja resumen por concepto. Filtros: tipo, ejercicio, periodo A, periodo B,
   umbral %.
3. **`acumulado_conceptos`** — por concepto (filas) o por trabajador (columnas de
   concepto): totales del rango/mes/ejercicio acumulado ("del 1-Ene al periodo X"),
   con subtotal por departamento. Es el "acumulado mensual" y "acumulado anual".
   Filtros: cobertura (rango / mes / ejercicio a la fecha), "Ver por" (concepto |
   trabajador).
4. **`altas_bajas`** — empleados con alta o baja dentro de un rango de fechas:
   Código, Nombre, NSS, RFC, Departamento, Fecha de alta, Fecha de baja, Salario
   diario, SDI, Tipo de movimiento (Alta/Baja/Reingreso), Antigüedad (años y
   días). Candidatos: `fechaalta`,`fechaingreso`; `fechabaja`; si no hay
   `fechabaja` se usa el estado. Filtros: fecha desde / hasta (por defecto el mes
   anterior), "Altas", "Bajas" o "Ambas".
5. **`obligaciones_patronales`** — cuotas patronales y retenciones por periodo,
   mes o rango: por trabajador y por concepto de tipo `O` (IMSS empresa,
   Infonavit, SAR, ISN, riesgo de trabajo, guardería) + cuotas obreras (concepto
   IMSS en deducciones) → total a pagar por rubro: IMSS (patrón + obrero),
   RCV/Infonavit, ISN. Subtotales por rubro y total. Pensado para cruzar con SUA
   y para provisionar. Filtros: cobertura (igual que lista de raya), departamentos.
   (Los "Rubros IMSS" desglosados de ContpaqI viven en tablas que no conocemos:
   no se prometen; solo conceptos.)
6. **`provision_aguinaldo_vacaciones`** — estimación al corte (fecha editable,
   default hoy): por trabajador activo: fecha de ingreso, antigüedad, salario
   diario, **aguinaldo proporcional** (días de aguinaldo editables, default 15 ×
   días trabajados del año / 365 × salario diario), **vacaciones** (tabla LFT
   2023: año 1 = 12, 2 = 14, 3 = 16, 4 = 18, 5 = 20, 6–10 = 22, +2 cada 5 años;
   proporcional del año en curso y saldo editable no — solo devengado), **prima
   vacacional** (25 % editable), total provisión y total general. Los parámetros
   (días de aguinaldo, % prima, fecha de corte) en celdas de entrada amarillas
   con fórmulas, para que el usuario los cambie en Excel. Es **estimación**:
   leyenda visible "No sustituye el cálculo de ContpaqI". Filtros: fecha de
   corte, días de aguinaldo, % prima vacacional, departamentos.

## 5. GUI — requisitos
- Las tarjetas se siguen generando recorriendo `CATALOGO_REPORTES` (sin `if` por
  reporte para crearlas). Cada reporte nuevo declara `filtros_usados` con las
  claves de panel que la GUI ya sabe pintar (`periodo`, `cobertura`, `isn`,
  `fechas`, `provision`, `dispersion`, `comparativo`, `acumulado`, `departamentos`…)
  — agregar paneles reutilizables (el de "cobertura" lo comparten lista de raya,
  dispersión, obligaciones y acumulado).
- Panel "cobertura" reutilizable: Un periodo / Rango / Mes completo / Ejercicio a
  la fecha (según declare el reporte), con Tipo de periodo, Ejercicio, Desde,
  Hasta, Mes y criterio del mes.
- Nombres de archivo sugeridos para cada reporte nuevo (mismo mecanismo de
  patrones que ya existe) y validaciones con mensaje claro.
- Memoria por empresa: último tipo de periodo, cobertura, concepto de pago,
  umbral, días de aguinaldo, tasa ISN, logo.
- Log: resumen y advertencias de cada generador (ya existe).

## 6. Pruebas
Cada generador nuevo con su constructor sin BD + prueba con datos inventados
(`tests/fabrica_datos_raya.py` se puede extender, nunca copiar datos de
`resources/`). Mínimo: CLABE (válida/ inválida), reparto de efectivo, cobertura
de mes/rango, concentrado = suma de periodos, comparativo con alta/baja entre
periodos, ISN con conceptos 2 % + 1 % (suma 3 %) y con uno solo de 2 %
(advertencia), proporcionalidad de aguinaldo/vacaciones, logo presente/ausente/
corrupto sin romper el reporte. `python -m pytest -q` debe seguir verde.
