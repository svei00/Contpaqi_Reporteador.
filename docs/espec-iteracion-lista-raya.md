# Especificación — Iteración "Lista de raya + login + reportes rápidos"

> Autor: Opus (arquitecto). Implementa: Sonnet. Fecha: 2026-12-03.
> Rama: `claude/lista-raya-reportes-a67d80`.
> Esta iteración se adelanta al roadmap del `HANDOFF.md` a petición de Svei
> ("independientemente del handoff y la fase"). Toma piezas de la Fase 1
> (memoria de acceso + keyring) y de la Fase 2/3 (módulos fuera del monolito,
> primeros datasets de movimientos), sin la migración a PySide6.
>
> **Reglas de estilo obligatorias:** `HANDOFF.md` Sección 11 completa
> (funciones chicas, nombres en español descriptivos, comentarios "profesor de
> salón", los comentarios existentes NO se borran: viajan con la función).

---

## 0. Decisión nueva D7 — paquetes Python en snake_case (corrige la Sección 5)

La Sección 5 del handoff propone carpetas `acceso-datos/`, `mapeo-esquema/`…
Python **no puede importar** un paquete con guion (`import acceso-datos` es
error de sintaxis). Por eso, **solo las carpetas que son paquetes Python** van
en snake_case: `acceso_datos/`, `mapeo_esquema/`, `reportes/`, `exportacion/`,
`config/`, `herramientas/`. Las carpetas que no son código (p. ej. `docs/`,
`resources/`) siguen en kebab-case. Cada paquete lleva `__init__.py`.

## 1. Estructura de archivos de esta iteración

```
acceso_datos/
  __init__.py
  conexion.py            # DatosConexion, drivers ODBC, cadena, abrir_conexion, probar_conexion, detectar servidores
  introspeccion.py       # listar_bases_de_datos (con tipo de sistema y nombre de empresa), tablas/columnas
mapeo_esquema/
  __init__.py
  mapeo_columnas.py      # EsquemaNominas: resuelve nombre lógico → tabla/columna física (formaliza get_real_col)
reportes/
  __init__.py
  registro.py            # catálogo simple: id, nombre visible, función generadora, filtros que usa
  catalogos_nomina.py    # departamentos, tipos de periodo, ejercicios, periodos, meses
  datasets/
    __init__.py
    empleados.py         # consulta de empleados (lo que hoy hace export_data) + NSS
    movimientos.py       # movimientos del periodo (históricos + actuales) unidos con empleado/concepto
  predefinidos/
    __init__.py
    trabajadores.py      # reporte actual "Trabajadores Activos/Todos" + NSS + RFC + switch de guiones
    lista_de_raya.py     # NUEVO — horizontal, agrupado, bandeado
    isn_mensual.py       # NUEVO — Impuesto Sobre Nómina del mes completo
    validacion_datos.py  # NUEVO — empleados con RFC/CURP/NSS faltante o mal formado
exportacion/
  __init__.py
  estilos_excel.py       # paleta actual (azul 3182DF, banda EEF4FB), bordes, fuentes, helpers de formato
  formato_nss.py         # NSS con/sin guiones (fórmula de Excel + lista desplegable)
  tint.py                # función tint de la Sección 7 del handoff (ya, porque es trivial y la usa el bandeado)
config/
  __init__.py
  perfiles.py            # profiles.json: último acceso y memoria por empresa (SIN secretos)
  credenciales.py        # keyring (Windows Credential Manager) + fallback "solo memoria"
herramientas/
  __init__.py
  diagnostico_esquema.py # script CLI: vuelca tablas/columnas de nom* a un .txt (sin datos personales)
contpaqi_exporter.py     # GUI Tkinter: queda SOLO como UI, llama a los módulos de arriba
```

Contrato de los generadores de reporte (`reportes/predefinidos/*.py`):

```python
def generar_<reporte>(datos_conexion: DatosConexion, base_de_datos: str,
                      ruta_salida: str, opciones: dict) -> ResultadoReporte
```
`ResultadoReporte` (dataclass en `reportes/registro.py`): `filas_exportadas: int`,
`trabajadores: int`, `resumen: list[str]` (líneas que la GUI escribe en el log,
p. ej. "Neto general: $12,605.40"), `advertencias: list[str]`.
Ninguna función de `reportes/`, `acceso_datos/` o `exportacion/` importa tkinter.

**Seguridad SQL (handoff 5, regla de oro):** valores (idperiodo, ejercicio,
iddepartamento, fechas) SIEMPRE como parámetros `?` de pyodbc. Nombres de
tabla/columna solo los que devuelve la introspección (whitelist). Prohibido el
`",".join(map(str, ids))` dentro del SQL: construir `IN (?,?,?)` con parámetros.

---

## 2. Esquema de ContpaqI Nóminas — resolución por candidatos

No tenemos acceso a una BD real en esta sesión (el servidor `SERVER\COMPAC` pide
autenticación SQL). Por eso **todo nombre físico se resuelve por introspección
con listas de candidatos** (el patrón `get_real_col` que ya funciona) y, si falta
algo indispensable, se lanza `EsquemaIncompletoError` con un mensaje en español
que diga qué tabla/columna lógica no se encontró y sugiera correr
`python -m herramientas.diagnostico_esquema`.

Comparación de nombres: sin distinguir mayúsculas/minúsculas.

| Lógico | Tabla candidata | Columnas lógicas → candidatas |
|---|---|---|
| empleados | `nom10001`, `NomEmpleado` | id: `idempleado`,`cidempleado` · codigo: `codigoempleado`,`ccodigoempleado` · nombre_largo: `nombrelargo` · nombre: `nombre`,`cnombre` · paterno: `apellidopaterno`,`capellidopaterno` · materno: `apellidomaterno`,`capellidomaterno` · nss: `numerosegurosocial`,`cnumerosegurosocial`,`nss` · rfc/homoclave/fecha_rfc/fecha_nacimiento/curp/curpi/curpf: **los mismos candidatos que hoy usa `export_data`** · sueldo_diario: `sueldodiario`,`csueldodiario` · sdi: `sueldointegrado`,`salariodiariointegrado`,`sbcpartefija`,`sbc`,`csalariodiariointegrado` · estado: `estadoempleado`,`cestatus` · id_departamento: `iddepartamento`,`ciddepartamento` · id_tipo_periodo: `idtipoperiodo` · tipo_contrato: `tipocontrato` · fecha_alta: `fechaalta` · banco/cuenta/clabe (opcionales, para el futuro): `bancopagoelectronico`,`cuentapagoelectronico`,`clabeinterbancaria` |
| departamentos | `nom10003`, `NomDepartamento` | id: `iddepartamento`,`ciddepartamento` · descripcion: `descripcion`,`cnombredepartamento` |
| periodos | `nom10002`, `NomPeriodo` | id: `idperiodo` · id_tipo_periodo: `idtipoperiodo` · numero: `numeroperiodo` · ejercicio: `ejercicio` · mes: `mes` · fecha_inicio: `fechainicio` · fecha_fin: `fechafin` · dias_pago: `diasdepago` · afectado: `afectado` · inicio_mes: `iniciomes` · fin_mes: `finmes` |
| tipos_periodo | `nom10023`, `NomTipoPeriodo` | id: `idtipoperiodo` · nombre: `nombretipoperiodo`,`nombre` · dias: `diasdelperiodo` |
| conceptos | `nom10004`, `NomConcepto` | id: `idconcepto` · numero: `numeroconcepto` · tipo: `tipoconcepto` (valores `P` percepción, `D` deducción, `O` obligación patronal) · descripcion: `descripcion` |
| movimientos_historicos | `nom10007`, `NomMovtoPDOHist`, `NomMovimientosHistorico` | id_periodo: `idperiodo` · id_empleado: `idempleado` · id_concepto: `idconcepto` · valor: `valor` · importe: `importetotal` |
| movimientos_actuales | `nom10008`, `NomMovtoPDO`, `NomMovimientos` | mismas columnas que históricos |

Notas de dominio:
- ContpaqI guarda los movimientos de periodos **ya afectados** en la tabla
  histórica y los del **periodo abierto** en la actual. El dataset de
  movimientos hace `UNION ALL` de ambas filtrando por `idperiodo` (si una de las
  dos tablas no existe, se usa solo la otra). Un mismo periodo no debería estar
  en ambas; si lo estuviera, se toma la actual y se avisa en `advertencias`.
- Si `nombrelargo` existe se usa; si no, se arma nombre + paterno + materno.
- Empleados con `estado` → filtro de activos se conserva tal cual hoy, pero en
  la lista de raya NO se filtra por estado: entra quien tenga movimientos en el
  periodo (un empleado dado de baja dentro del periodo sí cobró).

## 3. Reporte NUEVO — Lista de raya horizontal (`lista_de_raya.py`)

### 3.1 Filtros (los elige el usuario en la GUI)
- **Tipo de periodo** (Semanal, Quincenal, …) — de `tipos_periodo`.
- **Ejercicio** (año) — distintos `ejercicio` de `periodos` del tipo elegido, desc.
- **Periodo** — lista "48 · 28/11/2026 – 04/12/2026" del tipo+ejercicio; por
  defecto se preselecciona el último periodo cuya `fecha_inicio <= hoy`.
- **Departamentos** (multi, opcional) — los del paso 3 actual.
- **Agrupar por:** `Departamento` (default) · `Tipo de contrato` (solo si la
  columna existe; mostrar el valor crudo) · `Sin agrupar`.
- **Incluir obligaciones patronales** (checkbox, default sí).

### 3.2 Hoja "Lista de raya" — layout
- Filas 1–4: encabezado del reporte (texto, sin tabla): nombre de la empresa
  (ver 6.2; si no se encuentra, el nombre de la BD), "Lista de raya del
  28/Nov/2026 al 04/Dic/2026", "Periodo Semanal No. 48 · Ejercicio 2026",
  "Generado: <fecha hora>". En la fila 2, a la derecha de la tabla, el switch
  de NSS (ver 5).
- Fila 6: encabezados de columnas. Fila 7 en adelante: datos.
- **Columnas, en este orden:**
  1. Código · 2. Nombre · 3. NSS (fórmula, ver 5) · 4. RFC · 5. Departamento
     (se omite si se agrupa por departamento) · 6. Salario diario · 7. SDI ·
     8. Días pagados (= `valor` del concepto de sueldo si existe; si no, en blanco).
  2. **Una columna por cada concepto de percepción** con importe ≠ 0 en el
     periodo, ordenadas por `numero` de concepto (ahí cae "Séptimo día").
     → **Total percepciones**.
  3. **Una columna por cada concepto de deducción** con importe ≠ 0, por número
     (ahí caen ISR, IMSS, crédito INFONAVIT, ajuste al neto…). → **Total
     deducciones**.
  4. **Neto a pagar** (resaltado: negrita, relleno tint 0.70 del azul).
  5. Si se incluyen obligaciones: una columna por obligación (IMSS empresa,
     Infonavit empresa, SAR, ISN, Riesgo de trabajo, Guardería…) → **Total
     obligaciones** → **Costo total** (= total percepciones + total obligaciones).
  Encabezado de cada columna de concepto: `"<numero> <descripcion>"` en texto
  envuelto (wrap), alto de fila del encabezado ~45.
- **Conceptos informativos (no suman):** validado contra la lista de raya de
  ContpaqI que dio Svei: los conceptos de deducción *"Subs al Empleo
  acreditado"* (importe negativo) e *"I.S.R. antes de Subs al Empleo"* aparecen
  en el recibo pero **NO** entran en "Total deducciones". Implementación: una
  constante `PATRONES_CONCEPTOS_INFORMATIVOS` (regex, sin acentos, insensible a
  mayúsculas: `r"antes de subs"`, `r"subs.* al empleo acreditado"`,
  `r"subsidio.*causado"`) — esas columnas se muestran **después** de Total
  deducciones, con encabezado gris y la leyenda "(informativo)", y no suman.
  Comentar el porqué en el código.
- Fórmulas, no valores pegados, en todas las columnas de total y neto
  (`=SUM(...)`, `=Total P - Total D`), para que si el usuario corrige una celda
  el reporte recalcule.
- **Bandeado:** igual que "Trabajadores Activos": filas alternas `EEF4FB` /
  blanco, borde fino `BDD0E8`, fuente Calibri 10; encabezado azul `3182DF`
  con texto blanco negrita. La banda se reinicia en cada grupo.
- **Agrupación:** antes de cada grupo una fila-título del grupo (negrita, relleno
  tint 0.80 del azul) con "Departamento: Administrativo". Al final de cada
  grupo una fila **"Subtotal Administrativo — 3 trabajadores"** con
  `=SUBTOTAL(9, rango_del_grupo)` en cada columna numérica (relleno `D6E4F5`).
- **Totales generales** al final: fila **"TOTAL GENERAL — N trabajadores"** con
  `=SUBTOTAL(9, rango_completo)` (SUBTOTAL ignora los subtotales anidados, por
  eso no se duplica). Debajo, un bloque:
  - "Trabajadores procesados:" N (y `=SUBTOTAL(103, columna Código)` para que se
    actualice al filtrar).
  - "Neto a pagar total:" referencia a la celda del neto del total general.
- Formatos: importes `#,##0.00`; negativos en rojo `#,##0.00;[Red]-#,##0.00`.
- Autofiltro sobre encabezado+datos (sin incluir filas de total), congelar
  paneles a la derecha de "Nombre" y debajo del encabezado.
- Impresión: horizontal, ajustar a 1 página de ancho, repetir fila 6 como título,
  márgenes estrechos, pie "Página &P de &N".

### 3.3 Hoja "Resumen"
Réplica en vertical de la sección "Total General" de ContpaqI, para cuadrar:
- Tabla por concepto: Tipo (Percepción/Deducción/Obligación/Informativo),
  Número, Descripción, Importe total, Nº de trabajadores con el concepto.
- Tabla por grupo: Grupo, Trabajadores, Total percepciones, Total deducciones,
  Neto, Total obligaciones.
- Total general: trabajadores, percepciones, deducciones, neto, obligaciones.

### 3.4 Valores de referencia para validar (de la lista de raya de ContpaqI)
Periodo Semanal No. 48, del 28/Nov/2026 al 04/Dic/2026, empresa ECA:
- 7 trabajadores; Administrativo 3 (neto 8,195.00) y Temporales 4 (neto 4,410.40).
- Total percepciones 13,231.68 · Total deducciones 626.28 · **Neto 12,605.40**.
- Obligaciones: SAR 290.92 · Impuesto estatal 396.96 · Riesgo de trabajo 872.72
  · IMSS empresa 2,599.24 · Infonavit empresa 727.28 · Guardería 145.44 · Total
  5,032.56.
- El "Ajuste al neto" (deducción 99) existe y SÍ suma a deducciones.
Usar estas cifras en el *fake* de pruebas (sección 9).

## 4. Reporte NUEVO — ISN del mes completo (`isn_mensual.py`)

### 4.1 Por qué hay diferencias (28 vs 35 días) — documentar en el docstring
El ISN es mensual y grava las remuneraciones **pagadas** en el mes. Una nómina
semanal paga 4 o 5 veces por mes (28 o 35 días). ContpaqI asigna cada periodo a
un mes con su propio calendario (campo `mes` / banderas `iniciomes`,`finmes` del
periodo), que no siempre coincide con el mes en que realmente se pagó (periodos
que cruzan de un mes a otro). Además ContpaqI calcula su concepto de ISN por
empleado y por periodo, con redondeo en cada uno.

### 4.2 Filtros
- Ejercicio y Mes (1–12).
- Tipos de periodo a incluir (multi; default todos los que tengan periodos en ese
  mes — una empresa puede tener semanal + quincenal).
- **Criterio de asignación al mes** (radio):
  1. *Fecha fin del periodo dentro del mes* (default — aproxima "pagado en el mes").
  2. *Mes asignado por ContpaqI* (columna `mes` del periodo; si no existe, se
     deshabilita la opción).
  3. *Proporcional por días naturales* (prorratea cada periodo según cuántos de
     sus días caen en el mes; informativo).
- **Tasa ISN %**: campo editable. Valor inicial = tasa efectiva que ContpaqI
  usó en ese mes (= ISN de ContpaqI / base), redondeada a 2 decimales; si no
  hay concepto de ISN, 3.00. **No** hardcodear la tasa de Jalisco: la fija la
  Ley de Ingresos del Estado de cada año.

### 4.3 Concepto de ISN de ContpaqI
Se detecta entre las obligaciones (`tipo = 'O'`) por descripción (regex sin
acentos: `impuesto estatal|sobre nomina|\bisn\b|impuesto nomina`). Ojo: en la
empresa de Svei el concepto se llama "2% Impuesto estatal" pero calcula **3%**
de las percepciones (verificado: 8,821.12 × 3% = 264.64; 4,410.56 × 3% =
132.32). El reporte debe mostrar la tasa efectiva para que esto salte a la vista.

### 4.4 Salida (un libro, 3 hojas)
1. **"ISN mensual"** — una fila por periodo considerado: Tipo de periodo,
   Número, Fecha inicio, Fecha fin, Días del periodo, Días dentro del mes, Mes
   asignado por ContpaqI, ¿Incluido con el criterio elegido? (Sí/No), Base
   (total percepciones del periodo; en criterio 3, base × días dentro / días
   del periodo), ISN según ContpaqI (suma del concepto), ISN calculado
   (`=ROUND(base*tasa,2)` como fórmula referenciando la celda de la tasa),
   Diferencia. Se listan también los periodos que tocan el mes pero quedan
   fuera con el criterio elegido (en gris, "No"), para ver de dónde sale la
   diferencia 28/35.
   Bloque final: Días totales considerados (28 / 35 / otro), Base del mes, ISN
   ContpaqI, ISN calculado sobre la base mensual (redondeo una sola vez),
   Diferencia, y una línea de comparación con los otros dos criterios (base e
   ISN con criterio 1, 2 y 3) para explicar la discrepancia.
   La tasa vive en una celda de entrada (fondo amarillo claro) que alimenta las
   fórmulas.
2. **"Base por concepto"** — percepciones del mes por concepto (número,
   descripción, importe) con una columna "¿Grava ISN?" (Sí por default) que
   alimenta la base vía `SUMIF`, para que Svei excluya conceptos exentos sin
   tocar código.
3. **"Por empleado"** — Código, Nombre, Departamento, base del mes, ISN
   ContpaqI, ISN calculado.

## 5. NSS con/sin guiones (Trabajadores y Lista de raya) — `formato_nss.py`

Excel no permite insertar un checkbox de formulario con openpyxl. Solución que
funciona en cualquier versión de Excel:
- Una celda de control con **validación de datos tipo lista** `Sí,No` y
  etiqueta "NSS con guiones:" (default `Sí`), colocada a la derecha de la tabla
  (Trabajadores: columnas después de la última + 1, fila 1; Lista de raya: fila 2).
- El NSS crudo (11 dígitos, texto) va en una columna auxiliar **oculta** al final.
- La columna visible NSS es una fórmula:
  `=IF($X$1="Sí", MID(n,1,2)&"-"&MID(n,3,2)&"-"&MID(n,5,2)&"-"&MID(n,7,4)&"-"&MID(n,11,1), n)`
  (formato 2-2-2-4-1, igual que ContpaqI: `48-16-00-7288-9`). Si el NSS crudo no
  tiene 11 dígitos, mostrarlo tal cual (`IF(LEN(n)<>11, n, ...)`).
- Limpiar el NSS en Python antes de escribirlo: quitar todo lo que no sea dígito;
  escribir como texto (nunca número: se perderían ceros a la izquierda).
- **Fórmulas en inglés** (openpyxl escribe la fórmula en notación inglesa con
  coma; Excel en español la muestra traducida automáticamente). El texto del
  valor de la lista sí es "Sí"/"No".

## 6. Mejoras al reporte de Trabajadores (`trabajadores.py`)
Mover `export_data` a `reportes/predefinidos/trabajadores.py` +
`reportes/datasets/empleados.py` + `exportacion/estilos_excel.py` **sin cambiar
su resultado**, más:
- Columnas: Código, Nombre, **NSS** (con switch), RFC, CURP, Salario Diario, SDI,
  Departamento. (Nombre se mueve a la 2ª columna para que la identificación
  quede junto al nombre, como en la lista de raya).
- Se conservan autofiltro, bandeado, freeze, ancho automático y la fila
  "Total Empleados" con `SUBTOTAL(103, …)`.
- Corregir el `IN (ids)` a parámetros.

### 6.2 Nombre de la empresa
`introspeccion.obtener_nombre_empresa(conexion, base_de_datos)`: intentar, en
orden, (a) BD `nomGenerales`, tabla `NOM10000`, buscar una columna de nombre
(`nombreempresa`,`nombre`) en la fila cuya columna de ruta/BD (`rutaempresa`,
`basedatos`, `nombrebasedatos`) contenga el nombre de la BD; (b) si falla
cualquier cosa → el nombre de la BD. Nunca lanzar excepción.

## 7. Reporte NUEVO — Validación de datos antes de timbrar (`validacion_datos.py`)
Empleados activos con problemas, una fila por problema: Código, Nombre,
Departamento, Campo (RFC/CURP/NSS), Valor actual, Problema. Reglas:
- RFC persona física: regex `^[A-ZÑ&]{4}\d{6}[A-Z0-9]{3}$` tras quitar guiones/espacios; vacío → "Falta".
- CURP: `^[A-Z]{4}\d{6}[HM][A-Z]{5}[A-Z0-9]\d$`; vacío → "Falta".
- NSS: 11 dígitos; dígito verificador Luhn (algoritmo del IMSS: módulo 10 sobre
  los 10 primeros dígitos con pesos 1,2,1,2…); vacío → "Falta".
- RFC y CURP: los 6 dígitos de fecha deben coincidir entre sí → si no, "Fecha
  de RFC y CURP no coinciden".
Mismo estilo de tabla bandeada + conteo final "Empleados con observaciones: N".

## 8. Login y memoria del último acceso (`config/`, GUI)

### 8.1 `config/perfiles.py` (profiles.json, ya está en .gitignore)
Escritura **atómica** (escribir a `profiles.json.tmp` y `os.replace`).
Estructura:
```json
{
  "version": 1,
  "ultimo_acceso": {"servidor": "SERVER\\COMPAC", "modo_auth": "sql",
                    "usuario_sql": "sa", "driver_odbc": "SQL Server Native Client 11.0",
                    "base_de_datos": "ctECA", "reporte": "lista_de_raya"},
  "empresas": {
    "SERVER\\COMPAC|ctECA": {"ultima_carpeta_guardado": "D:\\Nominas\\ECA",
                              "ultimos_departamentos": [1,3],
                              "ultimo_tipo_periodo": 1, "tasa_isn": 3.0}
  }
}
```
Funciones: `cargar_perfiles()`, `guardar_ultimo_acceso(...)`,
`obtener_memoria_empresa(servidor, bd)`, `guardar_memoria_empresa(servidor, bd, **campos)`,
`carpeta_sugerida(servidor, bd)` (cascada del handoff 1.a: carpeta recordada si
`os.path.isdir`, si no Documentos, Escritorio, cwd — y devuelve también un
mensaje para el log si degradó). Un JSON corrupto no truena: se renombra a
`profiles.json.corrupto` y se empieza vacío (avisar en log).
**Aislamiento:** la memoria por empresa se indexa por `servidor|bd`; nunca se
mezcla.

### 8.2 `config/credenciales.py`
- `hay_almacen_seguro()`: True si `keyring.get_keyring()` no es un backend
  `fail`/`null`/plaintext. Si `keyring` no está instalado → False.
- `guardar_password(servidor, usuario, password)`,
  `leer_password(servidor, usuario) -> str|None`, `olvidar_password(...)`.
  Servicio: `"contpaqi_reporteador"`, username: `f"{servidor}|{usuario}"`.
- Sin almacén seguro: modo "solo memoria" (dict en proceso). **Jamás** escribir
  la contraseña a disco en claro.
- `CONTRASENAS_DEFAULT_CONTPAQI = ["Compac1", "COMPAC1", "compac", "Contpaqi1",
  "contpaqi", "CONTPAQI1", ""]` (el "" es "(en blanco)"). Se eliminan las
  genéricas (handoff 1.c).

### 8.3 GUI (`contpaqi_exporter.py`)
- Eliminar `load_config`, `save_config`, `load_known_passwords`,
  `save_known_password`, `CONFIG_FILE` y el uso de `config.json`. Al arrancar,
  si existe `config.json` con `known_passwords`, **no** leerlo (solo escribir en
  el log: "config.json ya no se usa; puedes borrarlo").
- Al arrancar: rellenar servidor, modo y usuario desde `ultimo_acceso`; si hay
  contraseña en keyring para servidor|usuario → indicador "🔒 contraseña
  guardada ✔", campo de password vacío, y **conectar automáticamente** en un
  hilo → si conecta, cargar empresas y seleccionar la última BD → cargar
  departamentos y restaurar los últimos seleccionados. Si falla, quedarse en
  paso 1 con el error en el log, sin modal.
- El escaneo de red al arrancar NO debe pisar el servidor recordado (solo llena
  la lista del combo).
- Password tecleado tiene prioridad sobre el de keyring. Al conectar con éxito
  con password tecleado → guardar en keyring (y log "Contraseña guardada en el
  Administrador de credenciales de Windows"). Botón "Olvidar contraseña".
- "⚡ Auto-Buscar" se conserva con la lista recortada, etiqueta/tooltip "Prueba
  las contraseñas default de ContpaqI en el servidor seleccionado"; al acertar
  guarda en keyring. El menú "Probar comunes" lista solo la lista recortada.
- Si no hay almacén seguro: banner/log "No hay almacén seguro de contraseñas:
  se pedirá la contraseña en cada sesión".
- Modo SDK: quitar el botón (feature muerta, hallazgo 1.7.a); conservar un
  comentario que explique por qué se quitó.
- **Empresas:** el combo muestra `"[Nóminas] Nombre empresa (bd)"`. Tipo por
  tablas presentes: `nom10001`/`NomEmpleado` → Nóminas; `Cuentas` + `Polizas`
  (o `SaldosCuentas`) → Contabilidad; `admDocumentos` → Comercial; resto →
  Otro. Checkbox "Mostrar también bases que no son de Nóminas" (default no).
  Las BD del sistema de ContpaqI (`nomGenerales`, `GeneralesSQL`,
  `CompacWAdmin`, `DB_Directory`…) se ocultan siempre. Detectar el tipo con UNA
  consulta por BD a `sys.tables` vía `[bd].sys.tables` — validar el nombre de la
  BD contra la lista de `sys.databases` antes de interpolarlo, y envolver en
  `QUOTENAME`/corchetes. Si una BD no se puede leer (permisos), tipo "Otro".
- Errores en hilos: `_load_databases`, `_load_departments`, carga de periodos y
  conexión automática deben capturar excepciones y reportarlas al log
  (hallazgo 1.7.b). Cambiar `except:` desnudos por `except Exception:`.
- **Selector de reporte** (nuevo paso antes de "¿Qué empleados exportar?"):
  tarjetas/radio con: *Trabajadores (activos/todos)*, *Lista de raya*, *ISN
  mensual*, *Validación de datos*. Según el reporte se muestran/ocultan los
  paneles: Trabajadores → toggle activos/todos (el actual); Lista de raya →
  panel de periodo (tipo, ejercicio, periodo) + agrupar por + obligaciones;
  ISN → ejercicio, mes, tipos de periodo, criterio, tasa; Validación → nada
  extra. Departamentos aplica a todos.
- Los combos de periodo se llenan en hilo al seleccionar la empresa.
- Nombre de archivo sugerido por reporte (en la carpeta sugerida de 8.1):
  `Trabajadores Activos al dd-mm-aaaa.xlsx` (como hoy), `Lista de raya Semanal
  48-2026 (28-11 al 04-12).xlsx`, `ISN Noviembre 2026.xlsx`, `Validacion de
  datos al dd-mm-aaaa.xlsx`. Respetar la regla actual: solo se sobrescribe el
  nombre si el usuario no lo personalizó.
- Tras exportar con éxito: guardar carpeta, departamentos, tipo de periodo,
  tasa ISN y reporte en `profiles.json`. Escribir en el log las líneas de
  `ResultadoReporte.resumen` y `advertencias`.

## 9. Pruebas (sin BD real)
`tests/` con `pytest` (agregar `pytest` a un `requirements-dev.txt`):
- `test_tint.py`: los ejemplos verificados de la Sección 7.3 del handoff.
- `test_formato_nss.py`, `test_validacion.py` (RFC/CURP/NSS, Luhn).
- `test_lista_de_raya.py`: construir el libro a partir de un DataFrame *fake*
  de movimientos que reproduce las cifras de 3.4 (separar la consulta SQL de la
  construcción del Excel para poder probar sin BD: `construir_libro_lista_de_raya(df_movimientos, conceptos, encabezado, opciones, ruta)`).
  Verificar: columnas esperadas, conceptos informativos fuera del total,
  número de filas, y — recalculando con LibreOffice si está disponible, si no
  calculando en Python las mismas sumas — Neto 12,605.40.
- `test_isn.py`: asignación de periodos a un mes con los 3 criterios (un mes
  con 4 y otro con 5 periodos semanales; un periodo que cruza de mes).
- `test_perfiles.py`: escritura atómica, JSON corrupto, carpeta inexistente →
  fallback.
Datos *fake* con nombres inventados (nunca copiar nombres/RFC reales de
`resources/`).

## 10. `herramientas/diagnostico_esquema.py`
CLI: `python -m herramientas.diagnostico_esquema --servidor SERVER\COMPAC
--usuario sa --bd ctECA [--salida esquema.txt]`; pide la contraseña con
`getpass` (o la toma de keyring si existe). Escribe: lista de todas las tablas
`nom*`/`Nom*` con su número de filas; columnas (nombre, tipo) de las tablas de
la sección 2; el catálogo de conceptos (número, tipo, descripción — no es PII);
los tipos de periodo; y los últimos 10 periodos (id, tipo, número, ejercicio,
mes, fechas, afectado). **Nunca** datos de empleados.
