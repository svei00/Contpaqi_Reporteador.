# Excel SolutionsV — Reporteador ContpaqI

> Genera reportes de Excel listos para usar directamente desde la base SQL de
> ContpaqI Nóminas y Contabilidad (solo lectura), sin abrir el reporteador de ContpaqI.

La arquitectura y el roadmap están en [HANDOFF.md](HANDOFF.md); la
especificación de la iteración actual en
[docs/espec-iteracion-lista-raya.md](docs/espec-iteracion-lista-raya.md).

---

## Reportes disponibles

| Reporte | Qué entrega |
|---|---|
| **Trabajadores (activos / todos)** | Directorio: Código, Nombre, NSS, RFC, CURP, Salario diario, SDI, Departamento. Autofiltro, bandeado y conteo de visibles. |
| **Lista de raya** | Formato horizontal: una fila por trabajador con una columna por concepto (sueldo, séptimo día, ISR, IMSS, INFONAVIT…), totales de percepciones y deducciones, neto a pagar y obligaciones patronales. Subtotales por departamento o tipo de contrato, total general, número de trabajadores y hoja "Resumen" para cuadrar contra ContpaqI. |
| **ISN mensual** | Impuesto Sobre Nómina de lo **pagado en el mes** según la fecha de pago de los recibos timbrados y vigentes, incluidas las bajas: base, ISN según ContpaqI contra ISN calculado con tu tasa, detalle por trabajador con sus fechas de pago y entidad (en rojo quien no es de Jalisco) y aviso de la nómina sin timbrar. Compara además tres criterios por periodo (fecha fin, mes de ContpaqI y proporcional). |
| **Validación de datos** | Empleados activos con RFC, CURP o NSS faltante o mal formado (incluye el dígito verificador del NSS) o con entidad federativa distinta de `JAL`, para revisar antes de timbrar. |
| **Dispersión bancaria** | Layout para pagar por transferencia: neto por trabajador con CLABE válida (dígito verificador), hoja "Sin datos bancarios", hoja opcional de efectivo con reparto de billetes/monedas y un **.csv** genérico (UTF-8) para banca electrónica. Concepto de pago editable (por omisión `NOMINA <periodo>`). Los layouts por banco son una costura: se agregan cuando se tenga el formato oficial. |
| **Comparativo de periodos** | Periodo A contra B por trabajador y por concepto: diferencia y % de variación, resalta lo que supera el umbral (20 % editable), altas/bajas entre periodos y conceptos nuevos. |
| **Acumulado de conceptos** | Totales por concepto (con subtotal por departamento) o por trabajador, de un rango, el mes completo o el ejercicio a la fecha. |
| **Altas y bajas de personal** | Altas, reingresos y bajas en un rango de fechas (por omisión el mes anterior), con salario, SDI y antigüedad. |
| **Obligaciones patronales** | Cuotas patronales y obreras por rubro (IMSS, RCV/Infonavit, ISN) de un periodo, rango o mes, para cruzar con el SUA y provisionar. La cesantía y vejez va con el RCV (bimestral), no con el IMSS del mes. |
| **Provisión de aguinaldo y vacaciones** | Estimación al corte (aguinaldo proporcional, vacaciones LFT 2023, prima vacacional) con parámetros editables en celdas amarillas. No sustituye el cálculo de ContpaqI. |

### Contabilidad

| Reporte | Qué entrega |
|---|---|
| **Balanza de comprobación** | Igual a la de ContpaqI (movimientos o saldo no cero, todos los niveles, cuentas de orden): hoja 1 con su mismo acomodo y hoja 2 con logo. Puede compararla al centavo contra el Excel que exportaste de ContpaqI. |
| **Auxiliar y conciliación** | Cada movimiento de un rango de cuentas y fechas, con saldo corriente y UUID; solo pólizas afectadas (las sin afectar se recuerdan). Por cada banco agrega una hoja de conciliación: se captura el saldo del estado de cuenta, se marca lo que ya aparece y calcula la diferencia. Con varias cuentas, la primera hoja las ofrece en una lista desplegable: al elegir una cuenta de mayor entran todas sus subcuentas. |
| **Pólizas del periodo** | Una hoja con las pólizas del mes y otra con sus movimientos y UUID. Marca en rojo las que no cuadran, repiten folio (mismo tipo y mes), no tienen movimientos o traen un total distinto; en amarillo las sin afectar y las que no tienen UUID. Filtrando «Afectada = Sí», el total coincide con los cargos de la balanza. Sirve para revisar cada TXT importado. |
| **Catálogo de cuentas** | Todas las cuentas en Excel (nivel, naturaleza, afectable, agrupador SAT, rubro NIF) y, en la misma carpeta, el `cuentas.txt` de ancho fijo que lee el importador de XML, igual al que exporta ContpaqI. Si ya había un `cuentas.txt` distinto, lo guarda como `cuentas (anterior).txt` y dice qué cuentas cambiaron. |
| **Para el papel de trabajo** | La balanza del mes (ocho columnas sin encabezados) y los movimientos de cada banco con fecha, concepto, tipo e importe, listos para copiar y pegar. La primera hoja dice en qué celda va cada cosa. El paquete de cierre también lo incluye. |
| **Paquete de cierre** | De una vez, en la carpeta del mes dentro de la del cliente (`11. Noviembre`): balanza del mes anterior, auxiliar de 205-01 de enero a fin de mes, ISN, y lista de raya y obligaciones patronales del mes (una por tipo de periodo), más un índice con enlaces y lo que hay que revisar. Si ya está el Excel de la balanza exportado de ContpaqI, no lo toca: genera la propia aparte y las compara. |

El archivo se llama como el de ContpaqI (`Balanza de Comprobacion MM-AAAA.xlsx`); si ya existe uno que no generó este programa, pregunta antes de reemplazarlo. El auxiliar pregunta antes de pisar una conciliación ya capturada. En las cuentas en moneda extranjera la conciliación se hace en esa moneda.

El paquete de cierre se puede volver a correr: **reemplaza** el ISN, la lista de raya, las obligaciones y el índice, así que lo que se haya capturado a mano en ellos se pierde. Una pieza que falle (por ejemplo, abierta en Excel) no detiene a las demás: queda anotada en el índice.

**Logo de la empresa:** en el paso 2 el botón **Logo...** guarda una copia del PNG/JPG
para esa empresa (carpeta `datos/logos/`, no se versiona). Sale arriba a la
izquierda de **todos** los reportes; el título se corre a la derecha para no quedar encima.
Sin logo (o con uno dañado) el reporte sale igual.

**Cobertura de periodos:** la lista de raya, la dispersión, las obligaciones y el acumulado
trabajan sobre **un periodo, un rango de periodos o el mes completo** (el acumulado además
"ejercicio a la fecha"). El tipo de periodo (semanal, quincenal...) sale del catálogo de ContpaqI.
Con varios periodos la lista de raya puede dar un concentrado o una hoja por periodo.

**Neto en verde y solo-neto:** en la lista de raya el *Neto a pagar* va en verde (respetando el bandeado). Los botones **1 / 2** de Excel, arriba a la izquierda, ocultan el detalle y dejan solo Código, Nombre y Neto para enseñárselo al representante legal.

**NSS con o sin guiones:** en Trabajadores y Lista de raya hay una celda
"NSS con guiones" con una lista desplegable Sí/No; al cambiarla, toda la
columna NSS cambia de formato (`48-16-00-7288-9` ↔ `48160072889`).

---

## Requisitos

1. **Python 3.11 o superior** (con la casilla *"Add Python to PATH"*).
2. **Un driver ODBC de SQL Server** (ODBC Driver 17/18 o SQL Server Native Client 11).
   Verificar en PowerShell:
   ```powershell
   Get-OdbcDriver -Name "*SQL Server*"
   ```
3. **Librerías:**
   ```powershell
   pip install -r requirements.txt
   ```
   `keyring` es la que guarda la contraseña en el Administrador de
   credenciales de Windows; sin ella la app funciona, pero pide la contraseña
   en cada sesión.

## Ejecución

Doble clic en `run.bat` (antes de abrir revisa que estén instaladas las librerías; si falta
alguna lo dice y ofrece correr `pip install -r requirements.txt`), o:

```powershell
python app\main.py
```

## Uso

La ventana tiene dos pestañas, **Nómina** y **Contabilidad**. El servidor es común; cada pestaña
lista las bases de su sistema y recuerda su propia empresa. En Contabilidad no hay departamentos:
la balanza pide ejercicio, periodo y, si quieres, el Excel de ContpaqI para comparar; el auxiliar pide la cuenta de mayor y la cuenta (por omisión, todos los bancos) y fechas. Los dos desplegables salen del catálogo; para un rango de cuentas de varios grupos se usa la consola. El paquete de cierre pide el mes, la empresa de Nóminas que corresponde, la cuenta del auxiliar y la carpeta del cliente; recuerda los tres últimos.

1. **Servidor** — la app recuerda el último servidor, modo y usuario. Si la
   contraseña está guardada se conecta sola al abrir. "⚡ Auto-Buscar" prueba
   las contraseñas *default* de ContpaqI contra el servidor que elegiste.
2. **Empresa** — se muestran etiquetadas (`[Nóminas] Nombre (bd)`); la
   última empresa usada se selecciona sola.
3. **Departamentos** — opcional; sin selección = todos. Se recuerdan por empresa.
4. **Reporte** — elige una tarjeta (pasa el mouse para ver su descripción) y
   sus filtros: cobertura de periodos, concepto de pago y banco (dispersión), periodos A/B y
   umbral (comparativo), fechas (altas y bajas), fecha de corte, días de aguinaldo y % de prima
   (provisión), tasa del ISN... Se recuerdan por empresa. Los nombres de archivo se sugieren
   solos (`Dispersion Semanal 48-2026.xlsx`, `Comparativo periodos 47 vs 48 2026.xlsx`...).
5. **Exportar** — la carpeta de guardado se recuerda por empresa. Si el reporte crea archivos
   adicionales (el `.csv` de la dispersión) aparecen en el log y la app ofrece abrir la carpeta.

La memoria vive en `datos\profiles.json` (sin contraseñas; no se versiona). La
contraseña nunca se escribe en disco en texto plano.

## Sin ventana (para otros programas)

Usa el servidor, usuario y contraseña guardados por la ventana:

```powershell
python app\consola.py balanza --ejercicio 2026 --periodo 10 --salida "D:\carpeta"
```

```powershell
python app\consola.py auxiliar --del 01/10/2026 --al 31/10/2026 --salida "D:\carpeta"
```

```powershell
python app\consola.py polizas --ejercicio 2026 --periodo 11 --salida "D:\carpeta"
```

```powershell
python app\consola.py catalogo --salida "D:\carpeta"
```

El auxiliar admite además `--cuenta-inicial`, `--cuenta-final` (sin ellas salen los bancos) y `--sin-conciliacion`.

Opciones: `--empresa <base>` (por omisión la última de Contabilidad), `--comparar <excel de ContpaqI>`
y `--reemplazar`. Códigos de salida: 0 bien, 1 error, 2 argumentos mal escritos, 3 generada pero con
avisos (no coincide, no cuadra o hay algo que revisar).

```powershell
python app\consola.py cierre --periodo 11
```

El cierre toma de lo que se usó en la ventana la carpeta del cliente (`--salida`), la empresa de Nóminas (`--nomina`) y la cuenta (`--cuenta`); el ejercicio es el del último mes con ese número que ya empezó.

## Si un reporte dice que falta una tabla o columna

ContpaqI cambia nombres entre versiones. Corre el diagnóstico (no exporta
datos de empleados) y comparte el `.txt`:

```powershell
python app\herramientas\diagnostico_esquema.py --servidor "SERVER\COMPAC" --usuario sa --bd NOMBRE_BD --salida esquema.txt
```

## Pruebas

```powershell
pip install -r requirements-dev.txt
```

```powershell
python -m pytest -q
```

## Estructura

```
Reporteador.vbs, run.bat   # abrir la aplicación
app/
  main.py                  # punto de entrada
  consola.py               # reportes sin ventana
  ui/                      # ventana (Tkinter): un módulo por paso y por panel de filtros
  acceso_datos/            # conexión ODBC, introspección de bases y empresas
  mapeo_esquema/           # nombre lógico → tabla/columna real de ContpaqI
  reportes/                # catálogo, datasets y reportes predefinidos
  exportacion/             # estilos de Excel, tint, NSS, fechas en español
  config/                  # memoria (profiles.json) y credenciales (keyring)
  herramientas/            # diagnóstico de esquema
datos/                     # local, fuera de git: profiles.json, logos, error_log.txt
tests/                     # pruebas sin base de datos real
docs/                      # especificaciones
```

---

*Excel SolutionsV © 2026*
