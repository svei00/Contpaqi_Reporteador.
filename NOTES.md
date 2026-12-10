# NOTES — cómo hemos ido construyendo el Reporteador

Bitácora del proyecto: qué se hizo, en qué orden y por qué. Lo que falta está en
`HANDOFF.md`, sección **Pendientes vivos**. Aquí no van importes ni datos de personas.

**Al cerrar cada sesión de trabajo se agrega una entrada.**

## Cómo trabajamos

1. Se escribe qué se quiere (especificación en `docs/` o en `HANDOFF.md`).
2. Se descubre la base de datos con consultas `SELECT`. **Nunca se escribe en CONTPAQi** y no
   se inventan nombres de tablas, columnas ni layouts de banco de memoria.
3. Se programa en una rama, con pruebas que no necesitan base de datos.
4. Los números se comparan contra lo que exporta CONTPAQi.
5. Se une a `main` cuando Svei lo pide.

## Bitácora

### Marzo–abril 2026 — primera versión

- Un solo archivo, `contpaqi_exporter.py`: ventana en Tkinter y conexión a SQL Server con
  `pyodbc` para exportar los trabajadores a Excel (hecho con ayuda de Gemini).
- Arreglos de conexión (controlador ODBC, autenticación, nombres de tablas para hallar la
  empresa), RFC y CURP como texto, autofiltro y subtotales.

### Julio 2026 — auditoría y limpieza de seguridad

- Auditoría completa y roadmap por fases (`HANDOFF.md`).
- Fase 0.5: `config.json` (traía la contraseña en texto plano) y los Excel con datos
  personales salieron de git; se agregaron `.gitignore` y `requirements.txt`.
- La purga del historial se dejó a propósito para el final (Fase 7).

### 3 de diciembre — de un reporte a diez

- Lista de raya horizontal, ISN mensual, validación de datos, NSS con o sin guiones y
  memoria del último acceso; la contraseña pasó al Administrador de credenciales de Windows.
- ISN al 3 %, logo por empresa, cobertura por periodo, rango, mes o ejercicio, y seis reportes:
  dispersión bancaria, comparativo, acumulado, altas y bajas, obligaciones patronales y
  provisión de aguinaldo y vacaciones.
- Especificaciones: `docs/espec-iteracion-lista-raya.md` y
  `docs/espec-iteracion-2-reportes-y-logo.md`.
- Las carpetas que son paquetes de Python quedaron en `snake_case` (un guion no se puede
  importar).

### 6 de diciembre — acabado

- Neto a pagar en verde con bandas, columnas agrupadas en Excel y lanzador sin consola
  (`Reporteador.vbs`). Como no hay consola, los errores fatales se guardan en un archivo.

### 7 de diciembre — orden, pestañas y Contabilidad

- **Orden:** todo el código se mudó a `app/` y la ventana monolítica se dividió en `app/ui/`,
  un archivo por paso. Lo local de la máquina quedó en `datos/`, fuera de git.
- **Pestañas** Nómina y Contabilidad; cada una lista solo sus bases y recuerda su empresa.
- **Cambio de decisión:** sí habrá reportes de Contabilidad (antes quedaban para el futuro),
  con la condición de cuadrar al centavo contra CONTPAQi.
- **Esquema contable** descubierto y verificado: `docs/esquema-contabilidad.md`. La balanza
  reconstruida desde la base coincidió con las de septiembre y octubre de 2026, y la base del
  ISN por fecha de pago del CFDI coincidió con la cifra de referencia de noviembre.

- **Balanza de comprobación** en la pestaña Contabilidad y por consola (`app/consola.py`).
  La hoja 1 copia el acomodo de ContpaqI porque el importador de XML la lee; la hoja 2 lleva
  el formato de la casa. Verificada celda por celda contra septiembre y octubre de 2026.
  La razón social sale de `GeneralesSQL.ListaEmpresas`.
- Una revisión aparte (modelo Opus) encontró que las Sumas Iguales pueden cuadrar con un saldo
  mal arrastrado; ahora cada cuenta se revisa sola. También se prohibió guardar encima del Excel
  con el que se compara.
- Svei capturó pólizas sin afectar para probar: se confirmó que son `Clase` = 2 y que CONTPAQi no
  las suma. La balanza las recuerda como pendiente en lugar de decir que no cuadra.

- **Auxiliar y conciliación bancaria** (pedido por Svei para conciliar): una hoja con los movimientos y
  otra por banco donde se captura el saldo, se marca lo que ya salió en el estado de cuenta y las
  fórmulas calculan la diferencia. Los cuatro tipos de partida son los del papel de trabajo. La lectura
  de los PDF queda para el importador de XML.
- Se confirmó que `SaldosCuentas.Tipo` 4 a 6 son los saldos en moneda extranjera.
- Se anotó en el HANDOFF un orden de prioridades y cómo chocan los pedidos sobre la marcha con el
  roadmap original.

- Svei pidió elegir la cuenta con una lista desplegable: la hoja «Consulta por cuenta» la arma con las
  cuentas que trae el archivo, con fórmulas y sin macros. Probada cambiando de cuenta en Excel.

- Svei prefirió elegir la cuenta **en la app** para que el Excel no crezca: el rango «de/a» se cambió por
  dos desplegables (cuenta de mayor y cuenta) armados con el catálogo. La hoja de consulta del Excel se
  quedó para cuando se piden varias; con veinte cuentas de cien movimientos pesa unos cientos de KB.

- **ISN por fecha de pago del CFDI** (nuevo criterio por omisión): suma los recibos timbrados y
  vigentes pagados en el mes, de cualquier tipo de periodo y con bajas; la cifra de noviembre de 2026
  coincidió con la de referencia. Marca en rojo a quien no es de Jalisco (también en Validación de
  datos) y avisa si hay nómina calculada sin timbrar. El criterio elegido se recuerda por empresa.

- **Paquete de cierre** (botón y comando `cierre`): junta los reportes que ya existían en la carpeta del
  mes del cliente y deja un índice con enlaces y avisos. Probado con noviembre de 2026: la balanza de
  octubre coincidió al centavo con la exportada de ContpaqI y las percepciones de la lista de raya con la
  base del ISN.

- **Catálogo de cuentas** en Excel y como `cuentas.txt`: el de ECA salió idéntico byte por byte al
  exportado desde ContpaqI, y el importador de XML lee lo mismo de los dos.

- **Pólizas del periodo** para revisar cada importación: las de octubre de 2026 suman los mismos cargos
  que la balanza. El folio se numera por tipo de póliza y vuelve a empezar cada mes, así que «repetido»
  se mide dentro del mes.

- **Para el papel de trabajo** (7 de diciembre de 2026): el papel se genera con su propio `build.py`, así
  que no se escribe en él; se entrega un Excel para pegar. La balanza de octubre salió igual a la que
  estaba pegada a mano (79 cuentas). Los bancos solo traen pólizas afectadas.

## Tropiezos que conviene recordar

- Los globos de ayuda de las tarjetas de reportes se quedaban pegados: Tkinter no siempre avisa que el
  mouse salió. Ahora el globo se quita al hacer clic y un vigilante lo cierra si el puntero ya no está encima.
- Los reportes pueden pasar todas las pruebas y fallar al primer clic: en una empresa nueva la ventana
  elegía «Periodo Extraordinario» (vacío) y proponía el periodo en curso, todavía sin calcular. Solo se vio
  al generar los diez desde la ventana contra el servidor (8 de diciembre de 2026).
- **El IMSS se contaba dos veces** (corregido el 7 de diciembre de 2026). «I.M.S.S.» e «I.M.S.S. empresa»
  ya son la suma de otros conceptos que Nóminas marca «en especie» (`nom10004.especie`). La lista de
  raya, la dispersión, el comparativo y el acumulado daban un neto menor a quien tiene cuota obrera, y
  las obligaciones patronales salían infladas. Se vio comparando contra los recibos timbrados: toda cifra
  de nómina nueva se compara contra los CFDI, no solo contra las pruebas.
- `SaldosCuentas.Ejercicio` guarda el `Id` del ejercicio, no el año; las pólizas sí guardan
  el año.
- Un movimiento puede tener varios UUID: unir directo con `AsocCFDIs` duplica importes.
- La fecha de pago del recibo no siempre es la del periodo: manda la del CFDI.
- La balanza no va en orden numérico sino por jerarquía de cuentas.
- La consulta toma cada columna por su letra: sin cuentas en dólares la de UUID salía vacía. Las pruebas
  siempre incluían una en dólares; se vio al mirar el Excel.
- El catálogo trae más de mil cuentas: un combo con todas no sirve; se listan las que tienen movimientos.
- El periodo 13 (ajustes) empieza el 31 de diciembre: no sirve para calcular el corte de diciembre.
- La balanza generada se llama igual que la de ContpaqI: se pide permiso antes de pisarla.
- En pandas, filtrar con una lista vacía elige columnas, no renglones: las máscaras van como Series
  booleana. Solo se vio al correr un mes en el que todos los periodos ya estaban pagados.
- La empresa se llama distinto en cada sistema (una guarda «S.A. de C.V» y la otra no): para proponer la
  pareja de Nóminas se compara sin el régimen.
- La carpeta del mes del cierre quedaba como carpeta de guardado de todos los reportes; solo se vio al
  generar desde la ventana y volver a la balanza.
- El `cuentas.txt` no va en orden numérico ni como la balanza: los grupos salen del último al primero
  (primero las cuentas de orden) y las hijas en el orden en que se dieron de alta.
- El README se guardaba en UTF-16 hasta el 3 de diciembre de 2026; un editor que aún lo creyera
  así lo mostraba con caracteres asiáticos. Ahora es UTF-8 con marca (BOM).
- Al dividir la ventana, un `import tkinter` sin el alias `tk` rompió los módulos nuevos; se
  verificó que los métodos quedaran idénticos comparando su árbol sintáctico.
