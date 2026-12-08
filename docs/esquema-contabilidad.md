# Esquema de CONTPAQi Contabilidad (y lo que falta de Nóminas para el cierre)

Descubierto el 2026-12-07 sobre las bases reales de ECA, **solo con consultas `SELECT`**.
Todo lo marcado como verificado se contrastó contra datos exportados por CONTPAQi:
las balanzas de septiembre y octubre de 2026, el catálogo `cuentas.txt` y los XML de
nómina timbrados. Este documento no trae importes, UUID ni datos de personas.

## 1. Cómo se reconoce una base de Contabilidad

Tiene la tabla `Cuentas` y además `Polizas` o `SaldosCuentas`
(ya lo hace `app/acceso_datos/introspeccion.py`). `Parametros` guarda el RFC de la
empresa, la mascarilla de cuenta (`XXX-XX-XXX`), el ejercicio y el periodo actuales.

## 2. Catálogo de cuentas

### `Cuentas`

| Columna | Qué es |
|---|---|
| `Id` | Llave que usan saldos y movimientos |
| `Codigo` | 8 dígitos sin guiones; se muestra `NNN-NN-NNN`. Los que empiezan con `_` son agrupadores internos y **no** se imprimen |
| `Nombre`, `NomIdioma` | Nombre en español y en otro idioma |
| `Tipo` | Letra que da la naturaleza (tabla de abajo) |
| `CtaMayor` | 1 = cuenta de mayor, 2 = no, 3 = título |
| `Afectable` | 1 = recibe movimientos |
| `EsBaja` | Cuenta dada de baja |
| `CtaEfectivo` | Cuenta de efectivo (en ECA, las 102: bancos) |
| `IdAgrupadorSAT` | → `AgrupadoresSAT.Id`; el código agrupador está en `AgrupadoresSAT.Codigo` |

| `Tipo` | Naturaleza |
|---|---|
| A, C, E, G, I, K | Deudora |
| B, D, F, H, J, L | Acreedora |

K y L son las **cuentas de orden**.

### `Asociaciones` (jerarquía)

`IdCtaSup` es el padre e `IdSubCtade` el hijo (`TipoRel` = 1). El nivel de una cuenta es la
profundidad de esa cadena, sin contar los agrupadores `_`. Los padres coinciden con
`cuentas.txt`; las cuentas de primer nivel cuelgan de un agrupador `_`, que el TXT muestra
como cuenta cero.

> En `cuentas.txt`, la columna que el importador de XML llama «nivel» es en realidad
> `CtaMayor`.

### El `cuentas.txt` de ancho fijo

Renglones `F` (cuenta de flujo, `Parametros.CtaFlujo`), `C` (una cuenta, 228 caracteres) y `RF`
(`RubrosNIF.Codigo` de la cuenta de arriba, vía `Cuentas.IdRubro`). En el renglón `C`, después del código,
nombre, nombre en otro idioma y código del padre van: `Tipo`, `EsBaja`, `CtaMayor`, `CtaEfectivo`,
`FechaRegistro`, `SistOrigen`, `IdMoneda`, cuatro columnas que en ECA valen 0 y el agrupador del SAT
(`0` si no tiene). Los grupos internos se recorren del último al primero y las hijas en el orden de
`Asociaciones.Id`. Verificado byte por byte contra la exportación de CONTPAQi.

## 3. Saldos y balanza de comprobación

### `Ejercicios` y `SaldosCuentas`

> **Cuidado:** `SaldosCuentas.Ejercicio` guarda `Ejercicios.Id` (1, 2, …), **no** el año.
> En cambio `Polizas.Ejercicio` y `MovimientosPoliza.Ejercicio` sí guardan el año (2026).

Cada cuenta tiene un renglón por `Tipo`, con una columna por periodo (`Importes1` … `Importes14`):

| `Tipo` | `Importes{p}` |
|---|---|
| 1 | Saldo **al cierre** del periodo p, con signo según la naturaleza. `SaldoIni` es el inicial del ejercicio |
| 2 | Cargos del periodo p |
| 3 | Abonos del periodo p |
| 4, 5, 6 | Lo mismo que 1, 2 y 3 pero **en moneda extranjera** (cuentas con `Cuentas.IdMoneda` ≠ 1) |

Las cuentas de mayor y título ya traen sus saldos acumulados: no hay que sumar hijas.

### Reglas de la balanza (opciones «movimientos o saldo no cero», todos los niveles)

- Saldo inicial = `Tipo 1, Importes{p-1}` (en enero, `SaldoIni`).
- Saldo final = `Tipo 1, Importes{p}`.
- Se imprime la cuenta si alguno de los cuatro importes es distinto de cero.
- Deudora → columnas Deudor; acreedora → columnas Acreedor.
- **Sumas Iguales = suma solo de las cuentas afectables.**
- Un saldo contrario a la naturaleza sale negativo en la columna de su naturaleza.
- Las cuentas van en orden de jerarquía (cada una seguida de sus hijas), no en orden numérico;
  las de mayor (`CtaMayor` = 1) van en negritas.
- La razón social del encabezado está en `GeneralesSQL.ListaEmpresas.Nombre` (por `AliasBDD`).

Con estas reglas, la balanza reconstruida coincide al centavo (mismas cuentas, mismos nombres,
mismos importes) con la de CONTPAQi en septiembre y octubre de 2026.

```sql
-- balanza: parámetros = año, periodo (1 a 12)
WITH p AS (SELECT CAST(? AS int) AS anio, CAST(? AS int) AS periodo),
s AS (
    SELECT x.IdCuenta, x.Tipo, x.SaldoIni, v.Periodo, v.Importe
    FROM SaldosCuentas x
    JOIN Ejercicios e ON e.Id = x.Ejercicio
    JOIN p ON p.anio = e.Ejercicio
    CROSS APPLY (VALUES (1, x.Importes1), (2, x.Importes2), (3, x.Importes3), (4, x.Importes4),
                        (5, x.Importes5), (6, x.Importes6), (7, x.Importes7), (8, x.Importes8),
                        (9, x.Importes9), (10, x.Importes10), (11, x.Importes11), (12, x.Importes12)
                ) v(Periodo, Importe)
    WHERE x.Tipo IN (1, 2, 3)
),
b AS (
    SELECT s.IdCuenta,
        SUM(CASE WHEN s.Tipo = 1 AND p.periodo = 1 AND s.Periodo = 1 THEN s.SaldoIni
                 WHEN s.Tipo = 1 AND s.Periodo = p.periodo - 1 THEN s.Importe ELSE 0 END) AS Inicial,
        SUM(CASE WHEN s.Tipo = 2 AND s.Periodo = p.periodo THEN s.Importe ELSE 0 END) AS Cargos,
        SUM(CASE WHEN s.Tipo = 3 AND s.Periodo = p.periodo THEN s.Importe ELSE 0 END) AS Abonos,
        SUM(CASE WHEN s.Tipo = 1 AND s.Periodo = p.periodo THEN s.Importe ELSE 0 END) AS Final
    FROM s CROSS JOIN p
    GROUP BY s.IdCuenta
)
SELECT c.Codigo, c.Nombre, c.Tipo, c.Afectable, b.Inicial, b.Cargos, b.Abonos, b.Final
FROM b JOIN Cuentas c ON c.Id = b.IdCuenta
WHERE c.Codigo NOT LIKE '[_]%'
  AND (ROUND(b.Inicial, 2) <> 0 OR ROUND(b.Cargos, 2) <> 0
       OR ROUND(b.Abonos, 2) <> 0 OR ROUND(b.Final, 2) <> 0)
ORDER BY c.Codigo
```

## 4. Pólizas, movimientos y UUID

| Tabla | Columnas que importan |
|---|---|
| `Polizas` | `Id`, `Ejercicio` (año), `Periodo`, `TipoPol`, `Folio`, `Fecha`, `Concepto`, `Cargos`, `Abonos`, `Guid` |
| `MovimientosPoliza` | `IdPoliza`, `NumMovto`, `IdCuenta`, `TipoMovto` (**0 = cargo, 1 = abono**), `Importe`, `Referencia`, `Concepto`, `Fecha`, `Guid` |
| `TiposPolizas` | `Polizas.TipoPol` = `TiposPolizas.Id`: 1 Ingresos, 2 Egresos, 3 Diario, 4 Orden, 5 Estadísticas |
| `AsocCFDIs` | `UUID` y `GuidRef`, que apunta a `Polizas.Guid` **o** a `MovimientosPoliza.Guid` |

Verificado: los cargos y abonos por mes de `SaldosCuentas` son iguales a la suma de los
movimientos; no hay movimientos sin póliza, pólizas descuadradas ni folios repetidos.

**`Polizas.Clase`: 1 = afectada, 2 = sin afectar** (verificado con pólizas sin afectar capturadas
a propósito en noviembre de 2026). `SaldosCuentas` solo suma las afectadas: cualquier consulta que
sume movimientos (balanza, auxiliar) debe filtrar `Clase = 1`.

**La relación con los UUID es de varios a varios:** un movimiento puede tener varios (se vieron
hasta 7) y una misma póliza puede tener UUID ligados a ella y a sus movimientos. El auxiliar
debe juntar los UUID del movimiento en una celda (y, si no tiene ninguno, los de la póliza);
un `JOIN` directo con `AsocCFDIs` duplicaría renglones e importes.

### Auxiliar

El saldo inicial de una fecha es `SaldoIni` (Tipo 1; Tipo 4 en moneda extranjera) más los movimientos
afectados del ejercicio anteriores a esa fecha. El importe en moneda extranjera de cada movimiento es
`MovimientosPoliza.ImporteME`. `MovimientosPoliza.Fecha` es igual a `Polizas.Fecha`. Verificado: los
saldos finales de los bancos al cierre de septiembre y octubre de 2026 coinciden con `SaldosCuentas`.

CONTPAQi tiene sus propias tablas de conciliación (`EdoCtaBancos`, `MovtosEdoCtaBancos`,
`AsocMovtsConciliacion`); en ECA están vacías y este programa no las usa ni escribe en ellas.

## 5. Nóminas: fecha de pago y entidad federativa

| Dato | Dónde está |
|---|---|
| Fecha de pago del CFDI | `nom10043.FechaPago` (un renglón por recibo: `IdEmpleado`, `IdPeriodo`, `UUID`, `Estado`) |
| Recibo timbrado y vigente | `Estado` = 3 |
| Entidad donde labora (`ClaveEntFed`) | `nom10001.estado` (clave del SAT: `JAL`, `MIC`, …) |

- `nom10002.fechaPago` (la del periodo) no siempre coincide con la del recibo: usar `nom10043`.
- `nom10001.EntidadFederativa` está **vacía**; no sirve. `estado` coincide con el
  `ClaveEntFed` de todos los XML timbrados que se localizaron.

La base del ISN por fecha de pago reproduce la cifra de referencia de noviembre de 2026:

```sql
-- isn: parámetros = año, mes
SELECT e.estado, SUM(m.importetotal) AS Base
FROM nom10043 d
JOIN nom10001 e ON e.idempleado = d.IdEmpleado
JOIN nom10007 m ON m.idperiodo = d.IdPeriodo AND m.idempleado = d.IdEmpleado
JOIN nom10004 c ON c.idconcepto = m.idconcepto
WHERE d.Estado = 3 AND c.tipoconcepto = 'P'
  AND YEAR(d.FechaPago) = ? AND MONTH(d.FechaPago) = ?
GROUP BY e.estado
```

### Conceptos que no suman (`nom10004.especie`)

`especie` = 1 es la casilla «en especie» del concepto: se muestra o se calcula, pero no entra al neto
ni al total de obligaciones. Ahí están el desglose de la cuota obrera (invalidez y vida, cesantía,
enfermedades), que ya está sumado en «I.M.S.S.», y el patronal, ya sumado en «I.M.S.S. empresa». Qué
total desglosa cada uno se deduce de las variables `Cuota…` de `formulaimportetotal`. Verificado contra
los recibos timbrados de noviembre de 2026: restando solo lo que no es «en especie», el neto coincide
en todos. No se ha visto ninguna **percepción** en especie con importe; se siguen sumando como antes.

## 6. Dudas abiertas (no adivinar)

1. **Saldos iniciales distintos de cero:** la empresa empezó en 2026 y todos los `SaldoIni`
   son 0. Falta probar enero de un ejercicio con saldos arrastrados.
2. **`AsocCFDIs` sin dueño:** unas cuantas asociaciones no apuntan a ninguna póliza ni
   movimiento (parecen restos de pólizas borradas). El auxiliar las ignora.
3. **Cuentas de baja:** no hay ninguna, así que no se sabe cómo las trata la balanza.
4. **`nom10043.Estado` 0 y 4:** se presume sin timbrar y cancelado.
