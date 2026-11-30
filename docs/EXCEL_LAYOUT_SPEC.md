# Estructura general Excel Fiserv QR

Archivo analizado: `Liquidacion QR Fiserv 05-2025 Retail Corp S.A..xlsx`

## 1. Resumen de la metodología detectada

La hoja tiene **una sola pestaña** (`Hoja1`) y está armada como una **conciliación mensual** con 4 zonas:

1. **Encabezado fijo del comercio y de Fiserv**.
2. **Bloques diarios de ventas QR** con detalle de cupones y subtotal por día.
3. **Resumen mensual / conciliación** con ventas totales, ajustes por cupones faltantes o sobrantes y validación contra banco.
4. **Bloques auxiliares** de clearing, facturas/percepciones y retenciones IIBB.

No hay merges, autofiltros ni formato complejo. La lógica está principalmente en:

- Repetición de bloques.
- Fórmulas de suma / IVA / neto.
- Notas manuales en columnas `I:K`.

## 2. Layout general

Ancho de columnas usado:

- `A`: 29.86
- `B`: 13.86
- `C`: 15.57
- `D`: 15.86
- `E`: 14.57
- `F`: 23.00
- `G`: 36.71
- `H`: 15.57
- `I`: 38.57
- `J`: 15.57
- `K`: 13.00
- `L`: 13.00

La hoja usa esencialmente:

- `A:G` para detalle operativo.
- `E:F` para subtotales del bloque.
- `H` para acumulados/ajustes intermedios.
- `I:K` para resumen mensual y notas manuales.

## 3. Encabezado fijo superior

Filas 1 a 16:

- `A1`: razón social Fiserv.
- `A2:B2`: domicilio Fiserv.
- `A3`: CUIT Fiserv.
- `A6:C6`: nombre / razón social del comercio.
- `A7:B7`: domicilio del comercio.
- `G7`: número de liquidación.
- `A8`: CUIT del comercio.
- `A11`: texto de sección `Transacciones inmediatas`.
- `A12`: `Monto presentado: <importe>`
- `A13`: `Monto transferido: <importe>`
- `A14`: texto de sección `Movimientos diferidos`
- `A15`: `Monto a cobrar: <importe>`
- `A16`: `Monto cobrado: <importe>`

Observación:

- En el archivo original algunos textos arrancan con `=` y Excel los conserva como “fórmula textual” (`A11`, `A14`, `B7`). Para automatizar conviene escribirlos como **texto plano**, no como fórmula.

## 4. Bloque diario QR

### 4.1. Estructura del bloque

Cada día repite este patrón:

1. Fila de encabezado de columnas:
   - `A`: `Transac Fecha Oper. Terminal`
   - `B`: `Lote`
   - `C`: `Cupon`
   - `D`: `Ventas c/desc`
   - `E`: `Dto.Arancel`
   - `F`: `ID`
   - `G`: `Billetera`
2. Fila siguiente con guiones como separador visual.
3. Varias filas de detalle de cupones del día.
4. Cuatro filas de subtotal:
   - `Ventas Qr:`
   - `Arancel:`
   - `Iva:`
   - `Neto:`
5. Una o más filas en blanco antes del siguiente bloque.

### 4.2. Formato de detalle QR

Cada fila de cupón usa:

- `A`: texto combinado con tipo + fecha + terminal.
  - Ejemplo: `QR      01.05.2025  TERM_000001`
- `B`: lote.
- `C`: cupón.
- `D`: importe bruto o “Ventas c/desc”.
- `E`: descuento/arancel.
- `F`: ID largo.
- `G`: billetera / origen (`BILLETERA`, `CUENTADNI`, `MERCADO PA`, `NARANJA X`, `MODOBB`, etc.).

### 4.3. Fórmulas del subtotal diario

Patrón general:

- `Ventas Qr` = suma de columna `D` del bloque.
- `Arancel` = suma de columna `E` del bloque.
- `IVA` = `Arancel * 0.21`
- `Neto` = `Ventas - Arancel - IVA`

Ejemplo del primer bloque:

- `F47 = SUM(D19:D45)`
- `F48 = SUM(E19:E45)`
- `F49 = F48 * 0.21`
- `F50 = F47 - F48 - F49`

## 5. Columna H: acumulado y ajustes

La columna `H` se usa para una **conciliación progresiva**.

Patrón base:

- Primer día: `H<fila_ventas>` inicia con ventas del día y puede sumar ajustes manuales.
- Días siguientes: `H<fila_ventas>` suele ser `H<día_anterior> + F<ventas_del_día>`.

Ejemplos:

- `H47 = F47 + 3800*2`
- `H81 = H47 + F81`
- `H121 = H81 + F121`

También aparecen **ajustes puntuales manuales**:

- `H82 = H81 - 757901.99`
- `H444 = H417 + F444 - D428`
- `H507 = H506 - 5058065.17`
- `H858 = H819 + D827 + D828 + ... + D857`
- `H878 = SUM(D867:D889, D836, D839, D841:D846)`

Conclusión:

- La columna `H` **no es 100% deducible sólo desde los cupones QR**.
- Tiene una mezcla de:
  - acumulado,
  - ventas seleccionadas,
  - exclusiones,
  - ajustes manuales de conciliación.

## 6. Resumen mensual de QR

Al final del último bloque QR aparecen dos resúmenes:

### 6.1. Total QR bruto del mes

Columnas `I:K`, filas 882 a 885:

- `I882`: `Ventas Totales:`
- `J882`: suma de todos los `Ventas Qr` diarios.
- `I883`: `Arancel Total:`
- `J883`: suma de todos los `Arancel` diarios.
- `K883`: porcentaje promedio de arancel = `J883 / J882`
- `I884`: `IVA Total:`
- `J884 = J883 * 0.21`
- `I885`: `Neto:`
- `J885 = J882 - J883 - J884`

### 6.2. Total conciliado contra banco

Filas 887 a 890:

- `J887` recalcula ventas netas a depositar ajustando:
  - cupones faltantes,
  - cupones sobrantes,
  - exclusiones manuales,
  - reingresos manuales (`3800*2` en este ejemplo).
- `J888 = J887 * K883`
- `J889 = J888 * 0.21`
- `J890 = J887 - J888 - J889`
- `K890`: texto manual de validación (`Coincide con Banco!`)

## 7. Notas manuales detectadas

Hay varias notas que parecen ser parte de la metodología y no salen directo del TXT:

- `I893`: `En sistema sobran 9 cupones:`
- `J893`: suma manual de importes de esos cupones.
- `K893`: listado de lote-cupón sobrante.
- `I894`: `En sistema faltan 0 cupones`
- `I896:J899`: listado de cupones faltantes a depositar.
- `I901:I906`: aclaraciones operativas sobre cupones de abril y reclamos a Fiserv.
- `J904:K905`: listado manual de cupones de otro período.

Esto implica que la automatización debería distinguir entre:

- datos que salen del `.txt`,
- cálculo automático,
- observaciones/ajustes manuales.

## 8. Bloque de clearing

Desde fila 899 aprox. aparecen bloques con este patrón:

- Encabezado:
  - `A`: `Transac           Fecha Oper.`
  - `B`: `Periodo Tip`
  - `C`: `o Mov`
  - `F`: `Referencia       Document`
  - `G`: `o       Alicuota        Base            Importe`
- Línea de guiones.
- Varias filas tipo:
  - `A`: `Cobranza Clearing <fecha>`
  - `B:C:D`: texto fragmentado del movimiento
  - `F`: referencia/documento
  - `G`: importe con signo

Este bloque parece ser un volcado casi textual del TXT, usado para conciliación de movimientos no QR o ajustes de clearing.

## 9. Bloque de facturas / percepciones

Desde fila 1061 aprox. aparecen mini bloques por fecha:

- 1 encabezado.
- 1 línea separadora.
- 1 o 2 filas `Factura <fecha>`.

Tipos detectados:

- `PERCEPCIÓN IVA`
- `Perc. IIBB BS. AS`

Campos:

- fecha,
- período,
- tipo,
- código/alícuota,
- referencia/documento,
- importe.

## 10. Bloque de retenciones IIBB

Desde fila 1210 aprox. aparece otro bloque repetido por fecha:

- encabezado,
- separador,
- una fila `Retención <fecha>`.

Patrón:

- `D`: `ARBA QR 1%`
- `F`: referencia/documento
- `G`: base imponible + importe retenido

## 11. Qué partes son automáticas vs manuales

### Automáticas desde TXT

- Encabezado de liquidación.
- Detalle diario QR.
- Sumas de ventas/arancel/IVA/neto.
- Bloques de clearing.
- Bloques de facturas/percepciones.
- Bloques de retenciones.

### Semiautomáticas / configurables

- Orden exacto de bloques.
- Inclusión/exclusión de cupones.
- Totales conciliados contra banco.
- Cálculo de “sobran / faltan cupones”.
- Notas de observación.

### Manuales en este ejemplo

- Ajustes de columna `H`.
- Listados textuales de cupones faltantes/sobrantes.
- Validación final `Coincide con Banco!`.
- Notas sobre cupones de abril y reclamos.

## 12. Especificación mínima para generar el Excel en el futuro

Si esto se quiere one-shotear desde prompt, la plantilla debería pedir:

1. Datos de cabecera:
   - razón social comercio,
   - domicilio,
   - CUIT,
   - número de liquidación,
   - montos de presentación / transferencia / diferidos.
2. Detalle QR normalizado:
   - fecha,
   - terminal,
   - lote,
   - cupón,
   - venta,
   - arancel,
   - id,
   - billetera.
3. Movimientos clearing.
4. Percepciones / facturas.
5. Retenciones.
6. Lista opcional de:
   - cupones faltantes,
   - cupones sobrantes,
   - ajustes manuales de conciliación,
   - observaciones.

## 13. Prompt base sugerido

```text
Generá un Excel de conciliación Fiserv QR en una sola hoja, replicando esta metodología:

1. Encabezado superior con datos de Fiserv y del comercio.
2. Bloques diarios de operaciones QR ordenados por fecha.
3. Cada bloque diario debe tener:
   - fila de encabezado con columnas:
     Transac Fecha Oper. Terminal | Lote | Cupon | Ventas c/desc | Dto.Arancel | ID | Billetera
   - fila separadora con guiones
   - detalle de cupones del día
   - subtotal al pie con:
     Ventas Qr
     Arancel
     Iva
     Neto
4. Fórmulas por bloque:
   - Ventas Qr = suma de Ventas c/desc
   - Arancel = suma de Dto.Arancel
   - Iva = Arancel * 0.21
   - Neto = Ventas Qr - Arancel - Iva
5. Al finalizar todos los días, incluir un resumen mensual en columnas I:J:K con:
   - Ventas Totales
   - Arancel Total
   - % arancel promedio
   - IVA Total
   - Neto
6. Incluir además una segunda parte de conciliación con:
   - ajustes por cupones faltantes/sobrantes
   - total conciliado contra banco
   - observaciones manuales
7. Debajo del resumen QR incluir:
   - bloques de Cobranza Clearing
   - bloques de Factura / Percepción IVA / Perc. IIBB BS. AS
   - bloques de Retención ARBA QR 1%
8. Mantener una estructura visual simple de planilla manual, sin merges ni diseño sofisticado.
9. Usar columnas A:K con la misma lógica del archivo modelo:
   - A:G detalle
   - H acumulados/ajustes
   - I:K resumen y observaciones
10. Separar claramente:
   - datos extraídos del TXT
   - cálculos automáticos
   - observaciones/ajustes manuales

Input esperado:
- cabecera_liquidacion
- operaciones_qr[]
- clearing[]
- percepciones[]
- retenciones[]
- cupones_faltantes[]
- cupones_sobrantes[]
- ajustes_manuales[]
- observaciones[]
```

## 14. Recomendación para automatizar bien

Para que esto sea robusto, conviene modelarlo en 2 capas:

1. **Parser del TXT Fiserv a JSON estructurado**.
2. **Render del JSON a Excel con esta plantilla**.

Eso es mejor que pedirle al prompt que “entienda todo” desde texto crudo cada vez, porque:

- los ajustes manuales quedan aislados,
- el layout siempre sale igual,
- se puede validar contra banco,
- se reduce mucho el error en cupones faltantes/sobrantes.
