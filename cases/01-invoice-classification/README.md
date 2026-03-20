# 01 - Invoice Classification

## Problema
Clasificar manualmente facturas de un libro mayor
consume demasiado tiempo. Se necesita automatizar
la clasificación en tres categorías con un clic.

## Solución
Macro VBA que lee el libro mayor y clasifica
cada factura automáticamente en tres pestañas.

## Reglas de clasificación
| Condición | Pestaña |
|---|---|
| Saldo = 0, sin nota de crédito | Cobradas |
| Saldo = 0, con nota de crédito pendiente | Observadas |
| Pago en exceso | Observadas |
| Saldo pendiente | Pendientes |

## Cómo usar
1. Abrir `example/Datos.xlsx`
2. Presionar `Alt + F11`
3. En el editor ir a `File > Import File`
4. Seleccionar `InvoiceClassification.bas`
5. Cerrar el editor
6. Presionar `Alt + F8`
7. Seleccionar `InvoiceClassification` y ejecutar

## Archivos
- `InvoiceClassification.bas` — código VBA
- `example/sample_ledger.xlsx` — archivo de prueba
