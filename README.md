# Flujo de caja rolling 13 semanas — motor de cálculo

Este es el paso 2 del plan: las reglas del Excel `13W - automatizado.xlsx`
pasadas a Python, para que la futura app web calcule lo mismo que el Excel.

## Qué hace

- `motor/movimientos.py` arma la tabla de movimientos (hoja MOVIMIENTOS) a partir
  de OUTFLOWS (cuentas por pagar), INFLOWS (cartera) y SEGUIMIENTO (ajustes y
  movimientos nuevos): clave, fechas esperadas, semana, probabilidad, escenario,
  factoraje, reprogramación, vencidos que entran a W01 y alertas.
- `motor/calendarios.py` reparte por semana la planilla (nómina e IGSS/cargas),
  los préstamos (desembolsos, capital e intereses) y el leasing.
- `motor/reporte13w.py` arma el reporte 13W: proyectado, real y variación por
  rubro, arrastre de variaciones de semanas cerradas, saldos, semáforo y % de
  cumplimiento.
- `motor/carga_excel.py` lee los insumos desde el libro actual.

## App web (primera versión)

```
pip install -r requirements.txt
streamlit run app.py
```

Se abre en el navegador. En la barra izquierda subes el libro del modelo y,
si quieres, los reportes del ERP de cuentas por pagar y cartera por separado
(mismo formato que las hojas OUTFLOWS e INFLOWS; si las columnas no coinciden,
el archivo se rechaza y se dice qué columna está mal). Muestra el 13W, la
gráfica de saldo contra caja mínima, los movimientos con filtros, una pestaña
de revisión y la descarga del reporte en Excel.

Para cuentas por pagar acepta directamente el reporte de Business Central
"Antigüedad de pagos (Excel)" (`motor/carga_bc.py`): convierte el saldo
pendiente a USD, asigna el rubro con el catálogo de proveedores del libro
(hoja "Base Proveedores (2)") y lista en Revisión los proveedores sin rubro y
los saldos a favor (pagos o anticipos sin aplicar). BC no trae la fecha de pago
programada, así que se usa el vencimiento hasta que Tesorería capture otra.

Programación de pagos: en la pestaña del mismo nombre Tesorería decide qué
facturas de proveedor se pagan, en qué semana y cuánto (pago parcial). Puede
hacerlo factura por factura o por lote (todas las facturas filtradas de uno o
varios proveedores). Solo lo programado entra al 13W; lo no programado se
informa debajo del reporte. Si algo programado no se paga, pasa a W01 la
semana siguiente. La programación se guarda en `datos/programacion_pagos.json`
(en el paso 5 pasa a la base de datos) y se puede descargar en Excel.

Regla de cobro de más (definida por Tesorería): si en una semana se cobra más
de lo proyectado en un rubro de clientes, el excedente se presenta en
"Antic/Fact. clientes" y no se descuenta de la semana siguiente. El libro
actual arrastra esa diferencia como negativa; `verificar.py` compara con la
regla del libro.

En la web, Real y Variación quedan en blanco (·) en las semanas que todavía no
tienen reales; el Excel ahí muestra ceros.

## Cómo comprobar que da lo mismo que el Excel

```
pip install -r requirements.txt
python verificar.py "13W - automatizado.xlsx"
python -m pytest tests
```

`verificar.py` compara celda por celda la tabla MOVIMIENTOS y la hoja
13W - 2026 contra los valores que Excel guardó en el archivo.

## Lo que todavía se toma del Excel tal cual

- Intereses mensuales y comisiones de los préstamos (hoja PROY. BANCOS): el motor
  los reparte por semana, pero el cálculo mensual de intereses todavía no está
  pasado a Python. Los saldos de varios préstamos vienen de otro archivo
  (`10.2.1 Detalle prestamos`) vinculado al libro.
- Montos mensuales de planilla con sus aumentos (filas 4–35 de SUELDOS Y
  SALARIOS): el motor aplica las reglas de pago semanales sobre esos montos.
