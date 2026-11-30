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
