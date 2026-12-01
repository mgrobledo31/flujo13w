"""Pruebas de las reglas que el archivo actual no ejercita (SEGUIMIENTO vacío y
ninguna semana cerrada): reales, arrastre de variación, reprogramación,
vencidos que entran a W01 y factoraje.

Los valores esperados se calculan a mano siguiendo las fórmulas del Excel.
"""
import datetime as dt

from motor.insumos import FilaInflow, FilaOutflow, FilaSeguimiento, Insumos, PagoProgramado, Parametros
from motor.reporte13w import calcular

ANCLA = dt.date(2026, 11, 16)
COBROS = "Cobros clientes (Fc emitidas)"
SERV = "Proveedores de servicios"
ANTICIPOS = "Antic/Fact. clientes"


def d(n):
    """Fecha n días después del ancla."""
    return ANCLA + dt.timedelta(days=n)


def factura(fila, cliente, doc, importe, venc):
    return FilaInflow(fila, cliente, d(-60), "Factura", doc, None, None, "USD", importe, 30, venc, None)


def pago(fila, prov, doc, monto, fecha, fecha_pago="vencimiento"):
    """Factura de proveedor. Por defecto ya trae fecha de pago (= vencimiento), como el OUTFLOWS del libro."""
    fp = fecha if fecha_pago == "vencimiento" else fecha_pago
    return FilaOutflow(fila, prov, SERV, "Servicios", d(-30), None, doc, None, None, 30, fecha, None, monto, fp)


def insumos(inflows=(), outflows=(), seg=()):
    p = Parametros(ancla=ANCLA, saldo_inicial=100_000, caja_minima=50_000,
                   tipos_cambio={"USD": 1.0}, prob_por_rubro={COBROS: 1.0, SERV: 1.0})
    return Insumos(p, list(outflows), list(inflows), list(seg))


def test_cobro_menor_se_arrastra_a_la_semana_siguiente():
    # Factura de 10,000 que vence en W01; se cobran 6,000 en W01.
    ins = insumos(
        inflows=[factura(2, "Cliente A", "F-1", 10_000, d(2))],
        seg=[FilaSeguimiento(1, "Inflows", "Cliente A", "F-1", monto_real=6_000, fecha_real=d(3))],
    )
    r = calcular(ins)
    assert r.semanas[0].cerrada
    assert r.proyectado[COBROS][0] == 10.0
    assert r.real[COBROS][0] == 6.0
    # W02 recibe el faltante (10 - 6 = 4 miles) como arrastre
    assert r.arrastre[COBROS][1] == 4.0
    assert r.proyectado[COBROS][1] == 4.0
    # W02 no está cerrada: W03 no recibe arrastre
    assert r.arrastre[COBROS][2] == 0.0
    # Saldo: W01 real = 100 + 6; el saldo inicial proyectado de W02 parte del real
    assert r.totales["real"]["SALDO FINAL DE CAJA"][0] == 106.0
    assert r.totales["proyectado"]["SALDO INICIAL DE CAJA"][1] == 106.0
    # El TOTAL 13W proyectado no suma el arrastre dos veces
    assert sum(r.proyectado[COBROS]) - sum(r.arrastre[COBROS]) == 10.0


def test_cobro_mayor_regla_excel_arrastra_variacion_negativa():
    # Regla del libro actual: el arrastre es Proyectado − Real, aunque sea negativo.
    ins = insumos(
        inflows=[factura(2, "Cliente A", "F-1", 10_000, d(2))],
        seg=[FilaSeguimiento(1, "Inflows", "Cliente A", "F-1", monto_real=12_000, fecha_real=d(3))],
    )
    ins.parametros.regla_cobro_mayor = "excel"
    r = calcular(ins)
    assert r.arrastre[COBROS][1] == -2.0


def test_cobro_mayor_regla_anticipo():
    # Regla de Tesorería: lo cobrado de más queda como Antic/Fact. clientes y no
    # se descuenta de la semana siguiente.
    ins = insumos(
        inflows=[factura(2, "Cliente A", "F-1", 10_000, d(2)),
                 factura(3, "Cliente B", "F-2", 5_000, d(9))],
        seg=[FilaSeguimiento(1, "Inflows", "Cliente A", "F-1", monto_real=12_000, fecha_real=d(3))],
    )
    r = calcular(ins)
    assert r.real[COBROS][0] == 10.0
    assert r.real[ANTICIPOS][0] == 2.0
    assert r.totales["real"]["TOTAL INFLOWS"][0] == 12.0          # el efectivo total no cambia
    assert r.arrastre[COBROS][1] == 0.0 and r.arrastre[ANTICIPOS][1] == 0.0
    assert r.proyectado[COBROS][1] == 5.0                          # W02 queda intacta
    assert r.proyectado[ANTICIPOS][1] == 0.0


def test_reprogramar_no_se_arrastra_dos_veces():
    # Pago de 8,000 en W01; se pagan 3,000 y el resto se reprograma a W03.
    ins = insumos(
        outflows=[pago(2, "Prov X", "P-1", 8_000, d(1))],
        seg=[FilaSeguimiento(1, "Outflows", "Prov X", "P-1", monto_real=3_000, fecha_real=d(1),
                             nueva_fecha=d(15), tratamiento="Reprogramar")],
    )
    r = calcular(ins)
    m = r.movimientos[0]
    assert m["Semana 13W proyección"] == "W01"      # vencimiento original dentro del horizonte
    assert m["Semana 13W vigente"] == "W03"
    assert m["Monto a reprogramar"] == 5_000
    assert r.proyectado[SERV][0] == -8.0
    assert r.real[SERV][0] == -3.0
    # Arrastre a W02 = proy − real − reprogramado = -8 − (-3) − (-5) = 0
    assert r.arrastre[SERV][1] == 0.0
    # El pendiente aparece en W03 por la reprogramación
    assert r.proyectado[SERV][2] == -5.0


def test_vencido_sin_real_entra_a_w01_y_cancelado_no():
    ins = insumos(
        inflows=[factura(2, "Cliente A", "F-1", 1_000, d(-20)),
                 factura(3, "Cliente B", "F-2", 2_000, d(-20))],
        seg=[FilaSeguimiento(1, "Inflows", "Cliente B", "F-2", estado="Cancelado")],
    )
    # Sin "Nueva fecha" de SEGUIMIENTO, el modelo toma vencimiento + días vencidos (aquí 0)
    r = calcular(ins)
    a, b = r.movimientos
    assert a["Semana 13W proyección"] == "W01" and a["Pendiente semana pasada"] == "Sí"
    assert b["Semana 13W proyección"] == "HIST"
    assert r.proyectado[COBROS][0] == 1.0


def test_factoraje_reclasifica_y_usa_fecha_del_factor():
    ins = insumos(
        inflows=[factura(2, "Cliente A", "F-1", 10_000, d(40))],
        seg=[FilaSeguimiento(1, "Inflows", "Cliente A", "F-1", factoraje="Sí", fecha_desembolso_factor=d(8))],
    )
    r = calcular(ins)
    assert r.movimientos[0]["Rubro efectivo"] == "Cobros en factoraje"
    # La nueva fecha del ERP (vencimiento) manda sobre la del factor en la semana vigente,
    # igual que en el Excel: Fecha esperada vigente = Nueva fecha si existe.
    assert r.movimientos[0]["Semana 13W original"] == "W02"


def test_escenario_base_excluye_probabilidad_baja():
    ins = insumos(
        inflows=[factura(2, "Cliente A", "F-1", 10_000, d(2))],
        seg=[FilaSeguimiento(1, "Inflows", "Cliente A", "F-1", probabilidad=0.6)],
    )
    assert calcular(ins).proyectado[COBROS][0] == 0.0
    ins.parametros.escenario = "Forecast"
    assert calcular(ins).proyectado[COBROS][0] == 6.0


def test_solo_se_proyectan_las_facturas_programadas():
    # Tres facturas de proveedor sin fecha de pago (como vienen de Business Central)
    ins = insumos(outflows=[pago(2, "Prov X", "F-1", 1_000, d(-10), fecha_pago=None),
                            pago(3, "Prov X", "F-2", 2_000, d(3), fecha_pago=None),
                            pago(4, "Prov Y", "F-3", 4_000, d(5), fecha_pago=None)])
    r = calcular(ins)
    assert all(m["Programado"] == "No" for m in r.movimientos)
    assert r.totales["proyectado"]["TOTAL OUTFLOWS"] == [0.0] * 13

    # Tesorería programa F-1 (vencida) para W02 completa y F-3 para W03 con pago parcial
    ins.programacion_pagos = {
        "outflows|prov x|f-1": PagoProgramado(d(7)),
        "outflows|prov y|f-3": PagoProgramado(d(14), 1_500),
    }
    r = calcular(ins)
    assert r.proyectado[SERV][:4] == [0.0, -1.0, -1.5, 0.0]
    f3 = r.movimientos[2]
    assert f3["Saldo pendiente (USD)"] == 4_000 and f3["Monto pronosticado (USD)"] == 1_500


def test_pago_programado_que_no_se_hizo_pasa_a_w01():
    # Programada para la semana pasada y sin real registrado: se arrastra a W01
    ins = insumos(outflows=[pago(2, "Prov X", "F-1", 1_000, d(-20), fecha_pago=None)])
    ins.programacion_pagos = {"outflows|prov x|f-1": PagoProgramado(d(-7))}
    r = calcular(ins)
    assert r.movimientos[0]["Semana 13W proyección"] == "W01"
    assert r.proyectado[SERV][0] == -1.0


def test_sin_programar_al_vencimiento():
    ins = insumos(outflows=[pago(2, "Prov X", "F-1", 1_000, d(3), fecha_pago=None)])
    ins.parametros.cxp_sin_programar = "vencimiento"
    assert calcular(ins).proyectado[SERV][0] == -1.0
