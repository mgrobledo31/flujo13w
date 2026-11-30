"""Lectura del reporte "Antigüedad de pagos (Excel)" de Business Central con datos inventados."""
import datetime as dt

import openpyxl

from motor import carga_bc

ENCAB = ["VendorNumber", "VendorName", "DocumentType", "Columna1", "DocumentNo", "PeriodStart", "PeriodEnd",
         "RemainingAmount", "OriginalAmount", "RemainingAmountLCY", "OriginalAmountLCY", "TC", "GTQ",
         "CurrencyCode", "PostingDate", "DocumentDate", "DueDate"]


def libro(filas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "VendorAgingData"
    ws.append(ENCAB)
    for f in filas:
        ws.append(f)
    tc = wb.create_sheet("TC")
    for _ in range(4):
        tc.append([])
    tc.append([None, None, None, None, dt.datetime(2026, 11, 27), 1.08])
    tc.append([None, None, None, None, dt.datetime(2026, 11, 30), 1.09])
    return wb


def fila(prov, doc, saldo, moneda, venc, tipo="Factura"):
    f = dt.datetime(2026, 10, 1)
    return ["V1", prov, tipo, None, doc, None, None, saldo, saldo, None, None, None, None, moneda, f, f, venc]


def test_convierte_monedas_clasifica_y_avisa():
    wb = libro([
        fila("Proveedor A ", "CFACR-1", -1000, "USD", dt.datetime(2026, 12, 1)),
        fila("Proveedor B", "CFACR-2", -7700, "GTQ", dt.datetime(2026, 12, 8)),
        fila("Proveedor Nuevo", "CFACR-3", -100, "EUR", dt.datetime(2026, 12, 15)),
        fila("Proveedor A", "PAG-1", 200, "USD", dt.datetime(2026, 11, 1), tipo="Pago"),
        [None, None, None, None, None, None, None, -9999, None, None, None, None, None, None, None, None, None],
    ])
    cat = {"proveedor a": "Pagos proveedores Comerciales", "proveedor b": "Proveedores de servicios"}
    r = carga_bc.leer_cxp(wb, {"USD": 1.0, "GTQ": 0.13}, cat)
    assert r.errores == []
    assert len(r.filas) == 4                               # la fila de totales se ignora
    a, b, c, pago = r.filas
    assert a.proyeccion_usd == 1000 and a.presupuesto == "Pagos proveedores Comerciales"
    assert round(b.proyeccion_usd, 2) == 1001.0 and b.presupuesto == "Proveedores de servicios"
    assert r.tipo_cambio_eur == 1.09 and round(c.proyeccion_usd, 2) == 109.0
    assert c.presupuesto == carga_bc.SIN_CLASIFICAR
    assert set(r.proveedores_sin_rubro) == {"Proveedor Nuevo"}
    assert pago.proyeccion_usd == -200 and len(r.saldos_a_favor) == 1
    assert a.fecha_venc == dt.date(2026, 12, 1) and a.fecha_pago is None


def test_columnas_faltantes():
    wb = openpyxl.Workbook()
    wb.active.title = "VendorAgingData"
    wb.active.append(["VendorNumber", "VendorName"])
    r = carga_bc.leer_cxp(wb, {"USD": 1.0}, {})
    assert r.errores and not r.filas


def test_catalogo_traduce_nombre_de_rubro():
    assert carga_bc.normalizar_rubro("Proveedores Comerciales") == "Pagos proveedores Comerciales"
    assert carga_bc.normalizar_rubro("Cobros clientes (Fc emitidas)") is None
