"""Compara el motor de Python contra los valores que calculó el Excel.

Uso:
    python verificar.py "13W - automatizado.xlsx"

Revisa celda por celda la tabla MOVIMIENTOS y la hoja 13W - 2026 y lista
cualquier diferencia. Si no hay diferencias, el motor reproduce el Excel.
"""
from __future__ import annotations

import datetime as dt
import sys

from openpyxl.utils import get_column_letter

from motor import carga_excel
from motor.excel import es_error, vacio
from motor.reporte13w import FILAS_IN, FILAS_NETO, FILAS_OUT, calcular, total_13w

TOL = 1e-6


def _norm(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if vacio(v):
        return None
    return v


def iguales(a, b) -> bool:
    a, b = _norm(a), _norm(b)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        return abs(a - b) <= TOL * max(1.0, abs(a), abs(b))
    if a is None and b == 0 or b is None and a == 0:
        return False
    return a == b


COLUMNAS_MOV = [
    "ID", "Tipo", "Rubro", "Contraparte", "Documento", "Fecha original", "Semana original", "Fecha vencimiento",
    "Monto pronosticado (USD)", "Monto real (USD)", "Diferencia (USD)", "Estado", "Nueva fecha",
    "Semana reprogramada", "Probabilidad", "Monto vigente (USD)", "Responsable", "Comentario / soporte",
    "Subrubro", "Factura", "PO", "Días crédito", "Factoraje", "Fecha desembolso factor",
    "Fecha esperada original", "Fecha esperada vigente", "Semana 13W original", "Semana 13W vigente", "Moneda",
    "Monto original", "Tipo de cambio", "Monto moneda reporte", "Probabilidad efectiva", "Certeza",
    "Monto ponderado", "Incluir en escenario", "Rubro efectivo", "Realizado", "Fecha real", "Semana 13W real",
    "Monto pendiente", "Tratamiento diferencia", "ID origen", "Monto a reprogramar", "Alerta duplicado",
    "Alertas integridad", "Semana 13W proyección", "Origen", "Fila origen", "Clave", "Pendiente semana pasada",
]


def verificar_movimientos(wb, movs) -> list[str]:
    ws = wb["MOVIMIENTOS"]
    encab = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1)}
    difs = []
    excel_filas = [r for r in range(3, ws.max_row + 1) if not vacio(ws.cell(r, encab["Origen"]).value)]
    if len(excel_filas) != len(movs):
        difs.append(f"Número de movimientos: Excel {len(excel_filas)} vs motor {len(movs)}")
    for r, m in zip(excel_filas, movs):
        for nombre in COLUMNAS_MOV:
            ve = ws.cell(r, encab[nombre]).value
            if m.get("_error"):
                # Filas con documento en error: el Excel las deja en error en casi todas las columnas.
                continue
            vm = m.get(nombre)
            if es_error(ve) and vm is None:
                continue
            if not iguales(ve, vm):
                difs.append(f"MOVIMIENTOS fila {r} [{nombre}]: Excel={ve!r} motor={vm!r}")
    return difs


def verificar_13w(wb, rep) -> list[str]:
    ws = wb["13W - 2026"]
    difs = []

    def comparar(fila, col, valor, etiqueta):
        ve = ws.cell(fila, col).value
        if not iguales(ve, valor):
            difs.append(f"13W {get_column_letter(col)}{fila} ({etiqueta}): Excel={ve!r} motor={valor!r}")

    totales = rep.totales
    filas_tot = {20: "TOTAL INFLOWS", 35: "TOTAL OUTFLOWS", 37: "FLUJO NETO OPERATIVO",
                 42: "FLUJO NETO TOTAL", 9: "SALDO INICIAL DE CAJA", 43: "SALDO FINAL DE CAJA"}
    for i, s in enumerate(rep.semanas):
        cp, cr, cv = 4 + 3 * i, 5 + 3 * i, 6 + 3 * i
        comparar(8, cr, "Sí" if s.cerrada else "No", f"{s.etiqueta} cerrada")
        for f in FILAS_IN + FILAS_OUT + FILAS_NETO:
            pr, re_ = rep.proyectado[f.rubro][i], rep.real[f.rubro][i]
            comparar(f.fila, cp, pr, f"{s.etiqueta} {f.rubro} proy")
            comparar(f.fila, cr, re_, f"{s.etiqueta} {f.rubro} real")
            comparar(f.fila, cv, re_ - pr, f"{s.etiqueta} {f.rubro} var")
            comparar(f.fila, 47 + i, rep.arrastre[f.rubro][i], f"{s.etiqueta} {f.rubro} arrastre")
        for fila, nombre in filas_tot.items():
            pr, re_ = totales["proyectado"][nombre][i], totales["real"][nombre][i]
            comparar(fila, cp, pr, f"{s.etiqueta} {nombre} proy")
            comparar(fila, cr, re_, f"{s.etiqueta} {nombre} real")
            comparar(fila, cv, re_ - pr, f"{s.etiqueta} {nombre} var")
        ind = totales["indicadores"]
        for fila, nombre in ((45, "Caja mínima requerida"), (46, "Exceso / (Déficit) vs caja mínima"),
                             (47, "SEMÁFORO DE LIQUIDEZ"), (49, "% Cumplimiento de cobros (Real / Proyectado)"),
                             (50, "% Cumplimiento de pagos (Real / Proyectado)")):
            comparar(fila, cp, ind[nombre][i], f"{s.etiqueta} {nombre}")

    for f in FILAS_IN + FILAS_OUT + FILAS_NETO:
        t = total_13w(rep, f.rubro)
        comparar(f.fila, 43, t["Proyectado"], f"TOTAL 13W {f.rubro} proy")
        comparar(f.fila, 44, t["Real"], f"TOTAL 13W {f.rubro} real")
    for fila in (20, 35, 37, 42):
        t = total_13w(rep, filas_tot[fila])
        comparar(fila, 43, t["Proyectado"], f"TOTAL 13W {filas_tot[fila]} proy")
        comparar(fila, 44, t["Real"], f"TOTAL 13W {filas_tot[fila]} real")
    return difs


def main(ruta: str) -> int:
    wb = carga_excel.abrir(ruta)
    ins = carga_excel.cargar(ruta)
    ins.parametros.regla_cobro_mayor = "excel"   # comparar con la regla que tiene el libro
    rep = calcular(ins)
    difs = verificar_movimientos(wb, rep.movimientos) + verificar_13w(wb, rep)
    print(f"Movimientos calculados: {len(rep.movimientos)}  |  Ancla W01: {ins.parametros.ancla:%d/%m/%Y}")
    if not difs:
        print("OK: el motor reproduce el Excel en MOVIMIENTOS y en el reporte 13W, sin diferencias.")
        return 0
    print(f"{len(difs)} diferencias:")
    for d in difs[:200]:
        print("  " + d)
    return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else "13W - automatizado.xlsx"))
