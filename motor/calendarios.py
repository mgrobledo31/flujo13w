"""Fuentes fuera del ERP: planilla, préstamos bancarios y leasing.

Cada función devuelve un diccionario {lunes de la semana: monto USD}, que el
reporte 13W suma en la fila del rubro que corresponde.
"""
from __future__ import annotations

import datetime as dt
from collections import defaultdict

from .excel import DATE, EDATE, EOMONTH, igual, lunes
from .insumos import Bancos, Leasing, Planilla

Semana = tuple[dt.date, dt.date]   # (lunes, domingo)


def _en(f: dt.date, sem: Semana) -> bool:
    return sem[0] <= f <= sem[1]


def semanas_planilla(pl: Planilla) -> list[dict]:
    """Tabla semanal tblPagosSalarios (hoja SUELDOS Y SALARIOS, filas 54+)."""
    adm, ope = pl.administrativa, pl.operativa
    inicio = pl.primera_semana or lunes(min(adm[0].mes, ope[0].mes))
    ext = sum(pl.extranjeros_usd)
    pct = pl.pct_operativa_quincena
    filas = []
    for i in range(pl.n_semanas_tabla):
        a = inicio + dt.timedelta(days=7 * i)
        b = a + dt.timedelta(days=6)
        s = (a, b)
        e = sum(m.ordinario + m.b37 for m in adm if _en(EOMONTH(m.mes), s))
        f = sum(m.ordinario + m.b37 for m in ope if _en(DATE(m.mes.year, m.mes.month, 15), s)) * pct
        g = sum((m.ordinario + m.b37) * (1 - pct) + m.extras for m in ope if _en(EOMONTH(m.mes), s))
        h = e + f + g
        # XLOOKUP(fin semana, meses, TC, TC primer mes, -1): último mes <= fin de semana
        previos = [m for m in adm if m.mes <= b]
        tc = max(previos, key=lambda m: m.mes).tc if previos else adm[0].tc
        j = h / tc
        k = sum(1 for m in adm if _en(EOMONTH(m.mes), s)) * ext
        bono = lambda m: m.mes.month in (12, 7) and _en(DATE(m.mes.year, m.mes.month, 1), s)  # noqa: E731
        l_ = sum(1 for m in adm if bono(m)) * ext
        igss_fecha = lambda m: DATE(m.mes.year, m.mes.month + pl.desfase_igss_meses, 15)  # noqa: E731
        n = (sum(m.igss for m in adm if _en(igss_fecha(m), s))
             + sum(m.igss for m in ope if _en(igss_fecha(m), s))) / pl.tc_igss
        o = (sum((m.ordinario + m.b37) / m.tc for m in adm if bono(m))
             + sum((m.ordinario + m.b37 + m.extras) / m.tc for m in ope if bono(m)))
        filas.append({
            "Inicio semana": a, "Fin semana": b,
            "Administrativa - Ordinario y B, 37-2001": e,
            "Operativa - 50% Ordinario y B, 37-2001": f,
            "Operativa - 50% restante + Extras": g,
            "Total (GTQ)": h, "TC": tc, "Salarios locales (USD)": j,
            "Extranjeros - Salario (USD)": k,
            "Extranjeros - Aguinaldo y Bono 14 (USD)": l_,
            "Total (USD)": j + k,
            "IGSS Adm. + Oper. (USD)": n,
            "Aguinaldo y Bono 14 Adm. + Oper. (USD)": o,
            "Cargas sociales total (USD)": n + o + l_,
        })
    return filas


def nomina_por_semana(pl: Planilla) -> tuple[dict[dt.date, float], dict[dt.date, float]]:
    """(Nómina, IGSS y cargas sociales) por lunes de semana."""
    nom, cargas = defaultdict(float), defaultdict(float)
    for f in semanas_planilla(pl):
        nom[f["Inicio semana"]] += f["Total (USD)"]
        cargas[f["Inicio semana"]] += f["Cargas sociales total (USD)"]
    return nom, cargas


def desembolsos_en(b: Bancos, sem: Semana) -> float:
    return sum(monto for fecha, monto in b.desembolsos if fecha and _en(fecha, sem))


def capital_en(b: Bancos, sem: Semana) -> float:
    """Pago de capital: préstamos que NO renuevan y vencen en la semana."""
    return sum(p.saldo for p in b.prestamos
               if igual(p.renueva, "NO") and p.fecha_vencimiento and _en(p.fecha_vencimiento, sem))


def _fecha_pago_interes(banco: str, mes: dt.date, banco_dia_1: str) -> dt.date:
    if igual(banco, banco_dia_1):
        return DATE(mes.year, mes.month + 1, 1)
    return EOMONTH(mes)


def intereses_en(b: Bancos, sem: Semana) -> float:
    """Intereses (fin de mes, o día 1 del mes siguiente para un banco) + comisiones (fin de mes)."""
    total = 0.0
    for i, p in enumerate(b.prestamos):
        for j, mes in enumerate(b.meses):
            if _en(_fecha_pago_interes(p.banco, mes, b.banco_paga_dia_1), sem):
                total += b.intereses[i][j]
    for j, mes in enumerate(b.meses):
        if _en(EOMONTH(mes), sem):
            total += b.comisiones[j]
    if b.mes_previo:
        for i, p in enumerate(b.prestamos):
            if _en(_fecha_pago_interes(p.banco, b.mes_previo, b.banco_paga_dia_1), sem):
                total += b.intereses_mes_previo[i]
        if _en(EOMONTH(b.mes_previo), sem):
            total += b.comision_mes_previo
    return total


def leasing_por_semana(le: Leasing) -> dict[dt.date, float]:
    """Hoja Leasing, fila 21: cuotas por lunes de semana."""
    res: dict[dt.date, float] = defaultdict(float)
    mon = lunes(le.fecha_inicio)
    while mon <= le.fecha_fin:
        fin = mon + dt.timedelta(days=6)
        for c in le.contratos:
            p = DATE(fin.year, fin.month, int(c.dia_pago))
            pago = EDATE(p, -1) if p > fin else p
            if pago >= mon and pago >= le.fecha_inicio and pago <= le.fecha_fin:
                res[mon] += c.cuota
        mon += dt.timedelta(days=7)
    return res
