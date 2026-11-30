"""Reporte rolling de 13 semanas (equivale a la hoja "13W - 2026").

Para cada rubro y semana calcula Proyectado, Real y Variación, el arrastre de
variaciones de semanas cerradas (columnas AU:BG del Excel), saldos de caja,
semáforo y porcentajes de cumplimiento. Todos los montos en miles de USD.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any

from . import calendarios
from .excel import N, igual
from .insumos import Insumos
from .movimientos import construir


@dataclass(frozen=True)
class Fila:
    fila: int          # número de fila en la hoja 13W (para comparar con el Excel)
    rubro: str
    tipo: str          # "in", "out" o "neto"
    fuente: str = "mov"  # mov | desembolsos | nomina | igss | deuda | intereses | mov+leasing


FILAS_IN = [
    Fila(12, "Cobros clientes (Fc emitidas)", "in"),
    Fila(13, "Cobros en factoraje", "in"),
    Fila(14, "Cobro clientes en producción", "in"),
    Fila(15, "Cobro clientes con Potenciales PO", "in"),
    Fila(16, "Producción pendiente de despacho", "in"),
    Fila(17, "Antic/Fact. clientes", "in"),
    Fila(18, "Desembolsos préstamos bancarios", "in", "desembolsos"),
    Fila(19, "(Otros INFLOWS / sin clasificar)", "in"),
]
FILAS_OUT = [
    Fila(23, "Proveedores Fase 2", "out"),
    Fila(24, "Proveedores de servicios", "out"),
    Fila(25, "Pagos proveedores Comerciales", "out"),
    Fila(26, "Proveedores asociados a Potenciales PO", "out"),
    Fila(27, "Nómina", "out", "nomina"),
    Fila(28, "IGSS y cargas sociales", "out", "igss"),
    Fila(29, "Impuestos", "out"),
    Fila(30, "CAPEX", "out"),
    Fila(31, "Deuda financiera", "out", "deuda"),
    Fila(32, "Intereses", "out", "intereses"),
    Fila(33, "Otros gastos operativos", "out", "mov+leasing"),
    Fila(34, "(Otros OUTFLOWS / sin clasificar)", "out"),
]
FILAS_NETO = [
    Fila(39, "Intercos", "neto"),
    Fila(40, "Acciones/Nuevas Financ.", "neto"),
]
TODAS = FILAS_IN + FILAS_OUT + FILAS_NETO

# Rubros de cobro a clientes: si se cobra más de lo proyectado, el excedente se
# presenta como anticipo (regla "anticipo" de Parametros.regla_cobro_mayor).
RUBROS_COBRO = {"Cobros clientes (Fc emitidas)", "Cobros en factoraje", "Cobro clientes en producción",
                "Cobro clientes con Potenciales PO", "Producción pendiente de despacho"}
RUBRO_ANTICIPOS = "Antic/Fact. clientes"


@dataclass
class Semana:
    k: int
    etiqueta: str
    inicio: dt.date
    fin: dt.date
    cerrada: bool = False


@dataclass
class Reporte:
    semanas: list[Semana]
    proyectado: dict[str, list[float]]     # rubro -> 13 valores (incluye arrastre)
    real: dict[str, list[float]]
    arrastre: dict[str, list[float]]
    totales: dict[str, dict[str, list[float]]] = field(default_factory=dict)
    movimientos: list[dict[str, Any]] = field(default_factory=list)


def _sumar(movs, campo, **crit) -> float:
    """SUMIFS(campo, criterios...) sobre la tabla de movimientos."""
    tot = 0.0
    for m in movs:
        if m.get("_error"):
            continue
        if all(igual(m.get(k), v) for k, v in crit.items()):
            v = m.get(campo)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                tot += v
    return tot


def calcular(ins: Insumos) -> Reporte:
    p = ins.parametros
    movs = construir(ins)
    ns = p.n_semanas
    semanas = []
    for k in range(1, ns + 1):
        ini = p.ancla + dt.timedelta(days=7 * (k - 1))
        s = Semana(k, f"W{k:02d}", ini, ini + dt.timedelta(days=6))
        forzado = ins.semana_cerrada_forzada.get(s.etiqueta)
        if forzado:
            s.cerrada = igual(forzado, "Sí")
        else:
            s.cerrada = any(igual(m.get("Semana 13W real"), s.etiqueta) for m in movs if not m.get("_error"))
        semanas.append(s)

    nomina, cargas = (calendarios.nomina_por_semana(ins.planilla) if ins.planilla else ({}, {}))
    leasing = calendarios.leasing_por_semana(ins.leasing) if ins.leasing else {}

    def ponderado(tipo, rubro, campo_sem, sem, filtro=True):
        crit = {"Tipo": tipo, "Rubro efectivo": rubro, campo_sem: sem}
        if filtro:
            crit["Incluir en escenario"] = "SI"
        return crit

    def base(f: Fila, s: Semana) -> float:
        """Proyectado sin arrastre."""
        if f.tipo == "neto":
            return (_sumar(movs, "Monto ponderado", Tipo="Inflows", **{"Rubro efectivo": f.rubro,
                                                                        "Semana 13W proyección": s.etiqueta})
                    - _sumar(movs, "Monto ponderado", Tipo="Outflows", **{"Rubro efectivo": f.rubro,
                                                                           "Semana 13W proyección": s.etiqueta})) / 1000
        tipo = "Inflows" if f.tipo == "in" else "Outflows"
        signo = 1 if f.tipo == "in" else -1
        sem = (s.inicio, s.fin)
        if f.fuente == "desembolsos":
            return calendarios.desembolsos_en(ins.bancos, sem) / 1000 if ins.bancos else 0.0
        if f.fuente == "nomina":
            return -nomina.get(s.inicio, 0.0) / 1000
        if f.fuente == "igss":
            return -cargas.get(s.inicio, 0.0) / 1000
        if f.fuente == "deuda":
            return -calendarios.capital_en(ins.bancos, sem) / 1000 if ins.bancos else 0.0
        if f.fuente == "intereses":
            return -calendarios.intereses_en(ins.bancos, sem) / 1000 if ins.bancos else 0.0
        v = (_sumar(movs, "Monto ponderado", **ponderado(tipo, f.rubro, "Semana 13W proyección", s.etiqueta))
             + _sumar(movs, "Monto a reprogramar", **ponderado(tipo, f.rubro, "Semana 13W vigente", s.etiqueta))
             ) / 1000 * signo
        if f.fuente == "mov+leasing":
            v -= leasing.get(s.inicio, 0.0) / 1000
        return v

    def real(f: Fila, s: Semana) -> float:
        crit = lambda t: {"Tipo": t, "Rubro efectivo": f.rubro, "Semana 13W real": s.etiqueta}  # noqa: E731
        if f.tipo == "neto":
            return (_sumar(movs, "Monto real (USD)", **crit("Inflows"))
                    - _sumar(movs, "Monto real (USD)", **crit("Outflows"))) / 1000
        signo = 1 if f.tipo == "in" else -1
        return signo * _sumar(movs, "Monto real (USD)", **crit("Inflows" if f.tipo == "in" else "Outflows")) / 1000

    def reprogramado(f: Fila, s: Semana) -> float:
        """Lo ya reprogramado por documento no se arrastra dos veces."""
        if f.tipo == "neto":
            return 0.0
        tipo = "Inflows" if f.tipo == "in" else "Outflows"
        signo = 1 if f.tipo == "in" else -1
        return signo * _sumar(movs, "Monto a reprogramar",
                              **ponderado(tipo, f.rubro, "Semana 13W proyección", s.etiqueta)) / 1000

    regla_anticipo = igual(p.regla_cobro_mayor, "anticipo")
    proy = {f.rubro: [] for f in TODAS}
    re = {f.rubro: [] for f in TODAS}
    arr = {f.rubro: [] for f in TODAS}
    for i, s in enumerate(semanas):
        excedente = 0.0   # cobros por encima de lo proyectado en la semana
        for f in TODAS:
            if i == 0 or not semanas[i - 1].cerrada:
                a = 0.0
            else:
                a = proy[f.rubro][i - 1] - re[f.rubro][i - 1] - reprogramado(f, semanas[i - 1])
                if regla_anticipo and (f.rubro in RUBROS_COBRO or f.rubro == RUBRO_ANTICIPOS):
                    a = max(a, 0.0)   # lo cobrado de más no se descuenta de la semana siguiente
            pr = base(f, s) + a
            r = real(f, s)
            if regla_anticipo and f.rubro in RUBROS_COBRO and r > max(pr, 0.0):
                excedente += r - max(pr, 0.0)
                r = max(pr, 0.0)
            if regla_anticipo and f.rubro == RUBRO_ANTICIPOS:
                r += excedente
            arr[f.rubro].append(a)
            proy[f.rubro].append(pr)
            re[f.rubro].append(r)

    rep = Reporte(semanas, proy, re, arr, movimientos=movs)
    _totales(rep, p)
    return rep


def _suma_filas(d: dict[str, list[float]], filas: list[Fila], n: int) -> list[float]:
    return [sum(d[f.rubro][i] for f in filas) for i in range(n)]


def _totales(rep: Reporte, p) -> None:
    n = len(rep.semanas)
    t: dict[str, dict[str, list[float]]] = {}
    for clave, d in (("proyectado", rep.proyectado), ("real", rep.real), ("arrastre", rep.arrastre)):
        tin = _suma_filas(d, FILAS_IN, n)
        tout = _suma_filas(d, FILAS_OUT, n)
        oper = [a + b for a, b in zip(tin, tout)]
        neto = [o + sum(d[f.rubro][i] for f in FILAS_NETO) for i, o in enumerate(oper)]
        t[clave] = {"TOTAL INFLOWS": tin, "TOTAL OUTFLOWS": tout,
                    "FLUJO NETO OPERATIVO": oper, "FLUJO NETO TOTAL": neto}

    ini_p, fin_p, ini_r, fin_r = [], [], [], []
    for i, s in enumerate(rep.semanas):
        if i == 0:
            ip = ir = p.saldo_inicial / 1000
        else:
            ir = fin_r[i - 1]
            ip = fin_r[i - 1] if rep.semanas[i - 1].cerrada else fin_p[i - 1]
        ini_p.append(ip)
        ini_r.append(ir)
        fin_p.append(ip + t["proyectado"]["FLUJO NETO TOTAL"][i])
        fin_r.append(ir + t["real"]["FLUJO NETO TOTAL"][i])
    t["proyectado"]["SALDO INICIAL DE CAJA"] = ini_p
    t["proyectado"]["SALDO FINAL DE CAJA"] = fin_p
    t["real"]["SALDO INICIAL DE CAJA"] = ini_r
    t["real"]["SALDO FINAL DE CAJA"] = fin_r

    caja_min = p.caja_minima / 1000
    t["indicadores"] = {
        "Caja mínima requerida": [caja_min] * n,
        "Exceso / (Déficit) vs caja mínima": [f - caja_min for f in fin_p],
        "SEMÁFORO DE LIQUIDEZ": ["ROJO" if f < caja_min else "AMARILLO" if f < caja_min * p.umbral_amarillo
                                 else "VERDE" for f in fin_p],
        "% Cumplimiento de cobros (Real / Proyectado)": [
            _div(t["real"]["TOTAL INFLOWS"][i], t["proyectado"]["TOTAL INFLOWS"][i]) for i in range(n)],
        "% Cumplimiento de pagos (Real / Proyectado)": [
            _div(t["real"]["TOTAL OUTFLOWS"][i], t["proyectado"]["TOTAL OUTFLOWS"][i]) for i in range(n)],
    }
    rep.totales = t


def _div(a: float, b: float):
    return "" if b == 0 else a / b


def total_13w(rep: Reporte, rubro: str) -> dict[str, float]:
    """Columna TOTAL 13W: proyectado sin arrastres y real."""
    if rubro in rep.proyectado:
        pr, re_, ar = rep.proyectado[rubro], rep.real[rubro], rep.arrastre[rubro]
    else:
        pr = rep.totales["proyectado"][rubro]
        re_ = rep.totales["real"][rubro]
        ar = rep.totales["arrastre"][rubro]
    return {"Proyectado": sum(pr) - sum(ar), "Real": sum(re_)}
