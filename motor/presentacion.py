"""Arma las filas del reporte 13W listas para mostrar (web) o exportar (Excel)."""
from __future__ import annotations

import io
from dataclasses import dataclass

from .reporte13w import FILAS_IN, FILAS_NETO, FILAS_OUT, Reporte, total_13w


@dataclass
class FilaVista:
    etiqueta: str
    estilo: str                       # "seccion", "rubro", "total", "saldo", "indicador", "semaforo"
    proy: list = None
    real: list = None
    total_proy: float | None = None
    total_real: float | None = None


def filas(rep: Reporte) -> list[FilaVista]:
    t = rep.totales
    n = len(rep.semanas)

    def rubro(f):
        tot = total_13w(rep, f.rubro)
        return FilaVista(f.rubro, "rubro", rep.proyectado[f.rubro], rep.real[f.rubro],
                         tot["Proyectado"], tot["Real"])

    def total(nombre, estilo="total"):
        tot = total_13w(rep, nombre)
        return FilaVista(nombre, estilo, t["proyectado"][nombre], t["real"][nombre],
                         tot["Proyectado"], tot["Real"])

    ini, fin = "SALDO INICIAL DE CAJA", "SALDO FINAL DE CAJA"
    ind = t["indicadores"]
    out = [FilaVista(ini, "saldo", t["proyectado"][ini], t["real"][ini],
                     t["proyectado"][ini][0], t["real"][ini][0]),
           FilaVista("INFLOWS — ENTRADAS DE EFECTIVO", "seccion")]
    out += [rubro(f) for f in FILAS_IN]
    out.append(total("TOTAL INFLOWS"))
    out.append(FilaVista("OUTFLOWS — SALIDAS DE EFECTIVO", "seccion"))
    out += [rubro(f) for f in FILAS_OUT]
    out.append(total("TOTAL OUTFLOWS"))
    out.append(total("FLUJO NETO OPERATIVO"))
    out += [rubro(f) for f in FILAS_NETO]
    out.append(total("FLUJO NETO TOTAL"))
    out.append(FilaVista(fin, "saldo", t["proyectado"][fin], t["real"][fin],
                         t["proyectado"][fin][-1], t["real"][fin][-1]))
    out.append(FilaVista("Caja mínima requerida", "indicador", ind["Caja mínima requerida"], None,
                         ind["Caja mínima requerida"][0]))
    out.append(FilaVista("Exceso / (Déficit) vs caja mínima", "indicador",
                         ind["Exceso / (Déficit) vs caja mínima"], None,
                         ind["Exceso / (Déficit) vs caja mínima"][-1]))
    out.append(FilaVista("SEMÁFORO DE LIQUIDEZ", "semaforo", ind["SEMÁFORO DE LIQUIDEZ"], None,
                         ind["SEMÁFORO DE LIQUIDEZ"][-1]))
    assert all(f.proy is None or len(f.proy) == n for f in out)
    return out


def numero(v) -> str:
    """Formato contable en miles: 1,234.5 / (1,234.5) / -"""
    if v is None or v == "":
        return ""
    if abs(v) < 0.05:
        return "-"
    s = f"{abs(v):,.1f}"
    return f"({s})" if v < 0 else s


def a_excel(rep: Reporte) -> bytes:
    """Reporte 13W en un archivo Excel (valores, miles de USD)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "13W"
    azul = PatternFill("solid", fgColor="1F3864")
    gris = PatternFill("solid", fgColor="D9E1F2")
    blanco = Font(name="Arial", bold=True, color="FFFFFF")
    normal, negrita = Font(name="Arial"), Font(name="Arial", bold=True)
    fmt = '#,##0.0;(#,##0.0);"-"'

    ws.cell(1, 1, "FLUJO DE CAJA ROLLING 13 SEMANAS — Miles de USD").font = Font(name="Arial", bold=True, size=13)
    ws.cell(4, 1, "CONCEPTO").font = negrita
    for i, s in enumerate(rep.semanas):
        c = 2 + 3 * i
        ws.cell(2, c, s.inicio).number_format = "dd/mm/yyyy"
        ws.cell(3, c, s.etiqueta).font = blanco
        for j, h in enumerate(("Proyectado", "Real", "Variación")):
            ws.cell(3, c + j).fill = azul
            ws.cell(4, c + j, h).font = negrita
            ws.cell(4, c + j).alignment = Alignment(horizontal="center")
    ct = 2 + 3 * len(rep.semanas)
    ws.cell(3, ct, "TOTAL 13W").font = blanco
    for j, h in enumerate(("Proyectado", "Real", "Variación")):
        ws.cell(3, ct + j).fill = azul
        ws.cell(4, ct + j, h).font = negrita

    r = 5
    for f in filas(rep):
        ws.cell(r, 1, f.etiqueta).font = negrita if f.estilo in ("total", "saldo", "seccion") else normal
        if f.estilo == "seccion":
            for c in range(1, ct + 3):
                ws.cell(r, c).fill = gris
        elif f.proy is not None:
            for i in range(len(rep.semanas)):
                c = 2 + 3 * i
                ws.cell(r, c, f.proy[i])
                if f.real is not None:
                    ws.cell(r, c + 1, f.real[i])
                    ws.cell(r, c + 2, f.real[i] - f.proy[i])
            if f.total_proy is not None:
                ws.cell(r, ct, f.total_proy)
            if f.total_real is not None:
                ws.cell(r, ct + 1, f.total_real)
                ws.cell(r, ct + 2, f.total_real - f.total_proy)
            for c in range(2, ct + 3):
                ws.cell(r, c).number_format = fmt
                ws.cell(r, c).font = negrita if f.estilo in ("total", "saldo") else normal
        r += 1
    ws.column_dimensions["A"].width = 42
    ws.freeze_panes = "B5"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
