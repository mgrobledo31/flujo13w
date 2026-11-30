"""Funciones que reproducen el comportamiento de Excel que usa el modelo.

El objetivo es que el motor dé exactamente los mismos resultados que el libro,
así que aquí se copian las reglas de Excel tal cual (celdas vacías, fechas,
búsquedas sin distinguir mayúsculas, etc.).
"""
from __future__ import annotations

import calendar
import datetime as dt
from typing import Any

Fecha = dt.date


def vacio(v: Any) -> bool:
    """En Excel una celda vacía y el texto "" se comparan como iguales."""
    return v is None or v == ""


def N(v: Any) -> float:
    """Función N() de Excel: números pasan, todo lo demás vale 0."""
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0


def a_fecha(v: Any) -> Fecha | None:
    if vacio(v):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        # Celda con número de serie de fecha sin formato de fecha
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    raise ValueError(f"No es una fecha: {v!r}")


def DATE(anio: int, mes: int, dia: int) -> Fecha:
    """DATE() de Excel: meses y días fuera de rango se desbordan (DATE(2026,13,0) = 31/12/2026)."""
    anio += (mes - 1) // 12
    mes = (mes - 1) % 12 + 1
    return dt.date(anio, mes, 1) + dt.timedelta(days=dia - 1)


def EOMONTH(f: Fecha, meses: int = 0) -> Fecha:
    return DATE(f.year, f.month + meses + 1, 0)


def EDATE(f: Fecha, meses: int) -> Fecha:
    """EDATE() de Excel: si el día no existe en el mes destino, toma el último día."""
    anio = f.year + (f.month - 1 + meses) // 12
    mes = (f.month - 1 + meses) % 12 + 1
    dia = min(f.day, calendar.monthrange(anio, mes)[1])
    return dt.date(anio, mes, dia)


def lunes(f: Fecha) -> Fecha:
    """f - WEEKDAY(f,3): lunes de la semana de f."""
    return f - dt.timedelta(days=f.weekday())


def isoweeknum(f: Fecha) -> int:
    return f.isocalendar()[1]


def etiqueta_semana(f: Fecha | None, ancla: Fecha, n_semanas: int = 13) -> str:
    """INT((f-ANCLA)/7)+1 → "HIST" (antes de W01), "FUERA" (después de W13) o "Wnn"."""
    if f is None:
        return ""
    k = (f - ancla).days // 7 + 1
    if k < 1:
        return "HIST"
    if k > n_semanas:
        return "FUERA"
    return f"W{k:02d}"


def texto(v: Any) -> str:
    """Cómo Excel convierte un valor a texto al concatenar con &."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "VERDADERO" if v else "FALSO"
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return f"{v:.15g}"
    if isinstance(v, (dt.date, dt.datetime)):
        # Excel concatena el número de serie de la fecha.
        base = dt.date(1899, 12, 30)
        d = v.date() if isinstance(v, dt.datetime) else v
        return str((d - base).days)
    return str(v)


def clave_busqueda(v: Any) -> str:
    """Las búsquedas de Excel (XLOOKUP, COUNTIFS) no distinguen mayúsculas."""
    return texto(v).casefold()


ERRORES = {"#N/A", "#N/D", "#VALUE!", "#VALOR!", "#REF!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!"}


def es_error(v: Any) -> bool:
    """openpyxl lee los errores guardados en celdas como texto ("#N/A")."""
    return isinstance(v, str) and v in ERRORES


def igual(a: Any, b: Any) -> bool:
    """Comparación de texto de Excel (=): no distingue mayúsculas; vacío = ""."""
    if vacio(a) and vacio(b):
        return True
    if isinstance(a, str) and isinstance(b, str):
        return a.casefold() == b.casefold()
    return a == b


BASE_SERIAL = dt.date(1899, 12, 30)


def desde_serial(n: float) -> Fecha:
    return BASE_SERIAL + dt.timedelta(days=int(n))
