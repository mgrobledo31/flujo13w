"""Guarda la programación de pagos de Tesorería entre una carga del ERP y la siguiente.

Por ahora se guarda en un archivo JSON local (carpeta datos/). En el paso 5 se
reemplaza por la base de datos sin cambiar el resto de la app.
"""
from __future__ import annotations

import datetime as dt
import io
import json
from pathlib import Path

from motor.insumos import PagoProgramado

ARCHIVO = Path(__file__).parent / "datos" / "programacion_pagos.json"


def cargar(ruta: Path = ARCHIVO) -> dict[str, dict]:
    if not ruta.exists():
        return {}
    return json.loads(ruta.read_text(encoding="utf-8"))


def guardar(registros: dict[str, dict], ruta: Path = ARCHIVO) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    tmp = ruta.with_suffix(".tmp")
    tmp.write_text(json.dumps(registros, ensure_ascii=False, indent=1, sort_keys=True), encoding="utf-8")
    tmp.replace(ruta)


def registro(proveedor, documento, fecha: dt.date, monto: float | None, usuario: str = "") -> dict:
    return {"proveedor": str(proveedor), "documento": str(documento), "fecha": fecha.isoformat(),
            "monto": monto, "actualizado": dt.datetime.now().isoformat(timespec="seconds"), "usuario": usuario}


def cambios_del_editor(antes, despues, saldos: dict[str, float], sin: str, pasada: str, w01: str
                       ) -> dict[str, tuple[str, float | None]]:
    """Compara la tabla de facturas antes y después de editarla.

    Devuelve {clave: (semana elegida, monto)}. Monto None = saldo completo.
    "Semana pasada" no es una semana elegible: si alguien la escoge, se programa en W01.
    """
    import math

    def vacio(x):
        return x is None or (isinstance(x, float) and math.isnan(x))

    cambios = {}
    for (_, a), (_, d) in zip(antes.iterrows(), despues.iterrows()):
        ma, md = a["Monto a pagar (USD)"], d["Monto a pagar (USD)"]
        monto_cambio = not (vacio(ma) and vacio(md)) and ma != md
        if a["Pagar en"] == d["Pagar en"] and not monto_cambio:
            continue
        opcion = d["Pagar en"]
        if opcion == sin:
            cambios[a["Clave"]] = (sin, None)
            continue
        if opcion == pasada:
            opcion = w01
        saldo = saldos[a["Clave"]]
        monto = None if vacio(md) or abs(md - saldo) < 0.005 else float(md)
        cambios[a["Clave"]] = (opcion, monto)
    return cambios


def para_motor(registros: dict[str, dict]) -> dict[str, PagoProgramado]:
    return {k: PagoProgramado(dt.date.fromisoformat(r["fecha"]), r.get("monto")) for k, r in registros.items()}


def a_excel(registros: dict[str, dict]) -> bytes:
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Programación de pagos"
    ws.append(["Proveedor", "Documento", "Fecha de pago", "Monto a pagar (USD)", "Actualizado", "Usuario"])
    for r in sorted(registros.values(), key=lambda r: (r["fecha"], r["proveedor"])):
        ws.append([r["proveedor"], r["documento"], dt.date.fromisoformat(r["fecha"]), r.get("monto"),
                   r.get("actualizado"), r.get("usuario")])
        ws.cell(ws.max_row, 3).number_format = "dd/mm/yyyy"
        ws.cell(ws.max_row, 4).number_format = "#,##0.00"
    for col, ancho in zip("ABCDEF", (45, 22, 14, 20, 20, 14)):
        ws.column_dimensions[col].width = ancho
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
