"""Lectura del reporte "Antigüedad de pagos (Excel)" de Business Central.

Es el reporte estándar de Microsoft (EXR Aged Acc Payable Excel). Los datos
vienen en la hoja VendorAgingData; las columnas se buscan por nombre, así que
el orden no importa.

Lo que el reporte de BC no trae y se completa aquí:
- Rubro del 13W: sale del catálogo de proveedores (hoy, hoja
  "Base Proveedores (2)" del libro). Si el proveedor no está, el movimiento
  va a "(Otros OUTFLOWS / sin clasificar)" y aparece en Revisión.
- Monto en USD: saldo pendiente convertido con los tipos de cambio.
- Fecha de pago programada: no existe en BC; se usa el vencimiento hasta que
  Tesorería capture una nueva fecha en SEGUIMIENTO.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field

from .excel import a_fecha, vacio
from .insumos import FilaOutflow

HOJA = "VendorAgingData"
REQUERIDAS = ["VendorNumber", "VendorName", "DocumentType", "DocumentNo", "RemainingAmount",
              "CurrencyCode", "DocumentDate", "DueDate"]
RUBROS_OUTFLOWS = {
    "Proveedores Fase 2", "Proveedores de servicios", "Pagos proveedores Comerciales",
    "Proveedores asociados a Potenciales PO", "Nómina", "IGSS y cargas sociales", "Impuestos", "CAPEX",
    "Deuda financiera", "Intereses", "Otros gastos operativos",
}
SIN_CLASIFICAR = "(Otros OUTFLOWS / sin clasificar)"
# El catálogo de proveedores usa nombres que no coinciden con las filas del 13W
EQUIVALENCIAS = {"proveedores comerciales": "Pagos proveedores Comerciales"}


@dataclass
class ResultadoBC:
    filas: list[FilaOutflow] = field(default_factory=list)
    errores: list[str] = field(default_factory=list)
    proveedores_sin_rubro: dict[str, float] = field(default_factory=dict)   # proveedor -> USD
    saldos_a_favor: list[dict] = field(default_factory=list)                # pagos/anticipos sin aplicar
    tipo_cambio_eur: float | None = None


def es_reporte_bc(wb) -> bool:
    return HOJA in wb.sheetnames


def _norm(s) -> str:
    return str(s or "").strip().casefold()


def normalizar_rubro(r) -> str | None:
    if vacio(r):
        return None
    r = EQUIVALENCIAS.get(_norm(r), str(r).strip())
    return r if r in RUBROS_OUTFLOWS else None


def catalogo_desde_libro(wb) -> dict[str, str]:
    """Proveedor -> rubro, de la hoja "Base Proveedores (2)" del libro del modelo."""
    cat = {}
    if "Base Proveedores (2)" in wb.sheetnames:
        for prov, rubro, *_ in wb["Base Proveedores (2)"].iter_rows(min_row=2, values_only=True):
            r = normalizar_rubro(rubro)
            if prov and r:
                cat[_norm(prov)] = r
    return cat


def _eur_desde_hoja_tc(wb) -> float | None:
    """Último tipo EUR→USD (columna Compra) de la hoja TC que trae el reporte."""
    if "TC" not in wb.sheetnames:
        return None
    ult = None
    for fila in wb["TC"].iter_rows(min_row=5, values_only=True):
        if len(fila) > 5 and fila[4] and isinstance(fila[5], (int, float)):
            ult = fila[5]
    return ult


def leer_cxp(wb, tipos_cambio: dict[str, float], catalogo: dict[str, str]) -> ResultadoBC:
    res = ResultadoBC()
    ws = wb[HOJA]
    encab = [c.value for c in ws[1]]
    faltan = [c for c in REQUERIDAS if c not in encab]
    if faltan:
        res.errores.append("Faltan columnas en VendorAgingData: " + ", ".join(faltan))
        return res
    i = {c: encab.index(c) for c in encab if c}

    tc = {k.upper(): v for k, v in tipos_cambio.items()}
    if "EUR" not in tc:
        res.tipo_cambio_eur = _eur_desde_hoja_tc(wb)
        if res.tipo_cambio_eur:
            tc["EUR"] = res.tipo_cambio_eur

    monedas_sin_tc = set()
    for n, fila in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        prov_no, prov = fila[i["VendorNumber"]], fila[i["VendorName"]]
        saldo = fila[i["RemainingAmount"]]
        if vacio(prov_no) or not isinstance(saldo, (int, float)) or saldo == 0:
            continue   # filas de totales o sin saldo
        moneda = str(fila[i["CurrencyCode"]] or "").strip().upper() or "GTQ"
        if moneda not in tc:
            monedas_sin_tc.add(moneda)
            continue
        # En BC el saldo por pagar viene negativo; se proyecta como salida positiva.
        usd = -saldo * tc[moneda]
        prov = str(prov).strip()
        rubro = catalogo.get(_norm(prov))
        if rubro is None:
            res.proveedores_sin_rubro[prov] = res.proveedores_sin_rubro.get(prov, 0.0) + usd
        tipo_doc = str(fila[i["DocumentType"]] or "").strip() or "Sin tipo"
        if saldo > 0:
            res.saldos_a_favor.append({"Proveedor": prov, "Documento": fila[i["DocumentNo"]], "Tipo": tipo_doc,
                                       "Moneda": moneda, "Saldo": saldo, "USD": usd})
        res.filas.append(FilaOutflow(
            fila=n, proveedor=prov, presupuesto=rubro or SIN_CLASIFICAR, categoria=tipo_doc,
            fecha_doc=a_fecha(fila[i["DocumentDate"]]), factura=None, no_doc=fila[i["DocumentNo"]],
            descripcion=None, cliente_po=None, dias_credito=None, fecha_venc=a_fecha(fila[i["DueDate"]]),
            categ_13w=None, proyeccion_usd=usd, fecha_pago=None,
        ))
    if monedas_sin_tc:
        res.errores.append("No hay tipo de cambio para: " + ", ".join(sorted(monedas_sin_tc))
                           + ". Esos documentos no se incluyeron.")
    return res
