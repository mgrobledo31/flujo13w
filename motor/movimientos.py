"""Construye la tabla de movimientos (equivale a la hoja MOVIMIENTOS / tblMov).

Cada fila sale de OUTFLOWS (cuentas por pagar), INFLOWS (cartera de clientes)
o de un movimiento nuevo capturado en SEGUIMIENTO. Los ajustes de SEGUIMIENTO
se aplican por Clave = Tipo|Contraparte|Documento.

Los nombres de los campos son los mismos encabezados de tblMov, para poder
comparar columna por columna contra el Excel.
"""
from __future__ import annotations

import datetime as dt
from typing import Any

from .excel import (
    N, a_fecha, clave_busqueda, desde_serial, es_error, etiqueta_semana, igual,
    isoweeknum, texto, vacio,
)
from .insumos import FilaSeguimiento, Insumos

ERROR = "#ERROR"   # marca de fila cuyo documento trae un error de origen (#N/A)

ESTADOS_CERRADOS = ("Cancelado", "Cobrado/Pagado")


def _v(x: Any) -> Any:
    """LET(v, ..., IF(v="", "", v))"""
    return None if vacio(x) else x


def clave_seg(s: FilaSeguimiento) -> str:
    if vacio(s.documento):
        return ""
    return f"{texto(s.tipo)}|{texto(s.contraparte)}|{texto(s.documento)}"


def _cuenta(pares: list[tuple[Any, ...]], criterios: tuple[Any, ...]) -> int:
    """COUNTIFS con igualdad simple (sin comodines), sin distinguir mayúsculas."""
    objetivo = tuple(clave_busqueda(c) for c in criterios)
    return sum(1 for p in pares if tuple(clave_busqueda(x) for x in p) == objetivo)


def seguimiento_nuevos(ins: Insumos) -> list[bool]:
    """Columna ¿Movimiento nuevo? de tblSeg."""
    pares_out = [(o.proveedor, o.no_doc) for o in ins.outflows]
    pares_in = [(i.cliente, i.no_doc) for i in ins.inflows if N(i.importe) != 0 or isinstance(i.importe, str)]
    res = []
    for s in ins.seguimiento:
        if clave_seg(s) == "":
            res.append(False)
        elif igual(s.tipo, "Outflows"):
            res.append(_cuenta(pares_out, (s.contraparte, s.documento)) == 0)
        else:
            res.append(_cuenta(pares_in, (s.contraparte, s.documento)) == 0)
    return res


def _indice_seguimiento(ins: Insumos) -> dict[str, FilaSeguimiento]:
    """XLOOKUP(Clave, tblSeg[Clave], ...): primera coincidencia, sin distinguir mayúsculas."""
    idx: dict[str, FilaSeguimiento] = {}
    for s in ins.seguimiento:
        c = clave_seg(s)
        if c and c.casefold() not in idx:
            idx[c.casefold()] = s
    return idx


def _buscar_tc(moneda: Any, tipos: dict[str, float]) -> Any:
    if vacio(moneda):
        return None
    for m, tc in tipos.items():
        if igual(m, moneda):
            return tc
    return 1.0   # IFERROR(..., 1)


def _buscar_prob(rubro: Any, probs: dict[str, float]) -> float:
    for r, p in probs.items():
        if igual(r, rubro):
            return p
    return 1.0   # IFERROR(..., 1)


def construir(ins: Insumos) -> list[dict[str, Any]]:
    p = ins.parametros
    ancla = p.ancla
    sem = lambda f: etiqueta_semana(f, ancla, p.n_semanas)  # noqa: E731
    seg_idx = _indice_seguimiento(ins)

    # Orden de origen igual que en el Excel: OUT, luego IN (importe ≠ 0), luego SEG nuevos.
    fuentes: list[tuple[str, Any]] = [("OUT", o) for o in ins.outflows]
    fuentes += [("IN", i) for i in ins.inflows
                if not vacio(i.cliente) and (isinstance(i.importe, str) or N(i.importe) != 0)]
    nuevos = seguimiento_nuevos(ins)
    fuentes += [("SEG", s) for s, nuevo in zip(ins.seguimiento, nuevos) if nuevo]

    filas: list[dict[str, Any]] = []
    for n, (origen, src) in enumerate(fuentes, start=1):
        m: dict[str, Any] = {"Origen": origen, "Fila origen": src.fila}

        if origen == "OUT":
            m["Tipo"] = "Outflows"
            m["Rubro"] = "CAPEX" if igual(src.categ_13w, "CAPEX") else _v(src.presupuesto)
            m["Contraparte"] = _v(src.proveedor)
            m["Documento"] = _v(src.no_doc)
            m["Fecha original"] = _v(src.fecha_doc)
            m["Fecha vencimiento"] = _v(src.fecha_venc)
            m["Monto pronosticado (USD)"] = N(src.proyeccion_usd)
            m["Subrubro"] = _v(src.categoria)
            m["Factura"] = _v(src.factura)
            m["PO"] = _v(src.cliente_po)
            m["Días crédito"] = _v(src.dias_credito)
            m["Moneda"] = "USD"
            m["Monto original"] = None
            nueva_erp = _v(src.fecha_pago)
            comentario_erp = _v(src.descripcion)
        elif origen == "IN":
            m["Tipo"] = "Inflows"
            m["Rubro"] = p.rubro_inflows
            m["Contraparte"] = _v(src.cliente)
            m["Documento"] = _v(src.no_doc)
            m["Fecha original"] = _v(src.fecha_registro)
            m["Fecha vencimiento"] = _v(src.fecha_venc)
            m["Subrubro"] = _v(src.tipo_doc)
            m["Factura"] = _v(src.numero_dte)
            m["PO"] = None
            m["Días crédito"] = _v(src.dias_credito)
            m["Moneda"] = _v(src.moneda)
            m["Monto original"] = _v(src.importe)
            # INDEX(K)+MAX(N(INDEX(L)),0): vencimiento + días vencidos
            base = a_fecha(src.fecha_venc)
            dias = max(N(src.dias_vencidos), 0)
            nueva_erp = (base + dt.timedelta(days=int(dias))) if base else desde_serial(dias)
            comentario_erp = _v(src.descripcion)
        else:  # SEG: movimiento nuevo que no viene del ERP
            m["Tipo"] = _v(src.tipo)
            m["Rubro"] = _v(src.rubro_nuevo)
            m["Contraparte"] = _v(src.contraparte)
            m["Documento"] = _v(src.documento)
            f = src.nueva_fecha if not vacio(src.nueva_fecha) else _v(src.fecha_real)
            m["Fecha original"] = f
            m["Fecha vencimiento"] = f
            m["Monto pronosticado (USD)"] = N(src.monto_pronosticado_nuevo)
            m["Subrubro"] = m["Factura"] = m["PO"] = m["Días crédito"] = None
            m["Moneda"] = "USD"
            m["Monto original"] = None
            nueva_erp = f
            comentario_erp = None

        for k in ("Fecha original", "Fecha vencimiento"):
            m[k] = a_fecha(m[k])

        m["ID"] = None if m["Fecha original"] is None else n
        m["Semana original"] = isoweeknum(m["Fecha original"]) if m["Fecha original"] else None

        # Tipo de cambio y monto en moneda de reporte
        m["Tipo de cambio"] = _buscar_tc(m["Moneda"], p.tipos_cambio)
        if origen == "IN":
            mo, tc = m["Monto original"], m["Tipo de cambio"]
            m["Monto pronosticado (USD)"] = (N(mo) * N(tc)) if (mo is not None and tc is not None) else ERROR

        # Clave y ajustes de SEGUIMIENTO
        error_doc = es_error(m["Documento"])
        m["Clave"] = ERROR if error_doc else f"{texto(m['Tipo'])}|{texto(m['Contraparte'])}|{texto(m['Documento'])}"
        if error_doc:
            # En el Excel toda la cadena de fórmulas de la fila queda en error y
            # ningún SUMIFS / COUNTIFS la toma en cuenta.
            m.update({"_error": True})
            filas.append(m)
            continue
        s = seg_idx.get(m["Clave"].casefold())
        g = (lambda attr: _v(getattr(s, attr)) if s else None)  # noqa: E731

        # Programación de pagos de Tesorería: qué facturas de proveedor se pagan, cuándo y cuánto
        m["Saldo pendiente (USD)"] = m["Monto pronosticado (USD)"]
        if origen == "OUT":
            prog = ins.programacion_pagos.get(m["Clave"].casefold())
            if prog is not None:
                nueva_erp = prog.fecha
                if prog.monto is not None:
                    m["Monto pronosticado (USD)"] = prog.monto
                m["Programado"] = "Sí"
                m["_programado_app"] = True
            else:
                m["Programado"] = "Sí" if nueva_erp is not None else "No"

        m["Monto real (USD)"] = g("monto_real")
        m["Estado"] = g("estado") or "Vigente"
        nf = g("nueva_fecha")
        m["Nueva fecha"] = a_fecha(nf if nf is not None else nueva_erp)
        m["Probabilidad"] = g("probabilidad")
        m["Responsable"] = g("responsable")
        m["Comentario / soporte"] = g("comentario") or comentario_erp
        m["Factoraje"] = g("factoraje") or "No"
        m["Fecha desembolso factor"] = a_fecha(g("fecha_desembolso_factor"))
        m["Fecha real"] = a_fecha(g("fecha_real"))
        m["Tratamiento diferencia"] = g("tratamiento")
        m["ID origen"] = g("id_origen")

        pron, real = m["Monto pronosticado (USD)"], m["Monto real (USD)"]
        m["Diferencia (USD)"] = None if (real is None or pron is None) else N(real) - N(pron)
        m["Semana reprogramada"] = isoweeknum(m["Nueva fecha"]) if m["Nueva fecha"] else None
        if igual(m["Estado"], "Cancelado"):
            m["Monto vigente (USD)"] = 0.0
        elif igual(m["Estado"], "Parcial"):
            m["Monto vigente (USD)"] = max(0.0, N(pron) - N(real))
        else:
            m["Monto vigente (USD)"] = N(pron)

        # Cascada de fechas: factor → vencimiento + buffer → documento + días crédito + buffer
        buffer = dt.timedelta(days=p.dias_buffer)
        if igual(m["Factoraje"], "Sí") and m["Fecha desembolso factor"]:
            fe = m["Fecha desembolso factor"]
        elif m["Fecha vencimiento"]:
            fe = m["Fecha vencimiento"] + buffer
        elif m["Fecha original"]:
            fe = m["Fecha original"] + dt.timedelta(days=int(N(m["Días crédito"]))) + buffer
        else:
            fe = None
        m["Fecha esperada original"] = fe
        m["Fecha esperada vigente"] = None if fe is None else (m["Nueva fecha"] or fe)
        m["Semana 13W original"] = sem(fe)
        m["Semana 13W vigente"] = sem(m["Fecha esperada vigente"])

        sin_id = m["ID"] is None
        m["Monto moneda reporte"] = 0.0 if sin_id else (
            N(m["Monto original"]) * (1.0 if m["Tipo de cambio"] is None else N(m["Tipo de cambio"]))
            if m["Monto original"] is not None else N(pron))
        if sin_id:
            prob = None
        elif m["Probabilidad"] is not None:
            prob = m["Probabilidad"]
        else:
            prob = _buscar_prob(m["Rubro"], p.prob_por_rubro)
        m["Probabilidad efectiva"] = prob
        pe = N(prob)
        m["Certeza"] = None if sin_id else (
            "Confirmado" if pe >= 0.9 else "Probable" if pe >= 0.7 else "Potencial" if pe >= 0.5 else "Descartado")
        cancelado = igual(m["Estado"], "Cancelado") or igual(m["Tratamiento diferencia"], "Cancelar")
        m["Monto ponderado"] = 0.0 if (sin_id or cancelado) else N(m["Monto moneda reporte"]) * pe
        if sin_id:
            m["Incluir en escenario"] = None
        elif pe < 0.5:
            m["Incluir en escenario"] = "NO"
        elif igual(p.escenario, "Forecast"):
            m["Incluir en escenario"] = "SI"
        else:
            m["Incluir en escenario"] = "SI" if pe >= p.prob_min_base else "NO"
        if (m.get("Programado") == "No" and igual(p.cxp_sin_programar, "excluir")
                and m["Incluir en escenario"] == "SI"):
            m["Incluir en escenario"] = "NO"   # factura de proveedor que Tesorería no ha programado
        m["Rubro efectivo"] = None if sin_id else (
            "Cobros en factoraje" if igual(m["Factoraje"], "Sí") and igual(m["Tipo"], "Inflows") else m["Rubro"])
        if sin_id:
            m["Realizado"] = None
        elif N(real) == 0:
            m["Realizado"] = "No"
        else:
            m["Realizado"] = "Sí" if N(real) >= N(m["Monto moneda reporte"]) * 0.999 else "Parcial"
        m["Semana 13W real"] = sem(m["Fecha real"])
        m["Monto pendiente"] = 0.0 if sin_id else max(0.0, N(m["Monto moneda reporte"]) - N(real))

        # Semana en la que se proyecta: lo vencido sin real ni cierre entra a W01
        if sin_id:
            m["Semana 13W proyección"] = None
        else:
            if m.get("_programado_app"):
                # La semana que eligió Tesorería manda, venza cuando venza la factura
                base = m["Semana 13W vigente"]
            else:
                base = (m["Semana 13W vigente"] if m["Semana 13W original"] in ("HIST", "FUERA")
                        else m["Semana 13W original"])
            if (base == "HIST" and m["Fecha real"] is None
                    and not any(igual(m["Estado"], e) for e in ESTADOS_CERRADOS)):
                base = "W01"
            m["Semana 13W proyección"] = base or None

        if not igual(m["Tratamiento diferencia"], "Reprogramar"):
            m["Monto a reprogramar"] = 0.0
        elif (m["Semana 13W vigente"] or "") == (m["Semana 13W proyección"] or ""):
            m["Monto a reprogramar"] = 0.0
        else:
            m["Monto a reprogramar"] = N(m["Monto pendiente"]) * pe

        m["Pendiente semana pasada"] = None if sin_id else (
            "Sí" if m["Semana 13W vigente"] == "HIST" and m["Semana 13W proyección"] == "W01" else "No")
        filas.append(m)

    _alertas(filas)
    return filas


def _alertas(filas: list[dict[str, Any]]) -> None:
    claves: dict[tuple[str, str, str], int] = {}
    for m in filas:
        if m.get("_error"):
            continue
        k = (clave_busqueda(m["Documento"]), clave_busqueda(m["Contraparte"]), clave_busqueda(m["Tipo"]))
        claves[k] = claves.get(k, 0) + 1
    for m in filas:
        if m.get("_error"):
            m["Alerta duplicado"] = "DOC CON ERROR"
            continue
        if m["ID"] is None:
            m["Alerta duplicado"] = m["Alertas integridad"] = None
            continue
        if m["Documento"] is None:
            m["Alerta duplicado"] = "SIN DOCUMENTO"
        else:
            k = (clave_busqueda(m["Documento"]), clave_busqueda(m["Contraparte"]), clave_busqueda(m["Tipo"]))
            m["Alerta duplicado"] = "DUPLICADO" if claves[k] > 1 else None
        a = []
        if m["Fecha esperada original"] is None:
            a.append("SIN-FECHA")
        if m["Rubro"] is None:
            a.append("SIN-RUBRO")
        if m["Semana 13W original"] == "FUERA":
            a.append("FUERA-13W")
        if m["Semana 13W original"] == "HIST":
            a.append("VENCIDO")
        real = N(m["Monto real (USD)"])
        if real > N(m["Monto moneda reporte"]) * 1.001:
            a.append("REAL>PROY")
        if real > 0 and m["Fecha real"] is None:
            a.append("REAL-SIN-FECHA")
        if m["Responsable"] is None:
            a.append("SIN-RESPONSABLE")
        m["Alertas integridad"] = " ".join(a) or None
