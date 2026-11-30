"""Lee los insumos desde el libro de Excel actual (13W - automatizado.xlsx).

Sirve para dos cosas: comparar el motor contra el Excel mientras corren en
paralelo, y migrar los datos de captura (SEGUIMIENTO, planilla, préstamos,
leasing) a la app la primera vez.
"""
from __future__ import annotations

import warnings

import openpyxl
from openpyxl.utils import column_index_from_string as col

from .excel import a_fecha, vacio
from .insumos import (
    Bancos, ContratoLeasing, FilaInflow, FilaOutflow, FilaSeguimiento, Insumos, Leasing, MesPlanilla,
    Parametros, Planilla, Prestamo,
)

HOJA_IN = "INFLOWS "   # el nombre de la hoja en el libro lleva un espacio al final


def abrir(ruta: str):
    """Abre el libro con los valores calculados que Excel guardó (no las fórmulas)."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return openpyxl.load_workbook(ruta, data_only=True)


def _celda(ws, ref):
    return ws[ref].value


def parametros(wb) -> Parametros:
    ws = wb["PARAMETROS"]
    tipos = {}
    for r in range(21, 25):
        m, tc = ws.cell(r, 2).value, ws.cell(r, 3).value
        if not vacio(m):
            tipos[m] = tc
    probs = {}
    for r in range(29, 50):
        rub, pr = ws.cell(r, 2).value, ws.cell(r, 4).value
        if not vacio(rub):
            probs[rub] = pr
    return Parametros(
        ancla=a_fecha(_celda(ws, "C7")),
        escenario=_celda(ws, "C9"),
        prob_min_base=_celda(ws, "C10"),
        dias_buffer=int(_celda(ws, "C12") or 0),
        saldo_inicial=_celda(ws, "C13") or 0,
        caja_minima=_celda(ws, "C14") or 0,
        umbral_amarillo=_celda(ws, "C15"),
        rubro_inflows=_celda(ws, "C54"),
        tipos_cambio=tipos,
        prob_por_rubro=probs,
    )


# Encabezados que el modelo espera en cada columna (fila 1). Si el reporte del
# ERP cambia de orden, la carga se rechaza en lugar de calcular mal.
COLUMNAS_OUTFLOWS = {
    "B": "Proveedor", "L": "Presupuesto", "M": "Categoria", "AQ": "Fecha Doc.", "AS": "Serie Doc.",
    "AT": "No. Doc", "AU": "Descripción Doc.", "AV": "Cliente/PO Venta", "DY": "Días Cred Factura",
    "DZ": "Fecha Venc.", "EK": "Categ. 13W", "ER": "Proyeccion Pago US$", "ES": "Fecha Pago",
}
COLUMNAS_INFLOWS = {
    "B": "Nombre", "C": "Fecha registro", "D": "Tipo documento", "E": "No. Documento", "F": "Número DTE",
    "G": "Descripción", "H": "Moneda", "I": "Importe", "J": "Días crédito", "K": "Fecha vencimiento",
    "L": "Días vencidos",
}


def validar_encabezados(ws, esperadas: dict[str, str]) -> list[str]:
    """Lista de problemas de columnas (vacía si el archivo tiene el formato esperado)."""
    errores = []
    for letra, nombre in esperadas.items():
        real = ws.cell(1, col(letra)).value
        if str(real or "").strip().casefold() != nombre.casefold():
            errores.append(f"Columna {letra}: se esperaba '{nombre}' y viene '{real or '(vacía)'}'")
    return errores


def outflows(wb) -> list[FilaOutflow]:
    return outflows_de_hoja(wb["OUTFLOWS"])


def outflows_de_hoja(ws) -> list[FilaOutflow]:
    # N_OUT = COUNTA(OUTFLOWS!B2:B5000); el Excel toma las filas 2..N_OUT+1 en orden
    n_out = sum(1 for r in range(2, 5001) if not vacio(ws.cell(r, 2).value))
    g = lambda r, c: ws.cell(r, col(c)).value  # noqa: E731
    return [FilaOutflow(
        fila=r, proveedor=g(r, "B"), presupuesto=g(r, "L"), categoria=g(r, "M"), fecha_doc=g(r, "AQ"),
        factura=g(r, "AS"), no_doc=g(r, "AT"), descripcion=g(r, "AU"), cliente_po=g(r, "AV"),
        dias_credito=g(r, "DY"), fecha_venc=g(r, "DZ"), categ_13w=g(r, "EK"),
        proyeccion_usd=g(r, "ER"), fecha_pago=g(r, "ES"),
    ) for r in range(2, n_out + 2)]


def inflows(wb) -> list[FilaInflow]:
    return inflows_de_hoja(wb[HOJA_IN])


def inflows_de_hoja(ws) -> list[FilaInflow]:
    g = lambda r, c: ws.cell(r, col(c)).value  # noqa: E731
    return [FilaInflow(
        fila=r, cliente=g(r, "B"), fecha_registro=g(r, "C"), tipo_doc=g(r, "D"), no_doc=g(r, "E"),
        numero_dte=g(r, "F"), descripcion=g(r, "G"), moneda=g(r, "H"), importe=g(r, "I"),
        dias_credito=g(r, "J"), fecha_venc=g(r, "K"), dias_vencidos=g(r, "L"),
    ) for r in range(2, min(ws.max_row, 5000) + 1)]


def seguimiento(wb) -> list[FilaSeguimiento]:
    ws = wb["SEGUIMIENTO"]
    ref = ws.tables["tblSeg"].ref            # p. ej. A3:R4
    ini, fin = ref.split(":")
    r0 = int("".join(ch for ch in ini if ch.isdigit())) + 1
    r1 = int("".join(ch for ch in fin if ch.isdigit()))
    campos = ["tipo", "contraparte", "documento", "estado", "nueva_fecha", "probabilidad", "monto_real",
              "fecha_real", "tratamiento", "id_origen", "factoraje", "fecha_desembolso_factor",
              "responsable", "comentario", "rubro_nuevo", "monto_pronosticado_nuevo"]
    filas = []
    for r in range(r0, r1 + 1):
        vals = {c: ws.cell(r, 2 + i).value for i, c in enumerate(campos)}   # columnas B..Q
        filas.append(FilaSeguimiento(fila=r - r0 + 1, **vals))
    return filas


def planilla(wb) -> Planilla:
    ws = wb["SUELDOS Y SALARIOS"]
    v = lambda r, c: ws.cell(r, col(c)).value  # noqa: E731
    adm = [MesPlanilla(a_fecha(v(r, "A")), v(r, "B") or 0, v(r, "C") or 0, 0.0, v(r, "D") or 0, v(r, "J"))
           for r in range(4, 18) if v(r, "A")]
    ope = [MesPlanilla(a_fecha(v(r, "A")), v(r, "B") or 0, v(r, "C") or 0, v(r, "D") or 0, v(r, "E") or 0,
                       v(r, "J")) for r in range(22, 36) if v(r, "A")]
    ext = [v(r, "K") or 0 for r in range(38, 43)]
    semanas = [r for r in range(54, 200) if a_fecha_segura(v(r, "A"))]
    return Planilla(adm, ope, ext, pct_operativa_quincena=v(48, "C"), tc_igss=v(8, "N"),
                    desfase_igss_meses=int(v(9, "N")), primera_semana=a_fecha(v(54, "A")),
                    n_semanas_tabla=len(semanas))


def a_fecha_segura(x):
    try:
        return a_fecha(x)
    except ValueError:
        return None


def bancos(wb) -> Bancos:
    ws = wb["PROY. BANCOS DIC26-2027"]
    v = lambda r, c: ws.cell(r, col(c)).value  # noqa: E731
    prest = [Prestamo(v(r, "A"), a_fecha(v(r, "I")), v(r, "J"), v(r, "D") or 0) for r in range(13, 19)]
    meses_cols = [chr(c) for c in range(ord("C"), ord("O") + 1)]
    return Bancos(
        prestamos=prest,
        desembolsos=[(a_fecha(v(88, "S")), v(89, "S") or 0), (a_fecha(v(90, "S")), v(91, "S") or 0),
                     (a_fecha(v(18, "C")), v(92, "S") or 0)],
        meses=[a_fecha(v(78, c)) for c in meses_cols],
        intereses=[[v(r, c) or 0 for c in meses_cols] for r in range(79, 85)],
        comisiones=[v(72, c) or 0 for c in meses_cols],
        banco_paga_dia_1=v(6, "A"),
        mes_previo=a_fecha(v(78, "S")),
        intereses_mes_previo=[v(r, "S") or 0 for r in range(79, 85)],
        comision_mes_previo=v(85, "S") or 0,
    )


def leasing(wb) -> Leasing:
    ws = wb["Leasing"]
    contratos = [ContratoLeasing(ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 3).value,
                                 ws.cell(r, 4).value or 0)
                 for r in range(2, 8) if not vacio(ws.cell(r, 2).value)]
    return Leasing(contratos, a_fecha(ws["B10"].value), a_fecha(ws["D10"].value))


def cargar(ruta: str) -> Insumos:
    wb = abrir(ruta)
    return Insumos(
        parametros=parametros(wb), outflows=outflows(wb), inflows=inflows(wb),
        seguimiento=seguimiento(wb), planilla=planilla(wb), bancos=bancos(wb), leasing=leasing(wb),
    )
