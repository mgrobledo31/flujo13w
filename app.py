"""App web del flujo de caja rolling 13 semanas (primera versión).

Ejecutar:  streamlit run app.py
"""
from __future__ import annotations

import datetime as dt
import html
import io

import altair as alt
import pandas as pd
import streamlit as st

import programacion
from motor import carga_bc, carga_excel
from motor.excel import etiqueta_semana, lunes
from motor.presentacion import a_excel, filas, numero
from motor.reporte13w import calcular

st.set_page_config(page_title="Flujo de caja 13W", page_icon="💵", layout="wide")

CSS = """
<style>
.block-container {padding-top: 3.5rem;}
.t13w-wrap {overflow-x: auto; border: 1px solid #d0d7e2; border-radius: 6px;}
table.t13w {border-collapse: collapse; font-size: 12.5px; font-variant-numeric: tabular-nums; width: max-content;}
table.t13w th, table.t13w td {padding: 4px 8px; white-space: nowrap;}
table.t13w td.n {text-align: right; min-width: 62px;}
table.t13w thead th {background: #1F3864; color: #fff; text-align: center; position: sticky; top: 0;}
table.t13w thead tr.sub th {background: #D9E1F2; color: #1F3864; font-weight: 600;}
table.t13w thead th.fecha {background: #fff; color: #1F3864; font-weight: 700;}
table.t13w .c {position: sticky; left: 0; background: #fff; min-width: 270px; text-align: left; z-index: 1;}
table.t13w thead .c {background: #1F3864; z-index: 2;}
table.t13w tr.seccion td {background: #D9E1F2; color: #1F3864; font-weight: 700; font-size: 11.5px;}
table.t13w tr.total td, table.t13w tr.saldo td {font-weight: 700; border-top: 1px solid #1F3864;}
table.t13w tr.saldo td {background: #EEF2F9;}
table.t13w tr.saldo td.c {background: #EEF2F9;}
table.t13w tr.rubro td.c {padding-left: 18px;}
table.t13w td.sep, table.t13w th.sep {border-left: 2px solid #9fb0cc;}
table.t13w td.neg {color: #B42318;}
table.t13w td.vacio {color: #9aa4b2;}
.sem {display:inline-block; padding: 1px 8px; border-radius: 10px; font-size: 11px; font-weight: 700; color: #fff;}
.sem.VERDE {background:#1E7B4B;} .sem.AMARILLO {background:#B7791F;} .sem.ROJO {background:#B42318;}
</style>
"""


@st.cache_data(show_spinner="Leyendo el libro…")
def leer_modelo(contenido: bytes):
    wb = carga_excel.abrir(io.BytesIO(contenido))
    return carga_bc.catalogo_desde_libro(wb), carga_excel.Insumos(
        parametros=carga_excel.parametros(wb), outflows=carga_excel.outflows(wb),
        inflows=carga_excel.inflows(wb), seguimiento=carga_excel.seguimiento(wb),
        planilla=carga_excel.planilla(wb), bancos=carga_excel.bancos(wb), leasing=carga_excel.leasing(wb),
    )


@st.cache_data(show_spinner="Leyendo el reporte del ERP…")
def leer_erp(contenido: bytes, tipo: str, tipos_cambio: dict, catalogo: dict):
    """Devuelve (filas, errores, info_bc). Reconoce el reporte de Business Central por su hoja de datos."""
    wb = carga_excel.abrir(io.BytesIO(contenido))
    if tipo == "out" and carga_bc.es_reporte_bc(wb):
        r = carga_bc.leer_cxp(wb, tipos_cambio, catalogo)
        return (r.filas or None), r.errores, r
    nombre = "OUTFLOWS" if tipo == "out" else carga_excel.HOJA_IN
    ws = wb[nombre] if nombre in wb.sheetnames else wb.worksheets[0]
    esperadas = carga_excel.COLUMNAS_OUTFLOWS if tipo == "out" else carga_excel.COLUMNAS_INFLOWS
    errores = carga_excel.validar_encabezados(ws, esperadas)
    if errores:
        return None, errores, None
    filas_ = carga_excel.outflows_de_hoja(ws) if tipo == "out" else carga_excel.inflows_de_hoja(ws)
    return filas_, [], None


def tabla_html(rep) -> str:
    sem = rep.semanas
    h = ['<div class="t13w-wrap"><table class="t13w"><thead>']
    h.append('<tr><th class="c fecha"></th>' + "".join(
        f'<th class="fecha sep" colspan="3">{s.inicio:%d/%m/%Y}</th>' for s in sem) + '<th class="fecha sep" colspan="3"></th></tr>')
    h.append('<tr><th class="c">Miles de USD</th>' + "".join(
        f'<th class="sep" colspan="3">{s.etiqueta} · ISO {s.inicio.isocalendar()[1]}'
        f'{" · cerrada" if s.cerrada else ""}</th>' for s in sem) + '<th class="sep" colspan="3">TOTAL 13W</th></tr>')
    h.append('<tr class="sub"><th class="c">CONCEPTO</th>' + "".join(
        '<th class="sep">Proyectado</th><th>Real</th><th>Variación</th>' for _ in range(len(sem) + 1)) + "</tr>")
    h.append("</thead><tbody>")

    def celda(v, extra="", sin_dato=False):
        if sin_dato:
            return f'<td class="n vacio {extra}">·</td>'
        neg = " neg" if isinstance(v, (int, float)) and v < -0.05 else ""
        return f'<td class="n{neg} {extra}">{numero(v)}</td>'

    for f in filas(rep):
        etq = html.escape(f.etiqueta)
        if f.estilo == "seccion":
            h.append(f'<tr class="seccion"><td class="c">{etq}</td><td colspan="{3 * (len(sem) + 1)}"></td></tr>')
            continue
        fila = [f'<tr class="{f.estilo}"><td class="c">{etq}</td>']
        for i, s in enumerate(sem):
            if f.estilo == "semaforo":
                fila.append(f'<td class="n sep"><span class="sem {f.proy[i]}">{f.proy[i]}</span></td><td></td><td></td>')
                continue
            fila.append(celda(f.proy[i], "sep"))
            if f.real is None:
                fila.append("<td></td><td></td>")
            else:
                # Sin reales capturados la semana no tiene Real ni Variación que mostrar
                if f.etiqueta == "SALDO INICIAL DE CAJA":
                    sin = not (i == 0 or sem[i - 1].cerrada)
                else:
                    sin = not s.cerrada
                fila.append(celda(f.real[i], sin_dato=sin))
                fila.append(celda(f.real[i] - f.proy[i], sin_dato=sin))
        if f.estilo == "semaforo":
            fila.append(f'<td class="n sep"><span class="sem {f.total_proy}">{f.total_proy}</span></td><td></td><td></td>')
        else:
            fila.append(celda(f.total_proy, "sep"))
            if f.total_real is None:
                fila.append("<td></td><td></td>")
            else:
                fila.append(celda(f.total_real))
                fila.append(celda(f.total_real - f.total_proy))
        fila.append("</tr>")
        h.append("".join(fila))
    h.append("</tbody></table></div>")
    return "".join(h)


def grafico(rep, caja_min):
    df = pd.DataFrame({
        "Semana": [f"{s.etiqueta} {s.inicio:%d/%m}" for s in rep.semanas],
        "Saldo final proyectado": rep.totales["proyectado"]["SALDO FINAL DE CAJA"],
    })
    base = alt.Chart(df).encode(x=alt.X("Semana:N", sort=None, title=None, axis=alt.Axis(labelAngle=0)))
    linea = base.mark_line(point=True, color="#1F3864", strokeWidth=2.5).encode(
        y=alt.Y("Saldo final proyectado:Q", title="Miles de USD"),
        tooltip=["Semana", alt.Tooltip("Saldo final proyectado:Q", format=",.1f")])
    minimo = alt.Chart(pd.DataFrame({"y": [caja_min]})).mark_rule(color="#B42318", strokeDash=[6, 4]).encode(y="y:Q")
    return (linea + minimo).properties(height=260)


# ---------------------------------------------------------------- barra lateral
st.sidebar.header("1. Datos")
modelo = st.sidebar.file_uploader("Libro del modelo (13W - automatizado.xlsx)", type="xlsx",
                                  help="De aquí se toman planilla, préstamos, leasing, SEGUIMIENTO y parámetros.")
up_out = st.sidebar.file_uploader("Cuentas por pagar del ERP (opcional)", type="xlsx",
                                  help="Reporte 'Antigüedad de pagos (Excel)' de Business Central, o el mismo formato "
                                       "que la hoja OUTFLOWS. Si no lo subes, se usa la hoja del libro.")
up_in = st.sidebar.file_uploader("Cartera de clientes del ERP (opcional)", type="xlsx",
                                 help="Mismo formato que la hoja INFLOWS. Si no lo subes, se usa la hoja del libro.")

st.markdown(CSS, unsafe_allow_html=True)
st.title("Flujo de caja rolling 13 semanas")

if modelo is None:
    st.info("Sube el libro del modelo en la barra de la izquierda para ver el reporte.")
    st.stop()

catalogo, ins = leer_modelo(modelo.getvalue())
origen_out, origen_in = "hoja OUTFLOWS del libro", "hoja INFLOWS del libro"
info_bc = None
for up, tipo in ((up_out, "out"), (up_in, "in")):
    if up is None:
        continue
    datos, errores, info = leer_erp(up.getvalue(), tipo, ins.parametros.tipos_cambio, catalogo)
    if errores:
        aviso = st.warning if datos else st.error
        aviso(f"Archivo **{up.name}**:\n\n- " + "\n- ".join(errores)
              + ("" if datos else "\n\nNo se usó."))
    if not datos:
        continue
    if tipo == "out":
        ins.outflows, info_bc = datos, info
        origen_out = f"{up.name} (Business Central)" if info else up.name
    else:
        ins.inflows, origen_in = datos, up.name

st.sidebar.header("2. Parámetros")
p = ins.parametros
ancla = st.sidebar.date_input("Semana W01 (se ajusta al lunes)", value=p.ancla, format="DD/MM/YYYY")
p.ancla = lunes(ancla)
p.escenario = st.sidebar.radio("Escenario", ["Base", "Forecast"], index=0 if p.escenario == "Base" else 1,
                               horizontal=True)
p.saldo_inicial = st.sidebar.number_input("Saldo inicial de caja W01 (USD)", value=float(p.saldo_inicial),
                                          step=1000.0, format="%.2f")
p.caja_minima = st.sidebar.number_input("Caja mínima (USD)", value=float(p.caja_minima), step=1000.0, format="%.2f")

p.cxp_sin_programar = "excluir" if st.sidebar.radio(
    "Facturas de proveedor sin programar", ["No se proyectan", "Se proyectan a su vencimiento"],
    help="Solo entran al 13W las facturas que Tesorería programa en la pestaña Programación de pagos.",
) == "No se proyectan" else "vencimiento"

if "prog" not in st.session_state:
    st.session_state.prog = programacion.cargar()
    st.session_state.prog_version = 0
ins.programacion_pagos = programacion.para_motor(st.session_state.prog)

rep = calcular(ins)
t = rep.totales
fin = t["proyectado"]["SALDO FINAL DE CAJA"]
semaforo = t["indicadores"]["SEMÁFORO DE LIQUIDEZ"]
i_min = min(range(len(fin)), key=lambda i: fin[i])

st.caption(f"Miles de USD · Escenario {p.escenario} · W01 {p.ancla:%d/%m/%Y} a W13 {rep.semanas[-1].fin:%d/%m/%Y} · "
           f"Cuentas por pagar: {origen_out} · Cartera: {origen_in}")

k1, k2, k3, k4 = st.columns(4)
k1.metric("Saldo inicial W01", numero(t["proyectado"]["SALDO INICIAL DE CAJA"][0]))
k2.metric("Saldo final W13", numero(fin[-1]))
k3.metric(f"Saldo mínimo ({rep.semanas[i_min].etiqueta})", numero(fin[i_min]),
          delta=f"{fin[i_min] - p.caja_minima / 1000:,.1f} vs caja mínima", delta_color="normal")
k4.metric("Semanas en rojo / amarillo", f"{semaforo.count('ROJO')} / {semaforo.count('AMARILLO')}")

tab_rep, tab_pag, tab_mov, tab_rev = st.tabs(["Reporte 13W", "Programación de pagos", "Movimientos", "Revisión"])

cxp = [m for m in rep.movimientos if m["Origen"] == "OUT" and not m.get("_error") and m.get("ID")]
sin_prog = [m for m in cxp if m.get("Programado") == "No"]

with tab_rep:
    st.altair_chart(grafico(rep, p.caja_minima / 1000), width="stretch")
    st.html(CSS + tabla_html(rep))
    if sin_prog and p.cxp_sin_programar == "excluir":
        vencido = sum(m["Saldo pendiente (USD)"] for m in sin_prog if m["Semana 13W original"] == "HIST")
        st.caption(f"No incluido en el 13W: {len(sin_prog)} facturas de proveedor sin programar por "
                   f"USD {sum(m['Saldo pendiente (USD)'] for m in sin_prog):,.0f} "
                   f"(USD {vencido:,.0f} ya vencido). Prográmalas en la pestaña Programación de pagos.")
    st.download_button("Descargar reporte en Excel", a_excel(rep), file_name=f"13W_{p.ancla:%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

SIN = "Sin programar"
PASADA = "Semana pasada (va a W01)"
DESPUES = "Después de W13"
opciones = [SIN] + [f"{x.etiqueta} · {x.inicio:%d/%m}" for x in rep.semanas] + [DESPUES]
fecha_de = {f"{x.etiqueta} · {x.inicio:%d/%m}": x.inicio for x in rep.semanas}
fecha_de[DESPUES] = rep.semanas[-1].inicio + dt.timedelta(days=7)


def etiqueta_pago(m) -> str:
    if m.get("Programado") != "Sí":
        return SIN
    clave = m["Clave"].casefold()
    if clave in st.session_state.prog:
        f = dt.date.fromisoformat(st.session_state.prog[clave]["fecha"])
        e = etiqueta_semana(f, p.ancla)
    else:
        e = m.get("Semana 13W proyección") or ""
    if e == "HIST":
        return PASADA
    if e == "FUERA":
        return DESPUES
    return next((o for o in opciones if o.startswith(e + " ")), SIN)


def aplicar(cambios: dict[str, tuple]) -> None:
    """cambios: clave -> (movimiento, opción elegida, monto o None)."""
    for clave, (m, opcion, monto) in cambios.items():
        if opcion == SIN:
            st.session_state.prog.pop(clave, None)
        else:
            st.session_state.prog[clave] = programacion.registro(m["Contraparte"], m["Documento"],
                                                                 fecha_de[opcion], monto)
    programacion.guardar(st.session_state.prog)
    st.session_state.prog_version += 1
    st.rerun()


with tab_pag:
    if not cxp:
        st.info("No hay facturas de proveedores cargadas.")
    else:
        dfp = pd.DataFrame([{
            "Clave": m["Clave"].casefold(),
            "Proveedor": str(m["Contraparte"] or ""),
            "Documento": str(m["Documento"] or ""),
            "Rubro": m["Rubro efectivo"],
            "Vencimiento": m["Fecha vencimiento"],
            "Días vencida": max((p.ancla - m["Fecha vencimiento"]).days, 0) if m["Fecha vencimiento"] else None,
            "Saldo (USD)": m["Saldo pendiente (USD)"],
            "Pagar en": etiqueta_pago(m),
            "Monto a pagar (USD)": m["Monto pronosticado (USD)"] if m.get("Programado") == "Sí" else None,
        } for m in cxp])
        dfp["Monto a pagar (USD)"] = pd.to_numeric(dfp["Monto a pagar (USD)"], errors="coerce").astype(float)
        dfp["Días vencida"] = pd.to_numeric(dfp["Días vencida"], errors="coerce")
        prog_usd = dfp["Monto a pagar (USD)"].fillna(0)
        a1, a2, a3, a4 = st.columns(4)
        a1.metric("Saldo por pagar (USD)", f"{dfp['Saldo (USD)'].sum():,.0f}")
        a2.metric("Vencido (USD)", f"{dfp.loc[dfp['Días vencida'] > 0, 'Saldo (USD)'].sum():,.0f}")
        a3.metric("Programado (USD)", f"{prog_usd.sum():,.0f}")
        a4.metric("Facturas sin programar", f"{(dfp['Pagar en'] == SIN).sum()} de {len(dfp)}")

        st.subheader("Resumen por proveedor")
        resumen = (dfp.assign(Vencido=dfp["Saldo (USD)"].where(dfp["Días vencida"] > 0, 0), Programado=prog_usd)
                   .groupby("Proveedor").agg(Facturas=("Documento", "count"), Saldo=("Saldo (USD)", "sum"),
                                             Vencido=("Vencido", "sum"), Programado=("Programado", "sum"))
                   .sort_values("Saldo", ascending=False).reset_index())
        fmt = st.column_config.NumberColumn(format="%,.2f")
        st.dataframe(resumen, hide_index=True, height=250, width="stretch",
                     column_config={"Saldo": fmt, "Vencido": fmt, "Programado": fmt})

        st.subheader("Facturas")
        f1, f2, f3 = st.columns([3, 2, 2])
        f_prov = f1.multiselect("Proveedor", resumen["Proveedor"].tolist())
        f_rub = f2.multiselect("Rubro", sorted(dfp["Rubro"].dropna().unique()))
        f_est = f3.selectbox("Mostrar", ["Todas", "Solo vencidas", "Solo sin programar", "Solo programadas"])
        v = dfp
        if f_prov:
            v = v[v["Proveedor"].isin(f_prov)]
        if f_rub:
            v = v[v["Rubro"].isin(f_rub)]
        if f_est == "Solo vencidas":
            v = v[v["Días vencida"] > 0]
        elif f_est == "Solo sin programar":
            v = v[v["Pagar en"] == SIN]
        elif f_est == "Solo programadas":
            v = v[v["Pagar en"] != SIN]
        v = v.sort_values(["Proveedor", "Vencimiento"]).reset_index(drop=True)

        b1, b2, b3 = st.columns([2, 2, 2])
        semana_lote = b1.selectbox("Programar las facturas mostradas en", opciones[1:], key="lote")
        if b2.button(f"Programar {len(v)} facturas", disabled=v.empty):
            aplicar({r.Clave: (next(m for m in cxp if m["Clave"].casefold() == r.Clave), semana_lote, None)
                     for r in v.itertuples()})
        if b3.button(f"Quitar programación de {len(v)} facturas", disabled=v.empty):
            aplicar({r.Clave: (None, SIN, None) for r in v.itertuples()})

        editado = st.data_editor(
            v, key=f"editor_pagos_{st.session_state.prog_version}", hide_index=True, width="stretch",
            column_order=["Proveedor", "Documento", "Rubro", "Vencimiento", "Días vencida", "Saldo (USD)",
                          "Pagar en", "Monto a pagar (USD)"],
            disabled=["Proveedor", "Documento", "Rubro", "Vencimiento", "Días vencida", "Saldo (USD)"],
            column_config={
                "Vencimiento": st.column_config.DateColumn(format="DD/MM/YYYY"),
                "Saldo (USD)": fmt,
                "Pagar en": st.column_config.SelectboxColumn(options=opciones + [PASADA], required=True),
                "Monto a pagar (USD)": st.column_config.NumberColumn(
                    format="%,.2f", min_value=0.0, help="Vacío = el saldo completo. Escribe un monto menor para un pago parcial."),
            })
        por_clave = {m["Clave"].casefold(): m for m in cxp}
        cambios = {k: (por_clave[k], opcion, monto) for k, (opcion, monto) in programacion.cambios_del_editor(
            v, editado, {k: m["Saldo pendiente (USD)"] for k, m in por_clave.items()},
            SIN, PASADA, next(o for o in opciones if o.startswith("W01 "))).items()}
        if cambios:
            aplicar(cambios)

        st.subheader("Pagos programados por semana (miles de USD)")
        por_sem = {o: 0.0 for o in opciones[1:]}
        for r in dfp.itertuples():
            if r[8] in por_sem:
                por_sem[r[8]] += (r[9] or 0) / 1000
        st.bar_chart(pd.DataFrame({"Semana": list(por_sem), "Programado": list(por_sem.values())}),
                     x="Semana", y="Programado", color="#1F3864", height=220)
        st.download_button("Descargar programación en Excel", programacion.a_excel(st.session_state.prog),
                           file_name=f"programacion_pagos_{p.ancla:%Y-%m-%d}.xlsx")

movs = [m for m in rep.movimientos if not m.get("_error")]
cols = ["ID", "Tipo", "Rubro efectivo", "Contraparte", "Documento", "Fecha esperada vigente",
        "Semana 13W proyección", "Monto moneda reporte", "Probabilidad efectiva", "Monto ponderado",
        "Incluir en escenario", "Monto real (USD)", "Fecha real", "Estado", "Alertas integridad"]
df = pd.DataFrame([{c: m.get(c) for c in cols} for m in movs])
for c in ("Contraparte", "Documento", "Estado", "Alertas integridad"):
    # El ERP mezcla números y textos en estas columnas; se muestran como texto.
    df[c] = df[c].map(lambda x: "" if x is None else str(int(x)) if isinstance(x, float) and x.is_integer() else str(x))

with tab_mov:
    c1, c2, c3 = st.columns(3)
    f_tipo = c1.multiselect("Tipo", sorted(df["Tipo"].dropna().unique()))
    f_sem = c2.multiselect("Semana 13W", sorted(df["Semana 13W proyección"].dropna().unique()))
    f_txt = c3.text_input("Buscar contraparte o documento")
    v = df
    if f_tipo:
        v = v[v["Tipo"].isin(f_tipo)]
    if f_sem:
        v = v[v["Semana 13W proyección"].isin(f_sem)]
    if f_txt:
        mask = (v["Contraparte"].astype(str).str.contains(f_txt, case=False, na=False)
                | v["Documento"].astype(str).str.contains(f_txt, case=False, na=False))
        v = v[mask]
    st.caption(f"{len(v)} de {len(df)} movimientos · montos en USD")
    st.dataframe(v, hide_index=True, width="stretch",
                 column_config={"Monto moneda reporte": st.column_config.NumberColumn(format="%,.2f"),
                                "Monto ponderado": st.column_config.NumberColumn(format="%,.2f"),
                                "Monto real (USD)": st.column_config.NumberColumn(format="%,.2f"),
                                "Fecha esperada vigente": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                "Fecha real": st.column_config.DateColumn(format="DD/MM/YYYY")})

with tab_rev:
    errores = [m for m in rep.movimientos if m.get("_error")]
    pendientes = df[[m.get("Pendiente semana pasada") == "Sí" for m in movs]]
    sin_clasif = df[df["Rubro efectivo"].isin(["(Otros INFLOWS / sin clasificar)", "(Otros OUTFLOWS / sin clasificar)"])
                    | df["Rubro efectivo"].isna()]
    duplicados = df[[m.get("Alerta duplicado") == "DUPLICADO" for m in movs]]
    fuera = df[df["Semana 13W proyección"] == "FUERA"]
    r1, r2, r3, r4, r5 = st.columns(5)
    r1.metric("Vencidos que entran a W01", len(pendientes))
    r2.metric("Documento con error (#N/A)", len(errores))
    r3.metric("Sin rubro / sin clasificar", len(sin_clasif))
    r4.metric("Duplicados", len(duplicados))
    r5.metric("Fuera del horizonte", len(fuera))
    if len(pendientes):
        st.subheader("Vencidos de semanas pasadas que entran a W01")
        st.caption("Registra su real, ponles nueva fecha o cancélalos en SEGUIMIENTO.")
        st.dataframe(pendientes, hide_index=True, width="stretch")
    if errores:
        st.subheader("Documentos con error en el origen")
        st.dataframe(pd.DataFrame([{"Origen": m["Origen"], "Fila": m["Fila origen"], "Contraparte": m.get("Contraparte"),
                                    "Documento": m.get("Documento")} for m in errores]), hide_index=True)
    if info_bc:
        st.subheader("Cuentas por pagar de Business Central")
        if info_bc.tipo_cambio_eur:
            st.caption(f"EUR convertido a USD con {info_bc.tipo_cambio_eur:.4f}, último tipo de la hoja TC del reporte.")
        if info_bc.proveedores_sin_rubro:
            st.markdown(f"**{len(info_bc.proveedores_sin_rubro)} proveedores sin rubro** en el catálogo: sus documentos "
                        "van a *(Otros OUTFLOWS / sin clasificar)*.")
            st.dataframe(pd.DataFrame(sorted(info_bc.proveedores_sin_rubro.items(), key=lambda x: -x[1]),
                                      columns=["Proveedor", "Saldo pendiente (USD)"]), hide_index=True,
                         column_config={"Saldo pendiente (USD)": st.column_config.NumberColumn(format="%,.2f")})
        if info_bc.saldos_a_favor:
            st.markdown(f"**{len(info_bc.saldos_a_favor)} saldos a favor** (pagos o anticipos sin aplicar): "
                        "restan a los pagos proyectados. Revisa si se van a aplicar a facturas pendientes.")
            st.dataframe(pd.DataFrame(info_bc.saldos_a_favor), hide_index=True,
                         column_config={"USD": st.column_config.NumberColumn(format="%,.2f")})
    if len(sin_clasif):
        st.subheader("Movimientos sin rubro")
        st.dataframe(sin_clasif, hide_index=True, width="stretch")
