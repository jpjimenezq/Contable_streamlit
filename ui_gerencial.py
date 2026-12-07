"""Pestañas «Indicadores» e «Informe gerencial» de la página ESF/ERI.

Los cálculos están en `indicadores.py`; aquí solo se dibuja y se exporta.
`ctx` es un diccionario que arma la página con lo que ya calculó: empresa, nit, periodo, mes_corte, base, est,
cfg, esf_act, eri_act, validaciones, sin_cat, mapa y, si hay año anterior, ant = {esf, eri, base, mes}.
"""
import html
from io import BytesIO

import openpyxl
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

import estados as E
import indicadores as I
from ui import md

GRUPOS_IND = ["Liquidez", "Actividad", "Rentabilidad", "Endeudamiento"]
ETIQUETA_ESTADO = {"verde": "Cumple", "rojo": "No cumple", "gris": "Sin meta"}
FONDO_ESTADO = {"verde": "background-color: rgba(22, 163, 74, .25)", "rojo": "background-color: rgba(220, 38, 38, .25)",
                "gris": ""}
CLAVES = ["razon_corriente", "prueba_acida", "capital_trabajo", "endeudamiento", "margen_neto", "roe"]
FMT_XL = {"cop": '#,##0;(#,##0)', "pct": '0.0%', "x": '0.00', "dias": '#,##0'}


# ── Cálculo conjunto (lo usan la pantalla y las exportaciones) ───────────────────────────────────
def calcular_todo(ctx: dict, cfg_ind: dict, anualizar: bool) -> dict:
    n = E.numero_mes(ctx["mes_corte"])
    c_act = I.contexto(ctx["esf_act"], ctx["eri_act"], ctx["base"], ctx["mes_corte"], cfg_ind, anualizar)
    ind_act = I.calcular(c_act)
    ant, c_ant, ind_ant = ctx.get("ant"), None, None
    if ant:
        c_ant = I.contexto(ant["esf"], ant["eri"], ant["base"], ant["mes"], cfg_ind, anualizar, n_meses=n)
        ind_ant = I.calcular(c_ant)
    tabla = I.tabla_indicadores(ind_act, ind_ant, cfg_ind, c_act)
    return {"cfg_ind": cfg_ind, "anualizar": anualizar, "c_act": c_act, "ind_act": ind_act, "c_ant": c_ant,
            "ind_ant": ind_ant, "tabla": tabla,
            "alertas": I.alertas(c_act, ctx["validaciones"], ctx["sin_cat"], cfg_ind, ctx["mapa"],
                                 ant["esf"]["diferencia"] if ant else None, ctx.get("tolerancia", 2.0))}


def _mostrar_alertas(alertas):
    for nivel, texto in alertas:
        if nivel == "error":
            st.error(f":material/cancel: {texto}")
        elif nivel == "aviso":
            st.warning(f":material/warning: {texto}")
        else:
            st.info(f":material/info: {texto}")


def _cuentas_de(codigos, mapa: pd.DataFrame) -> pd.DataFrame:
    """Las cuentas de arriba que forman un dato configurable, con su saldo al corte."""
    if not codigos or mapa is None or mapa.empty:
        return pd.DataFrame(columns=["Código", "Cuenta", "Categoría actual", "Saldo al corte"])
    arriba = [c for c, _ in E.simplificar_reglas([(c, "x") for c in codigos])]
    f = mapa[mapa["Código"].apply(lambda x: any(x == a or x.startswith(a) for a in arriba))]
    # solo las de más arriba: las de abajo ya están incluidas en su saldo
    codes = set(f["Código"])
    f = f[~f["Código"].apply(lambda x: any(x != y and x.startswith(y) for y in codes))]
    return f[["Código", "Cuenta", "Categoría actual", "Saldo al corte"]].reset_index(drop=True)


# ── Pestaña «Indicadores» ────────────────────────────────────────────────────────────────────────
def pestana_indicadores(ctx: dict, aplicar_config) -> dict:
    base, mapa, ver = ctx["base"], ctx["mapa"], st.session_state["cfg_ver"]
    n = E.numero_mes(ctx["mes_corte"])
    md("---")
    md('<p class="section-title">[[bar-chart]] Indicadores financieros</p>', unsafe_allow_html=True)
    st.caption(
        "Se calculan con los mismos estados de las otras pestañas (al corte seleccionado). **Resultados:** acumulados "
        "del año hasta el corte. **Balance:** saldos del corte, no promedios. **Días:** 30 por cada mes transcurrido. "
        "Si falta un dato, el indicador dice «No aplica» y el motivo."
    )

    with st.expander(":material/tune: Configurar indicadores (códigos y metas)"):
        st.caption("Estos datos no tienen una categoría propia, así que se toman de los códigos de cuenta que indiques "
                   "(una cuenta incluye todo lo que cuelga de ella). Lo que aparece es lo que se detectó en el archivo: "
                   "**confírmalo**. Si una empresa no tiene inventarios o costo de ventas, déjalo vacío.")
        cod_df = st.data_editor(
            st.session_state["cfg_indc_ini"], hide_index=True, num_rows="fixed", use_container_width=True,
            key=f"ed_indc_{ver}", disabled=["Concepto"],
            column_config={I.COD_COLS[1]: st.column_config.TextColumn("Códigos de cuenta (ej.: 5160, 5165)")})
        if st.button(":material/auto_fix_high: Detectar los códigos sugeridos de este archivo", key="ind_sugerir"):
            aplicar_config({"indc": I.tabla_codigos_defecto(I.sugerir_codigos(base, mapa))})
        st.caption("**Metas:** valores de referencia general, ajústalos a cada empresa. Los porcentajes se escriben "
                   "como 60 (= 60 %). Deja la meta vacía si no quieres semáforo para ese indicador.")
        meta_df = st.data_editor(
            st.session_state["cfg_indm_ini"], hide_index=True, num_rows="fixed", use_container_width=True,
            key=f"ed_indm_{ver}", disabled=["Indicador"],
            column_config={"Meta": st.column_config.NumberColumn("Meta"),
                           I.META_COLS[2]: st.column_config.SelectboxColumn(I.META_COLS[2],
                                                                             options=[I.MAYOR, I.MENOR])})
    st.session_state.setdefault("cfg_cur", {}).update({"indc": cod_df, "indm": meta_df})
    cfg_ind = I.preparar_cfg(cod_df, meta_df)

    anualizar = False
    if n < 12:
        anualizar = st.toggle(f"Anualizar los indicadores de resultados (el corte es de {n} mes(es): × 12 ÷ {n})",
                              key="ind_anualizar",
                              help="Afecta ROA, ROE y las rotaciones. Los márgenes y los días no cambian.")
    r = calcular_todo(ctx, cfg_ind, anualizar)
    _mostrar_alertas(r["alertas"])

    tabla, ant = r["tabla"], ctx.get("ant")
    for grupo in GRUPOS_IND:
        t = tabla[tabla["Grupo"] == grupo]
        md(f"**{grupo}**")
        cols = ["Indicador", "Actual"] + (["Año anterior", "Variación"] if ant else []) + ["Meta", "Estado", "Qué significa"]
        show = t[cols].copy()
        show["Estado"] = [ETIQUETA_ESTADO[e] for e in t["Estado"]]
        show["Qué significa"] = [q or m for q, m in zip(t["Qué significa"], t["Motivo"])]
        estilo = show.style.apply(lambda s: [FONDO_ESTADO[e] for e in t.loc[s.index, "Estado"]], subset=["Estado"])
        st.dataframe(estilo, hide_index=True, use_container_width=True, height=min(60 + 36 * len(show), 420))
    if not ant:
        st.caption("Para ver el año anterior y las variaciones, carga el archivo del año anterior en la barra lateral.")

    with st.expander(":material/account_tree: ¿De dónde sale cada número?"):
        nombres = {v[1]: k for k, v in I.INDICADORES.items()}
        elegido = st.selectbox("Indicador", list(nombres), key="ind_rastreo")
        k = nombres[elegido]
        st.markdown(f"**Fórmula:** {I.INDICADORES[k][3]}")
        filas = []
        for etq, clave, unidad in I.INSUMOS[k]:
            va = r["c_act"][clave]
            vant = r["c_ant"][clave] if r["c_ant"] else None
            fm = (lambda v: "—" if v is None else (f"{v:,.0f}" if unidad == "num" else I.formato(v, "cop")))
            filas.append({"Dato": etq, "Actual": fm(va), "Año anterior": fm(vant)})
        st.dataframe(pd.DataFrame(filas), hide_index=True, use_container_width=True)
        for etq, clave, _u in I.INSUMOS[k]:
            if etq in I.DATOS_POR_CODIGO:
                codigos = cfg_ind["cod"][I.DATOS_POR_CODIGO[etq]]
                md(f"**Cuentas que forman «{etq}»** ({', '.join(codigos) or 'ninguna configurada'})")
                st.dataframe(_cuentas_de(codigos, mapa).style.format({"Saldo al corte": "{:,.0f}"}),
                             hide_index=True, use_container_width=True)
        st.caption("Activo y pasivo corriente y no corriente salen de las categorías del ESF; la utilidad sale del ERI.")

    d = I.dupont(r["c_act"])
    with st.expander(":material/functions: Análisis DuPont (de dónde viene el ROE)"):
        if not d:
            st.info("No se puede calcular: se necesitan ingresos, activos y patrimonio positivos.")
        else:
            st.markdown("**ROE = Margen neto × Rotación del activo × Multiplicador del capital**")
            st.dataframe(pd.DataFrame([
                {"Componente": "Margen neto (utilidad ÷ ingresos)", "Valor": I.formato(d["margen_neto"], "pct")},
                {"Componente": "Rotación del activo (ingresos ÷ activos)", "Valor": f"{d['rotacion_activos']:,.2f}"},
                {"Componente": "Multiplicador del capital (activos ÷ patrimonio)", "Valor": f"{d['multiplicador']:,.2f}"},
                {"Componente": "ROE = producto de los tres", "Valor": I.formato(d["roe"], "pct")},
                {"Componente": "ROE calculado directamente (control)", "Valor": I.formato(d["roe_directo"], "pct")},
            ]), hide_index=True, use_container_width=True)
            st.success(":material/check_circle: Los dos ROE coinciden.") if d["cuadra"] else st.error(
                ":material/cancel: Los dos ROE no coinciden: hay un error en los datos.")
    return r


# ── Pestaña «Informe gerencial» ──────────────────────────────────────────────────────────────────
def _variacion_texto(actual, anterior):
    if anterior is None or abs(anterior) < 1e-9:
        return ""
    v = (actual - anterior) / abs(anterior)
    return f"{v * 100:+,.1f} % frente al año anterior"


def _tarjeta(titulo, valor, extra="", tono="blue"):
    md(f'<div class="metric-card"><div class="number {tono}" style="font-size:1.35rem">{html.escape(valor)}</div>'
       f'<div class="label">{html.escape(titulo)}</div>'
       f'<div style="font-size:.72rem;color:var(--muted);margin-top:4px">{html.escape(extra)}</div></div>',
       unsafe_allow_html=True)


def _kpis(ctx, r):
    c, ca = r["c_act"], r["c_ant"]
    return [("Ingresos ordinarios", c["ingresos"], ca["ingresos"] if ca else None),
            ("Utilidad operacional", c["util_oper"], ca["util_oper"] if ca else None),
            ("Utilidad del período", c["util_neta"], ca["util_neta"] if ca else None),
            ("Total de activos", c["activo"], ca["activo"] if ca else None),
            ("Patrimonio", c["patrimonio"], ca["patrimonio"] if ca else None)]


def observaciones(r: dict) -> list:
    """Frases simples sobre lo más importante. Solo describen los números; no recomiendan nada."""
    c, ind, tabla = r["c_act"], r["ind_act"], r["tabla"]
    out = [f"Ingresos ordinarios por {I.formato(c['ingresos'], 'cop')} y utilidad del período de "
           f"{I.formato(c['util_neta'], 'cop')}."]
    for k in ("margen_neto", "razon_corriente", "capital_trabajo", "endeudamiento", "roe"):
        t = I.interpretar(k, ind[k][0], c)
        if t:
            out.append(f"{I.INDICADORES[k][1]}: {I.formato(ind[k][0], I.INDICADORES[k][2])}. {t}")
    no_cumple = [n for n, e in zip(tabla["Indicador"], tabla["Estado"]) if e == "rojo"]
    out.append("Indicadores que no cumplen su meta: " + (", ".join(no_cumple) if no_cumple else "ninguno") + ".")
    return out


def _figura(fig, titulo, altura=340):
    fig.update_layout(title=titulo, height=altura, plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
                      legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                      margin=dict(l=10, r=10, t=60, b=10))
    return fig


def pestana_informe(ctx: dict, r: dict):
    md("---")
    md('<p class="section-title">[[file-text]] Informe gerencial</p>', unsafe_allow_html=True)
    st.markdown(f"**{ctx['empresa']}** — {ctx['periodo']}")
    errores = [a for a in r["alertas"] if a[0] in ("error", "aviso")]
    _mostrar_alertas(errores)

    cols = st.columns(5)
    for col, (titulo, v, va) in zip(cols, _kpis(ctx, r)):
        with col:
            _tarjeta(titulo, I.formato(v, "cop"), _variacion_texto(v, va), "green" if v >= 0 else "red")

    md("**Indicadores clave**")
    t = r["tabla"]
    t = t[t["id"].isin(CLAVES)].copy()
    cols_t = ["Indicador", "Actual"] + (["Año anterior"] if ctx.get("ant") else []) + ["Meta", "Estado"]
    show = t[cols_t].copy()
    show["Estado"] = [ETIQUETA_ESTADO[e] for e in t["Estado"]]
    st.dataframe(show.style.apply(lambda s: [FONDO_ESTADO[e] for e in t.loc[s.index, "Estado"]], subset=["Estado"]),
                 hide_index=True, use_container_width=True)

    sub = st.tabs([":material/summarize: Lo más importante", ":material/show_chart: Tendencias",
                   ":material/percent: Análisis vertical", ":material/compare_arrows: Análisis horizontal"])
    with sub[0]:
        for linea in observaciones(r):
            st.markdown("- " + linea.replace("$", "\\$"))      # el $ se escapa: si no, Streamlit lo toma como fórmula
        st.caption("Estas frases describen los números; no son una recomendación. El criterio profesional sigue "
                   "siendo del contador.")
    serie = I.serie_mensual(ctx["base"], ctx["est"], ctx["cfg"], r["cfg_ind"], r["anualizar"], ctx.get("tolerancia", 2.0))
    with sub[1]:
        malos = serie[serie["Diferencia del balance"].abs() > ctx.get("tolerancia", 2.0)] if not serie.empty else serie
        if not serie.empty and len(malos):
            lista = ", ".join(f"{m.title()} ($ {d:,.0f})" for m, d in zip(malos["Mes"], malos["Diferencia del balance"]))
            st.warning(f":material/warning: El balance no cuadra en estos meses (activo − pasivo − patrimonio): {lista}. "
                       "En ellos el patrimonio no se muestra; los activos, los pasivos y los indicadores que no usan el "
                       "patrimonio sí son válidos. Suele pasar cuando el archivo trae las cuentas del patrimonio solo en "
                       "algunos meses.")
        if serie.empty:
            st.info("No hay meses para mostrar.")
        else:
            f1 = go.Figure()
            f1.add_trace(go.Bar(x=serie["Mes"], y=serie["Ingresos del mes"], name="Ingresos del mes", marker_color="#2E6DA4"))
            f1.add_trace(go.Scatter(x=serie["Mes"], y=serie["Utilidad neta del mes"], name="Utilidad neta del mes",
                                    mode="lines+markers", line=dict(color="#1A9E5C", width=3)))
            st.plotly_chart(_figura(f1, "Ingresos y utilidad de cada mes"), use_container_width=True)
            f2 = go.Figure()
            for nombre, color in (("Total activos", "#1A9E5C"), ("Total pasivos", "#D63B3B"), ("Patrimonio", "#2E6DA4")):
                f2.add_trace(go.Scatter(x=serie["Mes"], y=serie[nombre], name=nombre, mode="lines+markers",
                                        line=dict(color=color, width=3)))
            st.plotly_chart(_figura(f2, "Activos, pasivos y patrimonio al cierre de cada mes"), use_container_width=True)
            g1, g2 = st.columns(2)
            f3 = go.Figure(go.Scatter(x=serie["Mes"], y=serie["Razón corriente"], mode="lines+markers",
                                      line=dict(color="#7C3AED", width=3)))
            g1.plotly_chart(_figura(f3, "Razón corriente"), use_container_width=True)
            f4 = go.Figure(go.Scatter(x=serie["Mes"], y=serie["Índice de endeudamiento"], mode="lines+markers",
                                      line=dict(color="#E67E22", width=3)))
            f4.update_yaxes(tickformat=".0%")
            g2.plotly_chart(_figura(f4, "Índice de endeudamiento"), use_container_width=True)
            with st.expander("Ver los datos de las gráficas"):
                st.dataframe(serie.style.format({c: "{:,.0f}" for c in serie.columns if c not in
                                                 ("Mes", "Razón corriente", "Índice de endeudamiento", "Margen neto")}
                                                | {"Razón corriente": "{:,.2f}", "Índice de endeudamiento": "{:.1%}",
                                                   "Margen neto": "{:.1%}"}, na_rep="No aplica"),
                             hide_index=True, use_container_width=True)
    f_esf, f_eri = I.filas_esf(ctx["esf_act"], ctx["catalogo"]), I.filas_eri(ctx["eri_act"], ctx["catalogo"])
    with sub[2]:
        v1 = I.vertical(f_esf, ctx["esf_act"]["total_activo"], "activos")
        v2 = I.vertical(f_eri, ctx["eri_act"]["ing_ord"], "ingresos")
        md("**Estado de situación financiera: cada rubro como porcentaje del total de activos**")
        st.dataframe(v1.drop(columns="total").style.format({"Valor": "{:,.0f}", "% de activos": "{:.1%}"}, na_rep="—"),
                     hide_index=True, use_container_width=True, height=min(60 + 36 * len(v1), 700))
        md("**Estado de resultados: cada rubro como porcentaje de los ingresos ordinarios**")
        st.dataframe(v2.drop(columns="total").style.format({"Valor": "{:,.0f}", "% de ingresos": "{:.1%}"}, na_rep="—"),
                     hide_index=True, use_container_width=True)
    with sub[3]:
        ant = ctx.get("ant")
        if not ant:
            st.info("Carga el archivo del año anterior en la barra lateral para comparar.")
        else:
            h1 = I.horizontal(f_esf, I.filas_esf(ant["esf"], ctx["catalogo"]))
            h2 = I.horizontal(f_eri, I.filas_eri(ant["eri"], ctx["catalogo"]))
            fm = {"Actual": "{:,.0f}", "Año anterior": "{:,.0f}", "Variación $": "{:,.0f}", "Variación %": "{:.1%}"}
            md("**Estado de situación financiera: actual contra año anterior**")
            st.dataframe(h1.drop(columns="total").style.format(fm, na_rep="—"), hide_index=True,
                         use_container_width=True, height=min(60 + 36 * len(h1), 700))
            md("**Estado de resultados: actual contra año anterior**")
            st.dataframe(h2.drop(columns="total").style.format(fm, na_rep="—"), hide_index=True, use_container_width=True)
            st.caption("La variación porcentual se calcula sobre el valor absoluto del año anterior; si ese valor es "
                       "cero, no se calcula.")

    md("---")
    d1, d2 = st.columns(2)
    nombre = (ctx["empresa"].strip().replace(" ", "_") or "empresa")
    with d1:
        st.download_button(":material/download: Descargar el informe en Excel", data=excel_informe(ctx, r, serie),
                           file_name=f"Informe_gerencial_{nombre}.xlsx", use_container_width=True,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with d2:
        st.download_button(":material/print: Descargar el informe para imprimir (HTML)",
                           data=html_informe(ctx, r, serie, f_esf, f_eri).encode("utf-8"),
                           file_name=f"Informe_gerencial_{nombre}.html", mime="text/html", use_container_width=True,
                           help="Ábrelo en el navegador y usa Imprimir → Guardar como PDF.")


# ── Exportar a Excel ─────────────────────────────────────────────────────────────────────────────
_AZUL = PatternFill("solid", fgColor="1E3A5F")
_BORDE = Border(bottom=Side(border_style="thin", color="CCCCCC"))


def _cabecera(ws, fila, titulos):
    for j, t in enumerate(titulos, 1):
        c = ws.cell(fila, j, t)
        c.font = Font(bold=True, color="FFFFFF", name="Calibri")
        c.fill = _AZUL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _anchos(ws, anchos):
    for j, a in enumerate(anchos, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = a


def excel_informe(ctx: dict, r: dict, serie: pd.DataFrame) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws["A1"], ws["A2"] = ctx["empresa"], ctx["periodo"]
    ws["A1"].font, ws["A2"].font = Font(bold=True, size=14, name="Calibri"), Font(size=11, name="Calibri")
    _cabecera(ws, 4, ["Concepto", "Actual", "Año anterior", "Variación %"])
    fila = 5
    for titulo, v, va in _kpis(ctx, r):
        ws.cell(fila, 1, titulo)
        ws.cell(fila, 2, v).number_format = FMT_XL["cop"]
        if va is not None:
            ws.cell(fila, 3, va).number_format = FMT_XL["cop"]
            if abs(va) > 1e-9:
                ws.cell(fila, 4, (v - va) / abs(va)).number_format = FMT_XL["pct"]
        fila += 1
    fila += 1
    ws.cell(fila, 1, "Lo más importante").font = Font(bold=True, name="Calibri")
    for linea in observaciones(r):
        fila += 1
        ws.cell(fila, 1, linea)
    fila += 2
    ws.cell(fila, 1, "Alertas de calidad").font = Font(bold=True, name="Calibri")
    for nivel, texto in r["alertas"]:
        fila += 1
        ws.cell(fila, 1, f"[{nivel}] {texto}")
    _anchos(ws, [60, 20, 20, 16])

    wi = wb.create_sheet("Indicadores")
    ant = bool(ctx.get("ant"))
    _cabecera(wi, 1, ["Grupo", "Indicador", "Actual", "Año anterior", "Meta", "Estado", "Fórmula", "Qué significa"])
    for i, (_, t) in enumerate(r["tabla"].iterrows(), 2):
        unidad = t["Unidad"]
        wi.cell(i, 1, t["Grupo"]); wi.cell(i, 2, t["Indicador"])
        if t["valor"] is None:
            wi.cell(i, 3, "No aplica")
        else:
            wi.cell(i, 3, t["valor"]).number_format = FMT_XL[unidad]
        if ant and t["anterior"] is not None:
            wi.cell(i, 4, t["anterior"]).number_format = FMT_XL[unidad]
        wi.cell(i, 5, t["Meta"]); wi.cell(i, 6, ETIQUETA_ESTADO[t["Estado"]])
        wi.cell(i, 7, t["Fórmula"]); wi.cell(i, 8, t["Qué significa"] or t["Motivo"])
        color = {"verde": "C6EFCE", "rojo": "FFC7CE", "gris": None}[t["Estado"]]
        if color:
            wi.cell(i, 6).fill = PatternFill("solid", fgColor=color)
    _anchos(wi, [16, 38, 18, 18, 22, 12, 70, 80])
    wi.freeze_panes = "C2"

    def hoja_tabla(nombre, df, formatos):
        w = wb.create_sheet(nombre)
        cols = [c for c in df.columns if c != "total"]
        _cabecera(w, 1, cols)
        for i, (_, f) in enumerate(df.iterrows(), 2):
            for j, c in enumerate(cols, 1):
                v = f[c]
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    continue
                celda = w.cell(i, j, v)
                if c in formatos:
                    celda.number_format = formatos[c]
                if f.get("total"):
                    celda.font = Font(bold=True, name="Calibri")
        _anchos(w, [46] + [20] * (len(cols) - 1))
        w.freeze_panes = "B2"

    f_esf, f_eri = I.filas_esf(ctx["esf_act"], ctx["catalogo"]), I.filas_eri(ctx["eri_act"], ctx["catalogo"])
    hoja_tabla("Vertical ESF", I.vertical(f_esf, ctx["esf_act"]["total_activo"], "activos"),
               {"Valor": FMT_XL["cop"], "% de activos": FMT_XL["pct"]})
    hoja_tabla("Vertical ERI", I.vertical(f_eri, ctx["eri_act"]["ing_ord"], "ingresos"),
               {"Valor": FMT_XL["cop"], "% de ingresos": FMT_XL["pct"]})
    if ctx.get("ant"):
        fm = {"Actual": FMT_XL["cop"], "Año anterior": FMT_XL["cop"], "Variación $": FMT_XL["cop"],
              "Variación %": FMT_XL["pct"]}
        hoja_tabla("Horizontal ESF", I.horizontal(f_esf, I.filas_esf(ctx["ant"]["esf"], ctx["catalogo"])), fm)
        hoja_tabla("Horizontal ERI", I.horizontal(f_eri, I.filas_eri(ctx["ant"]["eri"], ctx["catalogo"])), fm)
    if not serie.empty:
        fm = {c: FMT_XL["cop"] for c in serie.columns if c not in ("Mes", "Razón corriente", "Índice de endeudamiento",
                                                                   "Margen neto")}
        fm.update({"Razón corriente": FMT_XL["x"], "Índice de endeudamiento": FMT_XL["pct"], "Margen neto": FMT_XL["pct"]})
        hoja_tabla("Tendencia", serie.assign(total=False), fm)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── Exportar a HTML imprimible ───────────────────────────────────────────────────────────────────
def html_informe(ctx, r, serie, f_esf, f_eri) -> str:
    e = html.escape
    css = ("body{font-family:Calibri,Arial,sans-serif;color:#1b2330;margin:24px;font-size:11pt}"
           "h1{color:#1E3A5F;margin:0}h2{color:#fff;background:#1E3A5F;padding:5px 10px;border-radius:4px;font-size:12pt;"
           "margin:18px 0 8px}table{width:100%;border-collapse:collapse;margin-bottom:8px;font-size:9.5pt}"
           "th{background:#D6E4F0;color:#1E3A5F;text-align:left;padding:4px 6px;border:1px solid #b9c7d6}"
           "td{padding:4px 6px;border:1px solid #cfd8e3;vertical-align:top}td.n{text-align:right}"
           ".kpis{display:flex;gap:10px;margin:12px 0}.kpi{flex:1;border:1px solid #cfd8e3;border-radius:8px;padding:8px}"
           ".kpi b{font-size:14pt;color:#1E3A5F;display:block}.kpi span{font-size:8.5pt;color:#5b6677}"
           ".verde{background:#C6EFCE}.rojo{background:#FFC7CE}.tot td{font-weight:700;background:#F2F4F7}"
           ".alerta{border-left:4px solid #E67E22;background:#FFF7ED;padding:6px 10px;margin:4px 0;font-size:10pt}"
           ".alerta.error{border-color:#D63B3B;background:#FEF2F2}.alerta.info{border-color:#2E6DA4;background:#EFF6FF}"
           "@media print{body{margin:10mm}h2{break-after:avoid}tr{break-inside:avoid}}")
    out = [f"<!doctype html><html lang='es'><head><meta charset='utf-8'><title>Informe gerencial</title>"
           f"<style>{css}</style></head><body>",
           f"<h1>Informe gerencial</h1><div>{e(ctx['empresa'])} — {e(ctx['nit'])}</div>"
           f"<div style='color:#5b6677'>{e(ctx['periodo'])} · cifras en pesos colombianos</div>"]
    for nivel, texto in r["alertas"]:
        out.append(f"<div class='alerta {nivel}'>{e(texto)}</div>")
    out.append("<div class='kpis'>")
    for titulo, v, va in _kpis(ctx, r):
        out.append(f"<div class='kpi'><span>{e(titulo)}</span><b>{e(I.formato(v, 'cop'))}</b>"
                   f"<span>{e(_variacion_texto(v, va))}</span></div>")
    out.append("</div><h2>Lo más importante</h2><ul>" + "".join(f"<li>{e(x)}</li>" for x in observaciones(r)) + "</ul>")
    ant = bool(ctx.get("ant"))
    out.append("<h2>Indicadores financieros</h2><table><tr><th>Grupo</th><th>Indicador</th><th>Actual</th>"
               + ("<th>Año anterior</th><th>Variación</th>" if ant else "") + "<th>Meta</th><th>Estado</th>"
               "<th>Qué significa</th></tr>")
    for _, t in r["tabla"].iterrows():
        cls = {"verde": "verde", "rojo": "rojo", "gris": ""}[t["Estado"]]
        out.append(f"<tr><td>{e(t['Grupo'])}</td><td>{e(t['Indicador'])}</td><td class='n'>{e(t['Actual'])}</td>"
                   + (f"<td class='n'>{e(t['Año anterior'])}</td><td class='n'>{e(t['Variación'])}</td>" if ant else "")
                   + f"<td>{e(t['Meta'])}</td><td class='{cls}'>{ETIQUETA_ESTADO[t['Estado']]}</td>"
                   f"<td>{e(t['Qué significa'] or t['Motivo'])}</td></tr>")
    out.append("</table>")

    def tabla_html(titulo, filas_df, cols, fm):
        out.append(f"<h2>{e(titulo)}</h2><table><tr>" + "".join(f"<th>{e(c)}</th>" for c in cols) + "</tr>")
        for _, f in filas_df.iterrows():
            celdas = "".join(
                f"<td class='n'>{e(fm[c](f[c]))}</td>" if c in fm else f"<td>{e(str(f[c]))}</td>" for c in cols)
            out.append(f"<tr class='{'tot' if f.get('total') else ''}'>{celdas}</tr>")
        out.append("</table>")
    num = lambda v: "—" if v is None or (isinstance(v, float) and pd.isna(v)) else f"{v:,.0f}"
    pct = lambda v: "—" if v is None or (isinstance(v, float) and pd.isna(v)) else f"{v * 100:,.1f} %"
    tabla_html("Análisis vertical del estado de situación financiera", I.vertical(f_esf, ctx["esf_act"]["total_activo"], "activos"),
               ["Rubro", "Valor", "% de activos"], {"Valor": num, "% de activos": pct})
    tabla_html("Análisis vertical del estado de resultados", I.vertical(f_eri, ctx["eri_act"]["ing_ord"], "ingresos"),
               ["Rubro", "Valor", "% de ingresos"], {"Valor": num, "% de ingresos": pct})
    if ant:
        fm = {"Actual": num, "Año anterior": num, "Variación $": num, "Variación %": pct}
        cols = ["Rubro", "Actual", "Año anterior", "Variación $", "Variación %"]
        tabla_html("Análisis horizontal del estado de situación financiera",
                   I.horizontal(f_esf, I.filas_esf(ctx["ant"]["esf"], ctx["catalogo"])), cols, fm)
        tabla_html("Análisis horizontal del estado de resultados",
                   I.horizontal(f_eri, I.filas_eri(ctx["ant"]["eri"], ctx["catalogo"])), cols, fm)
    if not serie.empty:
        cols = ["Mes", "Ingresos del mes", "Utilidad neta del mes", "Total activos", "Total pasivos", "Patrimonio",
                "Razón corriente", "Índice de endeudamiento"]
        tabla_html("Tendencia mes a mes", serie, cols,
                   {"Ingresos del mes": num, "Utilidad neta del mes": num, "Total activos": num, "Total pasivos": num,
                    "Patrimonio": num, "Razón corriente": lambda v: "No aplica" if v is None or pd.isna(v) else f"{v:,.2f}",
                    "Índice de endeudamiento": pct})
    out.append("<p style='color:#5b6677;font-size:9pt'>Las frases describen los números y no son una recomendación; "
               "el criterio profesional sigue siendo del contador.</p></body></html>")
    return "".join(out)
