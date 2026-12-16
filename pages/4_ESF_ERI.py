import streamlit as st
from ui import inject_css, md, page_header, empty_state

# Los estilos van primero: así la página se ve con el diseño del portal desde el
# primer instante, antes de cargar las librerías pesadas.
st.set_page_config(
    page_title="Anexos EEFF – ERI y ESF",
    page_icon=":material/bar_chart:",
    layout="wide",
    initial_sidebar_state="expanded",
)
inject_css()

# Esta página maneja información financiera: solo entra quien inició sesión
from sesion import requerir_sesion
requerir_sesion()

import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
import datetime
import estados as E
import indicadores as I
import ui_gerencial as UG


# ══════════════════════════════════════════════════════════════════════════════
# CONSTANTES
# ══════════════════════════════════════════════════════════════════════════════
MESES_ORDEN = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO",
               "JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]
MESES_ABREV = {"ENERO":"Ene","FEBRERO":"Feb","MARZO":"Mar","ABRIL":"Abr",
               "MAYO":"May","JUNIO":"Jun","JULIO":"Jul","AGOSTO":"Ago",
               "SEPTIEMBRE":"Sep","OCTUBRE":"Oct","NOVIEMBRE":"Nov","DICIEMBRE":"Dic"}

GRUPOS_ERI = ["INGRESOS DE ACTIVIDADES ORDINARIAS","OTROS INGRESOS",
              "GASTOS DE ADMINISTRACION","OTROS GASTOS",
              "INGRESOS FINANCIEROS","GASTOS FINANCIEROS","PROVISION DE IMPUESTOS"]

GRUPOS_LABEL_ERI = {
    "INGRESOS DE ACTIVIDADES ORDINARIAS":"Ing. Ordinarios",
    "OTROS INGRESOS":"Otros Ingresos","GASTOS DE ADMINISTRACION":"Gtos. Admón.",
    "OTROS GASTOS":"Otros Gastos","INGRESOS FINANCIEROS":"Ing. Financieros",
    "GASTOS FINANCIEROS":"Gtos. Financieros","PROVISION DE IMPUESTOS":"Prov. Impuestos",
}
COLORES_ERI = {
    "INGRESOS DE ACTIVIDADES ORDINARIAS":"#2ecc71","OTROS INGRESOS":"#27ae60",
    "GASTOS DE ADMINISTRACION":"#e74c3c","OTROS GASTOS":"#c0392b",
    "INGRESOS FINANCIEROS":"#3498db","GASTOS FINANCIEROS":"#e67e22",
    "PROVISION DE IMPUESTOS":"#9b59b6","Total general":"#2c3e50",
}

GRUPOS_ESF_ACTIVO = [
    "EFECTIVO Y EQUIVALENTE AL EFECTIVO",
    "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES",
    "CUENTAS POR COBRAR A PARTES RELACIONADAS",
    "ACTIVOS POR IMPUESTOS",
    "ACTIVOS POR IMPUESTOS DIFERIDOS",
    "OTROS ACTIVOS FINANCIEROS NO CTE",
]
GRUPOS_ESF_PASIVO = [
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR",
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR NO CORRIENTES",
    "CUENTAS POR PAGAR A PARTES RELACIONADAS",
    "PASIVOS POR IMPUESTOS",
    "PASIVOS POR IMPUESTOS DIFERIDOS",
    "OTROS PASIVOS NO FINANCIEROS ",
    "BENEFICIOS A LOS EMPLEADOS",
]
GRUPOS_ESF_ORDEN = GRUPOS_ESF_ACTIVO + GRUPOS_ESF_PASIVO

GRUPOS_LABEL_ESF = {
    "EFECTIVO Y EQUIVALENTE AL EFECTIVO":"Efectivo y Equiv.",
    "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES":"CxC Corrientes",
    "CUENTAS POR COBRAR A PARTES RELACIONADAS":"CxC Partes Rel.",
    "ACTIVOS POR IMPUESTOS":"Activos x Impuestos",
    "ACTIVOS POR IMPUESTOS DIFERIDOS":"Impuestos Diferidos A.",
    "OTROS ACTIVOS FINANCIEROS NO CTE":"Otros Activos Fin.",
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR":"CxP Corrientes",
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR NO CORRIENTES":"CxP No Corrientes",
    "CUENTAS POR PAGAR A PARTES RELACIONADAS":"CxP Partes Rel.",
    "PASIVOS POR IMPUESTOS":"Pasivos x Impuestos",
    "PASIVOS POR IMPUESTOS DIFERIDOS":"Impuestos Diferidos P.",
    "OTROS PASIVOS NO FINANCIEROS ":"Otros Pasivos",
    "BENEFICIOS A LOS EMPLEADOS":"Beneficios Empleados",
}
COLORES_ESF = {
    "EFECTIVO Y EQUIVALENTE AL EFECTIVO":"#2ecc71",
    "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES":"#27ae60",
    "CUENTAS POR COBRAR A PARTES RELACIONADAS":"#1a9850",
    "ACTIVOS POR IMPUESTOS":"#52b788","ACTIVOS POR IMPUESTOS DIFERIDOS":"#74c69d",
    "OTROS ACTIVOS FINANCIEROS NO CTE":"#95d5b2",
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR":"#e74c3c",
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR NO CORRIENTES":"#c0392b",
    "CUENTAS POR PAGAR A PARTES RELACIONADAS":"#e57373",
    "PASIVOS POR IMPUESTOS":"#ef9a9a","PASIVOS POR IMPUESTOS DIFERIDOS":"#e67e22",
    "OTROS PASIVOS NO FINANCIEROS ":"#d35400","BENEFICIOS A LOS EMPLEADOS":"#9b59b6",
}

# Nombres para hojas formateadas (alineados con el archivo de referencia)
NOMBRE_ESF = {
    "EFECTIVO Y EQUIVALENTE AL EFECTIVO":                                   "  Efectivo y equivalentes al efectivo",
    "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES": "  Cuentas comerciales por cobrar y otras cuentas por cobrar",
    "CUENTAS POR COBRAR A PARTES RELACIONADAS":                             "  Cuentas por cobrar a partes relacionadas",
    "ACTIVOS POR IMPUESTOS":                                                "  Activos por impuestos",
    "ACTIVOS POR IMPUESTOS DIFERIDOS":                                      "  Activos por impuestos diferidos",
    "OTROS ACTIVOS FINANCIEROS NO CTE":                                     "  Otros activos financieros",
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR":              "  Cuentas comerciales por pagar y otras cuentas por pagar",
    "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR NO CORRIENTES":"  Cuentas comerciales por pagar y otras cuentas por pagar (NC)",
    "CUENTAS POR PAGAR A PARTES RELACIONADAS":                              "  Cuentas por pagar a partes relacionadas",
    "PASIVOS POR IMPUESTOS":                                                "  Pasivos por impuestos",
    "PASIVOS POR IMPUESTOS DIFERIDOS":                                      "  Pasivos por impuestos diferidos",
    "OTROS PASIVOS NO FINANCIEROS ":                                        "  Otros pasivos no financieros",
    "BENEFICIOS A LOS EMPLEADOS":                                           "  Beneficios a los empleados",
}
NOMBRE_ERI = {
    "INGRESOS DE ACTIVIDADES ORDINARIAS": "Ingresos de actividades ordinarias",
    "OTROS INGRESOS":                     "Otros ingresos",
    "GASTOS DE ADMINISTRACION":           "Gastos de administración",
    "OTROS GASTOS":                       "Otros gastos",
    "INGRESOS FINANCIEROS":               "Ingresos financieros",
    "GASTOS FINANCIEROS":                 "Gastos financieros",
    "PROVISION DE IMPUESTOS":             "Ingreso (gasto) por impuesto",
}

# ══════════════════════════════════════════════════════════════════════════════
# FUNCIONES DE DATOS
# ══════════════════════════════════════════════════════════════════════════════
def fmt_cop(val):
    if pd.isna(val): return "-"
    if val < 0: return f"($ {abs(val):,.0f})"
    return f"$ {val:,.0f}"


_es_mes_anterior = E.es_mes_anterior


@st.cache_data(show_spinner="Procesando archivo…")
def procesar_archivo(file_bytes: bytes):
    """Lee la hoja terceros_ y la valida. Todavía no reparte nada en categorías: eso depende de las
    reglas que el usuario tenga en la pestaña Categorías (ver construir_estados).

    Si el archivo no se puede usar, devuelve {"errores": [...]} con fila, columna y motivo.
    """
    xls = pd.ExcelFile(BytesIO(file_bytes))
    if "terceros_" not in xls.sheet_names:
        return {"errores": [{"fila": None, "columna": "(hoja)",
                             "motivo": "El archivo no contiene la hoja «terceros_»"}], "avisos": []}

    df = pd.read_excel(BytesIO(file_bytes), sheet_name="terceros_", header=0)
    df.columns = [str(c).strip() for c in df.columns]
    errores, avisos = E.validar_entrada(df)
    if errores:
        return {"errores": errores, "avisos": avisos}
    df = E.completar_columnas(df)
    df["Mes"] = df["Mes"].map(lambda m: m if pd.isna(m) else str(m).strip().upper())   # «Enero» = «ENERO»

    df["Saldo Mes"] = pd.to_numeric(df["Saldo Mes"], errors="coerce").fillna(0)
    df["Grupo"] = E.normalizar_grupos(df["Grupo"])
    df["cod"] = E.codigo_texto(df["Codigo"])

    # ── Separar filas de "período anterior" si existen en la misma hoja ─────
    mask_ant = df["Mes"].apply(lambda m: pd.notna(m) and E.es_mes_anterior(m))
    df_ant = df[mask_ant].copy()
    df = df[~mask_ant & df["Mes"].notna()].copy()

    cols = ["Codigo", "cod", "Nombre cuenta", "Nit", "Nombre tercero", "Mes", "Saldo Mes", "Grupo"]
    base = df[cols].copy()
    meses_balance = [m for m in MESES_ORDEN if m in set(base.loc[base["cod"].str[:1].isin(["1", "2"]), "Mes"])]
    return {
        "errores": [], "avisos": avisos, "base": base,
        "base_ant": df_ant[cols].copy() if not df_ant.empty else None,
        "ultimo_mes": meses_balance[-1] if meses_balance else None,
    }


@st.cache_data(show_spinner=False)
def armar_estados(base, categorias, reglas, cfg=None):
    """Reparte los saldos entre las categorías (las del archivo + las reglas del usuario)."""
    return E.construir_estados(base, categorias, reglas, cfg)


def calcular_estados(res, est, mes, cfg=None):
    """ESF y ERI (con signo de presentación) de un archivo procesado, al mes de corte."""
    g = est["grupos"]
    eri = E.lineas_eri(E.totales_hasta(est["pivot_eri"], mes, g["eri"]))
    esf = E.lineas_esf(E.saldos_en_mes(est["pivot_esf_crudo"], mes, g["activo"] + g["pasivo"]),
                       E.saldos_patrimonio(res["base"], mes, (cfg or {}).get("pat")), eri["util_per"],
                       est["catalogo"])
    return eri, esf


def calcular_anterior_auto(res, categorias, reglas, cfg=None):
    """Lo mismo, a partir de las filas marcadas como período anterior en el mismo archivo."""
    ant = armar_estados(res["base_ant"], categorias, reglas, cfg)
    por_cat = ant["aportes"].groupby("cat")["valor"].sum().to_dict()
    g = ant["grupos"]
    eri = E.lineas_eri({k: por_cat.get(k, 0.0) for k in g["eri"]})
    esf = E.lineas_esf({k: por_cat.get(k, 0.0) for k in g["activo"] + g["pasivo"]},
                       E.saldos_patrimonio(res["base_ant"], None, (cfg or {}).get("pat")), eri["util_per"],
                       ant["catalogo"])
    return eri, esf


@st.cache_data(show_spinner=False)
def calcular_descuadres(base, tolerancia, mes, cfg=None):
    return E.descuadres_jerarquia(base, tolerancia, mes, cfg)


# ══════════════════════════════════════════════════════════════════════════════
# GENERACIÓN EXCEL FORMATEADO
# ══════════════════════════════════════════════════════════════════════════════
FMT_COP_XL  = '_-"$" * #,##0_-;\\-"$" * #,##0_-;_-"$" * "-"_-;_-@_-'
FMT_COP_CERO_XL = '_-"$" * #,##0_-;\\-"$" * #,##0_-;_-"$" * 0_-;_-@_-'
FMT_SUB_XL  = '#,##0_);\\(#,##0\\);"-       "'

def F(bold=False, size=13, name="Calibri"):
    return Font(bold=bold, size=size, name=name)

def A(h="general", v="center"):
    return Alignment(horizontal=h, vertical=v)

def thin():   return Side(border_style="thin")
def double(): return Side(border_style="double")

def set_val(ws, cell_ref, value, bold=False, size=13, fmt=None,
            halign="general", border_bottom=None):
    c = ws[cell_ref]
    c.value = value if value != 0 else (value if value is not None else None)
    c.font  = F(bold=bold, size=size)
    if halign != "general": c.alignment = A(halign)
    if fmt: c.number_format = fmt
    if border_bottom == "thin":   c.border = Border(bottom=thin())
    if border_bottom == "double": c.border = Border(bottom=double())


FMT_FECHA_XL = 'dd/mm/yyyy'


def _etiqueta(catalogo, g, por_defecto):
    """Nombre con el que se muestra una categoría (el que el usuario le puso, o el de siempre)."""
    m = ((catalogo or {}).get(g) or {}).get("mostrar")
    return m if m else por_defecto


def _oculta(catalogo, g, valores) -> bool:
    """True si la categoría está marcada «ocultar si no tiene saldo» y no tiene saldo."""
    d = (catalogo or {}).get(g) or {}
    return bool(d.get("ocultar")) and all(not v for v in valores)


def _filas_libres(libres, fila_subtotal, n, antes=0):
    """Filas para las n categorías añadidas de una sección. Primero se usan las filas libres del modelo;
    si no alcanzan, se abren filas nuevas justo encima del subtotal.
    Devuelve (filas, filas_nuevas_abiertas). `antes` = desplazamiento que ya traen las secciones de arriba."""
    filas = [r + antes for r in libres]
    nuevas = max(0, n - len(libres))
    filas += [fila_subtotal + antes + j for j in range(nuevas)]
    return filas[:n] if n <= len(libres) else filas, nuevas


def generar_hoja_esf(ws, empresa, nit, periodo, esf, esf_ant=None, fechas=None, catalogo=None):
    """esf / esf_ant: resultado de estados.lineas_esf (valores con signo de presentación).
       esf_ant None → las columnas del período anterior (F/M) quedan en blanco.
       fechas: (fecha del corte actual, fecha del corte anterior) para los encabezados D7/K7 y F7/M7.
       catalogo: nombres que se muestran y categorías ocultas. Las filas se desplazan si hay más categorías
       añadidas que filas libres en el modelo."""
    from openpyxl.styles import PatternFill as _PF
    esf_azul_osc = _PF("solid", fgColor="1E3A5F")
    esf_azul_med = _PF("solid", fgColor="2E6DA4")
    esf_azul_cla = _PF("solid", fgColor="D6E4F0")

    def nombres_extras(seccion):
        return sorted(set(esf.get("extras", {}).get(seccion, {}))
                      | set((esf_ant or {}).get("extras", {}).get(seccion, {})))

    ext = {s: nombres_extras(s) for s in ("Activo corriente", "Activo no corriente",
                                          "Pasivo corriente", "Pasivo no corriente")}
    # Posiciones: izquierda (activos) y derecha (pasivos y patrimonio) se desplazan por separado
    f_ac, d_ac = _filas_libres([13, 17, 18], 19, len(ext["Activo corriente"]))
    f_an, d_an = _filas_libres([27], 28, len(ext["Activo no corriente"]), d_ac)
    f_pc, d_pc = _filas_libres([13, 17, 19], 20, len(ext["Pasivo corriente"]))
    f_pn, d_pn = _filas_libres([25], 26, len(ext["Pasivo no corriente"]), d_pc)
    L = lambda r: r + (d_ac if r >= 19 else 0) + (d_an if r >= 28 else 0)      # base → fila real, izquierda
    R = lambda r: r + (d_pc if r >= 20 else 0) + (d_pn if r >= 26 else 0)      # base → fila real, derecha
    fin = 38 + max(d_ac + d_an, d_pc + d_pn)                                    # fila de los dos totales finales

    anchos = {"A":4,"B":49.6,"C":6.1,"D":17.7,"E":2.6,"F":17.7,
              "G":2.6,"H":12.1,"I":49.6,"J":6.1,"K":17.7,"L":2.6,"M":17.7,"N":12}
    for col, w in anchos.items():
        ws.column_dimensions[col].width = w
    for r in range(1, fin + 5):
        ws.row_dimensions[r].height = 15.0
    ws.row_dimensions[1].height = 30
    for r in [2,3,4,5]: ws.row_dimensions[r].height = 22
    for r in [7,8]: ws.row_dimensions[r].height = 18

    _all_cols = list("BCDEFGHIJKLMN")
    for r, txt, bold, sz in [(1,empresa,True,16),(2,nit,False,13),
                              (3,"ESTADO DE SITUACIÓN FINANCIERA",True,15),
                              (4,periodo,False,12),(5,"(En pesos colombianos - $)",False,11)]:
        for col in _all_cols:
            ws[f"{col}{r}"].fill = esf_azul_osc
        c = ws[f"B{r}"]; c.value = txt
        c.font = Font(bold=bold, size=sz, name="Calibri", color="FFFFFF")

    ws.row_dimensions[6].height = 6
    for col in _all_cols:
        ws[f"{col}6"].fill = esf_azul_med
        ws[f"{col}7"].fill = esf_azul_med
        ws[f"{col}8"].fill = esf_azul_med

    f_act, f_ant = fechas if fechas else (periodo, "Período anterior")
    for col, val in [("C","NOTA"),("D",f_act),("F",f_ant),("J","NOTA"),("K",f_act),("M",f_ant)]:
        c = ws[f"{col}7"]; c.value = val
        c.font = Font(bold=True, size=11, name="Calibri", color="FFFFFF")
        c.alignment = A("center")
        if isinstance(val, datetime.date):
            c.number_format = FMT_FECHA_XL
    for col in ["D","F","K","M"]:
        c = ws[f"{col}8"]; c.value = "$"
        c.font = Font(bold=True, size=11, name="Calibri", color="FFFFFF")
        c.alignment = A("center")

    ws.row_dimensions[9].height = 18
    for col in _all_cols:
        ws[f"{col}9"].fill = esf_azul_cla
    ws["B9"].value = "ACTIVOS"
    ws["B9"].font = Font(bold=True, size=13, name="Calibri", color="1E3A5F")
    ws["I9"].value = "PASIVOS Y PATRIMONIO"
    ws["I9"].font = Font(bold=True, size=13, name="Calibri", color="1E3A5F")
    ws["B11"].value = "Activos corrientes:"; ws["B11"].font = F(size=13)
    ws["I11"].value = "Pasivos corrientes:"; ws["I11"].font = F(size=13)

    def lineas(col_et, col_a, col_b, mapa, fila_de):
        for row_n, g in mapa:
            fila = fila_de(row_n)
            srcs = ((col_a, esf), (col_b, esf_ant))
            if _oculta(catalogo, g, [s["grupos"].get(g, 0) for _, s in srcs if s is not None]):
                continue
            ws[f"{col_et}{fila}"].value = "  " + _etiqueta(catalogo, g, NOMBRE_ESF[g].strip())
            ws[f"{col_et}{fila}"].font = F(size=13)
            ws[f"{col_et}{fila}"].alignment = A("left")
            for col, src in srcs:
                if src is None:
                    continue
                c = ws[f"{col}{fila}"]
                c.value = src["grupos"].get(g, 0) or None
                c.number_format = FMT_COP_XL
                c.font = F(size=13)

    def extras_en(col_et, col_a, col_b, seccion, filas):
        """Categorías añadidas por el usuario, una por fila, en las filas que les tocan."""
        for fila, nombre in zip(filas, ext[seccion]):
            ws[f"{col_et}{fila}"].value = "  " + nombre
            ws[f"{col_et}{fila}"].font = F(size=13)
            ws[f"{col_et}{fila}"].alignment = A("left")
            for col, src in ((col_a, esf), (col_b, esf_ant)):
                if src is None:
                    continue
                c = ws[f"{col}{fila}"]
                c.value = src.get("extras", {}).get(seccion, {}).get(nombre, 0) or None
                c.number_format = FMT_COP_XL
                c.font = F(size=13)

    def subtotal(col_et, col_a, col_b, fila, texto, mapa, seccion=None):
        ws[f"{col_et}{fila}"].value = texto; ws[f"{col_et}{fila}"].font = F(size=13)
        for col, src in ((col_a, esf), (col_b, esf_ant)):
            if src is None:
                continue
            c = ws[f"{col}{fila}"]
            c.value = (sum(src["grupos"].get(g, 0) for _, g in mapa)
                       + sum(src.get("extras", {}).get(seccion, {}).values()))
            c.number_format = FMT_SUB_XL
            c.font = F(size=13); c.border = Border(bottom=thin())

    def total(col_et, col_a, col_b, fila, texto, cols_fill, fn):
        for col in cols_fill:
            ws[f"{col}{fila}"].fill = esf_azul_cla
        ws[f"{col_et}{fila}"].value = texto
        ws[f"{col_et}{fila}"].font = Font(bold=True, size=14, name="Calibri", color="1E3A5F")
        for col, src in ((col_a, esf), (col_b, esf_ant)):
            if src is None:
                continue
            c = ws[f"{col}{fila}"]
            c.value = fn(src); c.number_format = FMT_COP_XL
            c.font = Font(bold=True, size=14, name="Calibri", color="1E3A5F")
            c.border = Border(bottom=double())

    act_cte = [(12,"EFECTIVO Y EQUIVALENTE AL EFECTIVO"), (14,"ACTIVOS POR IMPUESTOS"),
               (15,"CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES"),
               (16,"CUENTAS POR COBRAR A PARTES RELACIONADAS")]
    act_nct = [(25,"OTROS ACTIVOS FINANCIEROS NO CTE"), (26,"ACTIVOS POR IMPUESTOS DIFERIDOS")]
    pas_cte = [(12,"OTROS PASIVOS NO FINANCIEROS "), (14,"PASIVOS POR IMPUESTOS"),
               (15,"CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR"),
               (16,"CUENTAS POR PAGAR A PARTES RELACIONADAS"), (18,"BENEFICIOS A LOS EMPLEADOS")]
    pas_nct = [(23,"CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR NO CORRIENTES"),
               (24,"PASIVOS POR IMPUESTOS DIFERIDOS")]

    lineas("B","D","F",act_cte, L); extras_en("B","D","F","Activo corriente", f_ac)
    subtotal("B","D","F",L(19),"Total activos corrientes",act_cte,"Activo corriente")
    ws[f"B{L(24)}"].value = "Activos no corrientes:"; ws[f"B{L(24)}"].font = F(size=13)
    lineas("B","D","F",act_nct, L); extras_en("B","D","F","Activo no corriente", f_an)
    subtotal("B","D","F",L(28),"Total activos no corrientes",act_nct,"Activo no corriente")
    total("B","D","F",fin,"TOTAL ACTIVOS",list("BCDEFG"), lambda s: s["total_activo"])

    lineas("I","K","M",pas_cte, R); extras_en("I","K","M","Pasivo corriente", f_pc)
    subtotal("I","K","M",R(20),"Total pasivos corrientes",pas_cte,"Pasivo corriente")
    ws[f"I{R(22)}"].value = "Pasivos no corrientes:"; ws[f"I{R(22)}"].font = F(size=13)
    lineas("I","K","M",pas_nct, R); extras_en("I","K","M","Pasivo no corriente", f_pn)
    subtotal("I","K","M",R(26),"Total pasivos no corrientes",pas_nct,"Pasivo no corriente")
    total("I","K","M",R(28),"TOTAL PASIVOS",list("HIJKLMN"), lambda s: s["total_pasivo"])

    ws[f"I{R(30)}"].value = "Patrimonio:"; ws[f"I{R(30)}"].font = F(size=13)
    for r, clave, lbl in [(31,"capital","  Capital emitido"), (32,"superavit","  Superávit de capital"),
                          (33,"acumulada","  Utilidad acumulada"), (34,"periodo","  Utilidad del periodo"),
                          (35,"reservas","  Reservas")]:
        fila = R(r)
        ws[f"I{fila}"].value = lbl; ws[f"I{fila}"].font = F(size=13); ws[f"I{fila}"].alignment = A("left")
        for col, src in (("K", esf), ("M", esf_ant)):
            if src is None:
                continue
            c = ws[f"{col}{fila}"]
            c.value = src["patrimonio"].get(clave, 0) or None
            c.number_format = FMT_COP_XL; c.font = F(size=13)
    total("I","K","M",R(36),"TOTAL PATRIMONIO",list("HIJKLMN"), lambda s: s["total_patrimonio"])
    total("I","K","M",fin,"TOTAL PASIVOS Y PATRIMONIO",list("HIJKLMN"),
          lambda s: s["total_pasivo"] + s["total_patrimonio"])

    ws[f"B{fin + 2}"].value = "Las notas adjuntas forman parte integral de estos estados financieros."
    ws[f"B{fin + 2}"].font = F(size=11)


ERI_IDS = {"ing_ord": "INGRESOS DE ACTIVIDADES ORDINARIAS", "otros_ing": "OTROS INGRESOS",
           "gtos_adm": "GASTOS DE ADMINISTRACION", "otros_gto": "OTROS GASTOS",
           "ing_fin": "INGRESOS FINANCIEROS", "gto_fin": "GASTOS FINANCIEROS",
           "impuesto": "PROVISION DE IMPUESTOS"}


def generar_hoja_eri(ws, empresa, nit, periodo, eri, eri_ant=None, anios=None, catalogo=None):
    """eri / eri_ant: resultado de estados.lineas_eri (ingresos +, gastos −).
       eri_ant None → la columna F queda en blanco. anios: (año actual, año anterior).
       Las categorías añadidas usan las filas 19 y 20; si hay más, se abren filas nuevas antes de la utilidad."""
    from openpyxl.styles import PatternFill as _PF
    eri_azul_osc = _PF("solid", fgColor="1E3A5F")
    eri_azul_med = _PF("solid", fgColor="2E6DA4")
    eri_azul_cla = _PF("solid", fgColor="D6E4F0")

    nombres = sorted(set(eri.get("extras", {})) | set((eri_ant or {}).get("extras", {})))
    filas_x, k = _filas_libres([19, 20], 21, len(nombres))
    S = lambda r: r + (k if r >= 21 else 0)           # base → fila real

    anchos = {"A":0.9,"B":43.9,"C":6.1,"D":20.0,"E":2.6,"F":20.0,"G":9.0}
    for col, w in anchos.items():
        ws.column_dimensions[col].width = w
    for r in range(1, 36 + k):
        ws.row_dimensions[r].height = 15.0
    for r, h in [(1,30),(2,22),(3,22),(4,20),(5,18),(6,18),(7,18),(8,18)]:
        ws.row_dimensions[r].height = h

    _eri_cols = list("BCDEFG")
    for r, txt, bold, sz in [(1,empresa,True,16),(2,nit,False,13),
                              (3,"ESTADO DE RESULTADOS INTEGRAL",True,15),
                              (4,periodo,False,12),(5,"(En pesos colombianos - $)",False,11)]:
        for col in _eri_cols:
            ws[f"{col}{r}"].fill = eri_azul_osc
        c = ws[f"B{r}"]; c.value = txt
        c.font = Font(bold=bold, size=sz, name="Calibri", color="FFFFFF")

    for col in _eri_cols:
        for r in (6, 7, 8):
            ws[f"{col}{r}"].fill = eri_azul_med
    for col in ("D", "F"):
        c = ws[f"{col}6"]; c.value = "Acumulado"
        c.font = Font(bold=True, size=12, name="Calibri", color="FFFFFF"); c.alignment = A("center")
    c = ws["C7"]; c.value = "NOTA"
    c.font = Font(bold=True, size=11, name="Calibri", color="FFFFFF"); c.alignment = A("center")
    a_act, a_ant = anios if anios else ("", "")
    for col, val in [("D", a_act), ("F", a_ant)]:
        c = ws[f"{col}7"]; c.value = val
        c.font = Font(bold=True, size=11, name="Calibri", color="FFFFFF"); c.alignment = A("center")
    for col in ("D", "F"):
        c = ws[f"{col}8"]; c.value = "$"
        c.font = Font(bold=True, size=11, name="Calibri", color="FFFFFF"); c.alignment = A("center")

    # (fila base, etiqueta, nota, clave en lineas_eri, negrita, borde)
    lineas = [
        (10, "Ingresos de actividades ordinarias", 13,   "ing_ord",        False, None),
        (12, "Ganancia bruta",                     None, "ganancia_bruta", True,  None),
        (14, "Otros ingresos",                     14,   "otros_ing",      False, None),
        (15, "Gastos de administración",           15,   "gtos_adm",       False, None),
        (16, "Otros gastos",                       16,   "otros_gto",      False, None),
        (17, "Ingresos financieros",               17,   "ing_fin",        False, None),
        (18, "Gastos financieros",                 16,   "gto_fin",        False, None),
        (21, "Utilidad antes de impuesto",         None, "util_ai",        True,  None),
        (23, "Ingreso (gasto) por impuesto",       19,   "impuesto",       False, None),
        (25, "Utilidad (pérdida) del periodo",     None, "util_per",       True,  None),
        (29, "Resultado integral total",           None, "util_per",       True,  "double"),
    ]
    for row_base, label, nota, clave, bold, border in lineas:
        row_n = S(row_base)
        if clave in ERI_IDS and _oculta(catalogo, ERI_IDS[clave],
                                        [s[clave] for s in (eri, eri_ant) if s is not None]):
            continue
        if clave in ERI_IDS:
            label = _etiqueta(catalogo, ERI_IDS[clave], label)
        if bold:
            for col in _eri_cols:
                ws[f"{col}{row_n}"].fill = eri_azul_cla
        color = "1E3A5F" if bold else "000000"
        ws[f"B{row_n}"].value = label
        ws[f"B{row_n}"].font = Font(bold=bold, size=13, name="Calibri", color=color)
        if nota:
            ws[f"C{row_n}"].value = nota; ws[f"C{row_n}"].font = F(size=13)
            ws[f"C{row_n}"].alignment = A("center")
        for col, src in (("D", eri), ("F", eri_ant)):
            if src is None:
                continue
            c = ws[f"{col}{row_n}"]
            c.value = src[clave] or None
            c.number_format = FMT_COP_XL
            c.font = Font(bold=bold, size=13, name="Calibri", color=color)
            if border == "double":
                c.border = Border(bottom=double())

    # Categorías añadidas por el usuario (antes de impuesto)
    for fila, nombre in zip(filas_x, nombres):
        ws[f"B{fila}"].value = nombre
        ws[f"B{fila}"].font = Font(bold=False, size=13, name="Calibri", color="000000")
        for col, src in (("D", eri), ("F", eri_ant)):
            if src is None:
                continue
            c = ws[f"{col}{fila}"]
            c.value = src.get("extras", {}).get(nombre, 0) or None
            c.number_format = FMT_COP_XL
            c.font = Font(bold=False, size=13, name="Calibri", color="000000")

    ws[f"B{S(31)}"].value = "Las notas adjuntas forman parte integral de estos estados financieros."
    ws[f"B{S(31)}"].font = F(size=12)


def generar_hoja_er_mensualizado(ws, empresa, df_eri_raw, catalogo=None):
    """Hoja ER MENSUALIZADO: estado de resultados mes a mes con el detalle de cuentas.

    Los ingresos se muestran en positivo (son el saldo con el signo cambiado) y los costos y gastos también en
    positivo (restan en los subtotales). Las columnas de cada mes son el movimiento de ese mes y ACUMULADO es la
    suma de los meses, igual al resultado del año hasta el corte."""
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter

    MESES = [m for m in MESES_ORDEN if m in df_eri_raw["Mes"].unique()]
    n = len(MESES)
    df_raw = df_eri_raw.copy()
    df_raw["_cod"] = df_raw["cod"].astype(str) if "cod" in df_raw.columns else df_raw["Nombre cuenta"].astype(str)
    nombres = (df_raw.drop_duplicates("_cod").set_index("_cod")["Nombre cuenta"].astype(str).str.strip().to_dict())

    pivot_grupo = (df_raw.groupby(["Grupo", "Mes"])["Saldo Mes"].sum()
                   .unstack(fill_value=0).reindex(columns=MESES, fill_value=0))
    pivot_cuenta = (df_raw.groupby(["_cod", "Grupo", "Mes"])["Saldo Mes"].sum()
                    .unstack(fill_value=0).reindex(columns=MESES, fill_value=0).reset_index())

    azul_osc = PatternFill("solid", fgColor="1E3A5F")
    azul_med = PatternFill("solid", fgColor="2E6DA4")
    azul_cla = PatternFill("solid", fgColor="D6E4F0")
    blanco = Font(color="FFFFFF", bold=True, size=11, name="Calibri")
    negro_b = Font(bold=True, size=10, name="Calibri")
    negro_n = Font(bold=False, size=10, name="Calibri")
    centro = Alignment(horizontal="center", vertical="center")
    izq = Alignment(horizontal="left", vertical="center")

    def fmt_num(cell):
        cell.number_format = '#,##0_);(#,##0);0_)'
        cell.alignment = Alignment(horizontal="right", vertical="center")

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 46
    for i in range(n):
        ws.column_dimensions[get_column_letter(i + 3)].width = 16
    ws.column_dimensions[get_column_letter(n + 3)].width = 18

    ws.row_dimensions[1].height = 20
    ws.cell(1, 2, empresa).font = Font(bold=True, size=13, name="Calibri")
    ws.row_dimensions[2].height = 22
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=n + 3)
    c = ws.cell(2, 2, "ESTADO DE RESULTADOS INTEGRAL  MENSUALIZADO - CONSOLIDADO")
    c.font = blanco; c.fill = azul_osc; c.alignment = centro
    ws.row_dimensions[4].height = 18
    for i, m in enumerate(MESES):
        c = ws.cell(4, i + 3, MESES_ABREV.get(m, m[:3]).upper() + " ")
        c.font = blanco; c.fill = azul_med; c.alignment = centro
    c = ws.cell(4, n + 3, "ACUMULADO")
    c.font = blanco; c.fill = azul_med; c.alignment = centro

    def serie(g, signo):
        """Valor de una categoría en cada mes: signo −1 para ingresos y +1 para costos y gastos."""
        if g in pivot_grupo.index:
            return {m: signo * float(pivot_grupo.loc[g, m]) for m in MESES}
        return {m: 0.0 for m in MESES}

    nombre = lambda g, defecto: _etiqueta(catalogo, g, defecto)
    ING, GAD = "INGRESOS DE ACTIVIDADES ORDINARIAS", "GASTOS DE ADMINISTRACION"
    OGA, GFI = "OTROS GASTOS", "GASTOS FINANCIEROS"
    OIN, IFI, PRO = "OTROS INGRESOS", "INGRESOS FINANCIEROS", "PROVISION DE IMPUESTOS"
    extras = [g for g in pivot_grupo.index if g not in GRUPOS_ERI]

    ing, gad, oga, gfi = serie(ING, -1), serie(GAD, 1), serie(OGA, 1), serie(GFI, 1)
    oin, ifi, pro = serie(OIN, -1), serie(IFI, -1), serie(PRO, 1)
    ext = {g: serie(g, -1) for g in extras}                 # extras: positivo = ingreso, negativo = gasto
    costo = {m: 0.0 for m in MESES}
    ub = {m: ing[m] - costo[m] for m in MESES}
    uop = {m: ub[m] - gad[m] for m in MESES}
    uai = {m: uop[m] - oga[m] - gfi[m] + oin[m] + ifi[m] + sum(ext[g][m] for g in extras) for m in MESES}
    unet = {m: uai[m] - pro[m] for m in MESES}

    # (categoría o None, etiqueta, valores por mes, es_subtotal, con detalle de cuentas, signo del detalle)
    estructura = [
        (ING, nombre(ING, "Ingresos de actividades ordinarias"), ing, False, True, -1),
        (None, "VENTAS NETAS", ing, True, False, 0),
        (None, "Costo del servicio", costo, False, False, 0),
        (None, "UTILIDAD BRUTA", ub, True, False, 0),
        (GAD, nombre(GAD, "Gastos Administración"), gad, False, True, 1),
        (None, "GASTOS DE OPERACION", gad, True, False, 0),
        (None, "UTILIDAD OPERATIVA", uop, True, False, 0),
        (OGA, nombre(OGA, "Otros gastos"), oga, False, True, 1),
        (GFI, nombre(GFI, "Gastos financieros"), gfi, False, True, 1),
        (OIN, nombre(OIN, "Otros ingresos"), oin, False, True, -1),
        (IFI, nombre(IFI, "Ingresos financieros"), ifi, False, True, -1),
        (None, "Diferencia en cambio neta", {m: 0.0 for m in MESES}, False, False, 0),
        *[(g, g + " (ingreso +, gasto −)", ext[g], False, True, -1) for g in extras],
        (None, "UTILIDAD ANTES DE IMPTOS", uai, True, False, 0),
        (PRO, nombre(PRO, "Provisión impuesto de renta"), pro, False, True, 1),
        (None, "UTILIDAD (PERDIDA) NETA", unet, True, False, 0),
    ]

    def escribir(fila, vals, fuente, relleno=None):
        for i, m in enumerate(MESES):
            cell = ws.cell(fila, i + 3, vals[m])
            fmt_num(cell); cell.font = fuente
            if relleno: cell.fill = relleno
        cell = ws.cell(fila, n + 3, sum(vals.values()))
        fmt_num(cell); cell.font = fuente
        if relleno: cell.fill = relleno

    fila = 5
    for grupo, etiqueta, vals, es_sub, con_detalle, signo in estructura:
        ws.row_dimensions[fila].height = 16
        if es_sub:
            c = ws.cell(fila, 2, etiqueta); c.font = negro_b; c.fill = azul_cla
            escribir(fila, vals, negro_b, azul_cla)
            fila += 1
            continue
        ws.cell(fila, 2, etiqueta).font = negro_n
        escribir(fila, vals, negro_n)
        fila += 1
        if con_detalle and grupo in pivot_grupo.index:
            for _, cr in pivot_cuenta[pivot_cuenta["Grupo"] == grupo].iterrows():
                ws.row_dimensions[fila].height = 15
                c = ws.cell(fila, 2, "          " + f"{cr['_cod']}  {nombres.get(cr['_cod'], '')}".strip())
                c.font = negro_n; c.alignment = izq
                escribir(fila, {m: signo * float(cr[m]) if m in cr.index else 0.0 for m in MESES}, negro_n)
                fila += 1

    ws.auto_filter.ref = f"B4:{get_column_letter(n + 3)}4"


def generar_hoja_consol(ws, empresa, df_eri_raw, grupos=None):
    """Hoja CONSOL: todos los grupos ERI, detalle de cuentas por mes + ACUMULADO.

    Cubre TODOS los GRUPOS_ERI (no sólo Gastos).
    Columnas: Nombre cuenta | Ene | Feb | ... | ACUMULADO
    ACUMULADO de cada grupo = suma YTD de todas sus cuentas (coincide con ERI).
    """
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter

    MESES = [m for m in MESES_ORDEN if m in df_eri_raw["Mes"].unique()]
    MESES_ABR = [MESES_ABREV.get(m, m[:3]).upper() for m in MESES]
    n_mes = len(MESES)
    # total columnas: col A (descripción) + meses + ACUMULADO
    N_COLS = 1 + n_mes + 1

    azul_osc  = PatternFill("solid", fgColor="1E3A5F")
    azul_med  = PatternFill("solid", fgColor="2E6DA4")
    azul_cla  = PatternFill("solid", fgColor="D6E4F0")
    gris_alt  = PatternFill("solid", fgColor="F2F4F7")
    blanco    = Font(color="FFFFFF", bold=True, size=11, name="Calibri")
    negro_b   = Font(bold=True,  size=10, name="Calibri")
    negro_n   = Font(bold=False, size=10, name="Calibri")
    izq       = Alignment(horizontal="left",  vertical="center")
    der       = Alignment(horizontal="right", vertical="center")

    thin_s  = Side(border_style="thin",   color="CCCCCC")
    thick_s = Side(border_style="medium", color="2E6DA4")
    borde_n = Border(left=thin_s,  right=thin_s,  top=thin_s,  bottom=thin_s)
    borde_g = Border(left=thick_s, right=thick_s, top=thick_s, bottom=thick_s)

    def fmt_num(cell, bold=False):
        cell.number_format = FMT_COP_CERO_XL
        cell.alignment = der
        cell.font = negro_b if bold else negro_n

    # Anchos de columna
    ws.column_dimensions["A"].width = 50
    for j in range(2, N_COLS):
        ws.column_dimensions[get_column_letter(j)].width = 15
    ws.column_dimensions[get_column_letter(N_COLS)].width = 18  # ACUMULADO

    # Fila 1: título fusionado
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=N_COLS)
    c = ws.cell(1, 1, f"CONSOLIDADO ESTADO DE RESULTADOS — {empresa}")
    c.font = blanco; c.fill = azul_osc
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    # Fila 2: encabezados
    ws.row_dimensions[2].height = 18
    c = ws.cell(2, 1, "Grupo / Cuenta"); c.font = blanco; c.fill = azul_med
    c.alignment = Alignment(horizontal="center", vertical="center")
    for j, abr in enumerate(MESES_ABR, 2):
        c = ws.cell(2, j, abr); c.font = blanco; c.fill = azul_med
        c.alignment = Alignment(horizontal="center", vertical="center")
    c = ws.cell(2, N_COLS, "ACUMULADO"); c.font = blanco; c.fill = azul_med
    c.alignment = Alignment(horizontal="center", vertical="center")

    # Preparar pivot por cuenta × mes
    df_raw = df_eri_raw.copy()
    df_raw["_cuenta"] = df_raw["Nombre cuenta"].str.strip()
    pivot_cta = (df_raw.groupby(["_cuenta", "Grupo", "Mes"])["Saldo Mes"].sum()
                 .unstack(fill_value=0).reindex(columns=MESES, fill_value=0)
                 .reset_index())

    # Mapeo grupo → (etiqueta sección, etiqueta total)
    LABEL_GRUPO = {
        "INGRESOS DE ACTIVIDADES ORDINARIAS": ("INGRESOS DE ACTIVIDADES ORDINARIAS",  "TOTAL INGRESOS ORDINARIOS"),
        "OTROS INGRESOS":                     ("OTROS INGRESOS",                      "TOTAL OTROS INGRESOS"),
        "GASTOS DE ADMINISTRACION":           ("GASTOS DE ADMINISTRACIÓN",            "TOTAL GASTOS DE ADMINISTRACIÓN"),
        "OTROS GASTOS":                       ("OTROS GASTOS",                        "TOTAL OTROS GASTOS"),
        "INGRESOS FINANCIEROS":               ("INGRESOS FINANCIEROS",                "TOTAL INGRESOS FINANCIEROS"),
        "GASTOS FINANCIEROS":                 ("GASTOS NO OPERACIONALES",             "TOTAL GASTOS NO OPERACIONALES"),
        "PROVISION DE IMPUESTOS":             ("PROVISIÓN DE IMPUESTOS",              "TOTAL PROVISIÓN DE IMPUESTOS"),
    }

    fila = 3
    totales_gran_mes = {m: 0.0 for m in MESES}

    for grupo_key in (grupos or GRUPOS_ERI):
        cuentas_grp = pivot_cta[pivot_cta["Grupo"] == grupo_key]
        if cuentas_grp.empty:
            continue

        titulo_secc, titulo_total = LABEL_GRUPO.get(grupo_key, (grupo_key, f"TOTAL {grupo_key}"))

        # Fila encabezado de grupo
        ws.row_dimensions[fila].height = 16
        c = ws.cell(fila, 1, titulo_secc)
        c.font = negro_b; c.fill = azul_cla; c.alignment = izq; c.border = borde_g
        for j in range(2, N_COLS + 1):
            cell = ws.cell(fila, j); cell.fill = azul_cla; cell.border = borde_n
        fila += 1

        totales_sec_mes = {m: 0.0 for m in MESES}

        for ri, (_, cr) in enumerate(cuentas_grp.iterrows()):
            ws.row_dimensions[fila].height = 15
            lbl = str(cr["_cuenta"])
            fill_row = gris_alt if ri % 2 == 0 else None

            c = ws.cell(fila, 1, "  " + lbl)
            c.font = negro_n; c.alignment = izq; c.border = borde_n
            if fill_row: c.fill = fill_row

            row_acum = 0.0
            for j, m in enumerate(MESES, 2):
                v = abs(float(cr[m])) if m in cr.index else 0.0
                totales_sec_mes[m] += v
                cell = ws.cell(fila, j, v)
                fmt_num(cell); cell.border = borde_n
                if fill_row: cell.fill = fill_row
                row_acum += v

            cell = ws.cell(fila, N_COLS, row_acum)
            fmt_num(cell); cell.border = borde_n
            if fill_row: cell.fill = fill_row
            fila += 1

        # Fila total de sección
        ws.row_dimensions[fila].height = 16
        c = ws.cell(fila, 1, titulo_total)
        c.font = negro_b; c.fill = azul_cla; c.alignment = izq; c.border = borde_g
        sec_acum = 0.0
        for j, m in enumerate(MESES, 2):
            v = totales_sec_mes[m]
            totales_gran_mes[m] += v
            cell = ws.cell(fila, j, v)
            fmt_num(cell, bold=True); cell.fill = azul_cla; cell.border = borde_n
            sec_acum += v
        cell = ws.cell(fila, N_COLS, sec_acum)
        fmt_num(cell, bold=True); cell.fill = azul_cla; cell.border = borde_n
        fila += 1

        # Espacio entre secciones
        ws.row_dimensions[fila].height = 6
        fila += 1

    # Fila gran total
    ws.row_dimensions[fila].height = 18
    c = ws.cell(fila, 1, "TOTAL GENERAL")
    c.font = Font(bold=True, size=11, color="FFFFFF", name="Calibri"); c.fill = azul_osc
    c.alignment = izq
    gt_acum = 0.0
    for j, m in enumerate(MESES, 2):
        v = totales_gran_mes[m]
        cell = ws.cell(fila, j, v)
        cell.number_format = FMT_COP_CERO_XL; cell.alignment = der
        cell.font = Font(bold=True, size=11, color="FFFFFF", name="Calibri")
        cell.fill = azul_osc
        gt_acum += v
    cell = ws.cell(fila, N_COLS, gt_acum)
    cell.number_format = FMT_COP_CERO_XL; cell.alignment = der
    cell.font = Font(bold=True, size=11, color="FFFFFF", name="Calibri")
    cell.fill = azul_osc

    ws.freeze_panes = "B3"


def _escribir_df_en_hoja(ws, df, index=True):
    """Escribe un DataFrame en un Worksheet de openpyxl sin pandas ExcelWriter."""
    from openpyxl.utils import get_column_letter
    if index:
        ws.append([""] + list(df.columns))
        for row_idx, (idx_val, row) in enumerate(df.iterrows()):
            ws.append([str(idx_val)] + [
                float(v) if isinstance(v, (int, float)) and not pd.isna(v) else str(v)
                for v in row
            ])
    else:
        ws.append(list(df.columns))
        for _, row in df.iterrows():
            ws.append([
                float(v) if isinstance(v, (int, float)) and not pd.isna(v) else str(v)
                for v in row
            ])


def generar_hoja_anexo(ws, df_raw_src, titulo, es_pivot=True, grupos_orden=None, etiquetas=None):
    """Formatea una hoja de Anexo con jerarquía Grupo → Cuenta → Tercero por mes.

    es_pivot=True  → expansión jerárquica: Grupo (subtotal) > Cuenta > Tercero
    es_pivot=False → tabla de detalle plano (Codigo, Nombre cuenta, Nit, Nombre tercero, Mes, Saldo Mes…)
    """
    from openpyxl.styles import PatternFill
    from openpyxl.utils import get_column_letter

    azul_osc  = PatternFill("solid", fgColor="1E3A5F")
    azul_med  = PatternFill("solid", fgColor="2E6DA4")
    azul_cla  = PatternFill("solid", fgColor="D6E4F0")
    gris_alt  = PatternFill("solid", fgColor="F2F4F7")

    blanco    = Font(color="FFFFFF", bold=True, size=11, name="Calibri")
    negro_b   = Font(bold=True,  size=10, name="Calibri")
    negro_n   = Font(bold=False, size=10, name="Calibri")
    negro_it  = Font(bold=False, size=9,  name="Calibri", italic=True, color="444444")
    centro    = Alignment(horizontal="center", vertical="center", wrap_text=True)
    izq       = Alignment(horizontal="left",   vertical="center", wrap_text=False)
    der       = Alignment(horizontal="right",  vertical="center")

    thin_s  = Side(border_style="thin",   color="CCCCCC")
    thick_s = Side(border_style="medium", color="2E6DA4")
    borde_n = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
    borde_g = Border(left=thick_s, right=thin_s, top=thick_s, bottom=thick_s)  # grupos

    def fmt_num(cell, bold=False):
        cell.number_format = FMT_COP_CERO_XL
        cell.alignment = der
        cell.font = negro_b if bold else negro_n

    # ────────────────────────────────────────────────────────────────────────────
    if es_pivot:
        # Pivot jerárquico: Grupo → Cuenta → Tercero × Meses
        df = df_raw_src.copy()
        MESES = [m for m in MESES_ORDEN if m in df["Mes"].unique()]
        n_mes = len(MESES)
        n_cols = 1 + n_mes + 1   # col Descripción + meses + Total general

        # Anchos
        ws.column_dimensions["A"].width = 52
        for j in range(2, n_cols + 1):
            ws.column_dimensions[get_column_letter(j)].width = 20 if j == n_cols else 15

        # Fila 1: título
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        c = ws.cell(1, 1, titulo); c.font = blanco; c.fill = azul_osc
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22

        # Fila 2: encabezados
        ws.row_dimensions[2].height = 18
        c = ws.cell(2, 1, "Grupo / Cuenta / Tercero"); c.font = blanco; c.fill = azul_med; c.alignment = centro
        for j, m in enumerate(MESES, 2):
            c = ws.cell(2, j, MESES_ABREV.get(m, m[:3]).upper())
            c.font = blanco; c.fill = azul_med; c.alignment = centro
        c = ws.cell(2, n_cols, "TOTAL"); c.font = blanco; c.fill = azul_med; c.alignment = centro

        # Pivot base: Grupo × Mes
        piv_grp = (df.groupby(["Grupo", "Mes"])["Saldo Mes"].sum()
                   .unstack(fill_value=0).reindex(columns=MESES, fill_value=0))
        # Pivot cuenta: Cuenta × Mes (clave = Nombre cuenta)
        # Las cuentas se agrupan por CÓDIGO (el nombre puede repetirse en cuentas distintas)
        df["_cuenta"] = df["cod"].astype(str)
        etiquetas = (df.drop_duplicates(["Grupo", "_cuenta"])
                     .set_index(["Grupo", "_cuenta"])["Nombre cuenta"].astype(str).str.strip().to_dict())
        piv_cta = (df.groupby(["_cuenta", "Grupo", "Mes"])["Saldo Mes"].sum()
                   .unstack(fill_value=0).reindex(columns=MESES, fill_value=0).reset_index())
        # Pivot tercero: Tercero × Mes (clave = Nit + Nombre tercero)
        df["_tercero"] = df["Nit"].astype(str).str.strip() + "  " + df["Nombre tercero"].fillna("").astype(str).str.strip()
        piv_ter = (df.groupby(["_tercero", "_cuenta", "Grupo", "Mes"])["Saldo Mes"].sum()
                   .unstack(fill_value=0).reindex(columns=MESES, fill_value=0).reset_index())

        orden_grp = grupos_orden if grupos_orden else list(piv_grp.index)

        # Esquema de Excel: el botón +/− queda en la fila del grupo o de la cuenta (arriba del detalle)
        ws.sheet_properties.outlinePr.summaryBelow = False

        fila = 3
        for grp in orden_grp:
            if grp not in piv_grp.index:
                continue
            # ── Fila grupo (subtotal) ──
            ws.row_dimensions[fila].height = 16
            c = ws.cell(fila, 1, (etiquetas or {}).get(grp, grp)); c.font = negro_b; c.fill = azul_cla; c.alignment = izq; c.border = borde_g
            vals_g = [piv_grp.loc[grp, m] for m in MESES]
            tot_g = sum(vals_g)
            for j, v in enumerate(vals_g, 2):
                cell = ws.cell(fila, j, v)
                fmt_num(cell, bold=True); cell.fill = azul_cla; cell.border = borde_n
            cell = ws.cell(fila, n_cols, tot_g)
            fmt_num(cell, bold=True); cell.fill = azul_cla; cell.border = borde_n
            ws.row_dimensions[fila].collapsed = True
            fila += 1

            # ── Filas de cuentas dentro del grupo ──
            ctas = piv_cta[piv_cta["Grupo"] == grp]
            for _, cr in ctas.iterrows():
                cta_key = str(cr["_cuenta"])
                cta_lbl = f"{cta_key}  {etiquetas.get((grp, cta_key), '')}".strip()
                vals_c = [cr[m] if m in cr.index else 0 for m in MESES]
                tot_c  = sum(vals_c)

                ws.row_dimensions[fila].height = 15
                c = ws.cell(fila, 1, "  " + cta_lbl); c.font = negro_n; c.alignment = izq; c.border = borde_n
                for j, v in enumerate(vals_c, 2):
                    cell = ws.cell(fila, j, v)
                    fmt_num(cell); cell.border = borde_n
                cell = ws.cell(fila, n_cols, tot_c)
                fmt_num(cell); cell.border = borde_n
                ws.row_dimensions[fila].outlineLevel = 1      # cuenta: nivel 1, contraída
                ws.row_dimensions[fila].hidden = True
                ws.row_dimensions[fila].collapsed = True
                fila += 1

                # ── Filas de terceros dentro de la cuenta ──
                terceros = piv_ter[(piv_ter["Grupo"] == grp) & (piv_ter["_cuenta"] == cta_key)]
                for _, tr in terceros.iterrows():
                    ter_lbl = str(tr["_tercero"])
                    if ter_lbl.strip().lower() in ("", "nan"):
                        continue
                    vals_t = [tr[m] if m in tr.index else 0 for m in MESES]
                    tot_t  = sum(vals_t)
                    ws.row_dimensions[fila].height = 14
                    fill_t = gris_alt if fila % 2 == 0 else None
                    c = ws.cell(fila, 1, "      " + ter_lbl); c.font = negro_it; c.alignment = izq; c.border = borde_n
                    if fill_t: c.fill = fill_t
                    for j, v in enumerate(vals_t, 2):
                        cell = ws.cell(fila, j, v)
                        fmt_num(cell); cell.border = borde_n
                        if fill_t: cell.fill = fill_t
                    cell = ws.cell(fila, n_cols, tot_t)
                    fmt_num(cell); cell.border = borde_n
                    if fill_t: cell.fill = fill_t
                    ws.row_dimensions[fila].outlineLevel = 2  # tercero: nivel 2, contraído
                    ws.row_dimensions[fila].hidden = True
                    fila += 1

        ws.freeze_panes = "B3"

    # ────────────────────────────────────────────────────────────────────────────
    else:
        # Tabla de detalle plano — sin columna Codigo ni Cuenta
        df = df_raw_src.copy()
        for _col_drop in ("Codigo", "Cuenta"):
            if _col_drop in df.columns:
                df = df.drop(columns=[_col_drop])
        columnas = list(df.columns)
        n_cols   = len(columnas)

        # Fila 1: título fusionado
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        c = ws.cell(1, 1, titulo); c.font = blanco; c.fill = azul_osc
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 22

        # Fila 2: encabezados
        ws.row_dimensions[2].height = 18
        for j, col in enumerate(columnas, 1):
            c = ws.cell(2, j, col); c.font = blanco; c.fill = azul_med; c.alignment = centro

        # Anchos por columna
        anchos_det = {
            "Codigo": 12, "Nombre cuenta": 36, "Nit": 15,
            "Nombre tercero": 36, "Mes": 14, "Saldo Mes": 18,
            "Cuenta": 12, "Grupo": 46,
        }
        for j, col in enumerate(columnas, 1):
            ws.column_dimensions[get_column_letter(j)].width = anchos_det.get(col, 16)

        # Filas de datos
        for i, (_, row) in enumerate(df.iterrows(), 3):
            ws.row_dimensions[i].height = 14
            fill = gris_alt if i % 2 == 0 else None

            for j, col in enumerate(columnas, 1):
                val = row[col]
                c = ws.cell(i, j)
                if col == "Saldo Mes":
                    c.value = float(val) if not pd.isna(val) else None
                    c.number_format = FMT_COP_XL; c.alignment = der
                elif col == "Mes":
                    c.value = str(val) if val is not None else ""; c.alignment = centro
                elif col in ("Codigo", "Nit", "Cuenta"):
                    c.value = str(val) if val is not None else ""; c.alignment = centro
                else:
                    c.value = str(val) if val is not None else ""; c.alignment = izq
                c.font = negro_n
                if fill: c.fill = fill
                c.border = borde_n

        ws.freeze_panes = "A3"
        ws.auto_filter.ref = f"A2:{get_column_letter(n_cols)}2"


def generar_excel_eeff(empresa, nit, periodo, esf, eri, pivot_eri, df_eri_raw, df_esf_raw,
                       esf_ant=None, eri_ant=None, fechas=None, anios=None,
                       grupos_esf=None, grupos_eri=None, catalogo=None):
    """esf/eri: resultados de estados.lineas_esf / lineas_eri (con signo de presentación).
       esf_ant/eri_ant: período anterior o None. Hojas en el orden del modelo EEFF."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    etiquetas = {g: d["mostrar"] for g, d in (catalogo or {}).items() if d.get("mostrar")}

    generar_hoja_esf(wb.create_sheet("ESF"), empresa, nit, periodo, esf, esf_ant, fechas, catalogo)
    generar_hoja_anexo(wb.create_sheet("ANEXO ESF"), df_esf_raw,
                       titulo="ANEXO ESF — SALDOS MENSUALES POR GRUPO", es_pivot=True,
                       grupos_orden=grupos_esf or GRUPOS_ESF_ORDEN, etiquetas=etiquetas)
    generar_hoja_eri(wb.create_sheet("ERI"), empresa, nit, periodo, eri, eri_ant, anios, catalogo)
    generar_hoja_anexo(wb.create_sheet("ANEXO ERI"), df_eri_raw,
                       titulo="ANEXO ERI — MOVIMIENTOS MENSUALES POR GRUPO", es_pivot=True,
                       grupos_orden=grupos_eri or GRUPOS_ERI, etiquetas=etiquetas)
    generar_hoja_er_mensualizado(wb.create_sheet("ER MENSUALIZADO"), empresa, df_eri_raw, catalogo)
    generar_hoja_consol(wb.create_sheet("CONSOL"), empresa, df_eri_raw, grupos_eri)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _version_del_codigo() -> str:
    """Cambia cada vez que se modifica esta página o estados.py, para que el caché no devuelva
    un Excel generado con una versión anterior del código."""
    import hashlib
    h = hashlib.md5()
    for ruta in (__file__, E.__file__):
        try:
            with open(ruta, "rb") as f:
                h.update(f.read())
        except OSError:
            pass
    return h.hexdigest()


VERSION_CODIGO = _version_del_codigo()


@st.cache_data(show_spinner=False)
def excel_eeff_en_bytes(empresa, nit, periodo, esf, eri, pivot_eri, df_eri_raw, df_esf_raw,
                        esf_ant, eri_ant, fechas, anios, grupos_esf, grupos_eri, version, catalogo=None):
    """Genera el Excel una sola vez por combinación de datos y opciones (queda en caché)."""
    return generar_excel_eeff(empresa, nit, periodo, esf, eri, pivot_eri, df_eri_raw, df_esf_raw,
                              esf_ant=esf_ant, eri_ant=eri_ant, fechas=fechas, anios=anios,
                              grupos_esf=grupos_esf, grupos_eri=grupos_eri, catalogo=catalogo).getvalue()


@st.cache_data(show_spinner=False)
def codigos_por_categoria(base, reglas):
    """Texto con los códigos que forman cada categoría: los del archivo y, con «+», los de las reglas."""
    d = {}
    for _, r in E.asignacion_actual(base).iterrows():
        d.setdefault(r["Categoría"], []).append(str(r["Código"]))
    for cod, cat in reglas:
        d.setdefault(cat, []).append(f"+{cod}")
    return {k: ", ".join(v) for k, v in d.items()}


def aplicar_config(cambios: dict):
    """Cambia la configuración (categorías, reglas, patrimonio, validaciones, categorías base) conservando lo
    que ya estaba escrito en las demás tablas, y vuelve a dibujar."""
    actual = st.session_state.get("cfg_cur", {})
    for k in ("cat", "reg", "pat", "val", "base", "indc", "indm"):
        df = cambios.get(k, actual.get(k))
        if df is not None:
            st.session_state[f"cfg_{k}_ini"] = df
    st.session_state["cfg_ver"] += 1
    st.rerun()


def agregar_reglas(reg_actual, pares):
    """Suma reglas (código, categoría) a las que ya hay; una regla nueva reemplaza a la de su mismo código."""
    d = {}
    for _, f in reg_actual.iterrows():
        c, k = E._cod_txt(f.get("Código")), E._txt(f.get("Categoría"))
        if c:
            d[c] = k
    for c, k in pares:
        d[c] = k
    return pd.DataFrame([{"Código": c, "Categoría": k} for c, k in d.items()],
                        columns=E.REGLAS_COLS, dtype=object)


def formulario_regla(clave, opciones, cat_actual, reg_actual):
    """Agrega un código a una categoría sin salir de la pestaña. Se guarda en la pestaña Categorías."""
    NUEVA = "Crear una categoría nueva…"
    k = f"{clave}_{st.session_state['cfg_ver']}"      # al agregar, el número cambia y los campos quedan vacíos
    with st.expander(":material/add_circle: Agregar un código a una categoría (o crear una categoría)"):
        c1, c2 = st.columns([3, 2])
        opciones_cuenta = [f"{r['Código']} · {r['Cuenta']}" for _, r in mapa.iterrows()]
        cuenta = c1.selectbox("Cuenta (escribe el código o el nombre para buscarla)", opciones_cuenta, index=None,
                              placeholder="Ej.: 42554001 o parte del nombre", key=f"qa_cod_{k}")
        cod = cuenta.split(" · ")[0] if cuenta else ""
        cat = c2.selectbox("Categoría", [NUEVA] + opciones, index=None, placeholder="Elige la categoría", key=f"qa_cat_{k}")
        nueva_fila = None
        if cat == NUEVA:
            n1, n2 = st.columns([2, 2])
            nombre = n1.text_input("Nombre de la categoría nueva", key=f"qa_nom_{k}")
            secc = n2.selectbox("Sección donde aparece", list(E.SECCIONES), key=f"qa_sec_{k}")
            nueva_fila = {"Categoría": nombre.strip(), "Estado": E.SECCIONES[secc][0], "Sección": secc}
        st.caption("La suma sale del **código**: la categoría toma esa cuenta y todo lo que cuelga de ella; si el total "
                   "de la cuenta es mayor que su detalle, la diferencia también se suma.")
        if st.button("Agregar", key=f"qa_btn_{k}", type="primary"):
            codigo = "".join(ch for ch in cod if ch.isdigit())
            destino = nueva_fila["Categoría"] if nueva_fila else cat
            if not codigo:
                st.error("Elige la cuenta.")
            elif not destino:
                st.error("Elige la categoría" + (" o escribe el nombre de la nueva." if cat == NUEVA else "."))
            else:
                nuevas_cat = (pd.concat([cat_actual, pd.DataFrame([nueva_fila])], ignore_index=True)
                              if nueva_fila else cat_actual)
                st.session_state["_toast"] = f"Se agregó la regla: código {codigo} → {destino}."
                aplicar_config({"cat": nuevas_cat, "reg": agregar_reglas(reg_actual, [(codigo, destino)])})
        # Si alguna regla no se pudo usar (código que no existe, etc.), se dice aquí mismo
        for aviso in est["avisos"]:
            st.warning(f":material/warning: {aviso}")


def resolver_desconocidas(clave):
    """Muestra las categorías que trae el archivo y el programa no conoce, y deja decidir qué hacer con cada una:
    usarla como otro nombre de una categoría que ya existe, o crearla como categoría nueva."""
    if not grupos_desconocidos:
        return
    cat_ = est["catalogo"]
    k = f"{clave}_{st.session_state['cfg_ver']}"
    md("**Categorías que trae el archivo y el programa no conoce**")
    st.caption("Sus cuentas no entran en ningún estado, y por eso los totales de activos y pasivos no cuadran. "
               "Para cada una elige qué es: otro nombre de una categoría que ya existe, o una categoría nueva "
               "(indica en qué sección va).")
    opciones = {"— elegir —": None}
    for n in sorted((n for n, d in cat_.items() if d["base"]), key=lambda n: n.strip().upper()):
        opciones[f"Igual a: {E.rotulo(n, cat_)}"] = ("alias", n)
    for secc, (estado, _lado) in E.SECCIONES.items():
        opciones[f"Categoría nueva en {secc} ({estado})"] = ("nueva", secc)
    etiquetas = list(opciones)
    with st.form(f"form_desc_{k}"):
        elegidas = {}
        for i, a in enumerate(grupos_desconocidos):
            sug, _r = E.sugerir_equivalente(a["grupo"], cat_)
            idx = etiquetas.index(f"Igual a: {E.rotulo(sug, cat_)}") if sug else 0
            with st.container(border=True):
                izq, der = st.columns([2, 3], vertical_alignment="center")
                importe = I.formato(a["importe"], "cop").replace("$", "\\$")
                izq.markdown(f"**{a['grupo'].strip().title()}**")
                izq.caption(f"{a['filas']} filas · {importe}" + ("  ·  hay una equivalente sugerida" if sug else ""))
                elegidas[a["grupo"]] = der.selectbox("¿Qué es?", etiquetas, index=idx, key=f"desc_{k}_{i}",
                                                     label_visibility="collapsed")
        enviar = st.form_submit_button("Aplicar", type="primary")
    if enviar:
        cur = st.session_state["cfg_cur"]
        base_t, cat_t = cur["base"].copy(), cur["cat"].copy()
        hechas = 0
        for grupo, etiqueta in elegidas.items():
            decision = opciones[etiqueta]
            if not decision:
                continue
            if decision[0] == "alias":
                fila = base_t["Categoría"].map(E._clave_grupo) == E._clave_grupo(decision[1])
                previo = E._txt(base_t.loc[fila, "Nombre en el archivo (alias)"].iloc[0])
                base_t.loc[fila, "Nombre en el archivo (alias)"] = (previo + "; " if previo else "") + grupo.strip()
            else:
                cat_t = pd.concat([cat_t, pd.DataFrame([{"Categoría": grupo.strip(), "Estado": E.SECCIONES[decision[1]][0],
                                                         "Sección": decision[1]}])], ignore_index=True)
            hechas += 1
        if hechas:
            st.session_state["_toast"] = f"Se resolvieron {hechas} categoría(s) del archivo."
            aplicar_config({"base": base_t, "cat": cat_t})
        else:
            st.info("No elegiste ninguna opción.")


# ══════════════════════════════════════════════════════════════════════════════
# UI
# ══════════════════════════════════════════════════════════════════════════════
if "_toast" in st.session_state:
    st.toast(st.session_state.pop("_toast"), icon=":material/check_circle:")
page_header('Anexos EEFF – ERI y ESF', 'Genera los estados financieros formateados (ESF y ERI) desde la hoja <strong>terceros_</strong>', 'bar-chart')

md('<p class="section-title">[[folder]] Archivo Excel de Anexos EEFF</p>', unsafe_allow_html=True)
st.caption("Debe contener la hoja **terceros_** con columnas: Codigo, Nombre cuenta, Nit, Nombre tercero, Mes, Saldo Mes, Cuenta, Grupo")
uploaded = st.file_uploader("Sube el archivo Excel", type=["xlsx"], label_visibility="collapsed")

if not uploaded:
    empty_state('Sube el archivo Excel para generar los estados financieros', '')
    st.stop()

file_bytes = uploaded.read()
if st.session_state.get("_archivo_modo") != (uploaded.name, len(file_bytes)):      # archivo nuevo: vuelve a detectar solo
    st.session_state["_archivo_modo"] = (uploaded.name, len(file_bytes))
    st.session_state["modo_resultados"] = E.MODO_AUTO
res = procesar_archivo(file_bytes)

if res["errores"]:
    st.error(":material/cancel: El archivo no se puede procesar. Corrige estos puntos y vuelve a subirlo:")
    st.dataframe(pd.DataFrame(res["errores"]).rename(
        columns={"fila": "Fila (Excel)", "columna": "Columna", "motivo": "Motivo"}),
        use_container_width=True, hide_index=True)
    st.stop()

base = res["base"]
ultimo_mes = res["ultimo_mes"]
if not ultimo_mes:
    st.error(":material/cancel: El archivo no tiene saldos de balance (ESF) en ningún mes."); st.stop()

if res["avisos"]:
    with st.expander(f":material/warning: {len(res['avisos'])} aviso(s) sobre el archivo", expanded=True):
        st.dataframe(pd.DataFrame(res["avisos"]).rename(
            columns={"fila": "Fila (Excel)", "columna": "Columna", "motivo": "Motivo"}),
            use_container_width=True, hide_index=True)

meses_disp_esf = [m for m in MESES_ORDEN if m in set(base["Mes"])]
meses_disp     = meses_disp_esf

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    md("""<div style="background:linear-gradient(135deg,#1E3A5F,#2E6DA4);padding:14px 18px;
                border-radius:10px;margin-bottom:16px;color:white;text-align:center;">
        <div style="font-size:1.1rem;font-weight:700;">[[building]] Datos de la empresa</div></div>""",
        unsafe_allow_html=True)
    empresa = st.text_input("Nombre empresa", value="MI EMPRESA S.A.S")
    nit     = st.text_input("NIT", value="NIT 000.000.000-0")
    meses_esf_op = meses_disp_esf
    mes_corte = st.selectbox("Mes de corte", meses_esf_op, index=len(meses_esf_op) - 1,
                             format_func=str.title,
                             help="Mes con el que se arma el ESF (saldo de cierre) y hasta el que se acumula el ERI.")
    anio = st.number_input("Año del período", min_value=2000, max_value=2100,
                           value=datetime.date.today().year - 1, step=1)
    anio = int(anio)
    periodo = st.text_input("Período (texto del encabezado)", value=E.texto_periodo(mes_corte, anio),
                            key=f"periodo_{mes_corte}_{anio}")
    tolerancia = st.number_input("Tolerancia de las validaciones ($)", min_value=0.0, value=2.0, step=1.0,
                                 help="Diferencias hasta este valor se consideran cuadradas (redondeos).")
    modo_res = st.selectbox(
        "Cifras de resultados del archivo", E.MODOS_RESULTADOS, key="modo_resultados",
        help="Ingresos y gastos pueden venir de dos formas: el movimiento de cada mes, o el acumulado del año hasta "
             "ese mes. Si no estás seguro, deja «Detectar automáticamente».")
    zona_modo = st.container()

    st.divider()
    md("**:material/history: Año anterior** *(opcional)*")
    if res["base_ant"] is not None:
        st.caption("Se detectó dentro del mismo archivo (filas con Mes = «PERIODO ANTERIOR»).")
        zona_ant = st.container()
    else:
        uploaded_ant = st.file_uploader(
            "Archivo Excel del año anterior (misma estructura, hoja terceros_)", type=["xlsx"], key="uploader_anterior")
        if uploaded_ant is not None:
            # Guardar bytes en session_state para que sobrevivan reruns
            st.session_state["_ant_bytes"] = uploaded_ant.read()
            st.session_state["_ant_name"] = uploaded_ant.name
        zona_ant = st.container()

    st.divider()
    md("**:material/tune: Filtros**")
    todos_meses = st.toggle("Todos los meses", value=True, key="tog_meses")
    if todos_meses:
        meses_sel = meses_disp
    else:
        meses_sel = []
        filas = [meses_disp[i:i+4] for i in range(0, len(meses_disp), 4)]
        for fila in filas:
            cols_sb = st.columns(len(fila))
            for col_sb, mes in zip(cols_sb, fila):
                if col_sb.checkbox(MESES_ABREV[mes], value=True, key=f"m_{mes}"):
                    meses_sel.append(mes)

if not meses_sel:
    st.warning("Selecciona al menos un mes."); st.stop()

# ── Cálculo de los estados con las categorías y reglas del usuario ───────────
# (el editor de la pestaña Categorías va primero: sus datos alimentan todo lo demás)
zona_aviso = st.container()   # el aviso general se llena más abajo, pero queda ARRIBA de las pestañas
tab_eri, tab_esf, tab_cat, tab_val, tab_ind, tab_inf, tab_exportar = st.tabs([
    ":material/trending_up: Estado de Resultados (ERI)",
    ":material/account_balance: Estado de Situación Financiera (ESF)",
    ":material/category: Categorías",
    ":material/fact_check: Validaciones",
    ":material/speed: Indicadores",
    ":material/assignment: Informe gerencial",
    ":material/description: Exportar EEFF Formateado",
])

st.session_state.setdefault("cfg_ver", 0)
for _k, _f in (("cat", lambda: pd.DataFrame(columns=E.CATEGORIAS_COLS, dtype=object)),
               ("reg", lambda: pd.DataFrame(columns=E.REGLAS_COLS, dtype=object)),
               ("pat", E.tabla_patrimonio_defecto), ("val", E.tabla_validaciones_defecto),
               ("base", E.tabla_base_defecto),
               ("indc", lambda: I.tabla_codigos_defecto(I.sugerir_codigos(base))),
               ("indm", I.tabla_metas_defecto)):
    st.session_state.setdefault(f"cfg_{_k}_ini", _f())

with tab_cat:
    md("---")
    md('<p class="section-title">[[clipboard-list]] Categorías, cuentas y reglas</p>', unsafe_allow_html=True)
    st.caption(
        "Cada cuenta del Anexo pertenece a una categoría (Efectivo, Ingresos ordinarios…). Si el archivo trae la "
        "columna **Grupo**, ahí viene escrita; si no, la asignas aquí. Puedes asignar **cada cuenta** en el mapa, "
        "escribir **reglas por código**, **crear categorías**, **renombrar** las que ya existen y cambiar los "
        "códigos del **patrimonio** y de las **validaciones**."
    )
    zona_mapa = st.container()    # mapa de cuentas (se llena abajo, cuando ya se calculó todo)
    zona_cat = st.container()     # avisos de las reglas y cuentas sin categoría (se llena abajo)

    ver = st.session_state["cfg_ver"]
    md("**1. Categorías adicionales** *(opcional)*")
    st.caption("Crea una categoría y dile en qué estado y sección aparece. Las categorías que ya existen "
               "(Efectivo, Activos por impuestos…) no hace falta crearlas.")
    cat_df = st.data_editor(
        st.session_state["cfg_cat_ini"], num_rows="dynamic", hide_index=True, use_container_width=True,
        key=f"ed_cat_{ver}",
        column_config={
            "Categoría": st.column_config.TextColumn("Categoría", required=True),
            "Estado": st.column_config.SelectboxColumn("Estado", options=["ESF", "ERI"], required=True),
            "Sección": st.column_config.SelectboxColumn("Sección donde aparece", options=list(E.SECCIONES),
                                                        required=True),
        },
    )
    # el catálogo para los desplegables usa también los nombres alias/base que se editan más abajo
    catalogo_ui, _av_ui = E.catalogo_categorias(cat_df)
    opciones_cat = E.opciones_rotuladas(catalogo_ui)      # alfabético, con (ESF) o (ERI)

    md("**2. Reglas: qué cuentas van a qué categoría**")
    st.caption("Escribe el código de la cuenta (o el inicio del código) y elige la categoría. Ejemplo: "
               "`1110501` → «Efectivo restringido» toma esa cuenta y todo lo que cuelga de ella. "
               "Si una cuenta tiene dos reglas, gana la del código más largo.")
    reg_df = st.data_editor(
        st.session_state["cfg_reg_ini"], num_rows="dynamic", hide_index=True, use_container_width=True,
        key=f"ed_reg_{ver}",
        column_config={
            "Código": st.column_config.TextColumn("Código de la cuenta (o su inicio)", required=True),
            "Categoría": st.column_config.SelectboxColumn("Categoría", options=opciones_cat, required=True),
        },
    )
    if st.button(":material/auto_fix_high: Cargar la sugerencia basada en el PUC",
                 help="Agrega reglas por código de uso común, tomadas del Anexo de PCM Group. Son un punto de "
                      "partida: revísalas y cámbialas."):
        aplicar_config({"reg": agregar_reglas(reg_df, [(c, k.strip()) for c, k in E.SUGERENCIA_PUC])})

    with st.expander("Avanzado: códigos del patrimonio y de las validaciones"):
        st.caption("Por defecto son los del PUC colombiano. Cámbialos si la empresa usa otra estructura. "
                   "Escribe varios códigos separados por coma, sin repetir cuentas que ya cuelgan de otra.")
        pat_df = st.data_editor(
            st.session_state["cfg_pat_ini"], hide_index=True, use_container_width=True, num_rows="fixed",
            key=f"ed_pat_{ver}", disabled=["Línea"],
            column_config={"Línea": st.column_config.TextColumn("Línea del patrimonio"),
                           "Códigos": st.column_config.TextColumn("Códigos de cuenta (ej.: 36, 37)")})
        val_df = st.data_editor(
            st.session_state["cfg_val_ini"], hide_index=True, use_container_width=True, num_rows="fixed",
            key=f"ed_val_{ver}", disabled=["Control"])
    with st.expander("Avanzado: categorías que ya existen (renombrar, nombre en el archivo, ocultar)"):
        st.caption("**Nombre que se muestra:** cómo aparece en las tablas y en el Excel. **Nombre en el archivo:** "
                   "otro nombre con el que esta empresa escribe la categoría en la columna Grupo (varios, "
                   "separados por «;»). **Ocultar si no tiene saldo:** la fila no se escribe en el Excel cuando "
                   "vale cero.")
        base_df = st.data_editor(
            st.session_state["cfg_base_ini"], hide_index=True, use_container_width=True, num_rows="fixed",
            key=f"ed_base_{ver}", disabled=["Categoría"],
            column_config={"Ocultar si no tiene saldo": st.column_config.CheckboxColumn("Ocultar si no tiene saldo")})

    _prev = st.session_state.get("cfg_cur", {})      # conserva lo que ya estaba escrito en las tablas de indicadores
    st.session_state["cfg_cur"] = {**{k: _prev[k] for k in ("indc", "indm") if k in _prev},
                                   "cat": cat_df, "reg": reg_df, "pat": pat_df, "val": val_df, "base": base_df}

    cb1, cb2 = st.columns(2)
    with cb1:
        zona_descarga = st.container()   # el botón se dibuja al final, con todas las tablas
    with cb2:
        if st.button(":material/delete: Volver a los valores por defecto", use_container_width=True):
            aplicar_config({"cat": pd.DataFrame(columns=E.CATEGORIAS_COLS, dtype=object),
                            "reg": pd.DataFrame(columns=E.REGLAS_COLS, dtype=object),
                            "pat": E.tabla_patrimonio_defecto(), "val": E.tabla_validaciones_defecto(),
                            "base": E.tabla_base_defecto(),
                            "indc": I.tabla_codigos_defecto(I.sugerir_codigos(base)),
                            "indm": I.tabla_metas_defecto()})
    cfg_subida = st.file_uploader("Cargar una configuración guardada (el Excel que descargaste aquí)",
                                  type=["xlsx"], key="cfg_up")
    if cfg_subida is not None and st.session_state.get("cfg_up_id") != (cfg_subida.name, cfg_subida.size):
        try:
            hojas_cfg = pd.read_excel(cfg_subida, sheet_name=None, dtype=object)
            leidas = {}
            for clave, hoja, cols in (("cat", "Categorías", E.CATEGORIAS_COLS), ("reg", "Reglas", E.REGLAS_COLS),
                                      ("pat", "Patrimonio", E.PAT_COLS), ("val", "Validaciones", E.VAL_COLS),
                                      ("base", "Categorías base", E.BASE_COLS),
                                      ("indc", "Indicadores códigos", I.COD_COLS),
                                      ("indm", "Indicadores metas", I.META_COLS)):
                if hoja in hojas_cfg:
                    leidas[clave] = hojas_cfg[hoja].reindex(columns=cols)
            if "base" in leidas:
                leidas["base"]["Ocultar si no tiene saldo"] = leidas["base"]["Ocultar si no tiene saldo"].fillna(False).astype(bool)
            st.session_state["cfg_up_id"] = (cfg_subida.name, cfg_subida.size)
            aplicar_config(leidas)
        except Exception as ex:
            st.error(f":material/cancel: No se pudo leer la configuración: {ex}")

cfg, _av_cfg = E.preparar_config(pat_df, val_df, base_df)
# Si el archivo trae las cifras de resultados acumuladas, se pasan a movimientos de cada mes (todo lo demás
# trabaja con movimientos). El resultado del año queda igual al del último mes.
base, info_res = E.normalizar_resultados(base, cfg["val"]["resultado"], modo_res)
res = dict(res, base=base)
with zona_modo:
    if info_res["acumulado"]:
        st.caption(":material/info: Cada mes del archivo trae el **acumulado del año**"
                   + (f" (detectado en el {info_res['proporcion']:.0%} de {info_res['cuentas']} cuentas de resultados)"
                      if info_res["modo"] == E.MODO_AUTO else " (lo indicaste tú)")
                   + ". Se convirtió a movimientos de cada mes; el resultado del año es el del último mes.")
    elif info_res["proporcion"] is not None:
        st.caption(":material/info: Cada mes del archivo trae su **movimiento**"
                   + (f" (solo el {info_res['proporcion']:.0%} de las cuentas crece mes a mes)"
                      if info_res["modo"] == E.MODO_AUTO else " (lo indicaste tú)")
                   + "; el resultado del año es la suma de los meses.")
est = armar_estados(base, cat_df, reg_df, cfg)
df_eri_raw, pivot_eri = est["df_eri_raw"], est["pivot_eri"]
df_eri_raw = df_eri_raw[df_eri_raw["Mes"].isin(E.meses_hasta(mes_corte))]     # el Excel de resultados llega hasta el corte
df_esf_raw, pivot_esf = est["df_esf_raw"], est["pivot_esf"]
G_ERI, G_ESF_ACT, G_ESF_PAS = est["grupos"]["eri"], est["grupos"]["activo"], est["grupos"]["pasivo"]
G_ESF = G_ESF_ACT + G_ESF_PAS
ETQ = {g: d["mostrar"] for g, d in est["catalogo"].items() if d.get("mostrar")}   # nombres que se muestran
ETQ_INV = {v: k for k, v in ETQ.items()}

eri_act, esf_act = calcular_estados(res, est, mes_corte, cfg)

# ── Año anterior (opcional): lo usan Indicadores, Informe gerencial y Exportar ────────────────
eri_ant = esf_ant = ant_ctx = None
with zona_ant:
    if res["base_ant"] is not None:
        eri_ant, esf_ant = calcular_anterior_auto(res, cat_df, reg_df, cfg)
        ant_ctx = {"esf": esf_ant, "eri": eri_ant, "base": res["base_ant"], "mes": None}
        st.success(":material/check_circle: Año anterior detectado en el mismo archivo.")
        # ¿El bloque «año anterior» es idéntico a un solo mes? Entonces quizá no trae el acumulado que se espera.
        _res = [c for c in cfg["val"]["resultado"]]
        def _por_cuenta(df):
            d = df[df["cod"].map(lambda c: any(c.startswith(r) for r in _res))]
            return d.groupby("cod")["Saldo Mes"].sum().round(0)
        _ant = _por_cuenta(res["base_ant"])
        _primer = next((m for m in E.MESES_ORDEN if m in set(res["base"]["Mes"])), None)
        if _primer and len(_ant) >= 3:
            _uno = _por_cuenta(res["base"][res["base"]["Mes"] == _primer])
            if _ant.index.equals(_uno.index) and (_ant - _uno).abs().max() < 1:
                st.warning(f"Las cifras de resultados del año anterior son iguales a las de {_primer.title()}. Si deberían "
                           "ser el acumulado hasta el mes de corte, revisa ese bloque del archivo o carga el Anexo del "
                           "año anterior en «Año anterior».")
    elif "_ant_bytes" in st.session_state:
        res_ant = procesar_archivo(st.session_state["_ant_bytes"])
        if res_ant["errores"]:
            st.warning(":material/warning: El archivo del año anterior tiene errores y no se usará:")
            st.dataframe(pd.DataFrame(res_ant["errores"]), use_container_width=True, hide_index=True)
        else:
            res_ant = dict(res_ant, base=E.normalizar_resultados(res_ant["base"], cfg["val"]["resultado"])[0])   # el año anterior se detecta por separado
            est_ant = armar_estados(res_ant["base"], cat_df, reg_df, cfg)
            mes_ant = mes_corte if mes_corte in est_ant["pivot_esf_crudo"].columns else res_ant["ultimo_mes"]
            eri_ant, esf_ant = calcular_estados(res_ant, est_ant, mes_ant, cfg)
            ant_ctx = {"esf": esf_ant, "eri": eri_ant, "base": res_ant["base"], "mes": mes_ant}
            st.success(f":material/check_circle: Año anterior cargado: **{st.session_state.get('_ant_name', '')}** "
                       f"(corte {mes_ant.title()}).")
validaciones = E.validar_totales(base, mes_corte, esf_act, eri_act, tolerancia, cfg)
descuadres = calcular_descuadres(base, tolerancia, mes_corte, cfg)
hay_dif = any(v["estado"] == "Diferencia" for v in validaciones)
sin_cat = E.sin_categoria(base, est["reglas_aplicadas"], mes_corte, cfg)
grupos_desconocidos = E.avisos_grupos(base, est["catalogo"])
_al_corte = {d["grupo"].strip(): d for d in E.desconocidas_al_corte(base, est["catalogo"], mes_corte, cfg)}
for _a in grupos_desconocidos:                      # el importe que se muestra es el del corte, no el de todos los meses
    _d = _al_corte.get(str(_a["grupo"]).strip())
    if _d:
        _a["importe"] = _d["activo"] + _d["pasivo"] + _d["resultado"]
sin_grupo_en_archivo = base["Grupo"].notna().sum() == 0

with zona_aviso:
    if hay_dif:
        st.warning(":material/warning: Hay totales que no cuadran contra el Anexo. Revisa la pestaña **Validaciones** "
                   "antes de usar el archivo generado.")
    else:
        st.success(":material/check_circle: Los totales de activos, pasivos, patrimonio y resultado cuadran con el Anexo.")
    if len(sin_cat) or grupos_desconocidos:
        st.info(":material/category: Hay cuentas o categorías sin asignar. Míralas en la pestaña **Categorías**.")

with zona_mapa:
    md('<p class="section-title">[[search]] Mapa de cuentas</p>', unsafe_allow_html=True)
    if sin_grupo_en_archivo:
        st.warning(":material/warning: El archivo no trae la columna **Grupo**, así que ninguna cuenta tiene categoría. "
                   "Puedes empezar con la sugerencia basada en el PUC (botón en «2. Reglas») y ajustar lo que haga falta, "
                   "o asignar cuenta por cuenta aquí.")
    mapa = E.mapa_cuentas(base, est["unidades"], mes_corte, cfg)
    st.caption("Una fila por cuenta del archivo. Elige la **Nueva categoría** de las cuentas que quieras cambiar y "
               "pulsa «Aplicar los cambios». Lo que asignes a una cuenta vale también para las que cuelgan de ella. "
               "Los saldos son al corte seleccionado en la barra lateral.")
    f1, f2, f3 = st.columns([3, 1.2, 1.4])
    q = f1.text_input("Buscar por código o nombre", key="mapa_q", placeholder="Un código (1110) o parte del nombre (bancos)")
    f_estado = f2.selectbox("Estado", ["Todos", "ESF", "ERI", "Patrimonio"], key="mapa_estado")
    f_nivel = f3.selectbox("Nivel (dígitos del código)", ["Todos"] + [str(n) for n in sorted(mapa["Nivel"].unique())],
                           key="mapa_nivel")
    g1, g2 = st.columns(2)
    solo_sin = g1.checkbox("Solo las que no tienen categoría", key="mapa_sin")
    solo_saldo = g2.checkbox("Solo las que tienen saldo", key="mapa_saldo")
    vista = mapa
    if q.strip():
        t = q.strip().lower()
        if t.isdigit():                      # solo números: se busca por el inicio del código
            vista = vista[vista["Código"].str.startswith(t)]
        else:
            vista = vista[vista["Cuenta"].str.lower().str.contains(t, regex=False)]
    if f_estado != "Todos":
        vista = vista[vista["Estado"] == f_estado]
    if f_nivel != "Todos":
        vista = vista[vista["Nivel"] == int(f_nivel)]
    if solo_sin:
        vista = vista[vista["Categoría actual"] == ""]
    if solo_saldo:
        vista = vista[vista["Saldo al corte"].abs() > 0.005]
    vista = vista.reset_index(drop=True)
    vista["Nueva categoría"] = ""
    clave_filtro = hash((q, f_estado, f_nivel, solo_sin, solo_saldo, st.session_state["cfg_ver"], len(vista)))
    editado = st.data_editor(
        vista, hide_index=True, use_container_width=True, num_rows="fixed", height=min(80 + 36 * len(vista), 460),
        key=f"mapa_{clave_filtro}",
        disabled=["Código", "Cuenta", "Nivel", "Estado", "Categoría actual", "Saldo al corte"],
        column_config={
            "Saldo al corte": st.column_config.NumberColumn("Saldo al corte", format="%.0f"),
            "Nivel": st.column_config.NumberColumn("Nivel", width="small"),
            "Nueva categoría": st.column_config.SelectboxColumn("Nueva categoría", options=opciones_cat),
        })
    st.caption(f"{len(vista)} cuenta(s) en la vista. Si cambias un filtro, aplica antes los cambios de la tabla.")
    h1, h2 = st.columns(2)
    with h1:
        md("**Cambios que elegiste en la tabla**")
        if st.button(":material/check: Aplicar los cambios de la tabla", type="primary", use_container_width=True):
            elegidos = editado[editado["Nueva categoría"].notna() & (editado["Nueva categoría"] != "")]
            pares = E.simplificar_reglas([(r["Código"], r["Nueva categoría"]) for _, r in elegidos.iterrows()])
            if not pares:
                st.info("No elegiste ninguna categoría nueva.")
            else:
                st.session_state["_toast"] = f"Se aplicaron {len(pares)} regla(s) del mapa de cuentas."
                aplicar_config({"reg": agregar_reglas(reg_df, pares)})
    with h2:
        md("**O asignar todas las cuentas de la vista a**")
        masiva = st.selectbox("Categoría para todas las cuentas de la vista", ["(elige una categoría)"] + opciones_cat,
                              key="mapa_masiva", label_visibility="collapsed")
        if masiva != "(elige una categoría)" and st.button(
                f":material/done_all: Asignar las {len(vista)} cuentas de la vista a «{masiva}»",
                use_container_width=True):
            pares = E.simplificar_reglas([(c, masiva) for c in vista["Código"]])
            aplicar_config({"reg": agregar_reglas(reg_df, pares)})

with zona_cat:
    for aviso in est["avisos"] + _av_ui + _av_cfg:
        st.warning(f":material/warning: {aviso}")
    resolver_desconocidas("cat")
    md("**Cuentas con saldo que no están en ninguna categoría**")
    if sin_cat.empty:
        st.success(":material/check_circle: Todas las cuentas con saldo pertenecen a una categoría.")
    else:
        st.caption(f"Al corte de {mes_corte.title()}, ordenadas por código (puedes ordenar por otra columna haciendo "
                   "clic en su título). Asígnalas en el mapa o con una regla; mientras no lo hagas, no entran en el ESF "
                   "ni en el ERI.")
        st.dataframe(sin_cat.style.format({"Valor al corte": "{:,.2f}"}), hide_index=True,
                     use_container_width=True, height=min(40 + 35 * len(sin_cat), 400))

# ══════════════════════════════════════════════════════════════════════════════
# TAB ERI
# ══════════════════════════════════════════════════════════════════════════════
with tab_eri:
    cols_eri  = meses_sel + ["Total general"]
    pivot_f   = pivot_eri.loc[
        [g for g in G_ERI if g in pivot_eri.index] + ["Total general"], cols_eri]

    ingresos = pivot_f.loc[
        [g for g in ["INGRESOS DE ACTIVIDADES ORDINARIAS","OTROS INGRESOS","INGRESOS FINANCIEROS"]
         if g in pivot_f.index], "Total general"].sum()
    gastos   = pivot_f.loc[
        [g for g in ["GASTOS DE ADMINISTRACION","OTROS GASTOS","GASTOS FINANCIEROS","PROVISION DE IMPUESTOS"]
         if g in pivot_f.index], "Total general"].sum()
    resultado = ingresos + gastos

    md("---")
    m1, m2, m3 = st.columns(3)
    with m1:
        md(f"""<div class="metric-card"><div class="number green">{fmt_cop(abs(ingresos))}</div>
            <div class="label">Total Ingresos</div></div>""", unsafe_allow_html=True)
    with m2:
        md(f"""<div class="metric-card"><div class="number red">{fmt_cop(gastos)}</div>
            <div class="label">Total Gastos</div></div>""", unsafe_allow_html=True)
    with m3:
        rc = "green" if resultado < 0 else "red"
        rl = "Utilidad" if resultado < 0 else "Pérdida"
        md(f"""<div class="metric-card"><div class="number {rc}">{fmt_cop(abs(resultado))}</div>
            <div class="label">Resultado · {rl}</div></div>""", unsafe_allow_html=True)

    md("---")
    md('<p class="section-title">[[clipboard-list]] Resumen ERI por Grupo y Mes</p>', unsafe_allow_html=True)
    cod_cat = codigos_por_categoria(base, est["reglas_aplicadas"])
    tabla_eri = pivot_f.copy()
    tabla_eri.insert(0, "Códigos", [cod_cat.get(g, "") for g in tabla_eri.index])
    tabla_eri.index = [ETQ.get(g, g) for g in tabla_eri.index]
    st.dataframe(tabla_eri.style.format(fmt_cop, subset=cols_eri), use_container_width=True,
                 height=min(60+40*len(tabla_eri), 500))
    st.caption("«Códigos» muestra qué cuentas forman cada categoría (los que trae el archivo y, con +, los que agregaste).")
    formulario_regla("eri", opciones_cat, cat_df, reg_df)
    md("---")

    gt1, gt2, gt3 = st.tabs([":material/trending_up: Evolución mensual",":material/pie_chart: Composición",":material/search: Detalle por tercero"])
    with gt1:
        fig = go.Figure()
        for grupo in [g for g in G_ERI if g in pivot_f.index]:
            vals = [pivot_f.loc[grupo, m] if m in pivot_f.columns else 0 for m in meses_sel]
            fig.add_trace(go.Bar(name=grupo, x=meses_sel, y=[abs(v) for v in vals],
                marker_color=COLORES_ERI.get(grupo,"#95a5a6"),
                customdata=[fmt_cop(v) for v in vals],
                hovertemplate=f"<b>{grupo}</b><br>%{{x}}: %{{customdata}}<extra></extra>"))
        fig.update_layout(barmode="group", title="Evolución mensual por grupo",
            xaxis_title="Mes", yaxis_title="COP", height=420,
            legend=dict(orientation="h",yanchor="bottom",y=1.02,xanchor="right",x=1),
            plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)")
        st.plotly_chart(fig, use_container_width=True)
    with gt2:
        tot_pie = pivot_f.loc[[g for g in G_ERI if g in pivot_f.index],"Total general"]
        fig2 = px.pie(values=tot_pie.abs().values, names=tot_pie.index,
            title="Composición por grupo", color=tot_pie.index,
            color_discrete_map=COLORES_ERI, hole=0.4)
        fig2.update_traces(textposition="outside", textinfo="percent+label")
        fig2.update_layout(height=450, showlegend=False)
        st.plotly_chart(fig2, use_container_width=True)
    with gt3:
        gd = st.selectbox("Grupo", G_ERI, key="eri_det_g")
        mes_det = st.selectbox("Mes",   ["Todos"]+meses_sel, key="eri_det_m")
        mask = df_eri_raw["Grupo"] == gd
        if mes_det != "Todos": mask &= df_eri_raw["Mes"] == mes_det
        df_d = (df_eri_raw[mask & df_eri_raw["Nombre tercero"].notna()]
            [["Mes","Nombre cuenta","Nit","Nombre tercero","Saldo Mes"]]
            .sort_values("Saldo Mes", key=abs, ascending=False).reset_index(drop=True))
        df_d["Saldo Mes"] = df_d["Saldo Mes"].apply(fmt_cop)
        st.dataframe(df_d, use_container_width=True, height=400)

# ══════════════════════════════════════════════════════════════════════════════
# TAB ESF
# ══════════════════════════════════════════════════════════════════════════════
with tab_esf:
    act_r = [g for g in G_ESF_ACT if g in pivot_esf.index]
    pas_r = [g for g in G_ESF_PAS if g in pivot_esf.index]
    meses_esf_f = [m for m in meses_disp_esf if m in meses_sel] or meses_disp_esf
    cols_esf_f  = meses_esf_f

    md("---")
    mc1, mc2, mc3 = st.columns(3)
    with mc1:
        md(f"""<div class="metric-card"><div class="number green">{fmt_cop(esf_act["total_activo"])}</div>
            <div class="label">Total Activo ({mes_corte.title()})</div></div>""", unsafe_allow_html=True)
    with mc2:
        md(f"""<div class="metric-card"><div class="number red">{fmt_cop(esf_act["total_pasivo"])}</div>
            <div class="label">Total Pasivo ({mes_corte.title()})</div></div>""", unsafe_allow_html=True)
    with mc3:
        md(f"""<div class="metric-card"><div class="number blue">{fmt_cop(esf_act["total_patrimonio"])}</div>
            <div class="label">Patrimonio ({mes_corte.title()})</div></div>""", unsafe_allow_html=True)
    st.caption("El ESF muestra el saldo de cierre de cada mes; por eso no hay un «total general» que sume los meses.")

    md("---")
    md('<p class="section-title">[[clipboard-list]] ESF por Grupo y Mes</p>', unsafe_allow_html=True)
    frames = []
    if act_r: frames.append(pivot_esf.loc[act_r, cols_esf_f])
    if "Total Activo" in pivot_esf.index: frames.append(pivot_esf.loc[["Total Activo"], cols_esf_f])
    if pas_r: frames.append(pivot_esf.loc[pas_r, cols_esf_f])
    if "Total Pasivo" in pivot_esf.index: frames.append(pivot_esf.loc[["Total Pasivo"], cols_esf_f])
    pivot_esf_f = pd.concat(frames) if frames else pd.DataFrame()

    def style_esf(row):
        nombre_id = ETQ_INV.get(row.name, row.name)
        if row.name in ("Total Activo","Total Pasivo"):
            return ["font-weight:bold;background-color:rgba(46, 109, 164, .18)"]*len(row)
        if nombre_id in G_ESF_ACT: return ["color:#1A9E5C"]*len(row)
        return ["color:#D63B3B"]*len(row)

    tabla_esf = pivot_esf_f.copy()
    tabla_esf.insert(0, "Códigos", [codigos_por_categoria(base, est["reglas_aplicadas"]).get(g, "")
                                    for g in tabla_esf.index])
    tabla_esf.index = [ETQ.get(g, g) for g in tabla_esf.index]
    st.dataframe(tabla_esf.style.format(fmt_cop, subset=cols_esf_f).apply(style_esf, axis=1),
                 use_container_width=True, height=min(60+40*len(tabla_esf), 600))
    st.caption("«Códigos» muestra qué cuentas forman cada categoría (los que trae el archivo y, con +, los que agregaste).")
    formulario_regla("esf", opciones_cat, cat_df, reg_df)
    md("---")

    et1, et2, et3 = st.tabs([":material/bar_chart: Activo vs Pasivo mensual",":material/pie_chart: Composición ESF",":material/search: Detalle por tercero"])
    with et1:
        a_v = [pivot_esf.loc[act_r, m].sum() if act_r and m in pivot_esf.columns else 0 for m in meses_disp_esf]
        p_v = [pivot_esf.loc[pas_r, m].sum() if pas_r and m in pivot_esf.columns else 0 for m in meses_disp_esf]
        fig_e1 = go.Figure()
        fig_e1.add_trace(go.Scatter(x=meses_disp_esf, y=a_v, mode="lines+markers", name="Total Activo",
            line=dict(color="#1A9E5C",width=3), customdata=[fmt_cop(v) for v in a_v],
            hovertemplate="<b>Activo</b><br>%{x}: %{customdata}<extra></extra>"))
        fig_e1.add_trace(go.Scatter(x=meses_disp_esf, y=p_v, mode="lines+markers", name="Total Pasivo",
            line=dict(color="#D63B3B",width=3), customdata=[fmt_cop(v) for v in p_v],
            hovertemplate="<b>Pasivo</b><br>%{x}: %{customdata}<extra></extra>"))
        fig_e1.update_layout(title="Evolución mensual Activo vs Pasivo",
            xaxis_title="Mes", yaxis_title="COP", height=420,
            legend=dict(orientation="h",yanchor="bottom",y=1.02,xanchor="right",x=1),
            plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)")
        st.plotly_chart(fig_e1, use_container_width=True)
    with et2:
        grupos_pie = [g for g in G_ESF if g in pivot_esf_f.index]
        tot_pie_e = pivot_esf_f.loc[grupos_pie, mes_corte].abs() if mes_corte in pivot_esf_f.columns else pivot_esf_f.loc[grupos_pie].iloc[:, -1].abs()
        fig_e2 = go.Figure(go.Pie(
            labels=[GRUPOS_LABEL_ESF.get(g,g) for g in tot_pie_e.index],
            values=tot_pie_e.values,
            marker_colors=[COLORES_ESF.get(g,"#aaa") for g in tot_pie_e.index],
            hole=0.4, textposition="outside", textinfo="percent+label"))
        fig_e2.update_layout(title=f"Composición ESF ({mes_corte.title()})", height=500, showlegend=False)
        st.plotly_chart(fig_e2, use_container_width=True)
    with et3:
        opc = [g for g in G_ESF if g in df_esf_raw["Grupo"].unique()]
        gde = st.selectbox("Grupo ESF", opc, key="esf_det_g")
        mde = st.selectbox("Mes",   ["Todos"]+meses_disp_esf, key="esf_det_m")
        mask_e = df_esf_raw["Grupo"] == gde
        if mde != "Todos": mask_e &= df_esf_raw["Mes"] == mde
        df_de = (df_esf_raw[mask_e & df_esf_raw["Nombre tercero"].notna()]
            [["Mes","Nombre cuenta","Nit","Nombre tercero","Saldo Mes"]]
            .sort_values("Saldo Mes", key=abs, ascending=False).reset_index(drop=True))
        df_de["Saldo Mes"] = df_de["Saldo Mes"].apply(fmt_cop)
        st.dataframe(df_de, use_container_width=True, height=400)

# ══════════════════════════════════════════════════════════════════════════════
# TAB VALIDACIONES
# ══════════════════════════════════════════════════════════════════════════════
with tab_val:
    md("---")
    md('<p class="section-title">[[clipboard-list]] Totales contra el Anexo</p>', unsafe_allow_html=True)
    st.caption(f"Corte: {mes_corte.title()} de {anio}. Cada control compara lo que calcula el programa con el total "
               f"que trae el propio Anexo. Tolerancia: $ {tolerancia:,.0f}.")
    tabla = pd.DataFrame(validaciones).rename(columns={
        "control": "Control", "calculado": "Calculado", "anexo": "Según el Anexo",
        "diferencia": "Diferencia", "estado": "Estado", "nota": "Qué significa"})
    for col in ("Calculado", "Según el Anexo", "Diferencia"):
        tabla[col] = tabla[col].apply(lambda x: "-" if x is None or pd.isna(x) else f"{x:,.2f}")
    st.dataframe(tabla, use_container_width=True, hide_index=True)

    if hay_dif or len(sin_cat) or grupos_desconocidos:
        md('<p class="section-title">[[search]] ¿Falta sumar algo?</p>', unsafe_allow_html=True)
        st.caption("Si un total no cuadra, puede ser porque una cuenta no está en ninguna categoría o porque a una "
                   "categoría le falta sumar una cuenta. Se arregla con un código y una categoría:")
        resumen_c, detalle_c = E.conciliar(base, mes_corte, validaciones, sin_cat, est["catalogo"], cfg, est["reglas_aplicadas"])
        if len(resumen_c):
            md("**De dónde sale cada diferencia**")
            st.caption("Cuánto falta para igualar al Anexo y qué cuentas lo explican. El importe ya viene con el signo "
                       "con el que entra al total.")
            fm = {c: "{:,.2f}" for c in ("Falta sumar", "Explicado por las cuentas", "Sin explicar")}
            st.dataframe(resumen_c.style.format(fm), hide_index=True, use_container_width=True)
            if len(detalle_c):
                st.dataframe(detalle_c.style.format({"Importe": "{:,.2f}"}), hide_index=True,
                             use_container_width=True, height=min(40 + 35 * len(detalle_c), 380))
            if (resumen_c["Sin explicar"].abs() > max(tolerancia, 1.0)).any():
                st.warning("Una parte de la diferencia no se pudo atribuir a cuentas concretas. Revisa las reglas que "
                           "cambiaste o los códigos de las validaciones.")
        resolver_desconocidas("val")
        if len(sin_cat):
            md("**Cuentas con saldo que no están en ninguna categoría** *(ordenadas por código)*")
            st.dataframe(sin_cat.style.format({"Valor al corte": "{:,.2f}"}), hide_index=True,
                         use_container_width=True, height=min(40 + 35 * len(sin_cat), 300))
        elif not grupos_desconocidos:
            st.info("Ninguna cuenta con saldo está fuera de las categorías. Si aun así no cuadra, la diferencia "
                    "viene de que el total de una cuenta no coincide con su detalle (ver la tabla de abajo): "
                    "agrega el código de esa cuenta a su categoría y la diferencia se suma.")
        formulario_regla("val", opciones_cat, cat_df, reg_df)

    md('<p class="section-title">[[search]] Totales que no coinciden con su detalle</p>', unsafe_allow_html=True)
    st.caption("Cuentas cuyo total en el Anexo es distinto de la suma de sus subcuentas y terceros. "
               "Es un problema del archivo de origen, no del programa: suele explicar las diferencias de arriba.")
    if descuadres.empty:
        st.success(":material/check_circle: Todos los totales coinciden con la suma de su detalle.")
    else:
        solo_corte = st.toggle("Mostrar solo lo que afecta al corte seleccionado (ERI y ESF del corte)",
                               value=True, key="solo_corte")
        d = descuadres[descuadres["Afecta"].isin(["ERI", "ESF del corte"])] if solo_corte else descuadres
        st.dataframe(d.style.format({"Total en el Anexo": "{:,.2f}", "Suma del detalle": "{:,.2f}",
                                     "Diferencia": "{:,.2f}"}),
                     use_container_width=True, hide_index=True, height=min(40 + 35 * len(d), 450))

# ══════════════════════════════════════════════════════════════════════════════
# TABS INDICADORES E INFORME GERENCIAL
# ══════════════════════════════════════════════════════════════════════════════
ctx_ger = {"empresa": empresa, "nit": nit, "periodo": periodo, "mes_corte": mes_corte, "anio": anio, "base": base,
           "est": est, "cfg": cfg, "catalogo": est["catalogo"], "esf_act": esf_act, "eri_act": eri_act,
           "validaciones": validaciones, "sin_cat": sin_cat, "mapa": mapa, "ant": ant_ctx, "tolerancia": tolerancia}
with tab_ind:
    res_ind = UG.pestana_indicadores(ctx_ger, aplicar_config)
with tab_inf:
    UG.pestana_informe(ctx_ger, res_ind)

# La descarga de la configuración va aquí porque ya se dibujaron todas las tablas editables
with zona_descarga:
    buf_cfg = BytesIO()
    cur = st.session_state["cfg_cur"]
    with pd.ExcelWriter(buf_cfg, engine="openpyxl") as xw:
        for hoja, clave in (("Categorías", "cat"), ("Reglas", "reg"), ("Patrimonio", "pat"), ("Validaciones", "val"),
                            ("Categorías base", "base"), ("Indicadores códigos", "indc"), ("Indicadores metas", "indm")):
            cur[clave].to_excel(xw, sheet_name=hoja, index=False)
    st.download_button(":material/download: Descargar mi configuración", data=buf_cfg.getvalue(),
                       file_name=f"configuracion_{empresa.strip().replace(' ', '_') or 'empresa'}.xlsx",
                       use_container_width=True,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       help="La nube no guarda nada entre sesiones: descárgala y vuelve a cargarla cuando la necesites.")

# ══════════════════════════════════════════════════════════════════════════════
# TAB EXPORTAR EEFF FORMATEADO
# ══════════════════════════════════════════════════════════════════════════════
with tab_exportar:
    md("---")
    md('<p class="section-title">[[file-text]] Generar EEFF con formato profesional</p>', unsafe_allow_html=True)
    st.info(
        "Genera un archivo Excel con las hojas del modelo: **ESF, ANEXO ESF, ERI, ANEXO ERI, "
        "ER MENSUALIZADO y CONSOL**. Configura la empresa, el mes de corte y el año en el panel lateral."
    )

    if ant_ctx:
        st.success(":material/check_circle: Se usará el año anterior cargado en la barra lateral para las columnas "
                   "«Período anterior».")
    else:
        st.caption("Si quieres las columnas del año anterior, cárgalo en la barra lateral (sección «Año anterior»).")

    c1, c2 = st.columns(2)
    with c1:
        md(f"**Vista previa ESF — saldo de cierre ({mes_corte.title()})**")
        filas_esf = [(ETQ.get(g) or NOMBRE_ESF.get(g, g).strip(), esf_act["grupos"].get(g, 0)) for g in G_ESF]
        filas_esf += [("Capital emitido", esf_act["patrimonio"]["capital"]),
                      ("Superávit de capital", esf_act["patrimonio"]["superavit"]),
                      ("Reservas", esf_act["patrimonio"]["reservas"]),
                      ("Utilidad acumulada", esf_act["patrimonio"]["acumulada"]),
                      ("Utilidad del periodo", esf_act["patrimonio"]["periodo"])]
        st.dataframe(pd.DataFrame({"Cuenta": [f[0] for f in filas_esf],
                                   "Saldo": [fmt_cop(f[1]) for f in filas_esf]}),
                     use_container_width=True, hide_index=True, height=460)
        md(f"<p><b>Activos:</b> {fmt_cop(esf_act['total_activo'])} &nbsp;|&nbsp; "
           f"<b>Pasivos:</b> {fmt_cop(esf_act['total_pasivo'])} &nbsp;|&nbsp; "
           f"<b>Patrimonio:</b> {fmt_cop(esf_act['total_patrimonio'])}</p>"
           f"<p><b>Activos − Pasivos − Patrimonio:</b> {fmt_cop(esf_act['diferencia'])}</p>",
           unsafe_allow_html=True)
    with c2:
        md("**Vista previa ERI — acumulado hasta el corte**")
        claves = [("ing_ord", "Ingresos de actividades ordinarias"), ("otros_ing", "Otros ingresos"),
                  ("gtos_adm", "Gastos de administración"), ("otros_gto", "Otros gastos"),
                  ("ing_fin", "Ingresos financieros"), ("gto_fin", "Gastos financieros"),
                  ("util_ai", "Utilidad antes de impuesto"), ("impuesto", "Ingreso (gasto) por impuesto"),
                  ("util_per", "Utilidad del periodo")]
        st.dataframe(pd.DataFrame({"Línea": [c[1] for c in claves],
                                   "Valor": [fmt_cop(eri_act[c[0]]) for c in claves]}),
                     use_container_width=True, hide_index=True, height=370)

    md("---")
    with st.spinner("Preparando el archivo Excel…"):
        bytes_eeff = excel_eeff_en_bytes(
            empresa, nit, periodo, esf_act, eri_act, pivot_eri, df_eri_raw, df_esf_raw,
            esf_ant, eri_ant,
            (E.fecha_corte(mes_corte, anio), E.fecha_corte(mes_corte, anio - 1)),
            (anio, anio - 1), G_ESF, G_ERI, VERSION_CODIGO, est["catalogo"])
    periodo_ant_msg = " (con período anterior)" if esf_ant else ""
    hojas = "ESF, ANEXO ESF, ERI, ANEXO ERI, ER MENSUALIZADO, CONSOL"
    st.success(f":material/check_circle: Archivo listo{periodo_ant_msg} — hojas: {hojas}")
    st.download_button(
        label=":material/download: Descargar EEFF_Formateado.xlsx",
        data=bytes_eeff,
        file_name="EEFF_Formateado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
