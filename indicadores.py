"""Indicadores financieros e informe gerencial (cálculos puros, sin Streamlit).

Todo sale de los resultados que ya calcula `estados.py`:
- `esf` (estados.lineas_esf): saldos al mes de corte con signo de presentación (activos y pasivos positivos).
- `eri` (estados.lineas_eri): resultado acumulado del año hasta el mes de corte (ingresos +, gastos −).

Convenciones (se muestran también en pantalla):
- Los indicadores de resultados usan lo acumulado del año hasta el corte. Si el corte no es diciembre,
  no son anuales; la opción «anualizar» los multiplica por 12 / meses del corte.
- Los saldos de balance (cartera, inventarios, proveedores, activos, patrimonio) son los del corte,
  no promedios.
- Los días del período son 30 por cada mes transcurrido (convención comercial de 360 días al año).
- Si un dato necesario no existe o es cero, el indicador no se inventa: queda «No aplica» con el motivo.
"""
import pandas as pd

import estados as E

# ── Clasificación de las categorías del balance (igual a las filas del ESF) ──────────────────────
ACT_CTE = ["EFECTIVO Y EQUIVALENTE AL EFECTIVO",
           "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES",
           "CUENTAS POR COBRAR A PARTES RELACIONADAS", "ACTIVOS POR IMPUESTOS"]
ACT_NCTE = ["ACTIVOS POR IMPUESTOS DIFERIDOS", "OTROS ACTIVOS FINANCIEROS NO CTE"]
PAS_CTE = ["OTROS PASIVOS NO FINANCIEROS ", "PASIVOS POR IMPUESTOS",
           "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR",
           "CUENTAS POR PAGAR A PARTES RELACIONADAS", "BENEFICIOS A LOS EMPLEADOS"]
PAS_NCTE = ["CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR NO CORRIENTES",
            "PASIVOS POR IMPUESTOS DIFERIDOS"]
CAT_EFECTIVO = "EFECTIVO Y EQUIVALENTE AL EFECTIVO"
CAT_CXC = "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES"
CAT_CXP = "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR"

# ── Códigos que el usuario confirma (PUC por defecto, o los que se detectan en el archivo) ───────
CONCEPTOS = {"inventarios": "Inventarios",
             "costo_ventas": "Costo de ventas",
             "dya": "Depreciaciones y amortizaciones (gasto del período)",
             "intereses": "Gastos por intereses"}
COD_COLS = ["Concepto", "Códigos de cuenta"]
META_COLS = ["Indicador", "Meta", "Se cumple cuando el valor es"]
MAYOR, MENOR = "mayor o igual a la meta", "menor o igual a la meta"

# id → (grupo, nombre, unidad, fórmula, sentido de «mejor»)
# unidad: "cop", "x" (veces), "pct", "dias"
INDICADORES = {
    "capital_trabajo": ("Liquidez", "Capital de trabajo", "cop", "Activo corriente − Pasivo corriente", MAYOR),
    "razon_corriente": ("Liquidez", "Razón corriente", "x", "Activo corriente ÷ Pasivo corriente", MAYOR),
    "prueba_acida": ("Liquidez", "Prueba ácida", "x", "(Activo corriente − Inventarios) ÷ Pasivo corriente", MAYOR),
    "posicion_defensiva": ("Liquidez", "Posición defensiva (días)", "dias",
                           "Efectivo ÷ (gastos operacionales desembolsables del período ÷ días del período)", MAYOR),
    "dias_cartera": ("Actividad", "Días de cartera", "dias",
                     "Cuentas por cobrar comerciales ÷ Ingresos ordinarios × días del período", MENOR),
    "rot_cartera": ("Actividad", "Rotación de cartera", "x",
                    "Ingresos ordinarios ÷ Cuentas por cobrar comerciales", MAYOR),
    "dias_inventario": ("Actividad", "Días de inventario", "dias",
                        "Inventarios ÷ Costo de ventas × días del período", MENOR),
    "rot_inventario": ("Actividad", "Rotación de inventarios", "x", "Costo de ventas ÷ Inventarios", MAYOR),
    "dias_proveedores": ("Actividad", "Días de proveedores", "dias",
                         "Cuentas por pagar comerciales ÷ Costo de ventas × días del período", MAYOR),
    "rot_proveedores": ("Actividad", "Rotación de proveedores", "x",
                        "Costo de ventas ÷ Cuentas por pagar comerciales", MENOR),
    "ciclo_conversion": ("Actividad", "Ciclo de conversión de efectivo (días)", "dias",
                         "Días de cartera + Días de inventario − Días de proveedores", MENOR),
    "margen_bruto": ("Rentabilidad", "Margen bruto", "pct", "(Ingresos ordinarios − Costo de ventas) ÷ Ingresos ordinarios", MAYOR),
    "margen_operacional": ("Rentabilidad", "Margen operacional", "pct",
                           "(Ingresos ordinarios − Costo de ventas − Gastos de administración) ÷ Ingresos ordinarios", MAYOR),
    "margen_neto": ("Rentabilidad", "Margen neto", "pct", "Utilidad del período ÷ Ingresos ordinarios", MAYOR),
    "margen_ebitda": ("Rentabilidad", "Margen EBITDA", "pct", "(Utilidad operacional + Depreciaciones y amortizaciones) ÷ Ingresos ordinarios", MAYOR),
    "roa": ("Rentabilidad", "Rentabilidad del activo (ROA)", "pct", "Utilidad del período ÷ Total de activos", MAYOR),
    "roe": ("Rentabilidad", "Rentabilidad del patrimonio (ROE)", "pct", "Utilidad del período ÷ Patrimonio", MAYOR),
    "endeudamiento": ("Endeudamiento", "Índice de endeudamiento", "pct", "Total de pasivos ÷ Total de activos", MENOR),
    "deuda_patrimonio": ("Endeudamiento", "Deuda a patrimonio", "x", "Total de pasivos ÷ Patrimonio", MENOR),
    "cobertura_intereses": ("Endeudamiento", "Cobertura de intereses", "x", "Utilidad operacional ÷ Gastos por intereses", MAYOR),
    "ebitda_intereses": ("Endeudamiento", "EBITDA sobre intereses", "x", "EBITDA ÷ Gastos por intereses", MAYOR),
}

# Metas de referencia general (el usuario las ajusta por empresa). Solo donde hay un criterio de uso común.
META_DEFECTO = {
    "capital_trabajo": (0.0, MAYOR), "razon_corriente": (1.0, MAYOR), "prueba_acida": (1.0, MAYOR),
    "endeudamiento": (0.60, MENOR), "deuda_patrimonio": (1.5, MENOR), "cobertura_intereses": (1.5, MAYOR),
    "margen_neto": (0.0, MAYOR), "roa": (0.0, MAYOR), "roe": (0.0, MAYOR),
}
# Indicadores que se calculan sobre un resultado acumulado y por eso se pueden anualizar
ANUALIZABLES = {"roa", "roe", "rot_cartera", "rot_inventario", "rot_proveedores"}


# Datos que usa cada indicador, para poder rastrear de dónde sale el número: (nombre, clave en el contexto, unidad)
_AC, _PC = ("Activo corriente", "ac", "cop"), ("Pasivo corriente", "pc", "cop")
_ING, _COS = ("Ingresos ordinarios", "ingresos", "cop"), ("Costo de ventas", "costo", "cop")
_DIAS = ("Días del período", "dias", "num")
INSUMOS = {
    "capital_trabajo": [_AC, _PC], "razon_corriente": [_AC, _PC],
    "prueba_acida": [_AC, ("Inventarios", "inventarios", "cop"), _PC],
    "posicion_defensiva": [("Efectivo y equivalentes", "efectivo", "cop"), _COS,
                           ("Gastos de administración", "gastos_adm", "cop"),
                           ("Depreciaciones y amortizaciones", "dya", "cop"), _DIAS],
    "dias_cartera": [("Cuentas por cobrar comerciales", "cxc", "cop"), _ING, _DIAS],
    "rot_cartera": [_ING, ("Cuentas por cobrar comerciales", "cxc", "cop")],
    "dias_inventario": [("Inventarios", "inventarios", "cop"), _COS, _DIAS],
    "rot_inventario": [_COS, ("Inventarios", "inventarios", "cop")],
    "dias_proveedores": [("Cuentas por pagar comerciales", "cxp", "cop"), _COS, _DIAS],
    "rot_proveedores": [_COS, ("Cuentas por pagar comerciales", "cxp", "cop")],
    "ciclo_conversion": [("Cuentas por cobrar comerciales", "cxc", "cop"), ("Inventarios", "inventarios", "cop"),
                         ("Cuentas por pagar comerciales", "cxp", "cop"), _ING, _COS, _DIAS],
    "margen_bruto": [_ING, _COS],
    "margen_operacional": [_ING, _COS, ("Gastos de administración", "gastos_adm", "cop"),
                           ("Utilidad operacional", "util_oper", "cop")],
    "margen_neto": [("Utilidad del período", "util_neta", "cop"), _ING],
    "margen_ebitda": [("Utilidad operacional", "util_oper", "cop"),
                      ("Depreciaciones y amortizaciones", "dya", "cop"), ("EBITDA", "ebitda", "cop"), _ING],
    "roa": [("Utilidad del período", "util_neta", "cop"), ("Total de activos", "activo", "cop")],
    "roe": [("Utilidad del período", "util_neta", "cop"), ("Patrimonio", "patrimonio", "cop")],
    "endeudamiento": [("Total de pasivos", "pasivo", "cop"), ("Total de activos", "activo", "cop")],
    "deuda_patrimonio": [("Total de pasivos", "pasivo", "cop"), ("Patrimonio", "patrimonio", "cop")],
    "cobertura_intereses": [("Utilidad operacional", "util_oper", "cop"), ("Gastos por intereses", "intereses", "cop")],
    "ebitda_intereses": [("EBITDA", "ebitda", "cop"), ("Gastos por intereses", "intereses", "cop")],
}
# De qué cuentas sale cada dato configurable (para mostrar el detalle): clave del contexto → clave de la configuración
DATOS_POR_CODIGO = {"Inventarios": "inventarios", "Costo de ventas": "costo_ventas",
                    "Depreciaciones y amortizaciones": "dya", "Gastos por intereses": "intereses"}


# ── Configuración ────────────────────────────────────────────────────────────────────────────────
def tabla_codigos_defecto(sugeridos=None) -> pd.DataFrame:
    sugeridos = sugeridos or {}
    return pd.DataFrame([(CONCEPTOS[k], ", ".join(sugeridos.get(k, []))) for k in CONCEPTOS], columns=COD_COLS)


def tabla_metas_defecto() -> pd.DataFrame:
    """Las metas se escriben en las unidades que se ven: pesos, veces, días y porcentajes como 60 (= 60 %)."""
    filas = []
    for k, (_g, nombre, unidad, _f, mejor) in INDICADORES.items():
        meta, sentido = META_DEFECTO.get(k, (None, mejor))
        filas.append((nombre, None if meta is None else (meta * 100 if unidad == "pct" else meta), sentido))
    return pd.DataFrame(filas, columns=META_COLS)


def sugerir_codigos(base: pd.DataFrame, mapa: pd.DataFrame = None) -> dict:
    """Busca en el archivo las cuentas que parecen ser inventarios, costo de ventas, depreciaciones e
    intereses. Es solo una sugerencia: el usuario la confirma."""
    b = base[base["cod"] != ""].drop_duplicates("cod")
    nombre = b["Nombre cuenta"].astype(str).str.lower()

    def cima(codigos):                       # solo las cuentas de arriba (las de abajo ya van incluidas)
        codigos = sorted(set(codigos), key=lambda c: (len(c), c))
        out = []
        for c in codigos:
            if not any(c.startswith(o) for o in out):
                out.append(c)
        return out

    inv = cima(b.loc[b["cod"].str.startswith("1") & nombre.str.contains("inventar"), "cod"])
    costo = [c for c in ["61"] if b["cod"].str.startswith(c).any()]
    if not costo:
        costo = cima(b.loc[b["cod"].str[:1].isin(["6", "7"]) & nombre.str.contains("costo de ventas"), "cod"])
    dya = cima(b.loc[b["cod"].str[:1].isin(["5", "6", "7"]) & nombre.str.contains("deprec|amortiz"), "cod"])
    interes = cima(b.loc[b["cod"].str.startswith("53") & nombre.str.contains("inter[eé]s"), "cod"])
    return {"inventarios": inv, "costo_ventas": costo, "dya": dya, "intereses": interes}


def preparar_cfg(cod_df=None, meta_df=None) -> dict:
    """{'cod': {concepto: [códigos]}, 'meta': {id: (meta, sentido)}}."""
    cfg = {"cod": {k: [] for k in CONCEPTOS}, "meta": {}}
    if cod_df is not None:
        inv = {v: k for k, v in CONCEPTOS.items()}
        for _, f in cod_df.iterrows():
            k = inv.get(E._txt(f.get("Concepto")))
            if k:
                cfg["cod"][k] = E.lista_codigos(f.get(COD_COLS[1]))
    por_nombre = {v[1]: k for k, v in INDICADORES.items()}
    base_meta = META_DEFECTO if meta_df is None else {}
    for k, (m, s) in base_meta.items():
        cfg["meta"][k] = (m, s)
    if meta_df is not None:
        for _, f in meta_df.iterrows():
            k = por_nombre.get(E._txt(f.get("Indicador")))
            if not k:
                continue
            m = f.get("Meta")
            sentido = E._txt(f.get(META_COLS[2])) or INDICADORES[k][4]
            if m is None or pd.isna(m) or E._txt(m) == "":
                continue
            try:
                valor = float(m) / 100.0 if INDICADORES[k][2] == "pct" else float(m)
                cfg["meta"][k] = (valor, sentido if sentido in (MAYOR, MENOR) else INDICADORES[k][4])
            except (TypeError, ValueError):
                continue
    return cfg


# ── Datos de partida ─────────────────────────────────────────────────────────────────────────────
def saldo_codigos(base: pd.DataFrame, codigos, mes=None, acumulado=False) -> float:
    """Suma el saldo de las cuentas indicadas (cada una con su total o su detalle, sin contar dos veces).
    mes=None usa todas las filas del archivo (período anterior dentro del mismo archivo)."""
    if not codigos:
        return 0.0
    if mes is None:
        meses = None
    else:
        meses = E.meses_hasta(mes) if acumulado else [mes]
    total = 0.0
    sin_hijas = E.simplificar_reglas([(c, "x") for c in codigos])      # evita sumar dos veces una cuenta y su hija
    for cod, _ in sin_hijas:
        v = E.saldo_cuenta(base, cod, meses)
        total += 0.0 if v is None else v
    return float(total)


def piezas_balance(esf: dict) -> dict:
    g, ex = esf["grupos"], esf.get("extras", {})
    suma = lambda lista, sec: (sum(g.get(k, 0) for k in lista) + sum(ex.get(sec, {}).values()))
    p = {"ac": suma(ACT_CTE, "Activo corriente"), "anc": suma(ACT_NCTE, "Activo no corriente"),
         "pc": suma(PAS_CTE, "Pasivo corriente"), "pnc": suma(PAS_NCTE, "Pasivo no corriente"),
         "activo": esf["total_activo"], "pasivo": esf["total_pasivo"], "patrimonio": esf["total_patrimonio"],
         "efectivo": g.get(CAT_EFECTIVO, 0.0), "cxc": g.get(CAT_CXC, 0.0), "cxp": g.get(CAT_CXP, 0.0)}
    p["descuadre_activo"] = p["ac"] + p["anc"] - p["activo"]
    p["descuadre_pasivo"] = p["pc"] + p["pnc"] - p["pasivo"]
    return p


def contexto(esf, eri, base, mes, cfg_ind, anualizar=False, n_meses=None) -> dict:
    """Todas las cifras base de los indicadores, con sus nombres."""
    n = n_meses or (E.numero_mes(mes) if mes in E.MESES_ORDEN else 12)
    b = piezas_balance(esf)
    cod = cfg_ind["cod"]
    acum = mes is not None and mes in E.MESES_ORDEN
    ingresos = eri["ing_ord"]
    gastos_adm = -eri["gtos_adm"]                                   # positivo
    costo = saldo_codigos(base, cod["costo_ventas"], mes if acum else None, acumulado=True)
    dya = saldo_codigos(base, cod["dya"], mes if acum else None, acumulado=True)
    intereses = saldo_codigos(base, cod["intereses"], mes if acum else None, acumulado=True)
    inventarios = saldo_codigos(base, cod["inventarios"], mes if acum else None, acumulado=False)
    util_oper = ingresos - costo - gastos_adm
    return {**b, "n_meses": n, "dias": 30 * n, "ingresos": ingresos, "gastos_adm": gastos_adm, "costo": costo,
            "dya": dya, "intereses": intereses, "inventarios": inventarios, "util_oper": util_oper,
            "ebitda": util_oper + dya, "util_neta": eri["util_per"],
            "factor": (12.0 / n) if anualizar and n else 1.0}


# ── Cálculo de los indicadores ───────────────────────────────────────────────────────────────────
def _div(num, den, motivo_den):
    """(valor, motivo). Si el denominador no sirve devuelve None y explica por qué."""
    if den is None or abs(den) < 1e-9:
        return None, motivo_den
    return num / den, ""


def calcular(c: dict) -> dict:
    """{id: (valor o None, motivo si no aplica)}."""
    r = {}
    f = c["factor"]
    r["capital_trabajo"] = (c["ac"] - c["pc"], "")
    r["razon_corriente"] = _div(c["ac"], c["pc"], "No hay pasivos corrientes")
    r["prueba_acida"] = _div(c["ac"] - c["inventarios"], c["pc"], "No hay pasivos corrientes")

    gasto_caja = c["costo"] + c["gastos_adm"] - c["dya"]
    if gasto_caja <= 0:
        r["posicion_defensiva"] = (None, "No hay gastos operacionales desembolsables en el período")
    else:
        r["posicion_defensiva"] = _div(c["efectivo"], gasto_caja / c["dias"], "")

    ing_ok = c["ingresos"] > 0
    if ing_ok:
        r["dias_cartera"] = (c["cxc"] / c["ingresos"] * c["dias"], "")
        r["rot_cartera"] = _div(c["ingresos"] * f, c["cxc"], "No hay cuentas por cobrar comerciales")
    else:
        r["dias_cartera"] = (None, "No hay ingresos ordinarios en el período")
        r["rot_cartera"] = (None, "No hay ingresos ordinarios en el período")

    sin_costo = "No hay costo de ventas (revisa los códigos en «Configurar indicadores»)"
    if c["costo"] > 0:
        r["dias_inventario"] = (c["inventarios"] / c["costo"] * c["dias"], "")
        r["rot_inventario"] = _div(c["costo"] * f, c["inventarios"], "No hay inventarios")
        r["dias_proveedores"] = (c["cxp"] / c["costo"] * c["dias"], "")
        r["rot_proveedores"] = _div(c["costo"] * f, c["cxp"], "No hay cuentas por pagar comerciales")
        di, dp = r["dias_inventario"][0], r["dias_proveedores"][0]
        dc = r["dias_cartera"][0]
        r["ciclo_conversion"] = ((dc + di - dp), "") if dc is not None else (None, "No hay ingresos ordinarios")
    else:
        for k in ("dias_inventario", "rot_inventario", "dias_proveedores", "rot_proveedores", "ciclo_conversion"):
            r[k] = (None, sin_costo)

    if ing_ok:
        r["margen_bruto"] = ((c["ingresos"] - c["costo"]) / c["ingresos"], "") if c["costo"] > 0 else (
            None, sin_costo)
        r["margen_operacional"] = (c["util_oper"] / c["ingresos"], "")
        r["margen_neto"] = (c["util_neta"] / c["ingresos"], "")
        r["margen_ebitda"] = (c["ebitda"] / c["ingresos"], "")
    else:
        for k in ("margen_bruto", "margen_operacional", "margen_neto", "margen_ebitda"):
            r[k] = (None, "No hay ingresos ordinarios en el período")

    r["roa"] = _div(c["util_neta"] * f, c["activo"], "No hay activos")
    if c["patrimonio"] > 0:
        r["roe"] = (c["util_neta"] * f / c["patrimonio"], "")
        r["deuda_patrimonio"] = (c["pasivo"] / c["patrimonio"], "")
    else:
        r["roe"] = (None, "El patrimonio es cero o negativo")
        r["deuda_patrimonio"] = (None, "El patrimonio es cero o negativo")
    r["endeudamiento"] = _div(c["pasivo"], c["activo"], "No hay activos")
    sin_int = "No hay gastos por intereses (revisa los códigos en «Configurar indicadores»)"
    if c["intereses"] > 0:
        r["cobertura_intereses"] = (c["util_oper"] / c["intereses"], "")
        r["ebitda_intereses"] = (c["ebitda"] / c["intereses"], "")
    else:
        r["cobertura_intereses"] = (None, sin_int)
        r["ebitda_intereses"] = (None, sin_int)
    return r


def dupont(c: dict) -> dict:
    """ROE = margen neto × rotación del activo × multiplicador del capital. Devuelve las 3 partes y el control."""
    if c["ingresos"] <= 0 or c["activo"] <= 0 or c["patrimonio"] <= 0:
        return {}
    f = c["factor"]
    m = c["util_neta"] / c["ingresos"]
    rot = c["ingresos"] * f / c["activo"]
    mult = c["activo"] / c["patrimonio"]
    roe = c["util_neta"] * f / c["patrimonio"]
    return {"margen_neto": m, "rotacion_activos": rot, "multiplicador": mult, "roe": m * rot * mult,
            "roe_directo": roe, "cuadra": abs(m * rot * mult - roe) < 1e-9 * max(1, abs(roe))}


# ── Presentación ─────────────────────────────────────────────────────────────────────────────────
def formato(valor, unidad) -> str:
    if valor is None:
        return "No aplica"
    if unidad == "cop":
        return f"$ {valor:,.0f}" if valor >= 0 else f"($ {abs(valor):,.0f})"
    if unidad == "pct":
        return f"{valor * 100:,.1f} %"
    if unidad == "dias":
        return f"{valor:,.0f} días"
    return f"{valor:,.2f}"


def semaforo(valor, meta_sentido):
    """'verde', 'rojo' o 'gris' (sin meta o sin valor)."""
    if valor is None or not meta_sentido:
        return "gris"
    meta, sentido = meta_sentido
    ok = valor >= meta if sentido == MAYOR else valor <= meta
    return "verde" if ok else "rojo"


def interpretar(k: str, valor, c: dict) -> str:
    """Una frase simple y factual. No da consejos: dice qué significa el número."""
    if valor is None:
        return ""
    if k == "capital_trabajo":
        return ("Los activos corrientes superan a los pasivos corrientes en " + formato(valor, "cop") + "."
                if valor >= 0 else
                "Los pasivos corrientes superan a los activos corrientes en " + formato(-valor, "cop") + ".")
    if k == "razon_corriente":
        t = f"Por cada $1 de deuda a corto plazo hay ${valor:,.2f} en activos corrientes."
        return t + (" Es menor que 1: los activos corrientes no alcanzan a cubrir esas deudas." if valor < 1 else "")
    if k == "prueba_acida":
        return f"Sin contar los inventarios, hay ${valor:,.2f} de activos corrientes por cada $1 de deuda a corto plazo."
    if k == "posicion_defensiva":
        return f"El efectivo alcanza para cubrir unos {valor:,.0f} días de gastos operacionales desembolsables."
    if k == "dias_cartera":
        return f"En promedio se tarda unos {valor:,.0f} días en cobrar, según el saldo final de cartera."
    if k == "rot_cartera":
        return f"La cartera se renovó {valor:,.2f} veces" + (" (cifra anualizada)." if c["factor"] != 1 else " en el período.")
    if k == "dias_inventario":
        return f"El inventario equivale a unos {valor:,.0f} días de costo de ventas."
    if k == "rot_inventario":
        return f"El inventario rotó {valor:,.2f} veces" + (" (cifra anualizada)." if c["factor"] != 1 else " en el período.")
    if k == "dias_proveedores":
        return f"En promedio se tarda unos {valor:,.0f} días en pagar a proveedores."
    if k == "rot_proveedores":
        return f"Las cuentas por pagar a proveedores rotaron {valor:,.2f} veces" + (" (cifra anualizada)." if c["factor"] != 1 else " en el período.")
    if k == "ciclo_conversion":
        return f"El efectivo tarda unos {valor:,.0f} días en volver, entre cobrar, vender y pagar."
    if k in ("margen_bruto", "margen_operacional", "margen_neto", "margen_ebitda"):
        nombre = {"margen_bruto": "utilidad bruta", "margen_operacional": "utilidad operacional",
                  "margen_neto": "utilidad neta", "margen_ebitda": "EBITDA"}[k]
        return f"De cada $100 de ingresos ordinarios quedan ${valor * 100:,.1f} de {nombre}."
    if k == "roa":
        return f"Cada $100 de activos generaron ${valor * 100:,.1f} de utilidad neta" + (
            " (anualizado)." if c["factor"] != 1 else " en el período.")
    if k == "roe":
        return f"Cada $100 de patrimonio generaron ${valor * 100:,.1f} de utilidad neta" + (
            " (anualizado)." if c["factor"] != 1 else " en el período.")
    if k == "endeudamiento":
        return f"El {valor * 100:,.1f} % de los activos está financiado con deuda (pasivos)."
    if k == "deuda_patrimonio":
        return f"Por cada $1 de patrimonio hay ${valor:,.2f} de deuda."
    if k == "cobertura_intereses":
        return f"La utilidad operacional cubre {valor:,.2f} veces los gastos por intereses."
    if k == "ebitda_intereses":
        return f"El EBITDA cubre {valor:,.2f} veces los gastos por intereses."
    return ""


def tabla_indicadores(act: dict, ant: dict = None, cfg_ind=None, c_act=None) -> pd.DataFrame:
    """Una fila por indicador: valor actual, valor anterior, variación, meta, semáforo e interpretación."""
    cfg_ind = cfg_ind or {"meta": META_DEFECTO}
    filas = []
    for k, (grupo, nombre, unidad, formula, _mejor) in INDICADORES.items():
        v, motivo = act[k]
        va = ant[k][0] if ant and k in ant else None
        meta = cfg_ind["meta"].get(k)
        filas.append({
            "id": k, "Grupo": grupo, "Indicador": nombre, "Unidad": unidad, "Fórmula": formula,
            "valor": v, "Actual": formato(v, unidad), "anterior": va,
            "Año anterior": formato(va, unidad) if ant else "—",
            "Variación": _variacion(v, va, unidad) if ant else "—",
            "Meta": (formato(meta[0], unidad) + (" o más" if meta[1] == MAYOR else " o menos")) if meta else "—",
            "Estado": semaforo(v, meta), "Motivo": motivo,
            "Qué significa": interpretar(k, v, c_act) if c_act else "",
        })
    return pd.DataFrame(filas)


def _variacion(v, va, unidad) -> str:
    if v is None or va is None:
        return "—"
    d = v - va
    if unidad == "pct":
        return f"{d * 100:+,.1f} pts"
    if unidad == "cop":
        return ("+" if d >= 0 else "−") + f"$ {abs(d):,.0f}"
    if unidad == "dias":
        return f"{d:+,.0f} días"
    return f"{d:+,.2f}"


# ── Análisis vertical y horizontal ───────────────────────────────────────────────────────────────
def _nombre(catalogo, g, por_defecto=None):
    m = ((catalogo or {}).get(g) or {}).get("mostrar")
    return m or (por_defecto if por_defecto is not None else g.strip().capitalize())


def filas_esf(esf: dict, catalogo=None) -> list:
    """[(rubro, valor, es_total)] con el orden del ESF."""
    g, ex = esf["grupos"], esf.get("extras", {})
    out = []

    def bloque(titulo, lista, sec):
        filas = [(_nombre(catalogo, k), g.get(k, 0.0), False) for k in lista]
        filas += [(n, v, False) for n, v in sorted(ex.get(sec, {}).items())]
        out.extend(filas)
        out.append((titulo, sum(v for _n, v, _t in filas), True))
    bloque("Total activos corrientes", ACT_CTE, "Activo corriente")
    bloque("Total activos no corrientes", ACT_NCTE, "Activo no corriente")
    out.append(("TOTAL ACTIVOS", esf["total_activo"], True))
    bloque("Total pasivos corrientes", PAS_CTE, "Pasivo corriente")
    bloque("Total pasivos no corrientes", PAS_NCTE, "Pasivo no corriente")
    out.append(("TOTAL PASIVOS", esf["total_pasivo"], True))
    for k, nombre in E.LINEAS_PATRIMONIO.items():
        out.append((nombre, esf["patrimonio"].get(k, 0.0), False))
    out.append(("Utilidad del período", esf["patrimonio"].get("periodo", 0.0), False))
    out.append(("TOTAL PATRIMONIO", esf["total_patrimonio"], True))
    out.append(("TOTAL PASIVOS Y PATRIMONIO", esf["total_pasivo"] + esf["total_patrimonio"], True))
    return out


def filas_eri(eri: dict, catalogo=None) -> list:
    nombres = {"ing_ord": "Ingresos de actividades ordinarias", "otros_ing": "Otros ingresos",
               "gtos_adm": "Gastos de administración", "otros_gto": "Otros gastos",
               "ing_fin": "Ingresos financieros", "gto_fin": "Gastos financieros"}
    ids = {"ing_ord": "INGRESOS DE ACTIVIDADES ORDINARIAS", "otros_ing": "OTROS INGRESOS",
           "gtos_adm": "GASTOS DE ADMINISTRACION", "otros_gto": "OTROS GASTOS",
           "ing_fin": "INGRESOS FINANCIEROS", "gto_fin": "GASTOS FINANCIEROS"}
    out = [(_nombre(catalogo, ids[k], nombres[k]), eri[k], False) for k in nombres]
    out += [(n, v, False) for n, v in sorted(eri.get("extras", {}).items())]
    out.append(("Utilidad antes de impuesto", eri["util_ai"], True))
    out.append((_nombre(catalogo, "PROVISION DE IMPUESTOS", "Ingreso (gasto) por impuesto"), eri["impuesto"], False))
    out.append(("Utilidad del período", eri["util_per"], True))
    return out


def vertical(filas: list, base_total: float, nombre_base: str) -> pd.DataFrame:
    """Cada rubro como porcentaje de la base (total de activos o ingresos ordinarios)."""
    return pd.DataFrame([{"Rubro": n, "Valor": v, f"% de {nombre_base}": (v / base_total if abs(base_total) > 1e-9 else None),
                          "total": t} for n, v, t in filas])


def horizontal(filas_act: list, filas_ant: list) -> pd.DataFrame:
    """Actual contra año anterior por rubro (se emparejan por nombre)."""
    ant = {n: v for n, v, _t in filas_ant}
    out = []
    for n, v, t in filas_act:
        a = ant.get(n)
        dif = None if a is None else v - a
        pct = None if (a is None or abs(a) < 1e-9) else (v - a) / abs(a)
        out.append({"Rubro": n, "Actual": v, "Año anterior": a, "Variación $": dif, "Variación %": pct, "total": t})
    return pd.DataFrame(out)


# ── Tendencia mes a mes ──────────────────────────────────────────────────────────────────────────
def serie_mensual(base, est, cfg_estados, cfg_ind, anualizar=False, tolerancia=2.0) -> pd.DataFrame:
    """Para cada mes del archivo: movimiento del mes y acumulado, balance e indicadores clave a esa fecha.
    En los meses en que el balance no cuadra (activo − pasivo − patrimonio ≠ 0) el patrimonio no es confiable
    (por ejemplo, cuando el archivo solo trae las cuentas del patrimonio en algunos meses) y se deja vacío."""
    g = est["grupos"]
    piv = est["pivot_eri"]
    cats_eri = [k for k in g["eri"] if k in piv.index]
    meses = [m for m in E.MESES_ORDEN if m in piv.columns]
    filas = []
    for m in meses:
        eri_m = E.lineas_eri(E.totales_hasta(piv, m, g["eri"]))
        esf_m = E.lineas_esf(E.saldos_en_mes(est["pivot_esf_crudo"], m, g["activo"] + g["pasivo"]),
                             E.saldos_patrimonio(base, m, (cfg_estados or {}).get("pat")), eri_m["util_per"],
                             est["catalogo"])
        c = contexto(esf_m, eri_m, base, m, cfg_ind, anualizar)
        ind = calcular(c)
        ing_mes = -float(piv.loc["INGRESOS DE ACTIVIDADES ORDINARIAS", m]) if "INGRESOS DE ACTIVIDADES ORDINARIAS" in piv.index else 0.0
        util_mes = -float(piv.loc[cats_eri, m].sum()) if cats_eri else 0.0
        cuadra = abs(esf_m["diferencia"]) <= tolerancia
        filas.append({"Mes": m, "Ingresos del mes": ing_mes, "Utilidad neta del mes": util_mes,
                      "Ingresos acumulados": c["ingresos"], "Utilidad acumulada": c["util_neta"],
                      "Total activos": c["activo"], "Total pasivos": c["pasivo"],
                      "Patrimonio": c["patrimonio"] if cuadra else None,
                      "Diferencia del balance": esf_m["diferencia"],
                      "Capital de trabajo": ind["capital_trabajo"][0], "Razón corriente": ind["razon_corriente"][0],
                      "Índice de endeudamiento": ind["endeudamiento"][0], "Margen neto": ind["margen_neto"][0]})
    return pd.DataFrame(filas)


# ── Alertas de calidad ───────────────────────────────────────────────────────────────────────────
def alertas(c: dict, validaciones: list, sin_cat, cfg_ind, mapa: pd.DataFrame = None,
            dif_ant=None, tolerancia: float = 2.0) -> list:
    """[(nivel, texto)] con nivel 'error', 'aviso' o 'info'. Dicen en qué hay que fijarse antes de usar el informe."""
    out = []
    if any(v["estado"] == "Diferencia" for v in validaciones):
        malos = ", ".join(v["control"].split(" (")[0] for v in validaciones if v["estado"] == "Diferencia")
        out.append(("error", f"Hay totales que no cuadran contra el Anexo ({malos}). Los indicadores heredan esa "
                             "diferencia: revisa la pestaña Validaciones antes de usarlos."))
    if dif_ant is not None and abs(dif_ant) > tolerancia:
        out.append(("aviso", f"El balance del año anterior no cuadra (activo − pasivo − patrimonio = {dif_ant:,.0f}): "
                             "las comparaciones que usan patrimonio no son confiables."))
    if sin_cat is not None and len(sin_cat):
        out.append(("aviso", f"Hay {len(sin_cat)} cuenta(s) con saldo que no están en ninguna categoría; no entran en "
                             "los estados ni en los indicadores (pestaña Categorías)."))
    if abs(c["descuadre_activo"]) > 1 or abs(c["descuadre_pasivo"]) > 1:
        out.append(("error", "La clasificación corriente / no corriente no suma el total de activos o de pasivos: "
                             "alguna categoría no está en ninguna sección."))
    if c["patrimonio"] <= 0:
        out.append(("aviso", "El patrimonio es cero o negativo: ROE y deuda a patrimonio no se pueden interpretar."))
    cod = cfg_ind["cod"]
    if cod["inventarios"] and abs(c["inventarios"]) > 0 and mapa is not None and not mapa.empty:
        fuera = [x for x in cod["inventarios"]
                 if not mapa.loc[mapa["Código"].str.startswith(x) & (mapa["Categoría actual"] != ""), "Código"].any()]
        if fuera:
            out.append(("error", f"Los inventarios ({', '.join(fuera)}) no están dentro de ninguna categoría del ESF: "
                                 "no suman en el activo corriente. Crea una categoría «Inventarios» en Activo corriente "
                                 "y asígnala en el mapa de cuentas."))
    if not cod["costo_ventas"] or c["costo"] <= 0:
        out.append(("info", "No hay costo de ventas configurado o es cero: no se calculan margen bruto, rotación de "
                            "inventarios ni de proveedores (normal en empresas de servicios)."))
    elif mapa is not None and not mapa.empty:
        fuera = [x for x in cod["costo_ventas"]
                 if not mapa.loc[mapa["Código"].str.startswith(x) & (mapa["Categoría actual"] != ""), "Código"].any()]
        if fuera:
            out.append(("aviso", f"El costo de ventas ({', '.join(fuera)}) no está dentro de ninguna categoría del ERI: "
                                 "la utilidad del período no lo incluye. Asígnalo a una categoría en el mapa de cuentas."))
    if not cod["intereses"] or c["intereses"] <= 0:
        out.append(("info", "No hay gastos por intereses configurados o son cero: no se calcula la cobertura de intereses."))
    if not cod["dya"] or c["dya"] <= 0:
        out.append(("info", "No hay depreciaciones ni amortizaciones configuradas: el EBITDA es igual a la utilidad operacional."))
    elif mapa is not None and not mapa.empty:
        ok = {"GASTOS DE ADMINISTRACION"}
        mal = [x for x in cod["dya"] if not mapa.loc[mapa["Código"].str.startswith(x) & mapa["Categoría actual"].isin(ok), "Código"].any()]
        if mal and c["costo"] <= 0:
            out.append(("aviso", f"Las depreciaciones y amortizaciones ({', '.join(mal)}) no están en «Gastos de administración» "
                                 "ni en el costo de ventas: el EBITDA podría quedar sobrestimado."))
    if c["n_meses"] < 12:
        out.append(("info", f"El corte es de {c['n_meses']} mes(es): los indicadores de resultados son del período, no anuales "
                            "(puedes anualizarlos)."))
    return out
