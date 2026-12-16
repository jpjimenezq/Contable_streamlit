"""Cálculos y validaciones de los estados financieros (ESF y ERI) desde la hoja terceros_.

Convenciones del archivo de Anexos (comprobadas con el caso de diciembre de 2025):
- En `Saldo Mes`, los activos y los gastos vienen positivos, y los pasivos, el patrimonio y los
  ingresos vienen negativos (naturaleza contable).
- ESF: `Saldo Mes` es el saldo de cierre de cada mes. Se usa solo el mes de corte.
- ERI: `Saldo Mes` es el movimiento de cada mes. Se suman los meses hasta el corte.
- Todas las líneas se presentan con signo (sin valor absoluto): activos = +saldo, pasivos y
  patrimonio = −saldo, y cada línea del ERI = −saldo (ingresos positivos, gastos negativos).
"""
import calendar
import difflib
import re
import datetime
from collections import defaultdict

import pandas as pd

MESES_ORDEN = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
               "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

GRUPOS_ERI = ["INGRESOS DE ACTIVIDADES ORDINARIAS", "OTROS INGRESOS",
              "GASTOS DE ADMINISTRACION", "OTROS GASTOS",
              "INGRESOS FINANCIEROS", "GASTOS FINANCIEROS", "PROVISION DE IMPUESTOS"]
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

# Sin estas columnas no se puede calcular nada. Las demás son opcionales: otra empresa puede traer el
# archivo sin «Grupo» (las categorías se asignan entonces en la pestaña Categorías).
COLUMNAS_REQUERIDAS = ["Codigo", "Nombre cuenta", "Mes", "Saldo Mes"]
COLUMNAS_OPCIONALES = ["Nit", "Nombre tercero", "Cuenta", "Grupo"]

# Configuración editable desde el portal (valores por defecto = PUC colombiano)
LINEAS_PATRIMONIO = {"capital": "Capital emitido", "superavit": "Superávit de capital",
                     "reservas": "Reservas", "acumulada": "Utilidad acumulada"}
PAT_DEFECTO = {"capital": ["31"], "superavit": ["32"], "reservas": ["33"], "acumulada": ["36", "37"]}
CONTROLES_VALIDACION = {"activo": "Activos", "pasivo": "Pasivos", "patrimonio": "Patrimonio",
                        "resultado": "Resultado del período"}
VAL_DEFECTO = {"activo": ["1"], "pasivo": ["2"], "patrimonio": ["3"], "resultado": ["4", "5", "6", "7"]}
PAT_COLS = ["Línea", "Códigos"]
VAL_COLS = ["Control", "Códigos de cuenta del Anexo"]
BASE_COLS = ["Categoría", "Nombre que se muestra", "Nombre en el archivo (alias)", "Ocultar si no tiene saldo"]
CLASES_RESULTADO = ("4", "5", "6", "7")  # solo para valores por defecto

_MESES_ANTERIOR = {"PERIODO ANTERIOR", "PERÍODO ANTERIOR", "PERIOD ANTERIOR",
                   "ANO ANTERIOR", "AÑO ANTERIOR", "ANTERIOR",
                   "PERIODOANT", "PERIODOANTER", "PER ANTERIOR"}


def es_mes_anterior(nombre_mes) -> bool:
    """True si el valor de la columna Mes indica "período anterior"."""
    s = str(nombre_mes).strip().upper()
    if s in _MESES_ANTERIOR:
        return True
    return "ANTERIOR" in s or ("PERIOD" in s and "ANT" in s)


# ── Fechas y encabezados ──────────────────────────────────────────────────────
def numero_mes(mes: str) -> int:
    return MESES_ORDEN.index(mes) + 1


def fecha_corte(mes: str, anio: int) -> datetime.date:
    """Último día del mes de corte."""
    n = numero_mes(mes)
    return datetime.date(anio, n, calendar.monthrange(anio, n)[1])


def texto_periodo(mes: str, anio: int) -> str:
    """Ejemplo: AL 31 DE DICIEMBRE DE 2025 Y 31 DE DICIEMBRE DE 2024."""
    actual, anterior = fecha_corte(mes, anio), fecha_corte(mes, anio - 1)
    return f"AL {actual.day} DE {mes} DE {anio} Y {anterior.day} DE {mes} DE {anio - 1}"


# ── Preparación de datos ──────────────────────────────────────────────────────
def codigo_texto(serie: pd.Series) -> pd.Series:
    """Código de cuenta como texto de dígitos ("" si no es numérico)."""
    num = pd.to_numeric(serie, errors="coerce")
    return num.round().astype("Int64").astype(str).where(num.notna(), "")


def _clave_grupo(nombre) -> str:
    return str(nombre).strip().upper()


def _canon(catalogo=None) -> dict:
    """texto en mayúsculas → nombre oficial de la categoría (incluye los alias definidos por el usuario)."""
    if not catalogo:
        return {_clave_grupo(g): g for g in GRUPOS_ERI + GRUPOS_ESF_ACTIVO + GRUPOS_ESF_PASIVO}
    canon = {_clave_grupo(g): g for g in catalogo}
    for g, d in catalogo.items():
        for a in d.get("alias", []):
            canon.setdefault(_clave_grupo(a), g)
    return canon


def normalizar_grupos(serie: pd.Series, catalogo=None) -> pd.Series:
    """Unifica mayúsculas y espacios de los grupos con los nombres oficiales (y las categorías añadidas)."""
    canon = _canon(catalogo)
    return serie.map(lambda x: canon.get(_clave_grupo(x), x) if pd.notna(x) else x)


def meses_hasta(mes: str):
    return MESES_ORDEN[: numero_mes(mes)]


# ── Validación del archivo al cargarlo ────────────────────────────────────────
def completar_columnas(df: pd.DataFrame) -> pd.DataFrame:
    """Agrega vacías las columnas opcionales que el archivo no trae."""
    for c in COLUMNAS_OPCIONALES:
        if c not in df.columns:
            df[c] = float("nan")
    return df


def validar_entrada(df: pd.DataFrame):
    """Revisa la hoja terceros_ tal como se leyó. Devuelve (errores, avisos).

    Cada incidencia es un dict: fila (de Excel, o None), columna y motivo.
    Los errores impiden calcular; los avisos no.
    """
    errores, avisos = [], []
    faltan = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltan:
        errores.append({"fila": None, "columna": ", ".join(faltan),
                        "motivo": "Faltan columnas obligatorias en la hoja terceros_ (Codigo, Nombre cuenta, "
                                  "Mes y Saldo Mes)"})
        return errores, avisos
    if "Grupo" not in df.columns or df["Grupo"].notna().sum() == 0:
        avisos.append({"fila": None, "columna": "Grupo",
                       "motivo": "El archivo no trae categorías en la columna «Grupo». Asígnalas en la pestaña "
                                 "Categorías (puedes empezar con la sugerencia basada en el PUC)."})
    for c in ("Nit", "Nombre tercero"):
        if c not in df.columns:
            avisos.append({"fila": None, "columna": c,
                           "motivo": f"El archivo no trae la columna «{c}»: no habrá detalle por tercero."})

    # Importes: la primera fila de datos es la 2 de Excel (la 1 trae los encabezados)
    bruto = df["Saldo Mes"]
    numero = pd.to_numeric(bruto, errors="coerce")
    mal = df[bruto.notna() & numero.isna() & (bruto.astype(str).str.strip() != "")]
    for idx, fila in mal.head(20).iterrows():
        errores.append({"fila": int(idx) + 2, "columna": "Saldo Mes",
                        "motivo": f"El importe «{fila['Saldo Mes']}» no es un número"})
    if len(mal) > 20:
        errores.append({"fila": None, "columna": "Saldo Mes",
                        "motivo": f"Hay {len(mal) - 20} importes inválidos más"})

    # Códigos que no son números: se ignoran
    cod_txt = codigo_texto(df["Codigo"])
    raros_cod = df[(cod_txt == "") & numero.fillna(0).ne(0)]
    if len(raros_cod):
        avisos.append({"fila": int(raros_cod.index[0]) + 2, "columna": "Codigo",
                       "motivo": f"{len(raros_cod)} fila(s) con importe tienen un código vacío o que no es número y no se "
                                 "usarán (por ejemplo, una fila de totales)."})

    # Meses
    mes = df["Mes"].astype(str).str.strip().str.upper()
    sin_mes = df[df["Mes"].isna() & (numero.fillna(0) != 0)]
    for idx in sin_mes.index[:10]:
        errores.append({"fila": int(idx) + 2, "columna": "Mes",
                        "motivo": "La fila tiene importe pero no tiene mes"})
    raros = df[df["Mes"].notna() & ~mes.isin(MESES_ORDEN) & ~df["Mes"].map(es_mes_anterior)]
    for valor, g in raros.groupby(raros["Mes"].astype(str)):
        errores.append({"fila": int(g.index[0]) + 2, "columna": "Mes",
                        "motivo": f"El mes «{valor}» no se reconoce ({len(g)} filas)"})

    return errores, avisos


# ── Saldos de cuentas del Anexo ───────────────────────────────────────────────
def _prefijos(codigos) -> set:
    """Códigos que tienen otras cuentas por debajo (son totales de jerarquía)."""
    out = set()
    for c in set(codigos):
        for i in range(1, len(c)):
            out.add(c[:i])
    return out


def saldo_cuenta(base: pd.DataFrame, codigo: str, meses=None):
    """Saldo de una cuenta en el Anexo para los meses dados (None = todos).

    Usa la fila de total de la cuenta (la que no trae tercero). Si el archivo no la trae,
    suma las cuentas de detalle. Devuelve None si el código no aparece.
    """
    d = base if meses is None else base[base["Mes"].isin(list(meses))]
    padre = d[(d["cod"] == codigo) & d["Nit"].isna()]
    if len(padre):
        return float(padre["Saldo Mes"].sum())
    debajo = d[d["cod"].str.startswith(codigo) & (d["cod"] != "")]
    if debajo.empty:
        return None
    hojas = debajo[~debajo["cod"].isin(_prefijos(base["cod"]))]
    return float(hojas["Saldo Mes"].sum())


def saldos_patrimonio(base: pd.DataFrame, mes=None, cuentas=None) -> dict:
    """Capital, superávit, reservas y utilidad acumulada (valores positivos si son créditos).
    cuentas: {línea: [códigos]}; por defecto las del PUC."""
    meses = None if mes is None else [mes]
    out = {}
    for linea, codigos in (cuentas or PAT_DEFECTO).items():
        partes = [saldo_cuenta(base, c, meses) for c in codigos]
        out[linea] = -sum(p for p in partes if p is not None)
    return out


# ── Líneas de los estados (con signo de presentación) ─────────────────────────
def totales_hasta(pivot_eri: pd.DataFrame, mes: str, grupos=None) -> dict:
    """ERI acumulado por grupo: suma de los meses hasta el corte."""
    cols = [m for m in meses_hasta(mes) if m in pivot_eri.columns]
    return {g: (float(pivot_eri.loc[g, cols].sum()) if g in pivot_eri.index else 0.0)
            for g in (grupos or GRUPOS_ERI)}


def saldos_en_mes(pivot_esf: pd.DataFrame, mes: str, grupos=None) -> dict:
    """ESF: saldo de cierre por grupo en el mes de corte."""
    grupos = grupos or (GRUPOS_ESF_ACTIVO + GRUPOS_ESF_PASIVO)
    return {g: (float(pivot_esf.loc[g, mes]) if g in pivot_esf.index and mes in pivot_esf.columns else 0.0)
            for g in grupos}


def lineas_eri(totales: dict) -> dict:
    """Cada línea = −(suma de Saldo Mes): ingresos positivos y gastos negativos.
    Las categorías añadidas por el usuario (claves que no son de la lista base) van en «extras»."""
    v = lambda g: -float(totales.get(g, 0) or 0)
    ing_ord, otros_ing, ing_fin = v("INGRESOS DE ACTIVIDADES ORDINARIAS"), v("OTROS INGRESOS"), v("INGRESOS FINANCIEROS")
    gtos_adm, otros_gto, gto_fin = v("GASTOS DE ADMINISTRACION"), v("OTROS GASTOS"), v("GASTOS FINANCIEROS")
    impuesto = v("PROVISION DE IMPUESTOS")
    extras = {g: -float(x or 0) for g, x in totales.items() if g not in GRUPOS_ERI}
    util_ai = ing_ord + otros_ing + gtos_adm + otros_gto + ing_fin + gto_fin + sum(extras.values())
    return {
        "extras": extras,
        "ing_ord": ing_ord, "otros_ing": otros_ing, "gtos_adm": gtos_adm, "otros_gto": otros_gto,
        "ing_fin": ing_fin, "gto_fin": gto_fin, "impuesto": impuesto,
        "ganancia_bruta": ing_ord, "util_ai": util_ai, "util_per": util_ai + impuesto,
        "ingresos": ing_ord + otros_ing + ing_fin + sum(x for x in extras.values() if x > 0),
        "gastos": gtos_adm + otros_gto + gto_fin + impuesto + sum(x for x in extras.values() if x < 0),
    }


def lineas_esf(saldos: dict, patrimonio: dict, utilidad: float, catalogo=None) -> dict:
    """Activos = +saldo; pasivos = −saldo; patrimonio = cuentas 31 a 37 más la utilidad del período.
    «extras»: categorías añadidas por el usuario, por sección."""
    lado = {g: "activo" for g in GRUPOS_ESF_ACTIVO}
    lado.update({g: "pasivo" for g in GRUPOS_ESF_PASIVO})
    seccion = {}
    for g, d in (catalogo or {}).items():
        if d["estado"] == "ESF":
            lado[g] = d["lado"]
            if not d["base"]:
                seccion[g] = d["seccion"]
    grupos, extras = {}, {}
    for g in lado:
        v = float(saldos.get(g, 0) or 0)
        grupos[g] = v if lado[g] == "activo" else -v
        if g in seccion:
            extras.setdefault(seccion[g], {})[g] = grupos[g]
    total_activo = sum(v for g, v in grupos.items() if lado[g] == "activo")
    total_pasivo = sum(v for g, v in grupos.items() if lado[g] == "pasivo")
    pat = {k: float(patrimonio.get(k, 0) or 0) for k in LINEAS_PATRIMONIO}
    pat["periodo"] = float(utilidad)
    total_pat = sum(pat.values())
    return {"grupos": grupos, "extras": extras, "patrimonio": pat, "total_activo": total_activo,
            "total_pasivo": total_pasivo, "total_patrimonio": total_pat,
            "diferencia": total_activo - total_pasivo - total_pat}


# ── Categorías y reglas por código (editables desde el portal) ────────────────
# Cada categoría de los estados (Efectivo, Ingresos ordinarios…) hoy viene escrita como texto en la
# columna «Grupo» del archivo. Aquí se añaden dos cosas que el usuario puede editar:
#   1) categorías adicionales (nombre, estado y sección donde aparecen)
#   2) reglas: «las cuentas cuyo código empiece por X van a la categoría Y»
# Gana la regla con el código más largo, y se cuenta cada peso una sola vez.
SECCIONES = {
    "Activo corriente": ("ESF", "activo"),
    "Activo no corriente": ("ESF", "activo"),
    "Pasivo corriente": ("ESF", "pasivo"),
    "Pasivo no corriente": ("ESF", "pasivo"),
    "Otros ingresos y gastos (antes de impuesto)": ("ERI", "eri"),
}
CATEGORIAS_COLS = ["Categoría", "Estado", "Sección"]
REGLAS_COLS = ["Código", "Categoría"]
_CLASE_POR_LADO = {"activo": "1", "pasivo": "2", "eri": "4567"}


def _txt(x) -> str:
    if x is None or (not isinstance(x, str) and pd.isna(x)):
        return ""
    return str(x).strip()


def _cod_txt(x) -> str:
    """Código escrito por el usuario: acepta 1110501, '1110501' o 1110501.0."""
    if isinstance(x, (int, float)) and not pd.isna(x):
        return str(int(x))
    s = _txt(x)
    if s.endswith(".0"):
        s = s[:-2]
    return "".join(ch for ch in s if ch.isdigit())


def ordenar_meses(meses) -> list:
    meses = list(meses)
    return [m for m in MESES_ORDEN if m in meses] + sorted(m for m in meses if m not in MESES_ORDEN)


def lista_codigos(texto) -> list:
    """«36, 37» o «36;37» → ['36', '37'] (solo dígitos, sin repetidos)."""
    if isinstance(texto, (int, float)) and not pd.isna(texto):
        return [str(int(texto))]
    out = []
    for parte in re.split(r"[,;\s]+", _txt(texto)):
        d = "".join(ch for ch in parte if ch.isdigit())
        if d and d not in out:
            out.append(d)
    return out


def tabla_patrimonio_defecto() -> pd.DataFrame:
    return pd.DataFrame([(LINEAS_PATRIMONIO[k], ", ".join(v)) for k, v in PAT_DEFECTO.items()], columns=PAT_COLS)


def tabla_validaciones_defecto() -> pd.DataFrame:
    return pd.DataFrame([(CONTROLES_VALIDACION[k], ", ".join(v)) for k, v in VAL_DEFECTO.items()],
                        columns=VAL_COLS)


def tabla_base_defecto() -> pd.DataFrame:
    filas = [(g.strip(), "", "", False) for g in GRUPOS_ERI + GRUPOS_ESF_ACTIVO + GRUPOS_ESF_PASIVO]
    return pd.DataFrame(filas, columns=BASE_COLS)


def preparar_config(pat_df=None, val_df=None, base_df=None):
    """(cfg, avisos). cfg = {"pat": {línea: [códigos]}, "val": {control: [códigos]}, "base": {categoría: {...}}}."""
    cfg = {"pat": {k: list(v) for k, v in PAT_DEFECTO.items()},
           "val": {k: list(v) for k, v in VAL_DEFECTO.items()}, "base": {}}
    avisos = []
    if pat_df is not None:
        inv = {v: k for k, v in LINEAS_PATRIMONIO.items()}
        for _, f in pat_df.iterrows():
            k = inv.get(_txt(f.get("Línea")))
            if k:
                cfg["pat"][k] = lista_codigos(f.get("Códigos"))
    if val_df is not None:
        inv = {v: k for k, v in CONTROLES_VALIDACION.items()}
        for _, f in val_df.iterrows():
            k = inv.get(_txt(f.get("Control")))
            if k:
                cods = lista_codigos(f.get(VAL_COLS[1]))
                if cods:
                    cfg["val"][k] = cods
                else:
                    avisos.append(f"Validación «{CONTROLES_VALIDACION[k]}» sin códigos: se usan los del PUC.")
    if base_df is not None:
        canon = {_clave_grupo(g): g for g in GRUPOS_ERI + GRUPOS_ESF_ACTIVO + GRUPOS_ESF_PASIVO}
        for _, f in base_df.iterrows():
            g = canon.get(_clave_grupo(_txt(f.get("Categoría"))))
            if not g:
                continue
            alias = [a.strip() for a in re.split(r"[;|]", _txt(f.get("Nombre en el archivo (alias)"))) if a.strip()]
            ocultar = f.get("Ocultar si no tiene saldo")
            cfg["base"][g] = {"mostrar": _txt(f.get("Nombre que se muestra")), "alias": alias,
                              "ocultar": bool(ocultar) if not pd.isna(ocultar) else False}
    return cfg, avisos


def _val(cfg) -> dict:
    return (cfg or {}).get("val") or VAL_DEFECTO


def _comparte(cod: str, codigos) -> bool:
    """El código es una de esas cuentas, cuelga de una de ellas o las contiene."""
    return any(cod.startswith(c) or c.startswith(cod) for c in codigos)


def _lado_ok(cod: str, lado: str, cfg) -> bool:
    v = _val(cfg)
    return _comparte(cod, v["activo"] if lado == "activo" else v["pasivo"] if lado == "pasivo" else v["resultado"])


def catalogo_categorias(extra=None, cfg=None):
    """(catálogo, avisos). catálogo: nombre → {estado, lado, seccion, base, mostrar, alias, ocultar}."""
    cat = {}
    ajustes = (cfg or {}).get("base", {})
    for lista, estado, lado in ((GRUPOS_ERI, "ERI", "eri"), (GRUPOS_ESF_ACTIVO, "ESF", "activo"),
                                (GRUPOS_ESF_PASIVO, "ESF", "pasivo")):
        for g in lista:
            a = ajustes.get(g, {})
            cat[g] = {"estado": estado, "lado": lado, "seccion": None, "base": True,
                      "mostrar": a.get("mostrar") or "", "alias": a.get("alias", []),
                      "ocultar": bool(a.get("ocultar", False))}
    avisos = []
    if extra is None or len(extra) == 0:
        return cat, avisos
    claves = {_clave_grupo(n) for n in cat}
    for _, fila in extra.iterrows():
        nombre = _txt(fila.get("Categoría"))
        if not nombre:
            continue
        estado, secc = _txt(fila.get("Estado")).upper(), _txt(fila.get("Sección"))
        if _clave_grupo(nombre) in claves:
            avisos.append(f"La categoría «{nombre}» ya existe; se ignoró la fila repetida.")
        elif secc not in SECCIONES:
            avisos.append(f"La categoría «{nombre}» no tiene una sección válida; no se usará.")
        elif SECCIONES[secc][0] != estado:
            avisos.append(f"La categoría «{nombre}»: la sección «{secc}» es del {SECCIONES[secc][0]}, "
                          f"pero el estado indicado es «{estado}»; no se usará.")
        else:
            cat[nombre] = {"estado": estado, "lado": SECCIONES[secc][1], "seccion": secc, "base": False,
                           "mostrar": "", "alias": [], "ocultar": False}
            claves.add(_clave_grupo(nombre))
    return cat, avisos


def reglas_validas(reglas, catalogo, cfg=None):
    """([(código, categoría)], avisos). Ordenadas de la más corta a la más larga."""
    canon = _canon(catalogo)
    out, avisos = {}, []
    if reglas is None:
        return [], avisos
    for _, fila in reglas.iterrows():
        cod, nombre = _cod_txt(fila.get("Código")), _txt(fila.get("Categoría"))
        if not cod and not nombre:
            continue
        if not cod:
            avisos.append(f"Regla sin código (categoría «{nombre}»); se ignoró.")
            continue
        nombre = re.sub(r"\s*\((ESF|ERI)\)\s*$", "", nombre)      # las listas muestran «Nombre (ESF)»
        cat = canon.get(_clave_grupo(nombre))
        if cat is None:
            avisos.append(f"Regla {cod}: la categoría «{nombre}» no existe; se ignoró.")
            continue
        if not _lado_ok(cod, catalogo[cat]["lado"], cfg):
            avisos.append(f"Regla {cod} → «{cat}»: el código no corresponde a una cuenta de ese tipo de estado; "
                          f"se ignoró.")
            continue
        if cod in out and out[cod] != cat:
            avisos.append(f"El código {cod} está en dos reglas; se usa la última («{cat}»).")
        out[cod] = cat
    return sorted(out.items(), key=lambda kv: (len(kv[0]), kv[0])), avisos


def _serie_codigo(b: pd.DataFrame, prefs: set, meses: list, cod: str):
    """Saldo por mes de una cuenta (su fila de total o, si no hay, la suma de su detalle). None si no existe."""
    sub = b[b["cod"].str.startswith(cod)]
    if sub.empty:
        return None
    padre = sub[(sub["cod"] == cod) & sub["Nit"].isna()].groupby("Mes")["Saldo Mes"].sum()
    hojas = sub[~sub["cod"].isin(prefs)].groupby("Mes")["Saldo Mes"].sum()
    return {m: float(padre[m]) if m in padre.index else float(hojas.get(m, 0.0)) for m in meses}


def aplicar_reglas(base: pd.DataFrame, catalogo: dict, reglas: list):
    """Reparte los saldos entre categorías. Devuelve (aportes, unidades, avisos).

    aportes: DataFrame cod, Mes, cat, valor (la suma por categoría y mes es el resultado).
    unidades: lista interna para reconstruir el detalle por tercero.
    """
    avisos = []
    b = base[base["cod"] != ""]
    meses = ordenar_meses(b["Mes"].unique())
    prefs = _prefijos(b["cod"])

    unidades = []
    etiquetado = b[b["Grupo"].notna()].copy()
    etiquetado["Grupo"] = normalizar_grupos(etiquetado["Grupo"], catalogo)
    for (cod, grupo), g in etiquetado.groupby(["cod", "Grupo"]):
        unidades.append({"cod": cod, "cat": grupo, "tipo": "real",
                         "vals": {m: float(v) for m, v in g.groupby("Mes")["Saldo Mes"].sum().items()}})

    for cod, cat in reglas:                      # de la más corta a la más larga
        debajo = [u for u in unidades if u["tipo"] == "real" and u["cod"].startswith(cod)]
        if debajo:                               # la regla toma las cuentas que ya traían categoría
            for u in debajo:
                u["cat"] = cat
            # Si el total de la cuenta es mayor que la suma de lo ya asignado (falta detalle en el archivo),
            # la diferencia también se suma a la categoría. Así la regla «falta sumar» lo corrige.
            vals = _serie_codigo(b, prefs, meses, cod)
            if vals is not None:
                resto = {m: vals[m] - sum(u["vals"].get(m, 0.0) for u in debajo) for m in meses}
                if any(abs(v) > 0.005 for v in resto.values()):
                    unidades.append({"cod": cod, "cat": cat, "tipo": "pos", "vals": resto})
            continue
        vals = _serie_codigo(b, prefs, meses, cod)
        if vals is None:
            avisos.append(f"Regla {cod} → «{cat}»: ese código no aparece en el archivo.")
            continue
        ancestros = [u for u in unidades if u["tipo"] in ("real", "pos")
                     and cod.startswith(u["cod"]) and u["cod"] != cod]
        if ancestros:                            # se saca de la categoría de la cuenta que la contiene
            anc = max(ancestros, key=lambda u: len(u["cod"]))
            unidades.append({"cod": cod, "cat": anc["cat"], "tipo": "neg",
                             "vals": {m: -v for m, v in vals.items()}})
        unidades.append({"cod": cod, "cat": cat, "tipo": "pos", "vals": vals})

    filas = [(u["cod"], m, u["cat"], v) for u in unidades for m, v in u["vals"].items() if v != 0]
    aportes = pd.DataFrame(filas, columns=["cod", "Mes", "cat", "valor"])
    return aportes, unidades, avisos


def construir_estados(base: pd.DataFrame, categorias=None, reglas=None, cfg=None) -> dict:
    """Pivotes y detalle de ESF y ERI con las categorías y reglas dadas."""
    catalogo, av1 = catalogo_categorias(categorias, cfg)
    pares, av2 = reglas_validas(reglas, catalogo, cfg)
    aportes, unidades, av3 = aplicar_reglas(base, catalogo, pares)

    grupos = {}
    for lado, lista_base in (("eri", GRUPOS_ERI), ("activo", GRUPOS_ESF_ACTIVO), ("pasivo", GRUPOS_ESF_PASIVO)):
        extras = sorted(n for n, d in catalogo.items() if not d["base"] and d["lado"] == lado)
        grupos[lado] = list(lista_base) + extras

    meses = ordenar_meses(base.loc[base["cod"] != "", "Mes"].unique())   # todos los meses del archivo

    def pivote(lista_grupos):
        f = aportes[aportes["cat"].isin(lista_grupos)]
        p = f.groupby(["cat", "Mes"])["valor"].sum().unstack(fill_value=0)
        p = p.reindex(columns=meses, fill_value=0)
        return p.reindex([g for g in lista_grupos if g in p.index], fill_value=0)

    pivot_eri_m = pivote(grupos["eri"])
    pivot_eri = pivot_eri_m.copy()
    pivot_eri["Total general"] = pivot_eri.sum(axis=1)
    fila_total = pivot_eri.sum().to_frame().T
    fila_total.index = ["Total general"]
    pivot_eri = pd.concat([pivot_eri, fila_total])

    crudo = pivote(grupos["activo"] + grupos["pasivo"])
    pres = crudo.copy()
    for g in pres.index:
        if g in grupos["pasivo"]:
            pres.loc[g] = -pres.loc[g]
    act_r = [g for g in grupos["activo"] if g in pres.index]
    pas_r = [g for g in grupos["pasivo"] if g in pres.index]
    ta = pres.loc[act_r].sum().to_frame().T; ta.index = ["Total Activo"]
    tp = pres.loc[pas_r].sum().to_frame().T; tp.index = ["Total Pasivo"]
    pivot_esf = pd.concat([pres.loc[act_r], ta, pres.loc[pas_r], tp])

    # Detalle por tercero con la categoría final de cada cuenta
    cat_real = {u["cod"]: u["cat"] for u in unidades if u["tipo"] == "real"}
    reales = base[(base["cod"] != "") & base["Grupo"].notna()].copy()
    reales["Grupo"] = reales["cod"].map(cat_real).fillna(normalizar_grupos(reales["Grupo"], catalogo))
    nombres = base.drop_duplicates("cod").set_index("cod")["Nombre cuenta"].to_dict()
    sint = []
    for u in unidades:
        if u["tipo"] == "real":
            continue
        nombre = str(nombres.get(u["cod"], u["cod"])).strip()
        if u["tipo"] == "neg":
            nombre += " (reasignada a otra categoría)"
        for m, v in u["vals"].items():
            if v != 0:
                sint.append({"Codigo": u["cod"], "cod": u["cod"], "Nombre cuenta": nombre, "Nit": float("nan"),
                             "Nombre tercero": float("nan"), "Mes": m, "Saldo Mes": v, "Grupo": u["cat"]})
    detalle = pd.concat([reales, pd.DataFrame(sint)], ignore_index=True) if sint else reales
    cats_eri, cats_esf = set(grupos["eri"]), set(grupos["activo"] + grupos["pasivo"])
    df_eri_raw = detalle[detalle["Grupo"].isin(cats_eri)].copy()
    df_esf_raw = detalle[detalle["Grupo"].isin(cats_esf)].copy()

    return {"catalogo": catalogo, "grupos": grupos, "aportes": aportes,
            "pivot_eri": pivot_eri, "pivot_esf": pivot_esf, "pivot_esf_crudo": crudo,
            "df_eri_raw": df_eri_raw, "df_esf_raw": df_esf_raw,
            "reglas_aplicadas": pares, "avisos": av1 + av2 + av3, "unidades": unidades}


# Nombres de categorías del patrimonio: el patrimonio se arma por código de cuenta, así que no necesitan categoría
_PREFIJOS_PATRIMONIO = ("CAPITAL", "SUPERAVIT", "SUPERÁVIT", "RESERVA", "UTILIDAD O PERDIDA", "UTILIDAD O PÉRDIDA",
                        "UTILIDAD DEL", "UTILIDADES", "RESULTADO DEL EJERCICIO", "RESULTADOS DE EJERCICIOS",
                        "GANANCIAS ACUMULADAS", "PERDIDAS ACUMULADAS", "PATRIMONIO")


def es_grupo_patrimonio(nombre) -> bool:
    return _clave_grupo(nombre).startswith(_PREFIJOS_PATRIMONIO)


def avisos_grupos(base: pd.DataFrame, catalogo: dict, incluir_patrimonio: bool = False) -> list:
    """Grupos escritos en el archivo que el programa no conoce: sus filas no entran en ningún estado.
    Los del patrimonio se omiten (se arman por código) salvo que se pidan."""
    conocidos = set(_canon(catalogo))
    g = base[base["Grupo"].notna()]
    g = g[~g["Grupo"].map(_clave_grupo).isin(conocidos) & (g["Grupo"].astype(str).str.strip() != "")]
    out = []
    for nombre, f in g.groupby("Grupo"):
        if es_grupo_patrimonio(nombre) and not incluir_patrimonio:
            continue
        out.append({"grupo": nombre, "filas": len(f), "importe": float(f["Saldo Mes"].sum())})
    return out


def sugerir_equivalente(nombre: str, catalogo: dict, minimo: float = 0.8):
    """Categoría que trae el programa y que parece ser la misma que un nombre del archivo, o None.

    Solo se sugiere cuando uno de los nombres tiene las mismas palabras que el otro más alguna adicional
    (por ejemplo, sin la palabra CORRIENTES) y esa diferencia no es un «NO»: «Otros pasivos financieros» y
    «Otros pasivos NO financieros» son cosas distintas. Siempre la confirma el usuario."""
    def subsecuencia(corta, larga):          # las palabras de la corta aparecen en la larga y en el mismo orden
        it = iter(larga)
        return all(p in it for p in corta)

    a = _clave_grupo(nombre).split()
    mejor, puntaje = None, 0.0
    for n, d in catalogo.items():
        if not d["base"]:
            continue
        b = _clave_grupo(n).split()
        corta, larga = (a, b) if len(a) <= len(b) else (b, a)
        if not subsecuencia(corta, larga) or "NO" in (set(a) ^ set(b)):
            continue
        r = difflib.SequenceMatcher(None, _clave_grupo(nombre), _clave_grupo(n)).ratio()
        if r > puntaje:
            mejor, puntaje = n, r
    return (mejor, puntaje) if puntaje >= minimo else (None, puntaje)


def rotulo(nombre: str, catalogo: dict) -> str:
    """«Nombre (ESF)» o «Nombre (ERI)»: así se muestran las categorías en las listas."""
    return f"{nombre.strip()} ({catalogo[nombre]['estado']})"


def opciones_rotuladas(catalogo: dict) -> list:
    """Todas las categorías en orden alfabético, cada una con su (ESF) o (ERI)."""
    return [rotulo(n, catalogo) for n in sorted(catalogo, key=lambda n: _clave_grupo(n))]


def asignacion_actual(base: pd.DataFrame) -> pd.DataFrame:
    """Cómo viene asignado hoy en el archivo, resumido en el inicio de código más corto que no se mezcla."""
    b = base[(base["cod"] != "") & base["Grupo"].notna()]
    por_cod = b.drop_duplicates("cod").set_index("cod")["Grupo"].to_dict()
    filas = {}
    for cod, grupo in por_cod.items():
        for n in range(1, len(cod) + 1):
            p = cod[:n]
            if all(g == grupo for c, g in por_cod.items() if c.startswith(p)):
                filas[(grupo, p)] = None
                break
    pares = sorted(filas)
    # quitar los que ya cubre otro más corto de la misma categoría
    final = [(g, p) for g, p in pares if not any(q != p and p.startswith(q) for h, q in pares if h == g)]
    out = pd.DataFrame(final, columns=["Categoría", "Código"])
    out["Cuentas"] = [sum(c.startswith(p) for c in por_cod) for p in out["Código"]]
    return out[["Código", "Categoría", "Cuentas"]].sort_values(["Categoría", "Código"]).reset_index(drop=True)


def sin_categoria(base: pd.DataFrame, reglas: list, mes: str, cfg=None) -> pd.DataFrame:
    """Cuentas de balance o de resultados con saldo que no quedaron en ninguna categoría."""
    b = base[base["cod"] != ""]
    prefs = _prefijos(b["cod"])
    etiquetados = set(b.loc[b["Grupo"].notna(), "cod"])
    hojas = b[~b["cod"].isin(prefs)]
    cods_regla = [c for c, _ in reglas]
    v = _val(cfg)
    esf_cods, eri_cods = v["activo"] + v["pasivo"], v["resultado"]
    filas = []
    for cod, g in hojas.groupby("cod"):
        es_esf = any(cod.startswith(c) for c in esf_cods)
        if not es_esf and not any(cod.startswith(c) for c in eri_cods):
            continue
        if any(cod[:i] in etiquetados for i in range(1, len(cod) + 1)):
            continue
        if any(cod.startswith(r) for r in cods_regla):
            continue
        if es_esf:
            valor, estado = float(g.loc[g["Mes"] == mes, "Saldo Mes"].sum()), "ESF"
        else:
            valor, estado = float(g.loc[g["Mes"].isin(meses_hasta(mes)), "Saldo Mes"].sum()), "ERI"
        if abs(valor) < 0.005:
            continue
        filas.append({"Código": cod, "Cuenta": str(g["Nombre cuenta"].iloc[0]).strip(),
                      "Estado": estado, "Valor al corte": valor})
    out = pd.DataFrame(filas, columns=["Código", "Cuenta", "Estado", "Valor al corte"])
    return out.sort_values("Código").reset_index(drop=True)


# Sugerencia para empezar cuando el archivo no trae categorías. Sale de cómo viene asignado el Anexo de
# PCM Group (diciembre 2025): es un punto de partida para revisar, no una regla contable.
SUGERENCIA_PUC = [
    ("11", "EFECTIVO Y EQUIVALENTE AL EFECTIVO"),
    ("130", "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES"),
    ("133", "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES"),
    ("138", "CUENTAS COMERCIALES POR COBRAR Y OTRAS CUENTAS POR COBRAR CORRIENTES"),
    ("132", "CUENTAS POR COBRAR A PARTES RELACIONADAS"),
    ("135", "ACTIVOS POR IMPUESTOS"),
    ("17", "ACTIVOS POR IMPUESTOS DIFERIDOS"),
    ("12", "OTROS ACTIVOS FINANCIEROS NO CTE"),
    ("131", "OTROS ACTIVOS FINANCIEROS NO CTE"),
    ("22", "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR"),
    ("238", "CUENTAS COMERCIALES POR PAGAR Y OTRAS CUENTAS POR PAGAR NO CORRIENTES"),
    ("235", "CUENTAS POR PAGAR A PARTES RELACIONADAS"),
    ("24", "PASIVOS POR IMPUESTOS"),
    ("236", "PASIVOS POR IMPUESTOS"),
    ("27", "PASIVOS POR IMPUESTOS DIFERIDOS"),
    ("28", "OTROS PASIVOS NO FINANCIEROS"),
    ("237", "OTROS PASIVOS NO FINANCIEROS"),
    ("25", "BENEFICIOS A LOS EMPLEADOS"),
    ("26", "BENEFICIOS A LOS EMPLEADOS"),
    ("41", "INGRESOS DE ACTIVIDADES ORDINARIAS"),
    ("425", "OTROS INGRESOS"),
    ("429", "OTROS INGRESOS"),
    ("421", "INGRESOS FINANCIEROS"),
    ("51", "GASTOS DE ADMINISTRACION"),
    ("531", "OTROS GASTOS"),
    ("530", "GASTOS FINANCIEROS"),
    ("54", "PROVISION DE IMPUESTOS"),
]


def simplificar_reglas(pares) -> list:
    """Quita las reglas que ya cubre otra más corta con la misma categoría (evita ruido)."""
    out = []
    for cod, cat in sorted(pares, key=lambda kv: (len(kv[0]), kv[0])):
        if any(cod.startswith(c) and cat == k for c, k in out):
            continue
        out.append((cod, cat))
    return out


def mapa_cuentas(base: pd.DataFrame, unidades: list, mes: str, cfg=None) -> pd.DataFrame:
    """Una fila por cuenta del archivo, con la categoría en la que quedó hoy y su saldo al corte."""
    b = base[base["cod"] != ""]
    por_cod = {}
    for u in unidades:                       # primero lo que trae el archivo; encima, lo de las reglas
        if u["tipo"] == "real":
            por_cod[u["cod"]] = u["cat"]
    for u in unidades:
        if u["tipo"] == "pos":
            por_cod[u["cod"]] = u["cat"]
    v = _val(cfg)
    pat_cods = [c for codes in ((cfg or {}).get("pat") or PAT_DEFECTO).values() for c in codes] + v["patrimonio"]
    esf_cods, eri_cods = v["activo"] + v["pasivo"], v["resultado"]
    nombres = b.drop_duplicates("cod").set_index("cod")["Nombre cuenta"].astype(str).str.strip().to_dict()
    saldo_esf = b[b["Mes"] == mes].groupby("cod")["Saldo Mes"].sum().to_dict()
    saldo_eri = b[b["Mes"].isin(meses_hasta(mes))].groupby("cod")["Saldo Mes"].sum().to_dict()
    filas = []
    for cod in sorted(b["cod"].unique()):
        es_eri = any(cod.startswith(c) for c in eri_cods)
        es_esf = any(cod.startswith(c) for c in esf_cods)
        es_pat = any(cod.startswith(c) for c in pat_cods)
        if not (es_eri or es_esf or es_pat):
            continue
        cat = next((por_cod[cod[:n]] for n in range(len(cod), 0, -1) if cod[:n] in por_cod), "")
        if not cat and es_pat:
            cat = "(Patrimonio)"
        filas.append({"Código": cod, "Cuenta": nombres.get(cod, ""), "Nivel": len(cod),
                      "Estado": "ERI" if es_eri else ("ESF" if es_esf else "Patrimonio"),
                      "Categoría actual": cat,
                      "Saldo al corte": float((saldo_eri if es_eri else saldo_esf).get(cod, 0.0))})
    return pd.DataFrame(filas, columns=["Código", "Cuenta", "Nivel", "Estado", "Categoría actual", "Saldo al corte"])


# ── Cifras de resultados: movimiento de cada mes o acumulado del año ──────────────────────────────
# El saldo del balance siempre es el del cierre de cada mes. En las cuentas de resultados (ingresos, gastos,
# costos) cada empresa o sistema contable entrega una de dos cosas en «Saldo Mes»:
#   - el movimiento de ese mes (para el año se suman los meses), o
#   - el acumulado del año hasta ese mes (el año es el valor del último mes).
# Todo el programa trabaja con movimientos; si el archivo trae acumulados se convierten aquí.
MODO_AUTO = "Detectar automáticamente"
MODO_MOVIMIENTO = "Cada mes trae solo su movimiento"
MODO_ACUMULADO = "Cada mes trae el acumulado del año"
MODOS_RESULTADOS = [MODO_AUTO, MODO_MOVIMIENTO, MODO_ACUMULADO]


def _es_de_resultados(cod: str, codigos) -> bool:
    return bool(cod) and any(cod.startswith(c) for c in codigos)


def detectar_acumulado(base: pd.DataFrame, codigos_resultado, umbral: float = 0.8):
    """(es_acumulado, proporción, cuentas revisadas). Un acumulado nunca disminuye de un mes al siguiente;
    un movimiento sube y baja. Se mira la fila de total de cada cuenta de resultados."""
    b = base[base["cod"].map(lambda c: _es_de_resultados(c, codigos_resultado)) & base["Mes"].isin(MESES_ORDEN)]
    if b.empty:
        return False, None, 0
    totales = b[b["Nit"].isna()]
    usar = totales if not totales.empty else b
    p = usar.pivot_table(index="cod", columns="Mes", values="Saldo Mes", aggfunc="sum")
    meses = [m for m in MESES_ORDEN if m in p.columns]
    if len(meses) < 2:
        return False, None, 0
    ok = tot = 0
    for _, fila in p[meses].iterrows():
        v = [x for x in fila.tolist() if pd.notna(x) and abs(x) > 1e-9]
        if len(v) < 2:
            continue
        tot += 1
        pasos = list(zip(v, v[1:]))
        no_baja = all((a * b2 > 0) and abs(b2) >= abs(a) - 1e-6 for a, b2 in pasos)
        # un acumulado casi siempre sube; un gasto fijo (sueldo, arriendo) repite el mismo valor cada mes
        sube = sum(abs(b2) - abs(a) > 0.5 for a, b2 in pasos) / len(pasos)
        ok += bool(no_baja and sube >= 0.5)
    if tot < 8:                      # muy pocas cuentas para decidir sin riesgo
        return False, (ok / tot if tot else None), tot
    return (ok / tot) >= umbral, ok / tot, tot


def a_movimientos(base: pd.DataFrame, codigos_resultado) -> pd.DataFrame:
    """Convierte los acumulados del año de las cuentas de resultados en el movimiento de cada mes
    (acumulado del mes − acumulado del mes anterior), fila por fila (cuenta + tercero)."""
    b = base.copy()
    mask = b["cod"].map(lambda c: _es_de_resultados(c, codigos_resultado)) & b["Mes"].isin(MESES_ORDEN)
    if not mask.any():
        return b
    b["Saldo Mes"] = b["Saldo Mes"].astype(float)
    sub = b.loc[mask, ["cod", "Nit", "Nombre tercero", "Mes", "Saldo Mes"]].copy()
    nit = sub["Nit"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True).where(sub["Nit"].notna(), "")
    ter = sub["Nombre tercero"].astype(str).str.strip().where(sub["Nombre tercero"].notna(), "")
    sub["_k"] = sub["cod"] + "|" + nit.where(nit != "", ter)          # el Nit identifica al tercero; el nombre solo si no hay Nit
    sub["_m"] = sub["Mes"].map(MESES_ORDEN.index)
    vacios = set(sub.groupby("_m")["Saldo Mes"].apply(lambda x: x.abs().sum() < 1e-9).loc[lambda x: x].index)   # meses sin dato
    util = sub[~sub["_m"].isin(vacios)]
    suma = util.groupby(["_k", "_m"])["Saldo Mes"].sum().sort_index()
    mov = suma.groupby(level=0).diff().fillna(suma)       # el primer mes que aparece queda igual
    primera = ~sub.duplicated(["_k", "_m"])                # si una cuenta+tercero trae dos filas en el mes, el movimiento va en la primera
    nuevo = [float(mov.loc[(k, m)]) if (p and m not in vacios and (k, m) in mov.index) else 0.0
             for k, m, p in zip(sub["_k"], sub["_m"], primera)]
    b.loc[mask, "Saldo Mes"] = nuevo
    return b


def normalizar_resultados(base: pd.DataFrame, codigos_resultado, modo: str = MODO_AUTO):
    """(base con movimientos, info). info: modo usado, si se detectó, proporción y cuentas revisadas."""
    acum, prop, n = detectar_acumulado(base, codigos_resultado)
    if modo == MODO_ACUMULADO:
        usar = True
    elif modo == MODO_MOVIMIENTO:
        usar = False
    else:
        usar = acum
    info = {"acumulado": usar, "detectado": acum, "proporcion": prop, "cuentas": n, "modo": modo}
    return (a_movimientos(base, codigos_resultado) if usar else base), info


# ── Qué falta para que cuadre ────────────────────────────────────────────────────────────────────
def _suma_hojas(base: pd.DataFrame, cod: str, meses) -> float:
    """Suma del detalle (las cuentas de más abajo) de una cuenta, sin usar su propio total."""
    b = base[(base["cod"] != "") & base["cod"].str.startswith(cod) & base["Mes"].isin(list(meses))]
    prefs = _prefijos(base["cod"])
    return float(b[~b["cod"].isin(prefs)]["Saldo Mes"].sum())


def _lado_de_codigo(cod: str, cfg=None):
    v = _val(cfg)
    for lado in ("activo", "pasivo", "resultado"):
        if any(cod.startswith(c) for c in v[lado]):
            return lado
    return None


def desconocidas_al_corte(base: pd.DataFrame, catalogo: dict, mes: str, cfg=None) -> list:
    """Categorías del archivo que el programa no conoce, con cuánto suman al corte en activos, pasivos y resultados."""
    conocidos = set(_canon(catalogo))
    g = base[base["Grupo"].notna() & (base["cod"] != "")]
    g = g[~g["Grupo"].map(_clave_grupo).isin(conocidos) & (g["Grupo"].astype(str).str.strip() != "")]
    out = []
    for nombre, f in g.groupby("Grupo"):
        if es_grupo_patrimonio(nombre):
            continue
        suma = {"activo": 0.0, "pasivo": 0.0, "resultado": 0.0}
        for lado in suma:
            sel = f[f["cod"].map(lambda c: _lado_de_codigo(c, cfg) == lado)]
            meses = meses_hasta(mes) if lado == "resultado" else [mes]
            suma[lado] = float(sel.loc[sel["Mes"].isin(meses), "Saldo Mes"].sum())
        out.append({"grupo": nombre.strip(), **suma})
    return out


def conciliar(base: pd.DataFrame, mes: str, validaciones: list, sin_cat: pd.DataFrame, catalogo: dict,
              cfg=None, reglas=None):
    """Explica cada total que no cuadra, cuenta por cuenta. Devuelve (resumen, detalle):
    resumen = por control: lo que falta, lo explicado y lo que queda sin explicar;
    detalle = las cuentas (código y nombre) que explican la diferencia, con el motivo y qué hacer."""
    v = _val(cfg)
    ajuste = {"Total activos": ("activo", 1.0), "Total pasivos": ("pasivo", -1.0),
              "Resultado del período": ("resultado", -1.0)}
    conocidos = set(_canon(catalogo))
    hoja_mask = ~base["cod"].isin(_prefijos(base["cod"])) & (base["cod"] != "")
    desc = descuadres_jerarquia(base, 0.5, mes, cfg)
    cods_regla = [c for c, _ in (reglas or [])]
    res_filas, det = [], []
    for val in validaciones:
        if val["estado"] != "Diferencia" or val["anexo"] is None:
            continue
        nombre = val["control"].split(" (")[0]
        faltante = float(val["anexo"]) - float(val["calculado"])
        comps = []                                   # (código, cuenta, importe, motivo, qué hacer)
        if nombre in ajuste:
            lado, f = ajuste[nombre]
            meses = meses_hasta(mes) if lado == "resultado" else [mes]
            esta = lambda c: _lado_de_codigo(c, cfg) == lado
            if sin_cat is not None and len(sin_cat):
                for _, r in sin_cat[sin_cat["Código"].map(esta)].iterrows():
                    comps.append((r["Código"], r["Cuenta"], f * float(r["Valor al corte"]),
                                  "Sin categoría", "Asígnala a una categoría (mapa de cuentas o regla)"))
            g = base[hoja_mask & base["Grupo"].notna() & base["Mes"].isin(meses)]
            g = g[~g["Grupo"].map(_clave_grupo).isin(conocidos) & (g["Grupo"].astype(str).str.strip() != "")]
            g = g[~g["Grupo"].map(es_grupo_patrimonio) & g["cod"].map(esta)]
            g = g[~g["cod"].map(lambda c: any(c.startswith(r) for r in cods_regla))]      # ya resueltas con una regla
            for (grupo, cod), x in (g.groupby(["Grupo", "cod"]) if len(g) else []):
                imp = float(x["Saldo Mes"].sum())
                if abs(imp) > 0.005:
                    comps.append((cod, str(x["Nombre cuenta"].iloc[0]).strip(), f * imp,
                                  f"Su categoría «{str(grupo).strip()}» no la conoce el programa",
                                  "Resuélvela en «Categorías que trae el archivo…»"))
            if len(desc):
                d = desc[desc["Código"].map(esta) & desc["Mes"].isin(meses)]
                hondos = [c for c in d["Código"] if not any(o != c and o.startswith(c) for o in d["Código"])]
                for _, r in d[d["Código"].isin(hondos)].groupby("Código", as_index=False).agg(
                        {"Cuenta": "first", "Diferencia": "sum"}).iterrows():
                    comps.append((r["Código"], str(r["Cuenta"]).strip(), f * float(r["Diferencia"]),
                                  "Su total en el Anexo no coincide con la suma de su detalle",
                                  "Agrega este código a su categoría con una regla (toma el total de la cuenta) o corrige el archivo"))
        elif nombre.startswith("Patrimonio"):
            lineas = [c for codes in ((cfg or {}).get("pat") or PAT_DEFECTO).values() for c in codes]
            b = base[hoja_mask & (base["Mes"] == mes)]
            fuera = b[b["cod"].map(lambda c: any(c.startswith(r) for r in v["patrimonio"])
                                   and not any(c.startswith(l) for l in lineas))]
            for cod, x in fuera.groupby("cod"):
                imp = float(x["Saldo Mes"].sum())
                if abs(imp) > 0.005:
                    comps.append((cod, str(x["Nombre cuenta"].iloc[0]).strip(), -imp,
                                  "Cuenta del patrimonio que no está en ninguna línea",
                                  "Agrega su código a una línea del patrimonio (Categorías → Avanzado)"))
        else:
            continue
        explicado = sum(c[2] for c in comps)
        for cod, cuenta, imp, motivo, que in comps:
            det.append({"Control": nombre, "Código": cod, "Cuenta": cuenta, "Importe": imp, "Motivo": motivo, "Qué hacer": que})
        res_filas.append({"Control": nombre, "Falta sumar": faltante, "Explicado por las cuentas": explicado,
                          "Sin explicar": faltante - explicado})
    return (pd.DataFrame(res_filas, columns=["Control", "Falta sumar", "Explicado por las cuentas", "Sin explicar"]),
            pd.DataFrame(det, columns=["Control", "Código", "Cuenta", "Importe", "Motivo", "Qué hacer"]))


# ── Validaciones de totales contra el Anexo ───────────────────────────────────
def validar_totales(base: pd.DataFrame, mes: str, esf: dict, eri: dict, tolerancia: float, cfg=None) -> list:
    """Compara lo calculado con los totales que trae el propio Anexo (cuentas configurables)."""
    def fila(nombre, calculado, anexo, nota):
        if anexo is None:
            return {"control": nombre, "calculado": calculado, "anexo": None, "diferencia": None,
                    "estado": "Sin dato", "nota": "El Anexo no trae la fila de total de estas cuentas."}
        dif = calculado - anexo
        return {"control": nombre, "calculado": calculado, "anexo": anexo, "diferencia": dif,
                "estado": "Cuadra" if abs(dif) <= tolerancia else "Diferencia", "nota": nota}

    v = _val(cfg)

    def suma(codigos, meses):
        partes = [saldo_cuenta(base, c, meses) for c in codigos]
        validas = [p for p in partes if p is not None]
        return None if not validas else sum(validas)

    txt = lambda k: ", ".join(v[k])
    al_corte = [mes]
    activo, pasivo, patrim = suma(v["activo"], al_corte), suma(v["pasivo"], al_corte), suma(v["patrimonio"], al_corte)
    res_ = suma(v["resultado"], meses_hasta(mes))
    resultado = None if res_ is None else -res_
    pat = esf["patrimonio"]
    patrimonio_cuentas = sum(x for k, x in pat.items() if k != "periodo")

    return [
        fila(f"Total activos ({mes.title()})", esf["total_activo"], activo,
             f"Suma de las líneas de activo contra las cuentas {txt('activo')} del Anexo."),
        fila(f"Total pasivos ({mes.title()})", esf["total_pasivo"], None if pasivo is None else -pasivo,
             f"Suma de las líneas de pasivo contra las cuentas {txt('pasivo')} del Anexo."),
        fila(f"Patrimonio, sin el resultado del período ({mes.title()})", patrimonio_cuentas,
             None if patrim is None else -patrim,
             f"Contra las cuentas {txt('patrimonio')} del Anexo. Si hay diferencia, hay cuentas del patrimonio "
             "que no están en ninguna línea (revisa los códigos en la pestaña Categorías)."),
        fila("Ecuación: Activo − Pasivo − Patrimonio", esf["diferencia"], 0.0,
             "Debe ser cero. El patrimonio incluye la utilidad del período del ERI."),
        fila("Resultado del período (ERI)", eri["util_per"], resultado,
             f"Resultado por grupos contra el total de las cuentas {txt('resultado')} del Anexo. "
             "Si no cuadra, mira los totales que no coinciden con su detalle."),
    ]


def descuadres_jerarquia(base: pd.DataFrame, tolerancia: float, mes_corte: str, cfg=None) -> pd.DataFrame:
    """Cuentas cuyo total en el Anexo no es igual a la suma de su detalle (por mes)."""
    columnas = ["Mes", "Código", "Cuenta", "Total en el Anexo", "Suma del detalle", "Diferencia", "Afecta"]
    d = base[base["cod"] != ""]
    prefijos = _prefijos(d["cod"])
    hojas = d[~d["cod"].isin(prefijos)]
    sumas = defaultdict(float)
    for mes, cod, valor in zip(hojas["Mes"], hojas["cod"], hojas["Saldo Mes"]):
        for i in range(1, len(cod) + 1):
            sumas[(mes, cod[:i])] += float(valor)
    padres = (d[d["cod"].isin(prefijos) & d["Nit"].isna()]
              .groupby(["Mes", "cod"], as_index=False)
              .agg({"Nombre cuenta": "first", "Saldo Mes": "sum"}))
    filas = []
    for _, r in padres.iterrows():
        detalle = sumas.get((r["Mes"], r["cod"]), 0.0)
        dif = float(r["Saldo Mes"]) - detalle
        if abs(dif) <= tolerancia:
            continue
        if any(r["cod"].startswith(c) for c in _val(cfg)["resultado"]):
            afecta = "ERI"
        elif r["Mes"] == mes_corte:
            afecta = "ESF del corte"
        else:
            afecta = "Otro mes"
        filas.append((r["Mes"], r["cod"], r["Nombre cuenta"], float(r["Saldo Mes"]), detalle, dif, afecta))
    out = pd.DataFrame(filas, columns=columnas)
    if out.empty:
        return out
    orden = {m: i for i, m in enumerate(MESES_ORDEN)}
    out["_m"] = out["Mes"].map(orden)
    out["_a"] = out["Diferencia"].abs()
    out = out.sort_values(["_a"], ascending=False).drop(columns=["_m", "_a"]).reset_index(drop=True)
    return out
