"""Lectura de datos, indicadores, índices e interpretaciones (sin Streamlit)."""
import io
import math
import re
import unicodedata

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

TEXTO = ["Ubigeo", "Territorio", "Provincia", "Departamento"]
# nombre de columna: (grupo, descripción, alias de encabezado aceptados)
VARIABLES = {
    "Latitud": ("ubicación", "Opcional. Grados decimales, p. ej. -18.0146", ["lat"]),
    "Longitud": ("ubicación", "Opcional. Grados decimales, p. ej. -70.2536", ["lon", "long", "lng"]),
    "Población total": ("demografía", "Número de habitantes", ["poblacion", "habitantes", "poblacion total 2025", "total poblacion"]),
    "Hombres": ("demografía", "Número de hombres", ["poblacion masculina", "varones", "poblacion hombres"]),
    "Mujeres": ("demografía", "Número de mujeres", ["poblacion femenina", "poblacion mujeres"]),
    "Población 0-14": ("demografía", "Habitantes de 0 a 14 años", ["0-14", "0 a 14", "poblacion 0 a 14 anos"]),
    "Población 15-64": ("demografía", "Habitantes de 15 a 64 años", ["15-64", "15 a 64", "poblacion 15 a 64 anos"]),
    "Población 65+": ("demografía", "Habitantes de 65 años a más", ["65+", "65 a mas", "65 y mas", "poblacion 65 y mas", "poblacion 65 a mas"]),
    "Población urbana": ("demografía", "Habitantes en área urbana", ["urbana", "pob urbana"]),
    "Superficie km2": ("demografía", "Superficie en km²", ["superficie", "area km2", "area", "superficie (km2)"]),
    "Población anterior": ("demografía", "Población del censo o año de comparación", ["poblacion censo anterior", "poblacion 2017", "poblacion inicial"]),
    "Pobreza %": ("socioeconómico", "% de población en pobreza monetaria", ["pobreza", "pobreza total", "pobreza monetaria"]),
    "Pobreza extrema %": ("socioeconómico", "% de población en pobreza extrema", ["pobreza extrema"]),
    "Ingreso mensual S/": ("socioeconómico", "Ingreso per cápita mensual en soles", ["ingreso", "ingreso per capita", "ingreso mensual", "ingreso per capita mensual"]),
    "Desempleo %": ("socioeconómico", "% de la PEA desocupada", ["desempleo", "tasa de desempleo"]),
    "Analfabetismo %": ("socioeconómico", "% de 15 años a más que no lee ni escribe", ["analfabetismo", "tasa de analfabetismo"]),
    "Años de escolaridad": ("socioeconómico", "Promedio de años de estudio (25 años a más)", ["escolaridad", "anos de estudio", "anos de educacion"]),
    "Esperanza de vida": ("socioeconómico", "Esperanza de vida al nacer, en años", ["esperanza de vida al nacer"]),
    "Anemia infantil %": ("socioeconómico", "% de niños de 6 a 35 meses con anemia", ["anemia", "anemia infantil"]),
    "Agua %": ("socioeconómico", "% de viviendas con agua por red pública", ["agua", "agua potable", "acceso a agua"]),
    "Desagüe %": ("socioeconómico", "% de viviendas con desagüe por red pública", ["desague", "saneamiento", "alcantarillado"]),
    "Electricidad %": ("socioeconómico", "% de viviendas con alumbrado eléctrico", ["electricidad", "luz", "alumbrado electrico"]),
    "Internet %": ("socioeconómico", "% de hogares con internet", ["internet"]),
}
NUMERICAS = list(VARIABLES)
COLUMNAS = TEXTO + NUMERICAS
CONTEO = {"Población total", "Hombres", "Mujeres", "Población 0-14", "Población 15-64",
          "Población 65+", "Población urbana", "Población anterior", "Superficie km2", "Ingreso mensual S/"}
SERVICIOS = ["Agua %", "Desagüe %", "Electricidad %", "Internet %"]
DEMO_IND = ["Población total", "Densidad (hab/km²)", "Crecimiento anual %", "Índice de masculinidad",
            "Razón de dependencia", "Índice de envejecimiento", "Población urbana %"]
SOCIO_IND = [v for v, m in VARIABLES.items() if m[0] == "socioeconómico"]
INDICES = ["IDT", "ICS", "IVS"]
NOMBRE_INDICE = {"IDT": "Índice de desarrollo territorial (IDT)",
                 "ICS": "Índice de cobertura de servicios (ICS)",
                 "IVS": "Índice de vulnerabilidad social (IVS)"}
PESOS = {"Pobreza %": 25.0, "Analfabetismo %": 25.0, "Anemia infantil %": 25.0, "Déficit de servicios": 25.0}
PARAM = {"anios": 8, "ev_min": 20.0, "ev_max": 85.0, "esc_max": 15.0, "ing_min": 50.0, "ing_max": 5000.0,
         "pesos": PESOS}
# Indicadores en los que un valor mayor es desfavorable
ADVERSOS = {"Pobreza %", "Pobreza extrema %", "Desempleo %", "Analfabetismo %", "Anemia infantil %", "IVS"}
FAVORABLES = {"Ingreso mensual S/", "Años de escolaridad", "Esperanza de vida", "IDT", "ICS", *SERVICIOS}
CORTES = {"IDT": [0.55, 0.70, 0.80], "ICS": [0.2, 0.4, 0.6, 0.8], "IVS": [0.2, 0.4, 0.6, 0.8]}
NIVELES = {"IDT": ["Bajo", "Medio", "Alto", "Muy alto"],
           "ICS": ["Muy baja", "Baja", "Media", "Alta", "Muy alta"],
           "IVS": ["Muy baja", "Baja", "Media", "Alta", "Muy alta"]}


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9+\-]+", " ", s)).strip()


def limpiar(s):
    """Quita caracteres de control que Word y Excel no aceptan."""
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(s))


ALIAS = {}
for _c in COLUMNAS:
    ALIAS[norm(_c)] = _c
for _c, _m in VARIABLES.items():
    for _a in _m[2]:
        ALIAS.setdefault(norm(_a), _c)
ALIAS.update({"distrito": "Territorio", "nombre": "Territorio", "localidad": "Territorio", "zona": "Territorio",
              "comunidad": "Territorio", "region": "Departamento", "codigo ubigeo": "Ubigeo",
              "ubigeo inei": "Ubigeo"})


def a_numero(x, conteo=False):
    """Convierte texto peruano/español a número. Devuelve None si no es numérico."""
    if x is None or (isinstance(x, float) and math.isnan(x)) or isinstance(x, bool):
        return None
    if isinstance(x, (int, float)):
        return float(x) if math.isfinite(x) else None
    t = re.sub(r"(?i)s/\.?|%|\s", "", str(x))
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    elif "," in t:
        miles = re.fullmatch(r"-?\d{1,3}(,\d{3})+", t) and (conteo or t.count(",") > 1)
        t = t.replace(",", "") if miles else t.replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3}){2,}", t) or (conteo and re.fullmatch(r"-?\d{1,3}\.\d{3}", t)):
        t = t.replace(".", "")
    try:
        v = float(t)
        return v if math.isfinite(v) else None
    except ValueError:
        return None


def _texto(x):
    if x is None or (not isinstance(x, str) and pd.isna(x)):
        return ""
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return limpiar(x).strip()


def tabla_vacia(n=6):
    df = pd.DataFrame({c: [""] * n for c in TEXTO})
    for c in NUMERICAS:
        df[c] = pd.Series([float("nan")] * n, dtype="float64")
    return df


def leer_archivo(contenido, nombre):
    """Devuelve (tabla, notas). Reconoce la hoja y la fila de encabezados."""
    if nombre.lower().endswith(".csv"):
        for cod in ("utf-8-sig", "latin-1"):
            try:
                txt = contenido.decode(cod)
                break
            except UnicodeDecodeError:
                continue
        primera = txt.splitlines()[0] if txt.strip() else ""
        sep = max(";,\t", key=primera.count)
        hojas = {"CSV": pd.read_csv(io.StringIO(txt), sep=sep, header=None, dtype=str)}
    else:
        wb = load_workbook(io.BytesIO(contenido), data_only=True, read_only=False)
        hojas = {ws.title: pd.DataFrame(list(ws.iter_rows(values_only=True))) for ws in wb.worksheets}
    mejor = (0, None, None)
    for h, d in hojas.items():
        for i in range(min(20, len(d))):
            vistos = {ALIAS.get(norm(v)) for v in d.iloc[i] if _texto(v)} - {None}
            puntos = len(vistos) + (5 if "Territorio" in vistos else 0)
            if puntos > mejor[0]:
                mejor = (puntos, h, i)
    if mejor[1] is None:
        raise ValueError("No encontré encabezados reconocibles. Use la plantilla o una columna llamada «Territorio».")
    d, fila = hojas[mejor[1]], mejor[2]
    enc = [_texto(v) for v in d.iloc[fila]]
    cuerpo = d.iloc[fila + 1:].reset_index(drop=True)
    out, extras, notas = {}, [], [f"Se leyó la hoja «{mejor[1]}», con encabezados en la fila {fila + 1}."]
    canon = [ALIAS.get(norm(e)) if e else None for e in enc]
    if "Territorio" not in canon:
        for alt in ("Provincia", "Departamento"):
            if alt in canon:
                canon[canon.index(alt)] = "Territorio"
                notas.append(f"No había columna «Territorio»; se usó «{alt}».")
                break
        else:
            raise ValueError("Falta la columna «Territorio» (distrito, provincia, zona o comunidad).")
    for j, e in enumerate(enc):
        if not e:
            continue
        serie, c = cuerpo.iloc[:, j], canon[j]
        if c in out:
            notas.append(f"La columna «{e}» repite a «{c}» y se omitió.")
            continue
        if c in TEXTO:
            out[c] = serie.map(_texto)
            continue
        nums = serie.map(lambda x, c=c: a_numero(x, c in CONTEO))
        lleno = serie.map(lambda x: bool(_texto(x)))
        if c is None:
            if lleno.sum() == 0 or nums.notna().sum() < 0.6 * lleno.sum():
                notas.append(f"La columna «{e}» no es numérica y no se analizó.")
                continue
            c = e if e not in COLUMNAS and e not in DEMO_IND + INDICES and e not in out else f"{e} (archivo)"
            extras.append(c)
        malos = int((lleno & nums.isna()).sum())
        if malos:
            notas.append(f"«{e}»: {malos} celda(s) con texto no numérico quedaron como «sin dato».")
        out[c] = pd.to_numeric(nums, errors="coerce").astype("float64")
    df = pd.DataFrame(out)
    df = df[df["Territorio"].str.strip() != ""]
    tot = df["Territorio"].map(norm).isin(["total", "totales", "promedio", "total general"])
    if tot.any():
        notas.append("Se omitieron las filas de total o promedio; la app calcula esos valores.")
        df = df[~tot]
    for c in COLUMNAS:
        if c not in df:
            df[c] = "" if c in TEXTO else float("nan")
    if extras:
        notas.append("Columnas adicionales incorporadas: " + ", ".join(extras) + ".")
    if df.empty:
        raise ValueError("El archivo no tiene filas con datos.")
    return df[COLUMNAS + extras].reset_index(drop=True), notas


def depurar(df):
    """Valida. Devuelve (tabla limpia, observaciones). Los valores imposibles pasan a «sin dato»."""
    d, obs = df.copy(), []
    for c in TEXTO:
        d[c] = d[c].map(_texto)
    d = d[d["Territorio"] != ""].reset_index(drop=True)
    for c in d.columns:
        if c not in TEXTO:
            d[c] = pd.to_numeric(d[c], errors="coerce").astype("float64")
    T = d["Territorio"]
    rep = d.duplicated(["Territorio", "Provincia", "Departamento", "Ubigeo"], keep="first")
    if rep.any():
        obs.append("Filas repetidas omitidas: " + ", ".join(T[rep]) + ".")
        d = d[~rep].reset_index(drop=True)
        T = d["Territorio"]
    rangos = {c: (0, 100) for c in d if c.endswith("%") and c in VARIABLES}
    rangos.update({"Latitud": (-90, 90), "Longitud": (-180, 180), "Esperanza de vida": (20, 100),
                   "Años de escolaridad": (0, 25)})
    rangos.update({c: (0, float("inf")) for c in CONTEO})
    for c, (a, b) in rangos.items():
        mal = d[c].notna() & ~d[c].between(a, b)
        if c == "Superficie km2":
            mal |= d[c] == 0
        if mal.any():
            obs.append(f"«{c}» tiene valores fuera de rango en {', '.join(T[mal])}; no se usaron.")
            d.loc[mal, c] = float("nan")
    for c in [x for x in rangos if x.endswith("%")]:
        v = d[c].dropna()
        if len(v) > 1 and 0 < v.max() <= 1 and c in ("Pobreza %", "Agua %", "Desagüe %", "Electricidad %", "Internet %", "Anemia infantil %"):
            obs.append(f"Todos los valores de «{c}» son 1 o menos. Si son proporciones (0.25 = 25 %), multiplíquelos por 100.")

    def compara(partes, texto):
        s = d[partes].sum(axis=1, min_count=len(partes))
        mal = s.notna() & d["Población total"].notna() & ((s - d["Población total"]).abs() > 0.005 * d["Población total"] + 1)
        if mal.any():
            obs.append(f"{texto} no suma la población total en: {', '.join(T[mal])}. Revise esas filas.")
    compara(["Hombres", "Mujeres"], "Hombres + mujeres")
    compara(["Población 0-14", "Población 15-64", "Población 65+"], "Los grupos de edad")
    mal = d["Población urbana"] > d["Población total"]
    if mal.any():
        obs.append(f"La población urbana supera a la total en {', '.join(T[mal])}; no se usó.")
        d.loc[mal, "Población urbana"] = float("nan")
    mal = d["Pobreza extrema %"] > d["Pobreza %"]
    if mal.any():
        obs.append(f"La pobreza extrema supera a la pobreza total en: {', '.join(T[mal])}. Revise esas filas.")
    return d, obs


def _div(a, b):
    if isinstance(b, pd.Series):
        return a / b.where(b > 0)
    return a / b if b and b > 0 else float("nan")


def _demograficos(d, anios):
    """Sirve para la tabla (Series) y para el total del ámbito (dict de sumas)."""
    crec = (_div(d["Población total"], d["Población anterior"]) ** (1 / anios) - 1) * 100
    return {
        "Población total": d["Población total"],
        "Densidad (hab/km²)": _div(d["Población total"], d["Superficie km2"]),
        "Crecimiento anual %": crec,
        "Índice de masculinidad": _div(d["Hombres"], d["Mujeres"]) * 100,
        "Razón de dependencia": _div(d["Población 0-14"] + d["Población 65+"], d["Población 15-64"]) * 100,
        "Índice de envejecimiento": _div(d["Población 65+"], d["Población 0-14"]) * 100,
        "Población urbana %": _div(d["Población urbana"], d["Población total"]) * 100,
    }


def nivel(ind, v):
    if pd.isna(v):
        return "Sin dato"
    return NIVELES[ind][sum(v >= c - 1e-9 for c in CORTES[ind])]


def analizar(df, param=None):
    p = {**PARAM, **(param or {})}
    d, obs = depurar(df)
    r = d[["Territorio"]].copy()
    for c, s in _demograficos(d, p["anios"]).items():
        r[c] = s
    for c in SOCIO_IND:
        r[c] = d[c]
    extras = [c for c in d.columns if c not in COLUMNAS]
    for c in extras:
        r[c] = d[c]

    # IDT: media geométrica de salud, educación e ingreso
    salud = ((d["Esperanza de vida"] - p["ev_min"]) / (p["ev_max"] - p["ev_min"])).clip(0, 1)
    educ = (d["Años de escolaridad"] / p["esc_max"]).clip(0, 1)
    ing = d["Ingreso mensual S/"].where(d["Ingreso mensual S/"] > 0)
    ingreso = ((ing.map(math.log, na_action="ignore") - math.log(p["ing_min"])) /
               (math.log(p["ing_max"]) - math.log(p["ing_min"]))).astype(float).clip(0, 1)
    r["IDT"] = (salud * educ * ingreso) ** (1 / 3)
    # ICS: promedio simple de las coberturas con datos
    sv = [c for c in SERVICIOS if d[c].notna().any()]
    r["ICS"] = d[sv].mean(axis=1, skipna=False) / 100 if sv else float("nan")
    if sv and len(sv) < 4:
        obs.append("El ICS se calculó solo con: " + ", ".join(sv) + ".")
    # IVS: promedio ponderado
    comp = pd.DataFrame({c: d[c] / 100 for c in ("Pobreza %", "Analfabetismo %", "Anemia infantil %")})
    comp["Déficit de servicios"] = 1 - r["ICS"]
    usa = [c for c in comp if comp[c].notna().any() and p["pesos"].get(c, 0) > 0]
    suma = sum(p["pesos"][c] for c in usa)
    r["IVS"] = (sum(comp[c] * p["pesos"][c] for c in usa) / suma) if len(usa) >= 2 else float("nan")
    falta = [c for c in comp if c not in usa and p["pesos"].get(c, 0) > 0]
    if len(usa) >= 2 and falta:
        obs.append("El IVS se calculó sin: " + ", ".join(falta) + " (columna vacía); los pesos se repartieron entre el resto.")
    for i in INDICES:
        r[f"Nivel {i}"] = r[i].map(lambda v, i=i: nivel(i, v))
        faltan = r["Territorio"][r[i].isna()]
        if r[i].notna().any() and len(faltan):
            obs.append(f"Sin {i} por datos incompletos: {', '.join(faltan)}.")

    # Valor del ámbito: razones a partir de sumas; el resto, promedio ponderado por población
    ambito, ponderado = {}, {}
    def sumas(cols):
        s = d[cols].dropna()
        base = {c: float("nan") for c in COLUMNAS}
        if len(s):
            base.update(s.sum().to_dict())
        return base
    usos = {"Población total": ["Población total"], "Densidad (hab/km²)": ["Población total", "Superficie km2"],
            "Crecimiento anual %": ["Población total", "Población anterior"],
            "Índice de masculinidad": ["Hombres", "Mujeres"],
            "Razón de dependencia": ["Población 0-14", "Población 15-64", "Población 65+"],
            "Índice de envejecimiento": ["Población 0-14", "Población 65+"],
            "Población urbana %": ["Población urbana", "Población total"]}
    for c, cols in usos.items():
        ambito[c] = _demograficos(sumas(cols), p["anios"])[c]
    for c in SOCIO_IND + extras + INDICES:
        ok = r[c].notna()
        w = d["Población total"]
        ponderado[c] = bool(ok.any() and w[ok].notna().all() and w[ok].sum() > 0)
        if c in extras:
            ponderado[c] = False  # se desconoce si la variable admite ponderación
        ambito[c] = (float((r[c][ok] * w[ok]).sum() / w[ok].sum()) if ponderado[c]
                     else float(r[c][ok].mean()) if ok.any() else float("nan"))
    return {"datos": d, "res": r, "obs": obs, "ambito": ambito, "ponderado": ponderado,
            "extras": extras, "param": p, "servicios": sv, "comp_ivs": usa}


def fmt(v, c=""):
    if v is None or pd.isna(v):
        return "s/d"
    if c in INDICES:
        return f"{v:.3f}"
    if c in CONTEO:
        return f"{v:,.0f}"
    return f"{v:,.1f}" if abs(v) < 100000 else f"{v:,.0f}"


def con_unidad(v, c):
    if v is None or pd.isna(v):
        return "s/d"
    t = fmt(v, c)
    if c.endswith("%"):
        return t + " %"
    if c == "Ingreso mensual S/":
        return "S/ " + t
    return t + {"Población total": " habitantes", "Densidad (hab/km²)": " hab/km²", "Años de escolaridad": " años",
                "Esperanza de vida": " años"}.get(c, "")


def etiqueta(c):
    return NOMBRE_INDICE.get(c, {"Ingreso mensual S/": "Ingreso per cápita mensual", "Agua %": "Cobertura de agua",
           "Desagüe %": "Cobertura de desagüe", "Electricidad %": "Cobertura de electricidad",
           "Internet %": "Hogares con internet"}.get(c, c[:-2] if c.endswith(" %") else c))


LECTURA = {
    "Densidad (hab/km²)": lambda v: f"En promedio viven {fmt(v)} personas por cada km² del ámbito.",
    "Crecimiento anual %": lambda v: ("La población del ámbito crece" if v > 0.05 else "La población del ámbito disminuye" if v < -0.05
                                      else "La población del ámbito se mantiene casi estable") + " respecto del año de comparación.",
    "Índice de masculinidad": lambda v: f"Hay {v:.0f} hombres por cada 100 mujeres" + ("; predominan las mujeres." if v < 99.5 else "; predominan los hombres." if v > 100.5 else "; la composición es equilibrada."),
    "Razón de dependencia": lambda v: f"Por cada 100 personas de 15 a 64 años hay {v:.0f} en edades dependientes (menores de 15 o de 65 a más).",
    "Índice de envejecimiento": lambda v: f"Hay {v:.0f} personas de 65 años a más por cada 100 menores de 15" + (", es decir, una estructura todavía joven." if v < 100 else ", es decir, más adultos mayores que niños."),
    "Población urbana %": lambda v: "El ámbito es " + ("predominantemente urbano." if v > 50 else "predominantemente rural."),
    "IDT": lambda v: f"El ámbito se ubica en el nivel {nivel('IDT', v).lower()}. Un valor más cercano a 1 indica mejores condiciones de salud, educación e ingreso.",
    "ICS": lambda v: f"La cobertura conjunta es {nivel('ICS', v).lower()}. Un valor de 1 equivaldría a cobertura total de los servicios considerados.",
    "IVS": lambda v: f"La vulnerabilidad del ámbito es {nivel('IVS', v).lower()}. Un valor más cercano a 1 indica mayores carencias.",
}


def lista(x, tope=4):
    x = list(x)
    if len(x) > tope:
        return ", ".join(x[:tope]) + f" y otros {len(x) - tope}"
    return x[0] if len(x) == 1 else ", ".join(x[:-1]) + " y " + x[-1]


def interpretar(a, c):
    """Párrafo de interpretación de un indicador, calculado solo con los datos ingresados."""
    r = a["res"]
    v = r.set_index("Territorio")[c].dropna()
    if v.empty:
        return f"{etiqueta(c)}: no hay datos para interpretar."
    amb, n = a["ambito"][c], len(r)
    if len(v) == 1:
        s = f"{etiqueta(c)}: {v.index[0]} registra {con_unidad(v.iloc[0], c)}."
    elif c == "Población total":
        s = (f"{etiqueta(c)}: el ámbito suma {con_unidad(amb, c)}. {v.idxmax()} concentra el {v.max() / v.sum() * 100:.1f} % "
             f"({fmt(v.max(), c)}) y {v.idxmin()} es el menos poblado ({fmt(v.min(), c)}).") if v.sum() > 0 else f"{etiqueta(c)}: los valores son cero."
    else:
        tipo = ("el conjunto del ámbito registra" if c in DEMO_IND else
                "el promedio ponderado por población es" if a["ponderado"].get(c) else "el promedio simple es")
        s = f"{etiqueta(c)}: {tipo} {con_unidad(amb, c)}."
        if v.max() - v.min() < 1e-9:
            s += " Todos los territorios tienen el mismo valor."
        else:
            mx, mn = list(v[v == v.max()].index), list(v[v == v.min()].index)
            peor = " (el más desfavorable)"
            s += (f" El valor más alto{peor if c in ADVERSOS else ''} corresponde a {lista(mx)} ({con_unidad(v.max(), c)}) y el más bajo"
                  f"{peor if c in FAVORABLES else ''} a {lista(mn)} ({con_unidad(v.min(), c)}).")
    if c in LECTURA:
        s += " " + LECTURA[c](amb)
    if len(v) < n:
        s += f" Se dispone de dato en {len(v)} de {n} territorios."
    return s


def hallazgos(a):
    r, h = a["res"], []
    n = len(r)
    nt = "1 territorio" if n == 1 else f"{n} territorios"
    if r["Población total"].notna().any():
        h.append(f"El análisis comprende {nt}, con una población de {fmt(a['ambito']['Población total'], 'Población total')} habitantes.")
    else:
        h.append(f"El análisis comprende {nt}; no se ingresó población total.")
    if r["IVS"].notna().any():
        o = r.dropna(subset=["IVS"]).sort_values("IVS", ascending=False)
        if len(o) > 1:
            k = min(3, max(1, len(o) // 2))
            h.append("Por su mayor vulnerabilidad social, los primeros en la priorización son: " +
                     ", ".join(f"{t} ({v:.3f}, {nivel('IVS', v).lower()})" for t, v in zip(o["Territorio"][:k], o["IVS"])) + ".")
    if r["IDT"].notna().sum() > 1:
        v = r.set_index("Territorio")["IDT"].dropna()
        h.append(f"El desarrollo territorial va de {v.min():.3f} en {v.idxmin()} a {v.max():.3f} en {v.idxmax()}, una brecha de {v.max() - v.min():.3f} puntos.")
    sv = {c: a["ambito"][c] for c in a["servicios"]}
    if len(sv) > 1:
        m = min(sv, key=sv.get)
        h.append(f"El servicio con menor cobertura en el ámbito es {m[:-2].lower()} ({fmt(sv[m])} %).")
    v = a["ambito"]["Pobreza %"]
    if not pd.isna(v) and r["Pobreza %"].notna().sum() > 1:
        x = r.dropna(subset=["Pobreza %"])
        sup = x["Territorio"][x["Pobreza %"] > v]
        h.append(f"La pobreza promedio es {fmt(v)} %; {len(sup)} de {len(x)} territorios están por encima.")
    return h


def metodologia(a):
    p = a["param"]
    m = ["Densidad = población / km². Índice de masculinidad = hombres / mujeres x 100. Razón de dependencia = (0-14 + 65 a más) / (15-64) x 100. "
         "Índice de envejecimiento = (65 a más) / (0-14) x 100. "
         f"Crecimiento anual = tasa geométrica para {p['anios']} años.",
         f"IDT: media geométrica de salud (esperanza de vida, de {p['ev_min']:g} a {p['ev_max']:g} años), educación (años de escolaridad, de 0 a {p['esc_max']:g}) "
         f"e ingreso (logaritmo del ingreso mensual, de S/ {p['ing_min']:,.0f} a S/ {p['ing_max']:,.0f}). Sigue la lógica del IDH, pero no es el IDH oficial del PNUD ni es comparable con él. "
         "Niveles: bajo < 0.55; medio < 0.70; alto < 0.80; muy alto desde 0.80.",
         "ICS: promedio de las coberturas (" + (", ".join(c[:-2].lower() for c in a["servicios"]) or "sin datos") + ") dividido entre 100."]
    if len(a["comp_ivs"]) >= 2:
        s = sum(p["pesos"][c] for c in a["comp_ivs"])
        m.append("IVS: promedio ponderado de " + ", ".join(f"{c.replace(' %', '').lower()} ({p['pesos'][c] / s * 100:.0f} %)" for c in a["comp_ivs"]) +
                 ". Los pesos son un supuesto que el usuario puede cambiar.")
    m.append("ICS e IVS se clasifican en cinco tramos iguales de 0.20. Son convenciones de esta herramienta, no umbrales oficiales.")
    m.append("Las interpretaciones describen los datos ingresados y no demuestran relaciones de causa y efecto.")
    return m


# ---------------------------------------------------------------- plantilla y ejemplo
def _escribir(ws, df):
    az = PatternFill("solid", fgColor="0F4A96")
    for j, c in enumerate(df.columns, 1):
        x = ws.cell(1, j, c)
        x.font, x.fill = Font(bold=True, color="FFFFFF"), az
        x.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        if c in VARIABLES:
            x.comment = Comment(VARIABLES[c][1], "App")
        ws.column_dimensions[x.column_letter].width = 24 if c in TEXTO[1:] else 13
        for i, v in enumerate(df[c], 2):
            y = ws.cell(i, j, None if not isinstance(v, str) and pd.isna(v) else v)
            if isinstance(v, str):
                y.data_type, y.number_format = "s", "@"
            elif c in CONTEO:
                y.number_format = "#,##0"
    ws.row_dimensions[1].height = 34
    ws.freeze_panes = "C2"


def a_plantilla(df):
    wb = Workbook()
    ws = wb.active
    ws.title = "Datos"
    _escribir(ws, df)
    for i in range(2, 300):
        ws.cell(i, 1).number_format = "@"
    w = wb.create_sheet("Instrucciones")
    filas = [("Columna", "Qué escribir"), ("Territorio", "Obligatorio. Distrito, provincia, departamento, zona o comunidad"),
             ("Ubigeo", "Recomendado para el mapa. Código INEI (Tacna = 23), no RENIEC"),
             ("Provincia / Departamento", "Ayudan a ubicar el territorio cuando hay nombres repetidos")]
    filas += [(c, m[1]) for c, m in VARIABLES.items()]
    filas += [("Regla general", "Una fila por territorio. Porcentajes de 0 a 100 (25.3, no 0.253). Deje vacío lo que no tenga"),
              ("Otras columnas", "Puede agregar columnas numéricas propias: también tendrán mapa e interpretación")]
    for f in filas:
        w.append(f)
    w.column_dimensions["A"].width, w.column_dimensions["B"].width = 28, 85
    for x in w[1]:
        x.font = Font(bold=True)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def ejemplo():
    """Distritos reales (para que se vea el mapa) con cifras INVENTADAS."""
    f = [("230101", "Tacna", 80000, .49, .20, .69, .98, 1878, 82000, 12, 1, 1450, 4.5, 2.5, 11.8, 77, 24, 95, 94, 98, 70),
         ("230102", "Alto de la Alianza", 35000, .50, .23, .69, .99, 371, 36000, 20, 2, 980, 5.5, 4.5, 10.2, 75.5, 31, 92, 90, 96, 52),
         ("230103", "Calana", 3500, .51, .22, .69, .60, 108, 3100, 18, 2, 1050, 4, 5, 9.8, 76, 28, 80, 62, 92, 41),
         ("230104", "Ciudad Nueva", 34000, .50, .25, .69, 1, 173, 36500, 25, 3.5, 860, 6, 6.5, 9.4, 75, 36, 90, 88, 95, 45),
         ("230105", "Inclán", 4500, .56, .21, .73, .30, 1415, 3900, 27, 5, 820, 3, 7, 8.6, 74.5, 38, 55, 34, 78, 22),
         ("230106", "Pachía", 2200, .54, .19, .68, .35, 604, 2000, 24, 4, 870, 3.5, 6.8, 8.9, 75, 33, 63, 41, 84, 25),
         ("230107", "Palca", 1400, .57, .17, .66, 0, 1418, 1550, 42, 14, 520, 2.5, 13, 6.9, 72, 47, 38, 15, 61, 6),
         ("230108", "Pocollay", 21000, .49, .20, .70, .95, 266, 18500, 10, .8, 1520, 4, 2.2, 12.1, 77.4, 22, 93, 90, 97, 72),
         ("230109", "Sama", 2700, .55, .20, .70, .55, 1116, 2400, 29, 5.5, 790, 3, 7.5, 8.4, 74, 39, 58, 32, 80, 20),
         ("230110", "Coronel Gregorio Albarracín Lanchipa", 125000, .49, .26, .69, 1, 188, 110000, 18, 2, 1080, 5.5, 3, 10.9, 76.2, 32, 93, 92, 96, 60)]
    filas = []
    for u, t, P, h, j, ad, ur, km, ant, *s in f:
        H, J, A = round(P * h), round(P * j), round(P * ad)
        filas.append([u, t, "Tacna", "Tacna", None, None, P, H, P - H, J, A, P - J - A, round(P * ur), km, ant, *s])
    df = pd.DataFrame(filas, columns=COLUMNAS)
    for c in NUMERICAS:
        df[c] = pd.to_numeric(df[c]).astype("float64")
    return df


def es_ejemplo(df):
    """True si una parte apreciable de las cifras sigue siendo la del ejemplo ficticio."""
    e = ejemplo().set_index("Territorio")
    iguales = total = 0
    cols = [c for c in NUMERICAS if c not in ("Latitud", "Longitud")]
    for _, f in df.iterrows():
        for c in cols:
            if c in df and pd.notna(f[c]):
                total += 1
                iguales += f["Territorio"] in e.index and f[c] == e.at[f["Territorio"], c]
    return total > 0 and iguales / total > 0.2
