"""Mapas temáticos y gráficos (matplotlib, sin librerías geográficas)."""
import functools
import gzip
import io
import json
import math
from pathlib import Path

import numpy as np
import pandas as pd
from matplotlib.collections import PathCollection
from matplotlib.figure import Figure
from matplotlib.patches import Patch
from matplotlib.path import Path as MPath

import motor as m

AQUI = Path(__file__).parent
NIVEL = {"Distritos": ("distritos", 6), "Provincias": ("provincias", 4), "Departamentos": ("departamentos", 2)}
AZUL = ["#cce3fd", "#84b9f3", "#338ced", "#1757ac", "#0e3d7e"]
NARANJA = ["#fcdcc8", "#f8b48c", "#ee8345", "#c2541a", "#7f340c"]
TINTA, GRIS = "#191919", "#666666"


@functools.lru_cache(maxsize=3)
def limites(nivel):
    with gzip.open(AQUI / f"{NIVEL[nivel][0]}.json.gz", "rt", encoding="utf-8") as f:
        crudo = json.load(f)
    por_id = {}
    for g in crudo:
        if g["id"] in por_id:
            por_id[g["id"]]["g"] += g["g"]
            por_id[g["id"]]["n"] = g["n"]
        else:
            por_id[g["id"]] = g
    for g in por_id.values():
        g["k"], g["kp"], g["kd"] = m.norm(g["n"]), m.norm(g["p"]), m.norm(g["d"] or g["n"])
    return list(por_id.values())


def leer_geojson(contenido, propiedad=None):
    """Sin propiedad devuelve la lista de propiedades; con ella, los límites."""
    g = json.loads(contenido.decode("utf-8-sig"))
    fs = [f for f in g.get("features", []) if (f.get("geometry") or {}).get("type") in ("Polygon", "MultiPolygon")]
    if not fs:
        raise ValueError("El GeoJSON no contiene polígonos.")
    if propiedad is None:
        return sorted({k for f in fs for k in (f.get("properties") or {})})
    out = []
    for f in fs:
        n = str((f.get("properties") or {}).get(propiedad, "") or "")
        c = f["geometry"]["coordinates"]
        c = c if f["geometry"]["type"] == "MultiPolygon" else [c]
        x, y = c[0][0][0][:2]
        if abs(x) > 180 or abs(y) > 90:
            raise ValueError("El GeoJSON está en coordenadas proyectadas (UTM). Expórtelo en WGS84 (EPSG:4326).")
        out.append(dict(id=n, n=n, p="", d="", g=c, k=m.norm(n), kp="", kd=""))
    return out


def ubicar(datos, geo, largo=None):
    """Relaciona cada fila con un polígono. Devuelve ({fila: posición}, notas)."""
    ids = {g["id"]: i for i, g in enumerate(geo)} if largo else {}
    res, notas, dudosos = {}, [], []
    for f, r in datos.iterrows():
        k, kp, kd = m.norm(r["Territorio"]), m.norm(r["Provincia"]), m.norm(r["Departamento"])
        u = str(r["Ubigeo"]).strip()
        if largo and u.isdigit() and len(u) in (largo, largo - 1) and u.zfill(largo) in ids:
            i = ids[u.zfill(largo)]
            a, b = set(k.split()), set(geo[i]["k"].split())
            if a & b:
                res[f] = i
                continue
            notas.append(f"El ubigeo {u} corresponde a {geo[i]['n'].title()}, no a {r['Territorio']}; se buscó por nombre (¿código RENIEC?).")
        def filtra(c):
            if largo == 6 and kp:
                c = [i for i in c if geo[i]["kp"] == kp]
            if largo in (4, 6) and kd:
                c = [i for i in c if geo[i]["kd"] == kd]
            return c
        c = filtra([i for i, g in enumerate(geo) if g["k"] == k])
        if not c and k:
            t = set(k.split())
            c = filtra([i for i, g in enumerate(geo) if t <= set(g["k"].split())])
            if len(c) == 1:
                notas.append(f"«{r['Territorio']}» se ubicó como {geo[c[0]]['n'].title()}.")
        if len(c) == 1:
            res[f] = c[0]
        elif c:
            dudosos.append((f, r["Territorio"], c))
    deps = {geo[i]["kd"] for i in res.values()}
    for f, t, c in dudosos:
        c2 = [i for i in c if geo[i]["kd"] in deps]
        if len(c2) == 1:
            res[f] = c2[0]
        else:
            notas.append(f"Hay {len(c)} territorios llamados «{t}»; complete el ubigeo o la provincia y el departamento.")
    vistos = {}
    for f, i in list(res.items()):
        if i in vistos:
            notas.append(f"«{datos.at[f, 'Territorio']}» y «{datos.at[vistos[i], 'Territorio']}» apuntan al mismo polígono; se dibujó el primero.")
            del res[f]
        else:
            vistos[i] = f
    return res, notas


def sin_mapa(datos, ubic):
    """Territorios que no tienen polígono ni coordenadas."""
    return [r["Territorio"] for f, r in datos.iterrows()
            if f not in ubic and (pd.isna(r["Latitud"]) or pd.isna(r["Longitud"]))]


def _ruta(g):
    v, c = [], []
    for pol in g["g"]:
        for an in pol:
            if len(an) < 3:
                continue
            v += [p[:2] for p in an]
            c += [MPath.MOVETO] + [MPath.LINETO] * (len(an) - 2) + [MPath.CLOSEPOLY]
    return MPath(v, c)


def _anillos(g):
    return [np.asarray([p[:2] for p in an], float) for pol in g["g"] for an in pol if len(an) > 3]


def _dentro(pts, anillos):
    """Regla par-impar, que respeta los huecos."""
    k = np.zeros(len(pts), int)
    for an in anillos:
        k += MPath(an).contains_points(pts)
    return k % 2 == 1


def _centro(g, vertices):
    """Punto interior más alejado de cualquier límite, para que el número no caiga sobre otro territorio."""
    anillos = _anillos(g)
    if not anillos:
        return tuple(g["g"][0][0][0][:2])
    an = max((np.asarray([p[:2] for p in pol[0]], float) for pol in g["g"]), key=lambda z: np.prod(np.ptp(z, axis=0)))
    (x0, y0), (x1, y1) = an.min(0), an.max(0)
    X, Y = np.meshgrid(np.linspace(x0, x1, 32)[1:-1], np.linspace(y0, y1, 32)[1:-1])
    pts = np.c_[X.ravel(), Y.ravel()]
    pts = pts[_dentro(pts, anillos)]
    if not len(pts):
        return tuple(an.mean(0))
    v = np.vstack([vertices, *anillos])
    v = v[(v[:, 0] >= x0) & (v[:, 0] <= x1) & (v[:, 1] >= y0) & (v[:, 1] <= y1)]
    dist = np.min(((pts[:, None, :] - v[None, :, :]) ** 2).sum(-1), axis=1)
    return tuple(pts[int(dist.argmax())])


def clases(v, c):
    """Devuelve (posición de clase por valor, etiquetas)."""
    if c in m.CORTES:
        cortes, niv = m.CORTES[c], m.NIVELES[c]
        b = [0] + cortes + [1]
        return (v.map(lambda x: sum(x >= k - 1e-9 for k in cortes)),
                [f"{n} ({b[i]:.2f}-{b[i + 1]:.2f})" for i, n in enumerate(niv)])
    unicos = sorted(v.unique())
    if len(unicos) <= 5:
        return v.map(unicos.index), [m.con_unidad(x, c) for x in unicos]
    q = pd.qcut(v, 5 if len(unicos) >= 10 else 4 if len(unicos) >= 8 else 3, labels=False, duplicates="drop")
    et = []
    for i in range(int(q.max()) + 1):
        a, b = m.fmt(v[q == i].min(), c), m.fmt(v[q == i].max(), c)
        et.append(a if a == b else f"{a} a {b}")
    return q, et


def _tonos(c, n):
    r = NARANJA if c in m.ADVERSOS else AZUL
    return {1: [r[2]], 2: [r[1], r[3]], 3: [r[0], r[2], r[4]], 4: [r[0], r[1], r[3], r[4]]}.get(n, r)


def _png(fig, dpi=170):
    b = io.BytesIO()
    fig.savefig(b, format="png", dpi=dpi, facecolor="white", bbox_inches="tight", pad_inches=0.12)
    return b.getvalue()


def _corto(t, n=18):
    lin, act = [], ""
    for p in str(t).split():
        if act and len(act) + len(p) + 1 > n:
            lin.append(act)
            act = p
        else:
            act = (act + " " + p).strip()
    return "\n".join(lin + [act])


def mapa(a, c, geo, ubic, fuente="", aviso=""):
    """PNG del mapa temático del indicador c, o None si nada puede ubicarse."""
    d, v = a["datos"], a["res"][c]
    puntos = {f: (d.at[f, "Longitud"], d.at[f, "Latitud"]) for f in d.index
              if f not in ubic and pd.notna(d.at[f, "Latitud"]) and pd.notna(d.at[f, "Longitud"])}
    if not ubic and not puntos or v.notna().sum() == 0:
        return None
    q, et = clases(v.dropna(), c)
    tono = _tonos(c, len(et))
    rutas = {f: _ruta(geo[i]) for f, i in ubic.items()}
    xs, ys = [p[0] for p in puntos.values()], [p[1] for p in puntos.values()]
    for p in rutas.values():
        e = p.get_extents()
        xs += [e.x0, e.x1]
        ys += [e.y0, e.y1]
    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
    esc = 1 / max(0.2, math.cos(math.radians((y0 + y1) / 2)))
    lado = max(x1 - x0, (y1 - y0) * esc, 0.02)
    mar = lado * 0.07
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    ax_w, ax_h = max(x1 - x0, lado * .55) + 2 * mar, max(y1 - y0, lado * .55 / esc) + 2 * mar / esc
    lim = (cx - ax_w / 2, cx + ax_w / 2, cy - ax_h / 2, cy + ax_h / 2)
    fig = Figure(figsize=(7.4, min(8.6, max(4.2, 5.4 * ax_h * esc / ax_w))))
    ax = fig.add_axes([0, 0, .74, .9])
    usados = set(ubic.values())
    fondo = []
    for i, g in enumerate(geo):
        if i not in usados:
            p = _ruta(g)
            if len(p.vertices):
                e = p.get_extents()
                if e.x1 > lim[0] and e.x0 < lim[1] and e.y1 > lim[2] and e.y0 < lim[3]:
                    fondo.append(p)
    if fondo:
        ax.add_collection(PathCollection(fondo, facecolor="#f3f3f1", edgecolor="#d5d5d2", linewidth=.5))
    falta = False
    for f, p in sorted(rutas.items(), key=lambda z: -z[1].get_extents().width * z[1].get_extents().height):
        ok = pd.notna(v[f])
        falta |= not ok
        ax.add_collection(PathCollection([p], facecolor=tono[int(q[f])] if ok else "white", edgecolor="white" if ok else "#999999",
                                         linewidth=.9, hatch=None if ok else "////"))
    for f, (x, y) in puntos.items():
        ok = pd.notna(v[f])
        falta |= not ok
        ax.scatter([x], [y], s=130, color=tono[int(q[f])] if ok else "white", edgecolor=TINTA, linewidth=.8, zorder=4)
    n = len(ubic) + len(puntos)
    if n <= 40:
        # Números sobre el mapa y nombres en la leyenda: evita textos encimados
        orden = sorted(list(ubic) + list(puntos), key=lambda f: (pd.isna(v[f]), -v[f] if pd.notna(v[f]) else 0))
        vert = np.vstack([np.empty((0, 2)), *(z for i in ubic.values() for z in _anillos(geo[i]))])
        for k, f in enumerate(orden, 1):
            x, y = puntos.get(f) or _centro(geo[ubic[f]], vert)
            ax.text(x, y, str(k), ha="center", va="center", fontsize=8 if n <= 20 else 6.5, color=TINTA, weight="bold", zorder=6,
                    bbox=dict(boxstyle="circle,pad=0.22", fc="white", ec="#888888", lw=.5, alpha=.94))
    ax.set_xlim(lim[0], lim[1])
    ax.set_ylim(lim[2], lim[3])
    ax.set_aspect(esc)
    ax.set_xticks([])
    ax.set_yticks([])
    for s in ax.spines.values():
        s.set_color("#cccccc")
    ax.set_anchor("NW")
    fig.text(0, .955, m.etiqueta(c), fontsize=13, weight="bold", color=TINTA)
    fig.text(0, .918, {"%": "Porcentaje"}.get(c[-1], "") or {"Ingreso mensual S/": "Soles por persona al mes"}.get(c, "Clasificación por niveles" if c in m.INDICES else "Grupos con similar número de territorios" if len(et) < v.nunique() else " "),
             fontsize=9, color=GRIS)
    h = [Patch(facecolor=tono[i], label=e) for i, e in enumerate(et)]
    if falta:
        h.append(Patch(facecolor="white", edgecolor="#999999", hatch="////", label="Sin dato"))
    leg = fig.legend(handles=h, loc="upper left", bbox_to_anchor=(.75, .9), frameon=False, fontsize=8.5, labelcolor=TINTA,
                     title="Leyenda", title_fontsize=9, alignment="left")
    leg.get_title().set_weight("bold")
    if n <= 40:
        paso = 13.0 / (fig.get_figheight() * 72)
        y = .9 - (len(h) + 1.9) * 1.25 * paso - .02
        for k, f in enumerate(orden, 1):
            lin = _corto(d.at[f, "Territorio"], 25).split("\n")
            fig.text(.765, y, f"{k}. " + "\n    ".join(lin) + f" ({m.fmt(v[f], c)})", fontsize=7.6, color=TINTA, va="top")
            y -= paso * (len(lin) * .85 + .15)
    pie = ("Fuente de los datos: " + fuente if fuente else "Fuente: datos ingresados por el usuario")
    fig.text(0, -.02, pie + ". Límites referenciales.", fontsize=7.5, color=GRIS, va="top")
    if aviso:
        fig.text(0, -.055, aviso, fontsize=9, color="#b3261e", weight="bold", va="top")
    return _png(fig)


def _ejes(fig, n):
    ax = fig.add_subplot()
    for s in ("top", "right", "bottom"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color("#cccccc")
    ax.tick_params(length=0, labelsize=9, labelcolor=TINTA)
    ax.set_xticks([])
    return ax


def barras(a, c, aviso=""):
    v = a["res"].set_index("Territorio")[c].dropna()
    if v.empty:
        return None
    total = len(v)
    v = v.sort_values(ascending=False).head(20)[::-1]
    fig = Figure(figsize=(7.4, .9 + .34 * len(v)))
    ax = _ejes(fig, len(v))
    ax.barh(range(len(v)), v.values, height=.62, color=(NARANJA if c in m.ADVERSOS else AZUL)[2])
    ax.set_yticks(range(len(v)), [_corto(t, 30) for t in v.index])
    rango = max(abs(v.max()), abs(v.min()), 1e-9)
    for i, x in enumerate(v.values):
        ax.text(x + rango * .012 * (1 if x >= 0 else -1), i, m.fmt(x, c), va="center", ha="left" if x >= 0 else "right", fontsize=8.5, color=TINTA)
    ax.set_xlim(min(0, v.min() - rango * .15), max(0, v.max()) + rango * .15)
    t = m.etiqueta(c) + (" (%)" if c.endswith("%") else " (S/)" if c == "Ingreso mensual S/" else "")
    ax.set_title(t + (f" - 20 valores más altos de {total}" if total > 20 else "") + ("\n" + aviso if aviso else ""),
                 loc="left", fontsize=11, weight="bold", color=TINTA)
    return _png(fig)


def edades(a, aviso=""):
    cols = ["Población 0-14", "Población 15-64", "Población 65+"]
    d = a["datos"].dropna(subset=cols)
    d = d[d[cols].sum(axis=1) > 0]
    if d.empty:
        return None
    d = d.iloc[:20][::-1]
    pc = d[cols].div(d[cols].sum(axis=1), axis=0) * 100
    fig = Figure(figsize=(7.4, 1.4 + .34 * len(d)))
    ax = _ejes(fig, len(d))
    izq = [0.0] * len(d)
    for c, col, et in zip(cols, ["#257de0", "#f47230", "#00b894"], ["0-14 años", "15-64 años", "65 años a más"]):
        ax.barh(range(len(d)), pc[c], left=izq, height=.66, color=col, edgecolor="white", linewidth=1.5, label=et)
        for i, x in enumerate(pc[c]):
            if x >= 5:
                ax.text(izq[i] + x / 2, i, f"{x:.0f} %", ha="center", va="center", fontsize=8, color=TINTA)
        izq = [p + x for p, x in zip(izq, pc[c])]
    ax.set_yticks(range(len(d)), [_corto(t, 30) for t in d["Territorio"]])
    ax.set_xlim(0, 100)
    ax.set_title("Estructura de la población por edad (%)" + ("\n" + aviso if aviso else ""), loc="left", fontsize=11, weight="bold", color=TINTA)
    ax.legend(loc="upper center", bbox_to_anchor=(.5, 0), ncol=3, frameon=False, fontsize=9)
    return _png(fig)
