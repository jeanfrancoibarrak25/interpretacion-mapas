"""Informe simple en Word, PDF y Excel a partir de una misma lista de bloques."""
import io
from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape

import matplotlib
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XImg
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image as PImg
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image, KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

import mapas
import motor as m

AVISO = "EJEMPLO CON CIFRAS FICTICIAS - NO CITAR"


def _tabla(a, cols):
    """Tabla en texto, con fila del ámbito; omite columnas totalmente vacías."""
    r = a["res"]
    cols = [c for c in cols if r[c].notna().any()]
    if not cols:
        return None
    t = pd.DataFrame({"Territorio": r["Territorio"]})
    for c in cols:
        t[c] = [m.fmt(v, c) for v in r[c]]
    if len(r) > 1:
        t.loc[len(t)] = ["Ámbito"] + [m.fmt(a["ambito"][c], c) for c in cols]
    return t


def bloques(a, meta, sel_mapas, geo, ubic, notas_mapa=()):
    r = a["res"]
    av = AVISO if meta.get("ejemplo") else ""
    hay = lambda cs: [c for c in cs if r[c].notna().any()]
    B, n = [], {"t": 0, "f": 0}
    img = lambda png, cap: (n.update(f=n["f"] + 1), B.append(("img", png, f"Figura {n['f']}. {cap}"))) if png else None

    def tab(df, cap):
        if df is not None:
            n["t"] += 1
            B.append(("tabla", df, f"Tabla {n['t']}. {cap}"))

    def seccion(titulo, cs, tablas, graf=None):
        cs = hay(cs)
        if not cs:
            return
        B.append(("h", titulo))
        for cols, cap in tablas:
            tab(_tabla(a, cols), cap)
        for c in cs:
            B.append(("vi", m.interpretar(a, c)))
        if graf:
            img(*graf)
        for c in cs:
            if c in sel_mapas:
                img(mapas.mapa(a, c, geo, ubic, meta.get("fuente", ""), av), f"Mapa: {m.etiqueta(c)}")

    B.append(("h", "Resumen"))
    B += [("vi", x) for x in m.hallazgos(a)]
    seccion("Perfil demográfico", m.DEMO_IND, [(["Población total", "Densidad (hab/km²)", "Crecimiento anual %", "Población urbana %"], "Tamaño, densidad y crecimiento de la población"),
             (["Índice de masculinidad", "Razón de dependencia", "Índice de envejecimiento"], "Composición de la población")],
            (mapas.edades(a, av), "Estructura de la población por grupos de edad"))
    seccion("Perfil socioeconómico", m.SOCIO_IND,
            [(["Pobreza %", "Pobreza extrema %", "Ingreso mensual S/", "Desempleo %"], "Pobreza, ingreso y empleo"),
             (["Analfabetismo %", "Años de escolaridad", "Esperanza de vida", "Anemia infantil %"], "Educación y salud"),
             (m.SERVICIOS, "Servicios básicos")])
    if hay(m.INDICES):
        ti = _tabla(a, m.INDICES)
        for i in hay(m.INDICES):
            niv = list(r[f"Nivel {i}"]) + ([m.nivel(i, a["ambito"][i])] if len(r) > 1 else [])
            ti.insert(ti.columns.get_loc(i) + 1, f"Nivel {i}", niv)
        B.append(("h", "Índices"))
        tab(ti, "Índices calculados y nivel")
        for c in hay(m.INDICES):
            B.append(("vi", m.interpretar(a, c)))
        if r["IVS"].notna().sum() > 1:
            img(mapas.barras(a, "IVS", av), "Orden de priorización según vulnerabilidad social")
        for c in hay(m.INDICES):
            if c in sel_mapas:
                img(mapas.mapa(a, c, geo, ubic, meta.get("fuente", ""), av), f"Mapa: {m.etiqueta(c)}")
    ex = a["extras"]
    seccion("Otros indicadores", ex, [(ex[i:i + 6], "Otros indicadores") for i in range(0, len(ex), 6)])
    B.append(("h", "Método y calidad de los datos"))
    B += [("vi", x) for x in m.metodologia(a)]
    B += [("vi", "Observación: " + x) for x in a["obs"]]
    falta = mapas.sin_mapa(a["datos"], ubic)
    if falta and sel_mapas:
        B.append(("vi", "Observación: no figuran en los mapas, por no tener límite ni coordenadas: " + ", ".join(falta) + "."))
    B += [("vi", "Observación: " + x) for x in notas_mapa]
    return B


def _datos_portada(meta):
    f = [("Ámbito", meta.get("ambito")), ("Año de los datos", meta.get("anio")), ("Elaborado por", meta.get("autor")),
         ("Institución", meta.get("institucion")), ("Fuente de los datos", meta.get("fuente")),
         ("Fecha del informe", (meta.get("fecha") or date.today()).strftime("%d/%m/%Y"))]
    return [(k, m.limpiar(v)) for k, v in f if v]


def _medida(png, ancho, alto):
    w, h = PImg.open(io.BytesIO(png)).size
    e = min(ancho / w, alto / h)
    return w * e, h * e


# ---------------------------------------------------------------- Word
def _sombra(celda, color):
    s = OxmlElement("w:shd")
    for k, v in (("val", "clear"), ("color", "auto"), ("fill", color)):
        s.set(qn(f"w:{k}"), v)
    celda._tc.get_or_add_tcPr().append(s)


def word(B, meta):
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(2.2)
    for nom, tam in (("Normal", 11), ("Title", 22), ("Heading 1", 15)):
        st = d.styles[nom]
        st.font.name, st.font.size = "Calibri", Pt(tam)
        rf = st.element.get_or_add_rPr().get_or_add_rFonts()
        for k in list(rf.attrib):
            if "Theme" in k:
                del rf.attrib[k]
        for k in ("ascii", "hAnsi", "eastAsia", "cs"):
            rf.set(qn(f"w:{k}"), "Calibri")
        if nom != "Normal":
            st.font.color.rgb = RGBColor(0x0F, 0x4A, 0x96)
    d.core_properties.title, d.core_properties.author = m.limpiar(meta["titulo"]), m.limpiar(meta.get("autor") or "")
    d.add_paragraph(m.limpiar(meta["titulo"]), style="Title")
    if meta.get("ejemplo"):
        p = d.add_paragraph().add_run(AVISO)
        p.bold, p.font.color.rgb = True, RGBColor(0xB3, 0x26, 0x1E)
    for k, v in _datos_portada(meta):
        p = d.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.add_run(k + ": ").bold = True
        p.add_run(v)
    for b in B:
        if b[0] == "h":
            d.add_heading(b[1], 1)
        elif b[0] == "vi":
            p = d.add_paragraph(m.limpiar(b[1]), style="List Bullet")
            p.paragraph_format.space_after = Pt(4)
        elif b[0] == "tabla":
            p = d.add_paragraph()
            p.add_run(b[2]).bold = True
            p.paragraph_format.keep_with_next, p.paragraph_format.space_after = True, Pt(3)
            df = b[1]
            t = d.add_table(1, len(df.columns), style="Table Grid")
            t.autofit = False
            an = [4.2] + [(16.6 - 4.2) / (len(df.columns) - 1)] * (len(df.columns) - 1)
            trp = t.rows[0]._tr.get_or_add_trPr()
            trp.append(OxmlElement("w:tblHeader"))
            for _ in range(len(df)):
                t.add_row()
            for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), an):
                g.set(qn("w:w"), str(int(w * 567)))
            for i, fila in enumerate([list(df.columns)] + df.values.tolist()):
                celdas = t.rows[i].cells
                if i:
                    t.rows[i]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                for j, v in enumerate(fila):
                    celdas[j].width = Cm(an[j])
                    q = celdas[j].paragraphs[0]
                    q.paragraph_format.space_after = Pt(0)
                    x = q.add_run(m.limpiar(v))
                    x.font.size = Pt(9)
                    if j:
                        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if i == 0:
                        x.bold, x.font.color.rgb = True, RGBColor(255, 255, 255)
                        _sombra(celdas[j], "0F4A96")
                    elif fila[0] == "Ámbito" and i == len(df):
                        x.bold = True
                        _sombra(celdas[j], "E8F0FB")
            d.add_paragraph().paragraph_format.space_after = Pt(4)
        else:
            w, h = _medida(b[1], 16, 17.5)
            p = d.add_paragraph()
            p.alignment, p.paragraph_format.keep_with_next = WD_ALIGN_PARAGRAPH.CENTER, True
            p.add_run().add_picture(io.BytesIO(b[1]), width=Cm(w))
            d.paragraphs[-1]._p.xpath(".//wp:docPr")[0].set("descr", b[2])
            p = d.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            x = p.add_run(b[2])
            x.italic, x.font.size = True, Pt(9.5)
    o = io.BytesIO()
    d.save(o)
    return o.getvalue()


# ---------------------------------------------------------------- PDF
def pdf(B, meta):
    f = Path(matplotlib.get_data_path()) / "fonts" / "ttf"
    if "DV" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("DV", str(f / "DejaVuSans.ttf")))
        pdfmetrics.registerFont(TTFont("DVB", str(f / "DejaVuSans-Bold.ttf")))
    az = colors.HexColor("#0F4A96")
    N = ParagraphStyle("n", fontName="DV", fontSize=9.5, leading=13.5, spaceAfter=4)
    H = ParagraphStyle("h", fontName="DVB", fontSize=13, leading=17, textColor=az, spaceBefore=12, spaceAfter=6, keepWithNext=1)
    T = ParagraphStyle("t", fontName="DVB", fontSize=18, leading=23, textColor=az, spaceAfter=8)
    V = ParagraphStyle("v", parent=N, leftIndent=12, bulletIndent=2)
    C = ParagraphStyle("c", parent=N, fontSize=8.5, alignment=1, spaceAfter=10)
    K = ParagraphStyle("k", parent=N, fontName="DVB", fontSize=9, spaceBefore=6, spaceAfter=3, keepWithNext=1)
    ct = lambda neg, al, col=colors.black: ParagraphStyle("x", fontName="DVB" if neg else "DV", fontSize=7.4, leading=9, alignment=al, textColor=col)
    e = lambda t: escape(m.limpiar(t))
    S = [Paragraph(e(meta["titulo"]), T)]
    if meta.get("ejemplo"):
        S.append(Paragraph(AVISO, ParagraphStyle("a", parent=N, fontName="DVB", textColor=colors.HexColor("#B3261E"))))
    S += [Paragraph(f'<font name="DVB">{e(k)}:</font> {e(v)}', N) for k, v in _datos_portada(meta)]
    for b in B:
        if b[0] == "h":
            S.append(Paragraph(e(b[1]), H))
        elif b[0] == "vi":
            S.append(Paragraph(e(b[1]), V, bulletText="•"))
        elif b[0] == "tabla":
            df = b[1]
            k = len(df.columns) - 1
            filas = [[Paragraph(e(c), ct(1, 1 if j else 0, colors.white)) for j, c in enumerate(df.columns)]]
            for i, fila in enumerate(df.values.tolist()):
                amb = fila[0] == "Ámbito" and i == len(df) - 1
                filas.append([Paragraph(e(v), ct(amb, 1 if j else 0)) for j, v in enumerate(fila)])
            t = Table(filas, colWidths=[4.2 * cm] + [12.4 / k * cm] * k, repeatRows=1)
            t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), az), ("GRID", (0, 0), (-1, -1), .4, colors.HexColor("#BBBBBB")),
                                   ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3)]))
            S += [Paragraph(e(b[2]), K), t, Spacer(1, 8)]
        else:
            w, h = _medida(b[1], 16 * cm, 17.5 * cm)
            S.append(KeepTogether([Image(io.BytesIO(b[1]), w, h), Spacer(1, 3), Paragraph(e(b[2]), C)]))

    def pie(cv, doc):
        cv.setFont("DV", 8)
        cv.setFillColor(colors.HexColor("#666666"))
        cv.drawRightString(A4[0] - 2.2 * cm, 1.2 * cm, f"Página {doc.page}")
        if meta.get("ejemplo"):
            cv.drawString(2.2 * cm, 1.2 * cm, AVISO)
    o = io.BytesIO()
    SimpleDocTemplate(o, pagesize=A4, leftMargin=2.2 * cm, rightMargin=2.2 * cm, topMargin=2 * cm, bottomMargin=2 * cm,
                      title=m.limpiar(meta["titulo"]), author=m.limpiar(meta.get("autor") or "")).build(S, onFirstPage=pie, onLaterPages=pie)
    return o.getvalue()


# ---------------------------------------------------------------- Excel
def excel(a, B, meta):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 26, 110
    fila = 1

    def pon(hoja, i, j, v, **k):
        if not isinstance(v, str) and pd.isna(v):
            v = None
        x = hoja.cell(i, j, m.limpiar(v) if isinstance(v, str) else v)
        if isinstance(v, str):
            x.data_type = "s"
        for p, q in k.items():
            setattr(x, p, q)
        return x
    pon(ws, 1, 1, meta["titulo"], font=Font(bold=True, size=15, color="0F4A96"))
    if meta.get("ejemplo"):
        fila += 1
        pon(ws, fila, 1, AVISO, font=Font(bold=True, color="B3261E"))
    for k, v in _datos_portada(meta):
        fila += 1
        pon(ws, fila, 1, k, font=Font(bold=True))
        pon(ws, fila, 2, v)
    for b in B:
        if b[0] == "h":
            fila += 2
            pon(ws, fila, 1, b[1], font=Font(bold=True, size=12, color="0F4A96"))
        elif b[0] == "vi":
            fila += 1
            pon(ws, fila, 2, b[1], alignment=Alignment(wrap_text=True, vertical="top"))
            ws.row_dimensions[fila].height = 15 * (len(b[1]) // 105 + 1)

    def hoja(nombre, df, ambito=None):
        w = wb.create_sheet(nombre)
        for j, c in enumerate(df.columns, 1):
            x = pon(w, 1, j, str(c), font=Font(bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor="0F4A96"),
                    alignment=Alignment(wrap_text=True, vertical="center", horizontal="center"))
            w.column_dimensions[x.column_letter].width = 34 if c == "Territorio" else 14
            nf = "0.000" if c in m.INDICES else "#,##0" if c in m.CONTEO else "General" if c in ("Latitud", "Longitud") else "#,##0.0"
            vals = list(df[c]) + ([ambito.get(c, float("nan"))] if ambito else [])
            for i, v in enumerate(vals, 2):
                y = pon(w, i, j, v if isinstance(v, str) else float(v))
                if not isinstance(v, str):
                    y.number_format = nf
                if ambito and i == len(df) + 2:
                    y.font, y.fill = Font(bold=True), PatternFill("solid", fgColor="E8F0FB")
        w.row_dimensions[1].height = 34
        w.freeze_panes = w.cell(2, list(df.columns).index("Territorio") + 2)
    r = a["res"]
    amb = {**a["ambito"], "Territorio": "Ámbito"}
    amb.update({f"Nivel {i}": m.nivel(i, a["ambito"][i]) for i in m.INDICES})
    amb = amb if len(r) > 1 else None
    cols_i = [x for i in m.INDICES for x in (i, f"Nivel {i}")]
    hoja("Indicadores", r[["Territorio"] + [c for c in r if c != "Territorio" and c not in cols_i and r[c].notna().any()]], amb)
    hoja("Índices", r[["Territorio"] + cols_i].sort_values("IVS", ascending=False), amb)
    hoja("Datos", a["datos"])
    imgs = [b for b in B if b[0] == "img"]
    if imgs:
        w, y = wb.create_sheet("Mapas y gráficos"), 1
        for _, png, cap in imgs:
            pon(w, y, 1, cap, font=Font(bold=True))
            x = XImg(io.BytesIO(png))
            x.width, x.height = _medida(png, 680, 700)
            w.add_image(x, f"A{y + 1}")
            y += int(x.height / 20) + 4
    o = io.BytesIO()
    wb.save(o)
    return o.getvalue()
