#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
daily_update.py — Capital Energy: informe diario de inteligencia en formato RPI (Word).
RPI · Strategic Intelligence · Confidencial.

Genera AAAA-MM-DD_Capital_Energy_Weekly_Intelligence_Update.docx a partir de un JSON con el contenido
del día (lo redacta la tarea programada de Claude tras revisar todas las fuentes).

Uso:  python3 daily_update.py contenido.json salida_dir [--logo rpi_logo.png]

Estructura del JSON (todas las claves de texto en inglés, el informe principal es en inglés):
  date "AAAA-MM-DD", number int, test bool, cutoff "texto", headline "texto",
  status [[etiqueta, valor], ...]                       cuadro de situación
  summary [párrafo, ...]                                resumen ejecutivo del día
  sources_checked [[fuente, alcance, resultado], ...]   control fuente por fuente
  findings [{code, title, date, facts[...], reading, refs}]   novedades del día (vacío = sin novedades)
  log [[fecha, código, hecho, fuente, tratamiento], ...] registro acumulado desde la última versión
  report_effect [[sección, efecto], ...]                efecto en el informe principal
  watch [texto, ...]                                    señales a vigilar / próximos hitos
  references [[código, referencia], ...]                fuentes con URL
  main_report "nombre del .docx vigente"
"""
import json, os, sys, argparse
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BLUE = RGBColor(0x0B, 0x3C, 0x8C)
GREY = RGBColor(0x55, 0x55, 0x55)


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def field(paragraph, instr, size):
    run = paragraph.add_run(); run.font.size = Pt(size)
    for tag, text in (("begin", None), (None, instr), ("separate", None), (None, "1"), ("end", None)):
        if tag:
            el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), tag); run._r.append(el)
        elif text == "1":
            t = OxmlElement("w:t"); t.text = "1"; run._r.append(t)
        else:
            el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = text; run._r.append(el)


def build(spec, out_dir, logo):
    date = spec["date"]
    stem = "%s_Capital_Energy_Weekly_Intelligence_Update" % date
    fname = stem + ".docx"
    doc = Document()
    for s in doc.sections:
        s.top_margin, s.bottom_margin = Cm(2.8), Cm(2.2)
        s.left_margin = s.right_margin = Cm(2.0)
        s.header_distance, s.footer_distance = Cm(1.0), Cm(0.9)
    st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")

    sec = doc.sections[0]
    hp = sec.header.paragraphs[0]
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(17.0), alignment=2)
    if logo and os.path.exists(logo):
        hp.add_run().add_picture(logo, width=Cm(3.0))
    r = hp.add_run("\tCapital Energy — Weekly Intelligence Update · STRICTLY CONFIDENTIAL")
    r.font.size = Pt(8); r.font.color.rgb = GREY

    fp = sec.footer.paragraphs[0]
    fp.paragraph_format.tab_stops.add_tab_stop(Cm(17.0), alignment=2)
    r = fp.add_run(fname + "\tPage "); r.font.size = Pt(7.5)
    field(fp, "PAGE", 7.5)
    fp.add_run(" of ").font.size = Pt(7.5)
    field(fp, "NUMPAGES", 7.5)
    fp2 = sec.footer.add_paragraph()
    r = fp2.add_run("Confidential. Prepared for Renewable Power International (RPI) internal use and for the parties to the "
                    "Forestalia / Capital Energy workstream only. Contains non-public information. Not legal or investment advice.")
    r.font.size = Pt(6.5); r.font.color.rgb = GREY

    def heading(text, size=12, space=8):
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(space); p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text); run.bold = True; run.font.size = Pt(size); run.font.color.rgb = BLUE
        return p

    def para(text, size=10, italic=False, after=4):
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(after)
        run = p.add_run(text); run.font.size = Pt(size); run.italic = italic
        return p

    def bullet(text):
        p = doc.add_paragraph(style="List Bullet"); p.paragraph_format.space_after = Pt(2)
        p.add_run(text).font.size = Pt(9.5)

    def table(headers, rows, widths=None, size=8.5):
        t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]; c.text = ""; shade(c, "0B3C8C")
            run = c.paragraphs[0].add_run(h); run.bold = True; run.font.size = Pt(size); run.font.color.rgb = RGBColor(255, 255, 255)
        for k, row in enumerate(rows):
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""; cells[i].paragraphs[0].add_run(str(v)).font.size = Pt(size)
                if k % 2 == 1:
                    shade(cells[i], "EEF2F8")
        if widths:
            t.autofit = False
            for row in t.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = Cm(w)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    # portada / cabecera del documento
    p = doc.add_paragraph(); run = p.add_run("CAPITAL ENERGY"); run.bold = True; run.font.size = Pt(20); run.font.color.rgb = BLUE
    p = doc.add_paragraph(); run = p.add_run("Weekly Intelligence Update No. %d — %s" % (spec["number"], spec["date_long"]))
    run.bold = True; run.font.size = Pt(13)
    if spec.get("test"):
        p = doc.add_paragraph(); run = p.add_run("TEST EDITION — first run of the automated weekly process")
        run.bold = True; run.font.size = Pt(9.5); run.font.color.rgb = RGBColor(0xB0, 0x30, 0x30)
    table(["Item", "Detail"], [
        ["Subject", "Capital Energy Holding Company, S.A. (tax ID A88514724) and Grupo Capital Energy"],
        ["Reference report", spec["main_report"] + " (current version; this update complements it)"],
        ["Information cut-off", spec["cutoff"]],
        ["Prepared for", "RPI Executive Committee; S. García (CFO, RPI); J. Revilla (IG4 Capital)"],
        ["File name", fname],
    ], widths=[4.0, 13.0], size=9)

    # cuadro de situación
    t = doc.add_table(rows=1, cols=1); t.style = "Table Grid"
    c = t.rows[0].cells[0]; shade(c, "EEF2F8"); c.text = ""
    r = c.paragraphs[0].add_run("Headline: "); r.bold = True; r.font.size = Pt(10)
    c.paragraphs[0].add_run(spec["headline"]).font.size = Pt(10)
    for k, v in spec["status"]:
        pp = c.add_paragraph(); r = pp.add_run(k + ": "); r.bold = True; r.font.size = Pt(9.5)
        pp.add_run(v).font.size = Pt(9.5)
    doc.add_paragraph()

    heading("1. Summary of the day")
    for s in spec["summary"]:
        para(s)

    heading("2. Source-by-source check")
    para("Every source used in the main report is reviewed each working day. 'No change' means the source was consulted and "
         "returned nothing new since the previous check; limitations are stated explicitly.", size=9, italic=True)
    table(["Source", "Scope of today's check", "Result"], spec["sources_checked"], widths=[3.6, 6.4, 7.0])

    heading("3. New findings")
    if not spec["findings"]:
        para("No new finding today in any of the sources reviewed.")
    for f in spec["findings"]:
        p = doc.add_paragraph(); p.paragraph_format.keep_with_next = True
        r = p.add_run("%s  %s" % (f["code"], f["title"])); r.bold = True; r.font.size = Pt(10.5)
        para("Date of the fact / publication: " + f["date"], size=9, italic=True, after=2)
        for x in f["facts"]:
            bullet(x)
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(2)
        r = p.add_run("Reading: "); r.bold = True; r.font.size = Pt(9.5)
        p.add_run(f["reading"]).font.size = Pt(9.5)
        para("Sources: " + f["refs"], size=8.5, italic=True, after=8)

    heading("4. Cumulative log since the current report version")
    table(["Date", "Code", "Fact", "Source", "Treatment"], spec["log"], widths=[2.0, 1.4, 6.6, 3.6, 3.4], size=8)

    heading("5. Effect on the main report")
    table(["Section of the report", "Effect"], spec["report_effect"], widths=[5.0, 12.0], size=8.5)

    heading("6. Signals to watch")
    for w in spec["watch"]:
        bullet(w)

    heading("7. References")
    for code, ref in spec["references"]:
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(1)
        r = p.add_run(code + "  "); r.bold = True; r.font.size = Pt(8.5)
        p.add_run(ref).font.size = Pt(8.5)

    heading("Method and limitations", 10)
    para(spec.get("method", ""), size=8.5, italic=True)

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, fname)
    doc.core_properties.title = "Capital Energy — Weekly Intelligence Update %s" % date
    doc.core_properties.author = "RPI Strategic Intelligence"
    doc.save(path)
    return path


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("spec"); ap.add_argument("out_dir"); ap.add_argument("--logo", default="rpi_logo.png")
    a = ap.parse_args()
    spec = json.load(open(a.spec, encoding="utf-8"))
    print(build(spec, a.out_dir, a.logo))
