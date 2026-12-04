import copy, io, re, sys
from docx import Document
from docx.oxml.ns import qn

V3 = sys.argv[1]; ADD = sys.argv[2]; OUT = sys.argv[3]
NEWNAME = "2026-10-20_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v4"
OLDNAME = "2026-10-20_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v3"

doc = Document(V3)
add = Document(ADD)
body = doc.element.body
abody = add.element.body

def ptext(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))

# ---- split addendum into blocks by marker paragraphs
blocks, cur = {}, None
for el in list(abody):
    if el.tag == qn("w:sectPr"):
        continue
    txt = ptext(el)
    m = re.fullmatch(r"<<MARK:(\w+)>>", txt.strip()) if el.tag == qn("w:p") else None
    if m:
        cur = m.group(1); blocks[cur] = []
        continue
    if cur:
        blocks[cur].append(el)

# ---- image remap: addendum rId -> new rId in doc
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
def import_el(el):
    new = copy.deepcopy(el)
    for blip in new.iter("{%s}blip" % A_NS):
        rid = blip.get("{%s}embed" % R_NS)
        part = add.part.related_parts[rid]
        img_rid, _ = doc.part.get_or_add_image(io.BytesIO(part.blob))
        blip.set("{%s}embed" % R_NS, img_rid)
    return new

def find_par(pred):
    for p in body.iter(qn("w:p")):
        if pred(ptext(p)):
            return p
    raise RuntimeError("paragraph not found")

def insert_block_before(anchor, els):
    for el in els:
        anchor.addprevious(import_el(el))

def insert_block_after(anchor, els):
    ref = anchor
    for el in els:
        new = import_el(el); ref.addnext(new); ref = new

# 1) What is new in v4 -> before heading "What is new in version 3"
h3 = find_par(lambda t: t.strip() == "What is new in version 3")
insert_block_before(h3, blocks["WHATSNEW"])
# 2) Exec summary paragraph -> after the 2025 deterioration paragraph
p2025 = find_par(lambda t: t.startswith("The financial picture deteriorated materially in 2025"))
insert_block_after(p2025, blocks["EXEC"])
# 3) Section 21 -> before "Annex A." heading
annexA = find_par(lambda t: t.strip().startswith("Annex A. Reconciliation"))
insert_block_before(annexA, blocks["S21"])

# ---- text replacements (cover, footer, scope lines)
def replace_text_everywhere(old, new):
    n = 0
    for part in [doc.element] + [s.footer._element for s in doc.sections] + [s.header._element for s in doc.sections]:
        for t in part.iter(qn("w:t")):
            if t.text and old in t.text:
                t.text = t.text.replace(old, new); n += 1
    return n

print("filename replaced:", replace_text_everywhere(OLDNAME, NEWNAME))
print("header v3->v4:", replace_text_everywhere("Financial Report (v3)", "Financial Report (v4)"))
print("version subtitle:", replace_text_everywhere("Extended English edition · Version 3", "Extended English edition · Version 4"))
print("doc type:", replace_text_everywhere(
    "Version 3 supersedes version 2 of 8 October 2026: it incorporates non-public correspondence on Capital Energy exchanged within the Forestalia workstream between RPI, Houlihan Lokey and IG4 Capital (April-October 2026) and the daily Registro Público Concursal monitoring up to 20 October 2026",
    "Version 4 supersedes version 3 of 20 October 2026: it adds the audited consolidated annual accounts for 2024 deposited at the Madrid Mercantile Registry (new Section 21), on top of the non-public Forestalia-workstream material (Section 20) and the daily Registro Público Concursal monitoring up to 20 October 2026"))
print("notice:", replace_text_everywhere(
    "Versions 1 and 2 of this document were built exclusively from open sources",
    "Version 4 adds the audited consolidated annual accounts for 2024 obtained from the Mercantile Registry (Section 21), the first primary accounting document in this review. Versions 1 and 2 of this document were built exclusively from open sources"))
# Important-notice sentence that says accounts were not obtained (v2 text may remain in v3)
replace_text_everywhere("The authors have not obtained the full set of annual accounts filed with the Spanish Mercantile Registry, nor the court file of the 2026 restructuring proceedings.",
                        "The authors have obtained the 2024 consolidated accounts filed with the Mercantile Registry (Section 21) but not the 2025 accounts nor the court file of the 2026 restructuring proceedings.")
replace_text_everywhere("The full, unredacted 2025 consolidated accounts and their quantitative notes are not available; the CNMC confirms negative equity but withholds the amount.",
                        "The 2024 consolidated accounts have been obtained and analysed (Section 21); the 2025 consolidated accounts and their quantitative notes are not available, and the CNMC confirms negative equity at end-2025 but withholds the amount.")

# ---- table helpers
def table_by_header(first_header, min_cols=0):
    for tbl in body.iter(qn("w:tbl")):
        rows = tbl.findall(qn("w:tr"))
        if not rows:
            continue
        cells = rows[0].findall(qn("w:tc"))
        if cells and ptext(cells[0]).strip() == first_header and len(cells) >= min_cols:
            yield tbl

def set_cell_text(tc, text):
    ps = tc.findall(qn("w:p"))
    p = ps[0]
    runs = p.findall(qn("w:r"))
    # keep first run formatting, drop others
    for r in runs[1:]:
        p.remove(r)
    if runs:
        ts = runs[0].findall(qn("w:t"))
        for t in ts[1:]:
            runs[0].remove(t)
        if ts:
            ts[0].text = text
            ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        else:
            from docx.oxml import OxmlElement
            t = OxmlElement("w:t"); t.text = text; runs[0].append(t)
    for extra in ps[1:]:
        tc.remove(extra)

def append_rows(tbl, rows):
    trs = tbl.findall(qn("w:tr"))
    template_even, template_odd = trs[-2], trs[-1]
    n = len(trs) - 1  # data rows so far
    for i, row in enumerate(rows):
        tpl = template_odd if (n + i) % 2 == 1 else template_even
        # choose template by shading parity to keep zebra
        new = copy.deepcopy(trs[1 + ((n + i) % 2)]) if len(trs) > 2 else copy.deepcopy(trs[-1])
        tcs = new.findall(qn("w:tc"))
        for tc, txt in zip(tcs, row):
            set_cell_text(tc, txt)
        tbl.append(new)

def update_row(tbl, first_cell, new_values):
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if tcs and ptext(tcs[0]).strip() == first_cell:
            for tc, txt in zip(tcs[1:], new_values):
                set_cell_text(tc, txt)
            return True
    return False

# scorecard
sc = next(table_by_header("Question"))
update_row(sc, "EBITDA 2024", ["Operating result EUR 65.657 million including EUR 78.206 million of disposal gains; underlying EBITDA about EUR -10.2 million (own calculation)",
                               "High — audited consolidated accounts 2024 [S51]; the press figure of 'close to EUR 70 million' is the gross operating result"])
append_rows(sc, [
    ["Net equity at 31 Dec 2024", "EUR -18.919 million consolidated (parent -19.164); EUR -59.850 million at 31 Dec 2023", "High — audited consolidated accounts 2024 [S51]"],
    ["Financial debt at 31 Dec 2024", "Gross EUR 300.950 million (nominal 301.027); net EUR 299.222 million; average cost 13.05%; 84% of nominal maturing in 2026 before the July 2025 extension to 31 July 2027; security over 3.8 GW of development assets; LTV covenant 60%", "High [S51]"],
    ["Cash at 31 Dec 2024", "EUR 1.728 million (29.782 at end-2023); undrawn credit lines EUR 27 thousand; working capital EUR -14.488 million", "High [S51]"],
    ["Cash generation 2024", "Operating cash flow EUR -40.6 million; interest paid 28.4; divestment proceeds 162.8; debt repaid 166.3; shareholder contributions 11.0", "High [S51]"],
    ["Audit opinion on 2024 accounts", "PwC, 30 September 2025, unqualified; key audit matters: impairment of development assets, liquidity and going concern, deferred tax assets; accounts formulated 29 September 2025 by a board including the three A&M directors", "High [S52]"],
    ["Equitix framework headline value", "Offer at end-2024 of EUR 186.959 million for 7 assets / 350 MW with hybridisation, conditional on RTB; framework signed 6 June 2025", "High [S51]; replaces the press range of EUR 650-1,000 million"],
    ["Deferred tax assets and tax losses", "DTA EUR 61.632 million; unused tax losses Spain 139.2, Luxembourg 213.9, Portugal 0.4 (EUR million)", "High [S51]; recoverability depends on management forecasts (key audit matter)"],
])

# Annex A
annexA_tbl = None
started = False
for el in body:
    if el.tag == qn("w:p") and ptext(el).strip().startswith("Annex A. Reconciliation"):
        started = True; continue
    if started and el.tag == qn("w:tbl"):
        annexA_tbl = el; break
append_rows(annexA_tbl, [
    ["Equity at end-2023", "About EUR -50 million (press) [S28]", "EUR -59.850 million consolidated; parent -60.111 (audited) [S51]", "Audited figure used"],
    ["Galerna sale (June 2024)", "EUR 74 million to 'Galerna/Equifax' (press) [S28]", "EUR 84.994 million paid by Equitix for Galerna Power Holding (Tadeas, La Herrada, 61.45% Sol et Ventus); GCD 68/69 (Mareas) EUR 81.5 million [S51]", "Accounts used; 'Equifax' is a press misreading of Equitix"],
    ["Equitix framework value", "EUR 650-1,000 million potential (press) [S06, S30]", "Offer of EUR 186.959 million for 350 MW with hybridisation, conditional on RTB (note 2.4) [S51]", "Disclosed offer used; press range discarded"],
    ["A&M directors' appointment", "November 2025 (press) [S30]", "Signatories of the accounts on 29 September 2025 [S51]", "Appointment no later than September 2025"],
    ["Net turnover 2024", "6.039 (Report 2024) / 8.614 (Report 2025)", "8.614 (audited income statement) [S51]", "Restated figure confirmed"],
    ["Controlling shareholder", "Travis Investment Solution 47 (CNMC, July 2026) [S23]", "Capital Energy Global Assets, S.L. at 31 Dec 2024; Travis votes 99.99% at the AGM certified 21 Nov 2025 [S51, S53]", "Holding vehicle changed during 2025; beneficial owner unverified"],
    ["2023 EBITDA / operating result", "Not available", "Operating result EUR -41.609 million; underlying EBITDA about -23.1 [S51]", "Audited figure used"],
])

# Annex B
annexB_tbl = next(table_by_header("Code"))
append_rows(annexB_tbl, [
    ["S51", "Capital Energy Holding Company, S.A. y sociedades dependientes — Cuentas anuales consolidadas e informe de gestión consolidado, ejercicio 2024 (IFRS-EU), formuladas 29 Sep 2025; depósito Registro Mercantil de Madrid, hoja M-708708; copia expedida 8 Oct 2026, CSV 0999990962B1EBE4AE6F2D82", "Balance sheet, income statement, cash flow, notes 2.4, 5, 11-14, 16-18, 25-32, 36; subsidiaries (Annex I)", "Primary (audited)"],
    ["S52", "PricewaterhouseCoopers Auditores, S.L. — Informe de auditoría de cuentas anuales consolidadas, 30 Sep 2025 (partner J. P. Viñuela Rodríguez)", "Unqualified opinion; key audit matters", "Primary (auditor)"],
    ["S53", "Certificación de acuerdos de la junta general ordinaria de Capital Energy Holding Company, S.A., 21 Nov 2025 (secretario no consejero J. L. Rodríguez Jiménez)", "Approval of 2024 accounts; shareholders present (Travis 99.99%, Mast 0.01%); parent loss EUR 12,236,870", "Primary (corporate)"],
])

# Annex C paragraph
annexC_h = find_par(lambda t: t.strip().startswith("Annex C."))
# find first paragraph after heading that starts with "S22"
el = annexC_h.getnext()
while el is not None and not ptext(el).startswith("S22"):
    el = el.getnext()
newp = copy.deepcopy(el)
runs = newp.findall(qn("w:r"))
ts0 = runs[0].findall(qn("w:t")); ts0[0].text = "S51-S53  "
ts1 = runs[1].findall(qn("w:t")); ts1[0].text = "Registro Mercantil de Madrid — Información Mercantil interactiva, depósito de cuentas 2024 de Capital Energy Holding Company, S.A. (NIF A88514724); copia expedida el 08/10/2026, verificable en https://sede.registradores.org/sede/sede-csv-web/csv con el CSV 0999990962B1EBE4AE6F2D82 (fichero 'CCAA_2024_Capital_Energy_Holding_conso.pdf', 290 páginas)"
el.addprevious(newp)

# Annex D bullet
annexD_h = find_par(lambda t: t.strip().startswith("Annex D."))
el = annexD_h.getnext(); last = None
while el is not None and el.tag == qn("w:p") and not ptext(el).strip().startswith("Annex E"):
    last = el; el = el.getnext()
newb = copy.deepcopy(last)
set_cell_text(newb.getparent(), "") if False else None
# set text of bullet paragraph
rs = newb.findall(qn("w:r"))
for r in rs[1:]:
    newb.remove(r)
rs[0].findall(qn("w:t"))[0].text = "The 2024 consolidated accounts were read from a scanned registry copy; figures were transcribed from the statements and notes and cross-checked for arithmetic consistency (balance sheet totals, cash-flow reconciliation, debt roll-forward). The 2024 individual accounts of the parent, the subsidiaries' annex and the non-financial statement were not analysed in detail. Underlying EBITDA and underlying operating result are the authors' calculations, not company-reported metrics."
last.addnext(newb)

doc.core_properties.title = "Capital Energy — Comprehensive Corporate and Financial Report (v4)"
doc.save(OUT)
print("saved", OUT)
