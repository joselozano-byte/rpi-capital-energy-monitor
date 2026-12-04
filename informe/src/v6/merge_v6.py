import copy, sys
from docx import Document
from docx.oxml.ns import qn
V5, OUT = sys.argv[1], sys.argv[2]
OLD = "2026-10-26_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v5"
NEW = "2026-10-27_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v6"
doc = Document(V5); body = doc.element.body
XS = "{http://www.w3.org/XML/1998/namespace}space"
def pt(e): return "".join(t.text or "" for t in e.iter(qn("w:t")))
def find_par(pred):
    for p in body.iter(qn("w:p")):
        if pred(pt(p)): return p
    raise RuntimeError("not found")
def set_par(p, text, src=None):
    runs = p.findall(qn("w:r"))
    last = runs[-1] if len(runs) > 1 and pt(runs[-1]).strip().startswith("[") else None
    for r in runs[1:]:
        if r is not last: p.remove(r)
    ts = runs[0].findall(qn("w:t"))
    for t in ts[1:]: runs[0].remove(t)
    ts[0].text = text; ts[0].set(XS, "preserve")
    if last is not None and src is not None:
        lt = last.findall(qn("w:t")); lt[0].text = src
        for t in lt[1:]: last.remove(t)
def set_cell(tc, text):
    ps = tc.findall(qn("w:p")); set_par(ps[0], text)
    for e in ps[1:]: tc.remove(e)
def tbl_by_header(h):
    for t in body.iter(qn("w:tbl")):
        rs = t.findall(qn("w:tr"))
        if rs and rs[0].findall(qn("w:tc")) and pt(rs[0].findall(qn("w:tc"))[0]).strip() == h: yield t
def append_rows(tbl, rows):
    trs = tbl.findall(qn("w:tr")); n = len(trs) - 1
    for i, row in enumerate(rows):
        new = copy.deepcopy(trs[1 + ((n + i) % 2)]) if len(trs) > 2 else copy.deepcopy(trs[-1])
        for tc, txt in zip(new.findall(qn("w:tc")), row): set_cell(tc, txt)
        tbl.append(new)
def find_row(tbl, first):
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if tcs and pt(tcs[0]).strip() == first: return tr
    raise RuntimeError("row not found: " + first)
def update_row(tbl, first, vals, newfirst=None):
    tr = find_row(tbl, first); tcs = tr.findall(qn("w:tc"))
    for tc, txt in zip(tcs[1:], vals): set_cell(tc, txt)
    if newfirst: set_cell(tcs[0], newfirst)
def repl(old, new):
    n = 0
    for part in [doc.element] + [s.footer._element for s in doc.sections] + [s.header._element for s in doc.sections]:
        for t in part.iter(qn("w:t")):
            if t.text and old in t.text: t.text = t.text.replace(old, new); n += 1
    return n

# 1) What is new in version 6
h5 = find_par(lambda t: t.strip() == "What is new in version 5")
p5 = h5.getnext(); t5 = p5.getnext()
h6 = copy.deepcopy(h5); set_par(h6, "What is new in version 6")
p6 = copy.deepcopy(p5); set_par(p6, "Version 6 integrates the finding of Daily Intelligence Update No. 3 of 27 October 2026. The Registro Público Concursal shows no new entry up to 27 October 2026. The new item is a second CNMC report of 20 July 2026 (INF/DE/156/26) on the transfer of the La Vega photovoltaic plant (109.26 MW, Madrid), which already holds construction authorisation and a declaration of public utility, from Green Capital Power to Green Capital Development XXXIII. The CNMC again found the economic-financial capacity of the transferee not accredited. La Vega was absent from the asset inventory of earlier versions. The changes are reflected in the executive summary, Sections 4, 9.1, 12 and 13.1, the evidence scorecard and Annexes B and C. The financial diagnosis, the scenarios and the investment conclusion are unchanged.")
t6 = copy.deepcopy(t5)
trs = t6.findall(qn("w:tr"))
for tr in trs[1:]: t6.remove(tr)
tpl = trs[1:3]
rows = [
 ["La Vega PV plant (Section 9.1)", "109.26 MW installed, Fuenlabrada, Humanes de Madrid, Parla, Griñón and Moraleja de Enmedio (Madrid). Prior administrative authorisation of 18 April 2023 (BOE of 4 May 2023); modified prior authorisation, construction authorisation and declaration of public utility by Council of Ministers agreement of 23 July 2024 (BOE of 2 September 2024). Transfer from Green Capital Power, S.L. to Green Capital Development XXXIII, S.L.U. requested on 17 June 2026", "S57"],
 ["CNMC report INF/DE/156/26 (Section 12)", "Regulatory Supervision Chamber, 20 July 2026: legal and technical capacity accredited (technical capacity through a three-year technical assistance contract whose tacit extension expires on 4 March 2027); economic-financial capacity of the transferee NOT accredited (latest closed-year accounts of GCD XXXIII and of its sole shareholder Green Capital Holding II not provided). Green Capital Power's audited 2025 accounts (audit report of 27 May 2026) show balanced equity; the parent and the consolidated group show negative equity at 31 December 2025", "S57"],
 ["Registro Público Concursal (Section 13.1)", "No new publication on the daily check of 27 October 2026", "S50"],
 ["Assessment", "Unchanged: financial risk VERY HIGH. The group holds two construction-authorised PV plants in Madrid (La Vega and Cruz, 173.42 MW) being moved into separate SPVs; the CNMC's refusal to accredit financial capacity in both cases may delay the transfers", "Analytical"]]
for i, r in enumerate(rows):
    new = copy.deepcopy(tpl[i % len(tpl)])
    for tc, txt in zip(new.findall(qn("w:tc")), r): set_cell(tc, txt)
    t6.append(new)
for e in (h6, p6, t6): h5.addprevious(e)

# 2) Executive summary
pv5 = find_par(lambda t: t.startswith("Update to 26 October 2026 (version 5)"))
pv6 = copy.deepcopy(pv5); set_par(pv6, "Update to 27 October 2026 (version 6). The Registro Público Concursal still shows no new entry. A second CNMC report of 20 July 2026 (INF/DE/156/26) concerns the La Vega PV plant (109.26 MW, Madrid), which holds construction authorisation and a declaration of public utility since 2024 and is being transferred from Green Capital Power to Green Capital Development XXXIII; as with Cruz, the CNMC did not accredit the transferee's economic-financial capacity and recorded negative equity at the parent and consolidated level at end-2025. La Vega was not in the asset inventory of earlier versions and is one of the most advanced projects still held by the group.", "[S57]")
pv5.addnext(pv6)

# 3) Chronology
chron = next(tbl_by_header("Period"))
update_row(chron, "2026 H2", ["Re-filing of the Bajo Aragón-Matarraña cluster as PEol-280 AC, 239.15 MW (public information 7 Jul); CNMC reports on the transfers of the Cruz and La Vega PV plants (173.42 MW) recording negative equity and the going-concern basis (20 Jul); Jarindo 20 MW waiver requested (23 Jul); OTPP/Gale petition registered (30 Jul) and Lexaudit appointed by Order 366/2026 (31 Jul); CNMC closes the withdrawn Henestrosas/Ornedo access conflict (30 Jul); confidentiality refused (11 Sep); shareholders' meeting (Sep); publication in Registro Público Concursal (22 Sep); press coverage (6 Oct); Jarindo file archived (6 Oct, published 22 Oct); objections to the re-filed cluster reported (15 Oct); no further register entry to 27 Oct", "S12, S23, S24, S41, S42, S50, S54-S57"])

# 4) Section 9.1 inventory
inv = next(tbl_by_header("Project / location"))
cruz = find_row(inv, "Cruz PV / Fuenlabrada-Parla")
cz = cruz.findall(qn("w:tc"))
set_cell(cz[2], "Construction authorisation held; permit transfer GCP → GCD XXXII requested June 2026; CNMC did not accredit financial capacity of new holder (20 Jul 2026)")
lv = copy.deepcopy(cruz)
for tc, txt in zip(lv.findall(qn("w:tc")), ["La Vega PV / Fuenlabrada-Humanes-Parla (Madrid)", "PV 109.26 MW installed", "AAP 18 Apr 2023; AAC and DUP 23 Jul 2024 (BOE 2 Sep 2024); permit transfer GCP → GCD XXXIII requested 17 Jun 2026; CNMC did not accredit financial capacity of new holder (20 Jul 2026)", "Capital Energy group (GCD XXXIII owned by Green Capital Holding II)", "Developer", "n.v."]):
    set_cell(tc, txt)
cruz.addnext(lv)

# 5) Section 12
p12 = find_par(lambda t: t.startswith("Analytical reading: an unqualified going-concern basis"))
p12n = copy.deepcopy(find_par(lambda t: t.startswith("CNMC report INF/DE/157/26")))
set_par(p12n, "Second report (new in v6). In a parallel report of the same session, INF/DE/156/26 (PFot-065), the CNMC assessed the transfer of the La Vega PV plant (109.26 MW, Madrid; construction authorisation and declaration of public utility since 2024) from Green Capital Power, S.L. to Green Capital Development XXXIII, S.L.U., requested on 17 June 2026. Legal and technical capacity were accredited, the latter through a three-year technical assistance contract whose tacit extension expires on 4 March 2027. Economic-financial capacity was not accredited: GCD XXXIII provided only its 2024 accounts and its sole shareholder, Green Capital Holding II, S.à r.l., provided none for the latest closed year. The report adds that Green Capital Power's audited 2025 accounts (audit report of 27 May 2026) show balanced equity, and repeats the negative equity of the parent and the consolidated group at 31 December 2025 and the going-concern basis resting on asset rotation. Analytical reading: the two Madrid PV plants (173.42 MW) are being moved into separate SPVs, which is consistent with preparing them for sale or project financing; the CNMC findings may delay the DGPEM resolutions, and whether these assets fall within the creditors' security is not evidenced.", "[S57]")
p12.addnext(p12n)

# 6) Section 13.1
reg = next(tbl_by_header("Element"))
update_row(reg, "What is NOT in the register (to 26 Oct 2026)", ["No debtor communication (art. 585 TRLC), no restructuring plan, no homologation request, no insolvency declaration, no entries for any subsidiary (daily checks to 27 Oct 2026)", "No statutory standstill protecting the debtor is evidenced"], newfirst="What is NOT in the register (to 27 Oct 2026)")

# 7) Scorecard
sc = next(tbl_by_header("Question"))
append_rows(sc, [["Construction-authorised PV plants retained in Madrid", "La Vega 109.26 MW and Cruz 64.16 MW; transfers to GCD XXXIII and GCD XXXII requested 17 Jun 2026; CNMC did not accredit the transferees' financial capacity (20 Jul 2026)", "High — CNMC INF/DE/156/26 and INF/DE/157/26 [S23, S57]; DGPEM resolutions not evidenced"]])

# 8) Annex B
ab = next(tbl_by_header("Code"))
update_row(ab, "S50", ["RPI daily Registro Público Concursal monitoring, 9-27 Oct 2026; daily web review of 20, 23, 26 and 27 Oct 2026", "No new publication; no new public development on the restructuring", "Official register / RPI"])
append_rows(ab, [["S57", "CNMC — INF/DE/156/26 (PFot-065), Regulatory Supervision Chamber, 20 Jul 2026 (Green Capital Power → Green Capital Development XXXIII, La Vega PV); BOE of 4 May 2023 and 2 Sep 2024 (AAP; AAC and DUP)", "La Vega 109.26 MW; financial capacity of transferee not accredited; GCP 2025 equity balanced", "Official"]])

# 9) Annex C
anc = find_par(lambda t: t.startswith("S54-S56"))
nc = copy.deepcopy(anc)
rs = nc.findall(qn("w:r"))
rs[0].findall(qn("w:t"))[0].text = "S57  "
t1 = rs[1].findall(qn("w:t")); t1[0].text = "CNMC INF/DE/156/26, file page https://www.cnmc.es/expedientes/infde15626 and report https://www.cnmc.es/sites/default/files/6771014.pdf ; CNMC Regulatory Supervision Chamber, agenda and agreements of 20 Jul 2026, https://www.cnmc.es/sites/default/files/6754564.pdf ; BOE-A-2023-10769 (AAP La Vega), https://www.boe.es/diario_boe/txt.php?id=BOE-A-2023-10769"
for t in t1[1:]: rs[1].remove(t)
for r in rs[2:]: nc.remove(r)
anc.addnext(nc)

# 10) Cover, notice, header/footer
cov = next(tbl_by_header("Item"))
update_row(cov, "Reference date", ["27 October 2026 (information cut-off)"])
update_row(cov, "Document type", ["Corporate, financial, ownership and asset intelligence report. Version 6 supersedes version 5 of 26 October 2026: it adds the CNMC report on the La Vega PV plant (S57) and the Registro Público Concursal monitoring up to 27 October 2026; the daily-monitoring findings of 23 and 26 October (S54-S56), the audited 2024 consolidated accounts (Section 21) and the non-public Forestalia-workstream material (Section 20) are carried forward"])
print("file name:", repl(OLD, NEW))
print("header:", repl("Financial Report (v5)", "Financial Report (v6)"))
print("subtitle:", repl("Extended English edition · Version 5", "Extended English edition · Version 6"))
print("notice:", repl("Version 5 integrates the findings of RPI's daily monitoring of 23 and 26 October 2026", "Version 6 adds the CNMC report on the La Vega PV plant identified on 27 October 2026 (code S57). Version 5 integrated the findings of RPI's daily monitoring of 23 and 26 October 2026"))
print("assessment date:", repl("Overall assessment at 26 October 2026", "Overall assessment at 27 October 2026"), repl("Qualitative rating at 26 October 2026", "Qualitative rating at 27 October 2026"))
doc.core_properties.title = "Capital Energy — Comprehensive Corporate and Financial Report (v6)"
doc.save(OUT); print("saved", OUT)
