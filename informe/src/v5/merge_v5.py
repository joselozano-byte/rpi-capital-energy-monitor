import copy, sys
from docx import Document
from docx.oxml.ns import qn
V4, OUT = sys.argv[1], sys.argv[2]
OLD = "2026-10-20_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v4"
NEW = "2026-10-26_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v5"
doc = Document(V4); body = doc.element.body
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
def update_row(tbl, first, vals, newfirst=None):
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if tcs and pt(tcs[0]).strip() == first:
            for tc, txt in zip(tcs[1:], vals): set_cell(tc, txt)
            if newfirst: set_cell(tcs[0], newfirst)
            return True
    raise RuntimeError("row not found: " + first)
def repl(old, new):
    n = 0
    for part in [doc.element] + [s.footer._element for s in doc.sections] + [s.header._element for s in doc.sections]:
        for t in part.iter(qn("w:t")):
            if t.text and old in t.text: t.text = t.text.replace(old, new); n += 1
    return n

# 1) What is new in version 5
h4 = find_par(lambda t: t.strip() == "What is new in version 4")
p4 = h4.getnext(); t4 = p4.getnext()
h5 = copy.deepcopy(h4); set_par(h5, "What is new in version 5")
p5 = copy.deepcopy(p4); set_par(p5, "Version 5 integrates the findings of the daily monitoring introduced on 23 October 2026 (Daily Intelligence Updates No. 1 and No. 2). The Registro Público Concursal shows no new entry up to 26 October 2026. The changes concern the permitting pipeline and grid access: the re-filing of the Bajo Aragón-Matarraña wind cluster at 239.15 MW (S56), which corrects the treatment of that project as lost in earlier versions, the waiver of the Jarindo project (S54) and the loss of grid access for Henestrosas and Ornedo (S55). They are reflected in the executive summary, Sections 4, 9.4, 11 and 13.1, the evidence scorecard and Annexes B and C. The financial diagnosis, the scenarios and the investment conclusion are unchanged.")
t5 = copy.deepcopy(t4)
trs = t5.findall(qn("w:tr"))
for tr in trs[1:]: t5.remove(tr)
tpl = trs[1:3]
rows = [
 ["Bajo Aragón-Matarraña cluster (Section 9.4)", "Not abandoned: re-filed as file PEol-280 AC — Paucali 63 MW, Arlo 65.25 MW and Céfiro 110.9 MW (239.15 MW, 36 Nordex N175 turbines), promoted by Green Capital Development XXXVII, XXXVIII and XLI, S.L.U.; public information in BOE of 7 July 2026; connection at Red Eléctrica's Ascó 400 kV substation under an access permit dated 26 June 2024; objections by local and environmental groups reported on 15 October 2026. The unfavourable DIA of 8 July 2025 covered the earlier design (Arlo 102, Argestes 96, Céfiro 192 and Paucali 114 MW)", "S56"],
 ["Jarindo (Sections 4, 9.4, 11)", "20 MW wind project in Álava/Gipuzkoa waived by Green Capital Power on 23 July 2026 after a negative report from the State Aviation Safety Agency (AESA); the Basque Government accepted the waiver and archived the file on 6 October 2026 (published 22 October 2026)", "S54"],
 ["Henestrosas and Ornedo (Sections 4, 9.4, 11)", "Access conflict CFT/DE/104/26 against Red Eléctrica over the expiry of the access permits at Mataporquera 220 kV (17.325 + 10.395 MW) withdrawn by Green Capital Power; the CNMC closed it on 30 July 2026. Forfeiture of the related access guarantees is not evidenced", "S55"],
 ["Registro Público Concursal (Section 13.1)", "No new publication on any daily check between 21 and 26 October 2026", "S50"],
 ["Assessment", "Unchanged: financial risk VERY HIGH. The new items affect the composition of the development pipeline, not the balance sheet", "Analytical"]]
for i, r in enumerate(rows):
    new = copy.deepcopy(tpl[i % len(tpl)])
    for tc, txt in zip(new.findall(qn("w:tc")), r): set_cell(tc, txt)
    t5.append(new)
for e in (h5, p5, t5): h4.addprevious(e)

# 2) Executive summary
pn = find_par(lambda t: t.startswith("Non-public correspondence received in the Forestalia workstream"))
pe = copy.deepcopy(pn); set_par(pe, "Update to 26 October 2026 (version 5). The Registro Público Concursal shows no new entry after the publication of 22 September 2026: no plan, no debtor communication and no insolvency declaration. Daily monitoring has identified three permitting and grid-access items that refine the pipeline picture without changing the financial diagnosis: the Bajo Aragón-Matarraña wind cluster, treated as lost in earlier versions, has been re-filed in reduced form at 239.15 MW with an access permit at Ascó 400 kV and faces organised objections (S56); the 20 MW Jarindo project has been waived (S54); and grid access for Henestrosas and Ornedo (27.72 MW) has been lost (S55).", "[S54-S56]")
pn.addnext(pe)

# 3) Chronology
chron = next(tbl_by_header("Period"))
update_row(chron, "2026 H2", ["Re-filing of the Bajo Aragón-Matarraña cluster as PEol-280 AC, 239.15 MW (public information 7 Jul); CNMC report on going concern (20 Jul); Jarindo 20 MW waiver requested (23 Jul); OTPP/Gale petition registered (30 Jul) and Lexaudit appointed by Order 366/2026 (31 Jul); CNMC closes the withdrawn Henestrosas/Ornedo access conflict (30 Jul); confidentiality refused (11 Sep); shareholders' meeting (Sep); publication in Registro Público Concursal (22 Sep); press coverage (6 Oct); Jarindo file archived (6 Oct, published 22 Oct); objections to the re-filed cluster reported (15 Oct); no further register entry to 26 Oct", "S12, S23, S24, S41, S42, S50, S54-S56"])

# 4) Section 9.4
pa = find_par(lambda t: t.startswith("Pipeline attrition is material"))
set_par(pa, "Pipeline attrition is material but uneven. MITECO issued an unfavourable environmental impact statement on 8 July 2025 (BOE of 30 July 2025) on the Bajo Aragón wind macro-project (Arlo, Argestes, Céfiro and Paucali: 504 MW in the statement, 252 MW as reported by the press), and El Español reported in August 2025 that Capital Energy lost 500 MW of wind in Aragón through expiry of grid-access rights. The Bajo Aragón position has not been abandoned: in July 2026 the group re-filed a reduced design as file PEol-280 AC (Paucali 63 MW, Arlo 65.25 MW and Céfiro 110.9 MW; 239.15 MW with 36 Nordex N175 turbines, promoted by Green Capital Development XXXVII, XXXVIII and XLI), connecting at Red Eléctrica's Ascó 400 kV substation under an access permit dated 26 June 2024; local and environmental groups have filed objections, and a new statement is unlikely before 2027. Further losses were formalised in July 2026: the 20 MW Jarindo project (Álava/Gipuzkoa) was waived after a negative AESA report (file archived on 6 October 2026), and the group withdrew its CNMC access conflict on Henestrosas and Ornedo (27.72 MW, Mataporquera 220 kV), accepting the loss of grid access. Historical references to 30-38 GW of gross pipeline are not financeable net capacity. ", "[S28, S35, S40, S54-S56]")

# 5) Section 11
lit = next(tbl_by_header("Matter"))
update_row(lit, "Environmental refusals and judicial suspensions", ["Several projects lost after negative DIA or court-ordered halts; Bajo Aragón unfavourable DIA (8 Jul 2025), re-filed at 239.15 MW in July 2026 (PEol-280 AC) and facing objections; Jarindo 20 MW waived after a negative AESA report (Jul-Oct 2026)", "Write-offs of development costs; cost and outcome risk of re-permitting; loss of access guarantees", "S28, S29, S54, S56"])
update_row(lit, "Grid-access expiries", ["500 MW of wind in Aragón lost through expiry of access rights (Aug 2025); Henestrosas and Ornedo (27.72 MW, Mataporquera 220 kV): access expired and CNMC conflict withdrawn (30 Jul 2026)", "Forfeiture of guarantees possible (322 technical guarantees for EUR 541.3 million at end-2024); execution not evidenced", "S40, S51, S55"])

# 6) Section 13.1
reg = next(tbl_by_header("Element"))
update_row(reg, "What is NOT in the register (to 20 Oct 2026)", ["No debtor communication (art. 585 TRLC), no restructuring plan, no homologation request, no insolvency declaration, no entries for any subsidiary (daily checks to 26 Oct 2026)", "No statutory standstill protecting the debtor is evidenced"], newfirst="What is NOT in the register (to 26 Oct 2026)")

# 7) Scorecard
sc = next(tbl_by_header("Question"))
append_rows(sc, [
 ["Status of the Bajo Aragón-Matarraña wind cluster", "Unfavourable DIA on the 504 MW design (8 Jul 2025); re-filed at 239.15 MW (Paucali, Arlo, Céfiro) with public information from 7 Jul 2026; access permit at Ascó 400 kV dated 26 Jun 2024; objections filed", "High — BOE-B-2026-23315 and BOE-A-2025-15822 [S56]; outcome uncertain"],
 ["Pipeline attrition in July-October 2026", "Jarindo 20 MW waived (archived 6 Oct 2026); Henestrosas and Ornedo 27.72 MW grid access lost (CNMC, 30 Jul 2026)", "High — CNMC file [S55]; Basque Government resolution via press [S54]"]])

# 8) Annex B
ab = next(tbl_by_header("Code"))
update_row(ab, "S50", ["RPI daily Registro Público Concursal monitoring, 9-26 Oct 2026; daily web review of 20, 23 and 26 Oct 2026", "No new publication; no new public development on the restructuring", "Official register / RPI"])
append_rows(ab, [
 ["S54", "Basque Government resolution of 6 Oct 2026 accepting the waiver of the Jarindo wind project (published 22 Oct 2026), as reported by GasteizBerri, Crónica Vasca, Naiz and El Periódico de la Energía, 22 Oct 2026", "Jarindo 20 MW waiver after negative AESA report", "Official (via press)"],
 ["S55", "CNMC — CFT/DE/104/26, agreement of 30 Jul 2026 (Green Capital Power / REE — Mataporquera 220 kV)", "Withdrawn access conflict; Henestrosas 17.325 MW and Ornedo 10.395 MW", "Official"],
 ["S56", "BOE-B-2026-23315, 7 Jul 2026 (PEol-280 AC); BOE-A-2025-15822 (DIA of 8 Jul 2025); La COMARCA, 15 Oct 2026; PressDigital, 22 Jul 2026", "Re-filing of Paucali, Arlo and Céfiro (239.15 MW); Ascó 400 kV access; objections", "Official / Press"]])

# 9) Annex C
anc = find_par(lambda t: t.startswith("S51-S53"))
nc = copy.deepcopy(anc)
rs = nc.findall(qn("w:r"))
rs[0].findall(qn("w:t"))[0].text = "S54-S56  "
t1 = rs[1].findall(qn("w:t")); t1[0].text = "GasteizBerri, 22 Oct 2026, https://gasteizberri.com/2026/10/aesa-frena-el-parque-eolico-de-jarindo-en-alava/ ; Crónica Vasca, 22 Oct 2026, https://cronicavasca.elespanol.com/empresas/20261022/capital-energy-renuncia-instalar-jarindo-alava-gipuzkoa/1003742805076_0.html ; CNMC CFT/DE/104/26, https://www.cnmc.es/sites/default/files/6761877.pdf ; BOE-B-2026-23315, https://www.boe.es/diario_boe/txt.php?id=BOE-B-2026-23315 ; BOE-A-2025-15822, https://www.boe.es/diario_boe/txt.php?id=BOE-A-2025-15822 ; La COMARCA, 15 Oct 2026, https://www.lacomarca.net/presentan-alegaciones-frenar-reactivacion-3-parques-eolicos-matarrana-bajo-aragon-caspe"
for t in t1[1:]: rs[1].remove(t)
for r in rs[2:]: nc.remove(r)
anc.addnext(nc)

# 10) Cover, notice, header/footer
cov = next(tbl_by_header("Item"))
update_row(cov, "Reference date", ["26 October 2026 (information cut-off)"])
update_row(cov, "Document type", ["Corporate, financial, ownership and asset intelligence report. Version 5 supersedes version 4 of 20 October 2026: it integrates the daily-monitoring findings of 23 and 26 October 2026 on permitting and grid access (S54-S56) and the Registro Público Concursal monitoring up to 26 October 2026; the audited 2024 consolidated accounts (Section 21) and the non-public Forestalia-workstream material (Section 20) are carried forward"])
print("file name:", repl(OLD, NEW))
print("header:", repl("Financial Report (v4)", "Financial Report (v5)"))
print("subtitle:", repl("Extended English edition · Version 4", "Extended English edition · Version 5"))
print("notice:", repl("Version 4 adds the audited consolidated annual accounts for 2024", "Version 5 integrates the findings of RPI's daily monitoring of 23 and 26 October 2026 (codes S54-S56: official gazettes, the CNMC and regional press). Version 4 added the audited consolidated annual accounts for 2024"))
print("assessment date:", repl("Overall assessment at 20 October 2026", "Overall assessment at 26 October 2026"), repl("Qualitative rating at 20 October 2026", "Qualitative rating at 26 October 2026"))
doc.core_properties.title = "Capital Energy — Comprehensive Corporate and Financial Report (v5)"
doc.save(OUT); print("saved", OUT)
