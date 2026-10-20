const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, HeadingLevel,
  ImageRun, Header, Footer, PageNumber, BorderStyle, ShadingType, LevelFormat, TableOfContents, PageBreak,
  VerticalAlign, TabStopType, Tab, FootnoteReferenceRun,
} = require("docx");

const FILENAME = "2026-10-08_Capital_Energy_Comprehensive_Corporate_and_Financial_Report_v2";
const BLUE = "0B3C8C", LIGHT = "DCE6F5", GREY = "F2F4F7", DARK = "2E3A4A", RED = "B23A3A";
const FONT = "Calibri";
const PAGE_W = 11906, MARGIN = 1134, CONTENT_W = PAGE_W - 2 * MARGIN; // A4, 2 cm margins

const logo = fs.readFileSync("rpi_logo.png");
const img = (f) => fs.readFileSync(f);

// ---------- helpers ----------
const run = (t, o = {}) => new TextRun({ text: t, font: FONT, size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color, superScript: o.sup });
const P = (t, o = {}) => new Paragraph({
  alignment: o.align || AlignmentType.JUSTIFIED, spacing: { after: o.after ?? 120, before: o.before ?? 0, line: 276 },
  keepNext: o.keepNext, children: Array.isArray(t) ? t : [run(t, o)],
});
// rich paragraph: segments [["text", {bold:true}], ...]
const R = (segs, o = {}) => P(segs.map(([t, so]) => run(t, { ...o, ...(so || {}) })), o);
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 360, after: 160 }, keepNext: true, children: [new TextRun({ text: t, font: FONT, size: 30, bold: true, color: BLUE })] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 120 }, keepNext: true, children: [new TextRun({ text: t, font: FONT, size: 25, bold: true, color: BLUE })] });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, spacing: { before: 180, after: 100 }, keepNext: true, children: [new TextRun({ text: t, font: FONT, size: 22, bold: true, color: DARK })] });
const B = (t, lvl = 0) => new Paragraph({ numbering: { reference: "bullets", level: lvl }, spacing: { after: 80, line: 276 }, alignment: AlignmentType.JUSTIFIED, children: Array.isArray(t) ? t.map(([s, so]) => run(s, so || {})) : [run(t)] });
const N = (t, ref = "numbers") => new Paragraph({ numbering: { reference: ref, level: 0 }, spacing: { after: 80, line: 276 }, alignment: AlignmentType.JUSTIFIED, children: Array.isArray(t) ? t.map(([s, so]) => run(s, so || {})) : [run(t)] });
const N2 = (t) => N(t, "numbers2");
const Note = (t) => new Paragraph({ spacing: { after: 120, line: 260 }, alignment: AlignmentType.JUSTIFIED, children: [run(t, { size: 18, italics: true, color: "555555" })] });
const Caption = (t) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 200 }, children: [run(t, { size: 18, italics: true, color: "555555" })] });
const Figure = (file, w, h) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 40 }, keepNext: true, children: [new ImageRun({ type: "png", data: img(file), transformation: { width: w, height: h } })] });
const Callout = (title, body) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [CONTENT_W],
  rows: [new TableRow({ cantSplit: true, children: [new TableCell({
    width: { size: CONTENT_W, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: LIGHT, color: "auto" },
    borders: { top: { style: BorderStyle.SINGLE, size: 12, color: BLUE }, bottom: { style: BorderStyle.SINGLE, size: 12, color: BLUE }, left: { style: BorderStyle.SINGLE, size: 24, color: BLUE }, right: { style: BorderStyle.NIL } },
    margins: { top: 120, bottom: 120, left: 160, right: 160 },
    children: [P([run(title, { bold: true, color: BLUE })], { after: 60 }), ...(Array.isArray(body) ? body : [body]).map(b => P(b, { after: 60, size: 20 }))],
  })] })],
});
const Spacer = (n = 120) => new Paragraph({ spacing: { after: n }, children: [] });

function Tbl(headers, rows, widthsPct, opts = {}) {
  const widths = widthsPct.map(p => Math.round(CONTENT_W * p / 100));
  const diff = CONTENT_W - widths.reduce((a, b) => a + b, 0); widths[widths.length - 1] += diff;
  const border = { style: BorderStyle.SINGLE, size: 4, color: "B8C2D0" };
  const borders = { top: border, bottom: border, left: border, right: border };
  const cell = (t, i, head, shade) => new TableCell({
    width: { size: widths[i], type: WidthType.DXA }, borders, verticalAlign: VerticalAlign.CENTER,
    shading: head ? { type: ShadingType.CLEAR, fill: BLUE, color: "auto" } : (shade ? { type: ShadingType.CLEAR, fill: GREY, color: "auto" } : undefined),
    margins: { top: 60, bottom: 60, left: 90, right: 90 },
    children: [new Paragraph({ alignment: (opts.numCols || []).includes(i) && !head ? AlignmentType.RIGHT : AlignmentType.LEFT, spacing: { after: 0, line: 250 },
      children: [new TextRun({ text: String(t), font: FONT, size: opts.size || 18, bold: head || (opts.boldFirst && i === 0), color: head ? "FFFFFF" : undefined })] })],
  });
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r, ri) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, i, false, ri % 2 === 1)) }))],
  });
}
const Src = (code) => run(` [${code}]`, { size: 17, color: "555555" });
const PS = (text, codes, o = {}) => P([run(text, o), Src(codes)], o);

// ---------- header / footer ----------
const header = new Header({ children: [
  new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [2600, CONTENT_W - 2600],
    borders: { top: { style: BorderStyle.NIL }, bottom: { style: BorderStyle.SINGLE, size: 8, color: BLUE }, left: { style: BorderStyle.NIL }, right: { style: BorderStyle.NIL }, insideVertical: { style: BorderStyle.NIL }, insideHorizontal: { style: BorderStyle.NIL } },
    rows: [new TableRow({ children: [
      new TableCell({ width: { size: 2600, type: WidthType.DXA }, margins: { bottom: 60 }, children: [new Paragraph({ children: [new ImageRun({ type: "png", data: logo, transformation: { width: 110, height: 63 } })] })] }),
      new TableCell({ width: { size: CONTENT_W - 2600, type: WidthType.DXA }, verticalAlign: VerticalAlign.BOTTOM, margins: { bottom: 60 }, children: [
        new Paragraph({ alignment: AlignmentType.RIGHT, children: [run("Capital Energy — Comprehensive Corporate and Financial Report", { size: 17, bold: true, color: BLUE })] }),
        new Paragraph({ alignment: AlignmentType.RIGHT, children: [run("Renewable Power International · Strategic Intelligence · CONFIDENTIAL", { size: 16, color: "555555" })] }),
      ] }),
    ] })] }),
] });
const footer = new Footer({ children: [
  new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 6, color: BLUE, space: 4 } }, tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_W }],
    children: [run(FILENAME + ".docx", { size: 15, color: "555555" }), new TextRun({ children: [new Tab()] }),
      run("Page ", { size: 15, color: "555555" }), new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 15, color: "555555" }),
      run(" of ", { size: 15, color: "555555" }), new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 15, color: "555555" })] }),
  new Paragraph({ children: [run("Confidential. Prepared for Renewable Power International (RPI) internal use. Open-source research; not an audit, legal opinion or investment recommendation.", { size: 14, color: "777777" })] }),
] });

// ---------- content ----------
const c = [];

// Cover
c.push(Spacer(1200));
c.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [new ImageRun({ type: "png", data: logo, transformation: { width: 260, height: 148 } })] }));
c.push(Spacer(600));
c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 160 }, children: [run("CAPITAL ENERGY", { size: 52, bold: true, color: BLUE })] }));
c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("Comprehensive Corporate, Financial, Ownership and Asset Report", { size: 30, bold: true, color: DARK })] }));
c.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 }, children: [run("Independent open-source review · Spain and Portugal · Extended English edition", { size: 22, color: "555555" })] }));
c.push(Tbl(["Item", "Detail"], [
  ["Reference date", "8 October 2026 (information cut-off)"],
  ["Prepared for", "Renewable Power International (RPI) — Executive Committee and Investment Committee"],
  ["Subject", "Capital Energy Holding Company, S.A. (tax ID A88514724) and Grupo Capital Energy"],
  ["Document type", "Open-source corporate, financial, ownership and asset intelligence report; version 2, incorporating the court orders published in the Registro Público Concursal (consulted 8 October 2026)"],
  ["Classification", "CONFIDENTIAL — internal RPI use only"],
  ["File name", FILENAME + ".docx"],
], [28, 72], { boldFirst: true }));
c.push(Spacer(300));
c.push(Callout("Important notice", [
  "This document is a research product built exclusively from open sources (company reports, regulator publications, official gazettes, counterparty press releases and specialised financial press). It does NOT constitute an audit, a legal opinion, a credit rating, a valuation or investment advice. The authors have not obtained the full set of annual accounts filed with the Spanish Mercantile Registry, nor the court file of the 2026 restructuring proceedings. All figures are reproduced as published by their source, with the source code shown in square brackets, and should be verified against primary documentation before any decision is taken.",
]));
c.push(new Paragraph({ children: [new PageBreak()] }));

// TOC
c.push(new Paragraph({ spacing: { after: 200 }, children: [run("Table of contents", { size: 30, bold: true, color: BLUE })] }));
c.push(new TableOfContents("Table of contents", { hyperlink: true, headingStyleRange: "1-2" }));
c.push(Note("Right-click the table and choose Update Field (or press F9) in Microsoft Word to refresh page numbers after opening."));
c.push(new Paragraph({ children: [new PageBreak()] }));

// ===== Executive summary =====
c.push(H1("Executive summary"));
c.push(PS("Capital Energy, founded in 2002 by Jesús Martín Buezas and headquartered in Pozuelo de Alarcón (Madrid), evolved from a renewable project developer with one of the largest early-stage pipelines in Iberia (historically quoted at 30-38 GW) into a vertically integrated platform covering development, construction management, operation and maintenance and, until 2022, electricity retail. Since 2023 the group has been in a sustained deleveraging and asset-rotation phase, selling most of its operating and ready-to-build wind assets to institutional buyers (Equitix, Verbund, Galerna Power/Equifax, Greening, Ingka) while retaining management and construction contracts.", "S01, S02, S22, S27"));
c.push(PS("The financial picture deteriorated materially in 2025. According to the company's own Sustainability Report 2025, reported operating income fell 75.4% to EUR 21.75 million, net turnover collapsed to EUR 2.30 million, net result swung to a loss of EUR 22.24 million and investment fell 67.3% to EUR 24.70 million. Gains on asset disposals (EUR 18.0 million) still represented 82.8% of reported operating income, confirming that the group's earnings depend on rotation rather than recurring generation or service revenue.", "S22"));
c.push(PS("On 20 July 2026 the Spanish energy regulator (CNMC) confirmed, on the basis of audited 2025 accounts dated 20 April 2026, that both the parent company and the consolidated group closed 2025 with negative net equity, attributed mainly to financial expense. The directors prepared the accounts on a going-concern basis, relying on future sales of stakes in renewable projects, and the auditor ratified that basis. Press reporting had already placed parent equity at approximately EUR -50 million at the end of 2023.", "S23, S28"));
c.push(PS("Corporate debt is dominated by two institutional lenders, Incus Capital (acting through Mast Investments/Gale Investments, Luxembourg) and Ontario Teachers' Pension Plan (OTPP). The company discloses EUR 190 million subscribed with them between 2020 and 2022 plus a new EUR 50 million tranche in 2025, with the main maturities extended to July 2027. Reported interest rates reach 11.5% on some instruments. The Registro Público Concursal (consulted 8 October 2026) shows that on 30 July 2026 Gale Luxembourg S.à r.l. (assignee of Mast) and 2520727 Ontario Limited (OTPP) petitioned the Commercial Section of the Madrid Court of First Instance, Plaza No. 18, for the appointment of a restructuring expert under articles 672 et seq. TRLC, stating total liabilities of EUR 392,473,202 at 31 December 2025 and their own claims of EUR 190 million and EUR 50 million of principal plus accrued interest (more than 50%). By Order 366/2026 of 31 July 2026 the court appointed Lexaudit Concursal S.L.P.; a complementary order of 11 September 2026 rejected the creditors' request that the appointment be kept confidential and ordered its publication, which took place on 22 September 2026. The expert's stated purpose is to assist in preparing a future restructuring plan and to issue the certificates and valuations required for its judicial homologation. No restructuring plan, debtor communication of negotiations or insolvency filing appears in the register at the cut-off date.", "S06, S22, S24, S28, S29, S41, S42"));
c.push(PS("Governance has shifted towards creditor oversight: three Alvarez & Marsal managing directors joined the board as independent directors in November 2025 at the creditors' request, replacing family and historical directors; the Spanish-language report records their subsequent resignation as reported by the press in October 2026. Headcount fell from 367 (2023) to 172 (2024) and 147 (2025), partly through the carve-out of Quantum (storage, data centres, hydrogen) in 2024.", "S03, S22, S24, S30"));
c.push(PS("Industrially, the group retains genuine capability: it completed Las Mareas I and II (100 MW, Aragón) in late 2025, had 236 MW under construction at year-end 2025, holds 2.43 GW with favourable environmental declarations and has exclusivity agreements with Equitix's hybridisation platform over roughly 1 GW. That platform is now backed by TCorp (Australia), COFIDES (up to EUR 150 million) and a EUR 500 million UniCredit project-finance facility, which de-risks the buyer side of the rotation strategy but does not inject capital into Capital Energy itself.", "S07, S08, S09, S22, S31, S32"));
c.push(Callout("Overall assessment at 8 October 2026", [
  "Financial risk: VERY HIGH. Going concern is conditional on executing asset sales at acceptable prices and on the outcome of a creditor-initiated court restructuring process over almost EUR 400 million, with a critical maturity wall in July 2027. Equity value is not quantifiable from public data and is potentially subordinated to creditor recovery. Industrial capability and the quality of the remaining pipeline are real but do not neutralise the balance-sheet problem.",
  "For RPI, Capital Energy is simultaneously (i) a potential source of distressed or forced-sale assets and development rights in wind, PV, hybridisation and storage, (ii) a counterparty whose creditworthiness must be treated as impaired in any contractual relationship, and (iii) a case study in the risks of pipeline-heavy, debt-funded development models under current Spanish price-capture conditions. Options are set out in Section 17.",
]));

// ===== Scorecard =====
c.push(H1("1. Evidence scorecard: what is proven and what is not"));
c.push(P("The table below separates findings by evidential quality. 'High' means the figure comes directly from a primary document (company report, regulator, official gazette or counterparty press release). 'Medium' means specialised press reporting that cites documents or sources but which has not been independently verified. 'Not evidenced' means no public source has been found."));
c.push(Tbl(["Question", "Finding", "Quality / interpretation"], [
  ["Legal parent", "Capital Energy Holding Company, S.A. (formerly Capital Energy Holco), tax ID A88514724, Pozuelo de Alarcón (Madrid)", "High — corporate website, CNMC, BORME [S01, S10, S23]"],
  ["Shareholders of parent", "Travis Investment Solution 47, S.à r.l. and Mast Investments, S.à r.l. (0.01%, transferred to Gale Investments on 1 Aug 2025)", "High — CNMC report July 2026 [S23]; ultimate beneficial owner of Travis not evidenced"],
  ["2025 operating income", "EUR 21.752 million (-75.4%)", "High — Sustainability Report 2025 [S22]; ESG definition, not IFRS revenue"],
  ["2025 net turnover", "EUR 2.298 million", "High [S22]"],
  ["2025 net result", "EUR -22.239 million", "High [S22]"],
  ["Net equity at 31 Dec 2025", "Negative at parent and consolidated level; amount redacted", "High — CNMC INF/DE/157/26 [S23]"],
  ["Headcount end-2025", "147", "High [S22]"],
  ["Corporate debt with Incus/OTPP", "EUR 190 million (2020-22) + EUR 50 million (2025); maturities to July 2027", "High for contractual amounts [S22]; outstanding principal not disclosed"],
  ["Total liabilities at 31 Dec 2025", "EUR 392,473,202 (non-current 360,799,729; current 31,673,473) as stated in the creditors' petition and reproduced in Court Order 366/2026", "High for the figure as stated by the creditors — court document [S41]; the court does not audit it"],
  ["Restructuring process", "Creditor petition registered 30 Jul 2026; Lexaudit Concursal S.L.P. appointed expert by Order 366/2026 of 31 Jul 2026; confidentiality refused and publication ordered 11 Sep 2026; published in RPC 22 Sep 2026; no plan, no debtor communication, no insolvency entry", "High — Registro Público Concursal, Section III [S41, S42]"],
  ["EBITDA 2024", "'Close to EUR 70 million' reported by press", "Medium-low — single press mention [S30]; not in company ESG tables; likely includes disposal gains"],
  ["Equitix acquisitions", "Seven assets since 2024, ~369 MW wind, 50% of 1 GW framework pipeline", "High — Equitix releases [S07, S08, S31]"],
  ["Own operating generation", "Not reconcilable; most operating MW sold with management retained", "Not evidenced"],
], [24, 42, 34], { size: 17 }));

// ===== 2 Scope =====
c.push(H1("2. Objective, scope and methodology"));
c.push(H2("2.1 Objective"));
c.push(P("The objective is to provide RPI's management with a rigorous, traceable and exhaustive view of Capital Energy's corporate structure, financial condition, debt, asset base, pipeline, governance, litigation and restructuring status, in order to support strategic decisions (asset acquisition opportunities, counterparty risk, competitive positioning and market intelligence)."));
c.push(H2("2.2 Source hierarchy"));
c.push(B([["Tier 1 — primary documents: ", { bold: true }], ["Capital Energy Sustainability Reports 2024 and 2025 (EINF), CNMC reports, BOE/BORME publications, Equitix, COFIDES and lender press releases, the company's corporate website."]]));
c.push(B([["Tier 2 — specialised financial press: ", { bold: true }], ["El Español/Invertia, elEconomista, Cinco Días, El Confidencial, Vozpópuli, Hoy Aragón, Economía Digital, Review Energy, Energías Renovables, OKDiario, with the specific article and date cited."]]));
c.push(B([["Tier 3 — commercial registries and aggregators: ", { bold: true }], ["used only for orientation (e.g., headcount of individual subsidiaries) and flagged as such."]]));
c.push(H2("2.3 Analytical conventions"));
c.push(B("Figures are shown in EUR million unless stated otherwise, with the thousands separator as a comma and three decimals where the source gives thousands of euros (e.g., EUR 21.752 million = EUR 21,752 thousand)."));
c.push(B("Capacity figures (MW developed, permitted, built, operated, owned) are NOT additive and are never summed across categories. Where sources disagree, both figures are shown and the discrepancy is recorded in Annex A."));
c.push(B("The company's 'operating income' ESG metric aggregates net turnover, gains on disposal of subsidiaries/assets and other income. It is not equivalent to IFRS consolidated revenue, nor to cash received from sales."));
c.push(B("No paid registry extracts, land registry notes or court files have been obtained. Statements about the restructuring process rely on press coverage and must be verified against the court record (Juzgado de lo Mercantil n.º 18 de Madrid) and the Registro Público Concursal."));
c.push(B("This English edition incorporates all findings of the Spanish 'Informe Financiero Reforzado' of 8 October 2026 and extends them with additional sources (S27-S40) listed in Annex C."));

// ===== 3 Identity =====
c.push(H1("3. Corporate identity, ownership and group perimeter"));
c.push(H2("3.1 Parent company and shareholders"));
c.push(PS("Capital Energy Holding Company, S.A. (tax ID A88514724) is the group parent. It was incorporated in 2019 by Capital Energy Global Assets, S.L., which at the time subscribed 100% of its shares, and is domiciled at Paseo del Club Deportivo 1, Building 13, 2nd floor, Pozuelo de Alarcón (Madrid). The corporate website refers to the entity as Capital Energy Holding Company, S.A.U.", "S01, S10, S11, S27"));
c.push(PS("The most recent official description of the shareholding is the CNMC report of 20 July 2026, which states that the parent's shareholders are Travis Investment Solution 47, S.à r.l. and Mast Investments, S.à r.l. (0.01%), and that Mast's shares passed to Gale Investments, S.à r.l. on 1 August 2025. Mast and Gale are the Luxembourg vehicles through which Incus Capital lends to the group; the 0.01% stake is consistent with a lender holding a nominal equity interest linked to its financing (e.g., for governance or security purposes). Press reporting consistently describes Jesús Martín Buezas as sole shareholder and chairman, which implies that Travis Investment Solution 47 is his holding vehicle; this inference is not documented by a public source and must be confirmed at the Mercantile Registry.", "S23, S28, S33"));
c.push(PS("In 2023 the company announced a share-capital reduction from EUR 12 million to EUR 0.5 million, creating an unavailable reserve without returning contributions to the sole shareholder. In isolation this is a balance-sheet restructuring, not evidence of value impairment; but read together with the negative equity at end-2023 reported by the press it points to a loss-absorption exercise.", "S10, S28"));
c.push(H2("3.2 Known group entities"));
c.push(Tbl(["Entity", "Observed role / relationship", "Caution"], [
  ["Capital Energy Holding Company, S.A.", "Group parent; tax ID A88514724; audited individual and consolidated accounts 2025 (audit report 20 Apr 2026)", "Negative equity at end-2025 (CNMC); outstanding debt not disclosed"],
  ["Travis Investment Solution 47, S.à r.l. (Luxembourg)", "Majority shareholder of the parent per CNMC", "Ultimate beneficial owner not evidenced publicly"],
  ["Mast Investments, S.à r.l. / Gale Investments, S.à r.l. (Luxembourg)", "Incus Capital lending vehicles; 0.01% shareholder; counterparties to the EUR 140 million (2021) and EUR 50 million (2025) corporate loans", "Gale is co-petitioner in the 2026 restructuring"],
  ["Green Capital Power, S.L. (tax ID B85945475)", "Historical development company and holder of permits (e.g., La Herrada, Cruz PV); contributed its shares in development SPVs to Green Capital Holding II in 2021", "Check whether direct or indirect subsidiary and perimeter of its liabilities"],
  ["Green Capital Holding II, S.à r.l.", "Luxembourg intermediate holding owning development SPVs (Green Capital Development I-XXXII and others)", "Possible pledge of shares in favour of lenders — to confirm"],
  ["Green Capital Development XXXII, S.L.U.", "SPV receiving the 64.16 MW Cruz PV plant (Fuenlabrada/Parla); economic-financial capacity NOT accredited by CNMC in July 2026", "Shows that transfers of permits within the group are being scrutinised"],
  ["Capital Energy Engineering, S.L.", "Operating/services company; aggregator data: 134 employees (2024)", "Do not add to group headcount without reconciliation"],
  ["Capital Energy Services, S.L. (tax ID B83410183)", "Historical services company; aggregator data: 16 employees (2024)", "Activity to be confirmed"],
  ["Capital Energy Parque Eólico Yepes, S.L.", "BORME June 2026: sole shareholder changed to Ingka Investments Renewable Energy Spain, S.L.", "Asset no longer attributable to Capital Energy"],
  ["Project SPVs sold to Equitix (Las Tadeas, La Herrada, Mareas I-II, El Castillar Energy, Joluga Energy, Canales Sur)", "Majority or 100% owned by Equitix platform; Capital Energy retains 10% in some and management contracts", "Project debt sits with the SPVs/Equitix, not with Capital Energy"],
  ["Capital Energy Quantum / Grupo Quantum (Quantum Next, Quantum Hydrogen, Box2Bit, Alkeymia)", "Carved out in 2024: advanced storage, sustainable data centres, green hydrogen/ammonia; corporate venturing stakes (Solum, Veltium)", "Separate perimeter; do not consolidate its debt (e.g., Box2Bit refinancing with Eiffel, Feb 2026) without evidence of guarantees"],
  ["Fundación Capital Energy", "Corporate foundation", "No financial relevance identified"],
], [27, 43, 30], { size: 17 }));
c.push(PS("The Yepes case is instructive: a BORME filing in June 2026 records that the sole shareholder of 'Capital Energy Parque Eólico Yepes, S.L.' became Ingka Investments Renewable Energy Spain, S.L. (the investment arm of the IKEA group's Ingka). The historical brand of an SPV therefore does not indicate current economic ownership, and any asset list built from SPV names must be re-verified entity by entity.", "S13"));
c.push(PS("Similarly, elEconomista reported in February 2026 that the chairman refinanced the Box2Bit data-centre business with Eiffel and obtained longer maturities. Box2Bit sits under Quantum Next, outside the Capital Energy consolidated perimeter as described in the Sustainability Report 2025; there is no public basis to aggregate that debt with Capital Energy's, but cross-guarantees from the chairman or from group companies cannot be excluded without the contracts.", "S16, S22"));

// ===== 4 History =====
c.push(H1("4. Corporate history and strategic evolution"));
c.push(Tbl(["Period", "Milestone", "Source"], [
  ["2002", "Company founded by Jesús Martín Buezas", "S27"],
  ["2003-2007", "Offshore wind permit applications (up to 2,300 MW); ~1,750 MW offshore ratified in 2007; entry into onshore wind, PV, CSP and biodiesel (2006)", "S27"],
  ["2007-2009", "International expansion: Romania, Poland (subsidiary 2008), India, Mexico, United States", "S27"],
  ["2009-2015", "Divestment of international assets to refocus on Spain", "S27"],
  ["2016-2019", "Entry into Portugal; adaptation to Spanish renewable auctions; >350 projects in development in Iberia by 2019; incorporation of Capital Energy Holding Company (2019)", "S11, S27"],
  ["2017-2018", "Partnership with Saudi Alfanar on 2017-auction wind capacity breaks down; ICC arbitration initiated (2018)", "S34"],
  ["2020", "Plan to become the first 100% renewable vertically integrated company; launch of electricity retailer; first Incus/OTPP financing agreements", "S22, S27"],
  ["2021", "EUR 140 million corporate loan (Incus/OTPP, four years); EUR 50 million bond fully subscribed by Eiffel (18 months); Banco Sabadell project finance of up to EUR 26 million (Buseco, 50 MW) and later EUR 21 million; EUR 165 million financing with MEAG/Munich Re; wins 620 MW (Jan 2021) and ~1,550 MW (Apr 2021) in MITECO auctions; first wind farm (Las Tadeas) inaugurated", "S15, S34, S35, S36"],
  ["2022", "Agreement with Shell on offshore wind in Spain and Portugal; sale of the retail business to Repsol; Alfanar arbitral award against Capital Energy (EUR 7.13 million plus costs); expansion of Incus/OTPP financing to EUR 190 million", "S22, S29, S34"],
  ["2023", "Share-capital reduction to EUR 0.5 million; >1,500 MW wind portfolio put up for sale; JV with Verbund commissions Loma de los Pinos (39 MW); year-end negative equity of ~EUR 50 million reported", "S10, S28, S30"],
  ["2024", "Divestment programme: Galerna Power/Equifax (two PV hybrid projects, EUR 74 million), Equitix (Mareas I-II, Las Tadeas, La Herrada), Greening (La Encantada), Verbund; carve-out of Quantum; renegotiation of BBVA (EUR 17.65 million), CIP and 63 suppliers (EUR 8.6 million); debt maturities pushed to 2026; Alfanar claims EUR 5.7 million in guarantees; Verbund pumped-storage alliance (830 MW)", "S02, S22, S28, S37"],
  ["2025", "Resignation of director Vicente Canosa (June); framework agreement with Equitix over ~1 GW (July); MITECO rejects 252 MW Bajo Aragón macro-project (July); 500 MW lose grid access in Aragón (Aug); new EUR 50 million tranche and maturities extended to July 2027; A&M directors join board (Nov); sale of 90% of El Castillar and Joluga (Oct-Dec); Verbund JV closed (Ayamonte Solar transfer); Ekian stake sold to Holfisa; Las Mareas I-II completed (100 MW)", "S06, S07, S22, S28, S30, S38"],
  ["2026", "Box2Bit refinanced with Eiffel (Feb); COFIDES commits up to EUR 150 million to Equitix platform (Mar); Canales Sur sold to Equitix (Apr); audited 2025 accounts show negative equity (Apr); Yepes SPV transferred to Ingka (Jun); UniCredit EUR 500 million financing for Equitix platform (Jun); CNMC report on going concern (20 Jul); OTPP/Gale petition for restructuring expert registered (30 Jul) and Lexaudit appointed by Order 366/2026 (31 Jul); complementary order refusing confidentiality (11 Sep); shareholders' meeting (Sep); publication in Registro Público Concursal (22 Sep); press coverage (6 Oct)", "S08, S09, S12, S13, S16, S23, S24, S32, S41, S42"],
], [10, 75, 15], { size: 17 }));

// ===== 5 Business model =====
c.push(H1("5. Business model and activity segments"));
c.push(P("Capital Energy presents itself as a vertically integrated renewable company. In practice, the group's current economic model can be decomposed into five activities with very different cash-flow profiles:"));
c.push(N([["Greenfield development and permitting. ", { bold: true }], ["The historical core: securing land, grid access, environmental declarations (DIA), prior administrative authorisation (AAP), construction authorisation (AAC) and public-utility declarations (DUP). Monetised mainly through sale of ready-to-build (RTB) SPVs. At end-2025 the company reported 21.9 GW of wind, solar and hybrid projects in development (475 or 650 projects depending on the section of the report), 6.5 GW of storage and ~7.7 GW of offshore wind in permitting (3.3 GW Spain, 4.4 GW Portugal). [S22]"]]));
c.push(N([["Construction management (EPCm) and owner's engineering. ", { bold: true }], ["Retained on assets sold to Equitix; the company reports more than EUR 560 million of contracts signed in recent years, including >EUR 380 million with turbine suppliers (Siemens Gamesa, Nordex, GE, Vestas). [S30]"]]));
c.push(N([["Operation and maintenance, asset management and technical management ", { bold: true }], ["of third-party-owned plants (Equitix platform, previously Verbund). This is the most plausible recurring revenue line, but its margin and contract duration are not disclosed. [S07, S22]"]]));
c.push(N([["Minority ownership of operating assets ", { bold: true }], ["(10% in Las Tadeas and La Herrada; co-ownership in El Castillar/Joluga/Canales Sur). Generation attributable to Capital Energy is therefore small and not disclosed. The company reports 91.05 MW 'in operation' in 2025 and 100 MW expected in 2026, figures that appear to refer to plants managed or completed rather than owned. [S22]"]]));
c.push(N([["Adjacent businesses ", { bold: true }], ["(storage, data centres, hydrogen/ammonia via Alkeymia, corporate venturing) transferred to Grupo Quantum in 2024, which creditors explicitly asked the chairman to abandon in 2025. The electricity retail business was sold to Repsol in 2022. [S22, S29]"]]));
c.push(P("The consequence is that the group's reported income is lumpy and transaction-driven: in 2022, 2024 and 2025 gains on disposals represented 71%, 88% and 83% of reported operating income respectively (Figure 1)."));

// ===== 6 Financials =====
c.push(H1("6. Financial performance 2021-2025"));
c.push(H2("6.1 Reconciled series as published by the company"));
c.push(PS("Source: Sustainability Reports 2024 and 2025, section 'Principal financial magnitudes', in EUR million. The 2025 report restates 2024 for net turnover, other income and fixed assets (see Annex A). The restated comparison is used below; the original 2024 figures are shown in Annex A for traceability.", "S02, S22"));
c.push(Tbl(["EUR million", "2021", "2022", "2023", "2024 (restated)", "2025", "Var. 25/24"], [
  ["Reported operating income (ESG definition)", "41.350", "99.404", "30.783", "88.518", "21.752", "-75.4%"],
  ["Net turnover", "36.492", "25.930", "12.585", "8.614", "2.298", "-73.3%"],
  ["Other operating income", "1.074", "2.436", "5.875", "1.698", "1.448", "-14.7%"],
  ["Gains on disposal of assets/subsidiaries", "3.784", "71.038", "12.323", "78.206", "18.006", "-77.0%"],
  ["Other results", "—", "—", "—", "0.801", "3.396", "n.m."],
  ["Economic value generated", "n.d.", "99.404", "30.783", "89.319", "25.148", "-71.8%"],
  ["Economic value distributed", "n.d.", "80.489", "67.178", "23.662", "19.927", "-15.8%"],
  ["  of which personnel expenses", "n.d.", "25.810", "11.866", "6.583", "8.288", "+25.9%"],
  ["  of which other operating expenses", "n.d.", "24.089", "26.275", "12.009", "5.546", "-53.8%"],
  ["  of which D&A and impairment", "n.d.", "12.332", "25.615", "3.152", "5.623", "+78.4%"],
  ["  of which supplies", "n.d.", "18.258", "3.422", "1.918", "0.470", "-75.5%"],
  ["Economic value retained", "n.d.", "19.568", "-41.609", "65.657", "5.221", "-92.0%"],
  ["Net result (Spain)", "n.d.", "n.d.", "n.d.", "20.199", "-24.506", "—"],
  ["Net result (Portugal)", "n.d.", "n.d.", "n.d.", "1.375", "2.267", "—"],
  ["Net result (total)", "-40.629", "3.914", "-62.166", "21.574", "-22.239", "-43.813"],
  ["Income tax expense", "n.d.", "n.d.", "n.d.", "14.725", "13.178", "—"],
  ["Total investment reported", "195.142", "60.518", "97.766", "75.522", "24.702", "-67.3%"],
  ["Fixed assets reported", "162.225", "201.757", "135.058", "134.881", "142.487", "+5.6%"],
], [34, 10, 10, 10, 13, 10, 13], { size: 16, numCols: [1, 2, 3, 4, 5, 6] }));
c.push(Note("n.d. = not disclosed in the source. 'Economic value generated' differs from 'operating income' in 2024 and 2025 by 0.801 and 3.396 respectively (the 'other results' line). The income tax expense of EUR 13.2 million in a loss-making year is anomalous and suggests either a tax charge on disposal gains at SPV level, derecognition of deferred tax assets, or both; this requires the audited accounts to explain."));
c.push(Figure("fig1_income.png", 520, 292));
c.push(Caption("Figure 1. Composition of reported income (economic value generated: net turnover, other income, disposal gains and other results), 2022-2025 (EUR million). Source: Sustainability Reports 2024 and 2025 [S02, S22]."));
c.push(H2("6.2 Quality of earnings"));
c.push(B([["Dependence on rotation. ", { bold: true }], ["Disposal gains of EUR 18.006 million were 82.8% of reported operating income in 2025 (88.4% in 2024). Net turnover plus other operating income amounted to only EUR 3.746 million in 2025. The company does not generate a recurring revenue base commensurate with its cost structure (personnel plus other operating expenses of EUR 13.834 million in 2025)."]]));
c.push(B([["Volatility of results. ", { bold: true }], ["Net result moved from -40.6 (2021) to +3.9 (2022), -62.2 (2023), +21.6 (2024) and -22.2 (2025). Annual profit is not a usable proxy for EBITDA or cash flow available for debt service (Figure 2)."]]));
c.push(B([["Financial expense is the driver of the 2025 loss. ", { bold: true }], ["The CNMC summary of the consolidated notes attributes the negative equity mainly to financial expense borne in 2025. With a reported 2023 average cost of debt of 8.31% and instruments up to 11.5%, and EUR 240 million of nominal corporate debt with Incus/OTPP alone, annual interest in the order of EUR 20-30 million is consistent with press estimates (one source cites approximately EUR 30 million per year in interest under one creditor arrangement) and with the swing in net result. [S23, S25, S29]"]]));
c.push(B([["EBITDA claim. ", { bold: true }], ["El Español reported 'EBITDA close to EUR 70 million' for 2024. Given that disposal gains were EUR 78.2 million in that year, this figure almost certainly includes gains on sales and should not be treated as recurring EBITDA. No audited EBITDA, CFADS, operating cash flow or net debt has been published. [S30]"]]));
c.push(B([["Investment contraction. ", { bold: true }], ["Reported investment fell from EUR 195 million (2021) to EUR 24.7 million (2025). This is consistent with capital preservation and with construction capex increasingly being funded at SPV level by Equitix rather than by Capital Energy."]]));
c.push(B([["Working capital. ", { bold: true }], ["The company reports a EUR 53.8 million improvement in working capital in 2025, after the press had reported a EUR 73 million working-capital deficit in 2024 corrected partly by the EUR 81.5 million Equitix sale. [S22, S28]"]]));
c.push(Figure("fig2_netresult.png", 520, 260));
c.push(Caption("Figure 2. Reported net result 2021-2025 (EUR million). Source: Sustainability Reports [S02, S22]."));
c.push(H2("6.3 Ratios that can be computed from public data"));
c.push(Tbl(["Indicator", "2024", "2025", "Interpretation"], [
  ["Disposal gains / operating income", "88.4%", "82.8%", "Very high dependence on rotation"],
  ["Net turnover / operating income", "9.7%", "10.6%", "Minimal ordinary revenue base"],
  ["Net result / operating income", "24.4%", "-102.2%", "Extreme volatility; 2025 loss exceeds total reported income"],
  ["Investment / operating income", "85.3%", "113.6%", "Investment exceeded income in 2025; does not imply self-financing"],
  ["Fixed assets / operating income", "1.52x", "6.55x", "Apparent capital intensity rises as income collapses"],
  ["Personnel + other opex / net turnover", "2.16x", "6.02x", "Cost base cannot be covered by ordinary revenue"],
  ["Alleged liabilities (392.47) / operating income", "n.a.", "18.0x", "Stress indicator, not an audited leverage ratio"],
  ["Incus+OTPP nominal debt (240) / operating income", "n.a.", "11.0x", "Scale comparison only"],
  ["Headcount productivity (operating income / employee, EUR k)", "515", "148", "Reflects income collapse more than efficiency"],
], [34, 11, 11, 44], { size: 17, numCols: [1, 2] }));
c.push(Note("2024 ratios use the restated net turnover of EUR 8.614 million. Debt/EBITDA, DSCR, ICR, FFO/debt and net debt are deliberately not computed: EBITDA, CFADS, full financial expense, free and restricted cash and consolidation detail are not public, and proxies would create false precision."));
c.push(Figure("fig5_ratios.png", 520, 244));
c.push(Caption("Figure 3. Income quality ratios, 2024 vs 2025. Source: own calculation on company data [S02, S22]."));

// ===== 7 Balance sheet and debt =====
c.push(H1("7. Balance sheet, equity, debt and liquidity"));
c.push(H2("7.1 Net equity"));
c.push(PS("Two independent data points establish the equity position. First, Hoy Aragón (citing El Confidencial) reported that the company closed 2023 with negative equity of approximately EUR 50 million. Second, the CNMC confirmed in July 2026 that the audited individual accounts of Capital Energy Holding Company, S.A. and the audited consolidated accounts of Grupo Capital Energy, both with audit reports dated 20 April 2026, show negative net equity at 31 December 2025; the amounts are redacted in the public version. The CNMC adds that the parent 'restored its equity balance after year-end', without figures. Under Spanish company law (Ley de Sociedades de Capital, art. 363.1.e), losses that reduce net equity below half of share capital are a cause for mandatory dissolution unless capital is increased or reduced sufficiently; the 2023 capital reduction to EUR 0.5 million and subsequent asset sales are consistent with managing that threshold.", "S23, S28"));
c.push(H2("7.2 Debt instruments identified"));
c.push(P("No consolidated gross or net debt figure is public. The table below compiles every financing instrument identified, with its status. Amounts are contractual or as reported, not necessarily outstanding."));
c.push(Tbl(["Date", "Instrument / lender", "Amount", "Terms reported", "Status / caution", "Source"], [
  ["2020-2022", "Corporate financing — Incus Capital (via Mast Investments) and OTPP", "EUR 190 million", "Includes EUR 140 million four-year loan announced 9 Jul 2021; interest not disclosed; press cites up to 11.5% and average 8.31% (2023)", "Maturities extended to 2026 (2024) and then July 2027 (2025); interest capitalisation and equity conversion rights reported", "S22, S25, S28, S35"],
  ["Mar 2021", "Bond fully subscribed by Eiffel Investment Group", "EUR 50 million", "18-month initial maturity", "Partly repaid with 2024 Galerna sale proceeds per press; residual unknown", "S15, S28"],
  ["Mar 2021", "Project finance — Banco Sabadell (Buseco wind farm, 50 MW, Asturias)", "up to EUR 26 million", "Two tranches (~22 + ~4); 16-18 years; PPA condition", "Project-level; ownership of Buseco today not verified", "S35"],
  ["2021", "Second project finance — Banco Sabadell", "EUR 21 million", "Project-level", "Asset not identified in this review", "S36"],
  ["2021", "Financing with MEAG / Munich Re", "EUR 165 million", "Reported by Bolsamanía/Europa Press", "Munich Re and Allianz listed among lenders in 2025 press; status unknown", "S28, S36"],
  ["2024", "BBVA loans renegotiated", "EUR 17.65 million", "Renegotiated 2024", "Maturity extended to July 2027 per 2025 report (BBVA and Banco Santander named)", "S22, S28"],
  ["2024", "Copenhagen Infrastructure Partners (CIP)", "n.d.", "New repayment schedule agreed", "Nature of CIP exposure (loan, deferred price, guarantee) not disclosed", "S28"],
  ["2024", "Supplier payment plans (63 suppliers)", "EUR 8.6 million", "6 months to 5 years", "Trade liabilities restructured", "S28"],
  ["2024", "Related-party agreement", "n.d.", "5-year collection periods", "Related-party receivables/payables to be examined", "S28"],
  ["Jul 2025", "New corporate tranche — Incus (Mast Investments)", "EUR 50 million", "Extends total term to July 2027", "Drawn amount not disclosed", "S06, S22"],
  ["Various", "Other lenders cited: Maif Rendement, Allianz, Eiffel, Munich Re", "n.d.", "—", "Instruments not identified", "S28"],
  ["Jul 2026", "Total liabilities at 31 Dec 2025 as stated in creditors' petition (page 3) and reproduced in Court Order 366/2026", "EUR 392,473,202 (non-current 360,799,729; current 31,673,473)", "Petitioners: 2520727 Ontario Limited (OTPP) — EUR 50 million principal plus accrued interest; Gale Luxembourg S.à r.l. (assignee of Mast) — EUR 190 million principal plus accrued interest; together >50% of liabilities", "Court document reproducing the creditors' figures; the court does not verify them; accrued interest not quantified", "S41"],
], [8, 22, 13, 21, 24, 12], { size: 15 }));
c.push(H2("7.3 Liquidity and maturity profile"));
c.push(B("The critical maturity is July 2027, when the extended Incus/OTPP, BBVA and Santander instruments fall due. Press reporting indicates that the company sought to renegotiate outside court before the creditors filed their petition. [S22, S24]"));
c.push(B("Cash generated from asset rotation over the twelve months to October 2026 is reported at approximately EUR 80 million. This is a press figure; it does not identify how much reached the parent after project debt, taxes, deferred payments and escrow. [S24]"));
c.push(B("Suppliers were owed about EUR 8.6 million in 2024-2025 under restructured plans, and Alfanar claimed EUR 5.7 million in guarantees in October 2024 after winning an ICC arbitration. [S28, S34]"));
c.push(B("The Sustainability Report 2025 reports a EUR 53.8 million improvement in working capital, but no cash balance, restricted cash, DSRA or covenant information. [S22]"));
c.push(Tbl(["Item required for a credit opinion", "2024", "2025", "2026 interim"], [
  ["Recourse bank debt (parent/holding level)", "Not obtained", "Not obtained", "Not obtained"],
  ["Non-recourse project debt in consolidated SPVs", "Not obtained", "Not obtained", "Not obtained"],
  ["Mezzanine / shareholder loans / PIK accrual", "Not obtained", "Not obtained", "Not obtained"],
  ["Free cash / restricted cash", "Not obtained", "Not obtained", "Not obtained"],
  ["Payables for investments and EPC contracts", "Not obtained", "Not obtained", "Not obtained"],
  ["Guarantees, bonds and letters of credit (incl. MITECO/REE access guarantees)", "Not obtained", "Not obtained", "Not obtained"],
  ["Amortisation schedule, covenants, waivers", "Not obtained", "Not obtained", "Not obtained"],
  ["Deferred consideration and earn-outs receivable from Equitix/Verbund/Greening/Ingka", "Not obtained", "Not obtained", "Not obtained"],
], [49, 17, 17, 17], { size: 17 }));
c.push(P("Until this reconciliation is built (net bank debt + mezzanine and related-party debt + contingent liabilities supported by the group − unrestricted cash, broken down by recourse to the parent, cross-guarantees, DSRA and cash-sweep restrictions), any Debt/EBITDA multiple or solvency rating for Capital Energy would be misleading."));

// ===== 8 Asset rotation =====
c.push(H1("8. Asset rotation, M&A and investment agreements"));
c.push(H2("8.1 Transaction log 2022-2026"));
c.push(Tbl(["Date", "Transaction", "Consideration / value reported", "Implication for Capital Energy", "Source"], [
  ["2022", "Sale of electricity retail business to Repsol", "n.d.", "Exit from supply; loss of a recurring but low-margin activity", "S29"],
  ["Jul 2023", "JV with Verbund commissions Loma de los Pinos (39 MW, Lebrija, Seville)", "n.d.", "Verbund-controlled; CE technical management", "S37"],
  ["Oct 2023", "Transfer to Verbund of packages including El Barroso (27.5 MW, Cádiz) and other stakes", "n.d.", "Capacity and counterparty to be reconciled contract by contract", "S02"],
  ["Jun 2024", "Sale to Galerna Power / Equifax Investment of two PV hybridisation + storage projects", "EUR 74 million; gain EUR 38.5 million", "Proceeds used to repay part of the Eiffel bond", "S28"],
  ["Jun-Jul 2024", "Sale to Equitix of 100% of Mareas I and II (100 MW, Mequinenza, Aragón), under construction", "Reported EUR 81.5 million for two wind projects; gain EUR 37 million", "CE retains construction management and O&M; corrected EUR 73 million working-capital deficit", "S02, S28"],
  ["Jul 2024", "Sale to Equitix of 90% of Las Tadeas (39.05 MW, Palencia) and La Herrada (~52 MW, Albacete)", "n.d.", "CE retains 10% and operational management", "S02, S07"],
  ["Dec 2024", "Transfer of La Encantada (8 MW PV, Cuenca) to Greening", "n.d.", "SPV identity to be confirmed", "S02"],
  ["Apr 2024", "Alliance with Verbund to develop 830 MW of pumped storage in Spain", "n.d.", "Development alliance; JV later closed (2025)", "S38"],
  ["Jun 2025", "Sale of stake in Ekian solar plant to Holfisa", "n.d.", "Minor divestment", "S22"],
  ["Jul 2025", "Framework agreement with Equitix: exclusivity over ~1 GW hybrid pipeline (seven wind farms, 350 MW, plus PV and BESS hybridisation)", "Press: EUR 650-1,000 million potential value including hybridisation", "Not cash received; value is contingent on permits, construction and hybridisation", "S06, S07, S30"],
  ["Oct-Nov 2025", "Sale of 90% of El Castillar (66.1 MW, Guadalajara) to Equitix; first deal under framework", "n.d.; joint El Castillar + Joluga investment EUR 123 million; COD Q1 2027", "CE co-owner and manager; Vestas turbines, Gestacur BoP, Garoc evacuation", "S22, S30"],
  ["Nov 2025", "Verbund JV closed after transfer of Ayamonte Solar (11.1 MWp)", "n.d.", "End of the Verbund relationship", "S22"],
  ["Dec 2025", "Sale of 90% of Joluga (22.5 MW, Navarre) to Equitix; completes fifth and sixth platform acquisitions", "n.d.", "Hybridisation potential 6 MW PV + 20 MW BESS", "S07, S22"],
  ["Mar 2026", "COFIDES commits up to EUR 150 million (FOCO fund) to Equitix's Spanish Hybridisation Platform", "EUR 150 million", "Investment in the buyer, not in Capital Energy", "S09"],
  ["Apr 2026", "Sale of majority of Canales Sur (91 MW, expandable to 120 MW, Palencia) to Equitix; seventh platform acquisition; Nordex turbines, Eiffage BoP", "n.d.; Spanish corporate page cites EUR 180 million investment for 120 MW; English page EUR 100.6 million for 91 MW", "Platform reaches 50% of the 1 GW framework pipeline", "S08, S17, S18"],
  ["Jun 2026", "Yepes wind SPV sole shareholder becomes Ingka Investments Renewable Energy Spain", "n.d.", "Date and price of transfer to be verified", "S13"],
  ["Jun 2026", "UniCredit provides EUR 500 million project financing to Equitix platform", "EUR 500 million", "Funds construction of assets bought from CE; secures the buyer's capacity to close remaining framework deals", "S32"],
], [9, 31, 20, 30, 10], { size: 15 }));
c.push(Figure("fig4_equitix.png", 520, 276));
c.push(Caption("Figure 4. Wind capacity transferred to the Equitix platform, 2024-2026 (MW). Source: Equitix and Capital Energy [S02, S07, S08, S22]."));
c.push(H2("8.2 Sale prices and value realised"));
c.push(P("Only two price data points are public: EUR 74 million for the Galerna/Equifax PV hybrid projects (gain EUR 38.5 million) and EUR 81.5 million for two wind projects sold to Equitix (gain EUR 37 million). Press has reported an aggregate 'EUR 310 million' for earlier transactions and EUR 700-1,000 million as the potential value of the 2025 framework; these are not comparable (one is enterprise value including assumed project debt and future capex, the other is contingent). Mechanically adding them would double count. The earlier 2023 divestment plan contemplated up to EUR 1,500 million of disposals, a figure that reflected the pipeline-based valuation environment of 2021-2022 rather than current market prices: the same press source notes that development-stage PV prices fell from ~EUR 250,000/MW (2022) to EUR 20,000-25,000/MW and wind from ~EUR 400,000/MW to EUR 150,000-200,000/MW, with more than 50 GW of solar projects for sale in Spain. [S28, S29, S30]"));
c.push(H2("8.3 The Equitix Spanish Hybridisation Platform (counterparty analysis)"));
c.push(P("Because the viability of Capital Energy's rotation strategy depends on one buyer, the buyer's capacity matters. Facts established from Equitix, COFIDES and UniCredit publications:"));
c.push(B("Seven assets acquired from Capital Energy since June 2024: Mareas I-II, Las Tadeas, La Herrada, El Castillar, Joluga and Canales Sur (approximately 369 MW of wind, plus hybridisation rights). The framework pipeline also names Terrer and Desma as remaining assets. [S07, S08]"));
c.push(B("50/50 partnership with NSW Treasury Corporation (TCorp, Australia) announced 31 July 2025; target of 1.4 GW of generation capacity by 2030. [S07]"));
c.push(B("COFIDES, through the EUR 2,000 million FOCO co-investment fund (NextGenerationEU), committed up to EUR 150 million on 17 March 2026, alongside Equitix and an Australian institutional investor; Ashurst advised Equitix. [S09, S39]"));
c.push(B("Platform metrics: 330 MW operational/under construction plus 200 MW in development (Dec 2025); approximately 200 MW operational, 220 MW under construction and ~1 GW pipeline (June 2026). [S07, S32]"));
c.push(B("EUR 500 million project financing from UniCredit announced 22 June 2026 to fund the next construction phase. [S32]"));
c.push(P("Implication: the buyer is well funded and has a stated appetite to complete the framework. However, Equitix buys at RTB or under-construction stage with its own financing, so Capital Energy's upside from the remaining ~500 MW of framework capacity depends on reaching RTB (permits, grid, land, turbine supply) on time, with limited negotiating leverage given its financial condition and Equitix's exclusivity. The 2026 creditor action adds a risk that framework assets become subject to creditor security or court-supervised sale."));

// ===== 9 Asset inventory =====
c.push(H1("9. Verifiable asset inventory"));
c.push(H2("9.1 Operating and under-construction assets with public documentation"));
c.push(P("The list below covers assets with public documentation; it does not represent all SPVs. 'Annual energy' is announced/expected output unless stated; it is not metered generation."));
c.push(Tbl(["Project / location", "Technology, MW", "Status at cut-off", "Economic ownership (documented)", "CE role", "Annual energy (indicative)"], [
  ["Las Tadeas / Palencia (CyL)", "Wind 39.05 MW + Las Tadeas Solar hybrid 46.2-47.6 MW (EUR 25 million, construction from summer 2025)", "Wind operating since 2021; PV under construction", "Equitix 90% / CE 10%", "Operational management; construction of hybrid", "~119-134 GWh (wind)"],
  ["La Herrada / Albacete (CLM)", "Wind ~51-52 MW", "Operating since July 2024", "Equitix 90% / CE 10%", "Operational management", "~130 GWh"],
  ["Mareas I and II / Mequinenza (Aragón)", "Wind 100 MW; 18 Nordex N163-5.X; EPC by GES; investment EUR 101-120 million", "Construction completed late 2025; operating authorisation end-2025", "Equitix 100%", "Construction manager; operator", "~290-300 GWh"],
  ["El Castillar / Guadalajara (CLM)", "Wind 66.1 MW; phase 2: 85 MW PV + 70 MW BESS (>221 MW total)", "Under construction; COD Q1 2027; Vestas turbines", "Equitix 90% / CE 10%", "Co-owner; construction, O&M", "n.v."],
  ["Joluga / Navarre", "Wind 22.5 MW; potential 6 MW PV + 20 MW BESS", "Under construction; COD Q1 2027", "Equitix 90% / CE 10%", "Co-owner; construction, O&M", "n.v."],
  ["Canales Sur / Palencia (CyL)", "Wind 91 MW (expandable to 120 MW); Nordex turbines; Eiffage BoP; PV + BESS hybrid in development", "Sold April 2026; construction (1,600 direct jobs at peak)", "Equitix majority", "Developer; construction manager", "~261-344 GWh depending on version"],
  ["Loma de los Pinos / Lebrija (Seville)", "Wind 39 MW", "Operating since July 2023", "Verbund (JV closed 2025)", "Historical technical management", "n.v."],
  ["El Barroso / Cádiz", "Wind 27.5 MW", "Operating", "Verbund", "Transitional technical management", "n.v."],
  ["Ayamonte Solar / Huelva", "PV 11.1 MWp", "Transferred Nov 2025", "Verbund", "None", "n.v."],
  ["La Encantada / Cuenca (CLM)", "PV 8 MW", "Operating (construction started June 2023)", "Greening (2024)", "None", "n.v."],
  ["Ekian solar plant", "PV, MW n.d.", "Operating", "Holfisa (stake sold June 2025)", "None", "n.v."],
  ["Yepes / Toledo (CLM)", "Wind, MW n.d.", "n.d.", "Ingka Investments (June 2026)", "To be confirmed", "n.v."],
  ["Buseco / Asturias", "Wind 50 MW; Sabadell PF up to EUR 26 million (2021)", "n.d.", "Not verified", "Not verified", "n.v."],
  ["Cruz PV / Fuenlabrada-Parla (Madrid)", "PV 64.16 MW", "Permit transfer GCP → GCD XXXII requested June 2026; CNMC did not accredit financial capacity of new holder", "Capital Energy group", "Developer", "n.v."],
  ["Terrer, Desma", "Wind, MW n.d.; hybrid", "Framework pipeline; sale not proven", "Capital Energy group", "Developer", "n.v."],
], [17, 21, 18, 15, 14, 15], { size: 15 }));
c.push(Note("n.v. = not verified. CyL = Castilla y León; CLM = Castilla-La Mancha. Mareas investment is reported as EUR 101 million in the Sustainability Report 2025 and 'about EUR 120 million' plus EUR 50 million of lifetime operating investment by El Español."));
c.push(H2("9.2 Design discrepancy: Canales Sur"));
c.push(PS("Capital Energy's Spanish corporate information describes Canales Sur as up to 120 MW with EUR 180 million of investment, while the English page gives 91 MW and ~EUR 100.61 million; Equitix (April 2026) confirms 91 MW with potential expansion to 120 MW. This report adopts 91 MW as acquired scope and 120 MW as expansion potential, and does not assume EUR 180 million as the capex of the 91 MW asset.", "S08, S17, S18"));
c.push(H2("9.3 Attributable generation and price capture"));
c.push(P("Mechanically summing expected output of plants that are now majority-owned by third parties does not yield Capital Energy's attributable generation. Computing it requires, per installation and month: net metered energy at the boundary (MWh), economic percentage, closing date of each sale, PPA/merchant structure, nodal capture price, curtailment, imbalance costs and whether operation is on behalf of third parties. The company reports 91.05 MW 'in operation' in 2025 and expects 100 MW in 2026; given that Las Tadeas, La Herrada and Mareas are 90-100% Equitix-owned, attributable owned capacity is likely below 20 MW. Public information does not allow consolidation of own generation to September 2026."));
c.push(H2("9.4 Permitting pipeline and maturity"));
c.push(PS("Milestones reported for 2024: 3 projects with DIA (>50 MW), 7 with AAP (~170 MW), 15 with AAC (~800 MW) and 4 with DUP (>240 MW). Q1 2025: 1 DIA (23 MW), 1 AAP (24 MW), 5 AAC (210 MW), 2 DUP (150 MW). Full-year 2025: 528 MW with DUP resolved, 408 MW of new AAC, 49 MW of AAP, 55 MW with favourable DIA; cumulative 2.43 GW with favourable DIA; 236.2 MW under construction at year-end 2025 and 780 MW expected to start construction in 2026. Advanced-stage projects are given as 2.5 GW in one section and 3.07 GW in another. Permit categories overlap per project and must not be added.", "S19, S22"));
c.push(PS("Pipeline attrition is material: MITECO definitively rejected the Bajo Aragón wind macro-project (Arlo, Argestes, Céfiro, Paucali; reduced from 84 to 42 turbines, 252 MW) in July 2025 on environmental grounds (Bonelli's eagle, Natura 2000), a project linked to Alkeymia's EUR 700 million green hydrogen plant in Caspe; and El Español reported in August 2025 that Capital Energy lost 500 MW of wind in Aragón through expiry of grid-access rights. The company's historical references to 30-38 GW of gross pipeline (8.7 GW with grid access in 2021) are not financeable net capacity.", "S28, S35, S40"));
c.push(PS("Storage and offshore: the company plans to permit more than 1,000 MW / 4 GWh of batteries in 2026, mainly hybridised, and reports ~7.7 GW of offshore wind in permitting (3.3 GW Spain, 4.4 GW Portugal). These are early-stage positions with no evidence of grid access or financing.", "S22"));

// ===== 10 Workforce and governance =====
c.push(H1("10. Workforce, organisation and governance"));
c.push(H2("10.1 Headcount"));
c.push(PS("Group headcount at year-end: 355 (2022), 367 (2023), 172 (2024; 91 men, 81 women; 97.1% permanent contracts) and 147 (2025). The 2024 drop reflects both the carve-out of Quantum and workforce reductions, particularly in development and construction, reported by the press; the company has not published a bridge of hires, exits and transfers. The ~360 employees still shown on the corporate website are a historical figure. Aggregator data suggesting 134 employees at Capital Energy Engineering, S.L. and 16 at Capital Energy Services, S.L. (2024) should not be added to the group figure.", "S03, S20, S21, S22, S27, S30"));
c.push(Figure("fig3_headcount.png", 520, 244));
c.push(Caption("Figure 5. Group headcount at year-end, 2022-2025. Source: Sustainability Reports [S03, S22]."));
c.push(H2("10.2 Board of directors and control"));
c.push(Tbl(["Date", "Governance event", "Source"], [
  ["Late June 2025", "Resignation of Vicente Canosa, long-serving director with private-equity background, officially for personal reasons", "S28"],
  ["Aug-Sep 2025", "Incus and OTPP reportedly engaged Gómez-Acebo & Pombo to prepare a capital restructuring; Capital Energy engaged Cuatrecasas. Creditors demanded independent directors with power to block new investments and the abandonment of Quantum Hydrogen and Box2Bit", "S28, S29"],
  ["Nov 2025", "Three Alvarez & Marsal managing directors join as independent directors: Yago Fernández (Restructuring), Pablo Blanco (Turnaround & Restructuring) and Manuel Cortés (Valuation Services), with a mandate to strengthen financial control and oversee the adjustment plan agreed with creditors. Gloria Martín Buezas (sister of the founder) and Pablo Mañueco (Afi) leave the board", "S30"],
  ["Sep 2026", "Annual general meeting held (per shareholders' page); resolutions not public", "S12"],
  ["30-31 Jul 2026", "Creditors (Gale/Incus and OTPP) petition the court for a restructuring expert; Lexaudit Concursal S.L.P. appointed by Order 366/2026", "S41"],
  ["11 Sep 2026", "Court rejects the creditors' request that the appointment be kept confidential and orders publication in the RPC; the petition is described as untimely and without legal basis", "S42"],
  ["Oct 2026", "Press reports the recent resignation of the three A&M independent directors; the exact date relative to the July petition is not established", "S24"],
], [14, 72, 14], { size: 17 }));
c.push(P("The court record changes the reading of the sequence: the creditors went to court at the end of July 2026, only ten days after the CNMC report and before the September shareholders' meeting, and asked for the appointment to remain confidential. The consensual stabilisation plan agreed in late 2025 had therefore already broken down by mid-2026, and the A&M directors' resignation (reported in October) most likely followed, rather than preceded, the court petition. Minutes, dates and formal reasons should be obtained from the Mercantile Registry and the company."));
c.push(H2("10.3 Advisers identified"));
c.push(B("Creditors (Incus/OTPP): Gómez-Acebo & Pombo (legal). Company: Cuatrecasas (legal). Court-appointed restructuring expert: Lexaudit. Equitix: Ashurst (COFIDES co-investment). [S28, S24, S39]"));

// ===== 11 Litigation =====
c.push(H1("11. Litigation, claims and contingencies"));
c.push(Tbl(["Matter", "Facts established", "Exposure / status", "Source"], [
  ["Alfanar (Saudi Arabia) — ICC arbitration", "Partnership on 720 MW of 2017-auction wind broke down; arbitration from 2018 in France; award ordered Capital Energy to repay EUR 7.13 million plus interest, >EUR 700k legal costs, >EUR 226k ICC costs, and 75% of any auction guarantees collected by the administration; Capital Energy challenged the award in French courts (2022)", "In Oct 2024 Alfanar claimed EUR 5.7 million in guarantees over project execution problems; current status unknown", "S28, S34"],
  ["Environmental refusals and judicial suspensions", "Several projects lost after negative DIA or court-ordered halts; Bajo Aragón 252 MW rejected by MITECO (BOE, July 2025)", "Write-offs of development costs; loss of access guarantees", "S28, S29"],
  ["Grid-access expiries", "500 MW of wind in Aragón lost through expiry of access rights (Aug 2025)", "Forfeiture of guarantees posted with the administration possible", "S40"],
  ["Supplier arrears", "EUR 8.6 million with 63 suppliers under payment plans (2024)", "Trade credit risk; potential for individual claims", "S28"],
  ["Restructuring process (creditor petition)", "See Section 13", "Court-supervised negotiation; possible cram-down", "S24"],
  ["Retained SPA obligations", "Warranties, indemnities, construction completion and performance guarantees on assets sold to Equitix, Verbund, Greening, Ingka", "Not quantified; potentially material given CE's construction-manager role", "Analytical"],
], [20, 42, 26, 12], { size: 16 }));

// ===== 12 Going concern =====
c.push(H1("12. Going concern and the CNMC report of July 2026"));
c.push(PS("CNMC report INF/DE/157/26 (PFot-062), issued by the Regulatory Supervision Chamber on 20 July 2026 at the request of the Directorate-General for Energy Policy and Mines (1 July 2026), assessed the transfer of the authorisations for the Cruz PV plant (64.16 MW, Fuenlabrada and Parla, Madrid) from Green Capital Power, S.L. to Green Capital Development XXXII, S.L.U., requested on 17 June 2026. In assessing the economic-financial capacity of the future holder, the CNMC reviewed the group's accounts and made the following findings:", "S23"));
c.push(B("The audited 2025 accounts of Capital Energy Holding Company, S.A. show negative equity at year-end (figures redacted); the company states it restored the equity balance after year-end, without supporting figures."));
c.push(B("The audited consolidated accounts of Grupo Capital Energy show negative net equity at 31 December 2025, attributed mainly to financial expense; the notes state that the group continued rotating assets before the accounts were prepared, increasing results and offsetting part of the financial impact."));
c.push(B("The directors prepared the accounts on a going-concern basis because they expect sales of stakes in renewable projects to fund the group's obligations, describing cash flows as 'razonablemente asegurados' for the coming years; the audit report (20 April 2026) ratified that basis."));
c.push(B("GCD XXXII's own economic-financial capacity was not accredited because its audited 2025 accounts and registry deposit were not provided. The CNMC accepted its legal and technical capacity."));
c.push(P("Analytical reading: an unqualified going-concern basis means the auditor considered the directors' plan (future disposals) credible with the evidence available in April 2026. It does not remove liquidity, refinancing or execution risk, and it predates the creditors' court petition of September 2026, which is a subsequent event that an auditor would weigh differently. The CNMC's refusal to accredit the SPV's capacity is a practical obstacle: permit transfers between group companies, which are routine in asset-rotation strategies, will be scrutinised on financial grounds, slowing the path to RTB."));

// ===== 13 Restructuring =====
c.push(H1("13. The 2026 restructuring process"));
c.push(H2("13.1 Facts established from the Registro Público Concursal"));
c.push(PS("The Registro Público Concursal (Section III, pre-insolvency publicity) was consulted on 8 October 2026 for tax ID A88514724. It contains one entry for Capital Energy Holding Company, S.A. (CEHC): 'Auto de nombramiento de experto y su identidad', published on 22 September 2026, with a 13-page attachment ('Mercantil 18 632-2026.pdf') comprising Court Order 366/2026 of 31 July 2026, the LexNET notification of the same date and a complementary order of 11 September 2026. There are no entries in Section I (insolvency edicts) or Section II (registry publicity), and searches by name for 'Capital Energy' and 'Green Capital' return no other group entity. The register's reference to procedure '632/2023' is a data-entry error: the orders themselves cite procedure 632/2026, NIG 28.079.47.1-2026/0011833.", "S41, S42"));
c.push(Tbl(["Element", "Content of the court record", "Analytical reading"], [
  ["Court and judge", "Sección de lo Mercantil del Tribunal de Instancia de Madrid, Plaza n.º 18 (C/ Gran Vía 52); Judge Lucía Martínez Orejas; Letrada de la Administración de Justicia Adela Moreno Blanco", "Same court as reported by the press, under the new nomenclature of Organic Law 1/2025"],
  ["Procedure", "'Comunicación apertura de negociaciones 632/2026' — class: appointment of restructuring expert; registered by DIOR of 30 July 2026", "The label is the court's filing class; the order itself states that the petition is independent of, and not preceded by, a debtor's communication of negotiations"],
  ["Petitioners", "Gale Luxembourg, S.à r.l. (procurador Ana Tartiere Lorenzo) and 2520727 Ontario Limited (procurador Mariano Cristóbal López)", "Gale is the assignee of Mast Investments (Incus Capital); 2520727 Ontario Limited is the OTPP vehicle"],
  ["Legal basis", "Articles 672 et seq. TRLC: appointment at the request of creditors representing more than 50% of the liabilities that could be affected by the plan, who expressly assume the expert's fees", "The judge confirms that a creditor petition may precede the plan and be unconnected to any debtor communication, citing her own ruling of 23 July 2024 and an order of Madrid Commercial Court No. 5 of 4 May 2023"],
  ["Liabilities stated by petitioners", "Total liabilities of CEHC at 31 December 2025: EUR 392,473,202 (non-current EUR 360,799,729; current EUR 31,673,473) (petition, page 3)", "First documentary confirmation of the press figure; it is the creditors' statement, taken from the debtor's accounts, not a court finding"],
  ["Claims of petitioners", "Gale: long-term debt under the Financing Agreement, EUR 190,000,000 principal plus accrued interest; Ontario: EUR 50,000,000 principal plus accrued interest (petition, page 32)", "Confirms the EUR 240 million nominal and the >50% threshold; accrued interest (including capitalised interest) is not quantified"],
  ["Expert appointed", "Lexaudit Concursal S.L.P.; professional liability insurance with Axa Seguros Generales; the court notes its extensive track record as insolvency administrator", "Appointment is mandatory for the judge once the requirements are met (art. 674 TRLC); challengeable only by insolvency incident (art. 677) or substitution (art. 678)"],
  ["Stated purpose of the appointment", "'To assist the parties in preparing the future restructuring plan and to issue the documents required for its homologation under the TRLC (among others, certificates of compliance with majorities and valuations of security and of the debtor company as a going concern)'", "The creditors are preparing a plan for judicial homologation; the reference to valuations of collateral and of the company as a going concern is the toolkit for a plan that may be imposed on dissenting classes and on the shareholder (arts. 639 and 640 TRLC)"],
  ["Confidentiality", "The creditors asked for the appointment to be kept confidential; by order of 11 September 2026 the judge found the request untimely and without legal basis, completed the operative part and ordered publication in the RPC", "Explains the two-month gap between the appointment and its publication (22 Sep) and press coverage (6 Oct); indicates the creditors sought to negotiate discreetly"],
  ["What is NOT in the register", "No debtor communication of opening of negotiations (art. 585 TRLC), no restructuring plan, no homologation request, no insolvency (concurso) declaration, no entries for any subsidiary", "No statutory standstill protecting the debtor from enforcement is evidenced; no insolvency has been declared"],
], [18, 44, 38], { size: 16 }));
c.push(H2("13.2 Reconciliation with press reporting"));
c.push(Tbl(["Item", "Press (elEconomista, 6 Oct 2026)", "Court record", "Treatment"], [
  ["Timing of the petition", "Reported in late September / early October as recent news", "Petition registered 30 July 2026; order 31 July 2026; publication 22 September 2026", "Use the court dates; the process is two months older than the press implied"],
  ["Nature of the proceeding", "'Request to restructure almost EUR 400 million'; judge 'opened negotiation'", "Appointment of a restructuring expert at creditors' request; no negotiation period formally opened by the court", "A creditor-led pre-insolvency step, not a court-opened negotiation; the plan, if any, is yet to be filed"],
  ["Liabilities", "EUR 392.47 million", "EUR 392,473,202 at 31 Dec 2025, as stated by the creditors", "Confirmed as the creditors' figure"],
  ["Creditors' claims", "OTPP EUR 50 million; Gale/Incus EUR 190 million", "Identical, plus accrued interest", "Confirmed"],
  ["Expert", "Lexaudit", "Lexaudit Concursal S.L.P.", "Confirmed"],
  ["Cash from disposals (EUR 80 million) and A&M resignations", "Reported", "Not in the court record", "Remain press-sourced"],
], [20, 27, 30, 23], { size: 16 }));
c.push(H2("13.3 Legal framework and what to expect"));
c.push(P("Under the Spanish Insolvency Act as amended by Law 16/2022 (transposing EU Directive 2019/1023), a restructuring plan can be proposed by the debtor or by creditors, and can be judicially homologated and extended to dissenting creditors and classes (cross-class cram-down) if approved by the required majorities (generally two-thirds of liabilities per class, 75% for secured classes) and if it satisfies the best-interest-of-creditors test. A restructuring expert may be appointed at the request of creditors representing more than 50% of liabilities, which matches the reported position of OTPP and Incus. Shareholders can be affected by a homologated plan (debt-for-equity swaps, capital reductions) without their consent where the company is insolvent or imminently insolvent. The combination of (i) negative equity, (ii) creditors with more than 50% of liabilities, (iii) conversion rights reportedly already embedded in the loan agreements, (iv) an expert mandate that expressly covers the valuations required for homologation of a plan not approved by all classes and (v) the departure of creditor-nominated directors makes a creditor-led plan involving a change of control a plausible outcome, though not the only one. Because no debtor communication under article 585 TRLC appears in the register, the company does not currently enjoy the statutory suspension of enforcement that such a communication provides; the creditors' own petition and the expert's involvement are, for now, the only framework."));
c.push(P("The rigorous formulation at the cut-off is therefore: a restructuring expert appointed on 31 July 2026 at the request of creditors holding more than 50% of EUR 392.5 million of stated liabilities, with a mandate to assist in preparing a plan for homologation; no plan filed, no debtor communication, no insolvency declared. 'Declared insolvency', 'definitive insolvency' or 'court-opened negotiation' must not be asserted."));

// ===== 14 Risks =====
c.push(H1("14. Risk matrix"));
c.push(Tbl(["Risk", "Assessment", "Evidence / work required"], [
  ["Liquidity and July 2027 refinancing", "VERY HIGH", "Debt by counterparty; 13-week cash bridge; covenant headroom; outcome of court process"],
  ["Loss of control / creditor-led plan", "HIGH", "Loan conversion clauses; class composition; expert's valuations of collateral and of the company as a going concern (expressly within Lexaudit's mandate); shareholder position in any plan"],
  ["Quality of earnings", "HIGH", "Separate disposal gains from accrued margins and recurring EBITDA; audited P&L"],
  ["Counterparty concentration (Equitix)", "MEDIUM-HIGH", "Framework terms, exclusivity, pricing mechanism, earn-outs, performance guarantees; Equitix's own funding is strong (TCorp, COFIDES, UniCredit)"],
  ["Consolidation perimeter", "HIGH", "Separate Quantum, sold SPVs, Luxembourg holdings and minority stakes; identify cross-guarantees"],
  ["Permitting and COD timing", "HIGH", "DIA/AAP/AAC/DUP per project; grid-access expiry dates; CNMC scrutiny of intra-group transfers"],
  ["Merchant exposure, cannibalisation and BESS economics", "MEDIUM-HIGH", "Capture prices of assets under construction; hybridisation capex; curtailment"],
  ["Retained obligations after sales", "HIGH (potential)", "SPA warranties, indemnities, construction completion guarantees, EPCm performance"],
  ["Litigation (Alfanar and others)", "MEDIUM", "Status of award enforcement and guarantee claims"],
  ["Key-person and governance", "HIGH", "Founder as sole shareholder and chairman; independent directors resigned; creditor demands on strategy"],
  ["Reputational / commercial", "MEDIUM", "Supplier arrears; local-community commitments (Proyecto Territorios); turbine supplier relationships"],
], [30, 16, 54], { size: 17 }));

// ===== 15 Scenarios =====
c.push(H1("15. Scenarios"));
c.push(Tbl(["Scenario", "Observable conditions", "Financial consequence", "Signals to monitor"], [
  ["Stabilisation", "Sufficient sale closings and earn-outs; extension beyond 2027; cost reduction; capex discipline", "Liquidity improves; continuity; lower upside from accelerated sales", "Closing of Terrer/Desma and other framework assets; withdrawal of court petition; new standstill"],
  ["Consensual restructuring", "Standstill; extension; partial capitalisation or subordinated debt; tighter covenants and reinforced creditor control", "Avoids disorderly enforcement; probable dilution or creditor control; operating restrictions", "Term sheet; shareholder consent; homologation request filed jointly"],
  ["Accelerated asset sale", "Rotation of mature assets at discounts; cash sweep", "Immediate liquidity; erosion of residual value and future service income", "Sales below previous price benchmarks; assets outside the Equitix framework marketed"],
  ["Non-consensual creditor plan", "Creditor proposal and judicial homologation with cross-class cram-down", "Change of control; haircuts/extensions; management replacement", "Plan filed by OTPP/Incus; class formation; challenge by shareholder"],
  ["Deterioration", "Permit/sale delays; insufficient cash; defaults", "Enforcement of security; litigation; insolvency filing", "Missed payments; supplier claims; expert's negative report; concurso request"],
], [16, 28, 28, 28], { size: 16 }));
c.push(P("These scenarios are a monitoring framework, not forecasts or probabilities. The decisive variable is not gross pipeline volume but the free cash obtainable before maturities after project debt, taxes, construction costs, deferred payments, guarantees and cash sweeps."));

// ===== 16 Diagnosis =====
c.push(H1("16. Financial diagnosis"));
c.push(Tbl(["Dimension", "Assessment", "Basis"], [
  ["Recurring profitability", "Weak / not demonstrated", "Net turnover EUR 2.298 million and net loss EUR 22.239 million in 2025"],
  ["Income quality", "Low", "82.8% of 2025 income from disposal gains"],
  ["Liquidity", "High stress", "Dependence on disposals and refinancing; maturity wall July 2027; creditor court action"],
  ["Equity solvency", "Impaired", "Negative equity at parent and group at end-2025 confirmed by CNMC; ~EUR -50 million at end-2023 per press"],
  ["Leverage", "Very high / not precisely measurable", "Alleged liabilities EUR 392.47 million; EBITDA and net debt not published"],
  ["Governance", "In transition / contested", "Creditor-nominated directors appointed and resigned; court process"],
  ["Industrial capability", "Proven", "Completed Mareas (100 MW), 236 MW under construction, EPCm and O&M for Equitix; does not offset financial risk"],
  ["Portfolio value", "Potential, not a valuation", "2.43 GW with DIA; 1 GW Equitix framework; value depends on permits, grid, capex, timing and discounts"],
], [22, 26, 52], { size: 17 }));

// ===== 17 Implications for RPI =====
c.push(H1("17. Implications and options for RPI"));
c.push(P("The following observations translate the findings into RPI's context as an owner-operator of hydro, wind and PV assets in Spain and Portugal. They are framed as options for the Executive Committee, not recommendations."));
c.push(H2("17.1 Opportunity set"));
c.push(B([["Secondary acquisition of development rights. ", { bold: true }], ["Assets outside the Equitix framework (which covers ~1 GW with exclusivity) may become available through creditor-driven sales: RTB or near-RTB wind and PV projects, hybridisation and BESS positions, and the ~2.4 GW with favourable DIA. The CNMC's scrutiny of intra-group transfers and the court process could delay or complicate title transfer, which favours buyers with patience and regulatory expertise."]]));
c.push(B([["Operating minority stakes. ", { bold: true }], ["Capital Energy's 10% stakes in Las Tadeas, La Herrada, El Castillar, Joluga and Canales Sur may be sold to raise cash; Equitix likely holds pre-emption rights, which limits third-party access."]]));
c.push(B([["Services and personnel. ", { bold: true }], ["Experienced development, permitting and construction teams (147 employees at end-2025, down from 367) are being reduced; targeted recruitment is possible."]]));
c.push(B([["Pumped storage and offshore positions. ", { bold: true }], ["The 830 MW pumped-storage alliance with Verbund (2024) and ~7.7 GW of offshore permitting are early-stage positions that may be abandoned or sold cheaply; RPI's hydro expertise is relevant to the former, subject to a realistic view of permitting timelines."]]));
c.push(H2("17.2 Risk management"));
c.push(B("Treat Capital Energy and its subsidiaries as impaired counterparties in any PPA, O&M, EPC, land or grid-sharing arrangement: require parent guarantees from the Equitix SPV where applicable, escrow or bank guarantees, and change-of-control clauses."));
c.push(B("In any acquisition from the group, structure payments with closing conditions tied to clean title, permit validity, grid-access status and absence of creditor security; verify whether SPV shares are pledged to Incus/OTPP or other lenders; obtain the restructuring expert's consent where required."));
c.push(B("Monitor the Registro Público Concursal, BORME and the Madrid Commercial Court No. 18 for the appointment order, any standstill, plan filing or homologation, and for enforcement actions."));
c.push(H2("17.3 Strategic lessons for RPI's own model"));
c.push(B("Pipeline-heavy developers funded with 8-11.5% corporate debt are structurally exposed when development-asset prices fall by 80-90% (PV) and 50-60% (wind), as occurred between 2022 and 2025. RPI's owner-operator model with contracted or hedged generation and project-level financing is better aligned with current market conditions, but hybridisation and storage additions should be sized against capture prices, not gross pipeline."));
c.push(B("Rotation to a single institutional buyer with exclusivity reduces execution risk but caps price; RPI's platform consolidation discussions should preserve competitive tension among buyers."));
c.push(B("Grid-access deadlines and environmental permitting are the dominant attrition factors (252 MW rejected, 500 MW lost in Aragón in 2025 alone); portfolio planning should discount early-stage MW accordingly."));

// ===== 18 Conclusion =====
c.push(H1("18. Investment conclusion"));
c.push(PS("The evidence gathered since the first version of this review has hardened the conclusion. Capital Energy closed 2025 with a 75.4% fall in reported operating income, a net loss of EUR 22.2 million, investment down 67.3% and negative equity at parent and group level. On 31 July 2026, at the request of creditors holding more than half of EUR 392.5 million of stated liabilities, the court appointed a restructuring expert whose mandate is to prepare a plan for homologation, including the valuations needed to impose it on dissenting classes; the critical maturity remains July 2027, and the independent directors the creditors had installed have since resigned.", "S22, S23, S24, S41, S42"));
c.push(P("The group retains assets and capabilities with monetisation potential, a well-funded strategic buyer (Equitix, backed by TCorp, COFIDES and UniCredit) and industrial experience. But recoverable value for shareholders and creditors depends on sale prices and timing, ranking of security, capitalised interest, SPV-level debt, construction obligations and the ability to retain service margins. The company should not be valued on gross pipeline MW nor with listed-utility multiples."));
c.push(Callout("Qualitative rating at cut-off", [
  "Financial risk: VERY HIGH. Going concern: conditional on asset rotation, refinancing and the outcome of court-supervised negotiation. Equity value: not quantifiable and potentially subordinated to creditor recovery. This does not equate to liquidation or definitive insolvency, but it clearly exceeds the previous 'unquantifiable risk' level.",
]));

// ===== 19 Due diligence =====
c.push(H1("19. Priority due-diligence package"));
c.push(P("For an investor-grade credit or valuation opinion, or before any transaction with the group, the following should be obtained:"));
c.push(N2("Mercantile Registry extracts of the parent (sheet M-708708) and all subsidiaries; ownership chart at 30 September 2026; changes 2024-2026; identification of the ultimate beneficial owner of Travis Investment Solution 47, S.à r.l."));
c.push(N2("Audited consolidated accounts and notes 2022-2025, individual accounts of the parent, operating companies and principal SPVs; audit reports, qualifications and emphasis-of-matter paragraphs; reconciliation between the 2024 EINF and the restated comparatives in 2025."));
c.push(N2("Contractual debt schedule at 30 September 2026: principal, PIK/capitalised interest, cash interest paid, maturities, security, ranking, covenants, events of default and creditor per instrument; conversion/equity rights of Incus and OTPP; exposure to MEAG/Munich Re, Allianz, Maif, Eiffel, BBVA, Santander, Sabadell and CIP."));
c.push(N2("Court file 632/2026: the creditors' petition of 30 July 2026 (including page 3 liabilities table and page 32 claims schedule), Lexaudit's acceptance and fee proposal, any subsequent filings (debtor communication under art. 585 TRLC, plan, homologation request); periodic re-consultation of the Registro Público Concursal, which at 8 October 2026 contained only the orders of 31 July and 11 September 2026."));
c.push(N2("13-week cash bridge and monthly model to December 2027: free and restricted cash, DSRA, tax payments, payroll, suppliers, committed capex."));
c.push(N2("Waterfall of each sale 2024-2026 (Galerna/Equifax, Equitix x7, Verbund, Greening, Holfisa, Ingka): enterprise/equity price, assumed debt, taxes, costs, upfront vs deferred, earn-outs, escrow and destination of cash; management, O&M and EPCm contracts retained."));
c.push(N2("Project master database: file ID, SPV tax ID, registered MW, permit holder, DIA/AAP/AAC/AAE/DUP dates, grid access and connection (with expiry dates and guarantees posted), RTB/COD, capex, equity/debt, PPA; status of Terrer, Desma, Cruz PV, Buseco and all assets with DUP."));
c.push(N2("Metered generation and settlements for any owned stakes; O&M and asset-management invoicing as evidence of service revenue."));
c.push(N2("Litigation and contingencies: Alfanar enforcement, environmental proceedings, guarantee calls, SPA indemnities, EPC performance bonds; Quantum/Box2Bit/Alkeymia guarantees given by the group or the chairman."));
c.push(N2("Recovery model by creditor class with sensitivity to 10%, 20% and 30% sale-price discounts — only once contractual data are available."));
c.push(P("Official sources to request or consult: Registro Mercantil Central and provincial registries; BORME; BOE; MITECO (energy proceedings and access guarantees); CNMC (holders and authorisations); regional registries; REE/eSIOS; guarantees-of-origin registry; Catastro and Land Registry for plots and easements (nota simple for each critical plot); Registro Público Concursal. Paid queries and certificates have not been executed for this report."));

// ===== Annexes =====
c.push(new Paragraph({ children: [new PageBreak()] }));
c.push(H1("Annex A. Reconciliation of discrepancies between sources"));
c.push(Tbl(["Item", "Source 1", "Source 2", "Treatment in this report"], [
  ["Net turnover 2024", "EUR 6.039 million (Report 2024)", "EUR 8.614 million (Report 2025, restated)", "Use 8.614 for comparison; require reconciliation"],
  ["Other operating income 2024", "EUR 4.273 million (Report 2024)", "EUR 1.698 million (Report 2025)", "Possible reclassification of EUR 2.575 million"],
  ["Other results 2024", "Not separated (Report 2024)", "EUR 0.801 million (Report 2025)", "New line; explains part of the reclassification"],
  ["Fixed assets 2024", "EUR 135.981 million", "EUR 134.881 million", "Difference of EUR -1.100 million to reconcile"],
  ["Operating income 2024", "EUR 88.518 million", "EUR 88.518 million", "Consistent"],
  ["Net result 2024", "EUR 21.574 million", "EUR 21.574 million", "Consistent"],
  ["Headcount 2024", "172 (Report 2024)", "Aggregators: 134 (Engineering) + 16 (Services)", "Use 172 group figure; entity-level data not additive"],
  ["Las Tadeas Solar capacity", "46.2 MW", "47.6 MW (construction table)", "Range shown"],
  ["Advanced-stage pipeline", "2.5 GW", "3.07 GW", "Both shown; not reconciled by the company"],
  ["Number of projects", "475", "650", "Both shown"],
  ["Offshore pipeline", "'more than 7 GW'", "7.7 GW (3.3 Spain + 4.4 Portugal)", "7.7 GW used"],
  ["Canales Sur", "120 MW / EUR 180 million (Spanish page)", "91 MW / EUR 100.61 million (English page; Equitix 91 MW expandable to 120)", "91 MW acquired scope; 120 MW potential"],
  ["Mareas I-II investment", "EUR 101 million (Report 2025)", "~EUR 120 million + EUR 50 million lifetime opex (El Español)", "Both shown"],
  ["Equitix platform capacity", "330 MW op./construction + 200 MW development (Dec 2025)", "~200 MW op. + ~220 MW construction + ~1 GW pipeline (Jun 2026)", "Dated figures shown separately"],
  ["2024 EBITDA", "'Close to EUR 70 million' (press)", "Not disclosed by company; disposal gains EUR 78.2 million", "Treated as non-recurring; not used in ratios"],
  ["Corporate debt Incus/OTPP", "EUR 140 million (2021 announcement)", "EUR 190 million (2020-22) + 50 (2025) = 240 (Report 2025; court petition)", "240 nominal used; outstanding unknown"],
  ["Income tax 2025", "EUR 13.177 million", "EUR 13.178 million", "Rounding"],
], [20, 27, 30, 23], { size: 16 }));

c.push(H1("Annex B. Evidence matrix"));
c.push(Tbl(["Code", "Source", "Used for", "Tier"], [
  ["S01", "Capital Energy corporate website — legal notice and contact", "Legal name, tax ID, address", "Primary"],
  ["S02", "Capital Energy — Sustainability Report 2024", "Financial series 2021-2024, headcount, sales, permits", "Primary"],
  ["S03", "Capital Energy — Sustainability Report 2024, people chapter", "Headcount 172 (2024), 355 (2022), 367 (2023)", "Primary"],
  ["S05", "Capital Energy — announcement of Quantum carve-out (2024)", "Perimeter change", "Primary"],
  ["S06", "Cinco Días, July 2025", "Incus/OTPP refinancing to 2027, EUR 50 million line, Equitix framework 350 MW / EUR 700-1,000 million", "Press"],
  ["S07", "Equitix press release, 18 Dec 2025", "El Castillar and Joluga (87 MW); platform totals; TCorp", "Primary (counterparty)"],
  ["S08", "Equitix press release, 15 Apr 2026", "Canales Sur 91 MW (120 MW potential); seventh acquisition; 50% of 1 GW framework", "Primary (counterparty)"],
  ["S09", "COFIDES press release, 17 Mar 2026", "Up to EUR 150 million FOCO co-investment in Equitix platform", "Official"],
  ["S10", "Corporate notice — 2023 capital reduction", "Capital EUR 12 million → 0.5 million", "Primary"],
  ["S11", "CNMC document (2021) on holding structure", "Incorporation 2019 by Capital Energy Global Assets", "Official"],
  ["S12", "Capital Energy shareholders' page — AGM September 2026", "Corporate activity", "Primary"],
  ["S13", "BORME, June 2026 — Capital Energy Parque Eólico Yepes, S.L.", "Sole shareholder change to Ingka Investments", "Official"],
  ["S14", "Press 2025 — pipeline >2.5 GW wind, >1.5 GW PV, ~5.5 GWh BESS", "Pipeline claims", "Press"],
  ["S15", "Company announcements 2021 — Eiffel EUR 50 million bond; Sabadell PF EUR 26 million", "Historical financing", "Primary"],
  ["S16", "elEconomista, Feb 2026 — Box2Bit refinancing with Eiffel", "Quantum perimeter debt", "Press"],
  ["S17", "Capital Energy Spanish project page — Canales Sur", "120 MW / EUR 180 million", "Primary"],
  ["S18", "Capital Energy English project page — Canales Sur", "91 MW / EUR 100.61 million", "Primary"],
  ["S19", "Capital Energy — 2024 report and Q1 2025 update, permitting milestones", "DIA/AAP/AAC/DUP", "Primary"],
  ["S20", "Commercial aggregator — Capital Energy Engineering, S.L.", "134 employees (2024)", "Aggregator"],
  ["S21", "Commercial aggregator (Infonif) — Capital Energy Services, S.L.", "16 employees (2024); tax ID B83410183", "Aggregator"],
  ["S22", "Capital Energy — Sustainability Report 2025 (HOLCO, 21 May 2026)", "Financial series 2022-2025, headcount 147, financing, construction, permits, pipeline, sales", "Primary"],
  ["S23", "CNMC — INF/DE/157/26, 20 Jul 2026", "Audited 2025 accounts, negative equity, going concern, shareholders, Cruz PV", "Official"],
  ["S24", "elEconomista, 6 Oct 2026", "Court petition by OTPP/Incus, Lexaudit, EUR 392.47 million, A&M resignations, EUR 80 million cash", "Press"],
  ["S25", "Economía Digital, 7 Jan 2026", "2023 debt by lender (Mast 140, OTPP 50, BBVA 17.6), average rate 8.31%", "Press (registry-based)"],
  ["S26", "Registro Público Concursal — publication 22 Sep 2026", "Appointment resolution (to be obtained)", "Official"],
  ["S27", "Capital Energy — 'Quiénes somos' and home page", "History 2002-2021, offices, historical headcount ~360, 30 GW pipeline claim", "Primary"],
  ["S28", "Hoy Aragón, 29 Aug 2025 (citing El Confidencial)", "Debt ~EUR 200 million maturing 2026; rates to 11.5%; equity -50 million (2023); Galerna EUR 74 million; Equitix EUR 81.5 million; BBVA 17.65; CIP; suppliers 8.6; Alfanar 5.7; Canosa; Bajo Aragón rejection; advisers", "Press"],
  ["S29", "El Español/Invertia, 12 Sep 2025", "Creditor demands; Quantum Hydrogen and Box2Bit; lenders list; retail sold to Repsol; market price benchmarks", "Press"],
  ["S30", "El Español/Invertia, 4 Nov 2025", "El Castillar sale; A&M directors; departures; EBITDA ~70 million claim; contracts EUR 560 million", "Press"],
  ["S31", "El Español/Invertia, 30 Jan 2026", "Mareas completion (100 MW, Nordex, GES, EUR 120 million); 420 MW under construction; EUR 675 million lifecycle", "Press"],
  ["S32", "Equitix press release, 22 Jun 2026", "UniCredit EUR 500 million; ~200 MW operational, ~220 MW construction, ~1 GW pipeline", "Primary (counterparty)"],
  ["S33", "Review Energy, 19 Dec 2025", "Fifth and sixth acquisitions; framework assets list", "Press"],
  ["S34", "Vozpópuli, 7 Feb 2022", "Alfanar ICC award: EUR 7.13 million plus costs; auction awards 2021", "Press"],
  ["S35", "OKDiario, 9 Jul 2021", "EUR 140 million Incus/OTPP four-year loan; Eiffel bond; Sabadell Buseco PF; 38 GW pipeline / 8.7 GW with access", "Press"],
  ["S36", "Bolsamanía / El Referente, 2021", "MEAG/Munich Re EUR 165 million; second Sabadell PF EUR 21 million", "Press"],
  ["S37", "Energías Renovables / Forbes, Jul 2023", "Loma de los Pinos 39 MW commissioned with Verbund", "Press"],
  ["S38", "El Español, 8 Apr 2024", "Verbund alliance for 830 MW pumped storage", "Press"],
  ["S39", "Iberian Lawyer / Ashurst, Mar 2026", "Ashurst advised Equitix on COFIDES co-investment", "Press"],
  ["S40", "El Español, 19 Aug 2025", "500 MW of wind lost in Aragón through grid-access expiry", "Press"],
  ["S41", "Registro Público Concursal — Court Order 366/2026, 31 Jul 2026, Sección de lo Mercantil del Tribunal de Instancia de Madrid, Plaza n.º 18 (proc. 632/2026); published 22 Sep 2026", "Appointment of Lexaudit; petitioners; liabilities EUR 392,473,202; claims EUR 190 million + 50 million; expert mandate", "Official (court)"],
  ["S42", "Registro Público Concursal — Order of complement and clarification, 11 Sep 2026 (same court and procedure)", "Refusal of confidentiality; order to publish; correction of operative part", "Official (court)"],
], [8, 40, 40, 12], { size: 15 }));

c.push(H1("Annex C. Source references (URLs)"));
const urls = [
  ["S22", "https://capitalenergy.com/media/3211/download/Capital%20Energy%20-%20Informe%20de%20Sostenibilidad%202025%20-%20HOLCO%2021052026.pdf?v=1"],
  ["S23", "https://www.cnmc.es/sites/default/files/6771022.pdf"],
  ["S24", "https://www.eleconomista.es/capital-riesgo/noticias/14017804/09/26/otpp-e-incus-abren-fuego-en-el-juzgado-y-piden-reestructurar-capital-energy.html"],
  ["S25", "https://www.economiadigital.es/galicia/empresas/aprietos-capital-energy-grandes-promotores-eolicos-galicia-devolver-190-millones.html"],
  ["S26, S41, S42", "https://www.publicidadconcursal.es/consulta-publicidad-concursal-new (search by NIF A88514724; Section III; publication of 22 Sep 2026, attachment 'Mercantil 18 632-2026.pdf')"],
  ["S27", "https://capitalenergy.com/quienes-somos"],
  ["S28", "https://www.hoyaragon.es/articulo/noticias-economia-empresa/deuda-capital-energy-martin-buezas/20250829081851106864.html"],
  ["S29", "https://www.elespanol.com/invertia/empresas/energia/20250912/acreedores-presionan-martin-buezas-capital-energy-exigen-abandonar-proyectos-hidrogeno-centros-datos/1003743921254_0.html"],
  ["S30", "https://www.elespanol.com/invertia/empresas/energia/20251104/capital-energy-acelera-plan-estabilizacion-primera-venta-equitix-entrada-consejo-alvarez-amp-marsal/1003743997126_0.html"],
  ["S31", "https://www.elespanol.com/invertia/empresas/energia/20260130/capital-energy-arranca-mw-aragon-acelera-obras-avanzar-plan-recuperacion/1003744109315_0.html"],
  ["S07", "https://equitix.com/news/equitix-acquires-spanish-wind-farms-el-castillar-and-joluga-for-renewable-energy-hybridisation/"],
  ["S08", "https://equitix.com/news/equitix-strengthens-spanish-hybridisation-platform-with-acquisition-of-canales-sur/"],
  ["S32", "https://equitix.com/news/equitix-secures-e500m-unicredit-financing-for-spanish-hybridisation-platform/"],
  ["S09", "https://www.cofides.es/en/noticias/notas-de-prensa/cofides-co-invests-equitix-and-australian-investor-cutting-edge-renewable"],
  ["S33", "https://www.review-energy.com/eolico/equitix-refuerza-su-apuesta-por-la-eolica-en-espana-con-dos-activos-de-87-mw"],
  ["S34", "https://www.vozpopuli.com/economia/martin-buezas-alfanar.html"],
  ["S35", "https://okdiario.com/economia/capital-energy-cierra-prestamo-140-millones-incus-fondo-otpp-7492446"],
  ["S36", "https://www.bolsamania.com/noticias/empresas/economia-capital-energy-cierra-financiacion-por-165-millones-con-meag-munich-re-para-seguir-afianzando-sus-renovables--10165891.html"],
  ["S16", "https://www.eleconomista.es/capital-riesgo/noticias/13757826/02/26/el-presidente-de-capital-energy-refinancia-sus-data-centers-con-eiffel-y-logra-mas-plazo.html"],
  ["S38", "https://www.elespanol.com/invertia/empresas/energia/20240408/capital-energy-alia-austriaca-verbund-desarrollar-mw-bombeo-espana/846165496_0.html"],
  ["S40", "https://www.elespanol.com/invertia/empresas/energia/20250819/forestalia-pierde-mw-eolicos-aragon-caducar-acceso-red-capital-energy/1003743890290_0.html"],
  ["S39", "https://iberianlawyer.com/ashurst-cofides-equitix-investment-spain/"],
  ["S37", "https://www.energias-renovables.com/eolica/verbund-y-capital-energy-conectan-en-sevilla-20230714"],
  ["S21", "https://infonif.economia3.com/ficha-empresa/capital-energy-services-sl"],
];
for (const [code, u] of urls) c.push(new Paragraph({ spacing: { after: 60 }, children: [run(code + "  ", { bold: true, size: 17 }), run(u, { size: 16, color: "1F4E9A" })] }));
c.push(Note("Sources S01-S06, S10-S15, S17-S20 are those of the Spanish-language reinforced report of 8 October 2026 and are retained with their original coding. Several press URLs (elEconomista, Economía Digital) returned access errors at the time of this edition; their content is reproduced from the earlier report's extraction and should be re-verified."));

c.push(H1("Annex D. Limitations and warnings"));
c.push(B("The full, unredacted 2025 consolidated accounts and their quantitative notes are not available; the CNMC confirms negative equity but withholds the amount."));
c.push(B("The EUR 392.47 million liabilities and EUR 240 million petitioning claims are now confirmed by Court Order 366/2026 as the figures stated by the creditors in their petition; they remain the creditors' statement and not an audited balance sheet. The petition itself (at least 32 pages) has not been obtained."));
c.push(B("ESG metrics of 'operating income' and 'economic value generated' are not equivalent to revenue, EBITDA or cash flow under a full accounting framework."));
c.push(B("2024 figures were restated in the 2025 report without a visible reconciliation; both versions are shown for traceability."));
c.push(B("Shareholding inferences (Travis Investment Solution 47 as the founder's vehicle) are not documented publicly and are flagged as such."));
c.push(B("No recovery probabilities or equity value are assigned without debt contracts, asset valuations, security and sale waterfalls."));
c.push(B("This document is open-source research and does not replace an audit, expert report, legal advice or acquisition due diligence."));

c.push(H1("Annex E. Glossary"));
c.push(Tbl(["Term", "Meaning"], [
  ["AAP / AAC / AAE", "Autorización Administrativa Previa / de Construcción / de Explotación — prior, construction and operating administrative authorisations for Spanish generation facilities"],
  ["BESS", "Battery energy storage system"],
  ["BORME", "Boletín Oficial del Registro Mercantil — official gazette of the Mercantile Registry"],
  ["CFADS", "Cash flow available for debt service"],
  ["CNMC", "Comisión Nacional de los Mercados y la Competencia — Spanish markets and competition regulator"],
  ["COD", "Commercial operation date"],
  ["DIA", "Declaración de Impacto Ambiental — environmental impact declaration"],
  ["DSRA", "Debt service reserve account"],
  ["DUP", "Declaración de Utilidad Pública — public-utility declaration enabling compulsory easements"],
  ["EINF", "Estado de Información No Financiera — statutory non-financial statement (sustainability report)"],
  ["EPCm", "Engineering, procurement and construction management (owner-side)"],
  ["FOCO", "Fondo de Coinversión — COFIDES co-investment fund for attracting foreign investment (NextGenerationEU)"],
  ["Hybridisation", "Adding PV and/or storage to an existing wind (or PV) grid connection point"],
  ["MITECO", "Ministerio para la Transición Ecológica y el Reto Demográfico"],
  ["OTPP", "Ontario Teachers' Pension Plan"],
  ["PIK", "Payment-in-kind (capitalised) interest"],
  ["Restructuring expert", "Experto en la reestructuración — court-appointed facilitator under Book II of the Spanish Insolvency Act (Law 16/2022)"],
  ["RTB", "Ready to build"],
  ["SPA / SSA", "Share purchase agreement / share sale agreement"],
  ["SPV", "Special purpose vehicle (project company)"],
  ["TCorp", "New South Wales Treasury Corporation (Australia)"],
], [20, 80], { size: 17 }));

c.push(Spacer(300));
c.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [run("— End of document —", { size: 18, color: "777777" })] }));

// ---------- document ----------
const doc = new Document({
  creator: "Renewable Power International", title: "Capital Energy — Comprehensive Corporate and Financial Report", description: "Open-source corporate, financial, ownership and asset report on Capital Energy, reference date 8 October 2026",
  styles: { default: { document: { run: { font: FONT, size: 21 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 30, bold: true, color: BLUE }, paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 25, bold: true, color: BLUE }, paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 22, bold: true, color: DARK }, paragraph: { spacing: { before: 180, after: 100 }, outlineLevel: 2 } },
    ] },
  numbering: { config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } },
      { level: 1, format: LevelFormat.BULLET, text: "–", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1000, hanging: 270 } } } }] },
    { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 360 } } } }] },
    { reference: "numbers2", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 360 } } } }] },
  ] },
  features: { updateFields: true },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: 1700, bottom: 1300, left: MARGIN, right: MARGIN, header: 500, footer: 500 } } },
    headers: { default: header }, footers: { default: footer }, children: c,
  }],
});

Packer.toBuffer(doc).then(buf => { fs.writeFileSync(FILENAME + ".docx", buf); console.log("written", FILENAME + ".docx", buf.length); });
