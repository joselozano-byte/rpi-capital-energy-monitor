// Builds addendum.docx with the new v4 content, separated by marker paragraphs, to be merged into the v3 report.
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, HeadingLevel,
  ImageRun, BorderStyle, ShadingType, VerticalAlign,
} = require("docx");

const BLUE = "0B3C8C", LIGHT = "DCE6F5", GREY = "F2F4F7", DARK = "2E3A4A";
const FONT = "Calibri";
const PAGE_W = 11906, MARGIN = 1134, CONTENT_W = PAGE_W - 2 * MARGIN;
const img = (f) => fs.readFileSync(f);

const run = (t, o = {}) => new TextRun({ text: t, font: FONT, size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color });
const P = (t, o = {}) => new Paragraph({ alignment: o.align || AlignmentType.JUSTIFIED, spacing: { after: o.after ?? 120, before: o.before ?? 0, line: 276 }, keepNext: o.keepNext, children: Array.isArray(t) ? t : [run(t, o)] });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 360, after: 160 }, keepNext: true, children: [new TextRun({ text: t, font: FONT, size: 30, bold: true, color: BLUE })] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 120 }, keepNext: true, children: [new TextRun({ text: t, font: FONT, size: 25, bold: true, color: BLUE })] });
const Note = (t) => new Paragraph({ spacing: { after: 120, line: 260 }, alignment: AlignmentType.JUSTIFIED, children: [run(t, { size: 18, italics: true, color: "555555" })] });
const Caption = (t) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 200 }, children: [run(t, { size: 18, italics: true, color: "555555" })] });
const Figure = (file, w, h) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 40 }, keepNext: true, children: [new ImageRun({ type: "png", data: img(file), transformation: { width: w, height: h } })] });
const Src = (code) => run(` [${code}]`, { size: 17, color: "555555" });
const PS = (text, codes, o = {}) => P([run(text, o), Src(codes)], o);
// "bullet" without numbering definitions: hanging-indent paragraph with an en dash
const D = (t) => new Paragraph({ indent: { left: 540, hanging: 270 }, spacing: { after: 80, line: 276 }, alignment: AlignmentType.JUSTIFIED,
  children: [run("–\t"), ...(Array.isArray(t) ? t.map(([s, so]) => run(s, so || {})) : [run(t)])], tabStops: [{ type: "left", position: 540 }] });
const Callout = (title, body) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [CONTENT_W],
  rows: [new TableRow({ cantSplit: true, children: [new TableCell({
    width: { size: CONTENT_W, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: LIGHT, color: "auto" },
    borders: { top: { style: BorderStyle.SINGLE, size: 12, color: BLUE }, bottom: { style: BorderStyle.SINGLE, size: 12, color: BLUE }, left: { style: BorderStyle.SINGLE, size: 24, color: BLUE }, right: { style: BorderStyle.NIL } },
    margins: { top: 120, bottom: 120, left: 160, right: 160 },
    children: [P([run(title, { bold: true, color: BLUE })], { after: 60 }), ...(Array.isArray(body) ? body : [body]).map(b => P(b, { after: 60, size: 20 }))],
  })] })],
});
function Tbl(headers, rows, widthsPct, opts = {}) {
  const widths = widthsPct.map(p => Math.round(CONTENT_W * p / 100));
  const diff = CONTENT_W - widths.reduce((a, b) => a + b, 0); widths[widths.length - 1] += diff;
  const border = { style: BorderStyle.SINGLE, size: 4, color: "B8C2D0" };
  const borders = { top: border, bottom: border, left: border, right: border };
  const cell = (t, i, head, shade, bold) => new TableCell({
    width: { size: widths[i], type: WidthType.DXA }, borders, verticalAlign: VerticalAlign.CENTER,
    shading: head ? { type: ShadingType.CLEAR, fill: BLUE, color: "auto" } : (shade ? { type: ShadingType.CLEAR, fill: GREY, color: "auto" } : undefined),
    margins: { top: 60, bottom: 60, left: 90, right: 90 },
    children: [new Paragraph({ alignment: (opts.numCols || []).includes(i) && !head ? AlignmentType.RIGHT : AlignmentType.LEFT, spacing: { after: 0, line: 250 },
      children: [new TextRun({ text: String(t), font: FONT, size: opts.size || 18, bold: head || bold || (opts.boldFirst && i === 0), color: head ? "FFFFFF" : undefined })] })],
  });
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r, ri) => { const bold = (opts.boldRows || []).includes(ri); return new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, i, false, ri % 2 === 1, bold)) }); })],
  });
}
const MARK = (t) => new Paragraph({ children: [run("<<MARK:" + t + ">>")] });

const c = [];

// ===================== BLOCK: WHATSNEW (inserted before "What is new in version 3") =====================
c.push(MARK("WHATSNEW"));
c.push(H1("What is new in version 4"));
c.push(P("Version 4 incorporates the audited consolidated annual accounts of Capital Energy Holding Company, S.A. and subsidiaries for the financial year ended 31 December 2024, obtained from the Madrid Mercantile Registry on 8 October 2026 (290 pages: registry extract, AGM certificate, standard deposit forms, consolidated financial statements and notes, consolidated management report, non-financial statement and the auditor's report). It is the first primary accounting document in this review; all earlier financial figures came from the company's sustainability reports, the CNMC and the press. The new material is concentrated in Section 21 and is reflected in the executive summary, the evidence scorecard and the annexes. Sections 1 to 20 are otherwise unchanged from version 3."));
c.push(Tbl(["Area", "Change", "Source"], [
  ["Balance sheet at 31 Dec 2024", "Net equity EUR -18.919 million (parent -19.164; 2023: -59.850); total assets EUR 320.079 million; total liabilities EUR 338.998 million; gross financial debt EUR 300.950 million (nominal 301.027); net financial debt EUR 299.222 million; cash EUR 1.728 million; working capital EUR -14.488 million", "S51"],
  ["Income statement 2024", "Confirms the restated ESG series: turnover 8.614, other income 1.698, disposal gains 78.206, net result 21.574. Operating result 65.657 includes the gains; underlying operating result is about EUR -13.4 million and underlying EBITDA about EUR -10.2 million. Financial expenses EUR 61.656 million (2023: 36.959). Income tax is an income of EUR 14.725 million, driven by deferred tax assets", "S51"],
  ["Cost and terms of debt", "Average interest rate on gross financial debt 13.05% in 2024 (8.31% in 2023). Incus/Mast and OTPP loans (140 + 50 million nominal plus capitalised interest) are bullet, fixed-rate, interest-capitalising, secured on development assets totalling 3.8 GW, with a 60% LTV covenant and mandatory prepayment on asset sales. CIP line reduced to EUR 8.821 million; BBVA EUR 17.675 million; Eiffel bond cancelled June 2024; MEAG project finance transferred with the Galerna sale", "S51"],
  ["Cash flow 2024", "Operating cash flow EUR -40.6 million (interest paid 28.4); divestment proceeds EUR 162.8 million; debt repaid EUR 166.3 million; new debt EUR 55.8 million; shareholder cash contributions EUR 11.0 million net; cash fell from 29.8 to 1.7 million", "S51"],
  ["Going concern and audit", "Accounts formulated on 29 September 2025 (six months after the statutory deadline) by a five-member board that already included the three Alvarez & Marsal directors; PwC issued an unqualified opinion on 30 September 2025 with three key audit matters (impairment of development assets, liquidity and going concern, recoverability of deferred tax assets). The going-concern note relies on the 2025-2027 viability plan, the Equitix framework (offer of EUR 186.959 million for 350 MW) and the July 2025 refinancing to 31 July 2027", "S51, S52"],
  ["Shareholding and shareholder support", "At 31 Dec 2024 the shares were held by Capital Energy Global Assets, S.L. (5,000,000) and Mast Investments (10 shares issued on 24 July 2024 by capitalising EUR 8.749 million of Mast's credit). The sole shareholder made cash contributions of EUR 12.477 million in January-June 2024 (1.5 million refunded). By the AGM certified on 21 November 2025 the 99.99% holder is Travis Investment Solution 47, S.à r.l.; Mast abstained on the accounts", "S51, S53"],
  ["Deferred tax and tax losses", "Deferred tax assets EUR 61.632 million (21.816 on tax losses; 39.816 mainly on non-deductible financial expense); unused tax losses: Spain EUR 139.2 million, Luxembourg EUR 213.9 million, Portugal EUR 0.4 million", "S51"],
  ["Guarantees and commitments", "322 technical guarantees for EUR 541.325 million (including EUR 103.916 million of REER auction guarantees for 1,854 MW awarded in 2021), 19 environmental guarantees for EUR 2.458 million; Nordex turbine contracts EUR 64.414 million; PPAs with Statkraft (La Herrada, 10 years), Atlantic Copper and Cementos Alfa (MoU)", "S51"],
  ["Related parties", "Receivables of about EUR 42.7 million from the 51 companies sold on 28 December 2023 to Bro & Piky Holdings, S.L.U. (a related party) for EUR 10.539 million, now payable over five years; EUR 12.7 million receivable from Capital Energy Global Assets", "S51"],
  ["Reconciliation with earlier versions", "Press 'EBITDA close to EUR 70 million' corresponds to the operating result of 65.657 including disposal gains; press 'equity -50 million (2023)' was -59.850; Galerna sale price 84.994 (press 74/81.5); liabilities grew from 338.998 (end-2024) to the 392.473 stated by creditors at end-2025, consistent with the EUR 50 million 2025 tranche and capitalised interest at ~13%", "S51, S41"],
], [20, 68, 12], { size: 16 }));

// ===================== BLOCK: EXEC (inserted after the 2025 paragraph of the executive summary) =====================
c.push(MARK("EXEC"));
c.push(PS("The audited consolidated accounts for 2024, filed at the Madrid Mercantile Registry and incorporated in this version, give the first primary view of the balance sheet. At 31 December 2024 the group had gross financial debt of EUR 300.950 million (net EUR 299.222 million), total liabilities of EUR 338.998 million, cash of EUR 1.728 million and negative equity of EUR 18.919 million (EUR -59.850 million a year earlier). The 2024 profit of EUR 21.574 million was produced by EUR 78.206 million of gains on asset sales and a EUR 14.725 million deferred-tax income; excluding gains, the operating result was about EUR -13.4 million, while financial expenses reached EUR 61.656 million at an average cost of debt of 13.05%. Operating cash flow was EUR -40.6 million, and the group repaid EUR 166.3 million of debt with EUR 162.8 million of divestment proceeds. The accounts were formulated on 29 September 2025, six months late, by a board that already included the three Alvarez & Marsal directors; PwC's opinion of 30 September 2025 is unqualified but treats going concern, impairment of development assets and deferred-tax recoverability as key audit matters.", "S51, S52, S53"));

// ===================== BLOCK: S21 (inserted before Annex A) =====================
c.push(MARK("S21"));
c.push(H1("21. Audited consolidated annual accounts for 2024 (new in v4)"));
c.push(Callout("Source and reliability", [
  "This section is based on the consolidated annual accounts of Capital Energy Holding Company, S.A. and subsidiaries for the year ended 31 December 2024, prepared under IFRS-EU, together with the consolidated management report, the non-financial statement and the auditor's report, as deposited at the Madrid Mercantile Registry (sheet M-708708) and obtained on 8 October 2026 under CSV 0999990962B1EBE4AE6F2D82. It is the only Tier 1 accounting document in this review and supersedes press and ESG figures wherever they conflict. Figures are in EUR thousand unless stated; the deposited copy is a scan, and every figure quoted here has been read from the statements and notes themselves.",
]));
c.push(H2("21.1 Document, timing and governance signals"));
c.push(Tbl(["Element", "Content of the deposited accounts", "Analytical reading"], [
  ["Formulation", "Board meeting of 29 September 2025; signed by Jesús Martín Buezas, Yago Fernández Pérez, Manuel Cortés García, Paula Martínez Fernández and Pablo Blanco Juárez", "Six months after the statutory deadline of 31 March 2025 (art. 253 LSC). The three Alvarez & Marsal managing directors were already directors in September 2025, two months before the press reported their appointment (Section 10.2); Gloria Martín Buezas and Pablo Mañueco no longer sign"],
  ["Audit", "PricewaterhouseCoopers Auditores, S.L.; partner Juan Pablo Viñuela Rodríguez; report dated 30 September 2025; unqualified opinion under IFRS-EU; three key audit matters: (i) recoverability of development assets (intangible 2,181; PPE 132,700; right-of-use 1,609), (ii) liquidity and going concern, (iii) recoverability of deferred tax assets on tax losses (21,816); no emphasis-of-matter paragraph", "The auditor accepted the 2025-2027 viability plan after obtaining the July 2025 Incus/OTPP renegotiation contract and testing the 2025 asset sales and RTB dates. The opinion predates the creditors' court petition of 30 July 2026 by ten months"],
  ["Approval", "Ordinary general meeting; certificate issued 21 November 2025 by the non-director secretary José Luis Rodríguez Jiménez with the chairman's approval; individual accounts show a parent loss of EUR 12,236,870; consolidated profit EUR 21,574 thousand; approved with the vote of Travis Investment Solution 47, S.à r.l. (99.99%) and the abstention of Mast Investment, S.à r.l. (0.01%)", "First documentary evidence that Travis Investment Solution 47 is the controlling shareholder (confirming the CNMC's July 2026 description) and that the lender-shareholder Mast abstained"],
  ["Shareholding at 31 Dec 2024", "Share capital EUR 500 thousand in 5,000,010 shares of EUR 0.10, held by Capital Energy Global Assets, S.L. and Mast Investments, S.à r.l. (10 shares issued on 24 July 2024 with a EUR 8,749 thousand premium by capitalising credits under the Mast financing contract)", "The controlling stake moved from Capital Energy Global Assets, S.L. (the fiscal-group parent, chaired by the founder) to Travis Investment Solution 47 between January and November 2025; the transfer itself is not documented in the accounts"],
  ["Deposit", "Registry extract issued 8 October 2026; EUID ES28065.081853532; LEI 959800FEAQB4U7HPQ526; corporate website www.capitalenergy-group.com; operations since 31 October 2019", "Registry data consistent with Section 3"],
], [16, 46, 38], { size: 16 }));
c.push(H2("21.2 Consolidated balance sheet"));
c.push(Tbl(["EUR thousand", "31 Dec 2024", "31 Dec 2023", "Comment"], [
  ["Non-current assets", "270,183", "194,661", ""],
  ["  Intangible assets", "2,181", "3,354", "Development costs"],
  ["  Property, plant and equipment", "132,700", "131,704", "Mainly wind and PV projects under development (note 8); EUR 13,816 thousand of operating costs and 7,192 of financial expense capitalised in 2024"],
  ["  Right-of-use assets", "1,609", "3,399", ""],
  ["  Equity-accounted investments", "2,641", "3,467", "Joint ventures and associates"],
  ["  Non-current financial assets", "47,960", "5,836", "Includes 23,752 receivable from asset sales (paid as projects reach RTB) and 22,246 from companies sold to Bro & Piky in Dec 2023"],
  ["  Other non-current assets", "21,460", "—", "Trade receivables from the companies sold in Dec 2023, collectable over five years"],
  ["  Deferred tax assets", "61,632", "46,901", "21,816 on tax losses; 39,816 mainly on non-deductible financial expense"],
  ["Current assets", "49,896", "227,498", ""],
  ["  Non-current assets held for sale", "26,596", "132,565", "2024: Cabezuelas, Cristóbal, Pedrecha, El Castillar, Joluga, Canales Sur, GCD III, Euskal Projects, Corrediço, Zondavento, Carlinga"],
  ["  Trade and other receivables", "4,055", "20,660", ""],
  ["  Current financial assets", "17,293", "44,071", "13,164 from related parties; 3,366 from asset sales"],
  ["  Cash and cash equivalents", "1,728", "29,782", "Plus EUR 27 thousand undrawn credit lines: total liquidity EUR 1,755 thousand"],
  ["TOTAL ASSETS", "320,079", "422,159", ""],
  ["Net equity", "(18,919)", "(59,850)", "Parent: (19,164); non-controlling interests 245"],
  ["Non-current liabilities", "274,614", "176,019", ""],
  ["  Non-current financial liabilities", "257,829", "167,043", "Credit institutions 255,711 (Incus/Mast and OTPP reclassified to non-current after the 2024 extension)"],
  ["  Other non-current liabilities", "7,917", "—", ""],
  ["  Provisions and deferred income", "8,231", "8,245", "Litigation provision 5,713 (Alfanar guarantees) and 1,422 (former employees)"],
  ["Current liabilities", "64,384", "305,990", ""],
  ["  Current financial liabilities", "43,121", "216,262", "Includes CIP 8,821 reclassified to short term"],
  ["  Liabilities linked to assets held for sale", "2,658", "55,308", ""],
  ["  Trade and other payables", "16,121", "30,422", "Suppliers 13,210"],
  ["TOTAL EQUITY AND LIABILITIES", "320,079", "422,159", ""],
  ["Memo: total liabilities", "338,998", "482,009", "Creditors' petition states 392,473 at 31 Dec 2025 [S41]"],
  ["Memo: working capital", "(14,488)", "(78,492)", "Directors report +15,000 at end-August 2025 after the July 2025 refinancing"],
  ["Memo: net financial debt (note 5.5)", "299,222", "353,523", "Company-defined leverage ratio 107% (120% in 2023)"],
], [30, 12, 12, 46], { size: 15, numCols: [1, 2], boldRows: [0, 8, 13, 14, 15, 19, 23] }));
c.push(Figure("fig8_balance.png", 520, 245));
c.push(Caption("Figure 7. Consolidated balance-sheet aggregates at 31 December 2023 and 2024 (EUR million). Source: audited consolidated accounts 2024 [S51]."));
c.push(H2("21.3 Consolidated income statement"));
c.push(Tbl(["EUR thousand", "2024", "2023", "Comment"], [
  ["Net turnover", "8,614", "12,585", "Electricity sales 532 receivable at year-end; development services to third parties"],
  ["Supplies", "(1,918)", "(3,422)", ""],
  ["Other operating income", "1,698", "5,875", ""],
  ["Personnel expenses", "(6,583)", "(11,866)", "Headcount 172 at year-end"],
  ["Other operating expenses", "(12,009)", "(26,275)", "Professional services 6,549 (12,554 in 2023); EUR 13,816 thousand of operating costs capitalised into projects"],
  ["Gains on disposal of assets", "78,206", "12,323", "Galerna Power Holding 38,614; GCD 68/69 37,053; Dalia/Nolinda adjustment 3,272; La Encantada (589)"],
  ["Depreciation, amortisation and impairment", "(3,152)", "(25,615)", "Includes impairment reversal of 7,836 on 12 projects and write-offs of 4,832"],
  ["Other results", "801", "(5,223)", "2023 included a 5,848 litigation provision"],
  ["Operating result", "65,657", "(41,609)", "Equals the press 'EBITDA close to EUR 70 million' only because it includes disposal gains"],
  ["Financial income", "3,078", "1,690", ""],
  ["Financial expenses", "(61,656)", "(36,959)", "Financing 49,671; other 11,985; a further 7,192 capitalised"],
  ["Impairment / fair value of financial instruments", "(61)", "33", ""],
  ["Net financial result", "(58,639)", "(35,236)", ""],
  ["Equity-method result", "(169)", "(106)", ""],
  ["Profit before tax", "6,849", "(76,951)", ""],
  ["Income tax", "14,725", "14,785", "Current (58); deferred 14,783 (income)"],
  ["Net result", "21,574", "(62,166)", "Parent 21,590; non-controlling (16); EPS EUR 3.05"],
  ["Memo: underlying operating result (excl. gains and other results)", "(13,350)", "(48,709)", "Own calculation"],
  ["Memo: underlying EBITDA (underlying operating result + D&A and impairment)", "(10,198)", "(23,094)", "Own calculation; before capitalised costs of 13,816 (33,346 in 2023)"],
], [30, 11, 11, 48], { size: 15, numCols: [1, 2], boldRows: [8, 12, 14, 16] }));
c.push(Figure("fig7_bridge.png", 520, 290));
c.push(Caption("Figure 8. Components of the FY2024 consolidated result (EUR million). Source: audited consolidated accounts 2024 [S51]."));
c.push(P("Reading: the 2024 profit is an accounting outcome of asset rotation and tax accounting. Recurring revenue (turnover plus other income, EUR 10.3 million) covered about half of cash operating costs (EUR 20.5 million before capitalisation) and none of the EUR 61.7 million of financial expense. The restated figures used in Section 6 (turnover 8.614, other income 1.698, fixed assets 134.881) are confirmed by the audited statements; the Sustainability Report 2024's original turnover of 6.039 was therefore the figure that needed restating (Annex A)."));
c.push(H2("21.4 Consolidated cash flow"));
c.push(Tbl(["EUR thousand", "2024", "2023", "Comment"], [
  ["Profit before tax", "6,849", "(76,951)", ""],
  ["Adjustments (D&A, other non-cash items)", "(18,265)", "54,404", "Mainly removal of disposal gains and addition of accrued interest"],
  ["Working-capital changes", "(1)", "9,330", ""],
  ["Interest paid", "(28,376)", "(29,088)", "Cash interest; the remainder of the 61,656 expense was capitalised into the loans (PIK)"],
  ["Other operating cash flows", "(833)", "(1,906)", ""],
  ["Cash flow from operating activities", "(40,626)", "(44,211)", "Negative in both years"],
  ["Capex (PPE and intangibles)", "(54,840)", "(79,868)", "Project construction and development"],
  ["Financial assets and projects", "(3,560)", "(17,898)", ""],
  ["Divestment proceeds (projects)", "162,832", "79,202", "Galerna, GCD 68/69, La Encantada and deferred collections"],
  ["Divestment proceeds (financial assets)", "1,690", "3,301", ""],
  ["Cash flow from investing activities", "106,122", "(15,263)", ""],
  ["New borrowings", "55,842", "100,910", ""],
  ["Debt repayments", "(166,336)", "(98,110)", "Includes Eiffel bond cancellation (49,500) and CIP amortisation"],
  ["Shareholder contributions", "10,976", "477", "Cash contributions of 12,477 less a 1,500 refund (June 2024)"],
  ["Cash flow from financing activities", "(99,518)", "3,277", ""],
  ["Other changes", "5,968", "(14,247)", "Perimeter and held-for-sale reclassifications"],
  ["Net change in cash", "(28,054)", "(70,444)", ""],
  ["Cash at year-end", "1,728", "29,782", "Cash at 1 January 2023: 100,226"],
], [34, 11, 11, 44], { size: 15, numCols: [1, 2], boldRows: [5, 10, 14, 16, 17] }));
c.push(P("Reading: in two years the group consumed EUR 98.5 million of cash from operations and paid EUR 57.5 million of cash interest, financed by EUR 243.7 million of asset sales. Cash fell from EUR 100.2 million (January 2023) to EUR 1.7 million (December 2024). The model only functions while disposals continue and while lenders accept interest capitalisation."));
c.push(H2("21.5 Financial debt: instruments, lenders, terms and maturities"));
c.push(Tbl(["Instrument / lender", "Origin and amount", "Terms disclosed in the 2024 accounts", "Status at 31 Dec 2024 and after"], [
  ["Mast Investments, S.à r.l. (Incus Capital) — senior corporate bullet facility", "April 2020: EUR 60 million in two tranches (40 + 20); February 2021: increased to EUR 140 million (new tranches of 15 and 65)", "Maximum loan-to-value of 60%; mandatory prepayment on sale of any asset in the collateral portfolio unless LTV is restored; quarterly coupon, 100% capitalisable in year one; original maturities May-June 2024", "Renegotiated in H1 2024: single bullet of EUR 140 million plus capitalised interest, fixed rate with interest capitalisation, maturity 2026; on 8 July 2025 extended to 31 July 2027 with a new credit line of up to EUR 50 million; secured on development assets totalling 3.8 GW"],
  ["2520727 Ontario Limited (OTPP)", "October 2021: EUR 50 million tranche, 2.5 years; extended in December 2022 to May 2024", "Same structure as the Mast facility", "Renegotiated in H1 2024 (bullet, capitalising, 2026) and on 8 July 2025 (31 July 2027)"],
  ["Eiffel Investment Group — bonds issued by Capital Energy Power, S.A.U.", "February 2021: up to EUR 50 million, 18 months; June 2022: increased to EUR 75 million and extended to December 2024; February 2023: further EUR 9.5 million issue under a novation with Eiffel Energy Transition Fund I and II, Allianz Transition Energétique and Maif Rendement Vert, maturing 30 June 2024", "Mezzanine-type, collateralised on the projects to which it contributed equity", "Fully cancelled on 18 June 2024 (EUR 49.5 million outstanding) after the Galerna sale to Equitix"],
  ["MEAG / Munich Re — project finance", "June 2022: EUR 165 million for 204 MW; only the Las Tadeas refinancing and La Herrada construction tranches were drawn", "Project-level", "Transferred to the buyer with the Galerna sale (10 June 2024); no longer in the group"],
  ["Copenhagen Infrastructure Partners (CIP)", "September 2022: EUR 70 million corporate line, 10 years, semi-annual amortisation from year five, milestone-linked", "Mostly repaid after the Equitix SPAs; EUR 8.821 million outstanding", "New terms being negotiated (fixed-rate amortising loan to 2032); reclassified to short term because the group expects to repay it from 2025 sales"],
  ["BBVA", "Several products merged in H1 2024 into one loan of EUR 17.675 million", "Structure similar to the other corporate operations", "Extended to July 2027 per the 2025 Sustainability Report"],
  ["Confirming, credit lines, other", "Confirming EUR 0.750 million (11.470 in 2023); credit lines EUR 4.4 million (EUR 27 thousand undrawn); Solas Energy EUR 0.3 million at 10% for self-consumption projects; leases EUR 1.805 million; related-party debt EUR 5.916 million", "—", "—"],
], [20, 24, 28, 28], { size: 15 }));
c.push(Tbl(["Maturity schedule at 31 Dec 2024 (EUR thousand, nominal)", "2025", "2026", "2027", "2028", "2029+", "Total"], [
  ["Credit institutions", "35,494", "253,922", "349", "347", "36", "290,148"],
  ["Leases", "1,338", "303", "87", "24", "554", "2,306"],
  ["Other financial liabilities", "7,043", "—", "—", "—", "1,530", "8,573"],
  ["Total", "43,875", "254,226", "436", "371", "2,120", "301,027"],
  ["Of which fixed rate", "37,359", "253,462", "264", "199", "2,084", "293,368"],
], [34, 11, 11, 11, 11, 11, 11], { size: 15, numCols: [1, 2, 3, 4, 5, 6], boldRows: [3] }));
c.push(P("Reading: at the balance-sheet date 84% of the nominal debt matured in 2026; the July 2025 agreement moved the Incus/OTPP maturities to 31 July 2027, which is the wall now facing the restructuring. The average interest rate on gross financial debt rose from 8.31% (2023) to 13.05% (2024); with roughly EUR 240 million of capitalising principal, the annual accrual is in the order of EUR 30 million, consistent with the EUR 36 million of 'other' debt movements (accrued unpaid interest) shown in the debt roll-forward and with the increase in stated liabilities to EUR 392.5 million at end-2025 [S41]. The accounts state that at the formulation date the group was not in breach of any financial obligation that could trigger early maturity."));
c.push(H2("21.6 Equity and shareholder support"));
c.push(D("Share capital was reduced on 30 June 2023 from EUR 12 million to EUR 0.5 million (115,000,000 shares cancelled) with the amount taken to an unavailable voluntary reserve; the premium is EUR 29.145 million after the July 2024 capitalisation of EUR 8.749 million of Mast's credit."));
c.push(D("The sole shareholder made nine cash contributions between 17 January and 5 June 2024 totalling EUR 12.477 million (1.485; 5.292; 1.500; 1.800; 0.400; 0.250; 0.200; 1.400; 0.150) and received a EUR 1.5 million refund on 28 June 2024: net EUR 10.976 million, recorded as 'other shareholder contributions' (EUR 11.453 million cumulative). This is the only equity support identified; it is small relative to the EUR 300 million of debt."));
c.push(D("Consolidation reserves are EUR -64.570 million and prior-year losses EUR -29.380 million. Parent equity moved from EUR -60.111 million to EUR -19.164 million thanks to the 2024 profit (21.590) and the contributions (19.725 total shareholder operations). The CNMC confirmed that equity was again negative at 31 December 2025 [S23]; the 2025 loss of EUR 22.239 million [S22] would, absent new contributions, take equity to around EUR -41 million."));
c.push(H2("21.7 Going concern: the directors' case and the auditor's response"));
c.push(P("Note 2.4 of the accounts sets out the directors' basis for preparing the accounts as a going concern, and the auditor treated it as a key audit matter rather than an uncertainty requiring emphasis. The elements are:"));
c.push(Tbl(["Element", "As stated in the accounts (note 2.4 and note 36)", "Comment"], [
  ["Working capital", "EUR -14.488 million at 31 Dec 2024 (EUR -78.492 million in 2023); 'positive by EUR 15 million at the end of August 2025' after refinancing and sales", "The August 2025 figure is a management statement, not audited"],
  ["Viability plan 2025-2027", "Prepared by management; contemplates mainly sales of RTB assets; the auditor assessed its key assumptions and sensitivities (sale price per MW and MW volume)", "The plan is not disclosed; its assumptions cannot be tested from outside"],
  ["Equitix framework", "Offer presented at end-2024 for 7 assets, 350 MW with hybridisation potential, for EUR 186.959 million; framework agreement signed 6 June 2025, conditional on RTB; two projects already RTB at formulation; El Castillar SPA being signed for EUR 18.7 million", "First disclosure of the framework's headline value: EUR 186.959 million for 350 MW (about EUR 0.53 million/MW including hybridisation rights), far below the EUR 650-1,000 million range quoted by the press [S06, S30]"],
  ["2025 disposals", "Hybrid Energy Storage Solutions sold 6 May 2025 for EUR 1.774 million (gain 923); Capital Energy Euskal Projects sold 23 June 2025 for EUR 0.275 million (loss 327); binding offer from LSBP for a 41 MW project in Portugal (June 2025)", "Small relative to debt service"],
  ["Refinancing of 8 July 2025", "Second agreement with Incus and OTPP: the EUR 140 million and EUR 50 million loans plus capitalised interest become bullet to 31 July 2027, fixed rate with capitalisation; covenants largely unchanged; additional credit line of up to EUR 50 million 'to fund day-to-day activity and essential payments' and supplier payment plans", "The new line funds operations, not growth; the creditors became petitioners for a restructuring expert twelve months later"],
  ["Directors' conclusion", "Cash flows 'reasonably assured' for the coming years because new sales of stakes in renewable projects are expected in the short term", "Same wording the CNMC quoted for the 2025 accounts [S23]"],
], [18, 50, 32], { size: 16 }));
c.push(H2("21.8 Asset disposals in 2024 and receivables"));
c.push(Tbl(["Date", "Disposal (per notes 2.3 and 25)", "Price (EUR thousand)", "Pre-tax gain / (loss)", "Comment"], [
  ["17 Jan 2024", "Amaranta Energy, S.L.U. (by Capital Energy Power Industrial)", "273", "41", ""],
  ["3 Apr 2024", "CDP Edge Solutions Portugal and Quantum Water Portugal (by Infinita)", "10", "4", "Quantum-related"],
  ["10 Jun 2024", "Galerna Power Holding, S.L.U. — owner of Parque Eólico Tadeas, La Herrada Energy and 61.45% of Sol et Ventus Campanario, A.I.E. — sold to Equitix", "84,994", "38,614", "Press reported EUR 74 million for 'Galerna/Equifax' and EUR 81.5 million for 'two wind projects' [S28]; the accounts show 84,994 for Galerna and 81,500 for GCD 68/69. MEAG project debt and Nordex commitments transferred"],
  ["2 Aug 2024", "Green Capital Development 68 and 69, S.L.U. (Mareas I and II) sold by CE Green II", "81,500", "37,053", "Nordex contracts of EUR 64.414 million for 18 turbines signed November 2023"],
  ["13 Dec 2024", "La Encantada Energy, S.L.U. (Greening)", "2,383", "(589)", ""],
  ["Adjustments", "Dalia and Nolinda (prior-year sales) +3,272; Klima Energy Transition and Gesconsult Balian (187)", "—", "3,085", ""],
  ["Total 2024", "", "169,160", "78,206", "Cash collected 162,832 (cash flow statement)"],
  ["28 Dec 2023", "51 companies sold to Bro & Piky Holdings, S.L.U. (related party) and Atenea Energy", "10,539 + 1,000", "10,688", "Receivable of EUR 11.539 million at end-2023; related-party balances of about EUR 42.7 million at end-2024 (financial 22,246 + commercial 21,466) now collectable over five years"],
], [11, 37, 12, 12, 28], { size: 15, numCols: [2, 3], boldRows: [6] }));
c.push(P("Reading: the two Equitix transactions generated EUR 166.5 million of price and EUR 75.7 million of gains, i.e. the assets were carried at roughly EUR 91 million. Deferred consideration of EUR 27.1 million (23,752 non-current + 3,366 current) is payable as projects reach RTB. The December 2023 sale of 51 development companies to a related party for EUR 10.5 million, with EUR 42.7 million of balances left outstanding on five-year terms, deserves specific due diligence: it moved pipeline out of the consolidated perimeter (and out of the lenders' collateral, unless pledged) while leaving the group as an unsecured creditor of the buyer."));
c.push(H2("21.9 Deferred taxes and tax losses"));
c.push(D("Income tax was an income of EUR 14.725 million in 2024 (14.785 in 2023), almost entirely deferred: recognition of deferred tax assets on tax losses and on financial expense not yet deductible under the interest-limitation rule. Without this income the 2024 profit would have been EUR 6.849 million and the 2023 loss EUR 76.951 million."));
c.push(D("Deferred tax assets of EUR 61.632 million (19% of total assets) rest on management's forecast of taxable profits within ten years. Unused tax losses are EUR 139.178 million in Spain (indefinite carry-forward), EUR 213.909 million in Luxembourg (17 years; generated 2021-2024 in the Luxembourg holdings) and EUR 0.372 million in Portugal. The fiscal group 424/28 is headed by Capital Energy Global Assets, S.L., so part of the Spanish losses may belong economically to the wider founder group rather than to the consolidated perimeter."));
c.push(D("For a creditor-led restructuring the deferred tax assets are relevant in two ways: they inflate book equity (without them equity would be about EUR -80 million) and a change of control may restrict the use of tax losses."));
c.push(H2("21.10 Guarantees, commitments, litigation and related parties"));
c.push(Tbl(["Item", "Disclosure", "Implication"], [
  ["Technical guarantees", "322 guarantees for EUR 541.325 million (614.288 in 2023); 19 environmental guarantees for EUR 2.458 million; none for evacuation infrastructure", "Mostly guarantees to administrations for grid access and permits; forfeiture risk on projects that lose access rights (500 MW lost in Aragón in 2025 [S40])"],
  ["REER auction guarantees", "64 guarantees for EUR 103.916 million covering 1,854 MW awarded in the auctions of 25 January 2021 (586 MW, 29.480) and 19 October 2021 (1,269 MW, 74.436)", "Auction milestones (COD deadlines) are a contingent cash exposure of about EUR 0.056 million/MW"],
  ["Alfanar arbitration", "ICC request 29 November 2018 for EUR 7.531 million (SPA) and 5.713 million (guarantees); award notified 4 May 2021 ordering repayment plus costs and EUR 5.713 million if guarantees are executed; annulment rejected by the Paris Court of Appeal (14 February 2023); recognition granted by the Madrid High Court (18 July 2023); Alfanar claimed the EUR 5.713 million on 10 October 2024; provision of EUR 5.713 million booked", "Enforcement is live; the provision covers the guarantee claim but not any further interest or costs"],
  ["Other litigation", "Claims by former employees for long-term incentive payments; provision EUR 1.422 million; the 2021-2023 incentive plan (up to 50% of 2023 gross salary) was reversed (1.153)", "Minor"],
  ["Supply and sale commitments", "Nordex: 18 turbines, EUR 64.414 million (transferred with GCD 68/69); Statkraft: 10-year PPA for La Herrada (51 MW), transferred with Galerna; Atlantic Copper: 43,800 MWh/year for 10 years from a PV plant in Málaga; Cementos Alfa: MoU for 154 MW of wind output over 25 years", "The PPAs are an asset for the buyers of the plants; the Atlantic Copper and Cementos Alfa commitments remain with the group's development pipeline"],
  ["Related parties", "Bro & Piky Holdings, S.L.U. and subsidiaries (buyer of 51 companies in December 2023): receivables 21,733 non-current and 13,164 current, financial income 2,534 and services 3,422; Capital Energy Global Assets, S.L.: receivable 12,738, payable 5,355; directors declare no conflicts of interest and only arm's-length operations", "The identity of Bro & Piky's owners is not disclosed in the accounts; it should be verified at the Mercantile Registry, since it holds pipeline formerly in the group"],
  ["Auditor's fees", "PwC: EUR 308 thousand audit, 32 other services (2024); 439 and 91 in 2023", "—"],
], [16, 50, 34], { size: 15 }));
c.push(H2("21.11 What the accounts change in this report"));
c.push(Tbl(["Topic", "Previous versions (source)", "Audited accounts 2024", "Treatment in v4"], [
  ["Equity end-2023", "About EUR -50 million (press) [S28]", "EUR -59.850 million consolidated; parent -60.111", "Audited figure adopted"],
  ["Equity end-2024", "Not available; CNMC confirmed negative equity only for 2025", "EUR -18.919 million consolidated; parent -19.164", "New data point; 2025 negative equity now explained by the 2025 loss"],
  ["EBITDA 2024", "'Close to EUR 70 million' (press) [S30]", "Operating result 65.657 including gains of 78.206; underlying EBITDA about -10.2", "Press figure reclassified as non-recurring"],
  ["Debt", "EUR 190 + 50 million nominal with Incus/OTPP; total liabilities 392.47 at end-2025 per creditors [S22, S41]", "Gross financial debt 300.950 at end-2024; average cost 13.05%; interest capitalising; LTV 60% covenant; 3.8 GW pledged", "Debt table in Section 7.2 now anchored to audited data; the end-2025 figure is consistent with PIK accrual plus the 2025 line"],
  ["Sale prices 2024", "EUR 74 million (Galerna/Equifax) and EUR 81.5 million (Equitix) [S28]", "Galerna 84.994 (to Equitix); GCD 68/69 81.5; total 2024 proceeds 169.2", "Annex A updated; 'Equifax' in the press is a misreading of Equitix"],
  ["Equitix framework value", "EUR 650-1,000 million potential (press) [S06, S30]", "Offer of EUR 186.959 million for 350 MW with hybridisation, conditional on RTB", "The press range is replaced by the disclosed offer; the benchmark arithmetic in Section 20.4 (ceiling EUR 151 million) is of the same order"],
  ["Board composition", "A&M directors reported as joining in November 2025 [S30]", "Signatories on 29 September 2025 include Fernández, Cortés and Blanco; Paula Martínez Fernández is a fifth director", "Section 10.2 chronology corrected: appointment no later than September 2025"],
  ["Shareholder", "Travis Investment Solution 47 per CNMC (July 2026); founder as sole shareholder per press", "Capital Energy Global Assets, S.L. at 31 Dec 2024; Travis votes 99.99% on 21 Nov 2025", "Change of holding vehicle during 2025 recorded; beneficial owner still to be verified"],
  ["Cash", "EUR 80 million generated from disposals in 12 months to Oct 2026 (press) [S24]", "Cash 1.728 million at end-2024 after 162.8 million of 2024 proceeds were absorbed by debt repayment and operating losses", "Illustrates that sale proceeds flow to lenders (mandatory prepayment) rather than accumulating"],
  ["Headcount cost", "172 employees end-2024 [S03]", "Personnel expenses 6.583 million (11.866 in 2023)", "Consistent"],
], [16, 28, 30, 26], { size: 15 }));
c.push(Callout("Effect on the assessment", [
  "The audited accounts do not soften the conclusion of Sections 16 and 18; they quantify it. The group entered 2025 with EUR 1.7 million of cash, EUR 301 million of debt accruing at 13%, negative operating cash flow and negative equity, and with its viability resting on a EUR 187 million conditional framework with a single buyer. They also show that the A&M directors were in place and that the lenders had accepted a further extension three months before the accounts were signed, which makes the creditors' move to court in July 2026 the failure of a plan the auditor had considered reasonable in September 2025. For RPI the practical consequences are: (i) any asset acquired from the group is subject to the Incus/OTPP security over 3.8 GW and to mandatory-prepayment mechanics, so lender consent is a closing condition; (ii) the deferred consideration structure used with Equitix (payment on RTB) is the template the group will expect; (iii) the related-party perimeter (Bro & Piky, Capital Energy Global Assets, Quantum) holds pipeline and receivables that a restructuring plan may try to reach.",
]));

// ===================== BLOCK: ANNEXA rows (text rows to append) are handled in python =====================
c.push(MARK("END"));

const doc = new Document({
  creator: "Renewable Power International", title: "Addendum v4",
  styles: { default: { document: { run: { font: FONT, size: 21 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 30, bold: true, color: BLUE }, paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 25, bold: true, color: BLUE }, paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
    ] },
  sections: [{ properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: 1700, bottom: 1300, left: MARGIN, right: MARGIN } } }, children: c }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync("addendum.docx", buf); console.log("addendum written", buf.length); });
