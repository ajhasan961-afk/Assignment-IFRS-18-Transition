const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/mnt/skills/public/pptx/scripts/apply_theme.js");

const THEME = {
  name: "Saher IFRS 18",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E2430", lt1: "FFFFFF", dk2: "2E3440", lt2: "EEF3F7",
    accent1: "16324F", // navy
    accent2: "0B6B6A", // teal (investing; IFRS 18 periods)
    accent3: "8F5E0F", // amber (financing; assumptions)
    accent4: "A23B48", // brick
    accent5: "5B6B82", // slate
    accent6: "D9ECEB", // pale teal
    hlink: "0B6B6A", folHlink: "5B6B82",
  },
};
const HEX = THEME.colors;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.author = "Finance, Saher Distributors Limited (fictional)";
pres.title = "IFRS 18 transition: Audit Committee briefing";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

const U = {
  ifrs18page: "https://www.ifrs.org/issued-standards/list-of-standards/ifrs-18-presentation-and-disclosure-in-financial-statements/",
  ifrs18: "https://www.ifrs.org/content/dam/ifrs/publications/html-standards/english/2026/issued/ifrs18.html",
  sro: "https://www.secp.gov.pk/document/sro-2444-of-2025-adoption-of-ifrs-18-and-ifrs-19/",
  icap25: "https://icap.org.pk/view/?add=per%2Ficap%2Fannualreports%2F&file=Reports-of-the-Boards-2025.pdf",
  icap24: "http://www.icap.net.pk/wp-content/uploads/2024/05/IAS-12-Application-Guidance-on-Accounting-for-Minimum-Taxes-and-Final-Taxes.pdf",
  ed: "https://www.ifrs.org/content/dam/ifrs/project/presentation-of-tax-charges-that-substitute-for-income-taxes/ed-iasb-2026-2-presentation-tax-charges.pdf",
  ias8: "https://www.ifrs.org/content/dam/ifrs/publications/html-standards/english/2026/issued/ias8.html",
  ias7: "https://www.ifrs.org/content/dam/ifrs/publications/html-standards/english/2026/issued/ias7.html",
  secp: "https://www.secp.gov.pk/company-formation/running-a-company/accounts/",
  summary: "https://www.ifrs.org/content/dam/ifrs/project/primary-financial-statements/ifrs-standard/projectsummary-ifrs18-april2024.pdf",
  repo: "https://github.com/ajhasan961-afk/Assignment-IFRS-18-Transition",
};

// ---------- Layouts ----------
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: C.accent1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.0, w: 11.7, h: 1.6, fontFace: "Cambria", fontSize: 40, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.85, w: 11.7, h: 1.6, fontSize: 18, color: C.accent6, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  margin: [0.4, 0.5, 0.9, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9.6, h: 0.95, fontFace: "Cambria", fontSize: 24, bold: true, color: C.accent1, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: "Saher Distributors Limited (fictional)  ·  IFRS 18 transition  ·  Audit Committee  ·  Final draft, 15 December 2026", options: { x: 0.5, y: 7.1, w: 10.5, h: 0.25, fontSize: 10, color: C.accent5, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.1, w: 0.55, h: 0.25, fontSize: 10, color: C.accent5, align: "right" },
});

// ---------- Helpers ----------
// Colour roles. Red (accent4) is reserved for CONDITIONAL and high risk; purple only for proposed additions.
const PUR = "5E4B8B", GRN = "2E7D4F", CHAR = "2E3440", LGREY = "C5CCD6", MGREY = "6B7280";
const CHIP = {
  verified: { label: "SOURCED", col: GRN },
  illus: { label: "ILLUSTRATIVE · FY2026", col: HEX.accent1 },
  assume: { label: "ASSUMPTION / JUDGEMENT", col: HEX.accent3 },
  cond: { label: "CONDITIONAL SCENARIO", col: HEX.accent4 },
  internal: { label: "INTERNAL TARGETS", col: CHAR },
  added: { label: "PROPOSED ADDITION", col: PUR },
  open: { label: "NOT VERIFIED", col: MGREY, dash: true },
};
function chips(slide, kinds) {
  kinds.forEach((k, i) => {
    slide.addText(CHIP[k].label, {
      x: 10.45, y: 0.3 + i * 0.36, w: 2.38, h: 0.3, fontSize: 10, bold: true, color: CHIP[k].col,
      fill: { color: "FFFFFF" }, line: { color: CHIP[k].col, width: 1.25, dashType: CHIP[k].dash ? "dash" : "solid" }, align: "center", valign: "middle", margin: 0, isTextBox: true,
      shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, objectName: "Status chip " + CHIP[k].label,
    });
  });
}
function src(slide, parts) {
  const runs = [{ text: "Source: ", options: { bold: true, color: C.accent5 } }];
  parts.forEach((p, i) => {
    if (typeof p === "string") runs.push({ text: p, options: { color: C.accent5 } });
    else runs.push({ text: p.t, options: { color: C.accent2, hyperlink: { url: U[p.u], tooltip: "Open source" } } });
    if (i < parts.length - 1) runs.push({ text: "; ", options: { color: C.accent5 } });
  });
  slide.addText(runs, { x: 0.5, y: 6.68, w: 12.33, h: 0.38, fontSize: 10.5, valign: "top", margin: 0, isTextBox: true, objectName: "Source line" });
}
function card(slide, x, y, w, h, fill, name) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill, width: 0 }, objectName: name || "Card" });
}
function content(title, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(title, { placeholder: "title" });
  return s;
}
const TH = (t, o = {}) => ({ text: t, options: Object.assign({ bold: true, color: C.background1, fill: { color: C.accent1 } }, o) });
const TD = (t, o = {}) => ({ text: t, options: o });


function cond(slide, x, y, w, text) {
  slide.addText([{ text: "CONDITIONAL  ", options: { bold: true, color: C.accent4 } }, { text, options: { color: C.accent4 } }], {
    x, y, w, h: 0.3, fontSize: 10.5, fill: { color: C.background1 }, line: { color: HEX.accent4, width: 1 }, align: "left", valign: "middle",
    margin: [0, 6, 0, 6], isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, objectName: "Conditional tag",
  });
}

const BRD = { type: "solid", pt: 0.5, color: "C9D3DD" };
const R = { align: "right" };
const shade = (o = {}) => Object.assign({ bold: true, fill: { color: HEX.accent6 } }, o);
const AMD = "amended by IFRS 18, App. D";

// =========================================================
// 1. Title
pres.addSection({ title: "Opening" });
{
  const s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Opening" });
  s.addText("IFRS 18 transition: decisions for the Audit Committee", { placeholder: "title" });
  s.addText([
    { text: "20-minute item: about 13½ minutes of presentation and 6½ minutes for discussion and resolutions", options: { breakLine: true } },
    { text: "Position at 15 December 2026  ·  Rs million  ·  Saher Distributors Limited is fictional; figures come from the assignment facts", options: { breakLine: true } },
    { text: "Source documents: approved CFO paper (14 December 2026) and transition manual (15 December 2026)", options: {} },
  ], { placeholder: "body" });
  const legend = ["verified", "illus", "assume", "cond", "internal", "added", "open"];
  s.addText("How to read the status tags on each slide", { x: 0.8, y: 5.55, w: 8, h: 0.3, fontSize: 12, bold: true, color: C.accent6, margin: 0, isTextBox: true });
  legend.forEach((k, i) => {
    s.addText(CHIP[k].label, { x: 0.8 + (i % 4) * 2.95, y: 5.95 + Math.floor(i / 4) * 0.42, w: 2.8, h: 0.32, fontSize: 10, bold: true, color: CHIP[k].col, fill: { color: "FFFFFF" }, line: { color: CHIP[k].col, width: 1.25, dashType: CHIP[k].dash ? "dash" : "solid" }, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08 });
  });
  s.addNotes(
`[0:30] This item asks the Committee for decisions on the IFRS 18 transition. I will take about 13½ minutes and leave about 6½ for discussion and the resolutions on slide 12.

How to read the slides: the tag in the top-right corner says what kind of content the slide holds. SOURCED: rests on the standard or regulator text cited at the foot of the slide. ILLUSTRATIVE: FY2026 figures standing in for FY2027, which do not exist yet. ASSUMPTION / JUDGEMENT: awaiting approval. CONDITIONAL SCENARIO: depends on a fact not yet confirmed. INTERNAL TARGETS: management dates from the CFO paper. PROPOSED ADDITION: something this deck proposes that is not in the CFO paper or manual. Slides 14 to 16 (A1 to A3) are an appendix and will not be presented.`);
}

// =========================================================
// 2. Executive summary and decisions
{
  const s = content("IFRS 18 changes how results are presented, not the results: five decisions sought", "Opening");
  chips(s, ["verified", "illus"]);
  const stats = [
    ["1,060", "Profit for the year: unchanged", "Presentation and disclosure only; recognition and measurement stay with other Standards (IFRS 18.1, 4)."],
    ["FY2028", "First IFRS 18 year, to 30 June 2028", "FY2027 is restated; the first IFRS 18 quarterly report is for the quarter to 30 September 2027 (IFRS 18.C1, C2–C3, C4–C5)."],
    ["(180)", "Operating profit and EBITDA (FY2026)", "Investment income moves to investing (IFRS 18.53(b)–(c), 70): operating profit 1,845 → 1,665; EBITDA 2,145 → 1,965 (IFRS 18.118(b)). Covenant effect is conditional: slide 6."],
  ];
  stats.forEach((r, i) => {
    const y = 1.45 + i * 1.68;
    card(s, 0.5, y, 6.9, 1.5, C.background2, "Key message " + (i + 1));
    s.addText(r[0], { x: 0.65, y: y + 0.15, w: 1.95, h: 1.2, fontFace: "Cambria", fontSize: 30, bold: true, color: i === 2 ? C.accent3 : C.accent1, valign: "middle", margin: 0, isTextBox: true });
    s.addText([
      { text: r[1], options: { bold: true, color: C.accent1, fontSize: 15, breakLine: true } },
      { text: r[2], options: { color: C.text1, fontSize: 13 } },
    ], { x: 2.7, y: y + 0.1, w: 4.55, h: 1.3, valign: "middle", margin: 0, isTextBox: true });
  });
  card(s, 7.7, 1.45, 5.13, 4.86, C.accent1, "Decisions panel");
  s.addText("Resolutions sought (slide 12)", { x: 7.95, y: 1.58, w: 4.7, h: 0.42, fontFace: "Cambria", fontSize: 17, bold: true, color: C.background1, margin: 0, isTextBox: true });
  const ds = [
    ["D1", "Approve in principle the category mapping and judgements J1–J7; signed policy by 31 March 2027"],
    ["D2", "Endorse the plan, owners and timetable (recommendations 1–9)"],
    ["D3", "Covenant: receive the lender's reply on definitions before the March 2027 meeting"],
    ["D4", "Controls: management to bring the control design with the policy"],
    ["D5", "Progress report at each meeting until the first IFRS 18 quarter is approved"],
  ];
  ds.forEach((d, i) => {
    const y = 2.12 + i * 0.8;
    s.addText(d[0], { x: 7.95, y: y + 0.05, w: 0.55, h: 0.5, fill: { color: i < 2 ? "FFFFFF" : PUR }, line: { color: "FFFFFF", width: 1 }, color: i < 2 ? C.accent1 : C.background1, bold: true, fontSize: 13, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.OVAL });
    s.addText(d[1], { x: 8.65, y, w: 4.0, h: 0.68, fontSize: 12.5, color: C.background1, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText([{ text: "White badge: ", options: { bold: true, color: "FFFFFF" } }, { text: "from the CFO paper    ", options: {} }, { text: "Purple badge: ", options: { bold: true, color: "CFC5EE" } }, { text: "proposed addition", options: {} }],
    { x: 7.95, y: 5.95, w: 4.7, h: 0.28, fontSize: 10.5, color: C.accent6, margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.1, 4, 53(b)–(c), 70, 118(b), C1, C2–C3, C4–C5", u: "ifrs18" }, { t: "SECP, 2025, p. 1", u: "sro" }, "figures and recommendations: CFO paper, sections 1, 5 and 7"]);
  s.addNotes(
`[1:30] Three messages. First, profit for the year of 1,060 does not change: IFRS 18 is about presentation. Our underlying profitability and cash generation are unaffected.

Second, our first IFRS 18 year is the year to 30 June 2028. FY2027 is restated, and the switch reaches the market first through the quarterly report to 30 September 2027.

Third, two headline measures fall by 180 on FY2026 figures, because bank and T-bill income and dividends move out of operating profit into investing. That reduces covenant headroom if the covenant follows the published accounts.

On the right are the five resolutions we will come back to on slide 12. D1 and D2 come from the CFO paper. D3 to D5 are additions proposed in this deck for the Committee's oversight.`);
}

// =========================================================
// 3. When it applies
pres.addSection({ title: "What changes" });
{
  const s = content("IFRS 18 applies from the year ending 30 June 2028; FY2027 becomes the restated comparative", "What changes");
  chips(s, ["verified"]);
  const y0 = 1.95;
  s.addText("1 January 2027: effective date (periods beginning on or after)", { x: 4.2, y: y0 - 0.5, w: 6, h: 0.3, fontSize: 12.5, bold: true, color: C.text2, margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 4.85, y: y0 - 0.18, w: 0, h: 1.4, line: { color: CHAR, width: 2, dashType: "dash" }, objectName: "Effective date marker" });
  const bars = [
    [0.5, 2.95, MGREY, "FY2026", "to 30 Jun 2026 · IAS 1", "Illustrative figures in this deck"],
    [3.5, 4.1, C.accent5, "FY2027", "1 Jul 2026 – 30 Jun 2027", "Published under IAS 1; restated as the comparative"],
    [7.65, 5.18, C.accent2, "FY2028", "1 Jul 2027 – 30 Jun 2028", "First IFRS 18 annual period; first IFRS 18 quarter to 30 Sep 2027"],
  ];
  bars.forEach(([x, w, col, a, b, c]) => {
    card(s, x, y0, w, 1.05, col, a + " bar");
    s.addText([{ text: a + "  ", options: { bold: true, fontSize: 16 } }, { text: b, options: { fontSize: 12.5, breakLine: true } }, { text: c, options: { fontSize: 12.5 } }],
      { x: x + 0.15, y: y0 + 0.08, w: w - 0.3, h: 0.9, color: C.background1, valign: "middle", margin: 0, isTextBox: true });
  });
  const facts = [
    ["Rule", "IFRS 18 replaces IAS 1 for annual periods beginning on or after 1 January 2027. Saher's FY2027 begins on 1 July 2026, so FY2028 is the first IFRS 18 year. Early application is permitted if disclosed; the plan assumes none.", "IFRS 18.C1, C8"],
    ["Transition", "Retrospective: FY2027 is restated, and the FY2028 annual report reconciles each FY2027 line item between IFRS 18 and IAS 1.", "IFRS 18.C2–C3"],
    ["Pakistan", "ICAP's Accounting Standards Board recommended adoption; ICAP's Council approved it in August 2025 and recommended it to SECP. SECP's S.R.O. 2444(I)/2025 (12 December 2025) adopts IFRS 18 from 1 January 2027 and limits IFRS 19 to unlisted subsidiaries without public accountability, so Saher, a listed company, applies IFRS 18 in full.", "ICAP, 2025, pp. 162–163; SECP, 2025, p. 1"],
  ];
  facts.forEach((f, i) => {
    const y = 3.35 + i * 1.07;
    card(s, 0.5, y, 12.33, 0.95, C.background2, "Fact " + f[0]);
    s.addText(f[0], { x: 0.7, y, w: 1.6, h: 0.95, fontSize: 15, bold: true, color: C.accent1, valign: "middle", margin: 0, isTextBox: true });
    s.addText([{ text: f[1] + "  ", options: { color: C.text1 } }, { text: f[2], options: { italic: true, color: C.accent2, fontSize: 11 } }],
      { x: 2.3, y, w: 10.35, h: 0.95, fontSize: 13, valign: "middle", margin: 0, isTextBox: true });
  });
  src(s, [{ t: "IFRS 18.C1–C3, C8", u: "ifrs18" }, { t: "SECP, S.R.O. 2444(I)/2025, p. 1", u: "sro" }, { t: "ICAP, 2025, pp. 162–163", u: "icap25" }, "no early application: manual, Transition timetable"]);
  s.addNotes(
`[0:45] IFRS 18 applies to periods beginning on or after 1 January 2027 (C1). Our FY2027 begins on 1 July 2026, so our first IFRS 18 year is FY2028. Because the standard is applied retrospectively, FY2027 must be restated, with a line-by-line reconciliation to IAS 1 in the FY2028 report (C2–C3).

In Pakistan, ICAP's Accounting Standards Board recommended adoption, ICAP's Council approved it in August 2025 and recommended it to SECP, and SECP's S.R.O. 2444(I)/2025 gives it legal effect. As a listed company we apply IFRS 18 in full. One caveat: our copy of the S.R.O. has not yet been compared with SECP's published PDF.`);
}

// =========================================================
// 4. Categories
{
  const s = content("Every income and expense item goes into one of five categories, with three required subtotals", "What changes");
  chips(s, ["verified", "illus"]);
  const cats = [
    ["Operating", "1,665", C.accent1, "Default category: revenue, cost of sales, distribution and administrative expenses; scrap sales 100; vehicle gain 30; WPPF and WWF (70); exchange loss (25)", "IFRS 18.52, B42"],
    ["Investing", "255", C.accent2, "Share of profit of associate 75 (53(a), 55(a), B43(a)); bank deposits and T-bills 140 (53(b)/(c), 56); dividends from listed shares 40 (53(c), B46(a), B47(b))", "IFRS 18.53–54"],
    ["Financing", "(410)", C.accent3, "Interest on running finance and term loan (350); interest on lease liabilities (60)", "IFRS 18.59–61"],
    ["Income taxes", "(450)", C.accent5, "All 450 assumed to be IAS 12 income tax (judgement J7)", "IFRS 18.67"],
    ["Discontinued", "nil", MGREY, "None in the facts", "IFRS 18.68"],
  ];
  cats.forEach((c, i) => {
    const x = 0.5 + i * 2.5, y = 1.45, w = 2.33;
    card(s, x, y, w, 3.15, C.background2, c[0] + " card");
    s.addText(c[0], { x, y, w, h: 0.5, fill: { color: c[2] }, color: C.background1, bold: true, fontSize: 15, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08 });
    s.addText(c[1], { x: x + 0.1, y: y + 0.6, w: w - 0.2, h: 0.65, fontFace: "Cambria", fontSize: 28, bold: true, color: c[2], align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText(c[3], { x: x + 0.15, y: y + 1.25, w: w - 0.3, h: 1.5, fontSize: 11.5, color: C.text1, valign: "top", margin: 0, isTextBox: true });
    s.addText(c[4], { x: x + 0.15, y: y + 2.78, w: w - 0.3, h: 0.3, fontSize: 11, italic: true, color: C.accent2, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText("Required subtotals (IFRS 18.69–72)", { x: 0.5, y: 4.82, w: 5, h: 0.35, fontSize: 14, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  const subs = [["Operating profit", "1,665"], ["Profit before financing and income taxes", "1,920"], ["Profit for the year", "1,060"]];
  subs.forEach((t, i) => {
    const x = 0.5 + i * 3.0;
    s.addShape(pres.shapes.CHEVRON, { x, y: 5.25, w: 2.9, h: 1.0, fill: { color: i === 2 ? CHAR : C.accent1 }, line: { color: HEX.lt1, width: 0 }, objectName: "Subtotal " + t[0] });
    s.addText([{ text: t[1], options: { bold: true, fontSize: 17, breakLine: true } }, { text: t[0], options: { fontSize: 11 } }],
      { x: x + 0.45, y: 5.28, w: 2.05, h: 0.95, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText([
    { text: "Why the rules are simple for Saher: ", options: { bold: true, color: C.accent1 } },
    { text: "it has no main business activity of investing in assets or financing customers (IFRS 18.49, B30–B41), so the paragraph 73 exception does not apply (IFRS 18.73).", options: { color: C.text1 } },
  ], { x: 9.6, y: 4.85, w: 3.23, h: 1.55, fontSize: 12.5, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.47, 49, 52, 53–54, 59–61, 67, 68, 69–72, 73, B30–B41, B42", u: "ifrs18" }, "mapping and totals: CFO paper, Table 4.1; manual, Tables 11–12"]);
  s.addNotes(
`[0:45] Every item now goes into one of five categories (IFRS 18.47). Because we neither invest nor finance customers as a main business, the rules are simple: operating is the default, 1,665 on FY2026 figures; investing holds the associate, deposits and T-bills, and dividends, 255; financing holds borrowing and lease interest, 410; income taxes, 450.

Three subtotals become mandatory: operating profit 1,665, profit before financing and income taxes 1,920, and profit for the year 1,060. The full line-by-line statement is in Appendix slide A1.`);
}

// =========================================================
// 5. Financial impact
pres.addSection({ title: "Financial impact" });
{
  const s = content("Financial impact: 180 moves out of operating profit; profit for the year and cash are unchanged", "Financial impact");
  chips(s, ["illus", "cond"]);
  const steps = [
    ["IAS 1 operating profit", 1845, "total", LGREY],
    ["Bank and T-bill income", -140, "delta", C.accent2],
    ["Dividends", -40, "delta", C.accent2],
    ["IFRS 18 operating profit", 1665, "total", C.accent1],
    ["Investing (75 + 140 + 40)", 255, "delta", C.accent2],
    ["Profit before financing and income taxes", 1920, "total", C.accent1],
    ["Financing", -410, "delta", C.accent3],
    ["Profit before taxation", 1510, "total", C.accent1],
    ["Income taxes", -450, "delta", C.accent5],
    ["Profit for the year", 1060, "total", CHAR],
  ];
  s.addText("Bridge: IAS 1 operating profit to profit for the year (FY2026, Rs m)", { x: 0.5, y: 1.4, w: 7.5, h: 0.32, fontSize: 13, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  const x0 = 0.5, base = 5.2, scale = 3.0 / 1920, step = 0.76, bw = 0.54;
  s.addShape(pres.shapes.LINE, { x: x0, y: base, w: step * steps.length, h: 0, line: { color: "9AA7B5", width: 1 }, objectName: "Bridge baseline" });
  let run = 0;
  steps.forEach((st, i) => {
    const [label, v, kind, col] = st;
    let top, h;
    if (kind === "total") { run = v; top = base - v * scale; h = v * scale; }
    else { const a = run, b = run + v; top = base - Math.max(a, b) * scale; h = Math.abs(v) * scale; run = b; }
    const x = x0 + i * step + (step - bw) / 2;
    s.addShape(pres.shapes.RECTANGLE, { x, y: top, w: bw, h: Math.max(h, 0.03), fill: { color: col }, line: { color: col, width: 0 }, objectName: "Bridge bar " + label });
    const txt = kind === "total" ? v.toLocaleString("en-US") : (v > 0 ? "+" : "(") + Math.abs(v).toLocaleString("en-US") + (v > 0 ? "" : ")");
    s.addText(txt, { x: x - 0.12, y: top - 0.3, w: bw + 0.24, h: 0.27, fontSize: 12, bold: true, color: C.text1, align: "center", margin: 0, isTextBox: true });
    s.addText(label, { x: x0 + i * step, y: base + 0.06, w: step - 0.03, h: 0.95, fontSize: 10.5, color: C.text1, align: "center", valign: "top", margin: 0, isTextBox: true });
  });
  s.addText([{ text: "■ ", options: { color: C.accent2 } }, { text: "investing  " }, { text: "■ ", options: { color: C.accent3 } }, { text: "financing  " }, { text: "■ ", options: { color: C.accent5 } }, { text: "income taxes  " }, { text: "■ ", options: { color: C.accent1 } }, { text: "IFRS 18 subtotal  " }, { text: "■ ", options: { color: LGREY } }, { text: "IAS 1 subtotal  " }, { text: "■ ", options: { color: CHAR } }, { text: "profit for the year" }],
    { x: 0.5, y: 6.25, w: 7.6, h: 0.28, fontSize: 10.5, color: C.accent5, margin: 0, isTextBox: true });
  const rows = [
    [TH("Measure (FY2026)"), TH("IAS 1", R), TH("IFRS 18", R), TH("Change")],
    [TD("Operating profit"), TD("1,845", R), TD("1,665", R), TD("(180) moved to investing", { bold: true })],
    [TD("Profit before financing and income taxes"), TD("–", R), TD("1,920", R), TD("New subtotal")],
    [TD("Profit before taxation"), TD("1,510", R), TD("1,510", R), TD("nil; conditional on J7 (no levy)", { color: C.accent4, italic: true })],
    [TD("Profit for the year", shade()), TD("1,060", shade(R)), TD("1,060", shade(R)), TD("nil", shade())],
    [TD("EBITDA"), TD("2,145", R), TD("1,965", R), TD("(180) re-based", { bold: true })],
    [TD("Covenant cover (min. 4×)"), TD("5.23×", R), TD("4.79×", R), TD("Conditional on J6 (floating)", { color: C.accent4, italic: true })],
    [TD("Net change in cash"), TD("–", R), TD("–", R), TD("nil; flows reclassified")],
  ];
  s.addTable(rows, { x: 8.3, y: 1.4, w: 4.53, colW: [1.9, 0.68, 0.72, 1.23], fontSize: 12, color: HEX.dk1, rowH: 0.47, border: BRD, valign: "middle", margin: [0, 0.06, 0, 0.06], objectName: "Impact summary table" });
  card(s, 8.3, 5.4, 4.53, 1.15, C.accent1, "Message box");
  s.addText("No income is lost and performance is unchanged (IFRS 18.1, 4): the 180 is bank and T-bill income and dividends presented in investing (IFRS 18.53(b)–(c), 70).",
    { x: 8.45, y: 5.45, w: 4.25, h: 1.05, fontSize: 12, color: C.background1, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.1, 4, 52, 53(b)–(c), 59–61, 67, 69–72, 118(b)", u: "ifrs18" }, { t: "IAS 7.18(b), 34A", u: "ifrs18" }, "figures: CFO paper, sections 1, 4.2–4.5, 5; manual, Tables 13–15, 17–18, 21"]);
  s.addNotes(
`[1:30] This is the financial impact on one page, on FY2026 figures.

The bridge: today's operating profit of 1,845 loses bank and T-bill income of 140 and dividends of 40 to the investing category, giving IFRS 18 operating profit of 1,665. Add back investing of 255 and we reach the new subtotal of 1,920. After financing 410 and tax 450, profit for the year is 1,060, exactly as today.

The table on the right summarises what the Committee will see. Operating profit and EBITDA each fall by 180. Profit before tax and profit for the year do not change, unless some of our tax turns out to be a levy (J7). Covenant cover falls to 4.79 times only if the covenant follows the published accounts (J6), so that row is marked as conditional. Cash is unchanged; only its classification moves.`);
}

// =========================================================
// 6. Covenant
{
  const s = content("Loan covenant: passes in both modelled scenarios on FY2026 figures; headroom depends on the lender's definition", "Financial impact");
  chips(s, ["illus", "cond"]);
  s.addChart(pres.charts.BAR, [{ name: "Cover (times)", labels: ["Scenario B: frozen (IAS 1)", "Scenario A: floating (IFRS 18)", "Covenant minimum"], values: [5.23, 4.79, 4.0] }], {
    x: 0.5, y: 1.4, w: 5.5, h: 3.3, barDir: "bar", chartColors: [HEX.accent5, HEX.accent1, CHAR],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 13, dataLabelFontBold: true, dataLabelColor: HEX.dk1, dataLabelFormatCode: "0.00\"×\"", dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: HEX.dk1, catAxisLabelFontSize: 11.5, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 6,
    valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    showTitle: true, title: "EBITDA ÷ finance costs (FY2026)", titleFontSize: 13, titleColor: HEX.accent1, titleFontFace: "+mn-lt",
    barGapWidthPct: 55, catAxisOrientation: "maxMin", objectName: "Covenant cover chart",
  });
  const rows = [
    [TH("FY2026, Rs m"), TH("A: floating", R), TH("B: frozen", R)],
    [TD("Operating profit"), TD("1,665", R), TD("1,845", R)],
    [TD("Depreciation and amortisation"), TD("300", R), TD("300", R)],
    [TD("EBITDA", { bold: true }), TD("1,965", { align: "right", bold: true }), TD("2,145", { align: "right", bold: true })],
    [TD("Finance costs (incl. leases)"), TD("410", R), TD("410", R)],
    [TD("Headroom above 1,640", shade()), TD("325 (16.5%)", shade(R)), TD("505 (23.5%)", shade(R))],
  ];
  s.addTable(rows, { x: 0.5, y: 4.85, w: 5.5, colW: [2.5, 1.5, 1.5], fontSize: 12, color: HEX.dk1, rowH: 0.29, border: BRD, valign: "middle", margin: [0, 0.06, 0, 0.06], objectName: "Covenant table" });
  const sc = [
    ["A", "Floating: follows the published accounts", "Assumed (J6). Cover 4.79×; EBITDA could fall by 325 (16.5%) before breach. Use the IFRS 18 figures.", C.accent1],
    ["B", "Frozen: standards fixed at signing", "Cover 5.23×; headroom 505 (23.5%). Keep the IAS 1 mapping and run a second calculation for each test period.", C.accent5],
    ["C", "Any other definition", "For example different finance costs: recalculate, record in the judgement log and refer to the CFO before the next test.", CHAR],
  ];
  const tagT = ["assumed (J6); loan agreement not seen", "if the agreement fixes standards at signing", "not modelled; depends on wording"];
  sc.forEach((c, i) => {
    const y = 1.4 + i * 1.32;
    card(s, 6.35, y, 6.48, 1.2, C.background2, "Scenario " + c[0]);
    s.addText(c[0], { x: 6.5, y: y + 0.3, w: 0.6, h: 0.6, fill: { color: c[3] }, color: C.background1, bold: true, fontSize: 18, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.OVAL });
    s.addText([{ text: c[1], options: { bold: true, color: C.accent1, fontSize: 13.5, breakLine: true } }, { text: c[2], options: { color: C.text1, fontSize: 12.5 } }],
      { x: 7.25, y: y + 0.17, w: 5.45, h: 1.0, valign: "middle", margin: 0, isTextBox: true });
    cond(s, 9.0, y - 0.13, 3.75, tagT[i]);
  });
  card(s, 6.35, 5.38, 6.48, 1.17, C.accent1, "Committee question");
  s.addText([{ text: "For the Committee (D3, proposed addition): ", options: { bold: true, color: "CFC5EE" } },
    { text: "the CFO writes to the lender by 31 January 2027, with agreement by 30 June 2027. We propose the reply is reported before the March 2027 meeting. FY2026 figures only: actual tests use test-period figures.", options: { color: C.background1 } }],
    { x: 6.55, y: 5.43, w: 6.1, h: 1.07, fontSize: 12, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.118(b)", u: "ifrs18" }, "loan agreement not seen (J6); figures: CFO paper, sections 4.3 and 5, recommendation 4; manual, Table 18"]);
  s.addNotes(
`[1:30] The covenant requires EBITDA of at least 4 times finance costs: 1,640 on finance costs of 410. We have not seen the agreement's definitions, so there are three scenarios.

A, our working assumption J6: the covenant follows the published accounts. EBITDA is re-based to the IFRS 18.118(b) subtotal, 1,965, and cover is 4.79 times. EBITDA could fall by 325, or 16.5%, before a breach.

B: the agreement freezes the standards at signing. Cover stays at 5.23 times, but we must keep the IAS 1 mapping and run a second calculation each test period.

C: any other definition, for example different finance costs. We would recalculate and refer it to the CFO before the next test.

The covenant passes in A and B on FY2026 figures. The weakening in A is presentation only. The CFO's letter goes by 31 January; we propose the reply comes to this Committee before the March meeting.`);
}

// =========================================================
// 7. Disclosures: MPM and nature of expense
{
  const s = content("Two new disclosures: a management-defined performance measure (MPM) note and a nature-of-expense note", "Financial impact");
  chips(s, ["illus", "assume", "open"]);
  // left: MPM
  s.addText("Management-defined performance measure (MPM)", { x: 0.5, y: 1.42, w: 6, h: 0.35, fontSize: 15, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  s.addText([{ text: "If used in investor presentations or press releases (not oral briefings or social media), Adjusted profit after tax needs one note: why it is useful, how it is calculated, a reconciliation, tax and non-controlling-interest effects, the tax method, and a statement that MPMs may not be comparable with other entities'.  ", options: { color: C.text1 } }, { text: "IFRS 18.117, 122–123, B119", options: { italic: true, color: C.accent2, fontSize: 11 } }],
    { x: 0.5, y: 1.8, w: 6.0, h: 0.78, fontSize: 11, valign: "top", margin: 0, isTextBox: true });
  const mrows = [
    [TH("Reconciliation (FY2026)"), TH("Rs m", R)],
    [TD("Profit for the year (IFRS 18.69(c))"), TD("1,060.0", R)],
    [TD("Less: gain on disposal of delivery vehicles"), TD("(30.0)", R)],
    [TD("Income tax effect of the reconciling item at 25% (J4)"), TD("7.5", R)],
    [TD("Effect on non-controlling interests (assumed nil)"), TD("nil", R)],
    [TD("Adjusted profit after tax", shade()), TD("1,037.5", shade(R))],
  ];
  cond(s, 0.5, 2.6, 6.0, "an MPM only if used in written public communications (IFRS 18.B119)");
  s.addTable(mrows, { x: 0.5, y: 2.95, w: 6.0, colW: [4.6, 1.4], fontSize: 12.5, color: HEX.dk1, rowH: 0.38, border: BRD, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "MPM reconciliation" });
  card(s, 0.5, 5.4, 6.0, 1.12, C.background2, "MPM open points");
  s.addText([{ text: "Open: ", options: { bold: true, color: C.accent3 } }, { text: "whether the measure appears in written material is not confirmed; 25% is an illustrative statutory rate assumed for this assignment (the facts give no tax rate). EBITDA on the 118(b) basis needs no MPM note. If an MPM is used, its disclosures also go in the quarterly reports (IAS 34.16A(m)).", options: { color: C.text1 } }],
    { x: 0.65, y: 5.45, w: 5.7, h: 1.02, fontSize: 12, valign: "middle", margin: 0, isTextBox: true });
  // right: nature
  s.addText("Nature-of-expense note (expenses stay by function)", { x: 6.85, y: 1.42, w: 6, h: 0.35, fontSize: 15, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  s.addText([{ text: "Describe each function line, and give depreciation, amortisation, employee benefits, impairments and inventory write-downs by line item. Mixed lines such as \"Other income\" must be split.  ", options: { color: C.text1 } }, { text: "IFRS 18.41–42, 82(b), 83, B25–B26", options: { italic: true, color: C.accent2, fontSize: 11 } }],
    { x: 6.85, y: 1.8, w: 5.98, h: 1.05, fontSize: 12, valign: "top", margin: 0, isTextBox: true });
  const nrows = [
    [TH("Nature total"), TH("Rs m", R), TH("Function line(s), from the facts")],
    [TD("Depreciation"), TD("280", R), TD("Distribution (vehicles); rest not given", { italic: true, color: C.text2 })],
    [TD("Amortisation"), TD("20", R), TD("Administrative (software)")],
    [TD("Employee benefits"), TD("1,150", R), TD("Split not given", { italic: true, color: C.text2 })],
    [TD("Impairment losses (IAS 36)"), TD("assumed nil", R), TD("–")],
    [TD("Inventory write-downs"), TD("45", R), TD("Cost of sales")],
  ];
  s.addTable(nrows, { x: 6.85, y: 2.95, w: 5.98, colW: [1.95, 1.2, 2.83], fontSize: 12.5, color: HEX.dk1, rowH: 0.38, border: BRD, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "Nature note table" });
  card(s, 6.85, 5.4, 5.98, 1.12, C.background2, "Nature data gap");
  s.addText([{ text: "Data gap: ", options: { bold: true, color: C.text2 } }, { text: "cost-centre analysis of depreciation and employee benefits, and any capitalised amounts (IFRS 18.B84(b)), due from Head of Costing / FP&A by 31 March 2027.", options: { color: C.text1 } }],
    { x: 7.0, y: 5.45, w: 5.7, h: 1.02, fontSize: 12, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.41–42, 69(c), 82(b), 83, 117–123, B25–B26, B84(b), B119, B141(a)", u: "ifrs18" }, { t: "IAS 34.16A(m)", u: "ifrs18" }, "figures: CFO paper, sections 4.3–4.4; manual, Tables 16, 19"]);
  s.addNotes(
`[1:00] Two new notes. On the left: if Adjusted profit after tax is used in written investor material, it becomes a management-defined performance measure and needs one note: why it is useful, how it is calculated, a reconciliation with tax and non-controlling-interest effects, the tax method, and a statement that such measures may not be comparable. On FY2026 figures that gives 1,037.5, using 25%, an illustrative statutory rate assumed for this assignment; the facts give no tax rate. We still need to confirm whether the measure is used in writing, and the actual rate. Re-based EBITDA is a listed subtotal, so it needs no such note.

On the right: we keep presenting expenses by function, but must disclose the nature of expenses by line item. We know where amortisation and inventory write-downs sit, but not the split of depreciation or of employee benefits of 1,150. Costing will provide it by 31 March 2027.`);
}

// =========================================================
// 8. Cash flow
{
  const s = content("Cash flows are reclassified, not reduced: the net change in cash is nil", "Financial impact");
  chips(s, ["illus", "verified"]);
  const tiles = [["+220", "Operating", C.accent1], ["+175", "Investing", C.accent2], ["(395)", "Financing", C.accent3], ["nil", "Net change in cash", CHAR]];
  tiles.forEach((t, i) => {
    const x = 0.5 + i * 3.13;
    card(s, x, 1.42, 2.95, 1.2, t[2], "Tile " + t[1]);
    s.addText([{ text: t[0], options: { bold: true, fontSize: 26, fontFace: "Cambria", breakLine: true } }, { text: t[1], options: { fontSize: 13 } }],
      { x, y: 1.42, w: 2.95, h: 1.2, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  });
  const rows = [
    [TH("Cash flow (FY2026)"), TH("Rs m", R), TH("Today"), TH("IFRS 18"), TH("Rule")],
    [TD("Interest paid"), TD("(395)", R), TD("Operating"), TD("Financing", { bold: true }), TD("IAS 7.34A(a)")],
    [TD("Interest received"), TD("135", R), TD("Operating"), TD("Investing", { bold: true }), TD("IAS 7.34A(b)")],
    [TD("Dividends received"), TD("40", R), TD("Operating"), TD("Investing", { bold: true }), TD("IAS 7.34A(b)")],
    [TD("Dividends paid"), TD("(300)", R), TD("Financing"), TD("Financing"), TD("IAS 7.33A")],
  ];
  s.addTable(rows, { x: 0.5, y: 2.85, w: 7.6, colW: [2.2, 1.0, 1.4, 1.4, 1.6], fontSize: 13, color: HEX.dk1, rowH: 0.55, border: BRD, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "Cash flow moves table" });
  card(s, 8.4, 2.85, 4.43, 2.75, C.background2, "Starting point card");
  s.addText([{ text: "New starting point  ", options: { bold: true, color: C.accent1, fontSize: 14 } }, { text: "IAS 7.18(b), 20", options: { italic: true, color: C.accent2, fontSize: 11, breakLine: true } },
    { text: "Operating profit, not profit before tax:", options: { color: C.text1, breakLine: true } },
    { text: "1,510 + 410 − 180 − 75 = 1,665", options: { color: C.accent1, bold: true, fontSize: 15 } }],
    { x: 8.6, y: 2.95, w: 4.1, h: 2.55, fontSize: 13, valign: "middle", margin: 0, isTextBox: true });
  s.addText([{ text: "Timing: ", options: { bold: true, color: C.accent1 } }, { text: "the IAS 7 amendments apply with IFRS 18, so first in FY2028, with FY2027 restated (IAS 7.64; IFRS 18.31). ", options: { color: C.text1 } },
    { text: "Not in the facts: ", options: { bold: true, color: C.text2 } }, { text: "current section totals, working capital, tax paid and disposal proceeds, so only the changes are shown. A higher operating cash flow is a presentation effect, not better performance.", options: { color: C.text1 } }],
    { x: 0.5, y: 5.8, w: 12.33, h: 0.8, fontSize: 12.5, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IAS 7.18(b), 20, 33A, 34A, 64", u: "ifrs18" }, { t: "IFRS 18.31", u: "ifrs18" }, "figures: CFO paper, section 4.5; manual, Tables 21–22"]);
  s.addNotes(
`[0:45] The cash flow statement changes through IFRS 18's amendments to IAS 7. The indirect method starts from operating profit (IAS 7.18(b)). With no specified main business activity, interest paid moves to financing, and interest and dividends received move to investing (IAS 7.34A).

On FY2026 flows, operating cash flow rises by 220, investing by 175 and financing falls by 395: the net change in cash is nil. We should not describe the higher operating cash flow as an improvement in investor material.`);
}

// =========================================================
// 9. Comparative and quarterly reporting
pres.addSection({ title: "Implementation" });
{
  const s = content("The first IFRS 18 report is the quarter to 30 September 2027, so FY2027 data is needed now", "Implementation");
  chips(s, ["verified"]);
  const rows = [
    [TH("Report"), TH("Basis"), TH("What it must contain"), TH("Statutory deadline")],
    [TD("FY2027 annual (to 30 Jun 2027)", { bold: true }), TD("IAS 1"), TD("Disclose that IFRS 18 is issued but not yet applied, and its expected impact (IAS 8.30–31)"), TD("AGM by 28 Oct 2027; statements sent at least 21 days before")],
    [TD("FY2028 Q1 (to 30 Sep 2027)", { bold: true, color: C.accent1 }), TD("IFRS 18", { bold: true }), TD("Expected IFRS 18 headings and required subtotals; reconcile each line for the quarter to 30 Sep 2026; MPM disclosures if an MPM is used (IFRS 18.C4–C5; IAS 34.16A(m))"), TD("30 Oct 2027 (30 days)")],
    [TD("FY2028 Q2 (to 31 Dec 2027)", { bold: true }), TD("IFRS 18"), TD("As Q1; reconcile the quarter and six months to 31 Dec 2026"), TD("29 Feb 2028 (60 days); auditors' limited-scope review")],
    [TD("FY2028 Q3 (to 31 Mar 2028)", { bold: true }), TD("IFRS 18"), TD("As Q1; reconcile the quarter and nine months to 31 Mar 2027"), TD("30 Apr 2028 (30 days)")],
    [TD("FY2028 annual (to 30 Jun 2028)", { bold: true }), TD("IFRS 18"), TD("Restated FY2027; reconcile each FY2027 line item (IFRS 18.C2–C3)"), TD("AGM by 28 Oct 2028; statements sent at least 21 days before")],
  ];
  s.addTable(rows, { x: 0.5, y: 1.42, w: 12.33, colW: [2.75, 1.0, 5.68, 2.9], fontSize: 12.5, color: HEX.dk1, rowH: [0.4, 0.62, 0.72, 0.55, 0.55, 0.55], border: BRD, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "Reporting table" });
  card(s, 0.5, 5.05, 12.33, 1.45, C.accent1, "Implication panel");
  s.addText([
    { text: "Why this matters now: ", options: { bold: true } },
    { text: "the comparatives for the FY2028 quarters are the FY2027 quarters, starting with the quarter to 30 September 2026, which is already reported under IAS 1. Q1 and Q2 FY2027 must be rebuilt on the IFRS 18 basis, and each month from January 2027 closed on both bases.", options: {} },
  ], { x: 0.7, y: 5.1, w: 11.95, h: 1.35, fontSize: 13.5, color: C.background1, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.C2–C3, C4–C5; IAS 34.10, 16A(m)", u: "ifrs18" }, { t: "IAS 8.30–31", u: "ias8" }, { t: "SECP, n.d. (Companies Act 2017, ss. 223, 237)", u: "secp" }, "manual, Table 4 and Step 3"]);
  s.addNotes(
`[0:45] The quarterly reports switch first. In FY2028 each quarterly report must present the IFRS 18 headings Saher expects to use and the required subtotals, even though the last annual statements were IAS 1, and reconcile each line item for the comparative quarter and year to date (IFRS 18.C4–C5).

So the first market-facing IFRS 18 report is the quarter to 30 September 2027, due by 30 October 2027, two days after the FY2027 AGM deadline. Its comparatives start with the quarter to 30 September 2026, already published under IAS 1, which is why the team rebuilds Q1 and Q2 of FY2027 now. The deadlines come from SECP's summary of the Companies Act.`);
}

// =========================================================
// 10. Gantt timeline
{
  const s = content("Implementation plan: the critical window is January to March 2027", "Implementation");
  chips(s, ["internal", "verified"]);
  const LX = 2.75, LW = 10.08, NM = 23, CW = LW / NM;
  const X = (m) => LX + m * CW;
  const top = 1.38;
  const fy = [[0, 7, "FY2027 · IAS 1 published", C.accent5], [7, 19, "FY2028 · first IFRS 18 year", C.accent2], [19, 23, "FY2029", MGREY]];
  fy.forEach(([a, b, t, c]) => s.addText(t, { x: X(a), y: top, w: (b - a) * CW - 0.02, h: 0.3, fill: { color: c }, color: C.background1, fontSize: 10.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "FY band " + t }));
  const mlab = ["Dec 26", "", "", "Mar 27", "", "", "Jun 27", "", "", "Sep 27", "", "", "Dec 27", "", "", "Mar 28", "", "", "Jun 28", "", "", "Sep 28", ""];
  mlab.forEach((t, m) => { if (t) s.addText(t, { x: X(m) - 0.2, y: top + 0.33, w: CW + 0.4, h: 0.25, fontSize: 10, color: C.accent5, align: "center", margin: 0, isTextBox: true }); });
  const rowTop = top + 0.62, RH = 0.7, RH5 = 0.85, NR = 6;
  const rowY = (r) => rowTop + r * RH;
  const totalH = 5 * RH + RH5;
  const rowsL = ["Approvals", "Covenant", "Data and systems", "Disclosures", "Assurance and investors", "Statutory reporting"];
  rowsL.forEach((t, r) => {
    const y = rowY(r), h = r === 5 ? RH5 : RH;
    if (r % 2 === 0) s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: LX - 0.5 + LW, h, fill: { color: HEX.lt2 }, line: { color: HEX.lt2, width: 0 }, objectName: "Row band " + t });
    s.addText(t, { x: 0.6, y, w: 2.05, h, fontSize: 12, bold: true, color: C.accent1, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: X(1), y: rowTop, w: 3 * CW, h: totalH, fill: { color: HEX.accent3, transparency: 88 }, line: { color: HEX.accent3, width: 0.75, dashType: "dash" }, objectName: "Critical window" });
  const bar = (r, a, b, label, col) => {
    const y = rowY(r) + 0.1;
    s.addText(label, { x: X(a), y, w: (b - a) * CW, h: RH - 0.2, fill: { color: col }, color: C.background1, fontSize: 10.5, bold: true, align: "center", valign: "middle", margin: 0.02, isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.05, objectName: "Bar " + (label || "unlabelled") });
  };
  const dia = (r, m, label, col, side, w) => {
    const y = rowY(r) + RH / 2;
    s.addShape(pres.shapes.DIAMOND, { x: X(m) - 0.13, y: y - 0.13, w: 0.26, h: 0.26, fill: { color: col }, line: { color: HEX.lt1, width: 1 }, objectName: "Milestone " + (typeof label === "string" ? label : "runs") });
    const ww = w || 2.2;
    const x = side === "L" ? X(m) - 0.17 - ww : X(m) + 0.17;
    s.addText(label, { x, y: y - 0.3, w: ww, h: 0.6, fontSize: 11, color: C.text1, align: side === "L" ? "right" : "left", valign: "middle", margin: 0, isTextBox: true });
  };
  const INT0 = 0;
  const sdia = (m, label, col, x, w, align) => {
    const y = rowY(5) + 0.2;
    const shp = col === STD ? pres.shapes.OVAL : pres.shapes.RECTANGLE;
    s.addShape(shp, { x: X(m) - 0.12, y: y - 0.12, w: 0.24, h: 0.24, fill: { color: col }, line: { color: HEX.lt1, width: 1 }, objectName: "Milestone " + label });
    s.addText(label, { x, y: y + 0.17, w, h: 0.45, fontSize: 10.5, color: C.text1, align: align || "center", valign: "top", margin: 0, isTextBox: true });
  };
  const INT = C.accent1, STAT = CHAR, STD = C.accent2;
  bar(0, 1, 4, "Policy and J1–J7", INT);
  dia(0, 4, [{ text: "31 Mar 2027: Committee approves policy; ", options: {} }, { text: "control design if D4 agreed (proposed)", options: { color: PUR, italic: true } }], INT, "R", 2.6);
  dia(0, 11, "Board approves first IFRS 18 quarter before filing (deadline 30 Oct 2027)", INT, "R", 2.6);
  bar(1, 2, 7, "Lender letter 31 Jan → definitions agreed by 30 Jun 2027", INT);
  bar(2, 0, 7, "Rebuild Q1–Q2 FY2027 · map accounts by 31 Mar · close each month Jan–Jun 2027 on both bases", INT);
  bar(3, 1, 7, "Nature data (Mar) · EBITDA and MPM drafts (Apr) · cash flow statement (Jun)", INT);
  s.addText("Aug 2027: auditor dry run", { x: X(8) - 2.1, y: rowY(4), w: 1.95, h: RH, fontSize: 11, color: C.text1, align: "right", valign: "middle", margin: 0, isTextBox: true });
  bar(4, 8, 9, "", INT);
  dia(4, 10, "Sep 2027: preview to analysts and lender", INT, "R", 2.8);
  sdia(7, "1 Jul 2027: first IFRS 18 year begins", STD, X(7) - 0.8, 1.6);
  sdia(11, "28 Oct: FY2027 AGM deadline · 30 Oct: Q1 due", STAT, X(11) - 0.8, 1.6);
  sdia(15, "29 Feb 2028: Q2 due", STAT, X(15) - 0.42, 0.84);
  sdia(17, "30 Apr 2028: Q3 due", STAT, X(17) - 0.42, 0.84);
  sdia(19, "30 Jun 2028: year end", STD, X(19) - 0.42, 0.84);
  sdia(23, "AGM by 28 Oct 2028", STAT, X(23) - 1.15, 1.1, "right");
  s.addShape(pres.shapes.LINE, { x: X(0.5), y: top + 0.6, w: 0, h: totalH + 0.02, line: { color: HEX.dk1, width: 1.25, dashType: "sysDot" }, objectName: "Today marker" });
  const ly = rowTop + totalH + 0.04;
  s.addText([
    { text: "◆ ", options: { color: C.accent1 } }, { text: "CFO paper target   " },
    { text: "■ ", options: { color: CHAR } }, { text: "statutory deadline (SECP)   " },
    { text: "● ", options: { color: C.accent2 } }, { text: "IFRS 18 period   " },
    { text: "purple italic", options: { color: PUR, italic: true } }, { text: ": proposed addition   " },
    { text: "┆ ", options: { color: C.text1 } }, { text: "today   " },
    { text: "▒ ", options: { color: C.accent3 } }, { text: "critical window (Jan–Mar 2027)" },
  ], { x: 0.5, y: ly, w: 12.33, h: 0.3, fontSize: 10.5, color: C.text1, margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.C1, C4–C5", u: "ifrs18" }, { t: "SECP, n.d. (ss. 223, 237)", u: "secp" }, "internal dates: CFO paper, section 7 (recommendations 1–9); manual, Tables 4–5"]);
  s.addNotes(
`[1:15] The plan to scale, by workstream. Navy diamonds and bars are targets from the CFO paper; charcoal squares are statutory filing deadlines; teal circles are periods fixed by IFRS 18. Purple italic text is a proposed addition: the control design comes with the policy only if the Committee agrees resolution D4.

The shaded band, January to March 2027, is the critical window. In those three months the policy comes to this Committee, the chart of accounts is mapped, the lender letter goes out, and the data for the nature-of-expense note is gathered, while the team closes every month on both bases. If 31 March slips, dual capture runs on a provisional mapping and January to March must be re-run.

After that, the auditor dry run in August 2027 is the main quality gate before the first IFRS 18 quarterly report, which the Board approves before filing; the filing deadline is 30 October 2027.`);
}

// =========================================================
// 11. Risks with heat map
pres.addSection({ title: "Risks and decisions" });
{
  const s = content("Eight risks to manage: three need the Committee's attention now", "Risks and decisions");
  chips(s, ["added", "cond"]);
  // heat map
  const gx = 1.15, gy = 1.75, cs = 1.18;
  s.addText("Rows: likelihood (high at top) · Columns: impact (high at right)", { x: 0.5, y: gy - 0.33, w: 4.35, h: 0.28, fontSize: 11, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  const heat = [["F3E3C7", "E9B9B4", "D98A8F"], ["E7EFF3", "F3E3C7", "E9B9B4"], ["DDEBE5", "E7EFF3", "F3E3C7"]];
  ["High", "Medium", "Low"].forEach((l, r) => {
    s.addText(l, { x: gx - 0.62, y: gy + r * cs, w: 0.58, h: cs, fontSize: 10.5, color: C.accent5, align: "right", valign: "middle", margin: 0, isTextBox: true });
    [0, 1, 2].forEach((c) => s.addShape(pres.shapes.RECTANGLE, { x: gx + c * cs, y: gy + r * cs, w: cs, h: cs, fill: { color: heat[r][c] }, line: { color: "FFFFFF", width: 2 }, objectName: `Heat cell ${r}-${c}` }));
  });
  ["Low", "Medium", "High"].forEach((l, c) => s.addText(l, { x: gx + c * cs, y: gy + 3 * cs + 0.03, w: cs, h: 0.25, fontSize: 10.5, color: C.accent5, align: "center", margin: 0, isTextBox: true }));
  // placements [risk, likelihoodRow(0 high), impactCol]
  const place = { 1: [1, 2], 2: [1, 2], 6: [1, 2], 4: [1, 1], 5: [1, 1], 8: [1, 1], 3: [2, 1], 7: [2, 1] };
  const cellCount = {};
  Object.keys(place).map(Number).forEach((k) => {
    const [r, c] = place[k]; const key = r + "-" + c; const n = cellCount[key] = (cellCount[key] || 0) + 1;
    const ox = ((n - 1) % 2) * 0.48 + 0.14, oy = Math.floor((n - 1) / 2) * 0.4 + 0.12;
    s.addText("R" + k, { x: gx + c * cs + ox, y: gy + r * cs + oy, w: 0.42, h: 0.34, fill: { color: [1, 2, 6].includes(k) ? C.accent4 : [3, 7].includes(k) ? C.accent5 : C.accent3 }, color: C.background1, fontSize: 10.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.OVAL });
  });
  s.addText([{ text: "● ", options: { color: C.accent4 } }, { text: "high   " }, { text: "● ", options: { color: C.accent3 } }, { text: "medium   " }, { text: "● ", options: { color: C.accent5 } }, { text: "low", options: { breakLine: true } }, { text: "Proposed ratings (purple tag): a management judgement, not in the CFO paper or manual; for the Committee to confirm.", options: { color: PUR, italic: true } }], { x: 0.5, y: gy + 3 * cs + 0.32, w: 4.35, h: 0.75, fontSize: 10.5, color: C.text1, valign: "top", margin: 0, isTextBox: true });
  const rows = [
    [TH("#"), TH("Risk and why it matters"), TH("Mitigation · owner · date")],
    [TD("R1", { bold: true, color: C.accent4 }), TD("Covenant definition unseen: headroom 505 → 325 if floating (conditional, J6)"), TD("Lender letter 31 Jan; agreed 30 Jun 2027 · CFO, Treasurer")],
    [TD("R2", { bold: true, color: C.accent4 }), TD("FY2027 not captured on both bases, or ERP system and team capacity short: no comparatives (IFRS 18.C3, C5)"), TD("Rebuild Q1–Q2; close each month Jan–Jun 2027 on both bases; monthly tie-outs · Financial Controller, ERP team")],
    [TD("R6", { bold: true, color: C.accent4 }), TD("First IFRS 18 quarter due 30 Oct 2027, two days after the FY2027 AGM deadline"), TD("Auditor dry run Aug 2027; Board approval before filing · CFO, Financial Controller")],
    [TD("R4"), TD("Lower operating profit and EBITDA misread, or IAS 1 figures reused against restated comparatives (IFRS 18.C2)"), TD("Re-base EBITDA; MPM note draft by 30 Apr 2027; preview Sep 2027 · CFO, Investor Relations")],
    [TD("R5"), TD("Nature-note data missing: depreciation and employee benefits split (IFRS 18.83)"), TD("Cost-centre analysis 31 Mar 2027 · Costing / FP&A")],
    [TD("R8"), TD("Control design (manual K1–K10) not yet approved"), TD("Bring with the policy by 31 Mar 2027 if D4 agreed (proposed) · Financial Controller")],
    [TD("R3"), TD("Part of the 450 tax is a levy: operating profit and profit before tax fall (conditional, J7); IASB exposure draft pending"), TD("Tax split 31 Mar 2027; monitor the draft · Financial Controller")],
    [TD("R7"), TD("Auditors disagree with J1–J7 late in the process"), TD("Share J1–J7 and the log at the Aug 2027 dry run · CFO")],
  ];
  s.addTable(rows, { x: 4.95, y: 1.42, w: 7.88, colW: [0.48, 4.05, 3.35], fontSize: 11.5, color: HEX.dk1, rowH: [0.36, 0.56, 0.62, 0.56, 0.62, 0.56, 0.5, 0.56, 0.5], border: BRD, valign: "middle", margin: [0, 0.06, 0, 0.06], objectName: "Risk table" });
  src(s, [{ t: "IFRS 18.C2, C3, C4–C5, 83", u: "ifrs18" }, { t: "ICAP, 2024, pp. 5, 8", u: "icap24" }, { t: "IASB, 2026, pp. 9, 11", u: "ed" }, "CFO paper, sections 5–7; manual, Tables 5–8"]);
  s.addNotes(
`[1:15] Eight risks. The ratings on the left are a proposal from management for the Committee to confirm; they are not in the CFO paper or manual.

Three are in red and need attention now. R1, the covenant: until we see the agreement, we cannot confirm whether the 180 reduction applies to the test. R2, data: without FY2027 on both bases we cannot produce the comparatives; this also covers ERP and team capacity. R6, timing: the first IFRS 18 quarter is due two days after the FY2027 AGM deadline.

The others are medium or low: investor messaging, the nature-of-expense data, unapproved controls, a possible tax levy, and late auditor disagreement. Each has an owner and a date drawn from the CFO paper's recommendations or the manual.`);
}

// =========================================================
// 12. Resolutions
{
  const s = content("Resolutions for the Committee", "Risks and decisions");
  chips(s, ["verified", "added"]);
  const res = [
    ["D1", "APPROVE IN PRINCIPLE", "The IFRS 18 category mapping (CFO paper, Table 4.1) and judgements J1–J7 as the basis for FY2027 dual capture, with formal approval of the signed policy by 31 March 2027.", "CFO paper, rec. 1 (approval by the Committee). \"In principle\" now is a proposed addition.", C.accent1, true],
    ["D2", "ENDORSE", "The implementation plan, owners and dates in recommendations 1–9, including the auditor dry run (Aug 2027) and Board approval of the first IFRS 18 quarter.", "CFO paper, section 7", C.accent1, false],
    ["D3", "REQUIRE", "The lender's reply on the covenant's EBITDA and finance-cost definitions (letter by 31 Jan 2027) to be reported to the Committee before its March 2027 meeting.", "Proposed addition; letter: CFO paper, rec. 4", PUR, true],
    ["D4", "REQUIRE", "Management to present the control design (manual, Tables 6–7, K1–K10) for approval with the classification policy by 31 March 2027.", "Proposed addition; manual says the design is unapproved", PUR, true],
    ["D5", "REQUIRE", "A progress report against the timetable at each Committee meeting until the first IFRS 18 quarterly report is approved.", "Proposed addition", PUR, true],
  ];
  res.forEach((r, i) => {
    const y = 1.42 + i * 0.95;
    card(s, 0.5, y, 12.33, 0.85, C.background2, "Resolution " + r[0]);
    s.addText(r[0], { x: 0.62, y: y + 0.14, w: 0.6, h: 0.6, fill: { color: r[4] }, color: C.background1, bold: true, fontSize: 15, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.OVAL });
    s.addText(r[1], { x: 1.35, y, w: 2.1, h: 0.85, fontSize: 12.5, bold: true, color: r[4], valign: "middle", margin: 0, isTextBox: true });
    s.addText(r[2], { x: 3.45, y, w: 6.35, h: 0.85, fontSize: 12.5, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
    s.addText(r[3], { x: 9.95, y, w: 2.75, h: 0.85, fontSize: 10.5, italic: true, color: r[5] ? PUR : C.accent1, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText([{ text: "Not for decision today: ", options: { bold: true, color: C.accent1 } }, { text: "the CFO's own decisions (lender letter by 31 January 2027; EBITDA re-based to the IFRS 18 basis; MPM note draft by 30 April 2027) and the Board's approval of the first IFRS 18 quarterly report before filing (deadline 30 October 2027).", options: { color: C.text1 } }],
    { x: 0.5, y: 6.12, w: 12.33, h: 0.5, fontSize: 11.5, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "CFO paper, sections 1, 6 and 7", u: "repo" }, "manual, Tables 6–7 and \"Could not verify\""]);
  s.addNotes(
`[1:30] These are the resolutions. Navy ones come from the CFO paper; purple ones are additions this deck proposes for the Committee's oversight.

D1: approve in principle the category mapping and judgements J1 to J7, so that dual capture from January uses an agreed mapping. The paper's recommendation is for the Committee to approve the signed policy by 31 March 2027; that remains the formal approval.

D2: endorse the implementation plan, owners and dates in section 7 of the paper.

D3: the lender's reply on the covenant definitions reported to this Committee before the March meeting.

D4: management to bring the control design, which the manual marks as unapproved, for approval with the policy.

D5: a progress report at each meeting until the first IFRS 18 quarter is approved.

Discussion and questions.`);
}

// =========================================================
// 13. Next steps and could not verify
{
  const s = content("Next 90 days and matters not yet verified", "Risks and decisions");
  chips(s, ["open", "internal"]);
  card(s, 0.5, 1.42, 5.6, 5.1, C.accent1, "Next steps panel");
  s.addText("Next 90 days", { x: 0.75, y: 1.55, w: 5.1, h: 0.45, fontFace: "Cambria", fontSize: 18, bold: true, color: C.background1, margin: 0, isTextBox: true });
  s.addText([
    { text: "Now: rebuild Q1 and Q2 FY2027 on the IFRS 18 basis", options: { bullet: true, breakLine: true } },
    { text: "From January 2027: close each month on both bases", options: { bullet: true, breakLine: true } },
    { text: "31 Jan 2027: lender letter on covenant definitions", options: { bullet: true, breakLine: true } },
    { text: "31 Mar 2027: policy and J1–J7 to the Committee (with the control design if D4 is agreed); accounts mapped", options: { bullet: true, breakLine: true } },
    { text: "31 Mar 2027: tax split, deposit and T-bill terms, cost-centre analysis", options: { bullet: true } },
  ], { x: 0.75, y: 2.15, w: 5.15, h: 4.2, fontSize: 16, color: C.background1, valign: "top", margin: 0, paraSpaceAfter: 8, isTextBox: true });
  const items = [
    ["Loan agreement wording", "definitions; floating or frozen (J6)"],
    ["Tax split and rate", "any final or minimum tax (J7); 25% is an illustrative statutory rate assumed for this assignment; the facts give no tax rate"],
    ["Deposit and T-bill terms", "cash equivalents or not (route of J3 only)"],
    ["Form of investor briefings", "written or oral: decides whether an MPM note is needed (IFRS 18.B119)"],
    ["Cash-flow totals; function split", "not in the facts; only changes and known allocations shown"],
    ["FY2027 and quarterly figures", "not yet available; FY2026 illustrates throughout"],
    ["Control design (manual Tables 6–7)", "proposed; not approved"],
    ["Sources", "S.R.O. folder copy checked (number, date, terms) but not compared with SECP's PDF; deadlines from SECP's summary, not the Act"],
  ];
  s.addText("Could not verify", { x: 6.45, y: 1.42, w: 6.38, h: 0.4, fontFace: "Cambria", fontSize: 17, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  items.forEach((it, i) => {
    const y = 1.92 + i * 0.57;
    s.addShape(pres.shapes.OVAL, { x: 6.45, y: y + 0.16, w: 0.2, h: 0.2, fill: { color: C.accent5 }, line: { color: HEX.accent5, width: 0 }, objectName: "Open item dot" });
    s.addText([{ text: it[0] + ": ", options: { bold: true, color: C.accent1 } }, { text: it[1], options: { color: C.text1 } }],
      { x: 6.8, y, w: 6.03, h: 0.52, fontSize: 12.5, valign: "middle", margin: 0, isTextBox: true });
  });
  src(s, ["CFO paper, \"Could not verify\" and section 7; manual, \"Could not verify\" and Table 8", { t: "IFRS 18.B119", u: "ifrs18" }]);
  s.addNotes(
`[0:30] The next 90 days are about data and definitions. On the right are the matters we could not verify; they are the same items listed in the CFO paper and manual. None changes profit for the year. J6 could change the covenant result and J7 could change operating profit. Progress on each will come back under resolution D5.`);
}

// =========================================================
// Appendix
pres.addSection({ title: "Appendix" });
{
  const s = content("A1. Statement of profit or loss: IAS 1 versus IFRS 18 (FY2026)", "Appendix");
  chips(s, ["illus"]);
  const hl = { bold: true, fill: { color: HEX.lt2 } };
  const rows = [
    [TH("Line item (year ended 30 June 2026)"), TH("IAS 1, as presented", R), TH("IFRS 18, restated", R), TH("Category")],
    [TD("Gross profit (revenue 18,000 less cost of sales 14,400)", hl), TD("3,600", Object.assign({}, R, hl)), TD("3,600", Object.assign({}, R, hl)), TD("Operating", hl)],
    [TD("Distribution costs"), TD("(1,350)", R), TD("(1,350)", R), TD("Operating")],
    [TD("Administrative expenses"), TD("(620)", R), TD("(620)", R), TD("Operating")],
    [TD("Other income → scrap sales; gain on disposal of vehicles"), TD("310", R), TD("100; 30", R), TD("Operating")],
    [TD("Other expenses → WPPF and WWF; exchange loss"), TD("(95)", R), TD("(70); (25)", R), TD("Operating")],
    [TD("Operating profit", hl), TD("1,845", Object.assign({}, R, hl)), TD("1,665", Object.assign({ color: C.accent1 }, R, hl)), TD("", hl)],
    [TD("Share of profit of associate"), TD("75 (below finance costs)", R), TD("75", R), TD("Investing")],
    [TD("Profit on bank deposits and T-bills"), TD("in other income", R), TD("140", R), TD("Investing")],
    [TD("Dividends from listed shares"), TD("in other income", R), TD("40", R), TD("Investing")],
    [TD("Profit before financing and income taxes", hl), TD("not presented", Object.assign({}, R, hl)), TD("1,920", Object.assign({}, R, hl)), TD("New, required", hl)],
    [TD("Finance costs → interest on borrowings; lease interest"), TD("(410)", R), TD("(350); (60)", R), TD("Financing")],
    [TD("Profit before taxation", hl), TD("1,510", Object.assign({}, R, hl)), TD("1,510", Object.assign({}, R, hl)), TD("Additional subtotal", hl)],
    [TD("Taxation"), TD("(450)", R), TD("(450)", R), TD("Income taxes")],
    [TD("Profit for the year", shade()), TD("1,060", shade(R)), TD("1,060", shade(R)), TD("Unchanged", shade())],
  ];
  s.addTable(rows, { x: 0.5, y: 1.42, w: 12.33, colW: [5.6, 2.45, 2.18, 2.1], fontSize: 12.5, color: HEX.dk1, rowH: 0.345, border: BRD, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "IAS 1 vs IFRS 18 table" });
  src(s, [{ t: "IFRS 18.24, 41–42, 53–54, 59–61, 69–72, 118(e), B25–B26", u: "ifrs18" }, "figures: CFO paper, section 4.2; manual, Tables 14–15"]);
  s.addNotes(`Appendix, not presented. Full FY2026 statement on both bases, from CFO paper section 4.2 and manual Tables 14–15. Mixed lines are split (IFRS 18.41–42); the new required subtotal is profit before financing and income taxes (IFRS 18.69); profit before taxation is kept as an additional subtotal (IFRS 18.24, 118(e)).`);
}
{
  const s = content("A2. Judgements J1–J7 for approval with the classification policy", "Appendix");
  chips(s, ["assume"]);
  const js = [
    ["J1", "WPPF and WWF (70) are operating: IFRS 18 is silent on these charges; not being IAS 12 tax, they default to operating", "IFRS 18.52, 67; ICAP, 2024, p. 9"],
    ["J2", "Exchange loss on the supplier payable (25) is operating: it follows the purchase", "IFRS 18.B53(a), B65, B67"],
    ["J3", "Bank deposit and T-bill income (140) is investing either way; only the route depends on cash-equivalent status", "IFRS 18.53(b), B39 or 53(c), B46(a), B47(a)"],
    ["J4", "Scrap sales stay outside revenue and are operating either way (IFRS 15 status not assessed); vehicle gain shown separately; 25% is an illustrative statutory rate assumed for this assignment; the facts give no tax rate", "IFRS 18.52, B141(a)"],
    ["J5", "EBITDA label: \"Operating profit before depreciation and amortisation (EBITDA)\"", "IFRS 18.43, 118(b)"],
    ["J6", "Covenant follows published accounts (floating), with finance costs of 410 including lease interest", "Loan agreement not seen"],
    ["J7", "All taxation (450) is IAS 12 tax; any levy would move to operating. IASB exposure draft to be monitored", "IFRS 18.52, 67; ICAP, 2024, pp. 5, 8; IASB, 2026, pp. 9, 11"],
  ];
  js.forEach((j, i) => {
    const col = i < 4 ? 0 : 1, row = i < 4 ? i : i - 4;
    const x = 0.5 + col * 6.25, y = 1.42 + row * 1.2;
    card(s, x, y, 6.05, 1.08, C.background2, "Judgement " + j[0]);
    s.addText(j[0], { x: x + 0.12, y: y + 0.2, w: 0.68, h: 0.68, fill: { color: j[0] === "J6" || j[0] === "J7" ? C.accent3 : C.accent1 }, color: C.background1, bold: true, fontSize: 16, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.OVAL });
    s.addText([{ text: j[1], options: { color: C.text1, fontSize: 12.5, breakLine: true } }, { text: j[2], options: { italic: true, color: C.accent2, fontSize: 11 } }],
      { x: x + 0.95, y: y + 0.06, w: 4.98, h: 0.98, valign: "middle", margin: 0, isTextBox: true });
  });
  card(s, 6.75, 5.02, 6.05, 1.48, C.accent1, "Judgement note");
  s.addText([{ text: "Why these are judgements: ", options: { bold: true, color: C.accent6 } }, { text: "IFRS 18 does not settle these points outright. J6 and J7 (amber) depend on facts not yet seen: the loan agreement and the tax computation.", options: { color: C.background1 } }],
    { x: 6.95, y: 5.12, w: 5.7, h: 1.3, fontSize: 12.5, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.43, 52, 53(b)–(c), 67, 118(b), B39, B46(a), B47(a), B53(a), B65, B67, B141(a)", u: "ifrs18" }, { t: "ICAP, 2024, pp. 5, 8, 9", u: "icap24" }, { t: "IASB, 2026, pp. 9, 11", u: "ed" }, "CFO paper, section 6"]);
  s.addNotes(`Appendix, not presented. The seven judgements in section 6 of the CFO paper, repeated without change, for resolution D1.`);
}
{
  const s = content("A3. Principal references", "Appendix");
  chips(s, ["verified"]);
  const refs = [
    ["IFRS 18 Presentation and Disclosure in Financial Statements, incl. Appendix C and Appendix D amendments to IAS 7, IAS 8, IAS 33 and IAS 34 (full text, no login)", "IASB, IFRS Foundation, April 2024; 2026 issued text", "ifrs18"],
    ["IFRS 18 standard page (summary and supporting material)", "IFRS Foundation", "ifrs18page"],
    ["S.R.O. 2444(I)/2025: adoption of IFRS 18 and IFRS 19, p. 1", "SECP, 12 December 2025", "sro"],
    ["Annual Report 2025: Reports of the Boards (Accounting Standards Board), pp. 162–163", "ICAP, 2025", "icap25"],
    ["IAS 12 Application Guidance on Accounting for Minimum Taxes and Final Taxes, pp. 5, 8, 9", "ICAP, May 2024", "icap24"],
    ["Exposure Draft IASB/ED/2026/2 Presentation of Tax Charges that Substitute for Income Taxes, pp. 9, 11", "IASB, December 2026", "ed"],
    ["IAS 8 Basis of Preparation of Financial Statements, paragraphs 30–31", "IASB, 2026 issued text", "ias8"],
    ["Annual financial statements: filing requirements under the Companies Act 2017 (ss. 223, 237)", "SECP, n.d.; read 15 December 2026", "secp"],
    ["IFRS 18 and Saher Distributors Limited (CFO paper) and IFRS 18 transition manual", "Assignment repository, 14 and 15 December 2026", "repo"],
  ];
  refs.forEach((r, i) => {
    const y = 1.38 + i * 0.56;
    s.addText([
      { text: r[0], options: { bold: true, color: C.accent1, hyperlink: { url: U[r[2]], tooltip: "Open source" }, breakLine: true } },
      { text: r[1] + "  ·  " + U[r[2]].replace(/^https?:\/\//, "").slice(0, 90) + (U[r[2]].length > 98 ? "…" : ""), options: { color: C.accent5, fontSize: 10.5 } },
    ], { x: 0.5, y, w: 12.33, h: 0.54, fontSize: 12, valign: "top", margin: 0, isTextBox: true });
  });
  s.addText("Every title is a link. Style as in the CFO paper: standards by paragraph (e.g. IFRS 18.69); IAS 7, IAS 8 and IAS 34 paragraphs are as amended by IFRS 18, Appendix D; other sources by page. All cited paragraphs and pages were checked against the source texts on 15 December 2026. Abbreviations: CFO chief financial officer; ERP enterprise resource planning (system); FP&A financial planning and analysis; MPM management-defined performance measure; WPPF and WWF Workers' Profit Participation Fund and Workers' Welfare Fund; S.R.O. Statutory Regulatory Order.", { x: 0.5, y: 6.42, w: 12.33, h: 0.62, fontSize: 10.5, italic: true, color: C.accent5, margin: 0, isTextBox: true });
  s.addNotes(`Appendix, not presented. Every title is a link; paragraph and page references are on each slide's source line. The IFRS 18 links go to the IFRS Foundation's 2026 issued HTML text, which opens without a login; the standard page is listed separately.`);
}

(async () => {
  await pres.writeFile({ fileName: "ifrs18-audit-committee.pptx" });
  await applyTheme("ifrs18-audit-committee.pptx", THEME);
  console.log("written");
})();
