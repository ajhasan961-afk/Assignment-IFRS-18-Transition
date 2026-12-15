const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/mnt/skills/public/pptx/scripts/apply_theme.js");

const THEME = {
  name: "Saher IFRS 18",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E2430", lt1: "FFFFFF", dk2: "16324F", lt2: "EEF3F7",
    accent1: "16324F", // navy
    accent2: "0E7C7B", // teal
    accent3: "B7791F", // amber
    accent4: "A23B48", // brick
    accent5: "5B6B82", // slate
    accent6: "D9ECEB", // pale teal
    hlink: "0E7C7B", folHlink: "5B6B82",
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
  ifrs18: "https://www.ifrs.org/issued-standards/list-of-standards/ifrs-18-presentation-and-disclosure-in-financial-statements/",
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
    { text: { text: "Saher Distributors Limited (fictional)  ·  IFRS 18 transition  ·  Audit Committee  ·  Draft v1, 15 December 2026", options: { x: 0.5, y: 7.1, w: 10.5, h: 0.25, fontSize: 9, color: C.accent5, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.1, w: 0.55, h: 0.25, fontSize: 9, color: C.accent5, align: "right" },
});

// ---------- Helpers ----------
const CHIP = {
  verified: { label: "SOURCED", fill: C.accent2 },
  illus: { label: "ILLUSTRATIVE · FY2026", fill: C.accent1 },
  assume: { label: "ASSUMPTION / JUDGEMENT", fill: C.accent3 },
  cond: { label: "CONDITIONAL SCENARIO", fill: C.accent4 },
  open: { label: "NOT VERIFIED", fill: C.accent5 },
};
function chips(slide, kinds) {
  kinds.forEach((k, i) => {
    slide.addText(CHIP[k].label, {
      x: 10.45, y: 0.3 + i * 0.36, w: 2.38, h: 0.3, fontSize: 9, bold: true, color: C.background1,
      fill: { color: CHIP[k].fill }, align: "center", valign: "middle", margin: 0, isTextBox: true,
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
  slide.addText(runs, { x: 0.5, y: 6.68, w: 12.33, h: 0.36, fontSize: 10, valign: "top", margin: 0, isTextBox: true, objectName: "Source line" });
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

// =========================================================
// 1. Title
pres.addSection({ title: "Opening" });
{
  const s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Opening" });
  s.addText("IFRS 18: what changes for Saher, and what we ask the Committee to approve", { placeholder: "title" });
  s.addText([
    { text: "Audit Committee briefing  ·  20 minutes  ·  Position at 15 December 2026", options: { breakLine: true } },
    { text: "Rs million. Saher Distributors Limited is fictional; all figures come from the assignment facts.", options: { breakLine: true } },
    { text: "Built from the approved CFO paper (14 December 2026) and transition manual (15 December 2026).", options: {} },
  ], { placeholder: "body" });
  s.addNotes(
`[0:30] Purpose of this item: IFRS 18 replaces IAS 1 for Saher from the year ending 30 June 2028. I will cover what changes, the effect on our reported figures and loan covenant, the risks, and the decisions we need from the Committee.

Everything here comes from the approved CFO paper and transition manual. Figures are Rs million and are FY2026 figures used to illustrate; FY2027 figures do not exist yet.

Each slide carries a status tag in the top-right corner: SOURCED means the point rests on the cited standard or regulator text; ILLUSTRATIVE means FY2026 figures standing in for FY2027; ASSUMPTION / JUDGEMENT means a management judgement awaiting approval; CONDITIONAL means the result depends on a fact we have not yet confirmed; NOT VERIFIED flags open items.`);
}

// =========================================================
// 2. Executive summary
{
  const s = content("Presentation changes, profit does not: three messages and the decisions we need", "Opening");
  chips(s, ["verified", "illus"]);
  const stats = [
    ["1,060", "Profit for the year, unchanged", "IFRS 18 changes presentation and disclosure only; recognition and measurement stay with other Standards."],
    ["FY2028", "First IFRS 18 year (to 30 June 2028)", "FY2027 (to 30 June 2027) is restated as the comparative. Quarterly reports switch from the 30 September 2027 quarter."],
    ["1,845 → 1,665", "Operating profit (illustrative)", "Investment income of 180 moves to investing. EBITDA 2,145 → 1,965; covenant cover 5.23× → 4.79× if the covenant follows published accounts."],
  ];
  stats.forEach((r, i) => {
    const y = 1.45 + i * 1.7;
    card(s, 0.5, y, 7.4, 1.5, C.background2, "Key message " + (i + 1));
    s.addText(r[0], { x: 0.7, y: y + 0.15, w: 2.7, h: 1.2, fontFace: i === 2 ? "Calibri" : "Cambria", fontSize: i === 2 ? 26 : 32, bold: true, color: C.accent2, valign: "middle", margin: 0, isTextBox: true });
    s.addText([
      { text: r[1], options: { bold: true, color: C.accent1, fontSize: 15, breakLine: true } },
      { text: r[2], options: { color: C.text1, fontSize: 13 } },
    ], { x: 3.5, y: y + 0.12, w: 4.25, h: 1.26, valign: "middle", margin: 0, isTextBox: true });
  });
  card(s, 8.25, 1.45, 4.58, 4.9, C.accent1, "Decisions panel");
  s.addText("What we ask of the Committee", { x: 8.5, y: 1.6, w: 4.1, h: 0.45, fontFace: "Cambria", fontSize: 17, bold: true, color: C.background1, margin: 0, isTextBox: true });
  s.addText([
    { text: "Approve", options: { bold: true, color: C.accent6, breakLine: true } },
    { text: "the classification policy (category mapping and judgements J1–J7), by 31 March 2027", options: { color: C.background1, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "Endorse", options: { bold: true, color: C.accent6, breakLine: true } },
    { text: "the implementation plan, owners and timetable (CFO paper, recommendations 1–9)", options: { color: C.background1, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "Note", options: { bold: true, color: C.accent6, breakLine: true } },
    { text: "the CFO's actions: lender letter by 31 January 2027; EBITDA re-based and relabelled; MPM note drafted by 30 April 2027", options: { color: C.background1 } },
  ], { x: 8.5, y: 2.1, w: 4.1, h: 4.1, fontSize: 14, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.1, 4, C1–C3", u: "ifrs18" }, { t: "SECP, 2025, p. 1", u: "sro" }, "figures and recommendations: CFO paper, sections 1, 5 and 7"]);
  s.addNotes(
`[2:00] Three messages.

First, profit for the year of 1,060 does not change. IFRS 18 is a presentation standard (IFRS 18.1 and 4). Nothing about our underlying profitability or cash generation changes. Profit before tax of 1,510 also stays the same unless some of our tax turns out to be a levy, which is judgement J7.

Second, timing. IFRS 18 applies to periods beginning on or after 1 January 2027 (IFRS 18.C1), adopted in Pakistan by S.R.O. 2444(I)/2025. Our first year beginning after that date runs from 1 July 2027 to 30 June 2028. FY2027 is restated as the comparative (C2–C3).

Third, the reported numbers move. On FY2026 figures, operating profit falls from 1,845 to 1,665 because bank and T-bill income and dividends move to investing. EBITDA falls from 2,145 to 1,965. If the loan covenant follows the published accounts — an assumption, J6 — cover falls from 5.23 to 4.79 times against a 4 times minimum.

The decisions: under recommendation 1 of the CFO paper, the classification policy comes to this Committee for approval by 31 March 2027. We also ask you to endorse the plan and timetable, and to note the actions the CFO is taking.`);
}

// =========================================================
// 3. When it applies
pres.addSection({ title: "What changes" });
{
  const s = content("IFRS 18 applies to Saher from the year ending 30 June 2028; FY2027 is restated", "What changes");
  chips(s, ["verified"]);
  // timeline bar
  const y0 = 2.0;
  s.addText("1 Jan 2027: effective date (periods beginning on or after)", { x: 4.2, y: y0 - 0.55, w: 5.0, h: 0.3, fontSize: 12, bold: true, color: C.accent4, margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 4.85, y: y0 - 0.22, w: 0, h: 1.45, line: { color: HEX.accent4, width: 2, dashType: "dash" }, objectName: "Effective date marker" });
  const bars = [
    [0.5, 2.95, C.accent5, "FY2026", "to 30 Jun 2026 · IAS 1", "Illustrative figures in this deck"],
    [3.5, 4.1, C.accent3, "FY2027", "1 Jul 2026 – 30 Jun 2027", "Published under IAS 1; restated as the comparative"],
    [7.65, 5.18, C.accent2, "FY2028", "1 Jul 2027 – 30 Jun 2028", "First IFRS 18 annual period; first IFRS 18 quarter to 30 Sep 2027"],
  ];
  bars.forEach(([x, w, col, a, b, c]) => {
    card(s, x, y0, w, 1.05, col, a + " bar");
    s.addText([
      { text: a + "  ", options: { bold: true, fontSize: 16 } },
      { text: b, options: { fontSize: 12, breakLine: true } },
      { text: c, options: { fontSize: 12 } },
    ], { x: x + 0.15, y: y0 + 0.08, w: w - 0.3, h: 0.9, color: C.background1, valign: "middle", margin: 0, isTextBox: true });
  });
  // facts grid
  const facts = [
    ["Replaces IAS 1", "Presentation and disclosure only; profit is unchanged.", "IFRS 18.C8; 1, 4"],
    ["Effective date", "Annual periods beginning on or after 1 January 2027. Early application is permitted but must be disclosed; Saher is assumed not to apply early.", "IFRS 18.C1"],
    ["Transition", "Retrospective under IAS 8. The FY2028 report reconciles each FY2027 line item between IFRS 18 and IAS 1.", "IFRS 18.C2–C3"],
    ["Pakistan", "ICAP's Accounting Standards Board recommended adoption; Council approved it in August 2025. SECP's S.R.O. 2444(I)/2025 (12 December 2025) adopts IFRS 18 from 1 January 2027; IFRS 19 is limited to unlisted subsidiaries, so Saher, a listed company, applies IFRS 18 in full.", "ICAP, 2025, pp. 162–163; SECP, 2025, p. 1"],
  ];
  facts.forEach((f, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.5 + col * 6.25, y = 3.45 + row * 1.6;
    card(s, x, y, 6.05, 1.45, C.background2, "Fact " + f[0]);
    s.addText([
      { text: f[0], options: { bold: true, color: C.accent1, fontSize: 14, breakLine: true } },
      { text: f[1], options: { color: C.text1, fontSize: 12.5, breakLine: true } },
      { text: f[2], options: { color: C.accent2, fontSize: 10.5, italic: true } },
    ], { x: x + 0.18, y: y + 0.08, w: 5.7, h: 1.3, valign: "top", margin: 0, isTextBox: true });
  });
  src(s, [{ t: "IFRS 18.1, 4, C1–C3, C8", u: "ifrs18" }, { t: "SECP, S.R.O. 2444(I)/2025, p. 1", u: "sro" }, { t: "ICAP, 2025, pp. 162–163", u: "icap25" }]);
  s.addNotes(
`[1:30] The rule is in IFRS 18.C1: annual periods beginning on or after 1 January 2027. Our FY2027 starts on 1 July 2026, before that date, so it is not an IFRS 18 year. FY2028, starting 1 July 2027, is the first.

Because IFRS 18 is applied retrospectively (C2), FY2027 must be restated as the comparative, and the FY2028 annual report must reconcile every FY2027 line item between the old and new presentation (C3). That is why we must capture FY2027 on both bases starting now.

In Pakistan, ICAP's Council approved adoption from 1 January 2027 in August 2025 (ICAP, 2025, pp. 162–163). SECP's S.R.O. 2444(I)/2025, dated 12 December 2025, gives it legal effect. IFRS 19 is limited to unlisted subsidiaries without public accountability, so as a listed company we apply IFRS 18 in full (SECP, 2025, p. 1).

One caveat for the record: our copy of the S.R.O. has not yet been compared with the PDF on SECP's website.`);
}

// =========================================================
// 4. Categories
{
  const s = content("Every income and expense item goes into one of five categories", "What changes");
  chips(s, ["verified", "illus"]);
  const cats = [
    ["Operating", "1,665", C.accent1, "Default category: revenue, cost of sales, distribution, administration, scrap sales 100, vehicle gain 30, WPPF/WWF (70), exchange loss (25)", "IFRS 18.52, B42"],
    ["Investing", "255", C.accent2, "Associate 75; bank deposits and T-bills 140; dividends from listed shares 40", "IFRS 18.53–56"],
    ["Financing", "(410)", C.accent3, "Interest on running finance and term loan (350); interest on lease liabilities (60)", "IFRS 18.59–61"],
    ["Income taxes", "(450)", C.accent5, "Tax within IAS 12 (all 450 assumed to be income tax: judgement J7)", "IFRS 18.67"],
    ["Discontinued", "nil", C.accent4, "None in the facts", "IFRS 18.68"],
  ];
  cats.forEach((c, i) => {
    const x = 0.5 + i * 2.5, y = 1.45, w = 2.33;
    card(s, x, y, w, 3.25, C.background2, c[0] + " card");
    s.addText(c[0], { x, y, w, h: 0.5, fill: { color: c[2] }, color: C.background1, bold: true, fontSize: 15, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08 });
    s.addText(c[1], { x: x + 0.1, y: y + 0.6, w: w - 0.2, h: 0.65, fontFace: "Cambria", fontSize: 28, bold: true, color: c[2], align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText(c[3], { x: x + 0.15, y: y + 1.3, w: w - 0.3, h: 1.55, fontSize: 12, color: C.text1, valign: "top", margin: 0, isTextBox: true });
    s.addText(c[4], { x: x + 0.15, y: y + 2.85, w: w - 0.3, h: 0.3, fontSize: 10.5, italic: true, color: C.accent2, valign: "middle", margin: 0, isTextBox: true });
  });
  // subtotals flow
  s.addText("Required subtotals (IFRS 18.69–72)", { x: 0.5, y: 4.9, w: 5, h: 0.35, fontSize: 14, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  const subs = [["Operating profit", "1,665"], ["Profit before financing and income taxes", "1,920"], ["Profit for the year", "1,060"]];
  subs.forEach((t, i) => {
    const x = 0.5 + i * 3.0;
    s.addShape(pres.shapes.CHEVRON, { x, y: 5.3, w: 2.9, h: 0.95, fill: { color: i === 2 ? C.accent2 : C.accent1 }, line: { color: HEX.lt1, width: 0 }, objectName: "Subtotal " + t[0] });
    s.addText([{ text: t[1], options: { bold: true, fontSize: 17, breakLine: true } }, { text: t[0], options: { fontSize: 10.5 } }],
      { x: x + 0.45, y: 5.33, w: 2.05, h: 0.9, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText([
    { text: "Why investing and financing are narrow for Saher: ", options: { bold: true, color: C.accent1 } },
    { text: "Saher is a distributor with no main business activity of investing in assets or financing customers (IFRS 18.49, B30–B41), so the paragraph 73 exception does not apply (IFRS 18.73).", options: { color: C.text1 } },
  ], { x: 9.6, y: 4.95, w: 3.23, h: 1.55, fontSize: 12, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.47, 49, 52–61, 67–73, B30–B42", u: "ifrs18" }, "mapping: CFO paper, Table 4.1; manual, Tables 11–12"]);
  s.addNotes(
`[1:00] IFRS 18.47 requires every item of income and expense to go into one of five categories. Because Saher has no main business activity of investing or of financing customers (IFRS 18.49), the rules are straightforward.

Operating is the default (IFRS 18.52): 1,665 on FY2026 figures. Investing holds the associate, the bank deposits and T-bills, and the listed-share dividends: 255. Financing holds interest on borrowings and leases: 410. Income taxes: 450. No discontinued operations.

Three subtotals become mandatory (IFRS 18.69): operating profit 1,665, profit before financing and income taxes 1,920, and profit for the year 1,060. The category totals add back to 1,060.`);
}

// =========================================================
// 5. IAS 1 vs IFRS 18
{
  const s = content("IAS 1 versus IFRS 18: the same profit, presented in a new structure", "What changes");
  chips(s, ["illus"]);
  const B = { bold: true };
  const hl = { bold: true, fill: { color: HEX.lt2 } };
  const rows = [
    [TH("Line item (year ended 30 June 2026)"), TH("IAS 1, as presented", { align: "right" }), TH("IFRS 18, restated", { align: "right" }), TH("Category")],
    [TD("Gross profit (revenue 18,000 less cost of sales 14,400)", hl), TD("3,600", Object.assign({ align: "right" }, hl)), TD("3,600", Object.assign({ align: "right" }, hl)), TD("Operating", hl)],
    [TD("Distribution costs"), TD("(1,350)", { align: "right" }), TD("(1,350)", { align: "right" }), TD("Operating")],
    [TD("Administrative expenses"), TD("(620)", { align: "right" }), TD("(620)", { align: "right" }), TD("Operating")],
    [TD("Other income → scrap sales; gain on disposal of vehicles"), TD("310", { align: "right" }), TD("100; 30", { align: "right" }), TD("Operating")],
    [TD("Other expenses → WPPF and WWF; exchange loss"), TD("(95)", { align: "right" }), TD("(70); (25)", { align: "right" }), TD("Operating")],
    [TD("Operating profit", hl), TD("1,845", Object.assign({ align: "right" }, hl)), TD("1,665", Object.assign({ align: "right", color: C.accent4 }, hl)), TD("", hl)],
    [TD("Share of profit of associate"), TD("75 (below finance costs)", { align: "right" }), TD("75", { align: "right" }), TD("Investing")],
    [TD("Profit on bank deposits and T-bills"), TD("in other income", { align: "right" }), TD("140", { align: "right" }), TD("Investing")],
    [TD("Dividends from listed shares"), TD("in other income", { align: "right" }), TD("40", { align: "right" }), TD("Investing")],
    [TD("Profit before financing and income taxes", hl), TD("not presented", Object.assign({ align: "right" }, hl)), TD("1,920", Object.assign({ align: "right" }, hl)), TD("New, required", hl)],
    [TD("Finance costs → interest on borrowings; lease interest"), TD("(410)", { align: "right" }), TD("(350); (60)", { align: "right" }), TD("Financing")],
    [TD("Profit before taxation", hl), TD("1,510", Object.assign({ align: "right" }, hl)), TD("1,510", Object.assign({ align: "right" }, hl)), TD("Additional subtotal", hl)],
    [TD("Taxation"), TD("(450)", { align: "right" }), TD("(450)", { align: "right" }), TD("Income taxes")],
    [TD("Profit for the year", Object.assign({}, B, { fill: { color: HEX.accent6 } })), TD("1,060", { align: "right", bold: true, fill: { color: HEX.accent6 } }), TD("1,060", { align: "right", bold: true, fill: { color: HEX.accent6 } }), TD("Unchanged", { bold: true, fill: { color: HEX.accent6 } })],
  ];
  s.addTable(rows, { x: 0.5, y: 1.4, w: 8.9, colW: [4.1, 1.85, 1.45, 1.5], fontSize: 12, color: HEX.dk1, rowH: 0.34, border: { type: "solid", pt: 0.5, color: "C9D3DD" }, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "IAS 1 vs IFRS 18 table" });
  const call = [
    ["Split", "\"Other income\" (310) mixes operating and investing items, so it must be split; \"other\" labels only where nothing more informative exists.", "IFRS 18.41–42, B25–B26"],
    ["Moved", "The associate, deposits/T-bills and dividends sit together in investing, above financing.", "IFRS 18.53–55"],
    ["Kept", "Profit before taxation stays as an additional subtotal.", "IFRS 18.24, 118(e)"],
  ];
  call.forEach((c, i) => {
    const y = 1.4 + i * 1.72;
    card(s, 9.7, y, 3.13, 1.55, C.background2, "Callout " + c[0]);
    s.addText([
      { text: c[0], options: { bold: true, color: C.accent2, fontSize: 15, breakLine: true } },
      { text: c[1], options: { color: C.text1, fontSize: 12, breakLine: true } },
      { text: c[2], options: { color: C.accent2, fontSize: 10.5, italic: true } },
    ], { x: 9.85, y: y + 0.08, w: 2.85, h: 1.4, valign: "top", margin: 0, isTextBox: true });
  });
  src(s, [{ t: "IFRS 18.24, 41–42, 53–55, 69–72, 118(e), B25–B26", u: "ifrs18" }, "figures: CFO paper, section 4.2; manual, Tables 14–15"]);
  s.addNotes(
`[1:30] This is the FY2026 statement on both bases. Revenue, cost of sales, distribution and administrative expenses do not change.

Three things move. Other income of 310 is split: scrap sales 100 and the vehicle gain 30 stay in operating; bank and T-bill income 140 and dividends 40 move to investing. Other expenses of 95 are split into WWF/WPPF 70 and the exchange loss 25, both operating but different in nature (IFRS 18.41–42). Finance costs of 410 are split into borrowing interest 350 and lease interest 60.

A new required subtotal appears: profit before financing and income taxes, 1,920. Profit before tax 1,510 and profit for the year 1,060 are the same on both bases.`);
}

// =========================================================
// 6. Operating profit bridge (waterfall built from shapes)
pres.addSection({ title: "Financial impact" });
{
  const s = content("Operating profit falls by 180 because investment income moves category, not because profit falls", "Financial impact");
  chips(s, ["illus"]);
  const steps = [
    ["IAS 1 operating profit", 1845, "total", C.accent5],
    ["Bank and T-bill income", -140, "delta", C.accent3],
    ["Dividends", -40, "delta", C.accent3],
    ["IFRS 18 operating profit", 1665, "total", C.accent1],
    ["Investing (75 + 140 + 40)", 255, "delta", C.accent2],
    ["Profit before financing and income taxes", 1920, "total", C.accent1],
    ["Financing", -410, "delta", C.accent3],
    ["Profit before taxation", 1510, "total", C.accent1],
    ["Income taxes", -450, "delta", C.accent3],
    ["Profit for the year", 1060, "total", C.accent2],
  ];
  const x0 = 0.6, base = 5.25, scale = 3.3 / 1920, step = 0.86, bw = 0.6;
  s.addShape(pres.shapes.LINE, { x: x0 - 0.05, y: base, w: step * steps.length, h: 0, line: { color: "9AA7B5", width: 1 }, objectName: "Bridge baseline" });
  let run = 0;
  steps.forEach((st, i) => {
    const [label, v, kind, col] = st;
    let top, h;
    if (kind === "total") { run = v; top = base - v * scale; h = v * scale; }
    else { const a = run, b = run + v; top = base - Math.max(a, b) * scale; h = Math.abs(v) * scale; run = b; }
    const x = x0 + i * step + (step - bw) / 2;
    s.addShape(pres.shapes.RECTANGLE, { x, y: top, w: bw, h: Math.max(h, 0.03), fill: { color: col }, line: { color: col, width: 0 }, objectName: "Bridge bar " + label });
    const txt = kind === "total" ? v.toLocaleString("en-US") : (v > 0 ? "+" : "(") + Math.abs(v).toLocaleString("en-US") + (v > 0 ? "" : ")");
    s.addText(txt, { x: x - 0.15, y: top - 0.32, w: bw + 0.3, h: 0.28, fontSize: 12, bold: true, color: C.text1, align: "center", margin: 0, isTextBox: true });
    s.addText(label, { x: x0 + i * step, y: base + 0.06, w: step - 0.04, h: 0.95, fontSize: 10, color: C.text1, align: "center", valign: "top", margin: 0, isTextBox: true });
  });
  card(s, 9.5, 1.45, 3.33, 4.9, C.accent1, "Message panel");
  s.addText([
    { text: "What has not changed", options: { bold: true, fontSize: 16, color: C.accent6, breakLine: true } },
    { text: "Profit for the year 1,060, profit before tax 1,510 and cash are the same on both bases. IFRS 18 changes presentation, not recognition or measurement.", options: { fontSize: 13, color: C.background1, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "What has changed", options: { bold: true, fontSize: 16, color: C.accent6, breakLine: true } },
    { text: "The 180 of investment income now sits below operating profit, in investing, next to the associate.", options: { fontSize: 13, color: C.background1, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "Watch point (J7)", options: { bold: true, fontSize: 16, color: C.accent6, breakLine: true } },
    { text: "If any tax proves to be a levy, it moves into operating and lowers operating profit and profit before tax, but not profit for the year.", options: { fontSize: 13, color: C.background1 } },
  ], { x: 9.7, y: 1.6, w: 2.95, h: 4.6, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.1, 4, 52–53, 59, 67, 69", u: "ifrs18" }, { t: "ICAP, 2024, pp. 5, 8", u: "icap24" }, "figures: CFO paper, sections 1, 4.2; manual, Step 5.4"]);
  s.addNotes(
`[1:30] The bridge on the left shows the whole effect. Start from today's operating profit of 1,845. Take out bank and T-bill income of 140 and dividends of 40 — they move to investing — and you reach IFRS 18 operating profit of 1,665.

Add back the investing category, 255 (the associate 75 plus the same 140 and 40), and you reach the new subtotal, profit before financing and income taxes, 1,920. Deduct financing 410 and you are at profit before tax of 1,510, as today. Deduct tax 450: profit for the year 1,060, as today.

The point for the Committee: the 180 is a reclassification. No income is lost and our underlying performance is unchanged. The one thing that could change profit before tax is judgement J7: ICAP treats final taxes, and minimum tax in part, as levies (ICAP, 2024, pp. 5, 8). Our facts show no such amounts, but we are checking the tax computation by 31 March 2027.`);
}

// =========================================================
// 7. EBITDA and covenant
{
  const s = content("EBITDA and the loan covenant: still above the minimum, with headroom narrowed by 180", "Financial impact");
  chips(s, ["illus", "cond"]);
  s.addChart(pres.charts.BAR, [{ name: "Rs m", labels: ["EBITDA, current basis", "EBITDA, IFRS 18 basis", "Covenant minimum (4 × 410)"], values: [2145, 1965, 1640] }], {
    x: 0.5, y: 1.4, w: 5.6, h: 4.0, barDir: "col", chartColors: [HEX.accent5, HEX.accent1, HEX.accent4],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 13, dataLabelFontBold: true, dataLabelColor: HEX.dk1, dataLabelFormatCode: "#,##0", dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: HEX.dk1, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 2400,
    valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    showTitle: true, title: "EBITDA vs covenant minimum (FY2026, Rs m)", titleFontSize: 13, titleColor: HEX.accent1, titleFontFace: "+mn-lt",
    barGapWidthPct: 60, objectName: "EBITDA vs minimum chart",
  });
  const rows = [
    [TH(""), TH("Current basis", { align: "right" }), TH("IFRS 18 basis", { align: "right" })],
    [TD("Operating profit"), TD("1,845", { align: "right" }), TD("1,665", { align: "right" })],
    [TD("Depreciation and amortisation"), TD("300", { align: "right" }), TD("300", { align: "right" })],
    [TD("IAS 36 impairments"), TD("assumed nil", { align: "right" }), TD("assumed nil", { align: "right" })],
    [TD("EBITDA", { bold: true }), TD("2,145", { align: "right", bold: true }), TD("1,965", { align: "right", bold: true })],
    [TD("Finance costs"), TD("410", { align: "right" }), TD("410", { align: "right" })],
    [TD("Cover (minimum 4×)", { bold: true, fill: { color: HEX.accent6 } }), TD("5.23×", { align: "right", bold: true, fill: { color: HEX.accent6 } }), TD("4.79×", { align: "right", bold: true, fill: { color: HEX.accent6 } })],
    [TD("Headroom above 1,640"), TD("505 (23.5%)", { align: "right" }), TD("325 (16.5%)", { align: "right" })],
  ];
  s.addTable(rows, { x: 6.45, y: 1.4, w: 6.38, colW: [2.9, 1.74, 1.74], fontSize: 12.5, color: HEX.dk1, rowH: 0.34, border: { type: "solid", pt: 0.5, color: "C9D3DD" }, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "Covenant table" });
  card(s, 6.45, 4.35, 3.1, 2.15, C.background2, "Floating scenario");
  s.addText([
    { text: "If floating (assumed, J6)", options: { bold: true, color: C.accent4, fontSize: 13.5, breakLine: true } },
    { text: "Covenant follows the published accounts: cover 4.79×; passes, but 180 less headroom from presentation alone.", options: { fontSize: 12, color: C.text1 } },
  ], { x: 6.6, y: 4.45, w: 2.8, h: 1.95, valign: "top", margin: 0, isTextBox: true });
  card(s, 9.73, 4.35, 3.1, 2.15, C.background2, "Frozen scenario");
  s.addText([
    { text: "If frozen", options: { bold: true, color: C.accent4, fontSize: 13.5, breakLine: true } },
    { text: "Standards fixed at signing: 2,145 continues, but Saher must run a second (IAS 1) calculation each year.", options: { fontSize: 12, color: C.text1 } },
  ], { x: 9.88, y: 4.45, w: 2.8, h: 1.95, valign: "top", margin: 0, isTextBox: true });
  s.addText("EBITDA is re-based to an IFRS 18.118(b) subtotal, so it needs no MPM note. Inventory write-downs (45) are not added back: they are not IAS 36 impairments (IFRS 18.83(a)(iv)–(v)). Label: \"Operating profit before depreciation and amortisation (EBITDA)\" (J5; IFRS 18.43).",
    { x: 0.5, y: 5.5, w: 5.75, h: 1.0, fontSize: 11.5, color: C.text1, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.43, 83(a)(iv)–(v), 117, 118(b)", u: "ifrs18" }, "loan agreement not seen (J6); figures: CFO paper, sections 4.3 and 5; manual, Tables 17–18"]);
  s.addNotes(
`[2:00] This is the slide with the most commercial consequence.

Our EBITDA today, 2,145, is built on the old operating profit, so it includes the 180 of investment income. The CFO paper re-bases it to operating profit before depreciation and amortisation, which is a subtotal listed in IFRS 18.118(b). On that basis EBITDA is 1,965 and needs no MPM reconciliation note. The inventory write-down of 45 is not added back because IFRS 18 separates it from IAS 36 impairments.

The covenant requires EBITDA of at least 4 times finance costs: a minimum of 1,640 on finance costs of 410. We have not seen the loan agreement's wording. If it follows the published accounts — the floating basis, our assumption J6 — cover falls from 5.23 to 4.79 times and headroom from 505 (23.5%) to 325 (16.5%). Still a pass, but with 180 less headroom purely from presentation. If the agreement is frozen at signing, 2,145 continues, but we must run a second calculation every year.

These are FY2026 figures; actual tests use the test-period figures. The CFO will write to the lender by 31 January 2027 to confirm the definitions, with agreement targeted by 30 June 2027.`);
}

// =========================================================
// 8. MPMs
{
  const s = content("Adjusted profit after tax becomes a management-defined performance measure if used in written material", "Financial impact");
  chips(s, ["illus", "assume"]);
  const pts = [
    ["What is an MPM", "A subtotal of income and expenses used in public communications outside the financial statements to give management's view of performance, and not listed in IFRS 18.118 or required by the Standards.", "IFRS 18.117, 119–120"],
    ["What counts as public", "Investor presentations, press releases and management commentary; not oral communications, their transcripts or social media posts.", "IFRS 18.B119"],
    ["What the note must give", "One note: why the measure is useful, how it is calculated, a reconciliation to the most comparable IFRS subtotal, the tax and NCI effect of each item, and a statement that it may not be comparable with other entities' measures.", "IFRS 18.122–123"],
    ["If it changes", "Explain the change and the reasons, and restate comparatives unless impracticable.", "IFRS 18.124"],
  ];
  pts.forEach((p, i) => {
    const y = 1.4 + i * 1.28;
    s.addShape(pres.shapes.OVAL, { x: 0.5, y: y + 0.12, w: 0.45, h: 0.45, fill: { color: C.accent2 }, line: { color: HEX.accent2, width: 0 }, objectName: "Number " + (i + 1) });
    s.addText(String(i + 1), { x: 0.5, y: y + 0.12, w: 0.45, h: 0.45, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText([
      { text: p[0] + "  ", options: { bold: true, color: C.accent1, fontSize: 14 } },
      { text: p[2], options: { italic: true, color: C.accent2, fontSize: 10.5, breakLine: true } },
      { text: p[1], options: { color: C.text1, fontSize: 12.5 } },
    ], { x: 1.1, y, w: 6.3, h: 1.2, valign: "top", margin: 0, isTextBox: true });
  });
  const rows = [
    [TH("Reconciliation (FY2026, illustrative)"), TH("Rs m", { align: "right" })],
    [TD("Profit for the year (IFRS 18.69(c))"), TD("1,060.0", { align: "right" })],
    [TD("Less: gain on disposal of delivery vehicles"), TD("(30.0)", { align: "right" })],
    [TD("Income tax effect at 25% (J4)"), TD("7.5", { align: "right" })],
    [TD("Effect on non-controlling interests (assumed nil)"), TD("nil", { align: "right" })],
    [TD("Adjusted profit after tax", { bold: true, fill: { color: HEX.accent6 } }), TD("1,037.5", { align: "right", bold: true, fill: { color: HEX.accent6 } })],
  ];
  s.addTable(rows, { x: 7.75, y: 1.4, w: 5.08, colW: [3.88, 1.2], fontSize: 12.5, color: HEX.dk1, rowH: 0.4, border: { type: "solid", pt: 0.5, color: "C9D3DD" }, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "MPM reconciliation" });
  card(s, 7.75, 4.0, 5.08, 2.5, C.background2, "MPM caveats");
  s.addText([
    { text: "Open points", options: { bold: true, color: C.accent3, fontSize: 14, breakLine: true } },
    { text: "Whether EBITDA and Adjusted profit after tax appear in written material is not confirmed; if they do not, no MPM note is needed.", options: { bullet: true, breakLine: true } },
    { text: "The 25% rate is the assignment's illustrative statutory rate (IFRS 18.B141(a)); not checked against Saher's tax position.", options: { bullet: true, breakLine: true } },
    { text: "MPM disclosures also go in each FY2028 quarterly report (IAS 34.16A(m)).", options: { bullet: true } },
  ], { x: 7.9, y: 4.1, w: 4.8, h: 2.35, fontSize: 12, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 4, isTextBox: true });
  src(s, [{ t: "IFRS 18.69(c), 117–124, B119, B141(a); IAS 34.16A(m) as amended by IFRS 18", u: "ifrs18" }, "figures: CFO paper, section 4.3; manual, Table 19"]);
  s.addNotes(
`[1:00] We also report Adjusted profit after tax: profit for the year without the vehicle gain, net of tax. IFRS 18 calls a measure like this a management-defined performance measure (IFRS 18.117) if it is used in written public communications such as investor presentations or press releases (B119).

If so, it must be disclosed in a single note in the financial statements with the reconciliation shown on the right: 1,060 less the 30 gain, plus 7.5 tax at the illustrative 25% rate, gives 1,037.5 (IFRS 18.122–123). If we change the definition later we must explain it and restate comparatives (124).

Two open points: we have not confirmed whether these measures appear in written material, and the 25% rate needs checking against our actual tax position. The draft note is due by 30 April 2027.`);
}

// =========================================================
// 9. Expense disclosures
{
  const s = content("We keep presenting expenses by function, but a new nature-of-expense note is required", "Financial impact");
  chips(s, ["illus", "open"]);
  const blocks = [
    ["Group and split", "Aggregate items with shared characteristics; split where they differ and the result is material. Use \"other\" only when no more informative label exists.", "IFRS 18.41–42, B25–B26"],
    ["Describe each function line", "A qualitative description of what cost of sales, distribution costs and administrative expenses contain.", "IFRS 18.82(b)"],
    ["Nature-of-expense note", "Totals for depreciation, amortisation, employee benefits, impairment losses and inventory write-downs, and the amount of each in each line item. Capitalised amounts explained qualitatively.", "IFRS 18.83, B84(b)"],
  ];
  blocks.forEach((b, i) => {
    const y = 1.4 + i * 1.7;
    card(s, 0.5, y, 5.6, 1.55, C.background2, "Requirement " + b[0]);
    s.addText([
      { text: b[0], options: { bold: true, color: C.accent1, fontSize: 14.5, breakLine: true } },
      { text: b[1], options: { color: C.text1, fontSize: 12.5, breakLine: true } },
      { text: b[2], options: { italic: true, color: C.accent2, fontSize: 10.5 } },
    ], { x: 0.68, y: y + 0.08, w: 5.25, h: 1.4, valign: "top", margin: 0, isTextBox: true });
  });
  const rows = [
    [TH("Nature total"), TH("Rs m", { align: "right" }), TH("Function line(s), from the facts")],
    [TD("Depreciation"), TD("280", { align: "right" }), TD("Distribution (vehicles); rest of split not given", { color: C.accent4 })],
    [TD("Amortisation"), TD("20", { align: "right" }), TD("Administrative expenses (software)")],
    [TD("Employee benefits"), TD("1,150", { align: "right" }), TD("Split across function lines not given", { color: C.accent4 })],
    [TD("Impairment losses (IAS 36)"), TD("assumed nil", { align: "right" }), TD("–")],
    [TD("Inventory write-downs"), TD("45", { align: "right" }), TD("Cost of sales")],
  ];
  s.addTable(rows, { x: 6.45, y: 1.4, w: 6.38, colW: [2.1, 1.25, 3.03], fontSize: 12.5, color: HEX.dk1, rowH: 0.42, border: { type: "solid", pt: 0.5, color: "C9D3DD" }, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "Nature note table" });
  card(s, 6.45, 4.3, 6.38, 1.65, C.accent1, "Data gap panel");
  s.addText([
    { text: "Data gap the Committee should know about", options: { bold: true, color: C.accent6, fontSize: 14, breakLine: true } },
    { text: "The facts do not split depreciation (beyond vehicles) or employee benefits (1,150) across function lines, and do not identify capitalised amounts. Head of Costing / FP&A is to provide a cost-centre analysis by 31 March 2027.", options: { color: C.background1, fontSize: 12.5 } },
  ], { x: 6.65, y: 4.42, w: 6.0, h: 1.45, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.41–42, 82(b), 83, B25–B26, B84(b)", u: "ifrs18" }, "figures: CFO paper, section 4.4; manual, Table 16 and Step 8"]);
  s.addNotes(
`[1:00] IFRS 18 tightens the rules on grouping and splitting (IFRS 18.41–42). Our "Other income" line mixes operating and investing items, so it has to be split, which we have already seen.

Because we present expenses by function, two new disclosures follow: a description of what each function line contains (82(b)), and a single note giving depreciation, amortisation, employee benefits, impairments and inventory write-downs, with the amount in each line item (83).

We already know amortisation 20 sits in administration and inventory write-downs 45 in cost of sales. We do not yet have the split of depreciation beyond vehicles or of employee benefits of 1,150. Costing will produce that analysis by 31 March 2027.`);
}

// =========================================================
// 10. Cash flow
{
  const s = content("Cash flows are reclassified, not reduced: the net change in cash is nil", "Financial impact");
  chips(s, ["illus", "verified"]);
  s.addText([
    { text: "New starting point  ", options: { bold: true, color: C.accent1, fontSize: 14.5 } },
    { text: "IAS 7.18(b), 20", options: { italic: true, color: C.accent2, fontSize: 10.5, breakLine: true } },
    { text: "The indirect method starts from operating profit, not profit before tax: 1,510 + finance costs 410 − investment income 180 − associate 75 = 1,665.", options: { color: C.text1, fontSize: 12.5 } },
  ], { x: 0.5, y: 1.4, w: 12.33, h: 0.8, valign: "top", margin: 0, isTextBox: true });
  const rows = [
    [TH("Cash flow"), TH("Rs m", { align: "right" }), TH("Today"), TH("IFRS 18"), TH("Operating", { align: "right" }), TH("Investing", { align: "right" }), TH("Financing", { align: "right" })],
    [TD("Interest paid"), TD("(395)", { align: "right" }), TD("Operating"), TD("Financing"), TD("+395", { align: "right" }), TD("–", { align: "right" }), TD("(395)", { align: "right" })],
    [TD("Interest received"), TD("135", { align: "right" }), TD("Operating"), TD("Investing"), TD("(135)", { align: "right" }), TD("+135", { align: "right" }), TD("–", { align: "right" })],
    [TD("Dividends received"), TD("40", { align: "right" }), TD("Operating"), TD("Investing"), TD("(40)", { align: "right" }), TD("+40", { align: "right" }), TD("–", { align: "right" })],
    [TD("Dividends paid"), TD("(300)", { align: "right" }), TD("Financing"), TD("Financing"), TD("–", { align: "right" }), TD("–", { align: "right" }), TD("–", { align: "right" })],
    [TD("Total change", { bold: true, fill: { color: HEX.accent6 } }), TD("", { fill: { color: HEX.accent6 } }), TD("", { fill: { color: HEX.accent6 } }), TD("", { fill: { color: HEX.accent6 } }), TD("+220", { align: "right", bold: true, fill: { color: HEX.accent6 } }), TD("+175", { align: "right", bold: true, fill: { color: HEX.accent6 } }), TD("(395)", { align: "right", bold: true, fill: { color: HEX.accent6 } })],
  ];
  s.addTable(rows, { x: 0.5, y: 2.35, w: 8.2, colW: [1.9, 0.9, 1.15, 1.15, 1.03, 1.03, 1.04], fontSize: 12.5, color: HEX.dk1, rowH: 0.42, border: { type: "solid", pt: 0.5, color: "C9D3DD" }, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "Cash flow moves table" });
  const tiles = [["+220", "Operating", C.accent1], ["+175", "Investing", C.accent2], ["(395)", "Financing", C.accent3], ["nil", "Net change in cash", C.accent5]];
  tiles.forEach((t, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 9.0 + col * 1.95, y = 2.35 + row * 1.3;
    card(s, x, y, 1.83, 1.18, t[2], "Tile " + t[1]);
    s.addText([{ text: t[0], options: { bold: true, fontSize: 22, fontFace: "Cambria", breakLine: true } }, { text: t[1], options: { fontSize: 11 } }],
      { x, y, w: 1.83, h: 1.18, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText([
    { text: "Rule: ", options: { bold: true, color: C.accent1 } },
    { text: "with no specified main business activity, interest paid is financing and interest and dividends received are investing (IAS 7.34A); dividends paid stay in financing (IAS 7.33A). The IAS 7 amendments apply with IFRS 18, so first in FY2028, with FY2027 restated (IAS 7.64; IFRS 18.31).", options: { color: C.text1 } },
  ], { x: 0.5, y: 5.1, w: 8.2, h: 1.0, fontSize: 12.5, valign: "top", margin: 0, isTextBox: true });
  s.addText([
    { text: "Not in the facts: ", options: { bold: true, color: C.accent4 } },
    { text: "current section totals, working capital, tax paid and disposal proceeds. Only the changes are shown.", options: { color: C.text1 } },
  ], { x: 9.0, y: 5.1, w: 3.83, h: 1.0, fontSize: 12, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IAS 7.18(b), 20, 33A, 34A, 64 and IFRS 18.31 (IFRS 18 incl. Appendix D)", u: "ifrs18" }, "figures: CFO paper, section 4.5; manual, Tables 21–22"]);
  s.addNotes(
`[1:00] The cash flow statement changes in two ways, through IFRS 18's amendments to IAS 7.

First, the indirect method now starts from operating profit, not profit before tax (IAS 7.18(b)). Second, because we have no specified main business activity, interest paid moves to financing, and interest and dividends received move to investing (IAS 7.34A). Dividends paid stay in financing.

On FY2026 flows: operating cash flow rises by 220, investing by 175, and financing falls by 395. The net change in cash is nil. Again, this is presentation; our cash generation is unchanged. Note that a higher operating cash flow figure is not an improvement in performance and should not be described as one in investor material.

We do not yet have the section totals, so only the changes are shown.`);
}

// =========================================================
// 11. Comparative and quarterly reporting
pres.addSection({ title: "Implementation" });
{
  const s = content("Quarterly reports switch first: the 30 September 2027 quarter is the first IFRS 18 report", "Implementation");
  chips(s, ["verified"]);
  const req = [
    ["Annual (FY2028)", "Restate FY2027; reconcile each FY2027 line item, IFRS 18 to IAS 1. Earlier periods may be reconciled but need not be.", "IFRS 18.C2–C3, C6"],
    ["Each FY2028 quarter", "Present the headings Saher expects to use and the required subtotals, despite IAS 34.10; reconcile each line item for the comparative quarter and year to date.", "IFRS 18.C4–C5"],
    ["MPMs in quarters", "Include the MPM disclosures in the interim report.", "IAS 34.16A(m)"],
    ["FY2027 annual report", "Disclose that IFRS 18 is issued but not yet applied, and its expected impact.", "IAS 8.30–31"],
  ];
  req.forEach((r, i) => {
    const y = 1.4 + i * 1.27;
    card(s, 0.5, y, 5.3, 1.15, C.background2, "Requirement " + r[0]);
    s.addText([
      { text: r[0] + "  ", options: { bold: true, color: C.accent1, fontSize: 13.5 } },
      { text: r[2], options: { italic: true, color: C.accent2, fontSize: 10.5, breakLine: true } },
      { text: r[1], options: { color: C.text1, fontSize: 12 } },
    ], { x: 0.65, y: y + 0.06, w: 5.0, h: 1.05, valign: "top", margin: 0, isTextBox: true });
  });
  const rows = [
    [TH("FY2028 report"), TH("Comparative periods to reconcile"), TH("Statutory deadline")],
    [TD("Q1, quarter to 30 Sep 2027", { bold: true }), TD("Quarter to 30 Sep 2026"), TD("30 Oct 2027 (30 days)")],
    [TD("Q2, quarter to 31 Dec 2027", { bold: true }), TD("Quarter and six months to 31 Dec 2026"), TD("29 Feb 2028 (60 days); auditors' limited-scope review")],
    [TD("Q3, quarter to 31 Mar 2028", { bold: true }), TD("Quarter and nine months to 31 Mar 2027"), TD("30 Apr 2028 (30 days)")],
    [TD("Annual, year to 30 Jun 2028", { bold: true }), TD("Year to 30 Jun 2027"), TD("AGM by 28 Oct 2028 (120 days)")],
  ];
  s.addTable(rows, { x: 6.1, y: 1.4, w: 6.73, colW: [2.15, 2.3, 2.28], fontSize: 12, color: HEX.dk1, rowH: 0.6, border: { type: "solid", pt: 0.5, color: "C9D3DD" }, valign: "middle", margin: [0, 0.08, 0, 0.08], objectName: "Quarterly table" });
  card(s, 6.1, 4.65, 6.73, 1.5, C.accent4, "Implication panel");
  s.addText([
    { text: "Implication: the data must be captured now", options: { bold: true, fontSize: 14, color: C.background1, breakLine: true } },
    { text: "The FY2027 quarters (from 30 September 2026) are the comparatives. Q1 and Q2 FY2027 must be rebuilt on the IFRS 18 basis, and every month from January 2027 closed on both bases.", options: { fontSize: 12.5, color: C.background1 } },
  ], { x: 6.3, y: 4.75, w: 6.35, h: 1.3, valign: "top", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.C2–C6; IAS 34.10, 16A(m) as amended", u: "ifrs18" }, { t: "IAS 8.30–31", u: "ias8" }, { t: "SECP, n.d. (Companies Act 2017, ss. 223, 237)", u: "secp" }]);
  s.addNotes(
`[1:30] The quarterly reports switch before the annual report. In FY2028, each quarterly report must present the IFRS 18 headings and required subtotals, even though IAS 34.10 would normally follow the last annual statements, which are IAS 1 (IFRS 18.C4). Each must reconcile every line item for the comparative quarter and the year to date (C5), and include any MPM disclosures (IAS 34.16A(m)).

The first IFRS 18 report is therefore the quarter to 30 September 2027, due by 30 October 2027. The half year is due within 60 days and needs the auditors' limited-scope review. These deadlines come from SECP's summary of the Companies Act, not the Act's text.

The practical consequence: the comparatives are FY2027's quarters, which start with the quarter to 30 September 2026, already behind us. So the team rebuilds Q1 and Q2 of FY2027 and closes every month from January 2027 on both bases.

Also, the FY2027 annual report must disclose that IFRS 18 is issued but not yet applied (IAS 8.30–31).`);
}

// =========================================================
// 12. Timetable
{
  const s = content("Implementation timetable: eleven milestones from now to the first IFRS 18 annual report", "Implementation");
  chips(s, ["verified"]);
  const ms = [
    ["31 Jan 2027", "Lender letter on covenant definitions", "CFO, Treasurer"],
    ["31 Mar 2027", "Policy and J1–J7 approved; accounts mapped; nature data", "FC; Audit Committee"],
    ["30 Apr 2027", "EBITDA re-based; MPM note drafted", "CFO, Investor Relations"],
    ["30 Jun 2027", "FY2027 closed on both bases; cash-flow template; lender agreement", "FC, ERP; CFO"],
    ["1 Jul 2027", "FY2028 begins: first IFRS 18 year", "–"],
    ["Aug 2027", "Dry run of restated FY2027 with auditors", "CFO, audit partner"],
    ["Sep 2027", "Preview to analysts and the lender", "Investor Relations"],
    ["30 Oct 2027", "First IFRS 18 quarterly report filed (Q1)", "FC; Board approves"],
    ["29 Feb 2028", "Q2 filed, with auditors' review", "FC; Board"],
    ["30 Apr 2028", "Q3 filed", "FC; Board"],
    ["28 Oct 2028", "AGM deadline for first IFRS 18 annual report", "Board"],
  ];
  const lx = 1.45, lw = 10.4, ly = 3.95, st = lw / (ms.length - 1);
  s.addShape(pres.shapes.RECTANGLE, { x: lx, y: ly - 0.05, w: st * 4, h: 0.1, fill: { color: C.accent3 }, line: { color: HEX.accent3, width: 0 }, objectName: "Line FY2027" });
  s.addShape(pres.shapes.RECTANGLE, { x: lx + st * 4, y: ly - 0.05, w: st * 6, h: 0.1, fill: { color: C.accent2 }, line: { color: HEX.accent2, width: 0 }, objectName: "Line FY2028" });
  ms.forEach((m, i) => {
    const cx = lx + i * st;
    const up = i % 2 === 0;
    s.addShape(pres.shapes.OVAL, { x: cx - 0.11, y: ly - 0.11, w: 0.22, h: 0.22, fill: { color: C.background1 }, line: { color: HEX.accent1, width: 2.5 }, objectName: "Milestone dot " + m[0] });
    s.addShape(pres.shapes.LINE, { x: cx, y: up ? ly - 0.5 : ly + 0.12, w: 0, h: 0.38, line: { color: HEX.accent5, width: 1 }, objectName: "Milestone stem " + m[0] });
    const bw = 2.0, bx = cx - bw / 2;
    const by = up ? 2.0 : 4.5;
    s.addText([
      { text: m[0], options: { bold: true, color: C.accent1, fontSize: 12.5, breakLine: true } },
      { text: m[1], options: { color: C.text1, fontSize: 11, breakLine: true } },
      { text: m[2], options: { color: C.accent2, fontSize: 10, italic: true } },
    ], { x: bx, y: by, w: bw, h: 1.42, valign: up ? "bottom" : "top", align: "center", margin: 0, isTextBox: true });
  });
  s.addText("FY2027: IAS 1 published; capture on both bases (Jan–Jun 2027; rebuild Jul–Dec 2026)", { x: 0.5, y: 6.05, w: 6.0, h: 0.3, fill: { color: C.accent3 }, color: C.background1, fontSize: 10.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, objectName: "Phase FY2027" });
  s.addText("FY2028: first IFRS 18 year and quarters", { x: 6.7, y: 6.05, w: 3.6, h: 0.3, fill: { color: C.accent2 }, color: C.background1, fontSize: 10.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, objectName: "Phase FY2028" });
  s.addText("Evenly spaced, not to scale. FC = Financial Controller.", { x: 10.45, y: 6.05, w: 2.4, h: 0.25, fontSize: 10, italic: true, color: C.accent5, margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.C1–C5", u: "ifrs18" }, { t: "SECP, n.d. (ss. 223, 237)", u: "secp" }, "internal dates: CFO paper, section 7 (recommendations 1–9); manual, Tables 4–5"]);
  s.addNotes(
`[1:30] The timetable runs from the lender letter at the end of January to the AGM deadline for the first IFRS 18 annual report in October 2028.

The internal dates — 31 January, 31 March, 30 April, 30 June, August and September 2027 — come from the CFO paper's recommendations. The filing deadlines come from the Companies Act 2017 as summarised by SECP. The period dates come from the standard.

The critical path is the first half of 2027: the policy approved by this Committee by 31 March, the chart of accounts mapped, and FY2027 captured on both bases so the comparatives exist. If 31 March slips, the dual capture runs on a provisional mapping and January to March must be re-run.

The auditor dry run in August 2027 is the main quality gate before the first IFRS 18 quarter.`);
}

// =========================================================
// 13. Risks
pres.addSection({ title: "Risks and decisions" });
{
  const s = content("Six risks to manage, each with an owner and a date", "Risks and decisions");
  chips(s, ["cond", "open"]);
  const rows = [
    [TH("Risk"), TH("Why it matters for Saher"), TH("Mitigation (owner, date)")],
    [TD("Covenant definition unclear", { bold: true }), TD("If floating, headroom falls from 505 to 325 on FY2026 figures; if frozen, a second calculation is needed every year (J6)"), TD("Lender letter by 31 Jan 2027; agreed by 30 Jun 2027 (CFO, Treasurer)")],
    [TD("Comparatives not captured", { bold: true }), TD("FY2028 reports must reconcile each FY2027 line item, quarterly and annual (IFRS 18.C3, C5)"), TD("Dual capture Jan–Jun 2027, rebuild Jul–Dec 2026; monthly tie-outs (FC, ERP team)")],
    [TD("Part of tax is a levy", { bold: true }), TD("A levy would move to operating, lowering operating profit and profit before tax (J7; ICAP, 2024, pp. 5, 8)"), TD("Tax computation split by 31 Mar 2027 (FC); monitor IASB exposure draft")],
    [TD("Conflicting investor figures", { bold: true }), TD("Briefings reusing IAS 1 figures would conflict with restated comparatives (IFRS 18.C2); MPM note if written (122–123)"), TD("EBITDA re-based, MPM note drafted by 30 Apr 2027; preview Sep 2027 (CFO, IR)")],
    [TD("Nature-note data missing", { bold: true }), TD("Depreciation and employee benefits (1,150) are not split by function line (IFRS 18.83)"), TD("Cost-centre analysis by 31 Mar 2027 (Head of Costing / FP&A)")],
    [TD("First quarter under time pressure", { bold: true }), TD("First IFRS 18 interim due 30 Oct 2027, with new headings, subtotals and reconciliations (IFRS 18.C4–C5)"), TD("Auditor dry run Aug 2027; Board approval of Q1 (CFO, FC)")],
  ];
  s.addTable(rows, { x: 0.5, y: 1.4, w: 12.33, colW: [2.6, 5.33, 4.4], fontSize: 12, color: HEX.dk1, rowH: 0.7, border: { type: "solid", pt: 0.5, color: "C9D3DD" }, valign: "middle", margin: [0, 0.1, 0, 0.1], objectName: "Risk table" });
  s.addText("Risks are drawn from the CFO paper and manual; they are not ranked. Mitigations are the paper's recommendations and the manual's steps.", { x: 0.5, y: 6.38, w: 12.33, h: 0.25, fontSize: 10, italic: true, color: C.accent5, margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.C2–C5, 83, 122–123", u: "ifrs18" }, { t: "ICAP, 2024, pp. 5, 8", u: "icap24" }, "CFO paper, sections 5–7; manual, Tables 5 and 8"]);
  s.addNotes(
`[1:30] Six risks, each tied to a recommendation in the CFO paper.

The covenant is the most commercially sensitive: until we see the agreement's definitions we cannot confirm whether the 180 reduction in EBITDA applies to the test.

The second is operational: if FY2027 is not captured on both bases, we cannot produce the required reconciliations, quarterly or annual.

Third, tax: if some of our tax is final or minimum tax that ICAP would treat as a levy, operating profit and profit before tax change.

Fourth, investor messaging: after restatement, any reuse of IAS 1 figures would conflict with the comparatives.

Fifth, the nature-of-expense data, and sixth, the short window to the first IFRS 18 quarter in October 2027.

I have not ranked these; the Committee may wish to.`);
}

// =========================================================
// 14. Judgements
{
  const s = content("Seven judgements for approval as part of the classification policy", "Risks and decisions");
  chips(s, ["assume"]);
  const js = [
    ["J1", "WPPF and WWF (70) are operating: not IAS 12 tax, so they default to operating", "IFRS 18.52, 67; ICAP, 2024, p. 9"],
    ["J2", "Exchange loss on the supplier payable (25) is operating: it follows the purchase", "IFRS 18.B53(a), B65, B67"],
    ["J3", "Bank deposit and T-bill income (140) is investing either way; only the route depends on whether they are cash equivalents", "IFRS 18.53(b)–(c), B39, B46(a), B47(a)"],
    ["J4", "Scrap sales stay outside revenue (operating); vehicle gain shown separately; 25% used as an illustrative statutory rate", "IFRS 18.52, B141(a)"],
    ["J5", "EBITDA label: \"Operating profit before depreciation and amortisation (EBITDA)\"", "IFRS 18.43, 118(b)"],
    ["J6", "Covenant follows published accounts (floating), with finance costs of 410 including lease interest", "Loan agreement not seen"],
    ["J7", "All taxation (450) is IAS 12 tax; any levy would move to operating. IASB exposure draft to be monitored", "IFRS 18.67; ICAP, 2024, pp. 5, 8; IASB, 2026, pp. 9, 11"],
  ];
  js.forEach((j, i) => {
    const col = i < 4 ? 0 : 1, row = i < 4 ? i : i - 4;
    const x = 0.5 + col * 6.25, y = 1.4 + row * 1.2;
    card(s, x, y, 6.05, 1.08, C.background2, "Judgement " + j[0]);
    s.addText(j[0], { x: x + 0.12, y: y + 0.2, w: 0.68, h: 0.68, fill: { color: j[0] === "J6" || j[0] === "J7" ? C.accent3 : C.accent1 }, color: C.background1, bold: true, fontSize: 16, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.OVAL });
    s.addText([
      { text: j[1], options: { color: C.text1, fontSize: 12.5, breakLine: true } },
      { text: j[2], options: { italic: true, color: C.accent2, fontSize: 10.5 } },
    ], { x: x + 0.95, y: y + 0.06, w: 4.98, h: 0.98, valign: "middle", margin: 0, isTextBox: true });
  });
  card(s, 6.75, 5.0, 6.05, 1.48, C.accent1, "Judgement note");
  s.addText([
    { text: "Why these are judgements: ", options: { bold: true, color: C.accent6 } },
    { text: "IFRS 18 does not settle these points outright. J6 and J7 (amber) depend on facts not yet seen: the loan agreement and the tax computation.", options: { color: C.background1 } },
  ], { x: 6.95, y: 5.1, w: 5.7, h: 1.3, fontSize: 12.5, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "IFRS 18.43, 52–53, 67, 118(b), B39–B47, B53, B65–B67, B141(a)", u: "ifrs18" }, { t: "ICAP, 2024, pp. 5, 8, 9", u: "icap24" }, { t: "IASB, 2026, pp. 9, 11", u: "ed" }, "CFO paper, section 6"]);
  s.addNotes(
`[1:00] These are the seven judgements in section 6 of the CFO paper. They form part of the classification policy coming to the Committee.

J1 to J5 are classification and labelling choices where the standard is silent or gives a choice of route; none changes profit for the year.

J6 and J7, in amber, rest on facts we have not yet seen. J6 assumes the covenant follows the published accounts. J7 assumes all 450 of tax is income tax under IAS 12. ICAP's 2024 guidance treats final taxes, and minimum tax in part, as levies; the IASB's December 2026 exposure draft proposes putting taxes that substitute for income taxes in the income taxes category, but it is not yet a requirement.`);
}

// =========================================================
// 15. Decisions
{
  const s = content("Decisions and approvals: what we ask today and what follows", "Risks and decisions");
  chips(s, ["verified"]);
  const cols = [
    ["APPROVE", C.accent2, "Classification policy", "Category mapping (CFO paper, Table 4.1) and judgements J1–J7, drafted by the Financial Controller and decided by the CFO.", "Target: by 31 March 2027", "CFO paper, recommendation 1"],
    ["ENDORSE", C.accent1, "Implementation plan", "Recommendations 1–9: owners and dates for dual capture, nature note, EBITDA and MPM, cash flow, auditor dry run, investor preview and the first IFRS 18 quarter.", "Now", "CFO paper, section 7"],
    ["NOTE", C.accent5, "CFO actions", "Lender letter on covenant definitions by 31 January 2027 (agreed by 30 June 2027); EBITDA re-based and relabelled; MPM note drafted by 30 April 2027.", "CFO decisions", "CFO paper, recommendations 4–5"],
    ["LATER", C.accent3, "Board approval", "First IFRS 18 quarterly report (quarter ending 30 September 2027), with headings, subtotals, reconciliations and MPM disclosures.", "By 30 October 2027", "CFO paper, recommendation 9; IAS 34.16A(m)"],
  ];
  cols.forEach((c, i) => {
    const x = 0.5 + i * 3.1, w = 2.93, y = 1.4;
    card(s, x, y, w, 4.15, C.background2, c[2] + " card");
    s.addText(c[0], { x, y, w, h: 0.55, fill: { color: c[1] }, color: C.background1, bold: true, fontSize: 16, align: "center", valign: "middle", margin: 0, isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, charSpacing: 2 });
    s.addText(c[2], { x: x + 0.18, y: y + 0.7, w: w - 0.36, h: 0.5, fontFace: "Cambria", fontSize: 16, bold: true, color: C.accent1, valign: "top", margin: 0, isTextBox: true });
    s.addText(c[3], { x: x + 0.18, y: y + 1.25, w: w - 0.36, h: 1.75, fontSize: 12.5, color: C.text1, valign: "top", margin: 0, isTextBox: true });
    s.addText(c[4], { x: x + 0.18, y: y + 3.0, w: w - 0.36, h: 0.55, fontSize: 13, bold: true, color: c[1], valign: "top", margin: 0, isTextBox: true });
    s.addText(c[5], { x: x + 0.18, y: y + 3.5, w: w - 0.36, h: 0.55, fontSize: 10.5, italic: true, color: C.accent2, valign: "top", margin: 0, isTextBox: true });
  });
  card(s, 0.5, 5.75, 12.33, 0.75, C.accent6, "No new decisions note");
  s.addText([{ text: "Scope: ", options: { bold: true, color: C.accent1 } }, { text: "these are the only approvals set out in the CFO paper and manual; this deck adds none. The control design in the manual (Tables 6–7) is a proposal and has not been approved.", options: { color: C.text1 } }], { x: 0.7, y: 5.8, w: 11.93, h: 0.65, fontSize: 12.5, valign: "middle", margin: 0, isTextBox: true });
  src(s, [{ t: "IAS 34.16A(m), IFRS 18.C4–C5", u: "ifrs18" }, { t: "CFO paper, sections 1, 6 and 7", u: "repo" }]);
  s.addNotes(
`[1:30] To close the decision part.

Approve: the classification policy, mapping plus judgements J1 to J7. Under recommendation 1 of the CFO paper this Committee approves it by 31 March 2027. If the Committee is comfortable with the approach today, the Financial Controller will bring the signed policy back for formal approval by that date.

Endorse: the plan and timetable in section 7 of the paper, with its owners.

Note: the actions that sit with the CFO — the lender letter, the EBITDA re-base and the MPM note.

Later: the Board approves the first IFRS 18 quarterly report, for the quarter ending 30 September 2027.

These are the only decisions in the CFO paper and manual; this deck adds none.`);
}

// =========================================================
// 16. Next steps and unresolved matters
pres.addSection({ title: "Close" });
{
  const s = content("Next steps and matters we could not verify", "Close");
  chips(s, ["open"]);
  card(s, 0.5, 1.4, 5.6, 5.1, C.accent1, "Next steps panel");
  s.addText("Next 90 days", { x: 0.75, y: 1.55, w: 5.1, h: 0.45, fontFace: "Cambria", fontSize: 18, bold: true, color: C.background1, margin: 0, isTextBox: true });
  s.addText([
    { text: "Rebuild Q1 and Q2 FY2027 on the IFRS 18 basis; close each month from January 2027 on both bases", options: { bullet: true, breakLine: true } },
    { text: "31 Jan 2027: lender letter on covenant definitions", options: { bullet: true, breakLine: true } },
    { text: "31 Mar 2027: classification policy to this Committee; chart of accounts mapped", options: { bullet: true, breakLine: true } },
    { text: "31 Mar 2027: tax split, deposit and T-bill terms, cost-centre analysis", options: { bullet: true, breakLine: true } },
    { text: "30 Apr 2027: EBITDA re-base and MPM note drafts", options: { bullet: true } },
  ], { x: 0.75, y: 2.1, w: 5.15, h: 4.2, fontSize: 15, color: C.background1, valign: "top", margin: 0, paraSpaceAfter: 8, isTextBox: true });
  const items = [
    ["Loan agreement wording", "EBITDA and finance-cost definitions; floating or frozen (J6)"],
    ["Tax split and rate", "Any final or minimum tax (J7); the 25% rate"],
    ["Deposit and T-bill terms", "Cash equivalents or not (route of J3 only)"],
    ["Form of investor briefings", "Written or oral: decides whether MPM notes are needed"],
    ["Cash-flow totals; function split", "Not in the facts; only changes and known allocations shown"],
    ["FY2027 and quarterly figures", "Not yet available; FY2026 illustrates throughout"],
    ["Controls (manual Tables 6–7)", "Proposed design; not approved"],
    ["Sources", "S.R.O. copy not compared with SECP's PDF; deadlines from SECP's summary, not the Act"],
  ];
  s.addText("Could not verify", { x: 6.45, y: 1.4, w: 6.38, h: 0.4, fontFace: "Cambria", fontSize: 17, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  items.forEach((it, i) => {
    const y = 1.9 + i * 0.57;
    s.addShape(pres.shapes.OVAL, { x: 6.45, y: y + 0.12, w: 0.2, h: 0.2, fill: { color: C.accent5 }, line: { color: HEX.accent5, width: 0 }, objectName: "Open item dot" });
    s.addText([{ text: it[0] + ": ", options: { bold: true, color: C.accent1 } }, { text: it[1], options: { color: C.text1 } }],
      { x: 6.8, y, w: 6.03, h: 0.52, fontSize: 12, valign: "middle", margin: 0, isTextBox: true });
  });
  src(s, ["CFO paper, \"Could not verify\" and section 7; manual, \"Could not verify\" and Table 8", { t: "IFRS 18.B119", u: "ifrs18" }]);
  s.addNotes(
`[0:30] The next 90 days are about data and definitions: rebuilding the FY2027 quarters, the lender letter, and the information needed for the policy that comes back to this Committee by 31 March 2027.

On the right are the matters we could not verify. They are the same items listed in the CFO paper and manual. None changes profit for the year; J6 and J7 could change the covenant result and operating profit respectively. We will report back on each as it is closed.`);
}

// =========================================================
// 17. References
{
  const s = content("Principal references", "Close");
  chips(s, ["verified"]);
  const refs = [
    ["IFRS 18 Presentation and Disclosure in Financial Statements, incl. Appendix C and Appendix D amendments to IAS 7, IAS 8, IAS 33 and IAS 34", "IASB, IFRS Foundation, April 2024", "ifrs18"],
    ["S.R.O. 2444(I)/2025: adoption of IFRS 18 and IFRS 19, p. 1", "SECP, 12 December 2025", "sro"],
    ["Annual Report 2025: Reports of the Boards (Accounting Standards Board), pp. 162–163", "ICAP, 2025", "icap25"],
    ["IAS 12 Application Guidance on Accounting for Minimum Taxes and Final Taxes, pp. 5, 8, 9", "ICAP, May 2024", "icap24"],
    ["Exposure Draft IASB/ED/2026/2 Presentation of Tax Charges that Substitute for Income Taxes, pp. 9, 11", "IASB, December 2026", "ed"],
    ["IAS 8 Basis of Preparation of Financial Statements, paragraphs 28, 30–31", "IASB, 2026 issued text", "ias8"],
    ["IAS 7 Statement of Cash Flows, paragraphs 6–7", "IASB, 2026 issued text", "ias7"],
    ["Annual financial statements: filing requirements under the Companies Act 2017 (ss. 223, 237)", "SECP, n.d.; read 15 December 2026", "secp"],
    ["IFRS 18 and Saher Distributors Limited (CFO paper) and IFRS 18 transition manual", "Assignment repository, 14 and 15 December 2026", "repo"],
  ];
  refs.forEach((r, i) => {
    const y = 1.4 + i * 0.56;
    s.addText([
      { text: r[0], options: { bold: true, color: C.accent1, hyperlink: { url: U[r[2]], tooltip: "Open source" }, breakLine: true } },
      { text: r[1] + "  ·  " + U[r[2]].replace(/^https?:\/\//, "").slice(0, 95) + (U[r[2]].length > 103 ? "…" : ""), options: { color: C.accent5, fontSize: 10 } },
    ], { x: 0.5, y, w: 12.33, h: 0.52, fontSize: 12, valign: "top", margin: 0, isTextBox: true });
  });
  s.addText("Every title above is a link. Saher Distributors Limited is fictional; its figures come from the assignment facts.", { x: 0.5, y: 6.5, w: 12.33, h: 0.3, fontSize: 10, italic: true, color: C.accent5, margin: 0, isTextBox: true });
  s.addNotes(`[0:00] For reference only; not presented. Every title is a link to the source. Paragraph and page references are given on each slide's source line.`);
}

(async () => {
  await pres.writeFile({ fileName: "ifrs18-audit-committee-deck.pptx" });
  await applyTheme("ifrs18-audit-committee-deck.pptx", THEME);
  console.log("written");
})();
