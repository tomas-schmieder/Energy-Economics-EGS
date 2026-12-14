// Builds "ENMGT 5200 Final Report.docx" in the project root.
//
//   node build_final_report.js            (needs the `docx` npm package)
//
// Figures come from ../model/figures, equations from ./equations (LaTeX, see make_equations.py).
// Citations are written in the text as [@key] and numbered in order of first appearance;
// the Works Cited page is generated from the same keys, so numbers always match.

const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, BorderStyle, WidthType, VerticalAlign, PageNumber,
  ExternalHyperlink, TabStopType, HeadingLevel, TableLayoutType, SectionType, NumberFormat,
} = require("docx");

const ROOT = path.resolve(__dirname, "..", "..");
const FIG = path.join(ROOT, "model", "figures");
const EQ = path.join(__dirname, "equations");
const RFIG = path.join(__dirname, "figures");
// Output: "Final Report/ENMGT 5200 - Final Report.docx", or the path given as the first argument.
const OUT = process.argv[2] ? path.resolve(process.argv[2]) : path.join(ROOT, "Final Report", "ENMGT 5200 - Final Report.docx");

const FONT = "Times New Roman";
const BODY = 24;      // 12 pt (docx sizes are half-points)
const SMALL = 20;     // 10 pt, tables
const CAP = 22;       // 11 pt, captions
const TEXT_W = 9360;  // 6.5 in text width in DXA

// ---------------------------------------------------------------- sources
const SOURCES = {
  q3_10q: { text: "Fervo Energy Company. (2026, November 10). <i>Quarterly report (Form 10-Q) for the quarter ended September 30, 2026</i>. U.S. Securities and Exchange Commission.", url: "https://www.sec.gov/Archives/edgar/data/1853868/000162828026072482/frvo-20260930.htm" },
  q3release: { text: "Fervo Energy Company. (2026, November 9). <i>Fervo Energy reports third quarter 2026 results</i> (Exhibit 99.1 to Form 8-K). U.S. Securities and Exchange Commission.", url: "https://www.sec.gov/Archives/edgar/data/1853868/000162828026071911/exhibit991earningsrelease1.htm" },
  google8k: { text: "Fervo Energy Company. (2026, September 1). <i>Current report (Form 8-K): Power purchase agreement with Google</i>. U.S. Securities and Exchange Commission.", url: "https://www.sec.gov/Archives/edgar/data/1853868/000162828026059707/frvo-20260826.htm" },
  prospectus: { text: "Fervo Energy Company. (2026, May 12). <i>Prospectus (Form 424B4)</i>. U.S. Securities and Exchange Commission.", url: "https://www.sec.gov/Archives/edgar/data/1853868/000162828026034849/fervoenergy-424b4.htm" },
  cod: { text: "Fervo Energy Company. (2026, October 1). <i>Fervo Energy declares commercial operation at Cape Station ahead of schedule</i> (Exhibit 99.1 to Form 8-K). U.S. Securities and Exchange Commission.", url: "https://www.sec.gov/Archives/edgar/data/1853868/000162828026064103/exhibit991pressrelease10126.htm" },
  atb2024: { text: "National Laboratory of the Rockies. (2024). <i>Annual Technology Baseline: Geothermal</i> (2024 ed.). Retrieved November 13, 2026.", url: "https://atb.nlr.gov/electricity/2024/geothermal" },
  atb2025: { text: "National Laboratory of the Rockies. (2025). <i>Annual Technology Baseline: Geothermal</i> (2025 ed.). Retrieved November 13, 2026.", url: "https://atb.nlr.gov/electricity/2025/geothermal" },
  latimer: { text: "Latimer, T., & Meier, P. (2017). Use of the experience curve to understand economics for at-scale EGS projects. <i>Proceedings, 42nd Workshop on Geothermal Reservoir Engineering</i> (SGP-TR-212). Stanford University.", url: "https://pangea.stanford.edu/ERE/pdf/IGAstandard/SGW/2017/Latimer.pdf" },
  doe: { text: "U.S. Department of Energy. (2024). <i>Pathways to commercial liftoff: Next-generation geothermal power</i>.", url: "https://liftoff.energy.gov/wp-content/uploads/2024/03/LIFTOFF_DOE_NextGen_Geothermal_v14.pdf" },
  norbeck: { text: "Norbeck, J., Latimer, T., Gradl, C., Agarwal, S., Dadi, S., Eddy, E., Fercho, S., Lang, C., McConville, E., Titov, A., Voller, K., & Woitt, M. (2023). A review of drilling, completion, and stimulation of a horizontal geothermal well system in north-central Nevada. <i>Proceedings, 48th Workshop on Geothermal Reservoir Engineering</i> (SGP-TR-224). Stanford University.", url: "https://pangea.stanford.edu/ERE/db/GeoConf/papers/SGW/2023/Norbeck.pdf" },
  elsadi: { text: "El-Sadi, K., Gierke, B., Howard, E., & Gradl, C. (2024). Review of drilling performance in a horizontal EGS development. <i>Proceedings, 49th Workshop on Geothermal Reservoir Engineering</i> (SGP-TR-227). Stanford University.", url: "https://pangea.stanford.edu/ERE/db/GeoConf/papers/SGW/2024/Elsadi.pdf" },
  rubin: { text: "Rubin, E. S., Azevedo, I. M. L., Jaramillo, P., & Yeh, S. (2015). A review of learning rates for electricity supply technologies. <i>Energy Policy, 86</i>, 198–218.", url: "https://doi.org/10.1016/j.enpol.2015.06.011" },
  mueller: { text: "Mueller, F., Steffen, B., & Schmidt, T. S. (2026). Experience rates of current and future geothermal power technologies. <i>iScience, 29</i>(8), 117113.", url: "https://doi.org/10.1016/j.isci.2026.117113" },
  cfr: { text: "43 C.F.R. § 3211.17 (royalty rates on geothermal resources used to generate electricity). Legal Information Institute, Cornell Law School.", url: "https://www.law.cornell.edu/cfr/text/43/3211.17" },
  utah: { text: "Utah State Legislature. (2026). <i>S.B. 60, Income Tax Rate Amendments</i> (2026 General Session, enrolled).", url: "https://le.utah.gov/Session/2026/bills/enrolled/SB0060.pdf" },
  obbba: { text: "One Big Beautiful Bill Act, Pub. L. No. 119-21, § 70509 (2025). Summarized in White & Case LLP. (2025). <i>New law changes IRA tax credits</i>.", url: "https://www.whitecase.com/insight-alert/amendments-to-ira-tax-credits-congressional-budget-bill-july-6" },
  thinkgeo: { text: "ThinkGeoEnergy. (2024, February 12). <i>Fervo reports improved drilling times at Cape Station geothermal project, Utah</i>.", url: "https://www.thinkgeoenergy.com/fervo-reports-improved-drilling-times-at-cape-station-geothermal-project-utah/" },
};
const citeOrder = [];
function citeNum(key) {
  if (!SOURCES[key]) throw new Error("unknown source key: " + key);
  let i = citeOrder.indexOf(key);
  if (i < 0) { citeOrder.push(key); i = citeOrder.length - 1; }
  return i + 1;
}
// "[@a]" -> "[1]";  "[@a; @b]" -> "[1, 2]";  "[@a, p. 124]" -> "[1, p. 124]"
function resolveCites(s) {
  return s.replace(/\[@([^\]]+)\]/g, (_, inner) => {
    const parts = inner.split(";").map((p) => p.trim().replace(/^@/, ""));
    if (parts.length === 1) {
      const m = parts[0].match(/^([A-Za-z0-9_]+)(?:,\s*(.+))?$/);
      return "[" + citeNum(m[1]) + (m[2] ? ", " + m[2] : "") + "]";
    }
    return "[" + parts.map(citeNum).join(", ") + "]";
  });
}

// ---------------------------------------------------------------- inline markup -> runs
// Supports <i>, <b>, <sub>, <sup> (nestable) and [@key] citations.
function rich(str, base = {}) {
  const s = resolveCites(str).replace(/'/g, "’");
  const runs = [];
  const st = { i: 0, b: 0, sub: 0, sup: 0 };
  const re = /<(\/?)(i|b|sub|sup)>/g;
  let last = 0, m;
  const push = (text) => {
    if (!text) return;
    runs.push(new TextRun({
      text, font: FONT, size: base.size || BODY,
      bold: base.bold || st.b > 0, italics: base.italics || st.i > 0,
      subScript: st.sub > 0, superScript: st.sup > 0, color: base.color,
    }));
  };
  while ((m = re.exec(s))) {
    push(s.slice(last, m.index));
    st[m[2]] += m[1] ? -1 : 1;
    last = re.lastIndex;
  }
  push(s.slice(last));
  return runs;
}

// ---------------------------------------------------------------- block helpers
const P = (text, o = {}) => new Paragraph({
  children: rich(text, o),
  alignment: o.align || AlignmentType.JUSTIFIED,
  spacing: { after: o.after ?? 160, before: o.before ?? 0, line: o.line ?? 276 },
  keepNext: o.keepNext, indent: o.indent,
});
const H1 = (text, o = {}) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text })], pageBreakBefore: o.pageBreak });
const H2 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text })] });

function pngSize(file) {
  const b = fs.readFileSync(file);
  return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
}

// A picture is embedded as SVG when a vector copy sits next to the PNG, so it stays sharp at any
// zoom and in a PDF exported from Word. The PNG is kept as the fallback for other viewers.
function picture(png, width, height) {
  const svg = png.replace(/\.png$/i, ".svg");
  const transformation = { width, height };
  if (fs.existsSync(svg)) {
    return new ImageRun({ type: "svg", data: fs.readFileSync(svg), transformation, fallback: { type: "png", data: fs.readFileSync(png) } });
  }
  return new ImageRun({ type: "png", data: fs.readFileSync(png), transformation });
}

function figure(file, widthIn, caption) {
  const f = path.isAbsolute(file) ? file : path.join(FIG, file);
  const { w, h } = pngSize(f);
  const px = Math.round(widthIn * 96);
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 200, after: 80 },
      children: [picture(f, px, Math.round(px * h / w))],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER, spacing: { after: 240, line: 252 },
      children: rich(caption, { size: CAP }),
    }),
  ];
}

const NO = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const RULE = { style: BorderStyle.SINGLE, size: 6, color: "000000" };
const THICK = { style: BorderStyle.SINGLE, size: 10, color: "000000" };
const NO_BORDERS = { top: NO, bottom: NO, left: NO, right: NO, insideHorizontal: NO, insideVertical: NO };

// A LaTeX-typeset equation centred on the line with its number at the right margin.
function equation(n) {
  const f = path.join(EQ, `eq${n}.png`);
  const { w, h } = pngSize(f);           // rendered at 600 dpi
  const widths = [720, TEXT_W - 1440, 720];
  const cell = (children, i, align) => new TableCell({
    width: { size: widths[i], type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
    borders: { top: NO, bottom: NO, left: NO, right: NO },
    margins: { top: 0, bottom: 0, left: 0, right: 0 },
    children: [new Paragraph({ alignment: align, spacing: { before: 100, after: 100 }, children })],
  });
  return new Table({
    width: { size: TEXT_W, type: WidthType.DXA }, columnWidths: widths, layout: TableLayoutType.FIXED,
    borders: NO_BORDERS,
    rows: [new TableRow({
      cantSplit: true,
      children: [
        cell([], 0, AlignmentType.LEFT),
        cell([picture(f, Math.round(w / 1200 * 96), Math.round(h / 1200 * 96))], 1, AlignmentType.CENTER),
        cell([new TextRun({ text: `(${n})`, font: FONT, size: BODY })], 2, AlignmentType.RIGHT),
      ],
    })],
  });
}
const afterEq = () => new Paragraph({ spacing: { after: 0, line: 120 }, children: [] });

// Three-rule table (top, under header, bottom), no vertical lines.
function table(caption, widths, header, rows, o = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const size = o.size || SMALL;
  const mk = (text, i, isHead, isLast, rowAlign) => new TableCell({ // keepNext on every row but the last keeps a short table on one page
    width: { size: widths[i], type: WidthType.DXA },
    verticalAlign: isHead ? VerticalAlign.BOTTOM : VerticalAlign.TOP,
    borders: { left: NO, right: NO, top: isHead ? THICK : NO, bottom: isHead ? RULE : (isLast ? THICK : NO) },
    margins: { top: 40, bottom: 40, left: 70, right: 70 },
    children: [new Paragraph({
      alignment: (rowAlign && rowAlign[i]) || AlignmentType.LEFT,
      spacing: { after: 0, line: 240 }, keepNext: !!o.keep && !isLast,
      children: rich(text, { size, bold: isHead }),
    })],
  });
  const out = [];
  if (caption) out.push(new Paragraph({
    alignment: AlignmentType.LEFT, keepNext: true, spacing: { before: 200, after: 100, line: 252 },
    children: rich(caption, { size: CAP }),
  }));
  out.push(new Table({
    width: { size: total, type: WidthType.DXA }, columnWidths: widths, layout: TableLayoutType.FIXED,
    alignment: AlignmentType.CENTER, borders: NO_BORDERS,
    rows: [
      new TableRow({ tableHeader: true, cantSplit: true, children: header.map((t, i) => mk(t, i, true, false, o.align)) }),
      ...rows.map((r, k) => new TableRow({ cantSplit: true, children: r.map((t, i) => mk(t, i, false, k === rows.length - 1, o.align)) })),
    ],
  }));
  if (o.note) out.push(new Paragraph({ alignment: AlignmentType.LEFT, spacing: { before: 80, after: 240, line: 240 }, children: rich(o.note, { size: SMALL }) }));
  else out.push(new Paragraph({ spacing: { after: 120, line: 200 }, children: [] }));
  return out;
}

const code = (line) => new Paragraph({
  spacing: { after: 0, line: 260 }, indent: { left: 360 },
  children: [new TextRun({ text: line, font: "Consolas", size: 19 })],
});

// Frequently used symbols
const Kstar = "<i>K</i>*";
const Nstar = "<i>N</i>*";
const Nref = "<i>N</i><sub>ref</sub>";
const Cref = "<i>C</i><sub>ref</sub>";
const LRp = "LR<sub><i>p</i></sub>";
const C = AlignmentType.CENTER, L = AlignmentType.LEFT;

// ================================================================ TITLE PAGE
const tp = (text, size, o = {}) => new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { before: o.before || 0, after: o.after ?? 120, line: o.line || 276 },
  border: o.border, children: rich(text, { size, bold: o.bold, italics: o.italics }),
});
const titlePage = [
  tp("ENMGT 5200", 28, { before: 2900, after: 60 }),
  tp("Final Project Report", 28, { after: 480 }),
  tp("", 8, { after: 360, border: { top: { style: BorderStyle.SINGLE, size: 12, color: "000000", space: 1 } } }),
  tp("Drilling-Cost Learning and Project Returns in Enhanced Geothermal Systems", 48, { bold: true, after: 360, line: 300 }),
  tp("", 8, { after: 1400, border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: "000000", space: 1 } } }),
  tp("David Tamen", 28, { after: 60 }),
  tp("Tomás Schmieder", 28, { after: 1100 }),
  tp("Instructor: Jacob Mays", 26, { after: 300 }),
  tp("Cornell University", 26, { after: 60 }),
  tp("December 2026", 26, { after: 0 }),
];

// ================================================================ BODY
const body = [];
const add = (...items) => items.forEach((x) => (Array.isArray(x) ? body.push(...x) : body.push(x)));

// ---------------------------------------------------------------- Abstract
add(
  H1("Abstract"),
  P("This report asks how much the return on an enhanced geothermal system (EGS) project depends on continued declines in drilling cost, and what cost trajectory is needed to reach a target investor return. We model a standard 50 MW Fervo Energy GeoBlock with a 30-year discounted cash flow model, test it with one-at-a-time and two-way sensitivities, a 5,000-draw Monte Carlo simulation and eleven policy, hurdle-rate and technology scenarios, and link it to an experience curve fitted to Fervo's first eight horizontal wells. At the Phase I installed cost of $7,000/kW the project earns an unlevered after-tax return of 7.3%, and it breaks even at an 8% hurdle rate at $6,561/kW. Drilling cost per foot has fallen by 34.8% with each doubling of cumulative wells, so a new GeoBlock reaches break-even after about 41 wells, with an 82% probability of doing so by mid-2028. The result is more sensitive to the power purchase price, the 45Y production tax credit and the hurdle rate than to further drilling learning. Without the credit, or at a 12% hurdle rate, break-even falls to about $4,700–4,800/kW, barely above the $4,550/kW floor that drilling learning alone can reach. Fervo's long-term target of $3,000/kW therefore requires cheaper surface plants or more output per well, not only cheaper drilling."),
);

// ---------------------------------------------------------------- 1
add(
  H1("1. Introduction and Motivation"),
  P("Enhanced geothermal systems (EGS) produce electricity by drilling horizontal wells into hot, dry rock and fracturing it so that water can circulate between an injection well and a production well. Because output does not depend on the weather, EGS can supply firm, carbon-free power around the clock, which makes it attractive to buyers such as data centers that need power in every hour. The most advanced commercial developer is Fervo Energy. The company completed its initial public offering in May 2026 [@q3_10q] and, as of September 30, 2026, held 1,054 MW of binding power purchase agreements (PPAs), including a 396 MW, 15-year contract with Google [@q3release; @google8k]."),
  P("The economics of EGS rest on a cost trajectory that has only just begun. Fervo reports that its drilling time fell by about 75% and its drilling cost per foot by about 70% between 2022 and 2025 [@prospectus]. Even so, its first commercial plant, Cape Station Phase I in Utah, is expected to cost about $7,000/kW. The company targets $5,500/kW for its next 400 MW at Cape Station and $3,000/kW in the long run [@q3release]. Investors in Fervo, and policymakers who support geothermal power through tax credits, are therefore relying on cost reductions that have not yet been achieved."),
  P("This report addresses the following question: how much does the return on a Fervo-style EGS project depend on continued drilling-cost declines, and what cost trajectory is needed to reach a target investor return?"),
  P("We answer it in three steps. First, we build a project-finance model of a standard 50 MW GeoBlock and solve for the installed cost, in dollars per kilowatt, at which it earns an 8% after-tax return. Second, we test how that break-even cost moves with uncertain inputs, using one-at-a-time sensitivities, a two-way grid, a Monte Carlo simulation and a set of policy and technology scenarios. Third, we fit an experience curve to Fervo's per-well drilling data and estimate how many wells, and roughly how many years, it takes for a new GeoBlock to reach break-even."),
  P("Section 2 reviews the background and literature. Sections 3 and 4 describe the methods and assumptions, Sections 5 and 6 present the results and the sensitivity analysis, and Sections 7 and 8 discuss the findings and conclude."),
);

// ---------------------------------------------------------------- 2
add(
  H1("2. Background and Literature"),
  P("Our main data source is Fervo's own disclosure: its IPO prospectus and its 2026 quarterly filings. Cape Station Phase I consists of three GeoBlocks of about 33 MW each, the first of which entered commercial operation on September 30, 2026 [@cod], and Fervo expects the phase to cost about $7,000/kW in total [@q3release]. The company's standard design is a 50 MW Organic Rankine Cycle (ORC) plant, which it calls a GeoBlock, supplied by eight to ten horizontal wells [@prospectus]. The prospectus also gives illustrative unit economics: a firm-power price of about $115/MWh, a capacity factor of 83%, operating costs of $160/kW-yr, and EBITDA of $650,000 to $700,000 per MW-year before tax credits [@prospectus, p. 124]. The next eight GeoBlocks, known as Cape Google 400, use a new well design, which Fervo calls its 3.0 design, with longer laterals, larger casing and deeper targets. Fervo targets an installed cost of $5,500/kW for these blocks and first power in mid-2028 [@q3release]."),
  P("Published cost projections assume that EGS costs will fall. The Annual Technology Baseline (ATB) of the National Laboratory of the Rockies, formerly the National Renewable Energy Laboratory (NREL), lowered its capital cost range for deep EGS from about $9,000–34,000/kW in the 2024 edition [@atb2024] to about $7,400–26,200/kW in the 2025 edition [@atb2025]. Its Moderate scenario projects future EGS costs with an 18% learning rate, taken from the low end of the range in Latimer and Meier's experience-curve study [@latimer]. The Department of Energy's <i>Pathways to Commercial Liftoff</i> report sets out a path to $60–70/MWh for next-generation geothermal power by 2030 and puts subsurface development at about 35% of total EGS cost [@doe]. We use that share to link drilling learning to installed cost."),
  P("Field evidence of learning comes from Fervo's own wells. Norbeck et al. [@norbeck] showed at Project Red in Nevada that horizontal geothermal wells can be drilled, completed and stimulated with methods adapted from oil and gas. El-Sadi et al. [@elsadi] report the drilling record for Fervo's first eight horizontal wells and a realized drilling-time learning rate of about 35%, against a pre-drill planning assumption of 18%. These eight wells are the data for our learning curve."),
  P("The wider geothermal record is less encouraging. In their review of learning rates for electricity supply technologies, Rubin et al. [@rubin] found no published empirical learning rates for geothermal power. Mueller, Steffen and Schmidt [@mueller] assembled a dataset of all 514 geothermal plants built over seventy years and estimate a negative global experience rate of about −20% for conventional hydrothermal systems, meaning that costs rose as capacity was added. Their country-level estimates range from +18% in the United States to −53% in New Zealand, which shows how strongly geothermal costs depend on local conditions."),
  P("These studies project technology-wide averages. None links Fervo's observed well-level learning to the return on a specific project, or asks how much drilling an investor needs to see before a new plant earns its cost of capital. EGS may learn faster than hydrothermal power because its wells are standardized and repeated, as in shale drilling, rather than tailored to an individual reservoir. Our model makes that assumption explicit and tests what happens if it does not hold."),
);

// ---------------------------------------------------------------- 3
add(
  H1("3. Methods"),
  P("The analysis has three linked parts. A discounted cash flow (DCF) model sets the installed cost that a new GeoBlock must beat, the risk analysis shows how uncertain that cost is, and the learning curve estimates when Fervo reaches it. Every calculation is implemented twice, once as live formulas in an Excel workbook and once in Python, and the two implementations agree on the IRR, the NPV, the break-even cost and all 5,000 Monte Carlo draws (Appendix A)."),

  H2("3.1 Project Cash Flows and Break-Even Cost"),
  P("We model one 50 MW GeoBlock with unlevered, after-tax, nominal cash flows. Construction spending falls in years −1 and 0, and the plant operates from year 1 to year 30. In operating year <i>t</i>, net generation <i>G<sub>t</sub></i> and the realized price <i>p<sub>t</sub></i> are", { keepNext: true, after: 60 }),
  equation(1), equation(2), afterEq(),
  P("where MW is net capacity, CF is the capacity factor, <i>d</i> is the annual decline in output from thermal drawdown, <i>P</i><sub>0</sub> is the first-year PPA price, <i>e</i> is the PPA escalator, <i>T</i><sub>PPA</sub> is the contract term, <i>M</i> is the post-PPA price in year-1 dollars and <i>i</i> is inflation. Operating cash flow before tax deducts royalties at rate <i>ρ<sub>t</sub></i> and fixed operating and maintenance (O&M) cost:", { keepNext: true, after: 60 }),
  equation(3), afterEq(),
  P("where OM is fixed O&M in $/kW-yr and kW is plant capacity in kilowatts. After-tax free cash flow adds the production tax credit and the depreciation tax shield and subtracts capital spending:", { keepNext: true, after: 60 }),
  equation(4), afterEq(),
  P("Here <i>τ</i> is the combined income tax rate, <i>m<sub>t</sub></i> is the five-year MACRS depreciation rate in year <i>t</i>, <i>K</i> is the installed cost in $/kW, and PTC<sub><i>t</i></sub> is the credit rate, indexed to inflation, multiplied by generation in the first ten operating years. Because every term is linear in <i>K</i>, the net present value at hurdle rate <i>r</i> is zero when", { keepNext: true, after: 60 }),
  equation(5), afterEq(),
  P(`<i>A</i> is the present value of operating cash flow and tax credits, and <i>F</i> is the present cost of one dollar of capital spending net of its depreciation tax shield, with share <i>θ</i> spent in year −1. ${Kstar} is the break-even installed cost: the most a new GeoBlock can cost and still earn the hurdle rate. When the 48E investment tax credit (ITC) is elected instead of the production tax credit (PTC), <i>F</i> is also reduced by the credit and the depreciable basis falls by half the credit.`),

  H2("3.2 Sensitivity and Uncertainty"),
  P(`We examine uncertainty in three ways. In the one-at-a-time (tornado) analysis, each of 11 inputs is moved from its low to its high value (Table 1) with all others held at base, and we record ${Kstar} and the IRR at $7,000/kW. In the two-way analysis, ${Kstar} is computed over PPA prices of $70–140/MWh and hurdle rates of 5–13%, the two terms that investors and offtakers negotiate directly.`),
  P("In the Monte Carlo simulation, 5,000 draws sample all uncertain inputs together from triangular distributions defined by the low, base and high values in Table 1. Two inputs are treated differently. The PPA term is drawn from a discrete uniform distribution between 10 and 20 years, and the PTC is received with 90% probability and is zero otherwise, to represent policy and construction-start risk. The hurdle rate is held at 8% because it is the investor's requirement rather than an uncertain outcome. The random numbers are stored in the workbook (seed 5200), so every run is reproducible."),

  H2("3.3 Learning Curve"),
  P("We fit a one-factor experience curve to drilling cost per foot, <i>c</i>, for Fervo's first eight horizontal wells, where <i>n</i> is the cumulative well number:", { keepNext: true, after: 60 }),
  equation(6), afterEq(),
  P(`The exponent <i>b</i> is estimated by least squares from a regression of ln <i>c</i> on ln <i>n</i>, and the learning rate LR is the fractional cost reduction for each doubling of cumulative wells. Only the subsurface share <i>s</i> of installed cost learns at this rate; we set <i>s</i> to 35% following the DOE Liftoff report [@doe]. The surface plant learns at a separate rate ${LRp}, which is zero in the base case because ORC power plants are a mature technology. The installed cost of a new GeoBlock after <i>N</i> cumulative wells is`, { keepNext: true, after: 60 }),
  equation(7), afterEq(),
  P(`where ${Cref} = $7,000/kW is the Phase I cost, reached after about ${Nref} = 30 wells, and <i>g</i> is the gain in output per well from the 3.0 well design, which reduces subsurface cost per kilowatt by a factor of 1/(1 + <i>g</i>). The base case uses <i>g</i> = 0. The number of wells needed to break even, ${Nstar}, solves <i>C</i>(${Nstar}) = ${Kstar}. When only the subsurface share learns (${LRp} = 0 and <i>g</i> = 0), the solution has a closed form:`, { keepNext: true, after: 60 }),
  equation(8), afterEq(),
  P(`In the Monte Carlo simulation, LR, <i>s</i>, ${LRp} and ${Nref} are also drawn at random, so each draw has its own ${Nstar}.`),

  H2("3.4 Scenarios and Calendar Timing"),
  P("We re-run the base case and all 5,000 draws under 11 alternative scenarios covering tax policy, the investor hurdle rate and technology (Section 6.4). To convert wells into dates, we build a path of cumulative wells from Fervo's disclosed plans. We assume that about 30 wells had been drilled by mid-2026, when the Phase I wellfield was complete; the prospectus reports more than 25 wells drilled as of its date [@prospectus]. Cape Google 400 adds eight blocks of nine wells, for about 102 wells by mid-2028. Drilling for these blocks was about 18% complete in the third quarter of 2026, and full capacity is targeted for the end of 2028 [@q3release]. The remaining contracted capacity, about 11 more blocks, brings the total to about 201 wells around 2031, consistent with Fervo's statement that some Phase II deliveries are being renegotiated to the early 2030s [@q3_10q]. After 2031 the path continues at the same pace of about 33 wells per year. As a slower alternative, we also apply Fervo's pre-IPO pace of about 10 wells per year."),
);

// ---------------------------------------------------------------- 4
add(
  H1("4. Assumptions and Parameter Justification"),
  P("Where Fervo discloses a value, we use it. Where it does not, we take a range from public benchmarks and treat the input as uncertain in the risk analysis. Table 1 lists each input with its base value, its range and its source. The low and high values are the tornado bounds and the end points of the triangular distributions used in the Monte Carlo simulation."),
  table("<b>Table 1.</b> Model inputs, ranges and sources.", [1950, 2350, 5060],
    ["Input", "Base value (low–high)", "Source and justification"],
    [
      ["Installed cost", "$7,000/kW; targets of $5,500/kW and $3,000/kW", "Expected total cost of Phase I and Fervo's stated targets [@q3release]; [@prospectus, p. 20]"],
      ["Capex timing", "50% in year −1 (30–70%)", "Two-year construction period (our assumption)"],
      ["Plant size", "50 MW, 9 wells per GeoBlock", "Standard GeoBlock of 50 MW with 8–10 wells [@prospectus, p. 11]"],
      ["Capacity factor", "83% (75–93%)", "Fervo's illustration [@prospectus, p. 124]; the high case represents baseload operation above 90%"],
      ["Output decline", "1% per year (0–3%)", "Not disclosed. Net of make-up drilling; 3% represents significant thermal drawdown"],
      ["Plant life", "30 years", "Useful life of at least 30 years [@prospectus, p. 124]"],
      ["PPA price, year 1", "$100/MWh ($80–130)", "Contract prices are confidential. Contracted revenue of $11.9 billion [@q3release] divided by 1,054 MW × 8,760 h × 83% × 15 years implies about $104/MWh; third-party range for clean firm power of $100–130/MWh [@prospectus, p. 123]"],
      ["PPA escalator", "0% (0–2%)", "The Google PPA has fixed terms [@q3release]"],
      ["PPA term", "15 years (10–20)", "The Google PPA has a 15-year delivery term [@google8k]"],
      ["Post-PPA price", "$70/MWh ($40–100), rising with inflation", "Low end of the $70–100/MWh range for recent clean firm PPAs [@doe]"],
      ["Fixed O&M", "$160/kW-yr ($120–250)", "Fervo's illustration [@prospectus, p. 124]; the high case allows for first-of-a-kind operations"],
      ["Inflation", "2.5% (2.0–3.5%)", "Federal Reserve 2% target plus a margin (our assumption)"],
      ["Royalty", "1.75% of revenue for 10 years, then 3.5%", "Federal geothermal lease rate [@cfr]; about 66% of Fervo's acreage is federal [@prospectus]"],
      ["Income tax", "21% federal and 4.45% Utah; 24.5% combined", "Utah rate reduced from 4.5% to 4.45% [@utah]"],
      ["Depreciation", "5-year MACRS, half-year convention", "Facilities qualifying for the 45Y or 48E credit remain 5-year property [@obbba]"],
      ["Tax credit", "45Y PTC of $30/MWh for 10 years, indexed to inflation ($0–33)", "Fervo's illustration. Full credit if construction begins by the end of 2033, 75% in 2034, 50% in 2035 and none afterwards [@prospectus, p. 124]"],
      ["Alternative credit", "48E ITC of 30% (scenario only)", "Depreciable basis is reduced by half the credit"],
      ["Hurdle rate", "8% unlevered, after tax (6–12%)", "About 6–7% for contracted renewables and 10–12% with a first-of-a-kind premium (our assumption)"],
      ["Learning rate, subsurface", "34.8% per doubling (Monte Carlo: 18–40%)", "Fitted to eight wells (Section 5.2); 18% is the ATB Moderate rate [@atb2025] and Fervo's pre-drill assumption [@elsadi]"],
      ["Subsurface share of cost", "35% (30–60%)", "DOE Liftoff report [@doe]"],
      ["Learning rate, surface plant", "0% (0–10%)", "ORC plants are a mature technology; 10% is tested as a scenario"],
      ["Wells behind $7,000/kW", "30 (20–40)", "Eight wells in the El-Sadi record plus the rest of the Phase I wellfield (our assumption)"],
      ["Gain in MW per well, 3.0 design", "0% (+30% as a scenario)", "Fervo states that the design raises output per well but does not disclose the amount [@q3release]"],
    ]),
  P("The model makes six simplifying assumptions. Returns are unlevered and measured at the project level, so they describe the asset rather than Fervo's equity; debt and tax-equity structures, such as the preferred-equity financing of Phase I, are excluded. Tax credits and tax losses are assumed to be usable when earned, through tax equity or credit transfer as Fervo intends [@prospectus]. Make-up drilling is folded into the output-decline rate and O&M rather than modeled as separate capital spending. There is no decommissioning cost or terminal value after year 30. Wells, not megawatts, are the unit of experience, which understates learning if output per well rises; we test this as a scenario. Finally, inputs are drawn independently in the Monte Carlo simulation, so a correlation between, for example, capacity factor and output decline would widen the spread of outcomes."),
);

// ---------------------------------------------------------------- 5
add(
  H1("5. Results"),
  H2("5.1 Base Case"),
  P("A new GeoBlock built at the Phase I cost of $7,000/kW earns an unlevered after-tax IRR of 7.3%, just below the 8% hurdle rate. Its NPV at 8% is −$18.5 million on a $350 million investment. The break-even installed cost is $6,561/kW, only 6% below the Phase I cost. At Fervo's $5,500/kW target for Cape Google 400 the IRR rises to 10.2%, and at the long-term target of $3,000/kW it reaches about 20%. As a check on the operating assumptions, the model reproduces Fervo's disclosed EBITDA of $650,000 to $700,000 per MW-year when it is run with Fervo's own illustrative inputs [@prospectus, p. 124]."),

  H2("5.2 Learning Curve"),
  P("Drilling cost per foot fell by 34.8% with each doubling of cumulative wells (<i>R</i>² = 0.84; Figure 1a). Fitting the six Cape Station wells alone gives 33.0% (<i>R</i>² = 0.72), so the estimate does not depend on the two Project Red pilot wells. Drilling days per well fell by 36.0% per doubling (<i>R</i>² = 0.92; Figure 1b), in line with the roughly 35% reported by El-Sadi et al. [@elsadi]. As a cross-check, the drilling cost that Fervo reported separately for the first four Cape Station wells, which fell from $9.4 million to $4.8 million per well [@thinkgeo], is of the same magnitude as our digitized series. With only eight wells from two sites, the fit is indicative rather than precise, which is why the Monte Carlo simulation draws the learning rate from a range of 18% to 40%."),
  figure("report_fig1_learning.png", 6.5, "<b>Figure 1.</b> (a) Drilling cost per foot and (b) drilling days per well against cumulative horizontal wells, with fitted power-law curves. Data digitized from El-Sadi et al. [@elsadi]."),

  H2("5.3 Required Cost Trajectory"),
  P("Under base-case inputs, the learning curve brings a new GeoBlock to break-even after about 41 cumulative wells, or roughly 230 MW of capacity, which is only 11 wells beyond Phase I (Figure 2a). On Fervo's build plan these wells are drilled in late 2026, early in the Cape Google 400 program. Even at the slower pre-IPO pace of about 10 wells per year, break-even is reached in 2027."),
  P("The model puts the cost of a GeoBlock built after Cape Google 400, at about 102 cumulative wells, at $5,700/kW, with an IRR of 9.7%. This is close to Fervo's $5,500/kW target; reaching $5,500/kW exactly takes about 139 wells, around 2029. Once uncertainty in the learning parameters is included, the probability that a new GeoBlock costs no more than its break-even is 82% by mid-2028 and 91% by 2031 (Figure 2b). In 0.5% of draws, drilling learning alone never reaches break-even."),
  P("The cost curve flattens as wells accumulate. With no learning in the surface plant, installed cost cannot fall below the non-drilling share of $4,550/kW (65% of $7,000/kW), however many wells are drilled. Drilling learning alone therefore cannot deliver Fervo's long-term target of $3,000/kW, which requires cheaper surface plants, more output per well, or both."),
  figure("cost_trajectory.png", 6.5, "<b>Figure 2.</b> (a) Installed cost of a new GeoBlock against cumulative wells under four learning assumptions, compared with the break-even cost at hurdle rates of 6% to 12%. (b) Probability that a new GeoBlock has reached break-even, by year, under selected scenarios."),
);

// ---------------------------------------------------------------- 6
add(
  H1("6. Sensitivity and Scenario Analysis"),
  H2("6.1 One Input at a Time"),
  P("The hurdle rate, the PPA price and the tax credit each move the break-even cost by more than $2,000/kW (Figure 3a). Break-even ranges from $7,890/kW at a 6% hurdle rate to $4,804/kW at 12%, and from $5,526/kW at a PPA price of $80/MWh to $8,113/kW at $130/MWh. Removing the PTC lowers it from $6,561/kW to $4,718/kW. Resource performance comes next: an output decline of 3% per year lowers break-even to $5,342/kW, and a capacity factor of 75% lowers it to $5,729/kW. Fixed O&M and the post-PPA price each move it by about $1,400–1,700/kW, while the PPA escalator, inflation, capex timing and the PPA term each move it by less than $650/kW."),
  figure("report_fig2_risk.png", 6.5, "<b>Figure 3.</b> (a) Break-even installed cost when each of the seven most influential inputs moves from its low to its high value. (b) Monte Carlo distribution of project IRR at Fervo's three cost milestones."),
  P("For the IRR, installed cost itself dominates (Figure 4). At $7,000/kW, moving any other single input across its range keeps the IRR between 4.4% and 9.8%, and the best single change, a PPA price of $130/MWh, adds 2.6 percentage points. Lowering the installed cost to the $3,000/kW long-term target raises the IRR to 20.0%, a gain of 12.7 points and about five times as large."),
  figure(path.join(RFIG, "fig_irr_tornado.png"), 4.8, "<b>Figure 4.</b> Project IRR at $7,000/kW when each of the seven most influential inputs moves from its low to its high value. Installed cost is varied down to the $3,000/kW long-term target."),

  H2("6.2 Two Inputs at Once: PPA Price and Hurdle Rate"),
  P("The PPA price and the hurdle rate are the two terms that an investor and an offtaker negotiate directly, so we vary them together (Figure 5). At an 8% hurdle rate, a GeoBlock built at $7,000/kW needs a PPA price of about $108/MWh, while one built at $5,500/kW needs only about $80/MWh. At a 10% hurdle rate the required prices rise to about $132/MWh and $99/MWh. The price of roughly $104/MWh implied by Fervo's contracted revenue is just below what the Phase I cost requires at an 8% hurdle rate, which is why Phase I economics are marginal. It is comfortably above what a $5,500/kW plant requires at hurdle rates up to about 10%."),
  figure("twoway_breakeven.png", 5.0, "<b>Figure 5.</b> Break-even installed cost across PPA prices and hurdle rates. The lines mark where break-even equals the Phase I cost ($7,000/kW) and the Cape Google 400 target ($5,500/kW)."),

  H2("6.3 All Inputs at Once: Monte Carlo Simulation"),
  P("Across 5,000 draws the median break-even cost is $6,437/kW, with a 90% interval of $4,506–8,069/kW (Figure 6a). The probability of meeting the 8% hurdle rate is 28% at $7,000/kW, 81% at $5,500/kW and almost 100% at $3,000/kW (Figure 6b), and the median IRRs at those costs are 7.0%, 10.0% and 19.9% (Figure 3b). The probability curve is steepest between $6,000 and $7,000/kW, where it falls from 66% to 28%, so each $500/kW of cost reduction in that range adds about 19 percentage points."),
  figure(path.join(RFIG, "fig_mc_breakeven.png"), 6.5, "<b>Figure 6.</b> (a) Monte Carlo distribution of the break-even installed cost. (b) Probability that a new GeoBlock meets the 8% hurdle rate as a function of its installed cost. Dashed lines mark Fervo's three cost milestones."),
  P("Ranked by their correlation with the break-even cost across the draws, the most influential inputs are the PTC (+0.52), the PPA price (+0.47), output decline (−0.38), the capacity factor (+0.36), fixed O&M (−0.32) and the post-PPA price (+0.26). Whether the credit is received is therefore the largest single source of uncertainty, followed by the PPA price and the two resource inputs, none of which Fervo has disclosed at the project level. In 2% of draws, cash flow turns negative late in the plant's life because high decline and high O&M coincide."),

  H2("6.4 Scenarios"),
  P("Table 2 re-runs the base case and all 5,000 draws under each scenario. Wells to break-even is the cumulative well count at which a new GeoBlock first costs no more than its break-even cost."),
  table("<b>Table 2.</b> Scenario results.", [2700, 1050, 1650, 1560, 1200, 1200],
    ["Scenario", "Break-even ($/kW)", "Wells to break-even (timing)", "Cost after Cape Google 400, $/kW (IRR)", "P(break-even by mid-2028)", "P(hurdle met at $5,500/kW)"],
    [
      ["Base case", "6,561", "41 (late 2026)", "5,701 (9.7%)", "82%", "81%"],
      ["PTC at 50% (construction start in 2035)", "5,639", "112 (late 2028)", "5,701 (7.9%)", "57%", "52%"],
      ["No PTC (construction start in 2036 or later)", "4,718", "about 2,300 (not before 2090)", "5,701 (6.2%)", "25%", "19%"],
      ["30% ITC instead of PTC", "6,690", "37 (late 2026)", "5,701 (9.6%)", "85%", "82%"],
      ["10% hurdle rate", "5,567", "125 (early 2029)", "5,701 (9.7%)", "55%", "49%"],
      ["12% hurdle rate", "4,804", "about 1,180 (after 2060)", "5,701 (9.7%)", "21%", "13%"],
      ["Slow learning (18%)", "6,561", "60 (2027)", "6,276 (8.5%)", "69%", "81%"],
      ["Negative learning (−18%)", "6,561", "Never", "7,832 (6.1%)", "28%", "81%"],
      ["Surface-plant learning of 10%", "6,561", "37 (late 2026)", "4,929 (11.6%)", "90%", "81%"],
      ["3.0 design: +30% MW per well", "6,561", "Already met", "5,436 (10.3%)", "89%", "81%"],
      ["Combined downside: no PTC, 10% hurdle rate, 18% learning", "3,921", "Never", "6,276 (5.3%)", "1%", "2%"],
      ["Combined upside: +30% MW per well, 10% surface learning", "6,561", "Already met", "4,663 (12.4%)", "94%", "81%"],
    ],
    { keep: true, align: [L, C, C, C, C, C], note: "Note: The fourth column gives the model's installed cost for a GeoBlock built after Cape Google 400 (about 102 cumulative wells) and the project IRR at that cost." }),
  P("Three patterns stand out. First, policy and the hurdle rate matter more than learning. Halving the PTC, or requiring a 10% return, delays break-even from late 2026 to 2028–29. Removing the PTC, or requiring 12%, lowers the break-even cost to about $4,700–4,800/kW, just above the $4,550/kW floor that drilling learning can reach. Break-even then takes more than a thousand wells, so in practice drilling learning alone does not deliver it."),
  P("Second, the learning assumption changes the timing of break-even more than its feasibility. Learning at 18% rather than 34.8% delays break-even by about 20 wells. Only negative learning, in which drilling cost rises with experience at a rate similar to the global hydrothermal estimate of Mueller et al. [@mueller], prevents it altogether. The 28% probability in that row comes from draws in which the Phase I cost already clears the hurdle."),
  P("Third, the 3.0 well design and surface-plant learning bring Fervo's targets forward. With 30% more output per well, the first blocks built with the new design already break even, and $5,500/kW is reached after about 91 wells instead of 139. Only the scenarios with surface-plant learning ever reach $3,000/kW, after about 815 to 920 wells."),
  P("The choice between the two tax credits depends on cost. At today's costs the 30% ITC is worth slightly more than the PTC (a break-even of $6,690/kW against $6,561/kW) because it scales with capital cost. Below about $6,250/kW the PTC is worth more, so the PTC becomes the better election as costs fall."),
);

// ---------------------------------------------------------------- 7
add(
  H1("7. Discussion"),
  H2("7.1 Dependence of Returns on Drilling-Cost Declines"),
  P("Project returns depend on further drilling-cost declines less than the gap between $7,000/kW and $3,000/kW suggests, at least at an 8% hurdle rate with today's tax credit. A new GeoBlock needs a cost reduction of only 6% from Phase I to earn 8%, and Fervo's observed learning rate delivers that within about a dozen wells. Beyond break-even, further learning raises returns, from 7.3% at the Phase I cost to 9.7% at the model's cost after Cape Google 400, but it no longer determines whether the project is worth building."),
  P("The contract, the credit and the reservoir matter more. Across their ranges, the PPA price moves break-even by about $2,600/kW and the hurdle rate by about $3,100/kW. Both are more than the entire drilling-learning curve can ever deliver ($2,450/kW, from $7,000/kW down to the $4,550/kW floor), and the tax credit, at about $2,000/kW, is close behind. The spread of Monte Carlo outcomes is driven mainly by whether the tax credit is received and by inputs that Fervo does not disclose: the PPA price, output decline and capacity factor. An investor's diligence should therefore concentrate on contract prices and on early reservoir performance at Cape Station, and not only on drilling-cost trends."),

  H2("7.2 The Role of the Tax Credit"),
  P("The 45Y credit is worth about $1,840/kW of break-even cost ($6,561/kW with the credit against $4,718/kW without it). Under the One Big Beautiful Bill Act, the credit falls to 75% and then 50% for projects that begin construction in 2034 and 2035, and projects that begin construction in 2036 or later receive none [@prospectus, p. 124]. Without the credit, break-even is only about $170/kW above the drilling-only cost floor. Even after all 1,054 MW of Fervo's contracted capacity has been drilled (about 201 wells, around 2031), the model cost of about $5,300/kW remains roughly $600/kW above the no-credit break-even. EGS can therefore be viable without the credit only if surface-plant costs or output per well improve during the 2030s, in addition to drilling. The construction-start deadline for the credit effectively sets the time Fervo has to demonstrate those gains."),

  H2("7.3 Comparison with Other Learning Estimates"),
  P("Our fitted learning rate of 34.8% is about twice the 18% that the ATB assumes in its Moderate scenario and close to the 35% in its Advanced scenario [@atb2025]. It contrasts with the negative global experience rate that Mueller et al. [@mueller] estimate for hydrothermal plants. A plausible explanation is that EGS wells are standardized and repeatable, like shale wells, whereas hydrothermal plants are designed around individual reservoirs. The scenarios show that the conclusion that break-even is reached survives the slower ATB rate; only negative learning reverses it."),

  H2("7.4 Limitations"),
  P("Several limitations qualify these results. The learning rate rests on eight wells from two sites, digitized from published figures to within about ±5%. Design changes, such as the liner-free completion of well 6 and the additional granite section in well 7, are mixed into the trend, and Fervo has not published per-well costs since early 2024. The links from wells to installed cost are also assumed rather than observed: the subsurface share and the number of wells behind the $7,000/kW figure are varied in the Monte Carlo simulation, but they shift the timing results. Treating wells rather than megawatts as the unit of experience understates the benefit of the 3.0 design, which we bound with a scenario rather than estimate."),
  P("On the financial side, PPA prices, output decline and capacity factor are not public, and the Phase I blocks are about 33 MW each rather than the 50 MW we model. Returns exclude debt and tax-equity structures, and the Monte Carlo inputs are independent, so correlated reservoir risks would widen the distribution. Finally, the conversion from wells to calendar years assumes that Fervo's build plan holds. At the time of its third-quarter filing, Fervo had received 96 of the 179 permits required for Cape Station Phase II, and some Phase II deliveries were being renegotiated to the early 2030s [@q3_10q]."),
);

// ---------------------------------------------------------------- 8
add(
  H1("8. Conclusion"),
  P("A Fervo-style 50 MW GeoBlock built at today's cost of $7,000/kW earns 7.3%, just short of an 8% hurdle rate. To reach 8% it needs an installed cost of $6,561/kW, a reduction of only 6%. Fervo's drilling record shows cost per foot falling by about 35% with each doubling of wells. At that rate break-even arrives after about 41 cumulative wells, in late 2026 on Fervo's build plan, with an 82% probability of being reached by mid-2028."),
  P("The return therefore depends less on further drilling-cost declines than the headline cost targets suggest, and more on three other factors. The first is the PPA price: about $108/MWh is needed at $7,000/kW and about $80/MWh at $5,500/kW. The second is the 45Y tax credit, which is worth about $1,840/kW of break-even cost. The third is the investor's hurdle rate, where each additional two percentage points lowers break-even by $750–1,350/kW. Without the credit, or at a 12% hurdle rate for a first-of-a-kind project, break-even falls to about $4,700–4,800/kW. That is barely above the $4,550/kW floor that drilling learning alone can reach, and closing the gap would take more than a thousand wells."),
  P("The cost trajectory that investors should look for has two parts. In the near term, Cape Google 400 should come in close to Fervo's $5,500/kW target; our model predicts about $5,700/kW. After that, further savings must come from more output per well and cheaper surface plants rather than from drilling alone. These are the only routes in our model to Fervo's $3,000/kW target, and to project economics that survive the phase-out of the tax credit after 2035."),
);

// ---------------------------------------------------------------- Appendix (built before Works Cited so all citations are numbered)
const appendix = [];
const addA = (...items) => items.forEach((x) => (Array.isArray(x) ? appendix.push(...x) : appendix.push(x)));
addA(
  H1("Appendix A. Model and Code Guide", { pageBreak: true }),
  new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { after: 160, line: 276 },
    children: [
      ...rich("All model files are in the <i>model</i> folder of the project repository, "),
      new ExternalHyperlink({ link: "https://github.com/tomas-schmieder/Energy-Economics-EGS", children: [new TextRun({ text: "github.com/tomas-schmieder/Energy-Economics-EGS", style: "Hyperlink", font: FONT, size: BODY })] }),
      ...rich(". Table A1 lists the files and Table A2 the sheets of the workbook."),
    ],
  }),
  table("<b>Table A1.</b> Model files.", [3300, 6060], ["File", "Purpose"], [
    ["EGS_Fervo_Model.xlsx", "Main model, built entirely from live Excel formulas (sheets in Table A2)"],
    ["build_workbook.py", "Builds the workbook; the value, range and source of every input are written in this script"],
    ["risk_analysis.py", "Independent Python implementation of the DCF, tornado and Monte Carlo analyses; stops if it disagrees with the workbook"],
    ["scenarios.py", "Scenario table, two-way grid, cost trajectory and conversion from wells to years (Sections 3.4, 6.2 and 6.4)"],
    ["report_figures.py", "Figures 1 and 3 of this report"],
    ["risk_results.json, mc_draws.csv", "Tornado results and one row per Monte Carlo draw"],
    ["scenario_results.json, scenarios.csv, twoway_breakeven.csv", "Scenario, grid and calendar outputs"],
  ]),
  table("<b>Table A2.</b> Workbook sheets.", [3300, 6060], ["Sheet", "Contents"], [
    ["Inputs", "Every assumption with its base, low and high value, unit and source. Blue cells are typed inputs, black cells are formulas and yellow cells are the key levers"],
    ["Fervo_Data", "Disclosed Fervo figures and derived checks (implied PPA price, EBITDA cross-check)"],
    ["Learning_Curve", "Per-well data, log-log fits, the selected learning rate and the installed-cost trajectory"],
    ["DCF", "Year-by-year cash flows (years −1 to 30), IRR, NPV and the closed-form break-even cost"],
    ["Sensitivity", "Three grids: break-even against PPA price and capacity factor, break-even against hurdle rate and output decline, and NPV against installed cost and PPA price"],
    ["Tornado", "One-at-a-time swings for break-even cost and IRR"],
    ["Monte_Carlo, MC_Uniforms", "5,000 draws as formulas, driven by stored random numbers (seed 5200)"],
    ["Charts", "All workbook charts"],
  ]),
  H2("Reproducing the Results"),
  P("The results can be reproduced by running the following commands from the <i>model</i> folder. After the first command, the workbook must be opened and saved once in Excel so that its formulas are calculated.", { after: 100 }),
  code("python build_workbook.py EGS_Fervo_Model.xlsx"),
  code("python risk_analysis.py       # cross-check, tornado, Monte Carlo"),
  code("python scenarios.py           # scenarios, two-way grid, trajectory"),
  code("python report_figures.py      # Figures 1 and 3"),
  new Paragraph({ spacing: { after: 120 }, children: [] }),
  P("Figures 2 and 5 are written by <i>scenarios.py</i>. Figures 4 and 6 are drawn from <i>risk_results.json</i> and <i>mc_draws.csv</i> by <i>make_final_figures.py</i> in the <i>Final Report/source</i> folder, which also holds the LaTeX source of the equations."),
  H2("Verification"),
  P("The Python model matches the workbook. Both give an IRR of 7.2700%, an NPV of −$18,466,272 and a break-even cost of $6,560.90/kW, and across all 5,000 Monte Carlo draws the largest difference in break-even cost is $0.00/kW. Recalculating the workbook independently in LibreOffice gives the same values as Excel. At Fervo's illustrative inputs, the model reproduces Fervo's disclosed EBITDA range of $650,000–700,000 per MW-year."),
  H2("Use of AI Tools"),
  P("Claude (Anthropic) was used to help build and check the model code in Python and Excel, to verify tax and royalty inputs against primary sources, and to help draft and format this report. All analysis choices and conclusions are our own."),
);

// ---------------------------------------------------------------- Works Cited
const works = [H1("Works Cited", { pageBreak: true })];
citeOrder.forEach((key, i) => {
  const s = SOURCES[key];
  works.push(new Paragraph({
    alignment: AlignmentType.LEFT, spacing: { after: 140, line: 264 }, keepLines: true,
    indent: { left: 620, hanging: 620 },
    tabStops: [{ type: TabStopType.LEFT, position: 620 }],
    children: [
      new TextRun({ text: `[${i + 1}]\t`, font: FONT, size: BODY }),
      ...rich(s.text + " "),
      new ExternalHyperlink({ link: s.url, children: [new TextRun({ text: s.url, style: "Hyperlink", font: FONT, size: BODY })] }),
    ],
  }));
});
const unused = Object.keys(SOURCES).filter((k) => !citeOrder.includes(k));
if (unused.length) throw new Error("sources never cited: " + unused.join(", "));

// ================================================================ DOCUMENT
const pageProps = { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } };
const headingStyle = (size, before, after) => ({
  run: { font: FONT, size, bold: true, color: "000000" },
  paragraph: { spacing: { before, after }, keepNext: true, keepLines: true },
});

const doc = new Document({
  creator: "D. Tamen and T. Schmieder",
  title: "Drilling-Cost Learning and Project Returns in Enhanced Geothermal Systems",
  styles: {
    default: {
      document: { run: { font: FONT, size: BODY } },
      heading1: headingStyle(28, 360, 160),
      heading2: headingStyle(24, 240, 120),
    },
    characterStyles: [{ id: "Hyperlink", name: "Hyperlink", basedOn: "DefaultParagraphFont", run: { color: "1F4E79", underline: {} } }],
  },
  sections: [
    { properties: { page: pageProps }, children: titlePage },
    {
      properties: { type: SectionType.NEXT_PAGE, page: { ...pageProps, pageNumbers: { start: 1, formatType: NumberFormat.DECIMAL } } },
      headers: {
        default: new Header({ children: [new Paragraph({
          tabStops: [{ type: TabStopType.RIGHT, position: TEXT_W }],
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "808080", space: 4 } },
          children: [
            new TextRun({ text: "Drilling-Cost Learning and Project Returns in EGS", font: FONT, size: 20, italics: true }),
            new TextRun({ text: "\tTamen and Schmieder", font: FONT, size: 20 }),
          ],
        })] }),
      },
      footers: {
        default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 22 })] })] }),
      },
      children: [...body, ...works, ...appendix],
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(OUT, buf);
  console.log("wrote", OUT);
  console.log("sources:", citeOrder.map((k, i) => `[${i + 1}] ${k}`).join("  "));
});
