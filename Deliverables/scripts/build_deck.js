// Airline – forward commercial view for the CCO (8 slides, native charts).
// Run: node build_deck.js   (needs pptxgenjs; data from export_deck_data.py)
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");

const SKILL = process.env.PPTX_SKILL_DIR;
const D = JSON.parse(fs.readFileSync(path.join(__dirname, "deck_data.json"), "utf8"));
const OUT = path.join(__dirname, "..", "Airline_Forward_View_CCO.pptx");

const THEME = {
  name: "Airline Forward",
  headFontFace: "Calibri",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1B2430", lt1: "FFFFFF", dk2: "0B2545", lt2: "F3F5F8",
    accent1: "1F7AE0", accent2: "E8A33D", accent3: "2E9E6B", accent4: "D64545",
    accent5: "AAB4C3", accent6: "8CC4F5", hlink: "1F7AE0", folHlink: "0B2545",
  },
};
const HEX = { navy: "0B2545", sky: "1F7AE0", sky2: "8CC4F5", amber: "E8A33D", green: "2E9E6B", red: "D64545",
  ly: "AAB4C3", ink: "1B2430", muted: "6B7785", grid: "E3E7ED", bg: "F3F5F8" };
const RAG = { Red: HEX.red, Amber: HEX.amber, Green: HEX.green };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Forward commercial view – CCO";
pres.author = "Airline BI case study";
const C = pres.SchemeColor;

const pct = (v, d = 1) => {
  if (v === null || v === undefined) return "n/a";
  const r = Math.round(v * 10 ** d) / 10 ** d + 0;
  return `${r > 0 ? "+" : r < 0 ? "−" : ""}${Math.abs(r).toFixed(d)}%`; // true minus sign: no line break after it
};
const N = D.net;
const M = Object.fromEntries(D.market.map((r) => [r.Market, r]));
const MO = Object.fromEntries(D.month.map((r) => [r.Month, r]));
const DI = Object.fromEntries(D.domint.map((r) => [r["Dom/Int"], r]));
const RT = Object.fromEntries(D.route.map((r) => [r.Route, r]));
const MM = Object.fromEntries(D.market_month.map((r) => [r.Market + r.Month, r]));
const SCN = D.scenarios;                       // 0: 80%, 1: break-even, 2: 94%, 3: base, 4: 113.5%, 5: no seat scaling
const FITN = D.fit_range[0];
const th = (v, d = 1) => `${(v / 1000 + 1e-9).toFixed(d)}k`;
const sth = (v, d = 1) => `${v >= 0 ? "+" : "\u2212"}${(Math.abs(v) / 1000 + 1e-9).toFixed(d)}k`;
const eur = (v, d = 1) => `${v >= 0 ? "+" : "\u2212"}€${(Math.abs(v) / 1e6).toFixed(d)}M`;
const MARKETS = D.market.map((r) => r.Market);
const MONTHS = D.month.map((r) => r.Month);
const CHART_FONT = { catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt",
  legendFontFace: "+mn-lt", titleFontFace: "+mn-lt", catAxisLabelColor: HEX.muted, valAxisLabelColor: HEX.muted,
  catAxisLabelFontSize: 11, valAxisLabelFontSize: 10, dataLabelFontSize: 9, legendFontSize: 10, legendColor: HEX.muted };

// ------------------------------------------------------------------ layouts
pres.defineSlideMaster({
  title: "DARK",
  background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.25, w: 11.6, h: 1.9, fontSize: 40, bold: true, align: "left",
      color: C.background1, valign: "top", fontFace: "Calibri", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.2, w: 11.6, h: 0.6, fontSize: 16, align: "left",
      color: C.accent6, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  margin: [0.5, 0.5, 0.6, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 12.33, h: 1.0, fontSize: 28, bold: true, align: "left",
      color: C.text2, valign: "top", fontFace: "Calibri", margin: 0 }, text: "" } },
    { text: { text: "Airline  ·  Forward commercial view, departures M1–M6  ·  masked case-study data",
      options: { x: 0.5, y: 7.05, w: 9, h: 0.3, fontSize: 10, color: HEX.muted, margin: 0 } } },
  ],
  slideNumber: { x: 12.33, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: HEX.muted, align: "right" },
});

let sec = null;
function newSlide(master, section) {
  if (section !== sec) { pres.addSection({ title: section }); sec = section; }
  return pres.addSlide({ masterName: master, sectionTitle: section });
}
function tx(slide, text, o) {
  slide.addText(text, Object.assign({ isTextBox: true, margin: 0, fontSize: 14, color: HEX.ink, valign: "top" }, o));
}
function card(slide, x, y, w, h, fill = HEX.bg, name) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: name });
}

// ================================================================== 1. Title / bottom line
{
  const s = newSlide("DARK", "Summary");
  tx(s, "FORWARD COMMERCIAL VIEW  ·  DEPARTURES M1–M6  ·  FOR THE CCO", { x: 0.6, y: 0.7, w: 11, h: 0.4, fontSize: 14, color: HEX.sky2, bold: true, charSpacing: 2 });
  s.addText("A strong lead on the books, but it has started to shrink, and International is why", { placeholder: "title" });
  s.addText("Network and market performance (Y vs Y-1 at the same reporting date) and actions for Revenue Management", { placeholder: "body" });
  const stats = [
    [pct(N["OTB Pax YoY %"]), `Passengers on the books vs LY, with seats ${pct(N["Seats YoY %"])}. Revenue ${pct(N["OTB Rev YoY %"])}, yield ${pct(N["Yield YoY %"])}`, HEX.sky2],
    [sth(N["Lead change 7d pax"]), `Change in the passenger lead over LY in the last 7 days: ${th(N["Lead 7d ago pax"])} to ${th(N["Lead now pax"])}`, HEX.amber],
    [pct(DI.Int["Pace 7d YoY %"], 0), `International pickup in the last 7 days vs LY (domestic ${pct(DI.Dom["Pace 7d YoY %"], 0)}, network ${pct(N["Pace 7d YoY %"], 0)})`, "F08A8A"],
  ];
  stats.forEach(([big, lab, col], i) => {
    const x = 0.6 + i * 4.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 4.35, w: 3.85, h: 2.3, rectRadius: 0.08, fill: { color: "13325C" }, line: { color: "13325C" }, objectName: `stat${i}` });
    tx(s, big, { x: x + 0.3, y: 4.55, w: 3.3, h: 0.95, fontSize: 48, bold: true, color: col });
    tx(s, lab, { x: x + 0.3, y: 5.5, w: 3.3, h: 1.05, fontSize: 14, color: "FFFFFF" });
  });
  tx(s, "Airline BI case study. All figures are masked case data.", { x: 0.6, y: 6.95, w: 11, h: 0.3, fontSize: 10, color: HEX.ly });
  s.addNotes(
`Bottom line in 30 seconds.
1) The position is strong: ${pct(N["OTB Pax YoY %"])} passengers and ${pct(N["OTB Rev YoY %"])} revenue on the books, with seats ${pct(N["Seats YoY %"])}.
2) But the lead has started to shrink. In passengers it went from ${th(N["Lead 30d ago pax"])} thirty days ago to ${th(N["Lead 7d ago pax"])} a week ago, and is ${th(N["Lead now pax"])} now. A percentage lead always narrows as the base grows, so I look at the absolute number.
3) International explains it: its lead went from ${th(DI.Int["Lead 7d ago pax"])} to ${th(DI.Int["Lead now pax"])} in a week, while Domestic still grew from ${th(DI.Dom["Lead 7d ago pax"])} to ${th(DI.Dom["Lead now pax"])}.
One week is an early signal, not a trend. That is why the first action in International is to diagnose, not to discount.`);
}

// ================================================================== 2. Approach & data model
{
  const s = newSlide("CONTENT", "Approach");
  s.addText("One reconciled data model, six KPI families and a single early-warning flag", { placeholder: "title" });
  // Column 1 – sources
  tx(s, "1  Sources", { x: 0.5, y: 1.4, w: 3.2, h: 0.35, fontSize: 15, bold: true, color: HEX.navy });
  const src = [["DS1 Forward", "Y vs LY on the books, same snapshot · seats, pax, rev, 7/30-day pickup"],
    ["DS4 Post", "LY flown (final) · the 'where LY ended' anchor"],
    ["DS2 Pax flows", "Direct vs connecting, 6 flow types"],
    ["DS3 Bookings per class", "25 fare classes → 6 categories"]];
  src.forEach(([h, b], i) => {
    const y = 1.85 + i * 0.95;
    card(s, 0.5, y, 3.2, 0.82, HEX.bg, `src${i}`);
    tx(s, h, { x: 0.65, y: y + 0.08, w: 2.95, h: 0.3, fontSize: 13, bold: true, color: HEX.navy });
    tx(s, b, { x: 0.65, y: y + 0.38, w: 2.95, h: 0.42, fontSize: 11, color: HEX.muted });
  });
  s.addShape(pres.shapes.RIGHT_ARROW, { x: 3.8, y: 3.25, w: 0.35, h: 0.4, fill: { color: HEX.ly }, line: { color: HEX.ly }, objectName: "arrow1" });
  // Column 2 – star schema
  tx(s, "2  Star schema (Power Query → Power BI)", { x: 4.25, y: 1.4, w: 4.1, h: 0.35, fontSize: 15, bold: true, color: HEX.navy });
  card(s, 4.25, 1.85, 4.0, 3.7, "EAF3FD", "starbg");
  const dims = [["DimRoute", "Route → Market → Dom/Int · Direction", 4.4, 2.0], ["DimMonth", "Departure month M1–M6", 6.35, 2.0],
    ["DimPaxFlow", "Conformed codes (DS3 labels mapped)", 4.4, 4.55], ["DimClass", "Class → Category, fare rank", 6.35, 4.55]];
  dims.forEach(([h, b, x, y], i) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 1.75, h: 0.85, rectRadius: 0.06, fill: { color: "FFFFFF" }, line: { color: HEX.sky, width: 1 }, objectName: `dim${i}` });
    tx(s, h, { x: x + 0.1, y: y + 0.06, w: 1.6, h: 0.28, fontSize: 12, bold: true, color: HEX.sky });
    tx(s, b, { x: x + 0.1, y: y + 0.34, w: 1.6, h: 0.5, fontSize: 10, color: HEX.muted });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 4.75, y: 3.0, w: 3.0, h: 1.4, rectRadius: 0.06, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "facts" });
  tx(s, "Facts (all share route and month)", { x: 4.9, y: 3.07, w: 2.75, h: 0.3, fontSize: 12, bold: true, color: "FFFFFF" });
  tx(s, "FactForward (by year) · FactFinalLY\nFactPaxFlow (+ year, flow)\nFactClassBookings (+ year, flow, class)", { x: 4.9, y: 3.4, w: 2.75, h: 0.95, fontSize: 11, color: HEX.sky2 });
  s.addShape(pres.shapes.RIGHT_ARROW, { x: 8.4, y: 3.25, w: 0.35, h: 0.4, fill: { color: HEX.ly }, line: { color: HEX.ly }, objectName: "arrow2" });
  // Column 3 – KPI families
  tx(s, "3  KPI families (DAX measures)", { x: 8.85, y: 1.4, w: 4.0, h: 0.35, fontSize: 15, bold: true, color: HEX.navy });
  const fam = [["Supply", "Seats & flights YoY"], ["Demand", "OTB pax YoY · OTB load factor Δpp"],
    ["Price", "Yield (rev/pax) YoY · revenue per seat"], ["Momentum", "Lead trend · 7- and 30-day pickup YoY"],
    ["Quality", "Group exposure · fare and flow mix (context)"], ["Outlook", "Projected revenue as a range vs LY final"]];
  fam.forEach(([h, b], i) => {
    const y = 1.85 + i * 0.615;
    card(s, 8.85, y, 3.98, 0.53, HEX.bg, `fam${i}`);
    tx(s, h, { x: 9.0, y: y + 0.12, w: 1.1, h: 0.3, fontSize: 12, bold: true, color: HEX.navy });
    tx(s, b, { x: 10.05, y: y + 0.12, w: 2.75, h: 0.3, fontSize: 11, color: HEX.ink });
  });
  // Bottom strip – checks, flag, caveats
  const strip = [
    ["Reconciled", "7 of 7 checks pass: DS2 and DS3 totals equal DS1 (Y on the books) and DS4 (LY final); seats match.", HEX.green],
    ["Early-warning flag", "Red: bookings grow slower than seats, or 7- and 30-day pace both negative. Green: ahead of seats, both paces ≥ 0, yield ≥ −3%.", HEX.red],
    ["Caveats", "DS2/DS3 compare Y so far with LY final, so their shares are context, not drivers. Yield = average fare. 'Last_30_days_RevPax' holds revenue.", HEX.amber],
  ];
  strip.forEach(([h, b, col], i) => {
    const x = 0.5 + i * 4.16;
    card(s, x, 5.75, 4.0, 1.15, HEX.bg, `strip${i}`);
    s.addShape(pres.shapes.OVAL, { x: x + 0.15, y: 5.9, w: 0.22, h: 0.22, fill: { color: col }, line: { color: col }, objectName: `dot${i}` });
    tx(s, h, { x: x + 0.47, y: 5.86, w: 3.4, h: 0.3, fontSize: 13, bold: true, color: HEX.navy });
    tx(s, b, { x: x + 0.15, y: 6.2, w: 3.75, h: 0.68, fontSize: 11, color: HEX.ink });
  });
  s.addNotes(
`How I approached it.
Sources: four datasets. DS1 is the core forward view and the only like-for-like one: Y vs LY on the books at the same reporting date, with the last 7 and 30 days of pickup. DS4 tells us where LY finished, which is what allows a projection.
Modelling: a star schema. Four conformed dimensions (route, month, pax flow, fare class) and four facts. All facts share route and month; DS2 adds year and flow, DS3 adds class. DS3 labels pax flow differently from DS2, so I mapped them to one key; after mapping, all 741 cells match between the two datasets. Year is resolved in the measures.
Validation first: all seven cross-dataset checks reconcile.
KPI judgement: every headline and the red/amber/green flag use DS1 only. DS2 and DS3 compare this year's bookings so far with last year's FINAL. Groups tend to book early and high fares late, so even the shares are affected by timing. I show them as context and never as a cause.
What I cannot measure: individual (ex-group) growth. LY group bookings at this date are not in the data, so it lies anywhere between ${pct(FITN["Lower bound %"], 0)} and ${pct(FITN["Upper bound %"], 0)}. That is why the first data request is LY class data at the snapshot.
Terms: 'yield' here is average fare per passenger, as there are no distances. 'Last_30_days_RevPax' actually contains revenue. The lead trend assumes pickup is net of cancellations, which the legend does not state.`);
}

// ================================================================== 3. Network health
{
  const s = newSlide("CONTENT", "Findings");
  s.addText("The network is ahead on every headline KPI; M1 is healthy, M4 is the month to fix", { placeholder: "title" });
  const tiles = [
    ["Seats", `${(N["Seats Y"] / 1e6).toFixed(2)}M`, `${pct(N["Seats YoY %"])} vs LY`, HEX.muted],
    ["Pax on the books", `${(N["OTB Pax Y"] / 1e3).toFixed(0)}k`, `${pct(N["OTB Pax YoY %"])} vs LY`, HEX.green],
    ["Revenue on the books", `€${(N["OTB Rev Y"] / 1e6).toFixed(1)}M`, `${pct(N["OTB Rev YoY %"])} vs LY`, HEX.green],
    ["OTB load factor", `${N["OTB LF Y %"].toFixed(1)}%`, `${N["OTB LF Δ pp"] >= 0 ? "+" : ""}${N["OTB LF Δ pp"].toFixed(1)} pp vs LY`, HEX.green],
    ["Yield (revenue / pax)", `€${N["Yield Y"].toFixed(1)}`, `${pct(N["Yield YoY %"])} vs LY`, HEX.green],
    ["Season revenue (base)", `€${(N["Proj Rev Y"] / 1e6).toFixed(1)}M`, `${pct(SCN[0]["Rev vs LY %"])} to ${pct(SCN[4]["Rev vs LY %"])}`, HEX.muted],
  ];
  const tw = (12.33 - 5 * 0.2) / 6;
  tiles.forEach(([l, v, d, col], i) => {
    const x = 0.5 + i * (tw + 0.2);
    card(s, x, 1.45, tw, 1.3, HEX.bg, `tile${i}`);
    tx(s, l, { x: x + 0.15, y: 1.55, w: tw - 0.3, h: 0.3, fontSize: 12, color: HEX.muted });
    tx(s, v, { x: x + 0.15, y: 1.85, w: tw - 0.3, h: 0.5, fontSize: 26, bold: true, color: HEX.navy });
    tx(s, d, { x: x + 0.15, y: 2.38, w: tw - 0.3, h: 0.3, fontSize: 13, bold: true, color: col });
  });
  // combo chart: OTB pax Y vs LY (bars) + LF (lines, secondary)
  const k = (a) => a.map((v) => Math.round(v / 100) / 10);
  s.addChart([
    { type: pres.charts.BAR, data: [
      { name: "On the books LY (same date)", labels: MONTHS, values: k(D.month.map((r) => r["OTB Pax LY"])) },
      { name: "On the books Y", labels: MONTHS, values: k(D.month.map((r) => r["OTB Pax Y"])) }],
      options: { barDir: "col", barGapWidthPct: 60, chartColors: [HEX.ly, HEX.sky], showValue: true, dataLabelPosition: "outEnd",
        dataLabelColor: HEX.ink, dataLabelFormatCode: "0.0" } },
    { type: pres.charts.LINE, data: [
      { name: "Load factor Y", labels: MONTHS, values: D.month.map((r) => r["OTB LF Y %"] / 100) },
      { name: "Load factor LY", labels: MONTHS, values: D.month.map((r) => r["OTB LF LY %"] / 100) }],
      options: { chartColors: [HEX.navy, HEX.muted, HEX.navy, HEX.muted], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 7,
        secondaryValAxis: true, secondaryCatAxis: true } },
  ], Object.assign({
    x: 0.5, y: 3.0, w: 7.7, h: 3.9, objectName: "monthChart",
    showTitle: true, title: "Passengers on the books by departure month ('000) and load factor", titleFontSize: 12, titleColor: HEX.navy,
    showLegend: true, legendPos: "b",
    valAxes: [{ showValAxisTitle: false, valAxisMinVal: 0, valGridLine: { color: HEX.grid, size: 0.75 }, valAxisLabelFormatCode: "0" },
      { showValAxisTitle: false, valAxisMinVal: 0, valAxisMaxVal: 0.4, valAxisLabelFormatCode: "0%", valGridLine: { style: "none" } }],
    catAxes: [{ catAxisTitle: "" }, { catAxisHidden: true }],
  }, CHART_FONT));
  // commentary
  card(s, 8.5, 3.0, 4.33, 3.9, HEX.bg, "comment");
  tx(s, "What the month view says", { x: 8.7, y: 3.12, w: 3.95, h: 0.35, fontSize: 15, bold: true, color: HEX.navy });
  const m = (x) => MO[x];
  s.addText([
    { text: "M1 (nearest): ", options: { bold: true, color: HEX.green } },
    { text: `healthy. Yield ${pct(m("M1")["Yield YoY %"], 1)} and 7-day pace ${pct(m("M1")["Pace 7d YoY %"], 0)}.`, options: { breakLine: true } },
    { text: "M2, M5, M6: ", options: { bold: true, color: "B57A1C" } },
    { text: `biggest leads (${pct(m("M2")["OTB Pax YoY %"], 0)} to ${pct(m("M6")["OTB Pax YoY %"], 0)}) at lower yield (${pct(m("M2")["Yield YoY %"], 1)} in M2, ${pct(m("M5")["Yield YoY %"], 1)} in M5 and M6).`, options: { breakLine: true } },
    { text: "M4: ", options: { bold: true, color: HEX.red } },
    { text: `the only month where bookings (${pct(m("M4")["OTB Pax YoY %"], 1)}) grow slower than seats (${pct(m("M4")["Seats YoY %"], 1)}). Pace ${pct(m("M4")["Pace 7d YoY %"], 0)} (7 days), ${pct(m("M4")["Pace 30d YoY %"], 0)} (30 days).`, options: { breakLine: true } },
    { text: "Outlook: ", options: { bold: true, color: HEX.navy } },
    { text: `base ${pct(SCN[3]["Rev vs LY %"], 0)} revenue; ${pct(SCN[2]["Rev vs LY %"], 0)} if remaining pickup is 6% lower, ${pct(SCN[0]["Rev vs LY %"], 1)} if 20% lower. Break-even at ${SCN[1]["Pickup factor %"].toFixed(0)}% of base pickup.` },
  ], { x: 8.7, y: 3.55, w: 3.95, h: 3.25, fontSize: 13, color: HEX.ink, valign: "top", margin: 0, paraSpaceAfter: 8, isTextBox: true });
  s.addNotes(
`Network health.
Every headline KPI is up: passengers ${pct(N["OTB Pax YoY %"])} with seats ${pct(N["Seats YoY %"])}, load factor on the books up ${N["OTB LF Δ pp"].toFixed(1)} points, average fare ${pct(N["Yield YoY %"])}.
By month:
- M1, the nearest month, is healthy: yield ${pct(m("M1")["Yield YoY %"])} and both pace windows positive.
- M2, M5 and M6 carry the biggest leads at lower yield. M2 is the one to look at: yield ${pct(m("M2")["Yield YoY %"])}.
- M3 is amber only because its 7-day pace is ${pct(m("M3")["Pace 7d YoY %"], 0)}.
- M4 is red: bookings grow slower than capacity and both pace windows are negative.
Outlook. Base case: today's book plus LY's remaining pickup, scaled by the seat change and capped at seats, priced at LY's late-booking yield. It gives ${pct(SCN[3]["Rev vs LY %"])} revenue and ${SCN[3]["LF %"].toFixed(1)}% load factor. It keeps today's whole lead and ignores the slowdown, so I present a range: ${pct(SCN[0]["Rev vs LY %"])} if remaining pickup is 20% lower, ${pct(SCN[2]["Rev vs LY %"])} if 6% lower (the recent 7-day pace), ${pct(SCN[4]["Rev vs LY %"])} if the 30-day pace continued. Without seat scaling the base would be ${pct(SCN[5]["Rev vs LY %"])}. We break even with LY revenue at ${SCN[1]["Pickup factor %"].toFixed(0)}% of the base pickup.`);
}

// ================================================================== 4. Markets
{
  const s = newSlide("CONTENT", "Findings");
  s.addText("D1 and D3 have room to raise fares; four markets are slowing, and I1 lost the most ground in a week", { placeholder: "title" });
  const xs = D.market.map((r) => Math.round(r["Pace 30d YoY %"] * 10) / 10);
  const ys = D.market.map((r) => Math.round(r["Yield YoY %"] * 10) / 10);
  s.addChart(pres.charts.SCATTER, [
    { name: "30-day pace", values: xs },
    { name: "Market", values: ys, labels: [MARKETS] },
  ], Object.assign({
    x: 0.5, y: 1.45, w: 7.4, h: 5.45, objectName: "quadrant",
    showTitle: true, title: "Last-30-day pickup vs LY (x) and yield YoY (y), by market", titleFontSize: 12, titleColor: HEX.navy,
    chartColors: [HEX.sky], lineSize: 0, lineDataSymbol: "circle", lineDataSymbolSize: 14, lineDataSymbolLineColor: "FFFFFF",
    showLabel: true, dataLabelFormatScatter: "custom", dataLabelPosition: "r", dataLabelColor: HEX.navy, dataLabelFontSize: 12, dataLabelFontBold: true,
    valAxisMinVal: -20, valAxisMaxVal: 20, valAxisMajorUnit: 5, catAxisMinVal: -20, catAxisMaxVal: 100, catAxisMajorUnit: 20,
    valAxisLabelFormatCode: "+0\"%\";-0\"%\";0\"%\"", catAxisLabelFormatCode: "+0\"%\";-0\"%\";0\"%\"",
    valGridLine: { color: HEX.grid, size: 0.75 }, catGridLine: { color: HEX.grid, size: 0.75 },
    showLegend: false,
  }, CHART_FONT));
  const ql = { fontSize: 10, italic: true, color: HEX.muted };
  tx(s, "Yield up,\npace down", Object.assign({ x: 1.1, y: 1.98, w: 1.1, h: 0.4 }, ql));
  tx(s, "Pace and yield up", Object.assign({ x: 5.5, y: 1.98, w: 2.1, h: 0.25, align: "right" }, ql));
  tx(s, "Both down", Object.assign({ x: 1.1, y: 6.1, w: 1.1, h: 0.25 }, ql));
  tx(s, "Pace up, yield down", Object.assign({ x: 5.5, y: 6.1, w: 2.1, h: 0.25, align: "right" }, ql));
  const r = (mk) => M[mk];
  const p = (mk, k, d = 0) => pct(r(mk)[k], d);
  const cards = [
    [HEX.green, "Pace up, yield down", "D1 · D3: raise fares first", `7-day pace ${p("D1", "Pace 7d YoY %")} and ${p("D3", "Pace 7d YoY %")}; yield ${p("D1", "Yield YoY %")} and ${p("D3", "Yield YoY %")}.`, HEX.green],
    [HEX.amber, "Pace up, yield down", "I2 · I4: stop discounting", `Yield ${p("I2", "Yield YoY %")} and ${p("I4", "Yield YoY %")}, but 7-day pace ${p("I2", "Pace 7d YoY %")} and ${p("I4", "Pace 7d YoY %")}. I4 revenue per seat ${p("I4", "Rev/Seat YoY %", 1)} on ${p("I4", "Seats YoY %")} seats.`, "B57A1C"],
    [HEX.red, "Yield up, pace down", "I1 · I3 · D2 · D4: diagnose", `I1 lost ${th(-r("I1")["Lead change 7d pax"])} of its lead in 7 days (pace ${p("I1", "Pace 7d YoY %")}). I3 ${p("I3", "Pace 7d YoY %")}, D4 ${p("D4", "Pace 7d YoY %")}, D2 ${p("D2", "Pace 7d YoY %")}.`, HEX.red],
    [HEX.sky, "Pace and yield up", "I5 · D5: protect and watch", `I5 revenue ${p("I5", "OTB Rev YoY %")}, yield ${p("I5", "Yield YoY %")}, 7-day pace ${p("I5", "Pace 7d YoY %")}. D5 7-day pace ${p("D5", "Pace 7d YoY %")}.`, HEX.sky],
  ];
  cards.forEach(([col, q, h, b, hc], i) => {
    const y = 1.45 + i * 1.38;
    card(s, 8.2, y, 4.63, 1.24, HEX.bg, `mcard${i}`);
    s.addShape(pres.shapes.OVAL, { x: 8.38, y: y + 0.15, w: 0.22, h: 0.22, fill: { color: col }, line: { color: col }, objectName: `mdot${i}` });
    tx(s, h, { x: 8.75, y: y + 0.1, w: 3.95, h: 0.32, fontSize: 14, bold: true, color: hc });
    tx(s, b, { x: 8.75, y: y + 0.45, w: 3.95, h: 0.75, fontSize: 12, color: HEX.ink });
  });
  s.addNotes(
`Where performance is improving or deteriorating. Both axes are like-for-like from DS1: last-30-day pickup vs the same window LY, and average fare vs LY. I use 30 days on the axis because one week is noisy, and the 7-day pace to decide how hard to act.
- D1 and D3: demand well ahead of LY on both windows, with lower fares. The clearest room to raise price.
- I2 and I4: the 30-day pace is positive but the last week is clearly negative, so raising fares now is risky. Stop discounting further and test small increases. I4 also carries ${p("I4", "Seats YoY %")} seats, and revenue per seat is ${p("I4", "Rev/Seat YoY %", 1)}.
- I1, I3, D2, D4: fares are up, pace is down. That pattern fits being priced above demand, but it does not prove it. I1 is the urgent one. D2 and D4 are marginal.
- I5 and D5: ahead on both, but D5's last week is ${p("D5", "Pace 7d YoY %")}.
No market is down on both.
A rounding note: I4 sits almost on the line, with a 30-day pace of ${p("I4", "Pace 30d YoY %", 1)}.`);
}

// ================================================================== 5. Drivers
{
  const s = newSlide("CONTENT", "Drivers");
  s.addText("What drives it: volume more than price, an International slowdown, and a large group exposure", { placeholder: "title" });
  const colW = 3.91, gap = 0.3;
  const X = [0.5, 0.5 + colW + gap, 0.5 + 2 * (colW + gap)];
  const heads = ["1  Growth is mostly volume", "2  The lead is shrinking in Int'l", "3  Groups are an exposure"];
  heads.forEach((h, i) => tx(s, h, { x: X[i], y: 1.4, w: colW, h: 0.35, fontSize: 15, bold: true, color: HEX.navy }));
  // chart 1 – revenue change by market: volume vs price
  s.addChart(pres.charts.BAR, [
    { name: "Volume", labels: MARKETS, values: D.market.map((r) => Math.round(r["Rev change: volume"] / 1000)) },
    { name: "Price / mix", labels: MARKETS, values: D.market.map((r) => Math.round(r["Rev change: price"] / 1000)) },
  ], Object.assign({
    x: X[0], y: 1.8, w: colW, h: 3.75, objectName: "revSplit", barDir: "bar", barGrouping: "clustered", barGapWidthPct: 40,
    chartColors: [HEX.sky, HEX.navy], showLegend: true, legendPos: "b", catAxisOrientation: "maxMin", catAxisLabelPos: "low",
    showTitle: true, title: "Revenue change vs LY (€'000)", titleFontSize: 11, titleColor: HEX.muted,
    valGridLine: { color: HEX.grid, size: 0.75 }, catGridLine: { style: "none" }, valAxisLabelFormatCode: "#,##0",
  }, CHART_FONT));
  // chart 2 – lead trend
  const pts = ["30 days ago", "7 days ago", "Now"], lk = ["Lead 30d ago pax", "Lead 7d ago pax", "Lead now pax"];
  s.addChart(pres.charts.BAR, [
    { name: "International", labels: pts, values: lk.map((k) => Math.round(DI.Int[k] / 100) / 10) },
    { name: "Domestic", labels: pts, values: lk.map((k) => Math.round(DI.Dom[k] / 100) / 10) },
  ], Object.assign({
    x: X[1], y: 1.8, w: colW, h: 3.75, objectName: "leadChart", barDir: "col", barGrouping: "stacked", barGapWidthPct: 60,
    chartColors: [HEX.sky, HEX.sky2], showLegend: true, legendPos: "b",
    showTitle: true, title: "Passenger lead over LY ('000)", titleFontSize: 11, titleColor: HEX.muted,
    showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: "0.0", dataLabelColor: HEX.ink,
    valGridLine: { color: HEX.grid, size: 0.75 }, catGridLine: { style: "none" }, valAxisLabelFormatCode: "0",
  }, CHART_FONT));
  // chart 3 – group exposure
  s.addChart(pres.charts.BAR, [
    { name: "Other bookings", labels: MARKETS, values: D.market.map((r) => Math.round((r["OTB Pax Y"] - r["Group Pax Y"]) / 100) / 10) },
    { name: "Groups", labels: MARKETS, values: D.market.map((r) => Math.round(r["Group Pax Y"] / 100) / 10) },
  ], Object.assign({
    x: X[2], y: 1.8, w: colW, h: 3.75, objectName: "groupsChart", barDir: "bar", barGrouping: "stacked", barGapWidthPct: 40,
    chartColors: [HEX.sky, HEX.amber], showLegend: true, legendPos: "b", catAxisOrientation: "maxMin",
    showTitle: true, title: "Passengers on the books, Y ('000)", titleFontSize: 11, titleColor: HEX.muted,
    valGridLine: { color: HEX.grid, size: 0.75 }, catGridLine: { style: "none" }, valAxisLabelFormatCode: "0",
  }, CHART_FONT));
  const g = (mk) => `${mk} ${M[mk]["Group Share OTB %"].toFixed(0)}%`;
  const gl = (mk) => `${mk} ${M[mk]["Groups booked vs LY final %"].toFixed(0)}%`;
  const takeaways = [
    `${(N["Rev change: volume"] / N["Rev change"] * 100).toFixed(0)}% of the ${eur(N["Rev change"])} is volume. Lower yield costs €${Math.round(-M.I2["Rev change: price"] / 1000)}k in I2 and €${Math.round(-M.I4["Rev change: price"] / 1000)}k in I4.`,
    `Int'l pace went from ${pct(DI.Int["Pace d8-30 YoY %"], 0)} (days 8–30) to ${pct(DI.Int["Pace 7d YoY %"], 0)} (last 7); Domestic from ${pct(DI.Dom["Pace d8-30 YoY %"], 0)} to ${pct(DI.Dom["Pace 7d YoY %"], 0)}: slower, still adding. Read the lead in passengers (a % lead narrows as the base grows); assumes pickup is net of cancellations.`,
    `${th(N["Group Pax Y"], 0)} passengers, ${N["Group Share OTB %"].toFixed(0)}% of the book (${g("I3")}, ${g("I1")}). Growth vs LY is unknown: LY group bookings at this date are missing.`,
  ];
  takeaways.forEach((t, i) => {
    card(s, X[i], 5.72, colW, 1.18, HEX.bg, `take${i}`);
    tx(s, t, { x: X[i] + 0.15, y: 5.82, w: colW - 0.3, h: 1.02, fontSize: 12, color: HEX.ink });
  });
  s.addNotes(
`Three drivers.
1) Volume, not price. Of ${eur(N["Rev change"])} revenue vs LY, ${eur(N["Rev change: volume"])} is more passengers at LY's yield and ${eur(N["Rev change: price"])} is higher yield. In M2 lower yield costs €${Math.round(-MO.M2["Rev change: price"] / 1000)}k. A lower average fare can come from fare cuts or from a different mix; the data cannot separate the two.
2) The lead. I rebuilt it at three dates by subtracting the last 7 and 30 days of pickup. International added to its lead until a week ago and then lost ${th(DI.Int["Lead 7d ago pax"] - DI.Int["Lead now pax"])}; I1 alone lost ${th(-M.I1["Lead change 7d pax"])}. Domestic is slowing, not speeding up, but still growing faster than LY. Assumption: pickup is net of cancellations.
3) Groups. ${th(N["Group Pax Y"], 0)} passengers. I can say how exposed we are, not whether groups explain the lead: LY group bookings at this date are not in the data. Depending on them, individual growth lies anywhere between ${pct(FITN["Lower bound %"], 0)} and ${pct(FITN["Upper bound %"], 0)}. What does hold: group bookings already exceed the groups LY actually flew in ${gl("I2")}, ${gl("I3")} and ${gl("I5")}, subject to attrition.
Fare and connecting mix are on dashboard page 2 as context only: comparing bookings so far with LY final mixes timing with real change.`);
}

// ================================================================== 6. Recommendations
{
  const s = newSlide("CONTENT", "Recommendations");
  s.addText("For the Head of RM: raise fares in D1 and D3, diagnose International, fix M4", { placeholder: "title" });
  const hdr = ["When", "Where", "What we see", "Recommended action", "Track / trigger"].map((t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy } } }));
  const tag = (t, col) => ({ text: t, options: { bold: true, color: col } });
  const v = (mk, k, d = 0) => pct(M[mk][k], d);
  const rows = [
    [tag("Now", HEX.red), "D1 · D3", `7-day pace ${v("D1", "Pace 7d YoY %")} / ${v("D3", "Pace 7d YoY %")}; yield ${v("D1", "Yield YoY %")} / ${v("D3", "Yield YoY %")}. In M2: pace ${pct(MM.D1M2["Pace 7d YoY %"], 0)} / ${pct(MM.D3M2["Pace 7d YoY %"], 0)}, yield ${pct(MM.D1M2["Yield YoY %"], 0)} / ${pct(MM.D3M2["Yield YoY %"], 0)}.`,
      "Raise fares first here: close the lowest buckets, starting with M2 departures.", "Yield YoY ≥ 0% with 7-day pace still positive"],
    [tag("Now", HEX.red), "International, I1 first", `7-day pickup ${pct(DI.Int["Pace 7d YoY %"], 0)} vs LY; I1 ${v("I1", "Pace 7d YoY %")}, losing ${th(-M.I1["Lead change 7d pax"])} of its lead in a week.`,
      "Diagnose before changing price: availability, fares, competitors, cancellations, or a one-off LY event.", "Cause confirmed; 7-day pace next week"],
    [tag("Now", HEX.red), "M4\n(all markets)", `Bookings ${pct(MO.M4["OTB Pax YoY %"])} vs seats ${pct(MO.M4["Seats YoY %"])}; pace ${pct(MO.M4["Pace 7d YoY %"], 0)} / ${pct(MO.M4["Pace 30d YoY %"], 0)}.`,
      "Targeted stimulation; flag to Network Planning if pace stays negative.", "30-day pace YoY back to 0% or better"],
    [tag("2 weeks", "B57A1C"), "I2 · I4", `Yield ${v("I2", "Yield YoY %")} / ${v("I4", "Yield YoY %")}, 7-day pace ${v("I2", "Pace 7d YoY %")} / ${v("I4", "Pace 7d YoY %")}. I4 revenue per seat ${v("I4", "Rev/Seat YoY %", 1)}.`,
      "Stop further discounting and test small increases only. Check whether I4 demand can fill the added seats.", "Yield YoY; 7-day pace"],
    [tag("2 weeks", "B57A1C"), "D2 · D4 · I3", `Yield ${v("D2", "Yield YoY %")} / ${v("D4", "Yield YoY %")} / ${v("I3", "Yield YoY %")}; 30-day pace ${v("D2", "Pace 30d YoY %")} / ${v("D4", "Pace 30d YoY %")} / ${v("I3", "Pace 30d YoY %")}.`,
      `Selective price tests, D2 inbound first (bookings ${pct(RT.D2_in["OTB Pax YoY %"], 0)}).`, "Pickup vs LY at the tested fares"],
    [tag("Ongoing", HEX.navy), "Groups:\nI3 · I1 · D4 · I2", `${["I3", "I1", "D4", "I2"].map((k) => M[k]["Group Share OTB %"].toFixed(0) + "%").join(" / ")} of the book. Exposure, not a proven weakness.`,
      "Check attrition, deposits and name lists; displacement check before accepting new groups.", "Attrition %; group seats per flight"],
  ];
  const body = rows.map((r) => r.map((c) => (typeof c === "string" ? { text: c } : c)));
  s.addTable([hdr, ...body], {
    x: 0.5, y: 1.45, w: 12.33, colW: [0.95, 1.45, 3.4, 4.38, 2.15], fontSize: 12, color: HEX.ink, fontFace: "Calibri",
    border: { type: "solid", pt: 0.75, color: HEX.grid }, valign: "middle", margin: [0.05, 0.08, 0.05, 0.08],
    rowH: [0.4, 0.86, 0.86, 0.86, 0.8, 0.72, 0.72], autoPage: false, objectName: "recTable",
  });
  s.addNotes(
`Recommendations, in priority order, addressed to the Head of Revenue Management.
1) D1 and D3: the only markets where both pace windows are strongly positive and fares are below LY. Raise fares here first, starting with M2. D1 is small, D3 is our largest domestic lead.
2) International: one week of weak pickup. Before touching price, find out why: closed availability, a competitor move, a burst of cancellations, or an unusually strong week last year. I1 first.
3) M4: the one month falling behind capacity.
4) I2 and I4: fares are down, but the last week is weak, so a straight fare rise is risky. Stop discounting, test small steps. In I4 the question is also capacity: ${pct(M.I4["Seats YoY %"], 0)} seats.
5) D2, D4, I3: fares up, pace slightly down. Test, do not cut across the board.
6) Groups: a routine control on exposure. I do not claim groups hide weak demand; the data cannot show that.`);
}

// ================================================================== 7. Data needed
{
  const s = newSlide("CONTENT", "Next steps");
  s.addText("Six additional data sources would turn this into a forecast-led view, not only a comparison with last year", { placeholder: "title" });
  const items = [
    ["LY on the books by class and flow", `The most valuable one. Without it, individual (ex-group) growth is unknown: anywhere from ${pct(FITN["Lower bound %"], 0)} to ${pct(FITN["Upper bound %"], 0)}.`],
    ["Booking-curve history", "Several snapshots by days before departure (DBD). Enables a proper pickup forecast and seasonal curves, not a single-date comparison."],
    ["Group pipeline detail", "Status (option / deposit / named), deadlines and historical wash rates, to net group exposure down to a realistic number."],
    ["Budget and RM forecast", "To show performance against plan, not only vs LY. LY is a weak benchmark when market capacity changes by −8% to +43%."],
    ["Competitor fares and capacity", "Fare shopping and schedule data (e.g. OAG) per market, to explain yield moves and test whether we are priced above or below the market."],
    ["POS, channel and O&D revenue", "Point of sale, channel, ancillaries, cancellations and no-shows, plus O&D prorates to value connecting passengers network-wide."],
  ];
  items.forEach(([h, b], i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const x = 0.5 + col * 4.2, y = 1.5 + row * 2.75;
    card(s, x, y, 3.93, 2.5, HEX.bg, `need${i}`);
    s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: y + 0.25, w: 0.55, h: 0.55, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: `num${i}` });
    tx(s, String(i + 1), { x: x + 0.25, y: y + 0.25, w: 0.55, h: 0.55, fontSize: 18, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    tx(s, h, { x: x + 0.95, y: y + 0.27, w: 2.85, h: 0.6, fontSize: 15, bold: true, color: HEX.navy, valign: "middle" });
    tx(s, b, { x: x + 0.25, y: y + 1.0, w: 3.45, h: 1.4, fontSize: 14, color: HEX.ink });
  });
  s.addNotes(
`What I'd need next, in order of value.
1 is the single most valuable addition: last year's class and flow split at the same snapshot. It would tell us how much of the lead is groups, which today is unknown, and make the mix analysis like-for-like.
2 lets me replace the one-point pickup projection with a real booking-curve forecast.
3 matters because groups are 28% of the book: we need to know how much of it will actually fly, and whether the pickup figures are net of cancellations.
4 and 5 give context: plan instead of LY, and the market instead of ourselves.
6 is about where demand comes from and the real value of connecting passengers.
Technically, I'd land these in the same star schema: new facts on the same route x month (and DBD) grain, so the dashboard extends without redesign.`);
}

// ================================================================== 8. Appendix – dashboard
{
  const s = newSlide("CONTENT", "Appendix");
  s.addText("Power BI dashboard: a one-page early-warning view, with a drill-down page for drivers", { placeholder: "title" });
  const p1 = path.join(__dirname, "..", "Report_Page1_Overview.png");
  const p2 = path.join(__dirname, "..", "Report_Page2_Drivers.png");
  s.addImage({ path: p1, x: 0.5, y: 1.45, w: 8.6, h: 4.8375, altText: "Power BI report, page 1: network overview and early signals", objectName: "dash1" });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.45, w: 8.6, h: 4.8375, fill: { type: "none" }, line: { color: HEX.grid, width: 1 }, objectName: "dash1frame" });
  s.addImage({ path: p2, x: 9.4, y: 1.45, w: 3.43, h: 1.929, altText: "Power BI report, page 2: drivers and season outlook", objectName: "dash2" });
  s.addShape(pres.shapes.RECTANGLE, { x: 9.4, y: 1.45, w: 3.43, h: 1.929, fill: { type: "none" }, line: { color: HEX.grid, width: 1 }, objectName: "dash2frame" });
  s.addText([
    { text: "Page 1 · Overview: ", options: { bold: true, color: HEX.navy } },
    { text: "KPI cards, month trend, pace/yield quadrant, market × month heat map, watch-list, lead trend, pace bars.", options: { breakLine: true } },
    { text: "Page 2 · Drivers: ", options: { bold: true, color: HEX.navy } },
    { text: "revenue split, group exposure, fare and flow mix (context), projection range, route detail.", options: { breakLine: true } },
    { text: "Design: ", options: { bold: true, color: HEX.navy } },
    { text: "the worst signals come first; like-for-like measures lead; slicers for Dom/Int, market, month, direction and signal, synced across pages." },
  ], { x: 9.4, y: 3.55, w: 3.43, h: 2.75, fontSize: 12, color: HEX.ink, valign: "top", margin: 0, paraSpaceAfter: 6, isTextBox: true });
  tx(s, "Delivered as a Power BI project (.pbip) reading the four source files, plus the Excel model and KPI dictionary.", { x: 0.5, y: 6.45, w: 12.33, h: 0.35, fontSize: 12, italic: true, color: HEX.muted });
  s.addNotes(
`The dashboard. It is designed to be read top-down in under a minute.
Top row: the headline KPIs, always vs LY. Second row: when (month), where (market quadrant), and the market x month heat map. Bottom: the watch-list, sorted worst first with a recommended focus, and booking momentum.
Page 2 covers the drivers: the revenue change split into volume and price, group exposure, the season projection as a range with the break-even pickup, and route detail by direction. Fare and connecting mix are shown as timing-affected context.
The same RAG logic drives both the dashboard and this deck. The images are captures of the working Power BI report, unfiltered; I can open the .pbip live.`);
}

// ------------------------------------------------------------------ write + theme
(async () => {
  await pres.writeFile({ fileName: OUT });
  // post-process: pptxgenjs hard-codes scatter tick labels at the axis crossing; move them to the plot edge
  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  for (const f of Object.keys(zip.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))) {
    let xml = await zip.file(f).async("string");
    if (!xml.includes("<c:scatterChart>")) continue;
    xml = xml.split('<c:tickLblPos val="nextTo"/>').join('<c:tickLblPos val="low"/>');
    xml = xml.replace(/<c:numFmt formatCode="[^"]*" sourceLinked="1"\/>/g, '<c:numFmt formatCode="+0&quot;%&quot;;-0&quot;%&quot;;0&quot;%&quot;" sourceLinked="0"/>');
    zip.file(f, xml);
  }
  fs.writeFileSync(OUT, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  if (SKILL) { // optional: writes THEME colours into the deck's theme part
    const { applyTheme } = require(path.join(SKILL, "scripts", "apply_theme.js"));
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
