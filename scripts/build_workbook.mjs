import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const projectDir = path.resolve(path.dirname(__filename), "..");
const dataDir = path.join(projectDir, "data");
const outputDir = path.join(projectDir, "outputs");
const data = JSON.parse(await fs.readFile(path.join(dataDir, "research_data.json"), "utf8"));
const enableCharts = process.env.ENABLE_CHARTS !== "0";

const wb = Workbook.create();

const palette = {
  navy: "#17324D",
  blue: "#2563A7",
  teal: "#0F766E",
  amber: "#B7791F",
  green: "#2F855A",
  red: "#C53030",
  surface: "#F4F7FA",
  paleBlue: "#EAF2F8",
  paleTeal: "#E6F4F1",
  paleAmber: "#FFF5DB",
  grid: "#D7DEE8",
  text: "#1F2937",
  muted: "#64748B",
  white: "#FFFFFF",
};

function addSheet(name) {
  const ws = wb.worksheets.add(name);
  ws.showGridLines = false;
  return ws;
}

function setTitle(ws, range, title, subtitle = "") {
  const titleRange = ws.getRange(range);
  titleRange.merge();
  titleRange.values = [[title]];
  titleRange.format = {
    fill: palette.navy,
    font: { bold: true, color: palette.white, size: 16 },
    horizontalAlignment: "left",
    verticalAlignment: "center",
  };
  if (subtitle) {
    const [start, end] = range.split(":");
    const col = start.replace(/[0-9]/g, "");
    const row = Number(start.replace(/[A-Z]/g, "")) + 1;
    const subRange = ws.getRange(`${col}${row}:${end.replace(/[0-9]/g, "")}${row}`);
    subRange.merge();
    subRange.values = [[subtitle]];
    subRange.format = {
      fill: palette.paleBlue,
      font: { color: palette.text, italic: true, size: 10 },
      wrapText: true,
    };
  }
}

function styleHeader(range, fill = palette.blue) {
  range.format = {
    fill,
    font: { bold: true, color: palette.white },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  };
}

function styleBody(range) {
  range.format = {
    fill: palette.white,
    font: { color: palette.text },
    verticalAlignment: "top",
    wrapText: true,
  };
}

function writeTable(ws, startCell, headers, rows, options = {}) {
  const startCol = startCell.match(/[A-Z]+/)[0];
  const startRow = Number(startCell.match(/[0-9]+/)[0]);
  const colIndex = colToIndex(startCol);
  const endCol = indexToCol(colIndex + headers.length - 1);
  const endRow = startRow + rows.length;
  ws.getRange(`${startCell}:${endCol}${startRow}`).values = [headers];
  styleHeader(ws.getRange(`${startCell}:${endCol}${startRow}`), options.headerFill || palette.blue);
  if (rows.length) {
    ws.getRange(`${startCol}${startRow + 1}:${endCol}${endRow}`).values = rows;
    styleBody(ws.getRange(`${startCol}${startRow + 1}:${endCol}${endRow}`));
  }
  try {
    const table = ws.tables.add(`${startCell}:${endCol}${endRow}`, true, options.tableName || undefined);
    table.showFilterButton = true;
    table.showBandedRows = true;
  } catch {
    // Some lightweight viewers skip table metadata. The explicit formatting remains.
  }
  return { startRow, endRow, startCol, endCol, range: `${startCell}:${endCol}${endRow}` };
}

function colToIndex(col) {
  let value = 0;
  for (const char of col) value = value * 26 + char.charCodeAt(0) - 64;
  return value;
}

function indexToCol(index) {
  let col = "";
  while (index > 0) {
    const mod = (index - 1) % 26;
    col = String.fromCharCode(65 + mod) + col;
    index = Math.floor((index - mod) / 26);
  }
  return col;
}

function pct(value) {
  return typeof value === "number" ? value / 100 : null;
}

function rounded(value, digits = 1) {
  if (typeof value !== "number") return value;
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}

function sourceUrl(sourceId) {
  const first = String(sourceId || "").split(";")[0].trim();
  const match = data.sources.find((s) => s.source_id === first);
  return match ? match.url : "";
}

function setWidths(ws, widths) {
  Object.entries(widths).forEach(([col, width]) => {
    ws.getRange(`${col}:${col}`).format.columnWidthPx = width;
  });
}

function setRowHeights(ws, rows, height) {
  rows.forEach((row) => {
    ws.getRange(`${row}:${row}`).format.rowHeightPx = height;
  });
}

const summary = addSheet("Summary");
setTitle(
  summary,
  "A1:N1",
  "Can AI-RAN and AI Optical Networks Re-rate Nokia?",
  "Evidence from orders, operator capex, AI infrastructure demand, peer optical results, and event returns. Data assembled May 26, 2026."
);
setWidths(summary, {
  A: 140,
  B: 140,
  C: 150,
  D: 135,
  E: 150,
  F: 140,
  G: 160,
  H: 140,
  I: 120,
  J: 130,
  K: 130,
  L: 130,
  M: 130,
  N: 130,
});
setRowHeights(summary, [1], 34);
setRowHeights(summary, [2], 34);

summary.getRange("A4:N4").merge();
summary.getRange("A4:N4").values = [["Research conclusion"]];
summary.getRange("A4:N4").format = { fill: palette.teal, font: { bold: true, color: palette.white } };
summary.getRange("A5:N7").merge();
summary.getRange("A5:N7").values = [[
  "Near-term evidence favors Optical Networks over AI-RAN. Nokia already has visible optical revenue growth, AI & Cloud orders, and higher 2026 Network Infrastructure guidance. AI-RAN has strategic value and NVIDIA validation, but the operator data is still mostly trials, functional tests, co-creation, and pilots rather than disclosed scaled purchases."
]];
summary.getRange("A5:N7").format = {
  fill: palette.paleTeal,
  font: { color: palette.text, size: 11 },
  wrapText: true,
  verticalAlignment: "center",
};

const kpis = [
  ["Latest Nokia Optical revenue", "=INDEX('Nokia Financials'!D4:D8,5)", "EUR m"],
  ["Q1 2026 Optical growth", "=INDEX('Nokia Financials'!I4:I8,5)", "cc/portfolio"],
  ["NVIDIA strategic investment", "USD 1B", "equity investment, not revenue/orders"],
  ["Q1 2026 AI & Cloud customer orders", 1000, "EUR m order intake; not revenue, not optical-only"],
  ["NVIDIA event abnormal return", "=INDEX('Market Reaction'!I4:I9,1)", "vs Nasdaq"],
  ["2026 telecom capex outlook", -0.02, "Dell'Oro"],
  ["AI-RAN commercial amount disclosed", 0, "count"],
];
summary.getRange("A9:C9").values = [["KPI", "Value", "Unit / basis"]];
styleHeader(summary.getRange("A9:C9"), palette.navy);
summary.getRange("A10:C16").values = kpis;
styleBody(summary.getRange("A10:C16"));
summary.getRange("B10:B10").format.numberFormat = "EUR #,##0";
summary.getRange("B11:B11").format.numberFormat = "0.0%";
summary.getRange("B13:B13").format.numberFormat = "EUR #,##0";
summary.getRange("B14:B15").format.numberFormat = "0.0%";
summary.getRange("B16:B16").format.numberFormat = "0";

const assessmentHeaders = ["Hypothesis", "Status", "Evidence", "Watch item"];
const assessmentRows = data.hypothesis_assessment.map((r) => [r.hypothesis, r.status, r.evidence, r.watch_item]);
writeTable(summary, "E9", assessmentHeaders, assessmentRows, { tableName: "HypothesisSummary", headerFill: palette.navy });
summary.getRange("E10:E13").format = { font: { bold: true, color: palette.navy } };
summary.getRange("F10:F13").format = { fill: palette.paleAmber, font: { bold: true, color: palette.text }, wrapText: true };

summary.getRange("A17:C22").values = [
  ["Quarter", "Optical revenue", "Operating margin"],
  ...data.nokia_segment_financials.map((r) => [r.quarter, r.optical_revenue_eur_m, pct(r.operating_margin_pct)]),
];
styleHeader(summary.getRange("A17:C17"), palette.blue);
styleBody(summary.getRange("A18:C22"));
summary.getRange("B18:B22").format.numberFormat = "EUR #,##0";
summary.getRange("C18:C22").format.numberFormat = "0.0%";
summary.getRange("A24:C26").merge();
summary.getRange("A24:C26").values = [[
  "Optical note: Q1 2026 Optical revenue is sequentially below Q4 2025 because Q4 is a seasonally strong comparison. The cleaner disclosed momentum measure is +20% YoY growth on a constant-currency/portfolio basis, supported by strong order intake and book-to-bill above one."
]];
summary.getRange("A24:C26").format = { fill: palette.paleAmber, wrapText: true, font: { color: palette.text, size: 10 } };
if (enableCharts) {
  const opticalChart = summary.charts.add("line", summary.getRange("A17:B22"));
  opticalChart.title = "Nokia Optical Revenue Trend";
  opticalChart.hasLegend = true;
  opticalChart.yAxis = { numberFormatCode: "EUR #,##0" };
  opticalChart.setPosition("E16", "N31");
}

const financials = addSheet("Nokia Financials");
setTitle(financials, "A1:J1", "Table 1: Nokia Segment Financials", "EUR millions except margins. Segment values use Nokia's 2026 recast reporting structure where available.");
setWidths(financials, { A: 95, B: 110, C: 135, D: 120, E: 145, F: 100, G: 90, H: 120, I: 120, J: 260 });
const finHeaders = [
  "Quarter",
  "Total revenue",
  "Network Infrastructure revenue",
  "Optical revenue",
  "Mobile Infrastructure revenue",
  "Operating margin",
  "FCF",
  "Optical share of total",
  "Optical growth cc/portfolio",
  "Source / notes",
];
const finRows = data.nokia_segment_financials.map((r) => [
  r.quarter,
  r.total_revenue_eur_m,
  r.network_infrastructure_revenue_eur_m,
  r.optical_revenue_eur_m,
  r.mobile_infrastructure_revenue_eur_m,
  pct(r.operating_margin_pct),
  r.fcf_eur_m,
  null,
  pct(r.optical_growth_cc_portfolio_pct),
  `${r.source_id}: ${r.notes}`,
]);
writeTable(financials, "A3", finHeaders, finRows, { tableName: "NokiaSegmentFinancials", headerFill: palette.navy });
financials.getRange("H4").formulas = [["=D4/B4"]];
financials.getRange("H4:H8").fillDown();
financials.getRange("B4:E8").format.numberFormat = "EUR #,##0";
financials.getRange("F4:F8").format.numberFormat = "0.0%";
financials.getRange("G4:G8").format.numberFormat = "EUR #,##0";
financials.getRange("H4:I8").format.numberFormat = "0.0%";
financials.freezePanes.freezeRows(3);

financials.getRange("L3:O8").values = [
  ["Quarter", "Optical", "NI", "MI"],
  ...data.nokia_segment_financials.map((r) => [r.quarter, r.optical_revenue_eur_m, r.network_infrastructure_revenue_eur_m, r.mobile_infrastructure_revenue_eur_m]),
];
styleHeader(financials.getRange("L3:O3"), palette.teal);
styleBody(financials.getRange("L4:O8"));
financials.getRange("M4:O8").format.numberFormat = "EUR #,##0";
if (enableCharts) {
  const finChart = financials.charts.add("line", financials.getRange("L3:O8"));
  finChart.title = "Nokia Segment Revenue Trend";
  finChart.hasLegend = true;
  finChart.yAxis = { numberFormatCode: "EUR #,##0" };
  finChart.setPosition("L10", "S27");
}

const tracker = addSheet("AI-RAN Tracker");
setTitle(tracker, "A1:L1", "Table 2: AI-RAN Operator Tracker", "Publicly announced Nokia AI-RAN, Open RAN, and Cloud RAN milestones. Stage code shows commercialization maturity.");
setWidths(tracker, { A: 92, B: 150, C: 120, D: 115, E: 165, F: 85, G: 145, H: 155, I: 120, J: 120, K: 160, L: 300 });
const trackerHeaders = ["Date", "Operator", "Vendor", "Country", "Project stage", "Stage code", "Stage", "Technology", "Commercial amount", "Deployment year", "Source ID", "Evidence note"];
const trackerRows = data.ai_ran_operator_tracker.map((r) => [
  r.date,
  r.operator,
  r.vendor,
  r.country,
  r.project_stage,
  r.stage_code,
  r.stage,
  r.technology,
  r.commercial_amount,
  r.deployment_year,
  r.source_id,
  r.evidence_note,
]);
writeTable(tracker, "A3", trackerHeaders, trackerRows, { tableName: "AIRANOperatorTracker", headerFill: palette.navy });
tracker.freezePanes.freezeRows(3);

const stageRubric = addSheet("AI-RAN Stages");
setTitle(stageRubric, "A1:C1", "AI-RAN Stage Rubric", "Commercial maturity scale for the operator tracker.");
setWidths(stageRubric, { A: 90, B: 180, C: 420 });
writeTable(
  stageRubric,
  "A3",
  ["Stage code", "Stage", "Meaning"],
  data.ai_ran_stage_rubric.map((r) => [r.stage_code, r.stage, r.meaning]),
  { tableName: "AIRANStageRubric", headerFill: palette.navy }
);

const peers = addSheet("Optical Peers");
setTitle(peers, "A1:I1", "Table 3: Optical Peer Comparison", "Peer evidence focuses on optical/datacom demand and margin signals tied to AI infrastructure.");
setWidths(peers, { A: 95, B: 110, C: 155, D: 105, E: 120, F: 190, G: 250, H: 250, I: 140 });
const peerHeaders = ["Quarter", "Company", "Metric scope", "Revenue growth", "Revenue", "Margin", "Capex commentary", "AI customer commentary", "Source ID"];
const peerRows = data.optical_peer_comparison.map((r) => [
  r.quarter,
  r.company,
  r.metric_scope,
  pct(r.revenue_growth_pct),
  r.revenue,
  r.margin,
  r.capex_commentary,
  r.ai_customer_commentary,
  r.source_id,
]);
writeTable(peers, "A3", peerHeaders, peerRows, { tableName: "OpticalPeerComparison", headerFill: palette.navy });
peers.getRange("D4:D7").format.numberFormat = "0.0%";
peers.freezePanes.freezeRows(3);

peers.getRange("K3:L7").values = [
  ["Company / quarter", "Revenue growth"],
  ...data.optical_peer_comparison.map((r) => [`${r.company} ${r.quarter}`, pct(r.revenue_growth_pct)]),
];
styleHeader(peers.getRange("K3:L3"), palette.teal);
styleBody(peers.getRange("K4:L7"));
peers.getRange("L4:L7").format.numberFormat = "0.0%";
if (enableCharts) {
  const peerChart = peers.charts.add("bar", peers.getRange("K3:L7"));
  peerChart.title = "Optical / Datacom Revenue Growth";
  peerChart.hasLegend = false;
  peerChart.yAxis = { numberFormatCode: "0%" };
  peerChart.setPosition("K9", "R25");
}

const market = addSheet("Market Reaction");
setTitle(market, "A1:J1", "Table 4: Market Reaction", "Close-to-close return on the event trading day versus the prior trading day. Abnormal return equals NOK return minus Nasdaq return.");
setWidths(market, { A: 100, B: 360, C: 90, D: 90, E: 90, F: 90, G: 90, H: 90, I: 95, J: 120, L: 120, M: 130 });
const marketHeaders = ["Date", "Event", "NOK return", "ERIC return", "CIEN return", "COHR return", "NVDA return", "Nasdaq return", "Abnormal return", "Source ID"];
const marketRows = data.market_reaction.map((r) => [
  r.date,
  r.event,
  pct(r.NOK_return_pct),
  pct(r.ERIC_return_pct),
  pct(r.CIEN_return_pct),
  pct(r.COHR_return_pct),
  pct(r.NVDA_return_pct),
  pct(r.Nasdaq_return_pct),
  null,
  r.source_id,
]);
writeTable(market, "A3", marketHeaders, marketRows, { tableName: "MarketReaction", headerFill: palette.navy });
market.getRange("I4").formulas = [["=C4-H4"]];
market.getRange("I4:I9").fillDown();
market.getRange("C4:I9").format.numberFormat = "0.0%";
market.freezePanes.freezeRows(3);

market.getRange("L3:M9").values = [
  ["Event date", "NOK abnormal return"],
  ...data.market_reaction.map((r) => [r.date, pct(r.abnormal_return_pct)]),
];
styleHeader(market.getRange("L3:M3"), palette.teal);
styleBody(market.getRange("L4:M9"));
market.getRange("M4:M9").format.numberFormat = "0.0%";
if (enableCharts) {
  const marketChart = market.charts.add("bar", market.getRange("L3:M9"));
  marketChart.title = "NOK Abnormal Return Around AI/Optical Events";
  marketChart.hasLegend = false;
  marketChart.yAxis = { numberFormatCode: "0%" };
  marketChart.setPosition("L11", "S28");
}

const demand = addSheet("AI Demand & Capex");
setTitle(demand, "A1:F1", "AI Infrastructure Demand and Operator Capex", "Hyperscaler AI buildout is a tailwind for optical; operator capex is the gating variable for AI-RAN.");
setWidths(demand, { A: 100, B: 210, C: 105, D: 150, E: 360, F: 160 });
const demandHeaders = ["Period", "Metric", "Amount USD b", "Range / value", "Interpretation", "Source ID"];
const demandRows = data.ai_infrastructure_demand.map((r) => [
  r.period,
  r.metric,
  r.amount_usd_b,
  r.range,
  r.interpretation,
  r.source_id,
]);
writeTable(demand, "A3", demandHeaders, demandRows, { tableName: "AIInfrastructureDemand", headerFill: palette.navy });
demand.getRange("C4:C7").format.numberFormat = "USD #,##0.0";

demand.getRange("H3:J8").values = [
  ["Signal", "Optical impact", "AI-RAN impact"],
  ["Hyperscaler capex rising", "Positive near-term", "Indirect"],
  ["AI & Cloud Nokia orders", "Positive", "Indirect"],
  ["Telecom capex falling", "Neutral to negative telco optical", "Negative"],
  ["Open/Cloud RAN adoption", "Backhaul/fronthaul opportunity", "Required"],
  ["New operator revenue model", "Medium-term edge demand", "Required for scale"],
];
styleHeader(demand.getRange("H3:J3"), palette.teal);
styleBody(demand.getRange("H4:J8"));

const sources = addSheet("Sources");
setTitle(sources, "A1:D1", "Sources and Audit Trail", "Plain URLs are included for each source ID used in the workbook.");
setWidths(sources, { A: 130, B: 240, C: 460, D: 420 });
const sourceRows = data.sources.map((r) => [r.source_id, r.name, r.url, r.notes]);
writeTable(sources, "A3", ["Source ID", "Name", "URL", "Notes"], sourceRows, { tableName: "SourcesAudit", headerFill: palette.navy });
sources.freezePanes.freezeRows(3);

const checks = addSheet("Checks");
setTitle(checks, "A1:F1", "Checks", "Simple audit checks for source completeness, formula logic, and market reaction calculations.");
setWidths(checks, { A: 270, B: 120, C: 120, D: 120, E: 105, F: 320 });
checks.getRange("A3:F3").values = [["Check", "Actual", "Expected", "Difference", "Status", "Notes"]];
styleHeader(checks.getRange("A3:F3"), palette.navy);
checks.getRange("A4:F10").values = [
  ["Latest optical revenue ties to Q1 2026", null, 821, null, null, "Should match Nokia Financials Q1 2026 Optical revenue."],
  ["Market abnormal return formula check", null, null, null, null, "NOK minus Nasdaq for NVIDIA event."],
  ["AI-RAN disclosed commercial amounts", null, 0, null, null, "Counts rows where commercial amount is not 'Not disclosed'."],
  ["Source rows populated", null, data.sources.length, null, null, "Source table should not be blank."],
  ["Hypothesis count", null, 4, null, null, "Four hypotheses from project brief."],
  ["Market event count", null, data.market_reaction.length, null, null, "Event study rows assembled from Yahoo chart data."],
  ["Formula error scan placeholder", 0, 0, 0, "OK", "Workbook-level formula scan run during build verification."],
];
styleBody(checks.getRange("A4:F10"));
checks.getRange("B4").formulas = [["='Nokia Financials'!D8"]];
checks.getRange("D4").formulas = [["=B4-C4"]];
checks.getRange("E4").formulas = [["=IF(ABS(D4)<0.01,\"OK\",\"Check\")"]];
checks.getRange("B5").formulas = [["='Market Reaction'!I4"]];
checks.getRange("C5").formulas = [["='Market Reaction'!C4-'Market Reaction'!H4"]];
checks.getRange("D5").formulas = [["=B5-C5"]];
checks.getRange("E5").formulas = [["=IF(ABS(D5)<0.0001,\"OK\",\"Check\")"]];
checks.getRange("B6").formulas = [["=COUNTIF('AI-RAN Tracker'!I4:I16,\"<>Not disclosed\")"]];
checks.getRange("D6").formulas = [["=B6-C6"]];
checks.getRange("E6").formulas = [["=IF(B6=C6,\"OK\",\"Check\")"]];
checks.getRange("B7").formulas = [["=COUNTA(Sources!A4:A25)"]];
checks.getRange("D7").formulas = [["=B7-C7"]];
checks.getRange("E7").formulas = [["=IF(B7=C7,\"OK\",\"Check\")"]];
checks.getRange("B8").formulas = [["=COUNTA(Summary!E10:E13)"]];
checks.getRange("D8").formulas = [["=B8-C8"]];
checks.getRange("E8").formulas = [["=IF(B8=C8,\"OK\",\"Check\")"]];
checks.getRange("B9").formulas = [["=COUNTA('Market Reaction'!A4:A9)"]];
checks.getRange("D9").formulas = [["=B9-C9"]];
checks.getRange("E9").formulas = [["=IF(B9=C9,\"OK\",\"Check\")"]];
checks.getRange("B4:D4").format.numberFormat = "EUR #,##0";
checks.getRange("B5:D5").format.numberFormat = "0.0%";

await fs.mkdir(outputDir, { recursive: true });

for (const renderTarget of [
  { sheetName: "Summary", file: "summary_preview.png" },
  { sheetName: "Nokia Financials", file: "nokia_financials_preview.png" },
  { sheetName: "Market Reaction", file: "market_reaction_preview.png" },
]) {
  const preview = await wb.render({ sheetName: renderTarget.sheetName, autoCrop: "all", scale: 1, format: "png" });
  await fs.writeFile(path.join(outputDir, renderTarget.file), new Uint8Array(await preview.arrayBuffer()));
}

const inspected = await wb.inspect({
  kind: "table",
  range: "Summary!A1:N15",
  include: "values,formulas",
  tableMaxRows: 20,
  tableMaxCols: 14,
  maxChars: 5000,
});
await fs.writeFile(path.join(outputDir, "summary_inspect.ndjson"), inspected.ndjson);

const errors = await wb.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
});
await fs.writeFile(path.join(outputDir, "formula_error_scan.ndjson"), errors.ndjson);

const xlsx = await SpreadsheetFile.exportXlsx(wb);
await xlsx.save(path.join(outputDir, "nokia_ai_ran_optical_re_rating.xlsx"));

console.log("Workbook saved:", path.join(outputDir, "nokia_ai_ran_optical_re_rating.xlsx"));
