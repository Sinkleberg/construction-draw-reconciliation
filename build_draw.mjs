import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const here = path.dirname(fileURLToPath(import.meta.url));
const target = path.join(here, "outputs", "construction-draw");
const qa = path.join(here, ".qa");
const money = '"$"#,##0.00;("$"#,##0.00);"$"0.00';
const pale = "#E7F1F3";
const ink = "#142C43";
const muted = "#4B6174";
const rule = "#C7D8DF";
const input = "#FFF4D7";
const sourceStyle = { fill: "#F0F5FA", font: { color: "#244767" } };
const warning = { fill: "#FCE8E6", font: { bold: true, color: "#852C2B" } };
const workbook = Workbook.create({ defaultFont: "Helvetica Neue" });
const draw = workbook.worksheets.add("Draw");
const schedule = workbook.worksheets.add("Schedule");
const invoices = workbook.worksheets.add("Invoices");
const allocation = workbook.worksheets.add("Allocation");
const checks = workbook.worksheets.add("Checks");

const json = async (file) => JSON.parse((await fs.readFile(file, "utf8")).replace(/^\uFEFF/, ""));
const fixture = await json(path.join(here, "fixture.json"));
const control = await json(path.join(qa, "pdf-controls.json"));
const { project, project_name: projectName, march, april, documents } = fixture;

const value = (sheet, address, data) => { sheet.getRange(address).values = [[data]]; };
const fx = (sheet, address, formula) => { sheet.getRange(address).formulas = [[formula]]; };
const date = (iso) => Date.parse(iso) / 86400000 + 25569;
const dollars = (cents) => cents / 100;
const matches = (range, entry) => `--(${range}=${entry})`;
const approvedExactlyOnce = (entry) => `SUMPRODUCT(${matches("Schedule!$B$7:$B$9", entry)})=1`;

function frame(sheet, title, widths, last, rows) {
  const area = sheet.getRange(`A1:${last}${rows}`);
  area.format.font = { name: "Helvetica Neue", size: 10, color: ink };
  area.format.rowHeight = 18;
  area.format.verticalAlignment = "center";
  sheet.showGridLines = false;
  sheet.getRange(`A1:A${rows}`).format.columnWidth = 2;
  for (const [index, width] of widths.entries()) {
    sheet.getRangeByIndexes(0, index + 1, rows, 1).format.columnWidthPx = width;
  }
  value(sheet, "B2", title);
  const heading = sheet.getRange(`B2:${last}2`);
  heading.format.rowHeight = 24;
  heading.format.borders = { bottom: { style: "thin", color: rule } };
  sheet.getRange("B2").format.font = { bold: true, size: 14 };
  value(sheet, "B3", sheet.name);
  sheet.getRange("B3").format.font.color = muted;
  sheet.getRange(`A4:${last}4`).format.rowHeight = 8;
}

function note(sheet, row, text) {
  value(sheet, `B${row}`, text);
  sheet.getRange(`B${row}`).format.font = { italic: true, color: muted };
}

function header(sheet, row, last, labels) {
  const range = sheet.getRange(`B${row}:${last}${row}`);
  range.values = [labels];
  range.format.fill = pale;
  range.format.font = { bold: true, color: ink };
  range.format.horizontalAlignment = "center";
  range.format.wrapText = true;
  range.format.rowHeight = 26;
}

function moneyCells(sheet, ...addresses) {
  for (const address of addresses) {
    const range = sheet.getRange(address);
    range.setNumberFormat(money);
    range.format.horizontalAlignment = "right";
  }
}

function totalRow(sheet, address) {
  const range = sheet.getRange(address);
  range.format.fill = pale;
  range.format.font.bold = true;
  range.format.borders = { top: { style: "thin", color: rule } };
}

function flag(sheet, address, formula) {
  sheet.getRange(address).conditionalFormats.addCustom(formula, warning);
}

frame(draw, "Construction draw package", [104, 132, 112, 100, 110, 124, 116, 114, 113], "J", 19);
note(draw, 5, `${projectName} / ${project} / USD / Fictional example`);
header(draw, 6, "F", ["Intake month", "Source net", "Held net", "Draw requested", "Source pages"]);
for (const [index, period] of [march, april].entries()) {
  const row = 7 + index;
  value(draw, `B${row}`, date(`${period}-01`));
  for (const [destination, column] of [["C", "G"], ["D", "I"], ["E", "H"]]) {
    fx(draw, `${destination}${row}`, `=ROUND(SUMPRODUCT(${matches("Allocation!$D$7:$D$15", `$B${row}`)},Allocation!$${column}$7:$${column}$15),2)`);
  }
  fx(draw, `F${row}`, `=SUMPRODUCT(${matches("Allocation!$D$7:$D$15", `$B${row}`)})`);
}
draw.getRange("B7:B8").setNumberFormat("mmm yyyy");
value(draw, "B9", "Two-month total");
for (const col of "CDEF") fx(draw, `${col}9`, `=SUM(${col}7:${col}8)`);
totalRow(draw, "B9:F9");
moneyCells(draw, "C7:E9");
draw.getRange("F7:F9").setNumberFormat("0");

header(draw, 11, "J", ["Cost code", "Work package", "Prior draw", "March ceiling", "April draw", "Draw to date",
  "April ceiling", "April headroom", "Ceiling check"]);
for (const [index] of fixture.schedule.entries()) {
  const row = 12 + index;
  const ceilingRow = 7 + index;
  fx(draw, `B${row}`, `=Schedule!B${ceilingRow}`);
  fx(draw, `C${row}`, `=Schedule!C${ceilingRow}`);
  for (const [col, period] of [["D", 7], ["F", 8]]) {
    fx(draw, `${col}${row}`, `=ROUND(SUMPRODUCT(${matches("Allocation!$C$7:$C$15", `$B${row}`)},${matches("Allocation!$D$7:$D$15", `$B$${period}`)},Allocation!$H$7:$H$15),2)`);
  }
  fx(draw, `E${row}`, `=IF(Schedule!D${ceilingRow}="","",Schedule!D${ceilingRow})`);
  fx(draw, `G${row}`, `=ROUND(SUM(D${row},F${row}),2)`);
  fx(draw, `H${row}`, `=IF(Schedule!E${ceilingRow}="","",Schedule!E${ceilingRow})`);
  fx(draw, `I${row}`, `=IF(H${row}="","",ROUND(H${row}-G${row},2))`);
  fx(draw, `J${row}`, `=IF(COUNT(E${row},H${row})<2,"Approval missing",IF(OR(D${row}>E${row},G${row}>H${row}),"Over limit","Within limits"))`);
}
value(draw, "B15", "Total");
for (const col of "DFG") fx(draw, `${col}15`, `=SUM(${col}12:${col}14)`);
for (const col of "EHI") fx(draw, `${col}15`, `=IF(COUNT(${col}12:${col}14)<3,"",SUM(${col}12:${col}14))`);
moneyCells(draw, "D12:I15");
totalRow(draw, "B15:J15");
flag(draw, "J12:J14", '=J12<>"Within limits"');
note(draw, 17, "The April ceiling applies to the March draw plus the April request, by cost code.");
note(draw, 18, "Held documents stay in the source net. Review Allocation and Checks before issuing the draw.");

frame(schedule, "Approved draw ceilings", [118, 168, 140, 140], "E", 13);
note(schedule, 5, "Source: approved-schedule.pdf, page 1 (USD)");
header(schedule, 6, "E", ["Cost code", "Work package", "March 2026", "April 2026"]);
schedule.getRange("B7:E9").values = fixture.schedule.map(([code, work, old, recent]) => [code, work, dollars(old), dollars(recent)]);
schedule.getRange("B7:E9").format = sourceStyle;
moneyCells(schedule, "D7:E10");
value(schedule, "B10", "Total");
for (const col of "DE") fx(schedule, `${col}10`, `=IF(COUNT(${col}7:${col}9)<3,"",SUM(${col}7:${col}9))`);
totalRow(schedule, "B10:E10");
value(schedule, "B12", "Project code");
value(schedule, "C12", project);

frame(invoices, "Invoice packet register", [85, 106, 106, 106, 182, 116, 104, 112, 236], "J", 17);
note(invoices, 5, "Source: invoice-packet.pdf. Page numbers follow the original packet order.");
header(invoices, 6, "J", ["PDF page", "Intake month", "Invoice date", "Project code", "Vendor", "Invoice ID",
  "Source code", "Signed USD", "Source description"]);
invoices.getRange("B7:J15").values = documents.map(([period, issued, vendor, id, code, signed, detail], i) =>
  [i + 1, date(`${period}-01`), date(issued), project, vendor, id, code || null, dollars(signed), detail]);
invoices.getRange("B7:J15").format = sourceStyle;
invoices.getRange("C7:C15").setNumberFormat("mmm yyyy");
invoices.getRange("D7:D15").setNumberFormat("mm/dd/yy");
moneyCells(invoices, "I7:I15");
invoices.freezePanes.freezeRows(6);

frame(allocation, "Draw allocations and holds", [90, 120, 120, 116, 165, 112, 112, 112], "I", 19);
note(allocation, 5, "Charge code is the proposed allocation. Held rows contribute $0.00 to the draw.");
header(allocation, 6, "I", ["PDF page", "Charge code", "Intake month", "Invoice ID", "Disposition", "Signed USD",
  "Draw USD", "Held USD"]);
for (const [index, document] of documents.entries()) {
  const row = index + 7;
  fx(allocation, `B${row}`, `=Invoices!B${row}`);
  value(allocation, `C${row}`, document[4] || null);
  fx(allocation, `D${row}`, `=Invoices!C${row}`);
  fx(allocation, `E${row}`, `=Invoices!G${row}`);
  fx(allocation, `G${row}`, `=IF(COUNT(Invoices!I${row})=1,Invoices!I${row},"")`);
  const keyMatches = [..."EFG"].map((col) => matches(`Invoices!$${col}$7:$${col}${row}`, `Invoices!${col}${row}`));
  const duplicate = `SUMPRODUCT(${keyMatches.join(",")})>1`;
  const sourceApproved = approvedExactlyOnce(`Invoices!H${row}`);
  const chargeApproved = approvedExactlyOnce(`C${row}`);
  fx(allocation, `F${row}`, `=IF(OR(Invoices!F${row}="",Invoices!G${row}="",COUNT(Invoices!I${row})<>1),"Source incomplete",IF(Invoices!E${row}<>Schedule!$C$12,"Wrong project",IF(${duplicate},"Repeat invoice",IF(Invoices!H${row}="","Missing source code",IF(NOT(${sourceApproved}),"Unknown source code",IF(OR(C${row}="",NOT(${chargeApproved})),"Invalid charge code","Include"))))))`);
  fx(allocation, `H${row}`, `=IF(F${row}="Include",G${row},0)`);
  fx(allocation, `I${row}`, `=IF(G${row}="","",G${row}-H${row})`);
}
allocation.getRange("C7:C15").format.fill = input;
allocation.getRange("C7:C15").setNumberFormat("@");
allocation.getRange("D7:D15").setNumberFormat("mmm yyyy");
moneyCells(allocation, "G7:I15");
flag(allocation, "F7:F15", '=F7<>"Include"');
note(allocation, 17, "Repeat key is project, vendor and invoice ID. The earliest packet occurrence stays eligible.");
allocation.freezePanes.freezeRows(6);

frame(checks, "Draw reconciliation", [104, 126, 113, 126, 110, 112, 122, 121], "I", 28);
note(checks, 5, "Control amounts come from a separate read of the PDF packet. Dollar variances are draw less PDF.");
header(checks, 6, "H", ["Intake month", "PDF net", "Net variance", "PDF held", "Held variance", "Draw variance", "Period check"]);
for (const [index, month] of [march, april].entries()) {
  const row = 7 + index;
  const summary = control.periods[month];
  value(checks, `B${row}`, date(`${month}-01`));
  value(checks, `C${row}`, dollars(summary.received));
  fx(checks, `D${row}`, `=ROUND(Draw!C${row}-C${row},2)`);
  value(checks, `E${row}`, dollars(summary.held));
  fx(checks, `F${row}`, `=ROUND(Draw!D${row}-E${row},2)`);
  fx(checks, `G${row}`, `=ROUND(Draw!E${row}-(C${row}-E${row}),2)`);
  fx(checks, `H${row}`, `=IF(AND(D${row}=0,F${row}=0,G${row}=0),"Match","Review")`);
}
checks.getRange("B7:B8").setNumberFormat("mmm yyyy");
moneyCells(checks, "C7:G8");
flag(checks, "H7:H8", '=H7="Review"');

header(checks, 11, "I", ["Cost code", "PDF March", "Draw March", "March variance", "PDF April", "Draw April", "April variance", "Code check"]);
for (const [index, [code, [old, recent]]] of Object.entries(control.codes).entries()) {
  const row = index + 12;
  value(checks, `B${row}`, code);
  value(checks, `C${row}`, dollars(old));
  value(checks, `F${row}`, dollars(recent));
  fx(checks, `D${row}`, `=Draw!D${row}`);
  fx(checks, `E${row}`, `=ROUND(D${row}-C${row},2)`);
  fx(checks, `G${row}`, `=Draw!F${row}`);
  fx(checks, `H${row}`, `=ROUND(G${row}-F${row},2)`);
  fx(checks, `I${row}`, `=IF(AND(E${row}=0,H${row}=0),"Match","Review")`);
}
moneyCells(checks, "C12:H14");
flag(checks, "I12:I14", '=I12="Review"');

header(checks, 18, "I", ["PDF page", "PDF invoice", "PDF disposition", "PDF code", "Charge code", "PDF signed USD", "Draw USD", "Page check"]);
for (const record of control.records) {
  const row = 18 + record.page;
  const line = 6 + record.page;
  checks.getRange(`B${row}:E${row}`).values = [[record.page, record.invoice, record.status, record.code || null]];
  value(checks, `G${row}`, dollars(record.signed));
  fx(checks, `F${row}`, `=IF(Allocation!C${line}="","",Allocation!C${line})`);
  fx(checks, `H${row}`, `=Allocation!H${line}`);
  fx(checks, `I${row}`, `=IF(AND(B${row}=Allocation!B${line},C${row}=Allocation!E${line},D${row}=Allocation!F${line},IF(E${row}="","",E${row})=F${row},ROUND(G${row}-Allocation!G${line},2)=0,H${row}=IF(D${row}="Include",G${row},0)),"Match","Review")`);
}
moneyCells(checks, "G19:H27");
flag(checks, "I19:I27", '=I19="Review"');

for (const [sheet, ranges] of [
  [draw, ["B7:B8", "F7:F9", "J12:J14"]],
  [invoices, ["B7:E15", "G7:H15"]],
  [allocation, ["B7:E15"]],
  [checks, ["B7:B8", "H7:H8", "I12:I14", "B19:C27", "I19:I27"]],
]) {
  for (const range of ranges) sheet.getRange(range).format.horizontalAlignment = "center";
}

const audit = (sheet, address) => sheet.getRange(address).values[0][0];
function assertValue(book, tab, address, expected) {
  const actual = audit(book.worksheets.getItem(tab), address);
  if (actual !== expected) throw new Error(`${tab}!${address}: expected ${expected}, got ${actual}`);
}

async function render(book, sheetName, range, file) {
  const blob = await book.render({ sheetName, range, scale: 1, format: "png" });
  await fs.writeFile(path.join(qa, file), new Uint8Array(await blob.arrayBuffer()));
}

await fs.mkdir(target, { recursive: true });
workbook.recalculate();
assertValue(workbook, "Draw", "E9", 9125);
assertValue(workbook, "Checks", "I27", "Match");
const output = path.join(target, "willow-annex-draw.xlsx");
const staged = path.join(qa, "willow-annex-draw.xlsx");
await (await SpreadsheetFile.exportXlsx(workbook)).save(staged);
await fs.copyFile(staged, output);
const reopened = await SpreadsheetFile.importXlsx(await FileBlob.load(output));
reopened.recalculate();
for (const [tab, address, want] of [
  ["Draw", "E7", 4030.25], ["Draw", "E8", 5094.75], ["Draw", "D8", 1685],
  ["Draw", "G15", 9125], ["Draw", "I15", 1175], ["Allocation", "F14", "Repeat invoice"],
  ["Allocation", "F15", "Missing source code"], ["Checks", "I22", "Match"], ["Checks", "I27", "Match"],
]) assertValue(reopened, tab, address, want);
for (const [tab, range, file] of [
  ["Draw", "A1:J19", "draw.png"], ["Schedule", "A1:E13", "schedule.png"], ["Invoices", "A1:J17", "invoices.png"],
  ["Allocation", "A1:I18", "allocation.png"], ["Checks", "A1:I28", "checks.png"],
]) await render(reopened, tab, range, file);

const finding = await reopened.inspect({ kind: "match", searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!",
  options: { useRegex: true, maxResults: 30 }, summary: "Saved workbook formula error scan" });
await fs.writeFile(path.join(qa, "formula-scan.ndjson"), finding.ndjson + "\n");
for (const [tab, span] of [["Draw", "A6:J15"], ["Allocation", "B6:I15"], ["Checks", "B6:I27"]]) {
  const peek = await reopened.inspect({ kind: "table", range: `${tab}!${span}`, include: "values,formulas",
    tableMaxRows: 22, tableMaxCols: 10, maxChars: 11000 });
  await fs.writeFile(path.join(qa, `${tab.toLowerCase()}-cells.ndjson`), peek.ndjson + "\n");
}

// Negative controls run only in the reopened workbook. The delivery is never written again.
const a = reopened.worksheets.getItem("Allocation");
const s = reopened.worksheets.getItem("Schedule");
value(a, "C10", null);
reopened.recalculate();
assertValue(reopened, "Allocation", "F10", "Invalid charge code");
assertValue(reopened, "Draw", "E8", 2790);
value(a, "C10", "03-100");

value(a, "C10", "03-*");
reopened.recalculate();
assertValue(reopened, "Allocation", "F10", "Invalid charge code");
assertValue(reopened, "Allocation", "H10", 0);
assertValue(reopened, "Draw", "E8", 2790);
value(a, "C10", "03-100");

value(s, "E9", null);
reopened.recalculate();
assertValue(reopened, "Draw", "J14", "Approval missing");
assertValue(reopened, "Draw", "I14", "");
value(s, "E9", 2120);
reopened.recalculate();
assertValue(reopened, "Draw", "J14", "Within limits");
assertValue(reopened, "Draw", "I14", 0);
value(s, "E9", 2500);


const capturedInvoices = reopened.worksheets.getItem("Invoices");
value(capturedInvoices, "H10", "03-*");
reopened.recalculate();
assertValue(reopened, "Allocation", "F10", "Unknown source code");
assertValue(reopened, "Allocation", "H10", 0);
assertValue(reopened, "Draw", "E8", 2790);
value(capturedInvoices, "H10", "03-100");

value(capturedInvoices, "G11", "PI-01*");
reopened.recalculate();
assertValue(reopened, "Allocation", "F11", "Include");
assertValue(reopened, "Checks", "I23", "Review");
assertValue(reopened, "Draw", "E8", 5094.75);
value(capturedInvoices, "G11", "PI-0191");

value(capturedInvoices, "I11", 1775.50);
value(capturedInvoices, "I12", -175.50);
reopened.recalculate();
assertValue(reopened, "Draw", "E8", 5094.75);
assertValue(reopened, "Checks", "I13", "Match");
assertValue(reopened, "Checks", "I23", "Review");
assertValue(reopened, "Checks", "I24", "Review");
value(capturedInvoices, "I11", 1785.50);
value(capturedInvoices, "I12", -185.50);

value(a, "C10", "26-050");
value(a, "C13", "03-100");
reopened.recalculate();
for (const [tab, address, want] of [
  ["Draw", "E8", 5094.75], ["Draw", "E9", 9125], ["Draw", "J14", "Over limit"],
  ["Checks", "H8", "Match"], ["Checks", "H12", -1114.75], ["Checks", "H14", 1114.75],
  ["Checks", "I22", "Review"], ["Checks", "I25", "Review"],
]) assertValue(reopened, tab, address, want);
await render(reopened, "Checks", "A10:I15", "checks-swap.png");
await (await SpreadsheetFile.exportXlsx(reopened)).save(path.join(qa, "allocation-swap-control.xlsx"));
console.log(JSON.stringify({ reimport: "pass", missingApproval: "held for review", exactCeiling: "within limits",
  blankChargeCode: "held", wildcardChargeCode: "held", wildcardSourceCode: "held",
  wildcardInvoiceId: "literal", offsettingLineErrors: "detected", equalTotalSwap: "detected", aprilDraw: 5094.75, totalDraw: 9125 }));

