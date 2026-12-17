"""Read source controls from the PDFs and check the saved Excel package.

This script deliberately does not import or read fixture.json or workbook builder logic.
All money comparisons use integer cents. The verifier reads XLSX XML without editing it.
"""
import argparse
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile
import json
import re
import xml.etree.ElementTree as ET

from pypdf import PdfReader

HERE = Path(__file__).resolve().parent
PDF = HERE / "output" / "pdf"
QA = HERE / ".qa"
NORMAL = HERE / "outputs" / "construction-draw" / "willow-annex-draw.xlsx"
NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
MONTHS = ("2026-03", "2026-04")


def require(condition, detail):
    if not condition:
        raise ValueError(detail)


def cents(text):
    return int(Decimal(text.replace("$", "").replace(",", "")) * 100)


def date_serial(iso):
    from datetime import date
    return (date.fromisoformat(iso) - date(1899, 12, 30)).days


def lines(page):
    return [line.strip() for line in page.extract_text().splitlines() if line.strip()]


def fields(page_lines, label):
    require(page_lines.count(label) == 1, f"PDF field not unique: {label}")
    return page_lines[page_lines.index(label) + 1]


def source_controls():
    schedule_pages = PdfReader(PDF / "approved-schedule.pdf").pages
    require(len(schedule_pages) == 1, "Expected one schedule page")
    schedule_text = lines(schedule_pages[0])
    project = fields(schedule_text, "Project code")
    require(fields(schedule_text, "Currency") == "USD", "Schedule currency")
    start = schedule_text.index(MONTHS[1]) + 1
    grid = schedule_text[start:start + 12]
    schedule = {grid[i]: [grid[i + 1], *map(cents, grid[i + 2:i + 4])]
                for i in range(0, 12, 4)}
    require(len(schedule) == 3, "Expected three unique schedule codes")

    invoices = PdfReader(PDF / "invoice-packet.pdf").pages
    require(len(invoices) == 9, "Expected nine document pages")
    records = []
    previous = {}
    periods = defaultdict(Counter)
    codes = {code: [0, 0] for code in schedule}
    for page_number, page in enumerate(invoices, start=1):
        sheet = lines(page)
        require(f"Page {page_number} of 9" in sheet, "Unexpected printed page number")
        month_labels = [line for line in sheet if re.fullmatch(r"Intake month: \d{4}-\d{2}", line)]
        require(len(month_labels) == 1, "Expected one intake month")
        month = month_labels[0].split()[-1]
        require(month in MONTHS, "Out-of-scope intake month")
        invoice = fields(sheet, "Invoice ID")
        date = fields(sheet, "Invoice date")
        vendor = fields(sheet, "Vendor")
        code = fields(sheet, "Cost code")
        code = "" if code == "[blank]" else code
        actual_project = fields(sheet, "Project code")
        require(actual_project == project, f"Wrong project on PDF page {page_number}")
        description = fields(sheet, "Description")
        signed = cents(fields(sheet, "Signed amount (USD)"))
        require(("Credit memo" in sheet) == (signed < 0), f"Credit sign on page {page_number}")
        key = (actual_project, vendor, invoice)
        body = (date, code, signed, description)
        status = "Include"
        if key in previous:
            require(previous[key] == body, f"Conflicting duplicate data on page {page_number}")
            status = "Repeat invoice"
        elif not code:
            status = "Missing source code"
        else:
            require(code in schedule, f"Unapproved source code on page {page_number}")
        previous.setdefault(key, body)
        records.append(dict(page=page_number, project=actual_project, month=month, date=date, vendor=vendor,
                            invoice=invoice, code=code, signed=signed, description=description, status=status))
        periods[month]["received"] += signed
        periods[month]["pages"] += 1
        if status == "Include":
            periods[month]["draw"] += signed
            codes[code][MONTHS.index(month)] += signed
        else:
            periods[month]["held"] += signed

    require(periods[MONTHS[0]] == Counter(received=403025, draw=403025, pages=3),
            "March PDF control totals")
    require(periods[MONTHS[1]] == Counter(received=677975, held=168500, draw=509475, pages=6),
            "April PDF control totals")
    require({row["page"]: row["status"] for row in records if row["status"] != "Include"}
            == {8: "Repeat invoice", 9: "Missing source code"}, "Independent exception control")
    require(codes == {"03-100": [184025, 230475], "09-200": [126000, 160000], "26-050": [93000, 119000]},
            "Independent period and cost-code control")
    return {"project": project, "records": records, "schedule": schedule, "codes": codes,
            "periods": {month: {key: periods[month][key] for key in ("received", "held", "draw", "pages")}
                        for month in MONTHS}}


def workbook_cells(file):
    with ZipFile(file) as archive:
        require(archive.testzip() is None, "Damaged XLSX archive")
        book = ET.fromstring(archive.read("xl/workbook.xml"))
        tabs = [node.attrib["name"] for node in book.findall("s:sheets/s:sheet", NS)]
        require(tabs == ["Draw", "Schedule", "Invoices", "Allocation", "Checks"], f"Unexpected tabs: {tabs}")
        require(all(node.attrib.get("activeTab", "0") == "0"
                    for node in book.findall("s:bookViews/s:workbookView", NS)), "Draw should open first")
        try:
            strings = ["".join(item.itertext()) for item in
                       ET.fromstring(archive.read("xl/sharedStrings.xml")).findall("s:si", NS)]
        except KeyError:
            strings = []
        result = {}
        for index, tab in enumerate(tabs, start=1):
            sheet = ET.fromstring(archive.read(f"xl/worksheets/sheet{index}.xml"))
            require(len(sheet.findall("s:sheetViews/s:sheetView/s:pane", NS)) <= 1,
                    f"Multiple worksheet freeze panes: {tab}")
            require(not sheet.findall(".//s:hyperlinks", NS), f"Unexpected external hyperlinks: {tab}")
            cells = {}
            for cell in sheet.findall("s:sheetData/s:row/s:c", NS):
                address = cell.attrib["r"]
                style = cell.attrib.get("t", "n")
                val = cell.findtext("s:v", default="", namespaces=NS)
                formula = cell.findtext("s:f", default="", namespaces=NS)
                require(style != "e", f"Saved formula error: {tab}!{address} {val}")
                if style == "s":
                    val = strings[int(val)]
                elif style == "inlineStr":
                    val = "".join(cell.find("s:is", NS).itertext())
                elif style == "n" and val:
                    val = Decimal(val)
                if formula:
                    require(val != "" or style == "str", f"Missing result at {tab}!{address}")
                    require("[" not in formula, f"Unexpected workbook reference: {tab}!{address}")
                cells[address] = (val, formula)
            result[tab] = cells
        return result


def compare(file, source, swapped):
    sheets = workbook_cells(file)

    def get(tab, addr, calculated=False):
        value, formula = sheets[tab].get(addr, ("", ""))
        require(not calculated or bool(formula), f"Missing formula in {tab}!{addr}")
        return value

    def expect(tab, address, expected, calculated=False):
        actual = get(tab, address, calculated)
        require(actual == expected, f"{tab}!{address}: expected {expected}, found {actual}")

    def expect_money(tab, addr, expected, calculated=True):
        expect(tab, addr, Decimal(expected) / 100, calculated)

    cap_breaks, allocation_breaks, code_deltas = [], [], {}
    totals = defaultdict(Counter)
    for record in source["records"]:
        page = record["page"]
        row = page + 6
        for col, value in zip("BCDEFGHJ", (
            page, date_serial(record["month"] + "-01"), date_serial(record["date"]), record["project"],
            record["vendor"], record["invoice"], record["code"], record["description"],
        )):
            expect("Invoices", f"{col}{row}", value)
        expect_money("Invoices", f"I{row}", record["signed"], False)
        expect("Allocation", f"B{row}", page, True)
        expect("Allocation", f"D{row}", date_serial(record["month"] + "-01"), True)
        expect("Allocation", f"E{row}", record["invoice"], True)
        expect("Allocation", f"F{row}", record["status"], True)
        applied = record["code"]
        if swapped:
            applied = {4: "26-050", 7: "03-100"}.get(page, applied)
        expect("Allocation", f"C{row}", applied)
        included = record["status"] == "Include"
        expect_money("Allocation", f"H{row}", record["signed"] if included else 0)
        expect_money("Allocation", f"I{row}", record["signed"] if not included else 0)
        if included:
            totals[applied][record["month"]] += record["signed"]
        if applied != record["code"]:
            allocation_breaks.append(page)
        expect("Checks", f"I{page + 18}", "Review" if page in allocation_breaks else "Match", True)

    for row, month in enumerate(MONTHS, start=7):
        for col, field in zip("CDE", ("received", "held", "draw")):
            expect_money("Draw", f"{col}{row}", source["periods"][month][field])
        expect("Draw", f"F{row}", source["periods"][month]["pages"], True)
        expect("Checks", f"H{row}", "Match", True)
    expect_money("Draw", "E9", 912500)
    expect_money("Draw", "D9", 168500)
    expect_money("Draw", "C9", 1081000)
    for i, (code, (work, march_cap, april_cap)) in enumerate(source["schedule"].items()):
        old = totals[code][MONTHS[0]]
        new = totals[code][MONTHS[1]]
        total = old + new
        checks_row = 12 + i
        expect("Draw", f"B{checks_row}", code, True)
        expect("Draw", f"C{checks_row}", work, True)
        for col, value in zip("DEFGHI", (old, march_cap, new, total, april_cap, april_cap - total)):
            expect_money("Draw", f"{col}{checks_row}", value)
        cap_ok = old <= march_cap and total <= april_cap
        expect("Draw", f"J{checks_row}", "Within limits" if cap_ok else "Over limit", True)
        if not cap_ok:
            cap_breaks.append(code)
        expect_money("Schedule", f"D{7+i}", march_cap, False)
        expect_money("Schedule", f"E{7+i}", april_cap, False)
        want_old, want_new = source["codes"][code]
        delta = new - want_new
        expect_money("Checks", f"E{checks_row}", old - want_old)
        expect_money("Checks", f"H{checks_row}", delta)
        expect("Checks", f"I{checks_row}", "Review" if delta != 0 else "Match", True)
        if delta:
            code_deltas[code] = delta
    require(allocation_breaks == ([4, 7] if swapped else []), "Unexpected page mismatch set")
    require(code_deltas == ({"03-100": -111475, "26-050": 111475} if swapped else {}),
            "Unexpected same-total control deltas")
    require(cap_breaks == (["26-050"] if swapped else []), "Unexpected cap breach set")
    return {"status": "detected corruption" if swapped else "pass", "document_pages": len(source["records"]),
            "periods_cents": source["periods"], "total_draw_cents": 912500, "mismatched_pages": allocation_breaks,
            "april_code_deltas_cents": code_deltas, "over_limit_codes": cap_breaks}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--prepare", action="store_true", help="Write controls from saved PDF source pages")
    parser.add_argument("--swapped", type=Path, help="Also check the separately generated same-total test copy")
    args = parser.parse_args()
    source = source_controls()
    if args.prepare:
        QA.mkdir(exist_ok=True)
        (QA / "pdf-controls.json").write_text(json.dumps(source, indent=2) + "\n", encoding="utf-8")
        print("PDF controls prepared from nine invoice pages and one approved schedule page.")
    else:
        report = {"clean": compare(NORMAL, source, False)}
        if args.swapped:
            report["swapped"] = compare(args.swapped, source, True)
        print(json.dumps(report, indent=2))

