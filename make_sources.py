"""Create the original fictional source packet and approved schedule."""
import json
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen.canvas import Canvas

HERE = Path(__file__).resolve().parent
OUT = HERE / "output" / "pdf"
INK = colors.HexColor("#142C43")
TEAL = colors.HexColor("#076C67")
PALE = colors.HexColor("#EDF4F5")
RULE = colors.HexColor("#CFDCE2")
MUTED = colors.HexColor("#4B6174")


def amount(cents):
    sign = "-" if cents < 0 else ""
    return sign + "$" + f"{abs(cents) / 100:,.2f}"


def text(pdf, x, y, value, size=11, color=INK, bold=False):
    pdf.setFillColor(color)
    pdf.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    pdf.drawString(x, y, value)


def frame(pdf, caption, title, page, count):
    text(pdf, 54, 728, caption, 10, TEAL, True)
    text(pdf, 54, 684, title, 24, INK, True)
    pdf.setStrokeColor(RULE)
    pdf.line(54, 658, 558, 658)
    pdf.line(54, 94, 558, 94)
    text(pdf, 54, 77, "Fictional records for a workbook demonstration", 9, MUTED)
    text(pdf, 487, 77, f"Page {page} of {count}", 9, MUTED)


def fields(pdf, pairs, top):
    for index, (label, value) in enumerate(pairs):
        y = top - index * 27
        text(pdf, 54, y, label, 10, MUTED)
        text(pdf, 178, y, value, 11, INK, True)


def produce_documents(data):
    documents = data["documents"]
    pdf = Canvas(str(OUT / "invoice-packet.pdf"), pagesize=letter, invariant=True)
    pdf.setTitle("Willow Annex fixture invoice packet")
    for page, (period, date, vendor, invoice, code, cents, detail) in enumerate(documents, 1):
        kind = "Credit memo" if cents < 0 else "Invoice"
        frame(pdf, "WILLOW ANNEX / SOURCE PACKET", kind, page, len(documents))
        fields(pdf, [
            ("Project code", data["project"]),
            ("Invoice ID", invoice),
            ("Invoice date", date),
            ("Vendor", vendor),
            ("Cost code", code or "[blank]"),
        ], 628)
        pdf.setFillColor(PALE)
        pdf.rect(54, 418, 504, 63, fill=1, stroke=0)
        text(pdf, 68, 457, "Description", 9, MUTED, True)
        text(pdf, 68, 433, detail)
        text(pdf, 388, 378, "Signed amount (USD)", 9, MUTED, True)
        text(pdf, 388, 353, amount(cents), 16, TEAL, True)
        text(pdf, 54, 153, f"Intake month: {period}", 10, MUTED)
        text(pdf, 54, 134, "Intake month identifies the packet batch. It does not change the invoice date.", 9, MUTED)
        pdf.showPage()
    pdf.save()


def produce_schedule(data):
    pdf = Canvas(str(OUT / "approved-schedule.pdf"), pagesize=letter, invariant=True)
    pdf.setTitle("Willow Annex fixture approved-to-date schedule")
    frame(pdf, "WILLOW ANNEX / PROJECT CONTROLS", "Approved-to-date schedule", 1, 1)
    fields(pdf, [("Project code", data["project"]), ("Currency", "USD")], 628)
    pdf.setFillColor(PALE)
    pdf.rect(54, 526, 504, 32, fill=1, stroke=0)
    for x, label in [
        (63, "Cost code"), (158, "Work package"), (325, data["march"]), (442, data["april"]),
    ]:
        text(pdf, x, 538, label, 10, INK, True)
    for index, (code, work, march, april) in enumerate(data["schedule"]):
        y = 504 - index * 28
        for x, value in [(63, code), (158, work), (325, amount(march)), (442, amount(april))]:
            text(pdf, x, y, value)
        pdf.setStrokeColor(RULE)
        pdf.line(54, y - 9, 558, y - 9)
    text(pdf, 54, 376, "Use each cost-code ceiling cumulatively through its stated month.", 10, MUTED)
    pdf.save()


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    fixture = json.loads((HERE / "fixture.json").read_text(encoding="utf-8-sig"))
    produce_documents(fixture)
    produce_schedule(fixture)
