"""Assemble the shareable visual from rendered worksheets and saved check results."""
import json
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
QA = HERE / ".qa"
OUT = HERE / "outputs" / "construction-draw"


def font(size, bold=False):
    try:
        return ImageFont.truetype("segoeuib.ttf" if bold else "segoeui.ttf", size)
    except OSError:
        return ImageFont.load_default(size)


def usd(cents):
    return "$" + f"{cents / 100:,.2f}"


def preview():
    receipt = json.loads((QA / "verification.json").read_text(encoding="utf-8-sig"))
    clean = receipt["clean"]
    swapped = receipt["swapped"]
    summary = Image.open(QA / "draw.png").convert("RGB")
    failed = Image.open(QA / "checks-swap.png").convert("RGB")
    page_width = max(summary.width, failed.width) + 64
    height = summary.height + failed.height + 239
    result = Image.new("RGB", (page_width, height), "#F2F6F8")
    draw = ImageDraw.Draw(result)
    draw.rectangle((0, 0, result.width, 93), fill="#153049")
    draw.text((32, 18), "Construction draw reconciliation", font=font(28, True), fill="white")
    draw.text((32, 59), "Fictional project  /  March–April 2026  /  USD", font=font(17), fill="#C7DCE5")
    draw.text((32, 111), f"Verified draw {usd(clean['total_draw_cents'])}  |  "
                        f"April exceptions held {usd(clean['periods_cents']['2026-04']['held'])}",
              font=font(20, True), fill="#153049")
    result.paste(summary, (32, 144))
    section_y = 144 + summary.height + 14
    pages = " and ".join(map(str, swapped["mismatched_pages"]))
    draw.text((32, section_y), f"Control test  /  Swapped charge codes on PDF pages {pages}",
              font=font(19, True), fill="#852C2B")
    draw.text((32, section_y + 27), f"Draw stayed at {usd(swapped['total_draw_cents'])}. "
              "The cost-code reconciliation flagged both allocations.", font=font(15), fill="#153049")
    result.paste(failed, (32, section_y + 53))
    result.save(OUT / "draw-summary.png", optimize=True)


def local_contacts():
    pdf_names = [f"invoice-{i}.png" for i in range(1, 10)] + ["approved-1.png"]
    tiles = Image.new("RGB", (5 * 252, 2 * 325), "#D6E2E9")
    for index, name in enumerate(pdf_names):
        page = Image.open(QA / name).convert("RGB")
        page.thumbnail((250, 323), Image.Resampling.LANCZOS)
        tiles.paste(page, (index % 5 * 252, index // 5 * 325))
    tiles.save(QA / "pdf-contact.png")

    names = ["schedule", "invoices", "allocation", "checks"]
    tiles = Image.new("RGB", (1224, 772), "#D6E2E9")
    for index, name in enumerate(names):
        sheet = Image.open(QA / f"{name}.png").convert("RGB")
        sheet.thumbnail((606, 379), Image.Resampling.LANCZOS)
        tiles.paste(sheet, (index % 2 * 612, index // 2 * 386))
    tiles.save(QA / "sheets-contact.png")


if __name__ == "__main__":
    import sys

    preview()
    if "--qa" in sys.argv:
        local_contacts()

