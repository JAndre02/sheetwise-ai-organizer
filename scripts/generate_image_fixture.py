"""Recreate the public fictional image fixture with the existing SheetWise UI dependencies."""

import argparse
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from openpyxl import Workbook
from openpyxl.drawing.image import Image as WorkbookImage
from openpyxl.styles import Font
from PIL import Image, ImageDraw, ImageFont


DEFAULT_OUTPUT = Path(__file__).resolve().parents[1] / "samples" / "sheetwise_image_demo.xlsx"
FIXTURE_TIME = datetime(2026, 11, 1)


def _png(canvas):
    stream = BytesIO()
    canvas.resize((2 * canvas.width, 2 * canvas.height), Image.Resampling.NEAREST).save(stream, format="PNG")
    stream.seek(0)
    return stream


def _logo():
    canvas = Image.new("RGB", (164, 64), "#164350")
    draw = ImageDraw.Draw(canvas)
    draw.polygon([(13, 32), (23, 15), (40, 15), (49, 32), (40, 49), (23, 49)], fill="#ECC078")
    draw.line([(22, 31), (30, 39), (41, 24)], fill="#164350", width=3)
    draw.text((58, 22), "SHEETWISE DEMO", fill="white", font=ImageFont.load_default())
    draw.text((58, 38), "Fictional logo", fill="white", font=ImageFont.load_default())
    return _png(canvas)


def _letter():
    canvas = Image.new("RGB", (400, 208), "#FCFBF5")
    draw = ImageDraw.Draw(canvas)
    font = ImageFont.load_default()
    draw.rectangle((0, 0, 399, 33), fill="#164350")
    draw.text((16, 12), "SYNTHETIC TEST DOCUMENT — NOT A REAL MEDICAL CERTIFICATE", fill="white", font=font)
    draw.text((16, 48), "FICTIONAL SUPPORTING LETTER", fill="#164350", font=font)
    draw.line((16, 69, 384, 69), fill="#82919B")
    lines = (
        "Employee: Alex Example", "Employee ID: DEMO-001",
        "Leave start: 2026-11-10", "Leave end: 2026-11-12", "Stated duration: 3 days",
    )
    for y, text in enumerate(lines):
        draw.text((16, 84 + 18 * y), text, fill="#182630", font=font)
    draw.text((16, 184), "Fictional data for software testing only.", fill="#164350", font=font)
    return _png(canvas)


def generate_fixture() -> bytes:
    book = Workbook()
    book.properties.creator = "SheetWise AI Organizer"
    book.properties.created = FIXTURE_TIME
    overview = book.active
    overview.title = "Overview"
    overview["A1"] = "SheetWise fictional image demonstration"
    overview["A1"].font = Font(bold=True, size=16)
    overview["A8"] = "The decorative logo is separate from the fictional supporting letter."
    overview.add_image(WorkbookImage(_logo()), "A3")
    records = book.create_sheet("Leave Records")
    records.append(["Employee ID", "Employee Name", "Leave Start", "Leave End", "Duration Entered (Days)"])
    records.append(["DEMO-001", "Alex Example", date(2026, 11, 10), date(2026, 11, 12), 5])
    for cell in records[1]:
        cell.font = Font(bold=True)
        records.column_dimensions[cell.column_letter].width = 25
    records.add_image(WorkbookImage(_letter()), "G4")
    buffer, canonical = BytesIO(), BytesIO()
    book.save(buffer)
    book.close()
    # Freeze the timestamp that openpyxl updates at save time and use stable ZIP metadata.
    with ZipFile(buffer) as source, ZipFile(canonical, "w") as archive:
        for name in sorted(source.namelist()):
            contents = source.read(name)
            if name == "docProps/core.xml":
                contents = re.sub(rb"(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)",
                                  rb"\g<1>2026-11-01T00:00:00Z\g<2>", contents)
            archive.writestr(ZipInfo(name), contents, compress_type=ZIP_DEFLATED)
    return canonical.getvalue()


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="New XLSX destination")
    args = parser.parse_args()
    payload = generate_fixture()
    try:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        with args.output.open("xb") as output:
            output.write(payload)
    except FileExistsError:
        parser.exit(2, "Fixture destination already exists. Choose a new output path.\n")


if __name__ == "__main__":
    main()
