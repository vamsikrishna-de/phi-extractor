"""Create FAKE documents (text and scanned) plus the expected answers."""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from reportlab.pdfgen import canvas

random.seed(7)
OUT = Path("synthetic_docs")
LABELS = ["Date of Birth:", "Born on:", "Birth date:"]


def page_lines(number, dob_line=None):
    lines = ["SAMPLE CLINIC - SYNTHETIC RECORD, NOT A REAL PATIENT",
             f"Patient: Test Person {number:02d}", f"Visit date: 03/{number:02d}/2026"]
    if dob_line:
        lines.append(dob_line)
    lines += ["Notes: routine follow up, no concerns recorded.",
              "This text exists only to test the extraction tool."]
    return lines


def text_pdf(path, pages):
    pdf = canvas.Canvas(str(path))
    for lines in pages:
        for i, line in enumerate(lines):
            pdf.drawString(72, 780 - i * 22, line)
        pdf.showPage()
    pdf.save()


def scanned_pdf(path, pages):
    images = []
    for lines in pages:
        image = Image.new("L", (1700, 2200), 255)
        draw = ImageDraw.Draw(image)
        for i, line in enumerate(lines):
            draw.text((150, 150 + i * 70), line, font=ImageFont.load_default(size=38), fill=0)
        images.append(image.rotate(random.uniform(-0.5, 0.5), fillcolor=255))
    images[0].save(path, save_all=True, append_images=images[1:], resolution=200)


def main():
    OUT.mkdir(exist_ok=True)
    truth = []
    for n in range(1, 13):
        dob = date(1950, 1, 1) + timedelta(days=random.randrange(18000))
        missing = n in (6, 11)
        line = None if missing else f"{LABELS[n % 3]} {dob:%m/%d/%Y}"
        pages = [page_lines(n), page_lines(n, line)]
        name = f"doc_{n:02d}.pdf"
        (scanned_pdf if n % 2 == 0 else text_pdf)(OUT / name, pages)
        truth.append({"file": name, "value": "" if missing else dob.isoformat(),
                      "type": "scanned" if n % 2 == 0 else "text"})
    with open(OUT / "ground_truth.csv", "w", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=["file", "value", "type"])
        writer.writeheader()
        writer.writerows(truth)
    print(f"Created {len(truth)} documents in {OUT}/")


if __name__ == "__main__":
    main()
