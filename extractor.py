"""Find one data point in a folder of PDFs and write it to Excel. Runs fully offline."""
import argparse
import json
import re
from datetime import datetime
from pathlib import Path

import pdfplumber
import pytesseract
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from pdf2image import convert_from_path


def ocr_page(pdf_path, page_no, dpi):
    """Turn one page into an image and read it. Returns (text, mean confidence)."""
    image = convert_from_path(pdf_path, dpi=dpi, first_page=page_no, last_page=page_no)[0]
    data = pytesseract.image_to_data(image, output_type=pytesseract.Output.DICT)
    lines, scores = {}, []
    for i, word in enumerate(data["text"]):
        if not word.strip():
            continue
        key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
        lines.setdefault(key, []).append(word)
        scores.append(float(data["conf"][i]))
    text = "\n".join(" ".join(words) for words in lines.values())
    return text, (sum(scores) / len(scores) if scores else 0.0)


def normalise(raw, formats):
    """Return the date as YYYY-MM-DD, or None if it is not a real date."""
    for fmt in formats:
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def process(pdf_path, config):
    """Search every page of one PDF. Anything uncertain is flagged, not guessed."""
    found, reasons = [], []  # found: (value, raw, page, method, confidence)
    with pdfplumber.open(pdf_path) as pdf:
        for page_no, page in enumerate(pdf.pages, start=1):
            text, method, confidence = page.extract_text() or "", "text", 100.0
            if len(text.strip()) < config["min_text_chars"]:
                text, confidence = ocr_page(pdf_path, page_no, config["ocr_dpi"])
                method = "ocr"
                if confidence < config["min_ocr_confidence"]:
                    reasons.append(f"page {page_no} hard to read")
            for pattern in config["patterns"]:
                for match in re.finditer(pattern, text, re.IGNORECASE):
                    raw = match.group(1)
                    value = normalise(raw, config["date_formats"])
                    found.append((value, raw, page_no, method, confidence))

    row = {"file": pdf_path.name, "value": "", "page": "", "method": "", "confidence": ""}
    if not found:
        reasons.append("not found")
    else:
        value, raw, page_no, method, confidence = found[0]
        row.update(value=value or raw, page=page_no, method=method, confidence=round(confidence))
        if any(f[0] is None for f in found):
            reasons.append("invalid date")
        if len({f[0] for f in found if f[0]}) > 1:
            reasons.append("conflicting values")
        if method == "ocr" and confidence < config["min_ocr_confidence"]:
            reasons.append("low OCR confidence")
    row["needs_review"] = "YES" if reasons else "no"
    row["reason"] = "; ".join(dict.fromkeys(reasons))
    return row


def write_excel(rows, field_name, output):
    wb = Workbook()
    ws = wb.active
    ws.title = "Results"
    keys = ["file", "value", "page", "method", "confidence", "needs_review", "reason"]
    ws.append(["File", field_name, "Page", "Method", "Confidence", "Needs review", "Reason"])
    for row in rows:
        ws.append([row[k] for k in keys])
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # never let document text become a formula
            if row["needs_review"] == "YES":
                cell.fill = PatternFill("solid", fgColor="FFF2CC")
    for column, width in zip("ABCDEFG", (28, 18, 8, 10, 12, 14, 40)):
        ws.column_dimensions[column].width = width
    ws.freeze_panes = "A2"

    summary = wb.create_sheet("Summary")
    summary.append(["Documents", len(rows)])
    summary.append(["Value found", sum(1 for r in rows if r["value"])])
    summary.append(["Needs review", sum(1 for r in rows if r["needs_review"] == "YES")])
    summary.column_dimensions["A"].width = 18
    for sheet in wb:
        for cell in sheet[1]:
            cell.font = Font(bold=True)
    wb.save(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, help="folder of PDF files")
    parser.add_argument("--output", default="results.xlsx")
    parser.add_argument("--config", default="config.json")
    args = parser.parse_args()

    config = json.loads(Path(args.config).read_text())
    files = sorted(p for p in Path(args.input).iterdir() if p.suffix.lower() == ".pdf")
    if not files:
        raise SystemExit(f"No PDF files in {args.input}")

    rows = []
    for number, path in enumerate(files, start=1):
        try:
            row = process(path, config)
        except Exception as error:  # one bad file must not stop the batch
            row = {"file": path.name, "value": "", "page": "", "method": "", "confidence": "",
                   "needs_review": "YES", "reason": f"could not process: {type(error).__name__}"}
        rows.append(row)
        print(f"[{number}/{len(files)}] {path.name}: review={row['needs_review']}")
    write_excel(rows, config["field_name"], args.output)
    print(f"Saved {args.output}")


if __name__ == "__main__":
    main()
