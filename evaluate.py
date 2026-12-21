"""Compare results.xlsx with the expected answers, split by document type."""
import argparse
import csv

from openpyxl import load_workbook


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--results", required=True)
    parser.add_argument("--truth", required=True)
    args = parser.parse_args()

    sheet = load_workbook(args.results)["Results"]
    results = {r[0]: r for r in sheet.iter_rows(min_row=2, values_only=True)}
    stats = {}
    with open(args.truth, newline="") as handle:
        for item in csv.DictReader(handle):
            s = stats.setdefault(item["type"], {"total": 0, "correct": 0, "flagged": 0, "silent": 0})
            row = results.get(item["file"])
            value = (row[1] or "") if row else ""
            flagged = bool(row) and row[5] == "YES"
            correct = bool(row) and value == item["value"]
            s["total"] += 1
            s["correct"] += correct
            s["flagged"] += flagged
            s["silent"] += not correct and not flagged
            if not correct:
                print(f"MISMATCH {item['file']}: expected '{item['value']}', got '{value}'")
    for kind, s in stats.items():
        print(f"{kind:8} {s['correct']}/{s['total']} correct, {s['flagged']} flagged, "
              f"{s['silent']} wrong without a flag")


if __name__ == "__main__":
    main()
