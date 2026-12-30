"""Single-document command line utility and compatibility helpers."""

import argparse
import csv
from datetime import datetime
from pathlib import Path

from readers import parse_lines, read_document
from review import COLUMNS, csv_cell


def _clean_rows(records):
    """The original CLI has no review step. Hold ambiguous rows back from CSV."""
    result = []
    for record in records:
        if record["issues"]:
            print(f"Held {record['location']} · {' '.join(record['issues'])}")
        else:
            result.append(record["fields"])
    return result


def _extract(file_path):
    result = read_document(file_path)
    for warning in result["warnings"]:
        print(f"Warning · {warning}")
    return _clean_rows(result["records"])


def extract_from_docx(file_path):
    """Read labelled Word paragraphs and simple contact tables."""
    return _extract(file_path)


def extract_from_pdf(file_path):
    """Read labelled PDF contacts from selectable text."""
    return _extract(file_path)


def extract_structured_data(lines):
    """Read labelled contact blocks from text lines."""
    return _clean_rows(parse_lines(lines))


def save_to_csv(data, base_name="output"):
    """Save the extracted data to a timestamped CSV file."""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    # Reserve the name atomically, even when two exports start together.
    suffix = 0
    while True:
        counter = f"_{suffix}" if suffix else ""
        filename = f"{base_name}_{timestamp}{counter}.csv"
        try:
            file = open(filename, mode="x", newline="", encoding="utf-8")
            break
        except FileExistsError:
            suffix += 1
    with file:
        writer = csv.DictWriter(file, fieldnames=COLUMNS)
        writer.writeheader()
        for row in data:
            writer.writerow({key: csv_cell(value) for key, value in row.items()})
    print(f"\nExtracted {len(data)} entries and saved to: {filename}")


def main():
    parser = argparse.ArgumentParser(description="Extract structured data from PDF or DOCX into a CSV.")
    parser.add_argument("filepath", help="Path to the PDF or DOCX file")
    path = Path(parser.parse_args().filepath)
    if not path.is_file():
        parser.error("File does not exist.")
    if path.suffix.lower() not in {".docx", ".pdf"}:
        parser.error("Unsupported file type. Use .docx or .pdf")

    data = _extract(path)
    if data:
        save_to_csv(data)
    else:
        print("No entries available for automatic export.")


if __name__ == "__main__":
    main()


