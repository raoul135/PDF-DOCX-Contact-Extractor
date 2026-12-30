"""Conservative document readers for labelled contacts and simple Word tables."""

from pathlib import Path
import re

from docx import Document
from docx.table import Table
import pdfplumber

from review import COLUMNS, valid_email

_LABELS = {
    "name": "Full Name", "full name": "Full Name", "contact name": "Full Name",
    "job title": "Job Title", "title": "Job Title", "role": "Job Title",
    "position": "Job Title", "company": "Company", "organization": "Company",
    "organisation": "Company", "email": "Email", "e-mail": "Email",
    "email address": "Email", "e-mail address": "Email",
}
_KEYS = "|".join(sorted(_LABELS, key=len, reverse=True)).replace(" ", r"\s+")
_LABEL = re.compile(rf"^({_KEYS})(?:\s*[:.–—-]\s*|\s+|$)(.*)$", re.I)
_INLINE = re.compile(rf"(?:^|\s)({_KEYS})\s*:", re.I)
_EXTRA = re.compile(r"^(?:phone|tel|mobile|fax|website)\s*:", re.I)


def _column(label):
    return _LABELS.get(" ".join(label.lower().split()).rstrip(" :"))


def _record(location, source, values):
    fields = dict.fromkeys(COLUMNS, "")
    issues = []
    for key, value in values:
        if not key or not value:
            continue
        if key == "Email" and value.lower() in {"unknown", "n/a", "-", "none"}:
            continue
        if key == "Email" and not valid_email(value):
            issues.append("Check the email address against the source.")
            continue
        if key != "Email" and ("\n" in value or _INLINE.search(value) or "@" in value):
            issues.append(f"Check the {key} field for combined values.")
        if fields[key] and fields[key] != value:
            issues.append(f"Conflicting values for {key}.")
            continue
        fields[key] = value
    return {"fields": fields, "location": location, "source": source,
            "issues": list(dict.fromkeys(issues))}


def _blocks(lines, prefix, warnings):
    """Stop at a new name or unknown text. Never carry fields across sections."""
    records = []
    values, source = [], []
    start = end = 0

    def finish():
        if values:
            suffix = f"s {start}–{end}" if start != end else f" {start}"
            records.append(_record(prefix + suffix, "\n".join(source), values))
            values.clear()
            source.clear()

    for number, line in lines:
        text = line.strip()
        if not text:
            continue
        if valid_email(text):
            key, value = "Email", text
        elif match := _LABEL.match(text):
            key, value = _column(match[1]), match[2].strip()
        elif values and _EXTRA.match(text) and not _INLINE.search(text):
            source.append(text)
            end = number
            continue
        else:
            finish()
            if "@" in text:
                warnings.append(f"{prefix} {number} · Ignored an unlabelled line containing @.")
            continue
        if key == "Full Name":
            finish()
            if not value:
                warnings.append(f"{prefix} {number} · Missing name. Skipped this block.")
                continue
            start = number
        elif not values:
            warnings.append(f"{prefix} {number} · Ignored {key} outside a named contact.")
            continue
        end = number
        values.append((key, value))
        source.append(text)
    finish()
    return records


def parse_lines(lines):
    """Compatibility path for callers that already supply a sequence of lines."""
    return _blocks(enumerate(lines, 1), "Line", [])


def _table(table, number, warnings):
    """Map named columns by header, keeping each body row independent."""
    prefix = f"Word table {number}"
    rows = iter(table.rows)
    header = next(rows, None)
    if header is None:
        return []
    headings = [cell.text.strip() for cell in header.cells]
    columns = [_column(h) for h in headings]
    if (columns.count("Full Name") != 1 or header.grid_cols_before or header.grid_cols_after
            or len(set(c._tc for c in header.cells)) != len(columns)):
        warnings.append(f"{prefix} · Expected a simple header with one Name column. Table skipped.")
        return []
    records = []
    for index, row in enumerate(rows, 2):
        location = f"{prefix} · row {index}"
        cells = row.cells
        if (len(cells) != len(columns) or len(set(c._tc for c in cells)) != len(cells)
                or any(c._tc.vMerge or c.tables for c in cells)):
            warnings.append(f"{location} · Merged, nested or uneven cells. Row skipped.")
            continue
        values = [cell.text.strip() for cell in cells]
        if not any(values):
            continue
        if not values[columns.index("Full Name")]:
            warnings.append(f"{location} · Missing name. Row skipped.")
            continue
        if values == headings:
            continue
        source = "\n".join(f"{h}: {v}" for h, v in zip(headings, values))
        records.append(_record(location, source, zip(columns, values)))
    return records


def _word(path, warnings):
    records, lines = [], []
    paragraph = table = 0
    for part in Document(path).iter_inner_content():
        if isinstance(part, Table):
            records.extend(_blocks(lines, "Word paragraph", warnings))
            lines.clear()
            table += 1
            records.extend(_table(part, table, warnings))
        else:
            paragraph += 1
            lines.extend((paragraph, line) for line in part.text.splitlines())
    records.extend(_blocks(lines, "Word paragraph", warnings))
    return records


def _pdf_sections(page):
    """Split only at a continuous wide gutter with named contacts on both sides."""
    words = sorted(page.extract_words(), key=lambda word: word["x0"])
    edge = split = 0
    gap = 48
    for word in words:
        if edge and word["x0"] - edge >= gap:
            gap = word["x0"] - edge
            split = (edge + word["x0"]) / 2
        edge = max(edge, word["x1"])
    if split:
        left, top, right, bottom = page.bbox
        regions = (page.crop((left, top, split, bottom)),
                   page.crop((split, top, right, bottom)))
        sections = [area.extract_text_lines(return_chars=False) for area in regions]
        if all(any((m := _LABEL.match(line["text"])) and _column(m[1]) == "Full Name"
                   for line in lines) for lines in sections):
            return [("left column · ", sections[0]), ("right column · ", sections[1])]
    return [("", page.extract_text_lines(return_chars=False))]


def _pdf(path, warnings):
    records = []
    with pdfplumber.open(path) as document:
        for index, page in enumerate(document.pages, 1):
            for column, lines in _pdf_sections(page):
                location = f"Page {index} · {column}"
                if not lines:
                    warnings.append(location + "No readable text. This page may need OCR.")
                    continue
                anchors = [line["x0"] for line in lines if _LABEL.match(line["text"])]
                if (any(len(_INLINE.findall(line["text"])) > 1 for line in lines)
                        or (anchors and max(anchors) - min(anchors) > 72)):
                    warnings.append(location + "Unclear column layout. Section skipped.")
                    continue
                text = (line["text"] for line in lines)
                batch = _blocks(enumerate(text, 1), location + "line", warnings)
                if not batch:
                    warnings.append(location + "No labelled contact found.")
                records.extend(batch)
            page.close()
    return records


def read_document(file_path):
    """Return contact candidates, their source locations and document-level warnings."""
    extension = Path(file_path).suffix.lower()
    reader = {".docx": _word, ".pdf": _pdf}.get(extension)
    if reader is None:
        raise ValueError("Choose a PDF or DOCX file.")
    warnings = []
    records = reader(file_path, warnings)
    if not records and not warnings:
        warnings.append("No labelled contact found in this document.")
    return {"records": records, "warnings": warnings}
