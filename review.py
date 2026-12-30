"""Batch contact review. Keep the evidence for every label and export only selected rows."""
from collections import defaultdict
import csv
import io
import re
import unicodedata


COLUMNS = ("Full Name", "Job Title", "Company", "Email")
LOG_COLUMNS = (*COLUMNS, "Item", "File", "Location", "Status", "Decision", "Issues")


def csv_cell(value):
    """Keep spreadsheet software from interpreting untrusted CSV text as a formula."""
    for ch in value:
        if ch in "\t\r\n":
            return "'" + value
        if ch.isspace() or unicodedata.category(ch) in {"Cf", "Cc"}:
            continue
        if unicodedata.normalize("NFKC", ch) in ("=", "+", "-", "@"):
            return "'" + value
        break
    return value


def _key(text):
    return " ".join(unicodedata.normalize("NFC", text).casefold().split())


def valid_email(value):
    """Conservative syntax check for a single address. Does not verify deliverability."""
    local, _, host = value.partition("@")
    if not (0 < len(local) <= 64 and len(value) <= 254 and "." in host):
        return False
    if not all(re.fullmatch(r"[a-zA-Z0-9!#$%&'*+/=?^_`{|}~-]+", part) for part in local.split(".")):
        return False
    return all(re.fullmatch(r"[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?", part)
               for part in host.split("."))


def build_review(documents):
    """Make JSON-friendly review items in first-seen order, with stable IDs for this batch."""
    items, warnings = [], []
    by_row = {}
    by_pair = defaultdict(list)
    by_name, by_address = defaultdict(set), defaultdict(set)
    for doc in documents:
        warnings.extend(f"{doc['name']} — {warning}" for warning in doc["warnings"])
        for record in doc["records"]:
            fields = {k: record["fields"].get(k, "").strip() for k in COLUMNS}
            name, address = _key(fields["Full Name"]), _key(fields["Email"])
            values = tuple(fields.values())
            issues = list(record["issues"])
            if not name:
                issues.append("Name missing.")
            if not address:
                issues.append("Email missing.")
            elif not valid_email(fields["Email"]):
                issues.append("Check the email address.")
            if any(csv_cell(v) != v for v in values):
                issues.append("Possible spreadsheet formula. Export will keep this as text.")
            # Only exact matches with reliable identifying fields can share a decision.
            item = by_row.get(values) if not issues else None
            if item is None:
                status = "review" if issues else "ready"
                if not name or not address:
                    status = "missing"
                item = {"id": str(len(items) + 1), "fields": fields, "sources": [],
                        "issues": list(dict.fromkeys(issues)), "status": status}
                items.append(item)
                if not issues:
                    by_row[values] = item
                if name and address:
                    by_name[name].add(address)
                    by_address[address].add(name)
                    by_pair[name, address].append(item)
            item["sources"].append({"file": doc["name"], "location": record["location"],
                                    "source": record["source"]})

    # A conflict found in the last document must also stop the first record.
    for (name, address), group in by_pair.items():
        reasons = []
        if len(by_name[name]) > 1:
            reasons.append("This name appears with different email addresses.")
        if len(by_address[address]) > 1:
            reasons.append("This email appears with different names.")
        if len(group) > 1:
            reasons.append("Check the separate records for this name and email.")
        for item in group:
            if len(item["sources"]) > 1:
                item["status"] = "duplicate"
                item["issues"].append("Matching rows. Approve once to keep one copy.")
            if reasons:
                item["status"] = "conflict"
                item["issues"].extend(reasons)
    return {"items": items, "warnings": warnings}


def _rows(review, decisions, log):
    yield LOG_COLUMNS if log else COLUMNS
    for item in review["items"]:
        choice = decisions.get(item["id"], "approve" if item["status"] == "ready" else None)
        values = tuple(item["fields"][key] for key in COLUMNS)
        if log:
            for index, src in enumerate(item["sources"]):
                if choice == "approve":
                    outcome = "Repeat removed" if index else "Included"
                else:
                    outcome = "Held" if choice == "hold" else "Pending"
                yield (*values, item["id"], src["file"], src["location"], item["status"],
                       outcome, " ".join(item["issues"]))
        elif choice == "approve":
            yield values


def export_bytes(review, decisions, format):
    """Build a CSV, Excel workbook or CSV decision log from the original review."""
    ids = {item["id"] for item in review["items"]}
    if not isinstance(decisions, dict) or any(
        key not in ids or value not in ("approve", "hold") for key, value in decisions.items()
    ):
        raise ValueError("Invalid decision for this batch.")
    rows = _rows(review, decisions, format == "log")
    if format == "xlsx":
        return _workbook(rows)
    if format not in ("csv", "log"):
        raise ValueError("Choose CSV, Excel or the decision log.")
    stream = io.StringIO(newline="")
    writer = csv.writer(stream, quoting=csv.QUOTE_ALL)
    writer.writerows([csv_cell(value) for value in row] for row in rows)
    return stream.getvalue().encode("utf-8-sig")


def _workbook(rows):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    workbook = Workbook()
    workbook.properties.creator = "Smart Contact Extractor"
    workbook.properties.title = "Contacts"
    sheet = workbook.active
    sheet.title = "Contacts"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.tabColor = "0D7668"
    sheet.freeze_panes = "A2"
    sheet.row_dimensions[1].height = 30
    for letter, width in zip("ABCD", (29, 32, 34, 44)):
        sheet.column_dimensions[letter].width = width
    heading = Font(name="Calibri", bold=True, color="FBD599", size=12)
    body = Font(name="Calibri", color="12344A", size=11)
    fills = [PatternFill("solid", fgColor=color) for color in ("0C2A3A", "FFFFFF", "EBF5F3")]
    align = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    for row_number, values in enumerate(rows, 1):
        for col_number, text in enumerate(values, 1):
            if len(text) > 32767 or re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", text):
                raise ValueError("This value cannot be saved in Excel. Try the CSV export.")
            cell = sheet.cell(row_number, col_number, text)
            # Preserve literal text, including leading zeroes, equals signs and Excel errors.
            cell.data_type = "s"
            cell.font = heading if row_number == 1 else body
            cell.fill = fills[0 if row_number == 1 else 1 + row_number % 2]
            cell.alignment = align
    sheet.auto_filter.ref = sheet.dimensions
    target = io.BytesIO()
    workbook.save(target)
    return target.getvalue()
