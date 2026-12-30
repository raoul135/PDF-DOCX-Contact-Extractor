"""Batch decisions must account for every input without cross-person joins."""
from collections import Counter
import csv
import io
from pathlib import Path
from unittest import TestCase

from openpyxl import load_workbook

from review import COLUMNS, build_review, csv_cell, export_bytes, valid_email


def contact(name="Ada Reed", email="ada@example.org", role="Editor", company="Bay Letter", issues=()):
    return {"fields": dict(zip(COLUMNS, (name, role, company, email))),
            "location": "Page 1", "source": f"{name}\n{email}", "issues": list(issues)}


def document(*contacts, name="list.pdf", warnings=()):
    return {"name": name, "records": list(contacts), "warnings": list(warnings)}


def read_csv(batch, decisions=None, log=False):
    payload = export_bytes(batch, decisions or {}, "log" if log else "csv")
    return list(csv.DictReader(io.StringIO(payload.decode("utf-8-sig"), newline="")))


class ContactReview(TestCase):
    def test_existing_samples_have_a_decision_for_every_source_row(self):
        examples = Path(__file__).resolve().parents[1] / "examples"
        docs = []
        for kind in ("pdf", "word"):
            with (examples / f"{kind}-contacts.csv").open(newline="", encoding="utf-8") as f:
                records = [contact(row["Full Name"], row["Email"], row["Job Title"], row["Company"])
                           for row in csv.DictReader(f)]
            docs.append(document(*records, name=kind))
        batch = build_review(docs)
        self.assertEqual(Counter(item["status"] for item in batch["items"]),
                         {"missing": 4, "duplicate": 4, "ready": 1})
        self.assertEqual([row["Full Name"] for row in read_csv(batch)], ["Cam West"])
        choices = {item["id"]: "approve" if item["status"] == "duplicate" else "hold"
                   for item in batch["items"] if item["status"] != "ready"}
        self.assertEqual(len(read_csv(batch, choices)), 5)
        log = read_csv(batch, choices, log=True)
        self.assertEqual(Counter(row["Decision"] for row in log),
                         {"Included": 5, "Repeat removed": 4, "Held": 4})
        self.assertEqual(Counter(row["File"] for row in log), {"pdf": 7, "word": 6})

    def test_distinct_people_with_a_shared_mailbox_remain_separate(self):
        batch = build_review([document(contact()), document(contact("Leo Pike", "ADA@example.org"))])
        self.assertEqual([r["status"] for r in batch["items"]], ["conflict", "conflict"])
        self.assertEqual(read_csv(batch), [])
        self.assertEqual(read_csv(batch, {"2": "approve"})[0]["Full Name"], "Leo Pike")
        self.assertEqual([r["Decision"] for r in read_csv(batch, {"2": "approve"}, log=True)],
                         ["Pending", "Included"])

    def test_last_document_can_stop_an_earlier_duplicate(self):
        batch = build_review([document(contact(), contact()), document(contact("ADA  REED", "b@example.org"))])
        self.assertEqual([r["status"] for r in batch["items"]], ["conflict", "conflict"])
        self.assertEqual(len(batch["items"][0]["sources"]), 2)
        self.assertEqual(read_csv(batch), [])
        self.assertEqual([row["Email"] for row in read_csv(batch, {"1": "approve"})], ["ada@example.org"])

    def test_changed_roles_are_not_silently_combined(self):
        batch = build_review([document(contact(), contact(role="Owner"))])
        self.assertEqual([r["status"] for r in batch["items"]], ["conflict", "conflict"])
        self.assertEqual(read_csv(batch), [])

    def test_missing_values_never_authorise_a_merge(self):
        batch = build_review([document(contact(email=""), contact(email=""), contact(name=""))])
        self.assertEqual([r["status"] for r in batch["items"]], ["missing"] * 3)
        self.assertEqual(read_csv(batch), [])
        self.assertEqual(read_csv(batch, {"2": "approve"})[0]["Email"], "")

    def test_reader_evidence_and_warnings_are_visible(self):
        rec = contact(issues=["Check the layout."])
        batch = build_review([document(rec, warnings=["Page 2 unreadable."])])
        item, = batch["items"]
        self.assertEqual(item["status"], "review")
        self.assertEqual(item["sources"], [{"file": "list.pdf", "location": "Page 1", "source": rec["source"]}])
        self.assertEqual(item["issues"], rec["issues"])
        self.assertIn("Page 2 unreadable.", batch["warnings"][0])
        self.assertEqual(read_csv(batch), [])

    def test_conservative_email_check_and_ambiguous_values(self):
        self.assertTrue(valid_email("editor+office@examples.co.uk"))
        for text in ("ada@example", "office@example.org; second@example.org", "A <b@example.org>",
                     "a@bad..example.com", ".x@example.org", "a@-example.org", "a@@example.org"):
            with self.subTest(text=text):
                self.assertFalse(valid_email(text))
                self.assertEqual(build_review([document(contact(email=text))])["items"][0]["status"], "review")


class ExportChecks(TestCase):
    def test_hold_beats_default_and_preserves_input(self):
        batch = build_review([document(contact())])
        self.assertEqual(read_csv(batch, {"1": "hold"}), [])
        self.assertEqual(read_csv(batch), [contact()["fields"]])

    def test_invalid_requests_are_refused(self):
        batch = build_review([document(contact())])
        for choices in ({"1": "accept"}, {"999": "approve"}, None, []):
            with self.assertRaises(ValueError):
                export_bytes(batch, choices, "csv")
        with self.assertRaises(ValueError):
            export_bytes(batch, {}, "html")

    def test_csv_quotes_unicode_and_commas_and_guards_all_user_fields(self):
        row = contact("García, Inés", company="=1+1")
        batch = build_review([document(row, name="@records.docx")])
        self.assertEqual(read_csv(batch), [])
        exported, = read_csv(batch, {"1": "approve"})
        self.assertEqual(exported["Company"], "'=1+1")
        self.assertEqual(exported["Full Name"], "García, Inés")
        self.assertEqual(read_csv(batch, log=True)[0]["File"], "'@records.docx")
        for v in ("-10", " =2", "\t+4", "@Group", "\u200b=1", "\ufeff=1", "＝1"):
            self.assertEqual(csv_cell(v), "'" + v)

    def test_excel_preserves_text_with_no_formula_and_no_pending_rows(self):
        row = contact("García, Inés", role="000007", company="=1+1")
        batch = build_review([document(row, contact("Jo Mint", ""))])
        result = export_bytes(batch, {"1": "approve"}, "xlsx")
        book = load_workbook(io.BytesIO(result))
        self.addCleanup(book.close)
        sheet = book.active
        self.assertEqual(sheet.freeze_panes, "A2")
        self.assertEqual(sheet.auto_filter.ref, "A1:D2")
        self.assertEqual(sheet["C2"].data_type, "s")
        self.assertEqual(list(sheet.values), [COLUMNS, tuple(row["fields"].values())])

    def test_excel_refuses_silent_truncation(self):
        batch = build_review([document(contact(company="e" * 32768))])
        with self.assertRaises(ValueError):
            export_bytes(batch, {}, "xlsx")
