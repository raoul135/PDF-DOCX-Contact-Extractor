import csv
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from extractor import extract_from_docx, extract_from_pdf, extract_structured_data, save_to_csv

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


class ContactTests(TestCase):
    def test_alternate_labels_and_reordered_fields(self):
        for label in ("Role", "Position", "Title"):
            row, = extract_structured_data(["Name - Ada Reed", "ada@example.org",
                                             "Organization: Bay Letter", label + ": Editor"])
            self.assertEqual(list(row.values()), ["Ada Reed", "Editor", "Bay Letter", "ada@example.org"])

    def test_last_contact_can_be_just_a_name(self):
        one, two = extract_structured_data(["Name: A", "Company: Studio", "Name: B"])
        self.assertEqual(one["Company"], "Studio")
        self.assertEqual(list(two.values()), ["B", "", "", ""])

    def test_single_name(self):
        self.assertEqual(extract_structured_data(["Name: A"])[0]["Full Name"], "A")

    def test_missing_email_stays_blank(self):
        row, = extract_structured_data(["Name: Ada Reed", "Email: unknown", "Role: Editor"])
        self.assertEqual(row["Email"], "")

    def test_no_name_no_record(self):
        self.assertEqual(extract_structured_data(["Company: Unknown"]), [])

    def test_files_match_checked_csv(self):
        with (EXAMPLES / "contact.csv").open(newline="", encoding="utf-8") as handle:
            expected = list(csv.DictReader(handle))
        self.assertEqual(extract_from_docx(EXAMPLES / "contact.docx"), expected)
        self.assertEqual(extract_from_pdf(EXAMPLES / "contact.pdf"), expected)

    def test_legacy_paths_and_named_examples_agree(self):
        for reader, source, name, old in [
            (extract_from_docx, "sample.docx", "word-contacts", "output_20250627_184815"),
            (extract_from_pdf, "sample.pdf", "pdf-contacts", "output_20250629_170338"),
        ]:
            expected = reader(EXAMPLES.parent / source)
            for path in (EXAMPLES / (name + ".csv"), EXAMPLES.parent / (old + ".csv")):
                with path.open(newline="", encoding="utf-8") as file:
                    self.assertEqual(list(csv.DictReader(file)), expected)

    def test_exports_in_the_same_second_preserve_both_results(self):
        with TemporaryDirectory() as folder, patch("extractor.datetime") as clock:
            clock.now.return_value.strftime.return_value = "20251112_091530"
            prefix = str(Path(folder) / "output")
            for name in ("Ada Reed", "Taylor Hill"):
                save_to_csv(extract_structured_data(["Name: " + name]), prefix)
            files = sorted(Path(folder).glob("*.csv"))
            self.assertEqual(len(files), 2)
            names = []
            for path in files:
                with path.open(newline="", encoding="utf-8") as handle:
                    names.append(next(csv.DictReader(handle))["Full Name"])
            self.assertCountEqual(names, ["Ada Reed", "Taylor Hill"])

    def test_csv_quotes_commas(self):
        with TemporaryDirectory() as folder:
            data = extract_structured_data(["Name: Reed, Ada", "Title: Editor"])
            save_to_csv(data, str(Path(folder) / "contact"))
            with next(Path(folder).glob("*.csv")).open(newline="", encoding="utf-8") as handle:
                self.assertEqual(list(csv.DictReader(handle)), data)
