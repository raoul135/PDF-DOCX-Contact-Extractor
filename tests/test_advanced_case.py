"""Exercise labelled text, real sample documents and collision-safe output."""
import csv
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from extractor import extract_structured_data, extract_from_docx, extract_from_pdf, save_to_csv

ROOT = Path(__file__).resolve().parents[1]


class ContactBatch(TestCase):
    def test_reordered_labels_and_missing_fields_stay_in_their_own_rows(self):
        rows = extract_structured_data(["Name: Reed, Ada", "Organization: Flint, West",
                                        "Position: Lead", "Name: Leo Pike", "Role: Editor"])
        self.assertEqual([list(row.values()) for row in rows],
                         [["Reed, Ada", "Lead", "Flint, West", ""], ["Leo Pike", "Editor", "", ""]])

    def test_name_is_required_to_start_a_record(self):
        self.assertEqual(extract_structured_data(["Company: Swift", "Role: Engineer"]), [])

    def test_export_two_documents_with_identical_timestamp_and_existing_file(self):
        batches = [extract_from_docx(ROOT / "sample.docx"), extract_from_pdf(ROOT / "sample.pdf")]
        self.assertEqual([len(batch) for batch in batches], [6, 7])
        with TemporaryDirectory() as folder, patch("extractor.datetime") as clock:
            clock.now.return_value.strftime.return_value = "091530"
            prefix = Path(folder) / "contacts"
            original = Path(folder) / "contacts_091530.csv"
            original.write_text("existing", encoding="utf-8")
            for batch in batches:
                save_to_csv(batch, str(prefix))
            self.assertEqual(original.read_text(encoding="utf-8"), "existing")
            for i, batch in enumerate(batches, 1):
                path = Path(folder) / f"contacts_091530_{i}.csv"
                with path.open(newline="", encoding="utf-8") as file:
                    self.assertEqual(list(csv.DictReader(file)), batch)
