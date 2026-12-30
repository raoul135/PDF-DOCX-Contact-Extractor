"""Exercise real document formats, row boundaries and review-only cases."""

import csv
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from docx import Document
from PIL import Image

from extractor import extract_structured_data, read_document, save_to_csv


def _text_pdf(path, *pages):
    """Write tiny test pages with precisely positioned ASCII text and no author data."""
    kids = " ".join(f"{n} 0 R" for n in range(4, 4 + 2 * len(pages), 2))
    objects = ["<< /Type /Catalog /Pages 2 0 R >>",
               f"<< /Type /Pages /Kids [{kids}] /Count {len(pages)} >>",
               "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    for lines in pages:
        content = "".join(f"BT /F1 12 Tf {x} {y} Td ({line}) Tj ET\n" for x, y, line in lines)
        objects.append("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 760] "
                       "/Resources << /Font << /F1 3 0 R >> >> "
                       f"/Contents {len(objects) + 2} 0 R >>")
        objects.append(f"<< /Length {len(content)} >>\nstream\n{content}endstream")
    pdf = "%PDF-1.4\n"
    offsets = ["0000000000 65535 f \n"]
    for i, body in enumerate(objects, 1):
        offsets.append(f"{len(pdf):010d} 00000 n \n")
        pdf += f"{i} 0 obj\n{body}\nendobj\n"
    start = len(pdf)
    pdf += f"xref\n0 {len(offsets)}\n" + "".join(offsets)
    pdf += f"trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{start}\n%%EOF\n"
    path.write_bytes(pdf.encode("ascii"))


class ReaderTests(TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.word = Path(folder.name) / "sample.docx"
        self.pdf = Path(folder.name) / "contacts.pdf"

    def test_full_name_never_overwrites_an_earlier_contact(self):
        doc = Document()
        for line in ["Name: Ada Reed", "Email: ada@example.org", "Role: Editor",
                     "Company: Bay Letter", "Full Name: Leo Pike", "E-mail: leo@example.org",
                     "Job Title: Analyst", "Organisation: Stone Bay"]:
            doc.add_paragraph(line)
        doc.save(self.word)
        ada, leo = read_document(self.word)["records"]
        self.assertEqual(list(ada["fields"].values()),
                         ["Ada Reed", "Editor", "Bay Letter", "ada@example.org"])
        self.assertEqual(list(leo["fields"].values()),
                         ["Leo Pike", "Analyst", "Stone Bay", "leo@example.org"])
        self.assertEqual(ada["location"], "Word paragraphs 1–4")
        self.assertNotIn("Leo", ada["source"])
        self.assertIn("E-mail: leo@example.org", leo["source"])

    def test_labels_need_word_boundaries_and_empty_name_ends_a_block(self):
        rows = extract_structured_data(["Nameplate: Brass", "Name: Ana", "Name:",
                                        "Email: unknown@example.org", "Namesake: Bob"])
        self.assertEqual([list(row.values()) for row in rows], [["Ana", "", "", ""]])
        row, = extract_structured_data(["Name: Ana", "Phone: 123", "name.reed@example.org"])
        self.assertEqual(list(row.values()), ["Ana", "", "", "name.reed@example.org"])

    def test_soft_breaks_and_accents_survive(self):
        doc = Document()
        doc.add_paragraph("Name: García, Inés\nPosition: Editor\nEmail: ines@example.org")
        doc.save(self.word)
        item, = read_document(self.word)["records"]
        self.assertEqual(list(item["fields"].values()), ["García, Inés", "Editor", "", "ines@example.org"])
        self.assertEqual(item["location"], "Word paragraph 1")

    def test_word_table_maps_headers_and_preserves_surrounding_order(self):
        doc = Document()
        doc.add_paragraph("Name: Ada Reed")
        grid = doc.add_table(rows=0, cols=4)
        for row in [("Role", "Full Name", "Email", "Organization"),
                    ("Analyst", "Leo Pike", "leo@example.org", "Stone Bay"),
                    ("Engineer", "Mira Chen", "mira@example.org", "Lake Works")]:
            for cell, value in zip(grid.add_row().cells, row):
                cell.text = value
        doc.add_paragraph("Name: Jon Moss")
        doc.save(self.word)
        result = read_document(self.word)
        self.assertEqual(result["warnings"], [])
        self.assertEqual([r["fields"]["Full Name"] for r in result["records"]],
                         ["Ada Reed", "Leo Pike", "Mira Chen", "Jon Moss"])
        leo = result["records"][1]
        self.assertEqual(leo["location"], "Word table 1 · row 2")
        self.assertEqual(list(leo["fields"].values()), ["Leo Pike", "Analyst", "Stone Bay", "leo@example.org"])
        self.assertIn("Email: leo@example.org", leo["source"])

    def test_merged_and_unnamed_rows_are_reported(self):
        doc = Document()
        table = doc.add_table(rows=4, cols=2)
        table.cell(0, 0).text = "Name"
        table.cell(0, 1).text = "Email"
        table.cell(1, 0).merge(table.cell(2, 0)).text = "Leo"
        table.cell(3, 1).text = "unknown@example.org"
        doc.save(self.word)
        result = read_document(self.word)
        self.assertFalse(result["records"])
        self.assertEqual(len(result["warnings"]), 3)

    def test_competing_addresses_remain_in_source_for_review(self):
        doc = Document()
        doc.add_paragraph("Name: Leo\nEmail: leo@example.org\nEmail: leo2@example.org")
        doc.save(self.word)
        item, = read_document(self.word)["records"]
        self.assertEqual(item["fields"]["Email"], "leo@example.org")
        self.assertIn("leo2@example.org", item["source"])
        self.assertIn("Conflicting values for Email.", item["issues"])
        self.assertEqual(extract_structured_data(item["source"].splitlines()), [])

    def test_pdf_page_boundaries_prevent_carryover(self):
        _text_pdf(self.pdf, [(36, 710, "Name: Ada")],
                  [(36, 720, "Email: orphan@example.org"), (36, 680, "Name: Leo")])
        result = read_document(self.pdf)
        ada, leo = result["records"]
        self.assertEqual(ada["fields"]["Email"], "")
        self.assertEqual(leo["location"], "Page 2 · line 2")
        self.assertIn("Page 2", result["warnings"][0])

    def test_pdf_footer_cannot_replace_the_contact_email(self):
        _text_pdf(self.pdf, [(36, 710, "Name: Ada"), (36, 690, "Email: ada@example.org"),
                             (36, 26, "Enquiries: office@example.org")])
        result = read_document(self.pdf)
        ada, = result["records"]
        self.assertEqual(ada["fields"]["Email"], "ada@example.org")
        self.assertNotIn("office", ada["source"])
        self.assertIn("line 3", result["warnings"][0])

    def test_pdf_two_clear_columns_keep_their_own_contacts(self):
        _text_pdf(self.pdf, [(36, 710, "Name: Ada"), (320, 710, "Name: Leo"),
                             (36, 690, "Email: ada@example.org"), (320, 690, "Email: leo@example.org")])
        result = read_document(self.pdf)
        self.assertFalse(result["warnings"])
        ada, leo = result["records"]
        self.assertEqual(ada["fields"]["Email"], "ada@example.org")
        self.assertIn("left column", ada["location"])
        self.assertEqual(leo["fields"]["Email"], "leo@example.org")
        self.assertIn("right column", leo["location"])

    def test_pdf_ambiguous_line_is_flagged_instead_of_joining_names(self):
        _text_pdf(self.pdf, [(36, 710, "Name: Ada Name: Leo")])
        result = read_document(self.pdf)
        self.assertFalse(result["records"])
        self.assertIn("Unclear column", result["warnings"][0])

    def test_image_only_page_needs_attention(self):
        Image.new("RGB", (200, 150), "white").save(self.pdf)
        result = read_document(self.pdf)
        self.assertFalse(result["records"])
        self.assertIn("Page 1", result["warnings"][0])
        self.assertIn("OCR", result["warnings"][0])

    def test_single_file_csv_exports_formulas_as_text(self):
        rows = extract_structured_data(["Name: =1+1", "Role: +2"])
        save_to_csv(rows, self.word.with_suffix(""))
        with next(self.word.parent.glob("*.csv")).open(encoding="utf-8", newline="") as file:
            item, = csv.DictReader(file)
        self.assertEqual(item["Full Name"], "'=1+1")
        self.assertEqual(item["Job Title"], "'+2")
