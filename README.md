![A glass document resolves into four aligned cells](assets/cover.jpg)

# PDF & Word Contact Extractor

**One labelled contact becomes one CSV row.** The email comes second in the document and last in the export. The extractor recognises `Role` as a job title and `Organization` as a company.

![Fictional PDF for Ada Reed beside the resulting CSV row with Editor, Bay Letter and ada@example.org.](assets/example.png)

[Input PDF](examples/contact.pdf) · [Word version](examples/contact.docx) · [Exact CSV](examples/contact.csv)

## Run it

From the repository root with Python 3.12 in a fresh virtual environment, run each file separately. The [command-line tool](extractor.py) writes a timestamped CSV in the current folder. If two exports start in the same second, the second gets a numbered suffix so both files survive.

```sh
python -m pip install -r requirements.txt
python extractor.py examples/contact.pdf
python extractor.py examples/contact.docx
python -m unittest discover -s tests -v
```

## From document to columns

`pdfplumber` reads selectable PDF text. `python-docx` reads Word paragraphs. A **Name** line starts each contact. The parser collects fields until the next name and writes the four columns in a fixed order.

| Input variation | Output |
| --- | --- |
| Role, Title or Position | Job Title |
| Organization or Company | Company |
| Email before the title | Email stays in column four |
| Only a name at the end | One row with three blank fields |

[Run through the test cases](tests/test_extract.py) · [Six Word contacts](examples/word-contacts.csv) · [Seven PDF contacts](examples/pdf-contacts.csv)

The [Word sample](sample.docx) and [PDF sample](sample.pdf) use fictional people. The original timestamped CSV paths remain available. This parser expects labelled blocks. Scans need OCR first, and a field before the first name is ignored.
