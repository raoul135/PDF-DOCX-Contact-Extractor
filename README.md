![A glass document resolves into four aligned cells](assets/cover.jpg)

# PDF & Word Contact Extractor

**[Advanced demo · Two exports. One second.](https://raoul.pages.dev/contact-extractor#advanced)** · [Recorded measurements](measurement.json)

**One labelled contact becomes one CSV row.** The email comes second in the document and last in the export. The extractor recognises `Role` as a job title and `Organization` as a company.

![Fictional PDF for Ada Reed beside the resulting CSV row with Editor, Bay Letter and ada@example.org.](assets/example.png)

[Input PDF](examples/contact.pdf) · [Word version](examples/contact.docx) · [Exact CSV](examples/contact.csv)

## Field test

The Python tests covered six Word contacts, seven PDF contacts and two exports in the same second. All nine tests passed on the checked fixtures.

Each Name starts a row. The CSV writer quotes embedded commas. Exclusive file creation reserves the first name and a numeric suffix keeps the second export separate.

Install the [reader requirements](requirements.txt) first. The exercise runs the [actual readers and writer](extractor.py) with both sample files and a pre-existing output. It verifies every cell after reloading the exports.

Run the focused checks from the repository root with Python 3.12.

```sh
python -m unittest discover -s tests -p test_advanced_case.py -v
```

[Read the checks](tests/test_advanced_case.py) · [Scope and limitations](measurement.json)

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
