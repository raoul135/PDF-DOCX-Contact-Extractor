![Smart Contact Extractor](assets/cover.jpg)

[**Try the ten-file sample**](https://raoul.pages.dev/contact-review/) · [Watch the 28-second recording](https://raoul.pages.dev/studio?film=contacts) · [Read the case study](https://raoul.pages.dev/contact-extractor)

Two supplier lists give **Mira Chen** different email addresses. Which one goes into the spreadsheet?

I built a small Python app that shows the original lines side by side. I can hold both records until I know which one to use. Every contact in the batch has a source location and a decision in the log.

![The review desk shows two different email addresses for Mira in two Word tables.](assets/review.png)

## From ten files to one spreadsheet

The [five PDFs and five Word documents](examples/suppliers) contain 20 fictional records. Eleven are ready immediately. My six review decisions cover the remaining nine records.

| What I found | My decision | Rows in the spreadsheet |
| --- | --- | ---: |
| 11 contacts with no detected issues | Leave them on the ready list | 11 |
| Three exact pairs | Check all four fields and approve one copy of each | 3 |
| Two addresses for Mira | Hold both until confirmed | 0 |
| Ivo has no email | Set aside for follow-up | 0 |

**14 included + 3 extra copies removed + 3 held = 20 source records.** Your choices can change the totals. Compare [the spreadsheet](examples/reviewed.xlsx), [CSV](examples/reviewed.csv) and [decision log](examples/decisions.csv). The public sample replays saved Python output in your browser. The local app reads your own files.

## Run locally

Use Python 3.12. Download and unpack this repository, then run these commands from its root.

```sh
python -m venv .venv
```

Activate the environment with `.venv\Scripts\Activate.ps1` in Windows PowerShell or `source .venv/bin/activate` in macOS or Linux. Then run

```sh
python -m pip install -r requirements.txt
python app.py
```

1. Choose **Try 10 sample files**, or drop up to 20 PDF or DOCX files totalling up to 20 MB onto the page.
2. Check the original excerpt beside each flagged row. Approve one copy, include the displayed record or put it on hold. Use the Ready and Held tabs to change a decision.
3. Choose **View export** to download Excel, CSV or the decision log. The log includes the source file, location, review reason and decision for each extracted record.
4. Choose **Start over** to clear the batch. Stop the local server with Ctrl+C.

The server listens on the loopback interface. After installation the app needs no account, cloud service or language model. Temporary uploads are removed after reading. The server keeps up to eight batches in memory for up to an hour. Closing the tab alone does not clear the server’s copy. Use trusted documents on a personal computer.

## A bug worth testing

My first parser used only `Name` as a record boundary. A second contact labelled `Full Name` could silently overwrite the first person’s email, role and employer. [The regression test](tests/test_readers.py) now checks that both people keep their own fields. [The batch tests](tests/test_app.py) upload real files, reopen both exports and account for every decision.

```sh
python -m unittest discover -s tests -v
```

[Measured sample](measurement.json) · [Reader](readers.py) · [Review and export rules](review.py) · [Local server](app.py)

## Input and limits

- Use labelled contacts in selectable PDF text, Word paragraphs or simple Word tables with a name header. The output columns are full name, job title, company and email.
- The PDF reader can separate two clear columns. It warns about detected layout problems and pages without readable text. Complex directories may still need manual checking. No OCR, handwriting or phone extraction.
- Email checks cover basic syntax and conflicting values. They cannot establish who owns an address or whether it receives mail. A repeated name alone is insufficient to merge records.
- For one labelled file, `python extractor.py sample.pdf` still writes a timestamped CSV. That shortcut skips the interactive batch review. The [original PDF](sample.pdf) and [Word sample](sample.docx) remain available.
