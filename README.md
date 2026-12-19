# Financial Document Intake

This Python tool compares invoices, payment receipts, and bank statements locally. Tesseract’s long short-term memory (LSTM) model reads scanned pages through optical character recognition (OCR). Python checks totals with decimal arithmetic and proposes payment matches for review in Excel or JSON.

![Local document review workflow](docs/document-review.svg)

## Worked example

A receipt for 108,000 VND refers to invoice 12 and transfer TEST-REF-A. The invoice shows 100,000 VND before tax and 8,000 VND in value-added tax (VAT). The statement shows a matching debit and a separate credit, which the tool excludes from payment proposals. The sample files use Vietnamese number formatting, so `108.000` means 108,000.

[Sample PDFs](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-inputs.zip) | [Excel workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-review.xlsx) | [JSON report](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-review.json)

<table>
  <tr>
    <th scope="col">Synthetic invoice</th>
    <th scope="col">Synthetic payment receipt</th>
  </tr>
  <tr>
    <td><img src="docs/synthetic-invoice.png" alt="Invoice with a subtotal, VAT, and a 108,000 VND total" width="320"></td>
    <td><img src="docs/synthetic-receipt.png" alt="Payment receipt with invoice and transfer references" width="320"></td>
  </tr>
</table>

![Synthetic bank statement with separate debit, credit, and running balance columns](docs/synthetic-statement.png)

## Run the example on Windows

1. Install Python 3.12 or later and [Tesseract 5](https://tesseract-ocr.github.io/tessdoc/Installation.html). Make sure `tesseract --version` works in PowerShell. From the repository folder, create an environment and install the Python packages.

   ~~~powershell
   python -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   ~~~

2. For a reproducible OCR setup, run the optional [model installer](tools/install_ocr_models.py). It downloads English, Vietnamese, and orientation data from a [pinned Tesseract revision](https://github.com/tesseract-ocr/tessdata_best/tree/e12c65a915945e4c28e237a9b52bc4a8f39a0cec). It checks the SHA-256 digest of each download and preserves existing files. If you already have suitable models, skip this step and omit `--tessdata-dir` to use the system installation.

   ~~~powershell
   .\.venv\Scripts\python.exe .\tools\install_ocr_models.py
   tesseract --tessdata-dir .\tessdata --list-langs
   ~~~

3. Save the sample ZIP in the repository folder. Extract the three fictional PDFs and create a workbook. Each PDF contains a partial text layer, so the reader retries extraction from the page image.

   ~~~powershell
   Expand-Archive .\synthetic-inputs.zip -DestinationPath .\input
   .\.venv\Scripts\python.exe -m intake .\input --output .\output\review.xlsx --tessdata-dir .\tessdata
   ~~~

4. Open **Issues** and compare flagged values with the source pages. In **Field Evidence** and **Bank Transactions**, sort **Minimum OCR Word Score** in ascending order. Then open **Payment Review** to compare the invoice and debit references. **Proposed Matches** lists individual candidates and their locations.

The example produced 15 field locations, two transactions, and two proposals marked `ocr_review_needed` with Tesseract 5.5.3 and the Vietnamese and English models. Rerun with `--min-ocr-score 100` and a different output name to see the stricter cutoff withhold both proposals. Results can vary by model and layout.

## When a visible number differs from the PDF text

A small image can cover an invoice number without changing the searchable text. In this [three-file example](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-overlay.zip), the invoice, receipt, and statement balance. A text search links all three to the wrong references.

| Field | Searchable text | Local OCR |
| --- | --- | --- |
| Invoice number | `00000017` | `00000012` |
| Invoice reference on receipt | `17` | `12` |
| Transfer reference on receipt | `TEST-REF-X` | `TEST-REF-A` |
| First debit reference | `TEST-REF-X` | `TEST-REF-A` |

Download the example above and the [matching control](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-overlay-clean.zip). Each pair of pages renders identically at 300 dpi. Only the underlying references differ.

~~~powershell
Expand-Archive .\synthetic-overlay.zip -DestinationPath .\overlay
Expand-Archive .\synthetic-overlay-clean.zip -DestinationPath .\control
.\.venv\Scripts\python.exe -m intake .\overlay --output .\output\overlay.xlsx --tessdata-dir .\tessdata
.\.venv\Scripts\python.exe -m intake .\control --output .\output\control.xlsx --tessdata-dir .\tessdata
~~~

On the conflicting set, version 1.9.0 proposed two matches. Version 1.10.0 flagged the four differences above and withheld both proposals. On the control set, version 1.10.0 proposed both matches for OCR review. The images covered less than 0.5% of each page. This comparison used the same setup as the worked example.

Open **PDF Conflicts** in the [sample workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-overlay-review.xlsx) or `pdf_conflicts` in the [JSON report](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-overlay-review.json). The sheet and JSON list appear only when values differ. They show both readings, with page and line numbers when available. Blank values indicate missing readings. The original extracted fields stay intact.

For a PDF with mixed page types, pages outside the check retain their searchable text in both readings. If transaction counts differ, the tool reports both counts and skips row comparisons because the remaining rows may no longer align. Check each discrepancy against the source before accepting a payment link.

The tool checks searchable PDFs when an image overlaps previously drawn text, image regions cover at least half a page, the page has more than 256 distinct image regions, or it contains nonprinting text. The check uses bounding rectangles, so a transparent logo can trigger an extra read. Vector shapes can escape detection. The comparison covers dates, amounts, currencies, identifiers, and ordered bank rows. Names and descriptions are outside its scope.

The JSON field `pdf_check_reason` identifies the page condition. The document result appears as `pdf_image_check` on checked pages. Only `agree` allows proposals, subject to the other checks. A conflict, uncertain OCR, or unavailable model holds proposals. Use `--force-pdf-ocr` to read the visible page alone and skip the comparison.

For more examples, see [full-page scans, tiled pages, shadows, and skew](docs/scan-checks.md).

## Process another batch

Use one logical document per file, including multi-page PDFs or TIFFs. Put related files in the same directory. Keep source files and reports private, outside the repository. Choose a new report name each time on a filesystem that supports hard links, such as NTFS. The reader scans subfolders and leaves existing reports in place.

~~~powershell
.\.venv\Scripts\python.exe -m intake "C:\private\batch" --output "C:\private\review\batch.json" --tessdata-dir .\tessdata
~~~

| Input | Expected structure | What the reader checks |
| --- | --- | --- |
| Vietnamese e-invoice XML | A DLHDon element with header and body | Seller tax ID, series, invoice number, subtotal, VAT groups, and total |
| Invoice or supporting record in PDF, JPEG, PNG, TIFF, or BMP | English or Vietnamese labels on an invoice, receipt, payment voucher, delivery note, or purchase order | Dates, amounts, currency, parties, and references |
| Scanned or text-based bank statement | Date, debit, and credit columns with opening and closing balances | Transaction order, running balances when available, and the final balance |
| Bank CSV or XLSX | Date, Debit, and Credit headers, with optional Description, Reference, and Balance columns | Amounts and balances by source row, plus period totals for supported Vietnamese reconciliation workbooks |

CSV exports can use commas, semicolons, or tabs. The reader checks the transaction header even when balance rows have fewer columns. Use a separate statement per account. Enter Currency, Opening Balance, and Closing Balance in two-cell rows. Dates can be Excel date cells, ISO dates, or day-first dates with four-digit years. Use `--number-format en-US` for amounts such as `1,234.50`. The default is `vi-VN`. Set `--default-currency VND` only when all unlabeled values in the batch use that currency. JSON stores amounts as decimal strings. Excel preserves monetary values and reference numbers as text.

## Read the payment review

Each supporting record gets one row in **Payment Review**. In JSON, `payment_review` contains `invoice_status` and `debit_status` for the same source file. Invoice numbers ignore leading zeros when entirely numeric. Transfer references preserve leading zeros. Both comparisons require the same amount and currency.

| Status | What to check |
| --- | --- |
| `unique_candidate` | One eligible target matched. Check its source and date before using the result. |
| `ocr_review_needed` | At least one side used OCR. Verify the page image. |
| `ambiguous` | Multiple targets match or two supporting records point to one target. Review **Proposed Matches**. |
| `missing_reference` | The supporting record lacks the corresponding reference. |
| `check_support` | Check the supporting record for validation issues, missing currency, or a nonpositive amount. |
| `check_target` | At least one exact match failed a review check. The tool withholds that proposal even if another match passed. Check **Issues**. |
| `amount_or_currency_differs` | Another eligible record has the reference but a different amount or currency. |
| `no_candidate` | The batch has no qualifying invoice or debit for that reference. |

All proposals require human review. Check partial payments, combined payments, refunds, and foreign exchange manually. The tool never posts entries to a ledger.

## Common questions

**What if the title or a field is missing?** The reader can infer the type from a group of labels. It flags inferred types, conflicting fields, repeat files, and duplicate invoice identities. It withholds matches for inferred types, conflicting fields, and duplicate invoice identities. It skips repeated copies of identical files. A wide gap can separate two labeled fields on one line. Both fields retain the original row number. To specify a known statement layout, use `--document-kind bank_statement`.

**How does OCR handle uncertain text?** The reader can retry page segmentation and favors candidates that pass validation. It uses both installed languages when available. Select one with `--ocr-language vie` or `--ocr-language eng`. For a known clockwise rotation, set `--rotation` to 90, 180, or 270.

**What does a low score mean?** The lowest word score on each extracted line includes labels and descriptions. Any score below the cutoff blocks proposals involving that document. Use `--min-ocr-score` from 0 to 100, with a default of 60. The score prioritizes manual checks and does not estimate the probability of a correct transcription.

**What do the exit codes mean?** Exit 0 means the draft was saved and all files were readable. Exit 1 means the report could not be saved. Exit 2 means invalid arguments or at least one unreadable input. Always review a saved report for issues.

## Verify

~~~powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
~~~

Tests use fictional XML, PDF, image, CSV, and Excel inputs. They cover small images over printed references, conflicting PDF text layers, shadows, tilted scans, two-column forms, missing labels, conflicting currencies, duplicate records, ambiguous matches, and spreadsheet round-tripping. OCR tests require Tesseract and an installed English or Vietnamese model. Set `$env:TESSDATA_PREFIX = (Resolve-Path .\tessdata).Path` in the test shell to use the pinned models. The model setup tests use in-memory responses.
