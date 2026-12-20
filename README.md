# Financial Document Intake

Compare invoices and supporting documents with bank debits on your computer. Tesseract’s long short-term memory (LSTM) model reads scanned pages through optical character recognition (OCR). Python checks totals and balances with decimal arithmetic. You review each proposed match in Excel or JSON. The tool leaves the source files unchanged.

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

3. Save the sample ZIP in the repository folder. Extract the three fictional PDFs and create both reports in one pass. Each PDF contains a partial text layer, so the reader retries extraction from the page image.

   ~~~powershell
   Expand-Archive .\synthetic-inputs.zip -DestinationPath .\input
   .\.venv\Scripts\python.exe -m intake .\input --output .\output\review.xlsx --both --tessdata-dir .\tessdata
   ~~~

4. Open **Issues** and compare flagged values with the source pages. In **Field Evidence** and **Bank Transactions**, sort **Minimum OCR Word Score** in ascending order. Then open **Payment Review** to compare the invoice and debit references. **Proposed Matches** lists individual candidates and their locations.

The example produced 15 field locations, two transactions, and two proposals marked `ocr_review_needed` with Tesseract 5.5.3 and the Vietnamese and English models. Rerun with `--min-ocr-score 100` and a different output name to see the stricter cutoff withhold both proposals. Results can vary by model and layout.

## When a visible number differs from the PDF text

A white rectangle hides the last digit of invoice `000000127` in this [fictional batch](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-filled.zip). The page shows `00000012`. The receipt and statement also contain hidden characters. All three documents balance, yet a search would link the wrong references.

The reader checks selected PDF pages against a local OCR reading. It flagged four differences in this example and withheld both proposed matches. Open **PDF Conflicts** in the [example workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-filled-review.xlsx) to see each reading and its location. [Repeat the test with a matching control](docs/scan-checks.md#check-a-filled-shape-over-a-reference).

The reader checks for nonprinting text, large or fragmented scans, and images or filled shapes drawn over text. In JSON, `pdf_check_reason` identifies the trigger and `pdf_image_check` records the result. A disagreement, uncertain OCR, or missing model blocks proposals for that document. The `--force-pdf-ocr` option reads the rendered page alone and skips the comparison.

Checks cover dates, amounts, currencies, identifiers, and bank rows in order. If the row counts differ, the report shows both counts and skips individual row comparisons. Names and descriptions are outside the comparison. Some marks escape detection. Always check the original before accepting a match.

## Process another batch

Use one logical document per file, including multi-page PDFs or TIFFs. Put related files in the same directory. Keep source files and reports private, outside the repository. Save reports outside the input folder so that future runs skip prior workbooks. Choose a new report name each time on a filesystem that supports hard links, such as NTFS. The reader scans subfolders and leaves existing reports in place.

~~~powershell
.\.venv\Scripts\python.exe -m intake "C:\private\batch" --output "C:\private\review\batch.json" --both --progress-every 25 --tessdata-dir .\tessdata
~~~

The command creates `batch.json` and `batch.xlsx` from the same extraction. It prints a count every 25 files without listing names or amounts. Omit `--progress-every` for a final summary only. Omit `--both` to write just the named report.

If either name exists, the command stops before processing. If the second write fails, the first report remains available. Check the exit code and use a new name before retrying.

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

Tests use fictional XML, PDF, image, CSV, and Excel inputs. They cover paired exports, file conflicts, filled shapes and small images over printed references, conflicting PDF text layers, shadows, tilted scans, two-column forms, missing labels, conflicting currencies, duplicate records, ambiguous matches, and spreadsheet round-tripping. OCR tests require Tesseract and an installed English or Vietnamese model. Set `$env:TESSDATA_PREFIX = (Resolve-Path .\tessdata).Path` in the test shell to use the pinned models. The model setup tests use in-memory responses.
