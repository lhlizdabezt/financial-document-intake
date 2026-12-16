# Financial Document Intake

This Python tool links payment receipts to invoices and bank debits for human review in Excel or JSON. It reads files locally, corrects shadows and tilted scans, and uses Tesseract's long short-term memory (LSTM) model for optical character recognition (OCR). It checks totals with decimal arithmetic and flags differences between searchable PDF text and visible figures.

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

### Check a searchable PDF against its scan

An invoice can balance even when the searchable text contains the wrong invoice number. Download the [conflicting PDFs](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-conflict.zip) and [matching PDFs](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-clean.zip). Both sets show the same three fictional pages. Only the searchable text differs.

~~~powershell
Expand-Archive .\synthetic-conflict.zip -DestinationPath .\conflict
Expand-Archive .\synthetic-clean.zip -DestinationPath .\clean
.\.venv\Scripts\python.exe -m intake .\conflict --output .\output\conflict.xlsx --tessdata-dir .\tessdata
.\.venv\Scripts\python.exe -m intake .\clean --output .\output\clean.xlsx --tessdata-dir .\tessdata
~~~

| Field | Visible on both scans | Searchable text in the conflicting set |
| --- | --- | --- |
| Invoice number | `00000012` | `00000017` |
| Receipt references | `12` and `TEST-REF-A` | `17` and `TEST-REF-X` |
| Bank debit reference | `TEST-REF-A` | `TEST-REF-X` |

The same models flagged four differences across the three files and withheld both proposals. The matching set produced two proposals for manual review. See the [conflict workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-conflict-review.xlsx) or [JSON report](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-conflict-review.json).

Some scanners split a page into strips. To test this layout, repeat the commands with the [conflicting strips](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-tiles.zip) and [matching strips](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-tiles-clean.zip) in fresh folders. Each strip covers one quarter of the page. Version 1.8.0 proposed two matches from the incorrect text. Version 1.9.0 flagged the four discrepancies and withheld both matches. The matching strips still produced two proposals for review.

For validated text, the reader checks the rendered page when image rectangles together cover at least half the page, counting overlap once. It also checks pages with nonprinting PDF text or more than 256 distinct image regions. Smaller visible overlays can escape detection. Compare the originals with **Issues** and **Documents**. The check covers dates, amounts, currency, identifiers, and ordered bank rows. It omits names and transaction descriptions.

In JSON, `pdf_check_reason` explains why the reader checked a page. The document result appears as `pdf_image_check` on each checked page. Only `agree` allows proposals, subject to all other checks. A mismatch (`conflict`), uncertain OCR (`uncertain`), or an unavailable model or timeout (`unavailable`) holds proposals. Partial text layers can fall back to OCR. The `--force-pdf-ocr` option reads only the rendered page and skips the comparison.

### Check a shadow across the page

A shadow can hide digits even when the words around them have high OCR scores. Download the [three shaded images](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-shaded.zip). They simulate faded printing and a broad shadow across the same fictional documents. Run the comparison with the models from step 2.

~~~powershell
Expand-Archive .\synthetic-shaded.zip -DestinationPath .\shaded
.\.venv\Scripts\python.exe -m intake .\shaded --output .\output\corrected.xlsx --tessdata-dir .\tessdata
.\.venv\Scripts\python.exe -m intake .\shaded --output .\output\uncorrected.xlsx --tessdata-dir .\tessdata --no-lighting-correction
~~~

| Result on the three shaded images | Correction off | Correction on |
| --- | --- | --- |
| Invoice number | `0000` | `00000012` |
| Amount paid | Unreadable | 108,000 VND |
| Bank transactions extracted | 0 | 2 |
| Payment proposals requiring review | 0 | 2 |

The reader estimates paper brightness across each page and adjusts local contrast when the background varies substantially. Look for **lighting corrected** in the **Documents** sheet or `lighting_corrected` in the JSON page record. Dark graphics can resemble shadows. Compare both reports with the original when checking numbers near a logo or stamp.

These results use the same Tesseract version and models as the PDF example. They describe this test only. [Example workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-shaded-review.xlsx) | [Example JSON](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-shaded-review.json)

### Check the effect of image alignment

Download the [three tilted scans](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-tilted.zip) of the same fictional documents. The invoice tilts 2.5 degrees clockwise, the receipt 3 degrees counterclockwise, and the statement 4 degrees clockwise. Compare the reports below.

~~~powershell
Expand-Archive .\synthetic-tilted.zip -DestinationPath .\tilted
.\.venv\Scripts\python.exe -m intake .\tilted --output .\output\aligned.xlsx --tessdata-dir .\tessdata
.\.venv\Scripts\python.exe -m intake .\tilted --output .\output\unaligned.xlsx --tessdata-dir .\tessdata --no-deskew
~~~

| Result on these three scans | Alignment off | Alignment on |
| --- | ---: | ---: |
| Fields with page and line references | 9 | 15 |
| Bank transactions extracted | 0 | 2 |
| Proposed matches requiring review | 0 | 2 |

With alignment off, the reader could not classify the receipt or reconstruct the bank rows. With alignment on, it identified the 108,000 VND debit and kept the 10,000 VND credit separate. These counts describe one synthetic example with the same models as the PDF run. They do not measure accuracy on real documents.

The reader compares row darkness across small rotations on a reduced copy. It applies a correction of 0.4 to 5 degrees only when horizontal text becomes more distinct. The **Documents** sheet shows the correction in **Extraction Methods**. In JSON, a positive `deskew_degrees_ccw` means counterclockwise. The original file stays unchanged. For perspective distortion or curved pages, try another scan.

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

**What if the title or a field is missing?** The reader can infer the type from a group of labels. It flags inferred types, conflicting fields, repeat files, and duplicate invoice identities. It withholds matches for inferred types, conflicting fields, and duplicate invoice identities. It skips repeated copies of identical files. A wide gap can separate two labeled fields on one line. Both fields retain the original row number. For a damaged PDF text layer, try `--force-pdf-ocr`. To specify a known statement layout, use `--document-kind bank_statement`.

**How does OCR handle uncertain text?** The reader can retry page segmentation and favors candidates that pass validation. It uses both installed languages when available. Select one with `--ocr-language vie` or `--ocr-language eng`. For a known clockwise rotation, set `--rotation` to 90, 180, or 270.

**What does a low score mean?** The lowest word score on each extracted line includes labels and descriptions. Any score below the cutoff blocks proposals involving that document. Use `--min-ocr-score` from 0 to 100, with a default of 60. The score prioritizes manual checks and does not estimate the probability of a correct transcription.

**What do the exit codes mean?** Exit 0 means the draft was saved and all files were readable. Exit 1 means the report could not be saved. Exit 2 means invalid arguments or at least one unreadable input. Always review a saved report for issues.

## Verify

~~~powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
~~~

Tests create fictional XML, PDF, image, CSV, and Excel inputs. They cover conflicting PDF text layers, shadows, tilted scans, two-column forms, missing labels, conflicting currencies, duplicate records, ambiguous matches, and spreadsheet round-tripping. OCR tests require Tesseract and an installed English or Vietnamese model. Set `$env:TESSDATA_PREFIX = (Resolve-Path .\tessdata).Path` in the test shell to use the pinned models. The model setup tests use in-memory responses.
