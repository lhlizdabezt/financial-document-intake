# Financial Document Intake

This Python tool reads purchase invoices, payment records, and bank statements locally. Tesseract's long short-term memory (LSTM) model reads scans. The program extracts labeled fields, checks totals and balances with decimal arithmetic, and proposes links between documents. Review the results in Excel or use the JSON report in a local application.

![Local document review workflow](docs/document-review.svg)

Download the [synthetic PDFs](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-inputs.zip) and the [Excel review workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-review.xlsx) for a worked example covering one invoice, one payment receipt, and a two-transaction bank statement. Each PDF has a partial text layer. Tesseract recovers the remaining fields from the page image.

![Synthetic bank statement with separate debit, credit, and running-balance columns](docs/synthetic-statement.png)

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

## Inputs and outputs

| Input | Expected structure | Review output |
| --- | --- | --- |
| Vietnamese e-invoice XML | Structured invoice XML with a DLHDon element | Invoice identity, dates, currency, parties, subtotal, VAT, total, and any available VAT groups |
| Invoice or supporting-document PDF, JPEG, PNG, TIFF, or BMP | One invoice, payment receipt, payment voucher, delivery note, purchase order, or similar document | Labeled fields with source page and line numbers |
| Bank statement PDF or image | Statement title or balance labels and separate date, debit, and credit columns | Candidate transactions with source page and line numbers, opening and closing balance checks, and per-row checks when available |
| Bank statement CSV or XLSX | Date, Debit, and Credit headers, with optional Description, Reference, and Balance columns | Candidate transactions with sheet or CSV row numbers |
| Unrecognized input | Unsupported title, schema, or layout | Review flag when the format is supported, with successful documents in the same batch retained |

Use one logical document per file. A multi-page PDF or TIFF can contain one logical document. For bank CSV and XLSX, put Currency, Opening Balance, and Closing Balance in two-cell rows. Vietnamese reconciliation workbooks can supply separate transaction and period-summary sheets using named deposit, withdrawal, date, and reference columns. The intake checks each period's balances, row count, and movement totals. Use a separate file for each account statement. Text dates accept ISO format or day-first dates with a four-digit year. Excel date cells are accepted directly. Monetary strings follow the selected number format and are serialized as decimal strings in JSON.

## Run locally

1. Install Python 3.12 or later, then create an environment in the repository.

   ~~~powershell
   python -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   ~~~

2. For images and scanned PDFs, install Tesseract 5 on your PATH. The tool uses the installed Vietnamese and English models by default. If both are installed, it uses <code>vie+eng</code>. Select a specific model with <code>--ocr-language vie</code> or <code>--ocr-language eng</code>. Install <code>osd</code> for orientation detection, or use the rotation setting below. Use <code>tesseract --list-langs</code> to check the available models. Pass <code>--tessdata-dir</code> if your models are stored elsewhere. [Tesseract installation and model documentation](https://tesseract-ocr.github.io/tessdoc/)

3. Point the command at a single file or an input directory. Use a fresh report name outside the source folder on a local filesystem that supports hard links, such as NTFS.

   ~~~powershell
   .\.venv\Scripts\python.exe -m intake "C:\private\purchase-invoices" --output "C:\private\review\invoices.xlsx" --tessdata-dir "C:\tools\tessdata"
   .\.venv\Scripts\python.exe -m intake "C:\private\statements" --output "C:\private\review\bank.json" --default-currency VND
   ~~~

   Use <code>--number-format en-US</code> for US-style monetary strings. If the source contains no currency label, set <code>--default-currency</code> only when the source batch shares that currency. If fields remain missing in a PDF with damaged text, rerun it with <code>--force-pdf-ocr</code>. Start a separate batch with <code>--rotation 90</code>, <code>180</code>, or <code>270</code> for pages that need a known clockwise rotation. Use <code>--document-kind bank_statement</code> for a batch of known statement pages with unrecognized titles.

4. Check **Issues** first. In **Field Evidence** and **Bank Transactions**, sort **Minimum OCR Word Score** from lowest to highest. Compare each flagged line with the original page. Then review VAT groups, period totals, and proposed matches. For spreadsheets, the evidence identifies the sheet and row. Excel stores amounts and references as text to preserve decimal values and leading zeros.

## Try the sample

Download [synthetic-inputs.zip](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-inputs.zip) to the repository folder. Run the two commands below with the environment from step 1.

~~~powershell
Expand-Archive .\synthetic-inputs.zip -DestinationPath .\input
.\.venv\Scripts\python.exe -m intake .\input --output .\output\review.xlsx
~~~

The [sample workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-review.xlsx) and [JSON report](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-review.json) contain 15 field locations and two bank transactions. The receipt refers to a 108,000 VND invoice and the debit for the same amount. Both proposed matches carry the status `ocr_review_needed`. OCR output can vary by engine and language model.

To see the effect of a stricter review setting, run the same batch with `--min-ocr-score 100` and a new output name. With Tesseract 5.5.3 and the Vietnamese model, the sample retained all extracted values and withheld both proposals.

## Review logic

- **Missing titles** trigger a check for groups of English or Vietnamese field labels. For example, a subtotal, tax, total, and seller tax ID suggest an invoice. The tool flags inferred types for review and excludes them from payment proposals. Conflicting clues leave the type unknown.
- **Invoice identity** uses seller tax ID, series, and invoice number. For common Vietnamese layouts, the tool can read an invoice number near its series and distinguish a generic tax code in the seller block from a tax code in the buyer block. Repeated source bytes and repeated identities are surfaced for review.
- **Invoice totals** compare subtotal plus VAT with the stated total. When the XML supplies VAT groups, group amounts are checked against the corresponding invoice totals.
- **Statement balances** compare the opening balance plus credits minus debits with the closing balance. Running balances and ascending transaction dates are checked when the source layout supplies them. Conflicting currency codes on statement amounts block payment-match proposals, even when the arithmetic balances.
- **Supporting records** propose a match when the invoice or transfer reference, amount, and currency agree with a candidate in the same batch and the records pass the relevant field checks. Conflicting currency codes within an invoice or supporting document prevent a proposal. A proposal is marked `ambiguous` when a supporting record has multiple possible targets or multiple supporting records point to the same target. Otherwise, proposals that rely on OCR are marked `ocr_review_needed`. Keep related files in one input folder if cross-document proposals are needed.
- **PDF text layers** are checked first. If extraction or reconciliation needs review and an image covers at least half the page, intake retries those pages with local OCR. It keeps the original result when the model is unavailable or the retry yields no stronger candidate.
- **OCR layout** uses geometric rows to preserve bank columns and Tesseract lines to separate adjacent text blocks. For scans with extraction or balance issues, the tool can retry with different page segmentation modes. It favors results that pass validation before considering how many fields or rows were extracted.
- **OCR scores** summarize the page median and the lowest word score on each extracted field line or transaction row. The minimum includes labels and descriptions. If any scored line falls below 60, the tool flags that line and withholds proposals involving the entire document. Set `--min-ocr-score` to an integer from 0 to 100 to adjust the cutoff. Scores help prioritize review and do not measure the probability that a value is correct. Every OCR page still requires review. JSON records the line score as `min_word_confidence` in the corresponding evidence object. Native text and structured input have no OCR score.

The tool reads local files and starts a local OCR process. The reports contain extracted financial values, references, source filenames, and hashes. Store them with the original records and keep those files outside version control. The source repository uses synthetic examples and tests.

## Common questions

**What happens to a distorted scan or unfamiliar bank layout?** The report flags extraction errors, missing fields, and reconciliation issues. Use an upright, sufficiently sharp crop and compare extracted fields against the page. Split combined documents before intake.

**What if a valid payment covers several invoices?** The current match rule handles one exact amount and reference at a time. Review bulk payments, partial payments, refunds, renumbered files, and foreign exchange manually.

**Which output should I use?** Choose `.xlsx` for manual review in Excel and `.json` for another program. Both outputs are drafts. The tool does not post transactions to an accounting system.

**What do the exit codes mean?** Exit 0 means the draft report was saved and files were readable. Exit 1 means saving failed. Exit 2 means invalid invocation or at least one unreadable document. When a report was saved, check its issues regardless of the exit code.

## Verify

~~~powershell
python -m unittest discover -s tests -v
~~~

The tests build their own e-invoice XML, receipt PDFs, bank statements, and scan images. They check debit and credit parsing, dates, duplicate handling, failed inputs, match proposals, currency conflicts, and spreadsheet round-tripping. The OCR tests cover image files, raster PDFs, and PDFs with a partial text layer. They require Tesseract and either the English or Vietnamese model. Compare results against the original documents when reviewing a new layout.
