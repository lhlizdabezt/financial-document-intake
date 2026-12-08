# Financial Document Intake

A local Python tool that stages purchase invoices, payment evidence, and bank statements for review. It uses Tesseract's long short-term memory (LSTM) model to read scans, deterministic field extraction to build review candidates, and exact decimal arithmetic to check totals and balances. Review the results in Excel or consume the JSON report from another local tool.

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
| Bank statement PDF or image | Recognizable statement title and separate date, debit, and credit columns | Candidate transactions with source page and line numbers, opening and closing balance checks, and per-row checks when available |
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

4. Review the report against the original documents. In Excel, start with **Issues**, then check the document rows, VAT groups, bank transactions, period totals, field evidence, and proposed matches. Source references identify PDF or OCR page and extracted line numbers, or spreadsheet sheet and row numbers. Excel stores amounts as text to preserve exact decimal values and invoice references as text to retain leading zeros. Move confirmed values into the ERP workflow using the existing 33-column import workbook and company-specific posting mappings.

To reproduce the sample workbook, extract `synthetic-inputs.zip` and pass the extracted folder to the command with a new `.xlsx` output path. The **Bank Transactions** sheet shows one debit and one credit. The **Proposed Matches** sheet links the receipt to the invoice and to the bank debit. Both proposals are marked `ocr_review_needed` and include the source filename. The bank match also includes the page and line for the debit. The same results are available in the [JSON review report](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-review.json).

## Review logic

- **Invoice identity** uses seller tax ID, series, and invoice number. For common Vietnamese layouts, the tool can read an invoice number near its series and distinguish a generic tax code in the seller block from a tax code in the buyer block. Repeated source bytes and repeated identities are surfaced for review.
- **Invoice totals** compare subtotal plus VAT with the stated total. When the XML supplies VAT groups, group amounts are checked against the corresponding invoice totals.
- **Statement balances** compare the opening balance plus credits minus debits with the closing balance. Running balances and ascending transaction dates are checked when the source layout supplies them. Conflicting currency codes on statement amounts block payment-match proposals, even when the arithmetic balances.
- **Supporting records** propose a match when the invoice or transfer reference, amount, and currency agree with a candidate in the same batch and the records pass the relevant field checks. Conflicting currency codes within an invoice or supporting document prevent a proposal. A proposal is marked `ambiguous` when a supporting record has multiple possible targets or multiple supporting records point to the same target. Otherwise, proposals that rely on OCR are marked `ocr_review_needed`. Keep related files in one input folder if cross-document proposals are needed.
- **PDF text layers** are checked first. If extraction or reconciliation needs review and an image covers at least half the page, intake retries those pages with local OCR. It keeps the original result when the model is unavailable or the retry yields no stronger candidate.
- **OCR candidates** remain flagged for comparison with the original page. The tool checks both geometric rows and Tesseract's own text lines so neighboring blocks can remain separate. If a bank scan has extraction or balance issues, intake can retry with alternate Tesseract segmentation modes. It prioritizes results that pass the field and reconciliation checks, then considers the number of extracted rows and fields. Median OCR word confidence is a model score that can help prioritize review.

The tool reads local files and starts a local OCR process. The reports contain extracted financial values, references, source filenames, and hashes. Store them with the original records and keep those files outside version control. The source repository uses synthetic examples and tests.

## Common questions

**What happens to a distorted scan or unfamiliar bank layout?** The report flags extraction errors, missing fields, and reconciliation issues. Use an upright, sufficiently sharp crop and compare extracted fields against the page. Split combined documents before intake.

**What if a valid payment covers several invoices?** The current match rule handles one exact amount and reference at a time. Review bulk payments, partial payments, refunds, renumbered files, and foreign exchange manually.

**Which output should I use?** Choose `.xlsx` for manual review in Excel and `.json` for a local program that consumes structured data. Both are draft evidence reports. Use your established ERP workbook for account mappings, voucher numbers, and import formatting.

**What do the exit codes mean?** Exit 0 means the draft report was saved and files were readable. Exit 1 means saving failed. Exit 2 means invalid invocation or at least one unreadable document. When a report was saved, check its issues regardless of the exit code.

## Verify

~~~powershell
python -m unittest discover -s tests -v
~~~

The tests build their own e-invoice XML, receipt PDFs, bank statements, and scan images. They check debit and credit parsing, dates, duplicate handling, failed inputs, match proposals, currency conflicts, and spreadsheet round-tripping. The OCR tests cover image files, raster PDFs, and PDFs with a partial text layer. They require Tesseract and either the English or Vietnamese model. Compare results against the original documents when reviewing a new layout.
