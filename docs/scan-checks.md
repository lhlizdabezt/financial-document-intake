# Synthetic scan checks

Follow the [Windows setup instructions](../README.md#run-the-example-on-windows) first. Run all commands from the repository root. The tests below used Tesseract 5.5.3 with pinned Vietnamese and English models. They use fictional data and do not measure accuracy on business records.

## Check a filled shape over a reference

A PDF can contain a white rectangle drawn over the final character in a reference. Copying the text can recover that hidden character. Compare the [covered references](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-filled.zip) with the [control files](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-filled-clean.zip). Each pair of fictional pages renders identically at 300 dpi.

~~~powershell
Expand-Archive .\synthetic-filled.zip -DestinationPath .\filled
Expand-Archive .\synthetic-filled-clean.zip -DestinationPath .\filled-clean
.\.venv\Scripts\python.exe -m intake .\filled --output .\output\filled.xlsx --both --tessdata-dir .\tessdata
.\.venv\Scripts\python.exe -m intake .\filled-clean --output .\output\filled-clean.xlsx --both --tessdata-dir .\tessdata
~~~

| Source field | Searchable text under the shape | Visible value and OCR reading |
| --- | --- | --- |
| Invoice number | `000000127` | `00000012` |
| Invoice reference on receipt | `127` | `12` |
| Transfer reference on receipt | `TEST-REF-AX` | `TEST-REF-A` |
| First debit reference | `TEST-REF-AX` | `TEST-REF-A` |

Version 1.10.0 proposed two matches using the covered characters. Version 1.11.0 reported all four discrepancies and withheld both proposals. Both versions proposed the same two matches for manual review on the control files. See **PDF Conflicts** in the [workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-filled-review.xlsx) or `pdf_conflicts` in the [JSON report](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-filled-review.json).

The reader checks the order in which the PDF draws text and shapes. A filled path must have a bounding box at least 2 points wide and 2 points high after clipping to the page. The box must overlap at least 2 points horizontally and half the text height vertically. If more than 256 distinct qualifying boxes follow a text element, the reader requests OCR without checking individual overlaps.

Bounding boxes can include unpainted space. Transparent elements and complex shapes can trigger unnecessary checks. Thin marks, strokes, and smaller overlaps can escape this test. Compare important fields with the original document.

## Check a small image over a reference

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

## Check a searchable PDF against its scan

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

The pinned models flagged four differences across the three files and withheld both proposals. The matching set produced two proposals for manual review. See the [conflict workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-conflict-review.xlsx) or [JSON report](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-conflict-review.json).

Some scanners split a page into strips. To test this layout, repeat the commands with the [conflicting strips](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-tiles.zip) and [matching strips](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-tiles-clean.zip) in fresh folders. Replace the ZIP names and choose new input folders and report names for each run. Each strip covers one quarter of the page. Version 1.8.0 proposed two matches from the incorrect text. Version 1.9.0 flagged the four discrepancies and withheld both matches. The matching strips still produced two proposals for review.

## Check a shadow across the page

A shadow can hide digits even when the words around them have high OCR scores. Download the [three shaded images](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-shaded.zip). They simulate faded printing and a broad shadow across the same fictional documents. Run the comparison with the models from [step 2](../README.md#run-the-example-on-windows).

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

These results use the same Tesseract version and models as the [PDF example](../README.md#run-the-example-on-windows). They describe this test only. [Example workbook](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-shaded-review.xlsx) | [Example JSON](https://github.com/lhlizdabezt/financial-document-intake/releases/latest/download/synthetic-shaded-review.json)

## Check the effect of image alignment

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
