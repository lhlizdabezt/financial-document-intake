"""Render a private review workbook from the same draft used for JSON."""

from decimal import Decimal

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


IDENTITY = ("date", "invoice_number", "series", "seller", "seller_tax_id", "buyer",
            "buyer_tax_id", "counterparty", "document_reference", "invoice_reference",
            "transfer_reference")
AMOUNTS = ("currency", "subtotal", "tax", "total", "opening_balance", "closing_balance")
TRANSACTION = ("date", "description", "reference", "debit", "credit", "balance")
PERIOD = ("start_date", "end_date", "row_count", "opening_balance", "closing_balance",
          "total_debit", "total_credit")


def locator(evidence):
    if "page" in evidence:
        label = "OCR line" if evidence.get("layout") == "tesseract-lines" else "line"
        return f"Page {evidence['page']}, {label} {evidence['line']}"
    if "sheet" in evidence:
        return f"{evidence['sheet']}, row {evidence['row']}"
    return ""


def append(sheet, values):
    normalized = [format(value, "f") if isinstance(value, Decimal) else value for value in values]
    sheet.append([ILLEGAL_CHARACTERS_RE.sub(" ", value) if isinstance(value, str) else value
                  for value in normalized])
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            # An OCR or spreadsheet string can start with an Excel formula prefix.
            cell.data_type = "s"


def payment_sheet(workbook, report):
    """Display both sides of a payment together, even when one side is missing."""
    sheet = workbook.create_sheet("Payment Review")
    append(sheet, ("Supporting Document", "Date", "Amount", "Currency",
                   "Invoice Reference", "Invoice Status", "Invoice",
                   "Transfer Reference", "Debit Status", "Statement", "Debit Evidence"))
    documents = {record["source"]: record["fields"] for record in report["documents"]}
    single = {(item["source"], item["matched_by"]): item["targets"][0]
              for item in report["proposed_matches"] if item["status"] != "ambiguous"}
    for entry in report.get("payment_review", []):
        source = entry["source"]
        fields = documents[source]
        invoice = single.get((source, "invoice_reference"))
        debit = single.get((source, "transfer_reference"), {})
        append(sheet, (source, fields.get("date"), fields.get("total"), fields.get("currency"),
                       fields.get("invoice_reference"), entry["invoice_status"], invoice,
                       fields.get("transfer_reference"), entry["debit_status"],
                       debit.get("source"), locator(debit)))


def pdf_conflict_sheet(workbook, report):
    """Show both readings without promoting either to a corrected value."""
    sheet = None
    for record in report["documents"]:
        for item in record.get("pdf_conflicts", []):
            if sheet is None:
                sheet = workbook.create_sheet("PDF Conflicts")
                append(sheet, ("Source", "Field", "PDF Text", "Text Location", "Rendered Reading",
                               "Rendered Location", "Minimum OCR Word Score"))
            position = item["rendered_location"] or {}
            append(sheet, (record["source"], item["field"], item["text_value"],
                           locator(item["text_location"] or {}), item["rendered_value"],
                           locator(position), position.get("min_word_confidence")))


def save_workbook(report, stream):
    workbook = Workbook()
    documents = workbook.active
    documents.title = "Documents"
    workbook.properties.title = "Financial Document Review"
    workbook.properties.description = "Draft extraction and reconciliation results for manual review."
    vat_groups = workbook.create_sheet("VAT Groups")
    transactions = workbook.create_sheet("Bank Transactions")
    periods = workbook.create_sheet("Bank Periods")
    provenance = workbook.create_sheet("Field Evidence")
    issues = workbook.create_sheet("Issues")
    matches = workbook.create_sheet("Proposed Matches")

    append(documents, ("Source", "Document Type", "Review Status", *(key.replace("_", " ").title().replace(" Id", " ID")
           for key in (*IDENTITY, *AMOUNTS)), "Extraction Methods", "SHA-256"))
    append(vat_groups, ("Source", "VAT Rate", "Taxable Base", "Tax"))
    append(transactions, ("Source", "Date", "Description", "Reference", "Debit", "Credit",
                          "Running Balance", "Currency", "Evidence", "Unrecognized Amount Fields",
                          "Minimum OCR Word Score"))
    append(periods, ("Source", "Start Date", "End Date", "Row Count", "Opening Balance",
                     "Closing Balance", "Total Debit", "Total Credit", "Currency", "Evidence"))
    append(provenance, ("Source", "Field", "Evidence", "Minimum OCR Word Score"))
    append(issues, ("Source", "Document Type", "Issue"))
    append(matches, ("Supporting Document", "Matched By", "Review Status", "Target", "Evidence"))

    for record in report["documents"]:
        source, kind, fields = record["source"], record["kind"], record["fields"]
        method_summary = "; ".join(describe_method(method) for method in record["methods"])
        append(documents, (source, kind, record["status"], *(fields.get(key) for key in (*IDENTITY, *AMOUNTS)),
                           method_summary, record["sha256"]))
        for group in fields.get("vat_groups", []):
            append(vat_groups, (source, group["vat_rate"], group["base"], group["tax"]))
        for row in fields.get("transactions", []):
            append(transactions, (source, *(row.get(key) for key in TRANSACTION), fields.get("currency"),
                                  locator(row["evidence"]), ", ".join(row["invalid_amounts"]),
                                  row["evidence"].get("min_word_confidence")))
        for period in fields.get("periods", []):
            append(periods, (source, *(period.get(key) for key in PERIOD), fields.get("currency"),
                             locator(period["evidence"])))
        for name, evidence in record["evidence"].items():
            if isinstance(evidence, dict):
                append(provenance, (source, name, locator(evidence), evidence.get("min_word_confidence")))
            else:
                append(provenance, (source, name, evidence, None))
        for issue in record["issues"]:
            append(issues, (source, kind, issue))

    for proposal in report["proposed_matches"]:
        for target in proposal["targets"]:
            source, evidence = (target["source"], locator(target)) if isinstance(target, dict) else (target, "")
            append(matches, (proposal["source"], proposal["matched_by"], proposal["status"], source, evidence))

    payment_sheet(workbook, report)
    pdf_conflict_sheet(workbook, report)
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "B2"
        sheet.auto_filter.ref = sheet.dimensions
        sheet.row_dimensions[1].height = 30
        for column, cells in enumerate(sheet.columns, 1):
            header, *body = cells
            header.fill = PatternFill("solid", fgColor="233D4D")
            header.font = Font(color="FFFFFF", bold=True)
            header.alignment = Alignment(wrap_text=True, vertical="center")
            length = max((len(str(cell.value)) for cell in body if cell.value is not None),
                         default=0)
            width = max(len(header.value) + 4, min(length + 3, 54))
            sheet.column_dimensions[get_column_letter(column)].width = width
            for cell in body:
                if isinstance(cell.value, str) and len(cell.value) + 2 > width:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

    workbook.save(stream)
    workbook.close()


def describe_method(method):
    label = method["method"]
    if page := method.get("page"):
        label = f"Page {page}: {label}"
    if (confidence := method.get("median_word_confidence")) is not None:
        label += f" (median confidence {confidence:g})"
    if check := method.get("pdf_image_check"):
        label += f" (OCR comparison: {check})"
    if reason := method.get("pdf_check_reason"):
        label += f" ({reason})"
    if method.get("lighting_corrected"):
        label += " (lighting corrected)"
    if angle := method.get("deskew_degrees_ccw"):
        direction = "counterclockwise" if angle > 0 else "clockwise"
        label += f" (deskewed {abs(angle):g} degrees {direction})"
    return label
