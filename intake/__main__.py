"""Batch financial document intake. No network clients or ERP writes."""

import argparse
import hashlib
import json
import os
import subprocess
import sys
from collections import defaultdict
from dataclasses import replace
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile

from .extract import (CURRENCY_CODES, bank_document, classify, table_statement,
                      text_document, xml_invoice)
from .readers import SUPPORTED, TABLES, DocumentReadError, OCR, read_pages, read_tables
from .workbook import save_workbook

OCR_FALLBACK_ISSUE = "OCR page segmentation fallback used"
PDF_IMAGE_FALLBACK_ISSUE = "PDF page image used for OCR fallback"
OCR_REVIEW_PREFIX = "Compare OCR values with source page "
LOW_SCORE_PREFIX = "Low OCR score for "
DEFAULT_MIN_OCR_SCORE = 60


def sha256(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def invoice_identity(record):
    fields = record["fields"]
    if record["kind"] != "invoice":
        return None
    keys = [fields.get(name) for name in ("seller_tax_id", "series", "invoice_number")]
    if not all(keys):
        return None
    seller, series, number = (value.replace(" ", "").upper() for value in keys)
    if number.isdigit():
        number = number.lstrip("0") or "0"
    return seller, series, number


def reference_number(value):
    if not value:
        return ""
    value = str(value).strip().upper()
    return (value.lstrip("0") or "0") if value.isdigit() else value


PDF_CHECK_FIELDS = {
    "invoice": ("invoice_number", "series", "date", "seller_tax_id", "buyer_tax_id",
                "subtotal", "tax", "total", "currency"),
    "supporting_document": ("date", "document_reference", "invoice_reference",
                            "transfer_reference", "total", "currency"),
    "bank_statement": ("opening_balance", "closing_balance", "currency"),
}


def pdf_conflicts(native, rendered):
    """Keep both readings and their independent locations for manual comparison."""
    def difference(field, left, right, left_position=None, right_position=None):
        return {"field": field, "text_value": left, "rendered_value": right,
                "text_location": left_position, "rendered_location": right_position}

    kind, fields = native[:2]
    other_kind, other = rendered[:2]
    if kind != other_kind:
        yield difference("document type", kind, other_kind)
        return
    positions = native[2] if len(native) > 2 else {}
    other_positions = rendered[2] if len(rendered) > 2 else {}
    for key in PDF_CHECK_FIELDS[kind]:
        # Identifiers retain leading zeros. Amounts use decimal equality.
        if fields.get(key) != other.get(key):
            yield difference(key, fields.get(key), other.get(key),
                             positions.get(key), other_positions.get(key))
    rows, other_rows = fields.get("transactions", []), other.get("transactions", [])
    if len(rows) != len(other_rows):
        # A missing row shifts later indices. Never pair rows across that gap.
        yield difference("transaction count", len(rows), len(other_rows))
        return
    for index, (left, right) in enumerate(zip(rows, other_rows), 1):
        for key in ("date", "reference", "debit", "credit", "balance"):
            if left.get(key) != right.get(key):
                yield difference(f"transaction {index} {key}", left.get(key), right.get(key),
                                 left.get("evidence"), right.get("evidence"))


def pdf_disagreements(native, rendered):
    """Retain the field-only comparison interface for existing callers."""
    for item in pdf_conflicts(native, rendered):
        yield item["field"]


def check_pdf_text(path, pages, native, options, conflicts=None):
    """Keep the text layer and hold proposals if its scan cannot corroborate it."""
    _, _, _, issues, methods = native
    checked = {page.number: page.pdf_check_reason for page in pages if page.pdf_check_reason}
    try:
        attempt = replace(options.ocr, retry_pdf_image=True)
        rendered = process_pages(read_pages(path, attempt), options)
    except (DocumentReadError, subprocess.TimeoutExpired):
        status = "unavailable"
        issues.append("PDF image check unavailable. Compare the text with the visible page.")
    else:
        differences = list(pdf_conflicts(native, rendered))
        if conflicts is not None:
            conflicts.extend(differences)
        warnings = [issue for issue in rendered[3] if not issue.startswith(OCR_REVIEW_PREFIX)]
        status = "conflict" if differences else "uncertain" if warnings else "agree"
        issues.extend(f"PDF text and OCR disagree on {item['field']}" for item in differences)
        issues.extend(f"PDF image check: {warning}" for warning in warnings)
        issues.extend(ocr_review_issue(number) for number in sorted(checked))
    for method in methods:
        if method["page"] in checked:
            method["pdf_image_check"] = status
            method["pdf_check_reason"] = checked[method["page"]]
    return native


def process_file(path, options, *, conflicts=None):
    suffix = path.suffix.casefold()
    if suffix == ".xml":
        kind, fields, evidence, issues = xml_invoice(path)
        return kind, fields, evidence, issues, [{"method": "structured-xml"}]
    if suffix in TABLES:
        fields, evidence, issues = table_statement(read_tables(path), options.number_format,
                                                  options.default_currency)
        return "bank_statement", fields, evidence, issues, [{"method": "structured-table"}]

    pages = read_pages(path, options.ocr)
    result = process_pages(pages, options)
    kind, _, _, issues, methods = result
    retry_pdf_image = any(page.pdf_check_reason for page in pages)
    # A searchable PDF can pass all arithmetic checks while its hidden text
    # disagrees with the image. Never silently substitute a second reading.
    if retry_pdf_image and kind in PDF_CHECK_FIELDS and extraction_rank(result)[1]:
        return check_pdf_text(path, pages, result, options, conflicts)
    if not retry_pdf_image and not any(source["method"] == "tesseract-lstm" for source in methods):
        return result

    # A uniform text block can recover labels missed by sparse and automatic
    # segmentation on receipts and invoices as well as on statements.
    fallback_modes = ("3", "6")
    if retry_pdf_image:
        fallback_modes = (options.ocr.segmentation, *fallback_modes)
    selected = options.ocr
    for mode in fallback_modes:
        # Changing a review threshold must not change the OCR transcription.
        if kind != "unknown" and all(issue.startswith((OCR_REVIEW_PREFIX, LOW_SCORE_PREFIX)) for issue in issues):
            break
        attempt = replace(options.ocr, segmentation=mode, retry_pdf_image=retry_pdf_image)
        try:
            alternative = process_pages(read_pages(path, attempt), options)
        except (DocumentReadError, subprocess.TimeoutExpired):
            continue
        if extraction_rank(alternative) > extraction_rank(result):
            result, selected = alternative, attempt
            kind, _, _, issues, _ = result
    if selected.retry_pdf_image:
        issues.append(PDF_IMAGE_FALLBACK_ISSUE)
    if selected.segmentation != options.ocr.segmentation:
        issues.append(OCR_FALLBACK_ISSUE)
    return result


def extraction_rank(result):
    kind, fields, _, issues, _ = result
    validation_issues = sum(not issue.startswith((OCR_REVIEW_PREFIX, LOW_SCORE_PREFIX)) for issue in issues)
    if kind == "unknown":
        return 0, False, 0, -validation_issues
    if kind == "bank_statement":
        count = len(fields["transactions"])
        required = ("opening_balance", "closing_balance", "currency")
    elif kind == "invoice":
        count = 0
        required = ("invoice_number", "date", "seller_tax_id", "subtotal", "tax", "total", "currency")
    else:
        count = 0
        required = ("date", "total", "currency", "document_reference", "invoice_reference",
                    "transfer_reference")
    # Extra rows can be OCR artifacts. Prefer candidates that pass the field,
    # totals, and balance checks before using extraction completeness.
    completeness = count + sum(fields.get(name) is not None for name in required)
    return 1, validation_issues == 0, completeness, -validation_issues


def process_pages(pages, options):
    kind, issues = classify(pages)
    if options.document_kind and options.document_kind != kind:
        issues.append(f"Input kind set to {options.document_kind} for this run")
        kind = options.document_kind
    sources = []
    for page in pages:
        confidence = page.median_confidence()
        source = {"page": page.number, "method": page.method}
        if page.method == "tesseract-lstm":
            issues.append(ocr_review_issue(page.number))
            source["median_word_confidence"] = confidence
            if page.lighting_corrected:
                source["lighting_corrected"] = True
            if page.deskew_degrees_ccw:
                source["deskew_degrees_ccw"] = page.deskew_degrees_ccw
        if not page.lines:
            issues.append(f"No text extracted from page {page.number}")
        sources.append(source)

    fields, evidence = {}, {}
    if kind in {"invoice", "supporting_document"}:
        fields, evidence, extra = text_document(pages, kind, options.number_format,
                                                options.default_currency)
        if any(page.ocr_lines and page.ocr_lines != page.lines for page in pages):
            native_pages = tuple(replace(page, lines=page.ocr_lines or page.lines) for page in pages)
            alternate = text_document(native_pages, kind, options.number_format, options.default_currency)
            native = (kind, *alternate, sources)
            if extraction_rank(native) > extraction_rank((kind, fields, evidence, extra, sources)):
                fields, evidence, extra = alternate
                for position in evidence.values():
                    if pages[position["page"] - 1].ocr_lines:
                        position["layout"] = "tesseract-lines"
        issues.extend(extra)
    elif kind == "bank_statement":
        fields, evidence, extra = bank_document(pages, options.number_format,
                                                options.default_currency)
        issues.extend(extra)
    minimum = getattr(options, "min_ocr_score", DEFAULT_MIN_OCR_SCORE)
    issues.extend(check_ocr_lines(pages, evidence, fields.get("transactions", ()), minimum))
    return kind, fields, evidence, issues, sources


def check_ocr_lines(pages, evidence, transactions, minimum):
    """Score the line used for extraction, including labels and descriptions."""
    by_number = {page.number: page for page in pages}

    def check(name, position):
        page = by_number[position["page"]]
        if page.method != "tesseract-lstm":
            return
        lines = page.ocr_lines if position.get("layout") == "tesseract-lines" else page.lines
        line = lines[position["line"] - 1]
        scores = [word.confidence for word in line.words if word.confidence is not None]
        if scores:
            score = min(scores)
            position["min_word_confidence"] = score
            if score < minimum:
                yield (f"{LOW_SCORE_PREFIX}{name} on page {page.number}, line {position['line']} "
                       f"({score:g} below {minimum})")

    for name, position in evidence.items():
        yield from check(name, position)
    for index, row in enumerate(transactions, 1):
        yield from check(f"transaction {index}", row["evidence"])


def ocr_review_issue(page):
    return f"{OCR_REVIEW_PREFIX}{page}"


def match_inputs(record):
    """Only routine OCR reminders permit a match pending manual review."""
    pages = [method["page"] for method in record["methods"]
             if method["method"] == "tesseract-lstm" or method.get("pdf_image_check") == "agree"]
    allowed = {ocr_review_issue(page) for page in pages}
    if pages:
        allowed.update({OCR_FALLBACK_ISSUE, PDF_IMAGE_FALLBACK_ISSUE})
    return not (set(record["issues"]) - allowed), bool(pages)


def payment_targets(record):
    fields = record["fields"]
    source, currency = record["source"], fields.get("currency")
    if record["kind"] == "invoice":
        reference = reference_number(fields.get("invoice_number"))
        if reference:
            yield ("invoice_reference", reference, fields.get("total"), currency), source
    elif record["kind"] == "bank_statement":
        for row in fields.get("transactions", []):
            reference = str(row.get("reference") or "").strip().upper()
            if reference and row["debit"] and row["debit"] > 0:
                location = {name: value for name, value in row["evidence"].items()
                            if name != "min_word_confidence"}
                yield ("transfer_reference", reference, row["debit"], currency), {"source": source, **location}


def reconcile(records):
    """Return exact proposals and a review entry for every supporting record."""
    targets, blocked = defaultdict(list), set()
    references, ocr_sources, eligible = set(), set(), set()
    for record in records:
        available, uses_ocr = match_inputs(record)
        if uses_ocr:
            ocr_sources.add(record["source"])
        if available:
            eligible.add(record["source"])
        for key, target in payment_targets(record):
            if available:
                targets[key].append(target)
                references.add(key[:2])
            else:
                blocked.add(key)

    proposals, review = [], []
    by_target = defaultdict(list)
    for record in records:
        if record["kind"] != "supporting_document":
            continue
        source, fields = record["source"], record["fields"]
        amount, currency = fields.get("total"), fields.get("currency")
        summary = {"source": source}
        review.append(summary)
        for by, reference, column in (
            ("invoice_reference", reference_number(fields.get("invoice_reference")), "invoice_status"),
            ("transfer_reference", str(fields.get("transfer_reference") or "").strip().upper(), "debit_status"),
        ):
            key = by, reference, amount, currency
            if not reference:
                summary[column] = "missing_reference"
            elif source not in eligible or amount is None or amount <= 0 or not currency:
                summary[column] = "check_support"
            elif key in blocked:
                # An exact but unreliable second record makes the apparent
                # single eligible match unsafe to propose.
                summary[column] = "check_target"
            elif key not in targets:
                if (by, reference) in references:
                    summary[column] = "amount_or_currency_differs"
                else:
                    summary[column] = "no_candidate"
            else:
                found = targets[key]
                target = found[0]["source"] if isinstance(found[0], dict) else found[0]
                if len(found) > 1:
                    status = "ambiguous"
                elif source in ocr_sources or target in ocr_sources:
                    status = "ocr_review_needed"
                else:
                    status = "unique_candidate"
                proposal = {"source": source, "matched_by": by, "status": status, "targets": found}
                proposals.append(proposal)
                by_target[key].append((proposal, summary, column))

    # A later receipt can turn an apparently unique proposal into an ambiguous one.
    for related in by_target.values():
        for proposal, summary, column in related:
            if len(related) > 1:
                proposal["status"] = "ambiguous"
            summary[column] = proposal["status"]
    return proposals, review


def candidates(records):
    return reconcile(records)[0]


def scan_paths(source):
    if source.is_file():
        if source.suffix.casefold() in SUPPORTED:
            yield source, source.name
        return
    for directory, subdirectories, files in source.walk(follow_symlinks=False):
        subdirectories[:] = [
            name for name in sorted(subdirectories, key=str.casefold)
            if not (directory / name).is_junction()
            and name not in {".git", ".venv", "__pycache__"}
        ]
        for name in sorted(files, key=str.casefold):
            path = directory / name
            if path.suffix.casefold() in SUPPORTED and not path.is_symlink():
                yield path, path.relative_to(source).as_posix()


def build_report(source, options):
    records = []
    by_hash = {}
    by_identity = defaultdict(list)
    progress_every = getattr(options, "progress_every", 0)
    for path, label in scan_paths(source):
        digest = None
        conflicts = []
        fields, evidence, methods = {}, {}, []
        try:
            digest = sha256(path)
            if digest in by_hash:
                kind, issues = "duplicate_file", [f"Identical bytes to {by_hash[digest]}"]
            else:
                kind, fields, evidence, issues, methods = process_file(path, options, conflicts=conflicts)
                if sha256(path) != digest:
                    raise DocumentReadError("File changed while being read")
                by_hash[digest] = label
        except subprocess.TimeoutExpired:
            kind, issues = "error", ["OCR timed out"]
        except DocumentReadError as error:
            kind, issues = "error", [str(error)]
        except Exception as error:
            # Keep the rest of the batch moving if an individual input is damaged.
            kind, issues = "error", [f"Reader could not process file ({type(error).__name__})"]
        if kind == "error":
            fields, evidence, methods = {}, {}, []
        record = {"source": label, "sha256": digest, "kind": kind, "methods": methods,
                  "fields": fields, "evidence": evidence, "issues": list(dict.fromkeys(issues))}
        if conflicts and kind != "error":
            record["pdf_conflicts"] = conflicts
        if identity := invoice_identity(record):
            by_identity[identity].append(record)
        records.append(record)
        if progress_every and len(records) % progress_every == 0:
            print(f"Processed {len(records)} files.", file=sys.stderr, flush=True)

    for copies in by_identity.values():
        if len(copies) > 1:
            for record in copies:
                others = [item["source"] for item in copies if item is not record]
                record["issues"].append("Possible duplicate invoice: " + ", ".join(others))
    for record in records:
        record["status"] = "review_needed" if record["issues"] else "candidate"

    proposals, review = reconcile(records)
    return {"schema_version": 1, "stage": "review_required", "documents": records,
            "proposed_matches": proposals, "payment_review": review}


def encode_decimal(value):
    if isinstance(value, Decimal):
        return format(value, "f")
    raise TypeError(f"Unsupported JSON type: {type(value).__name__}")


def save_report(report, output):
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with NamedTemporaryFile(mode="w+b", delete=False, dir=output.parent, suffix=".tmp") as stream:
            temporary = Path(stream.name)
            if output.suffix.casefold() == ".xlsx":
                save_workbook(report, stream)
            else:
                payload = json.dumps(report, default=encode_decimal, ensure_ascii=False, indent=2) + "\n"
                stream.write(payload.encode("utf-8"))
            stream.flush()
            os.fsync(stream.fileno())
        # Publish the complete report without replacing an existing file.
        os.link(temporary, output)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Document or folder to scan recursively")
    parser.add_argument("--output", type=Path, required=True, help="New private .json or .xlsx report")
    parser.add_argument("--both", action="store_true",
                        help="Write JSON and Excel from one pass, using the same base name")
    parser.add_argument("--progress-every", type=int, default=0, metavar="N",
                        help="Print a count every N files without names or values (0 disables)")
    parser.add_argument("--number-format", choices=("vi-VN", "en-US"), default="vi-VN")
    parser.add_argument("--default-currency", choices=sorted(CURRENCY_CODES))
    parser.add_argument("--document-kind", choices=("invoice", "supporting_document", "bank_statement"),
                        help="Optional classification override for a batch of PDFs or images")
    parser.add_argument("--ocr-language", help="Tesseract language or combination. Defaults to installed Vietnamese and English models.")
    parser.add_argument("--tessdata-dir", type=Path)
    parser.add_argument("--force-pdf-ocr", action="store_true")
    parser.add_argument("--no-deskew", action="store_true",
                        help="Disable automatic correction of tilted scans before OCR")
    parser.add_argument("--no-lighting-correction", action="store_true",
                        help="Disable automatic correction of uneven lighting before OCR")
    parser.add_argument("--rotation", choices=("auto", "0", "90", "180", "270"), default="auto",
                        help="Clockwise scan rotation in degrees, or Tesseract auto orientation")
    parser.add_argument("--ocr-timeout", type=int, default=90, help="Time limit in seconds for each Tesseract call")
    parser.add_argument("--min-ocr-score", type=int, default=DEFAULT_MIN_OCR_SCORE,
                        help="Flag extracted lines below this Tesseract score (0 to 100, default %(default)s)")
    options = parser.parse_args(argv)
    source, output = options.source.resolve(), options.output.absolute()
    if not source.exists():
        parser.error("Source path does not exist")
    if output.suffix.casefold() not in {".json", ".xlsx"}:
        parser.error("Output must be a .json or .xlsx file")
    outputs = [output]
    if options.both:
        other = ".json" if output.suffix.casefold() == ".xlsx" else ".xlsx"
        outputs.append(output.with_suffix(other))
    if any(path.exists() or path.is_symlink() for path in outputs):
        parser.error("Output already exists. Choose a new file name.")
    if options.progress_every < 0:
        parser.error("Progress interval must be zero or greater")
    if options.ocr_timeout <= 0:
        parser.error("OCR timeout must be greater than zero")
    if not 0 <= options.min_ocr_score <= 100:
        parser.error("Minimum OCR score must be between 0 and 100")
    options.ocr = OCR(options.ocr_language, options.tessdata_dir, options.force_pdf_ocr,
                      options.ocr_timeout, options.rotation, deskew=not options.no_deskew,
                      lighting=not options.no_lighting_correction)

    report = build_report(source, options)
    records = report["documents"]
    if not records:
        parser.error("No supported documents found")
    for index, path in enumerate(outputs):
        try:
            save_report(report, path)
        except OSError as error:
            # An earlier report is complete and may already be open. Retain
            # it if the companion file could not be created.
            kept = " The first report was saved." if index else ""
            print(f"Could not save {path.suffix} report ({type(error).__name__}).{kept}", file=sys.stderr)
            return 1
    flagged = sum(record["status"] == "review_needed" for record in records)
    errors = sum(record["kind"] == "error" for record in records)
    message = "Both reports saved" if options.both else "Report saved"
    print(f"{message}: {len(records)} documents, {flagged} flagged, {errors} unreadable.")
    return 2 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
