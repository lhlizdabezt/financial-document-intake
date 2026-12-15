"""Classify documents and extract conservative candidates for human review."""

import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

from defusedxml import ElementTree

DATE_PATTERNS = (
    r"(?<!\d)\d{4}-\d{2}-\d{2}(?!\d)",
    r"(?<!\d)\d{1,2}\s*[/-]\s*\d{1,2}\s*[/-]\s*\d{4}(?!\d)",
    r"(?<!\d)ngay\s+\d{1,2}\s+thang\s+\d{1,2}\s+nam\s+\d{4}(?!\d)",
)
TITLES = {
    "invoice": (r"^hoa don(?:\s*(?:\(|$)|\s+(?:gtgt|gia tri|ban hang|dien tu|thuong mai)\b)",
                r"^(?:tax |vat |commercial )?invoice(?:\s+\(.*\))?$"),
    "supporting_document": (
        r"^(?:payment (?:receipt|confirmation|voucher)|purchase order|delivery note|receipt)(?:\s+\(.+\))?$",
        r"^(?:uy nhiem chi|giay bao (?:no|co)|phieu (?:chi|thu|giao hang)|"
        r"don dat hang|bien lai(?: thanh toan)?|xac nhan giao dich)\b",
    ),
    "bank_statement": (r"\b(?:bank statement|account statement|statement of account|sao ke (?:tai khoan|giao dich|chi tiet))\b",
                       r"^sao ke$"),
}
INVOICE_LABELS = {
    "invoice_number": ("invoice no.", "invoice no", "invoice number", "so hoa don"),
    "series": ("invoice series", "series", "ky hieu"),
    "date": ("invoice date", "issue date", "date", "ngay lap"),
    "seller": ("seller", "supplier", "don vi ban hang", "nguoi ban"),
    "seller_tax_id": ("seller tax id", "seller tax code", "supplier tax id", "ma so thue nguoi ban"),
    "buyer": ("buyer", "purchaser", "don vi mua hang", "nguoi mua"),
    "buyer_tax_id": ("buyer tax id", "buyer tax code", "ma so thue nguoi mua"),
    "subtotal": ("subtotal", "total before vat", "total excluding vat", "cong tien hang",
                 "tong tien chua thue", "tong cong tien hang", "tong tien hang chua co thue gtgt"),
    "tax": ("vat amount", "tax amount", "total vat", "tien thue gtgt", "tong tien thue gtgt"),
    "total": ("total amount due", "amount due", "total payment", "grand total", "total",
              "tong cong tien thanh toan", "tong tien thanh toan", "tong tien phai thanh toan",
              "cong thanh toan", "tri gia thanh toan"),
    "currency": ("currency", "don vi tien te"),
}
SUPPORT_LABELS = {
    "date": ("payment date", "transaction date", "document date", "date", "ngay giao dich",
             "ngay thanh toan", "ngay lap"),
    "document_reference": ("document reference", "receipt no", "document no", "so chung tu", "so phieu"),
    "invoice_reference": ("invoice reference", "invoice no", "invoice number", "so hoa don"),
    "transfer_reference": ("transaction id", "transfer reference", "transaction reference",
                           "ma giao dich", "so tham chieu"),
    "counterparty": ("counterparty", "payee", "beneficiary", "nguoi thu huong", "don vi nhan"),
    "total": ("amount paid", "amount", "total", "so tien", "tong tien", "tong cong"),
    "currency": ("currency", "don vi tien te"),
}
STATEMENT_LABELS = {
    "opening_balance": ("opening balance", "so du dau ky", "so du dau", "so du dau ngay"),
    "closing_balance": ("closing balance", "so du cuoi ky", "so du cuoi", "so du cuoi ngay"),
    "currency": ("currency", "don vi tien te"),
}
BANK_COLUMNS = {
    "date": ("date", "posting date", "transaction date", "ngay", "ngay giao dich", "ngay hach toan"),
    "description": ("description", "narrative", "details", "noi dung", "dien giai", "noi dung giao dich"),
    "reference": ("reference", "ref", "transaction id", "ma giao dich", "so tham chieu"),
    "debit": ("debit", "withdrawal", "withdrawals", "ghi no", "phat sinh no", "tien ra", "so tien ghi no", "tien ghi no", "no"),
    "credit": ("credit", "deposit", "deposits", "ghi co", "phat sinh co", "tien vao", "so tien ghi co", "tien ghi co", "co"),
    "balance": ("balance", "running balance", "so du", "so du cuoi"),
}
BANK_FIELDS = {alias: field for field, aliases in BANK_COLUMNS.items() for alias in aliases}
CURRENCY_CODES = {"VND", "USD", "EUR", "GBP", "JPY", "CNY", "KRW", "SGD",
                  "CHF", "AUD", "CAD", "HKD", "THB", "NZD", "MYR", "IDR", "PHP", "TWD"}
DONG = re.compile(r"\b(?:VNĐ|(?:Vietnamese\s+)?(?:đồng|dong))\b|₫", re.IGNORECASE)


def fold(value):
    normalized = unicodedata.normalize("NFD", value.casefold().replace("đ", "d"))
    return "".join(char for char in normalized if not unicodedata.combining(char))


def parse_date(value):
    if not value:
        return None
    value = fold(value).strip()
    for pattern in DATE_PATTERNS:
        if match := re.search(pattern, value):
            part = match.group()
            try:
                if part.startswith("ngay"):
                    day, month, year = map(int, re.findall(r"\d+", part))
                    return date(year, month, day).isoformat()
                if re.fullmatch(DATE_PATTERNS[0], part):
                    return date.fromisoformat(part).isoformat()
                return datetime.strptime(re.sub(r"\s", "", part).replace("-", "/"), "%d/%m/%Y").date().isoformat()
            except ValueError:
                return None
    return None


def parse_amount(value, number_format):
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float, Decimal)):
        return finite_decimal(str(value))
    value = value.strip()
    value = re.sub(r"(?i)(?:^|\s)(?:" + "|".join(sorted(CURRENCY_CODES)) + r")(?=\s|$)", "", value)
    value = DONG.sub("", value).strip()
    value = re.sub(r"\s+", " ", value)
    if value.startswith("(") and value.endswith(")"):
        value = "-" + value[1:-1].strip()
    grouping, decimal = ((".", ",") if number_format == "vi-VN" else (",", "."))
    group_chars = rf"[{re.escape(grouping)} ]"
    # Grouping marks must appear every three digits. Reject mixed grouping marks.
    match = re.fullmatch(rf"([+-]?)(\d+|\d{{1,3}}(?:{group_chars}\d{{3}})+)"
                         rf"(?:{re.escape(decimal)}(\d+))?", value)
    if not match or (grouping in match[2] and " " in match[2]):
        return None
    integer = match[2].replace(grouping, "").replace(" ", "")
    fraction = "." + match[3] if match[3] else ""
    return finite_decimal(match[1] + integer + fraction)


def finite_decimal(value):
    try:
        parsed = Decimal(value)
    except (InvalidOperation, TypeError):
        return None
    if parsed.is_finite() and parsed.adjusted() <= 18 and parsed.as_tuple().exponent >= -8:
        return parsed
    return None


def currency_codes(value):
    if not value:
        return set()
    upper = value.upper()
    codes = CURRENCY_CODES.intersection(re.findall(r"\b[A-Z]{3}\b", upper))
    if DONG.search(upper):
        codes.add("VND")
    return codes


def currency_code(value):
    codes = currency_codes(value)
    return next(iter(codes)) if len(codes) == 1 else None


def classify(pages):
    candidates = set()
    for page in pages:
        for line in (*page.lines[:28], *page.ocr_lines[:28]):
            title = fold(line.text.strip())
            for kind, patterns in TITLES.items():
                if len(title) <= 110 and any(re.search(pattern, title) for pattern in patterns):
                    candidates.add(kind)
    if len(candidates) == 1:
        return candidates.pop(), []
    if candidates:
        return "unknown", ["Conflicting document titles"]
    return infer_from_fields(pages)


def infer_from_fields(pages):
    """Recover titleless forms from distinct label groups on a single page."""
    def labels(lines, groups):
        return {field for _, field, _ in labeled_values(lines[:80], groups)}

    hints = {}
    for page in pages:
        if any(bank_header(line.words) for line in page.lines):
            hints["bank_statement"] = "date, debit, and credit columns"
        for lines in (page.lines, page.ocr_lines):
            if not lines:
                continue
            # A bare invoice number can also occur on a receipt.
            invoice = labels(lines, INVOICE_LABELS)
            if {"subtotal", "tax", "total"} <= invoice and invoice & {"series", "seller_tax_id"}:
                hints["invoice"] = "invoice totals and a seller tax ID or series"
            support = labels(lines, SUPPORT_LABELS)
            if {"date", "total"} <= support and support & {"document_reference", "transfer_reference"}:
                hints["supporting_document"] = "date, amount, and payment or document reference"
            if {"opening_balance", "closing_balance"} <= labels(lines, STATEMENT_LABELS):
                hints["bank_statement"] = "opening and closing balances"
    if len(hints) == 1:
        kind, basis = next(iter(hints.items()))
        return kind, [f"Document type inferred from {basis}. Verify against the original."]
    return "unknown", ["Conflicting document fields" if hints else "No recognized document title"]


def label_value(text, aliases):
    text = unicodedata.normalize("NFC", text.strip())
    flat = fold(text)
    for label in aliases:
        match = re.match(rf"^{re.escape(label)}(?=\s|[:=(]|$)(?:\s*\([^)]{{1,35}}\))?"
                         r"(?:\s*[:=]\s*|\s+)", flat)
        if match:
            return text[match.end():].strip()
    return None


def labeled_values(lines, labels):
    # Match long aliases first, so "Total VAT" cannot count as "Total".
    aliases = sorted(((alias, field) for field, terms in labels.items() for alias in terms),
                     key=lambda item: len(item[0]), reverse=True)

    def match(text):
        for alias, field in aliases:
            if value := label_value(text, (alias,)):
                return field, value
        return None

    for row, line in enumerate(lines, 1):
        current = match(line.text)
        if not current:
            continue
        # Two labeled fields can share a baseline. A gap alone is insufficient:
        # forms also align a single value far to the right of its label.
        start = 0
        for cut, (left, right) in enumerate(zip(line.words, line.words[1:]), 1):
            height = max(left.y1 - left.y0, right.y1 - right.y0, 1)
            if right.x0 - left.x1 < 1.5 * height:
                continue
            following = match(" ".join(word.value for word in line.words[cut:]))
            if not following:
                continue
            preceding = match(" ".join(word.value for word in line.words[start:cut]))
            if preceding:
                yield row, *preceding
                start, current = cut, following
        yield row, *current


def find_fields(pages, labels):
    fields, evidence, issues = {}, {}, []
    for page in pages:
        for row, field, value in labeled_values(page.lines, labels):
            if field not in fields:
                fields[field] = value
                evidence[field] = {"page": page.number, "line": row}
            elif fold(fields[field]) != fold(value):
                issues.append(f"Conflicting values for {field}")
    return fields, evidence, issues


def invoice_header_fields(pages, fields, evidence, issues):
    seller = evidence.get("seller")
    buyer = evidence.get("buyer")
    series = evidence.get("series")
    for page in pages:
        if (not fields.get("seller_tax_id") and seller and buyer
                and seller["page"] == buyer["page"] == page.number
                and seller["line"] < buyer["line"] <= seller["line"] + 14):
            # Use generic tax labels only inside a seller block with explicit bounds.
            tax_ids = {}
            for row in range(seller["line"] + 1, buyer["line"]):
                value = label_value(page.lines[row - 1].text, ("ma so thue", "mst"))
                if value and re.fullmatch(r"\d{10}(?:-?\d{3})?", value):
                    tax_ids.setdefault(value, row)
            if len(tax_ids) == 1:
                tax_id, row = next(iter(tax_ids.items()))
                fields["seller_tax_id"] = tax_id
                evidence["seller_tax_id"] = {"page": page.number, "line": row}
            elif tax_ids:
                issues.append("Conflicting tax IDs in seller block")
        if (not fields.get("invoice_number") and seller and series
                and seller["page"] == series["page"] == page.number
                and series["line"] < seller["line"]):
            numbers = {}
            for row in range(max(1, series["line"] - 2), min(series["line"] + 3, seller["line"])):
                text = fold(page.lines[row - 1].text.strip())
                if match := re.fullmatch(r"so\s*:\s*([0-9]{1,12})", text):
                    numbers.setdefault(match[1], row)
            if len(numbers) == 1:
                number, row = next(iter(numbers.items()))
                fields["invoice_number"] = number
                evidence["invoice_number"] = {"page": page.number, "line": row}
            elif numbers:
                issues.append("Conflicting invoice numbers in invoice header")


def text_document(pages, kind, number_format, default_currency):
    labels = INVOICE_LABELS if kind == "invoice" else SUPPORT_LABELS
    fields, evidence, issues = find_fields(pages, labels)
    if kind == "invoice":
        invoice_header_fields(pages, fields, evidence, issues)
    if "date" not in fields:
        for page in pages:
            for row, line in enumerate(page.lines, 1):
                if re.match(r"^ngay\s+\d{1,2}\s+thang\b", fold(line.text)) and parse_date(line.text):
                    fields["date"] = line.text
                    evidence["date"] = {"page": page.number, "line": row}
                    break
            if "date" in fields:
                break
    raw_currency = fields.get("currency")
    declared = currency_codes(raw_currency)
    amounts = set().union(*(currency_codes(fields.get(field)) for field in ("subtotal", "tax", "total")))
    currencies = declared | amounts
    if len(currencies) > 1:
        issues.append("Conflicting currency codes in document fields")
    elif raw_currency and not declared:
        issues.append("Unrecognized currency label")
    fields["currency"] = next(iter(currencies)) if len(currencies) == 1 else None
    if not currencies and not raw_currency:
        fields["currency"] = default_currency
    fields["date"] = parse_date(fields.get("date"))
    for field in ("subtotal", "tax", "total"):
        if field in fields:
            fields[field] = parse_amount(fields[field], number_format)
            if fields[field] is None:
                issues.append(f"Unrecognized {field} amount")
    if kind == "invoice":
        issues.extend(invoice_checks(fields))
    else:
        require(fields, ("date", "total", "currency"), issues)
        if not any(fields.get(key) for key in
                   ("document_reference", "invoice_reference", "transfer_reference")):
            issues.append("Missing document, invoice, and transfer references")
    return fields, evidence, issues


def require(fields, names, issues):
    for field in names:
        if fields.get(field) is None or fields[field] == "":
            issues.append(f"Missing or invalid {field}")


def invoice_checks(fields):
    issues = []
    require(fields, ("invoice_number", "date", "currency", "subtotal", "tax", "total"), issues)
    if all(fields.get(field) is not None for field in ("subtotal", "tax", "total")):
        if fields["subtotal"] + fields["tax"] != fields["total"]:
            issues.append("Subtotal plus VAT differs from total")
    if not fields.get("seller_tax_id"):
        issues.append("Missing seller tax ID for invoice deduplication")
    elif not re.fullmatch(r"\d{10}(?:-?\d{3})?", fields["seller_tax_id"]):
        issues.append("Seller tax ID does not match the supported 10- or 13-digit format")
    if not fields.get("series"):
        issues.append("Missing invoice series for invoice deduplication")
    return issues


def first(node, name):
    return next((child for child in node.iter() if child.tag.rsplit("}", 1)[-1] == name), None)


def child_value(node, name):
    if node is None:
        return None
    child = next((item for item in node if item.tag.rsplit("}", 1)[-1] == name), None)
    return (child.text or "").strip() if child is not None else None


def xml_invoice(path):
    root = ElementTree.parse(path).getroot()
    data = first(root, "DLHDon")
    if data is None:
        return "unknown", {}, {}, ["No Vietnamese e-invoice data element (DLHDon)"]
    header, body = first(data, "TTChung"), first(data, "NDHDon")
    if header is None or body is None:
        return "unknown", {}, {}, ["Missing invoice header or body"]
    seller, buyer, totals = (first(body, tag) for tag in ("NBan", "NMua", "TToan"))
    fields = {
        "invoice_number": child_value(header, "SHDon"),
        "series": child_value(header, "KHHDon"),
        "date": parse_date(child_value(header, "NLap")),
        "currency": currency_code(child_value(header, "DVTTe")),
        "seller": child_value(seller, "Ten"),
        "seller_tax_id": child_value(seller, "MST"),
        "buyer": child_value(buyer, "Ten"),
        "buyer_tax_id": child_value(buyer, "MST"),
        "subtotal": finite_decimal(child_value(totals, "TgTCThue")),
        "tax": finite_decimal(child_value(totals, "TgTThue")),
        "total": finite_decimal(child_value(totals, "TgTTTBSo")),
    }
    evidence = {"source": "Vietnamese e-invoice XML paths TTChung and NDHDon"}
    issues = invoice_checks(fields)
    group_root = first(totals, "THTTLTSuat") if totals is not None else None
    if group_root is not None:
        groups = []
        for node in group_root:
            if node.tag.rsplit("}", 1)[-1] != "LTSuat":
                continue
            groups.append({
                "vat_rate": child_value(node, "TSuat"),
                "base": finite_decimal(child_value(node, "ThTien")),
                "tax": finite_decimal(child_value(node, "TThue")),
            })
        fields["vat_groups"] = groups
        for key, total in (("base", "subtotal"), ("tax", "tax")):
            values = [group[key] for group in groups]
            if not values or None in values or sum(values) != fields[total]:
                issues.append(f"VAT groups do not reconcile to {total}")
    return "invoice", fields, evidence, issues


def bank_column(value):
    if value is None:
        return None
    flat = fold(str(value).strip())
    return BANK_FIELDS.get(flat)


def bank_anchors(words):
    # Use the longest supported phrase starting at each word.
    columns = []
    index = 0
    while index < len(words):
        for count in range(min(4, len(words) - index), 0, -1):
            group = words[index:index + count]
            if name := bank_column(" ".join(word.value for word in group)):
                columns.append((name, group[0].x0, group[-1].x1))
                index += count
                break
        else:
            index += 1
    return columns


def bank_header(words):
    columns = bank_anchors(words)
    names = [name for name, _, _ in columns]
    return columns if len(set(names)) == len(names) and {"date", "debit", "credit"} <= set(names) else None


def bank_header_region(lines):
    # Printed bilingual headers commonly occupy several lines. Accept only
    # distinct headings with nonoverlapping x-ranges.
    by_name = {}
    for line in lines:
        for anchor in bank_anchors(line.words):
            name, left, right = anchor
            if name not in by_name or right - left > by_name[name][2] - by_name[name][1]:
                by_name[name] = anchor
    if not {"date", "debit", "credit"} <= by_name.keys():
        return None
    columns = sorted(by_name.values(), key=lambda column: column[1])
    if any(left[2] > right[1] for left, right in zip(columns, columns[1:])):
        return None
    return columns


def bank_row(values, evidence, number_format):
    raw_date = values.get("date")
    if isinstance(raw_date, (date, datetime)):
        parsed_date = raw_date.isoformat()[:10]
    else:
        parsed_date = parse_date(str(raw_date)) if raw_date is not None else None
    if parsed_date is None:
        return None

    amounts, invalid = {}, []
    for name in ("debit", "credit", "balance"):
        value = values.get(name)
        if value is None or (isinstance(value, str) and value.strip() in ("", "-")):
            amounts[name] = None if name == "balance" else Decimal(0)
        else:
            amounts[name] = parse_amount(value, number_format)
            if amounts[name] is None:
                invalid.append(name)
    return {"date": parsed_date,
            "description": str(values.get("description") or ""),
            "reference": str(values.get("reference") or ""),
            **amounts, "evidence": evidence, "invalid_amounts": invalid}


def record_amount_currencies(found, values, names):
    for name in names:
        value = values.get(name)
        if isinstance(value, str):
            found.update(currency_codes(value))


def check_statement_currency(fields, found, issues):
    if fields["currency"]:
        found.add(fields["currency"])
    if len(found) > 1:
        fields["currency"] = None
        issues.append("Conflicting currency codes in statement amounts")


def bank_document(pages, number_format, default_currency):
    fields, evidence, issues = find_fields(pages, STATEMENT_LABELS)
    raw_currency = fields.get("currency")
    fields["currency"] = currency_code(raw_currency) if raw_currency else default_currency
    balance_fields = ("opening_balance", "closing_balance")
    monetary_currencies = set()
    record_amount_currencies(monetary_currencies, fields, balance_fields)
    for name in balance_fields:
        fields[name] = parse_amount(fields.get(name), number_format)
    rows = []
    for page in pages:
        columns = None
        for index, line in enumerate(page.lines, 1):
            header = bank_header(line.words)
            if header is None and not parse_date(line.text):
                window = page.lines[max(0, index - 6):index]
                if not any(parse_date(part.text) for part in window):
                    header = bank_header_region(window)
            if header:
                columns = header
                continue
            if not columns or not line.words or not parse_date(
                    " ".join(word.value for word in line.words[:5])):
                continue
            cuts = [(left[2] + right[1]) / 2 for left, right in zip(columns, columns[1:])]
            cells = [[] for _ in columns]
            for word in line.words:
                cell = sum((word.x0 + word.x1) / 2 >= boundary for boundary in cuts)
                cells[cell].append(word.value)
            values = {column[0]: " ".join(cell) for column, cell in zip(columns, cells)}
            row = bank_row(values, {"page": page.number, "line": index}, number_format)
            if row is not None:
                record_amount_currencies(monetary_currencies, values, ("debit", "credit", "balance"))
                rows.append(row)
            else:
                issues.append(f"Ambiguous transaction layout at page {page.number}, line {index}")
    fields["transactions"] = rows
    check_statement_currency(fields, monetary_currencies, issues)
    issues.extend(bank_checks(fields))
    return fields, evidence, issues


# Labels used by Vietnamese reconciliation workbooks that list net withdrawals
# separately from printed debits, fees, interest, and tax.
LEGACY_TRANSACTION_COLUMNS = {
    "chung tu ngay, thang": "date",
    "ngay, gio tren sao ke": "date",
    "chung tu so hieu / ma gd": "reference",
    "dien giai (tom tat)": "description",
    "thu (gui vao)": "credit",
    "chi (rut ra)": "debit",
    "so du in tren sao ke": "balance",
}
PERIOD_COLUMNS = {
    "tu ngay": "start_date",
    "den ngay": "end_date",
    "so dong": "row_count",
    "so du dau ky": "opening_balance",
    "so du doi chieu": "closing_balance",
    "thu (gui vao)": "total_credit",
    "chi (rut ra)": "total_debit",
}


def normalized_header(row):
    return [" ".join(fold(str(value)).split()) if value is not None else "" for value in row]


def transaction_columns(header):
    """Recognize one statement header regardless of the surrounding metadata."""
    for rules in (LEGACY_TRANSACTION_COLUMNS, BANK_FIELDS):
        columns = [rules.get(value) for value in header]
        named = [value for value in columns if value]
        if {"date", "debit", "credit"} <= set(named) and len(set(named)) == len(named):
            return columns
    return None


def period_summary(row, source, number_format):
    def convert_date(value):
        return value.isoformat()[:10] if isinstance(value, date) else parse_date(str(value))

    start, end = convert_date(row["start_date"]), convert_date(row["end_date"])
    if not start or not end:
        return None
    fields = {name: parse_amount(row.get(name), number_format)
              for name in ("row_count", "opening_balance", "closing_balance",
                           "total_credit", "total_debit")}
    return {"start_date": start, "end_date": end, **fields, "evidence": source}


def table_statement(tables, number_format, default_currency):
    fields = {"currency": None, "transactions": [], "periods": []}
    issues = []
    monetary_currencies = set()
    has_currency_label = False
    sheets_with_transactions = set()
    for sheet, rows in tables:
        columns, period_columns = None, None
        for index, row in enumerate(rows, 1):
            if not any(cell is not None and str(cell).strip() for cell in row):
                continue
            metadata = str(row[0] or "").strip() if row else ""
            for field, aliases in STATEMENT_LABELS.items():
                if fold(metadata) in aliases and len(row) > 1:
                    value = row[1]
                    if field == "currency":
                        has_currency_label = True
                        value = currency_code(str(value)) if value is not None else None
                    else:
                        if isinstance(value, str):
                            monetary_currencies.update(currency_codes(value))
                        value = parse_amount(value, number_format)
                    if value is None:
                        issues.append(f"Unrecognized {field} at {sheet}, row {index}")
                    elif field in fields and fields[field] is not None and fields[field] != value:
                        issues.append(f"Conflicting {field} at {sheet}, row {index}")
                    else:
                        fields[field] = value
                    break
            else:
                header = normalized_header(row)
                periods = [PERIOD_COLUMNS.get(value) for value in header]
                if set(PERIOD_COLUMNS.values()) <= set(periods):
                    period_columns = periods
                    columns = None
                    continue
                if period_columns is not None:
                    values = {column: cell for column, cell in zip(period_columns, row) if column}
                    if "start_date" in values and "end_date" in values:
                        source = {"sheet": sheet, "row": index}
                        if period := period_summary(values, source, number_format):
                            record_amount_currencies(monetary_currencies, values,
                                                     ("opening_balance", "closing_balance",
                                                      "total_credit", "total_debit"))
                            fields["periods"].append(period)
                        elif any(isinstance(values[label], date) for label in ("start_date", "end_date")):
                            issues.append(f"Incomplete reconciliation period at {sheet}, row {index}")
                    continue
                if candidate := transaction_columns(header):
                    columns = candidate
                elif columns is not None:
                    values = {column: cell for column, cell in zip(columns, row) if column}
                    item = bank_row(values, {"sheet": sheet, "row": index}, number_format)
                    if item:
                        record_amount_currencies(monetary_currencies, values, ("debit", "credit", "balance"))
                        fields["transactions"].append(item)
                        sheets_with_transactions.add(sheet)
                    else:
                        issues.append(f"Unrecognized transaction at {sheet}, row {index}")
    if not has_currency_label:
        fields["currency"] = default_currency
    check_statement_currency(fields, monetary_currencies, issues)
    if len(sheets_with_transactions) > 1:
        issues.append("Multiple sheets contain transactions. Review each statement in a separate workbook.")
    periods = fields["periods"]
    if periods:
        issues.extend(period_checks(fields))
    else:
        issues.extend(bank_checks(fields))
    return fields, {}, issues


def bank_checks(fields):
    issues = []
    require(fields, ("currency", "opening_balance", "closing_balance"), issues)
    rows = fields["transactions"]
    if not rows:
        issues.append("No transactions matched supported table headers")
        return issues
    rolling = fields.get("opening_balance")
    previous_date = ""
    for number, row in enumerate(rows, 1):
        debit, credit, balance = row["debit"], row["credit"], row["balance"]
        for field in row["invalid_amounts"]:
            issues.append(f"Transaction {number} has an unrecognized {field}")
        if row["date"] < previous_date:
            issues.append(f"Transaction {number} is out of ascending date order")
        previous_date = row["date"]
        if (debit is None or credit is None or min(debit, credit) < 0
                or (debit == 0) == (credit == 0)):
            issues.append(f"Transaction {number} needs exactly one positive debit or credit")
            rolling = None
            continue
        if rolling is not None:
            rolling += credit - debit
            if balance is not None and balance != rolling:
                issues.append(f"Transaction {number} does not reconcile to its running balance")
    if rolling is not None and fields.get("closing_balance") not in (None, rolling):
        issues.append("Opening balance plus credits minus debits differs from closing balance")
    return issues


def period_checks(fields):
    issues = []
    require(fields, ("currency",), issues)
    rows, periods = fields["transactions"], fields["periods"]
    previous_end = ""
    covered = set()
    for number, period in enumerate(sorted(periods, key=lambda item: item["start_date"]), 1):
        start, end = period["start_date"], period["end_date"]
        if end < start or start <= previous_end:
            issues.append(f"Period {number} has a reversed or overlapping date range")
        previous_end = max(previous_end, end)
        matched = [index for index, row in enumerate(rows) if start <= row["date"] <= end]
        covered.update(matched)
        transactions = [rows[index] for index in matched]
        errors = bank_checks({**period, "currency": fields.get("currency"), "transactions": transactions})
        issues.extend(f"Period {number}: {error}" for error in errors)
        if period["row_count"] != len(transactions):
            issues.append(f"Period {number} row count differs from the reconciliation sheet")
        for field in ("debit", "credit"):
            amounts = [row[field] for row in transactions]
            if None in amounts or period[f"total_{field}"] != sum(amounts):
                issues.append(f"Period {number} {field} total differs from the reconciliation sheet")
    if len(covered) != len(rows):
        issues.append(f"{len(rows) - len(covered)} transactions fall outside reconciliation periods")
    return issues
