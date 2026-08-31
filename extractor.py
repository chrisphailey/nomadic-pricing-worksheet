from __future__ import annotations

import csv
import io
import re
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

from models import LineItem, OrderConfirmation


CURRENCY_PATTERNS = {
    "USD": [r"\$US", r"US\$", r"\$\s*US", r"\bUSD\b", r"\bUS dollars?\b", r"\$\s*\d"],
    "JPY": [r"\bJPY\b", r"\bYEN\b", r"\u00a5"],
    "CAD": [r"\bCAD\b", r"\bC\$\b"],
    "GBP": [r"\bGBP\b", r"\u00a3"],
    "AED": [r"\bAED\b", r"\bUAE Dirham\b"],
}


def extract_order_confirmation(uploaded_file) -> OrderConfirmation:
    suffix = Path(uploaded_file.name).suffix.lower()
    content = uploaded_file.getvalue()
    if suffix == ".pdf":
        return extract_pdf(content)
    if suffix in {".csv", ".txt"}:
        return extract_csv_or_text(content, suffix)
    raise ValueError(f"Unsupported confirmation type for MVP: {suffix or 'unknown'}")


def extract_pdf(content: bytes) -> OrderConfirmation:
    import pdfplumber

    notes: list[str] = []
    all_text: list[str] = []
    tables: list[list[list[str | None]]] = []

    with tempfile.NamedTemporaryFile(suffix=".pdf") as tmp:
        tmp.write(content)
        tmp.flush()
        with pdfplumber.open(tmp.name) as pdf:
            for page in pdf.pages:
                text = page.extract_text(x_tolerance=1, y_tolerance=3) or ""
                all_text.append(text)
                tables.extend(page.extract_tables() or [])

                if not text.strip():
                    ocr_text = _try_ocr_page(page)
                    if ocr_text:
                        notes.append("Used OCR fallback on one or more PDF pages.")
                        all_text.append(ocr_text)

    text = "\n".join(all_text)
    order = _extract_common_fields(text)
    order.extraction_notes.extend(notes)
    order.line_items = _extract_line_items_from_tables(tables)
    if not order.line_items:
        order.line_items = _extract_line_items_from_text(text)
        if order.line_items:
            order.extraction_notes.append("Line items inferred from text because table extraction was incomplete.")

    order.currency = order.currency or _detect_currency(text)
    order.tax_amount = order.tax_amount if order.tax_amount is not None else _sum_item_tax(order.line_items)
    order.confidence_score = _score_order(order)
    if not order.line_items:
        order.extraction_notes.append("No line-item table could be extracted.")
    return order


def extract_csv_or_text(content: bytes, suffix: str) -> OrderConfirmation:
    text = content.decode("utf-8-sig", errors="replace")
    order = _extract_common_fields(text)
    rows: list[dict[str, str]] = []
    if suffix == ".csv":
        reader = csv.DictReader(io.StringIO(text))
        rows = [dict(row) for row in reader]
    if rows:
        order.line_items = [_line_item_from_mapping(row) for row in rows]
    else:
        order.line_items = _extract_line_items_from_text(text)
    order.currency = order.currency or _detect_currency(text)
    order.tax_amount = order.tax_amount if order.tax_amount is not None else _sum_item_tax(order.line_items)
    order.confidence_score = _score_order(order)
    return order


def _try_ocr_page(page) -> str:
    try:
        import pytesseract

        image = page.to_image(resolution=200).original
        return pytesseract.image_to_string(image)
    except Exception:
        return ""


def _extract_common_fields(text: str) -> OrderConfirmation:
    order = OrderConfirmation()
    order.supplier_name = detect_supplier(text)
    order.invoice_number = _first_match(
        text,
        [
            r"TAX INVOICE NO\.?\s*([A-Z0-9-]+)",
            r"Invoice\s*(?:No\.?|#)\s*[:#]?\s*([A-Z0-9-]+)",
            r"Order #\s+Date\s+(?:[^\n]*\n)?(?:[A-Za-z ]+\s+)?([A-Za-z0-9-]+)\s+\d{1,2}/\d{1,2}/\d{2,4}",
        ],
    )
    raw_date = _first_match(text, [r"Date:\s*([0-9]{1,2}/[0-9]{1,2}/[0-9]{2,4})", r"\b([0-9]{1,2}/[0-9]{1,2}/[0-9]{2,4})\b", r"\b([0-9]{4}-[0-9]{2}-[0-9]{2})\b"])
    order.invoice_date = _parse_date(raw_date)
    order.currency = _detect_currency(text)
    order.shipping_amount, order.shipping_currency = _extract_labeled_money(text, ["Shipping", "Freight"])
    if order.shipping_amount is None:
        order.shipping_amount, order.shipping_currency = _extract_febest_shipping(text)
    order.order_total, order.order_total_currency = _extract_labeled_money(text, ["Total"])
    order.tax_amount, order.tax_currency = _extract_labeled_money(text, ["VAT", "Tax"])
    order.foreign_order_value, order.foreign_currency = _extract_foreign_order_total(text, order.order_total_currency)
    return order


def detect_supplier(text: str) -> str:
    lowered = text.lower()
    if "partsouq.com" in lowered or "ps auto goods wholesalers" in lowered:
        return "PS Auto Goods Wholesalers L.L.C."
    if "febestpanamerica.com" in lowered or "febest panamerica" in lowered:
        return "Febest Panamerica"
    for line in text.splitlines()[:5]:
        email_domains = re.findall(r"@([A-Za-z0-9.-]+\.[A-Za-z]{2,})", line)
        if email_domains and not any(word in line.lower() for word in ["delivery", "billing", "address"]):
            return email_domains[0].lower()
    known_lines = [line.strip() for line in text.splitlines()[:8] if line.strip()]
    for line in known_lines:
        if any(
            word in line.lower()
            for word in ["invoice", "order", "confirmation", "tax", "payment", "delivery", "billing", "shipping", "date", "incoterms"]
        ):
            continue
        if re.fullmatch(r"[\d\-/: ]+", line) or re.fullmatch(r"[A-Z0-9| ]{2,12}", line):
            continue
        if re.fullmatch(r"[\d\s()+.-]+", line):
            continue
        if len(line) > 3:
            return line[:80]
    return "Unknown Supplier"


def _extract_line_items_from_tables(tables: Iterable[list[list[str | None]]]) -> list[LineItem]:
    items: list[LineItem] = []
    for table in tables:
        clean_rows = [[_clean_cell(cell) for cell in row] for row in table if row]
        header_index = _find_header_row(clean_rows)
        if header_index is None:
            continue
        headers = clean_rows[header_index]
        for row in clean_rows[header_index + 1 :]:
            if not any(row) or _looks_like_summary_row(row):
                continue
            mapping = {headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))}
            item = _line_item_from_mapping(mapping)
            if item.sku and item.description:
                items.append(item)
    return items


def _extract_line_items_from_text(text: str) -> list[LineItem]:
    febest_items = _extract_febest_line_items_from_text(text)
    if febest_items:
        return febest_items

    items: list[LineItem] = []
    line_pattern = re.compile(
        r"^(?P<brand>[A-Za-z][A-Za-z0-9& .-]+?)\s+"
        r"(?P<sku>[A-Z0-9-]{4,})\s+"
        r"(?P<desc>.+?)\s+"
        r"(?P<coo>[A-Z]{2})\s+"
        r"(?P<hs>\d{6,12})\s+"
        r"(?P<qty>\d+(?:\.\d+)?)\s+"
        r"(?P<price>[\d,]+(?:\.\d+)?\s*(?:\$US|US\$|\$ US|USD)?)\s+"
        r"(?P<total>[\d,]+(?:\.\d+)?\s*(?:\$US|US\$|\$ US|USD)?)\s+"
        r"(?P<vat>[\d,]+(?:\.\d+)?)$"
    )
    for line in text.splitlines():
        match = line_pattern.match(line.strip())
        if not match:
            continue
        data = match.groupdict()
        items.append(
            LineItem(
                raw_row=data,
                brand=data.get("brand"),
                sku=data.get("sku"),
                description=data.get("desc"),
                country_of_origin=data.get("coo"),
                hs_code=data.get("hs"),
                quantity=_parse_number(data.get("qty")),
                unit_price=_parse_number(data.get("price")),
                line_total=_parse_number(data.get("total")),
                vat=_parse_number(data.get("vat")),
                confidence_score=0.86,
            )
        )
    return items


def _extract_febest_line_items_from_text(text: str) -> list[LineItem]:
    row_pattern = re.compile(
        r"^(?P<line_no>\d+)\s+"
        r"(?P<type>[A-Za-z]+)\s+"
        r"(?P<sku>[A-Z0-9-]+)\s+"
        r"(?P<description>.+?)\s+"
        r"\$\s*(?P<unit_price>[\d,]+(?:\.\d+)?)\s+"
        r"(?P<quantity>\d+(?:\.\d+)?)\s+"
        r"(?:ea|each|pc|pcs)?\s+"
        r"\$\s*(?P<line_total>[\d,]+(?:\.\d+)?)$",
        flags=re.IGNORECASE,
    )
    stop_pattern = re.compile(r"^(Subtotal|Sales Tax|Total|Approval|July|\w+ \d{1,2}, \d{4})", flags=re.IGNORECASE)
    raw_rows: list[dict[str, str]] = []
    current: dict[str, str] | None = None
    in_items = False

    for raw_line in text.splitlines():
        line = re.sub(r"\s+", " ", raw_line.strip())
        if not line:
            continue
        if "Type Item Description" in line and "Unit Price" in line:
            in_items = True
            continue
        if not in_items:
            continue
        if stop_pattern.match(line):
            break
        match = row_pattern.match(line)
        if match:
            if current:
                raw_rows.append(current)
            current = match.groupdict()
            continue
        if current and not re.match(r"^\d+\s+", line):
            current["description"] = f"{current['description']} {line}".strip()

    if current:
        raw_rows.append(current)

    items: list[LineItem] = []
    for row in raw_rows:
        if row["type"].lower() == "shipping" or row["sku"].lower() == "shipping":
            continue
        items.append(
            LineItem(
                raw_row=row,
                sku=row["sku"],
                description=row["description"],
                quantity=_parse_number(row["quantity"]),
                unit_price=_parse_number(row["unit_price"]),
                line_total=_parse_number(row["line_total"]),
                vat=0.0,
                confidence_score=0.9,
            )
        )
    return items


def _line_item_from_mapping(row: dict[str, str]) -> LineItem:
    normalized = {_normalize_key(k): v for k, v in row.items()}
    return LineItem(
        raw_row=row,
        brand=_first_value(normalized, ["brand"]),
        sku=_first_value(normalized, ["number", "sku", "partnumber", "partno"]),
        description=_first_value(normalized, ["description", "partname", "name"]),
        country_of_origin=_first_value(normalized, ["coo", "countryoforigin", "origin"]),
        hs_code=_first_value(normalized, ["hscode", "hs", "tariff"]),
        quantity=_parse_number(_first_value(normalized, ["qty", "quantity"])),
        unit_price=_parse_number(_first_value(normalized, ["price", "unitprice", "cost"])),
        line_total=_parse_number(_first_value(normalized, ["total", "linetotal", "amount"])),
        vat=_parse_number(_first_value(normalized, ["vat", "tax"])),
        confidence_score=0.92,
    )


def _find_header_row(rows: list[list[str]]) -> int | None:
    expected = {"number", "description", "qty", "price", "total"}
    for index, row in enumerate(rows):
        tokens = {_normalize_key(cell) for cell in row}
        if len(expected.intersection(tokens)) >= 4:
            return index
    return None


def _looks_like_summary_row(row: list[str]) -> bool:
    joined = " ".join(row).lower()
    return any(label in joined for label in ["subtotal", "shipping", "total:", "powered by"])


def _detect_currency(text: str) -> str | None:
    for code, patterns in CURRENCY_PATTERNS.items():
        if any(re.search(pattern, text, flags=re.IGNORECASE) for pattern in patterns):
            return "USD" if code == "USD" else code
    return None


def _extract_labeled_amount(text: str, labels: list[str]) -> float | None:
    for label in labels:
        matches = re.findall(rf"{re.escape(label)}(?:\s*\([^)]*\))?\s*:?\s*([\d,]+(?:\.\d+)?)", text, flags=re.IGNORECASE)
        if matches:
            return _parse_number(matches[-1])
    return None


def _extract_labeled_money(text: str, labels: list[str]) -> tuple[float | None, str | None]:
    for label in labels:
        pattern = rf"{re.escape(label)}(?:\s*\([^)]*\))?\s*:?\s*(\$US|US\$|\$\s*US|USD|AED|JPY|CAD|GBP|\$)?\s*([\d,]+(?:\.\d+)?)(?:\s*(\$US|US\$|\$\s*US|USD|AED|JPY|CAD|GBP))?"
        matches = re.findall(pattern, text, flags=re.IGNORECASE)
        if matches:
            raw_prefix, amount, raw_suffix = matches[-1]
            return _parse_number(amount), _normalize_currency(raw_suffix or raw_prefix)
    return None, None


def _extract_febest_shipping(text: str) -> tuple[float | None, str | None]:
    match = re.search(r"^\d+\s+Shipping\s+Shipping\s+Shipping\s+\$\s*[\d,]+(?:\.\d+)?\s+\d+(?:\.\d+)?\s+(?:ea|each|pc|pcs)?\s+\$\s*([\d,]+(?:\.\d+)?)$", text, flags=re.IGNORECASE | re.MULTILINE)
    if match:
        return _parse_number(match.group(1)), "USD"
    return None, None


def _extract_foreign_order_total(text: str, usd_currency: str | None) -> tuple[float | None, str | None]:
    patterns = [
        r"Total\s+UAE\s+Dirham\s*:?\s*([\d,]+(?:\.\d+)?)\s*(AED)?",
        r"Total\s+([A-Z]{3})\s*:?\s*([\d,]+(?:\.\d+)?)",
    ]
    for pattern in patterns:
        for match in re.finditer(pattern, text, flags=re.IGNORECASE):
            groups = match.groups()
            if len(groups) == 2 and re.fullmatch(r"[A-Z]{3}", groups[0] or "", flags=re.IGNORECASE):
                currency = _normalize_currency(groups[0])
                amount = _parse_number(groups[1])
            else:
                amount = _parse_number(groups[0])
                currency = _normalize_currency(groups[1] or "AED")
            if amount is not None and currency and currency != usd_currency:
                return amount, currency
    return None, None


def _sum_item_tax(items: list[LineItem]) -> float | None:
    values = [item.vat for item in items if item.vat is not None]
    return round(sum(values), 2) if values else None


def _first_match(text: str, patterns: list[str]) -> str | None:
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def _parse_date(value: str | None):
    if not value:
        return None
    for fmt in ("%d/%m/%Y", "%m/%d/%Y", "%Y-%m-%d", "%d/%m/%y", "%m/%d/%y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass
    return None


def _parse_number(value: str | int | float | None) -> float | None:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    match = re.search(r"-?[\d,]+(?:\.\d+)?", str(value))
    return float(match.group(0).replace(",", "")) if match else None


def _normalize_currency(value: str | None) -> str | None:
    if not value:
        return None
    normalized = re.sub(r"\s+", "", value.upper())
    if normalized in {"$", "$US", "US$", "$US", "USD"}:
        return "USD"
    return normalized


def _clean_cell(value: str | None) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def _normalize_key(value: str | None) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").lower())


def _first_value(mapping: dict[str, str], aliases: list[str]) -> str | None:
    for alias in aliases:
        key = _normalize_key(alias)
        if mapping.get(key) not in (None, ""):
            return mapping[key]
    return None


def _score_order(order: OrderConfirmation) -> float:
    score = 0.35
    if order.supplier_name and order.supplier_name != "Unknown Supplier":
        score += 0.1
    if order.invoice_number:
        score += 0.1
    if order.currency:
        score += 0.1
    if order.line_items:
        score += 0.25
    if order.order_total is not None:
        score += 0.1
    return min(score, 0.99)
