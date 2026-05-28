from __future__ import annotations

import re
from pathlib import Path

from openpyxl import load_workbook

from models import CompanyMappingProfile, MappingDecision, OrderConfirmation


FIELD_LABELS = {
    "combined_part": ["Part Name / SKU", "Part/SKU", "Part Name/SKU"],
    "sku": ["SKU", "Part Number", "Number"],
    "description": ["Description", "Part Name", "Name"],
    "quantity": ["Quantity", "Qty"],
    "currency": ["Currency", "Currency (JPY/CAD/GBP/USD)"],
    "unit_price": ["Cost (Local)", "Local Cost", "Unit Cost", "Price"],
    "foreign_order_value": ["Foreign Order Value:"],
    "usd_order_value": ["USD Order Value:"],
    "exchange_rate": ["Exchange Rate:"],
    "total_shipping_foreign": ["Total Shipping (Foreign):"],
    "total_shipping_usd": ["Total Shipping (USD):"],
    "total_tax_foreign": ["Total Tax (Foreign):"],
    "total_tax_usd": ["Total Tax (USD):", "Total Tax (UDS):"],
    "order_total_usd": ["Order Total (USD):"],
    "margin": ["Margin:"],
}


DEFAULT_SOURCE_TO_TARGET = {
    "Number": "combined_part",
    "Description": "combined_part",
    "Qty": "quantity",
    "Price": "unit_price",
    "Currency": "currency",
    "Shipping": "total_shipping_usd",
    "VAT": "total_tax_usd",
    "Tax": "total_tax_usd",
    "Order Total": "order_total_usd",
}


def inspect_workbook_fields(template_path: str | Path) -> dict[str, str]:
    wb = load_workbook(template_path, data_only=False)
    fields: dict[str, str] = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.strip():
                    normalized = normalize_label(cell.value)
                    fields.setdefault(normalized, cell.value.strip())
    return fields


def build_mapping_decisions(
    order: OrderConfirmation,
    template_path: str | Path,
    profile: CompanyMappingProfile | None = None,
) -> list[MappingDecision]:
    workbook_fields = inspect_workbook_fields(template_path)
    decisions: list[MappingDecision] = []

    samples = {
        "Number": order.line_items[0].sku if order.line_items else None,
        "Description": order.line_items[0].description if order.line_items else None,
        "Qty": order.line_items[0].quantity if order.line_items else None,
        "Price": order.line_items[0].unit_price if order.line_items else None,
        "Currency": order.currency,
        "Shipping": order.shipping_amount,
        "VAT": order.tax_amount,
        "Order Total": order.order_total,
    }

    for source_field, extracted_value in samples.items():
        target_key = _choose_target_key(source_field, workbook_fields, profile)
        proposed = resolve_target_label(target_key, workbook_fields)
        confidence = _mapping_confidence(target_key, proposed, workbook_fields, profile)
        reason = ""
        if source_field in {"Number", "Description"} and target_key == "combined_part":
            reason = "Worksheet appears to use a combined part/SKU column."
        if not proposed:
            reason = "No matching worksheet field found."
        decisions.append(
            MappingDecision(
                extracted_field=source_field,
                extracted_value=extracted_value,
                proposed_worksheet_field=target_key if proposed else None,
                confidence=confidence,
                requires_approval=confidence < 0.85 or not proposed,
                reason=reason,
            )
        )
    return decisions


def worksheet_target_options(template_path: str | Path) -> list[str]:
    fields = inspect_workbook_fields(template_path)
    options = []
    for key in FIELD_LABELS:
        if resolve_target_label(key, fields):
            options.append(key)
    options.append("ignore")
    return options


def resolve_target_label(target_key: str | None, workbook_fields: dict[str, str]) -> str | None:
    if not target_key or target_key == "ignore":
        return None
    for label in FIELD_LABELS.get(target_key, []):
        found = workbook_fields.get(normalize_label(label))
        if found:
            return found
    return None


def default_target_for_source(source_field: str, workbook_fields: dict[str, str]) -> str:
    has_sku = resolve_target_label("sku", workbook_fields) is not None
    has_description = resolve_target_label("description", workbook_fields) is not None
    has_combined = resolve_target_label("combined_part", workbook_fields) is not None

    if source_field == "Number":
        if has_sku:
            return "sku"
        if has_combined:
            return "combined_part"
    if source_field == "Description":
        if has_description:
            return "description"
        if has_combined:
            return "combined_part"
    return DEFAULT_SOURCE_TO_TARGET[source_field]


def create_profile_from_decisions(
    supplier_name: str,
    decisions: list[MappingDecision],
    existing: CompanyMappingProfile | None = None,
) -> CompanyMappingProfile:
    profile = existing or CompanyMappingProfile(supplier_name=supplier_name)
    profile.supplier_name = supplier_name
    profile.supplier_identifier_patterns = sorted(
        set(profile.supplier_identifier_patterns + [supplier_name] + _supplier_pattern_hints(supplier_name))
    )
    profile.header_aliases.update(
        {
            "Number": "sku",
            "Description": "description",
            "Qty": "quantity",
            "Price": "unit_price",
            "Total": "line_total",
            "VAT": "vat",
        }
    )
    for decision in decisions:
        if decision.proposed_worksheet_field and decision.proposed_worksheet_field != "ignore":
            profile.column_mapping[decision.extracted_field] = decision.proposed_worksheet_field
    profile.notes = "Confirmed in Streamlit review screen."
    return profile


def normalize_label(value: str | None) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").lower())


def _profile_target(profile: CompanyMappingProfile | None, source_field: str) -> str | None:
    if not profile:
        return None
    return profile.column_mapping.get(source_field)


def _choose_target_key(
    source_field: str,
    workbook_fields: dict[str, str],
    profile: CompanyMappingProfile | None,
) -> str:
    remembered = _profile_target(profile, source_field)
    if remembered and resolve_target_label(remembered, workbook_fields):
        return remembered
    return default_target_for_source(source_field, workbook_fields)


def _mapping_confidence(
    target_key: str,
    proposed_label: str | None,
    workbook_fields: dict[str, str],
    profile: CompanyMappingProfile | None,
) -> float:
    if not proposed_label:
        return 0.35
    if profile and target_key in profile.column_mapping.values():
        return 0.96
    exact_labels = FIELD_LABELS.get(target_key, [])
    return 0.92 if any(normalize_label(label) in workbook_fields for label in exact_labels) else 0.78


def _supplier_pattern_hints(supplier_name: str) -> list[str]:
    lower = supplier_name.lower()
    if "ps auto" in lower:
        return ["partsouq.com", "PS Auto Goods Wholesalers"]
    if "." in lower:
        return [lower]
    return []
