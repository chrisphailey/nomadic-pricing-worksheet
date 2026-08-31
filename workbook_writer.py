from __future__ import annotations

import re
import shutil
from copy import copy
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, range_boundaries

from mapper import FIELD_LABELS, normalize_label
from models import OrderConfirmation, WorkbookWriteResult


INPUT_KEYS = {
    "combined_part",
    "sku",
    "description",
    "quantity",
    "currency",
    "unit_price",
}


def write_completed_workbook(
    template_path: str | Path,
    order: OrderConfirmation,
    approved_mapping: dict[str, str],
    output_dir: str | Path = "outputs",
    exchange_rate: float | None = None,
    margin_override: float | None = None,
) -> WorkbookWriteResult:
    template_path = Path(template_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / build_output_filename(order)
    shutil.copyfile(template_path, output_path)

    wb = load_workbook(output_path, data_only=False)
    ws, header_row, headers = find_item_table(wb)
    warnings: list[str] = []
    if not ws:
        raise ValueError("Could not find worksheet item table headers.")

    table_ref = _primary_table_ref(ws, header_row)
    available_rows = _available_item_rows(table_ref, header_row, ws.max_row)
    if len(order.line_items) > available_rows:
        add_count = len(order.line_items) - available_rows
        insert_at = header_row + available_rows + 1
        ws.insert_rows(insert_at, add_count)
        template_row = insert_at - 1
        for offset in range(add_count):
            _copy_row(ws, template_row, insert_at + offset)
        _extend_tables(ws, add_count, insert_at)

    written_rows = 0
    for index, item in enumerate(order.line_items):
        row_num = header_row + 1 + index
        write_values = _line_item_write_values(order, item, approved_mapping)
        for target_key, value in write_values.items():
            column = _column_for_target(target_key, headers)
            if column is None:
                if target_key in INPUT_KEYS:
                    warnings.append(f"Worksheet target column not found for {target_key}.")
                continue
            cell = ws.cell(row=row_num, column=column)
            if _is_formula(cell.value):
                warnings.append(f"Skipped formula cell {cell.coordinate} for {target_key}.")
                continue
            cell.value = value
        written_rows += 1

    write_summary_inputs(wb, order, exchange_rate, warnings, margin_override)
    validation = validate_workbook(wb, ws, header_row, headers, order, written_rows)
    warnings.extend(validation.pop("warnings", []))
    wb.save(output_path)
    return WorkbookWriteResult(
        output_path=str(output_path),
        warnings=sorted(set(warnings)),
        written_rows=written_rows,
        validation=validation,
    )


def find_item_table(wb):
    required = {"quantity", "currency", "unit_price"}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            headers = {}
            for cell in row:
                if isinstance(cell.value, str):
                    key = _target_key_for_label(cell.value)
                    if key:
                        headers[key] = cell.column
            if required.issubset(headers) and ("combined_part" in headers or "sku" in headers or "description" in headers):
                return ws, row[0].row, headers
    return None, None, {}


def write_summary_inputs(
    wb,
    order: OrderConfirmation,
    exchange_rate: float | None,
    warnings: list[str],
    margin_override: float | None,
) -> None:
    values = _summary_values(order, exchange_rate)
    for ws in wb.worksheets:
        targets = _summary_target_cells(ws)
        _write_order_value_pair(targets, values)
        _write_currency_pair(
            targets,
            "total_shipping_foreign",
            "total_shipping_usd",
            values["shipping_amount"],
            values["shipping_currency"],
            values["foreign_currency"],
            warnings,
            "Shipping",
        )
        _write_currency_pair(
            targets,
            "total_tax_foreign",
            "total_tax_usd",
            values["tax_amount"],
            values["tax_currency"],
            values["foreign_currency"],
            warnings,
            "Tax",
        )
        if values["exchange_rate"] is not None and "exchange_rate" in targets:
            targets["exchange_rate"].value = values["exchange_rate"]
        if values["order_total_usd"] is not None and "order_total_usd" in targets:
            targets["order_total_usd"].value = values["order_total_usd"]

        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                if ":" not in cell.value:
                    continue
                label_key = _summary_key_for_label(cell.value)
                if not label_key:
                    continue
                target = ws.cell(row=cell.row, column=cell.column + 1)
                if _is_formula(target.value):
                    continue
                if label_key == "margin":
                    if margin_override is not None:
                        target.value = margin_override
                    continue
                if label_key in {
                    "foreign_order_value",
                    "usd_order_value",
                    "exchange_rate",
                    "total_shipping_foreign",
                    "total_shipping_usd",
                    "total_tax_foreign",
                    "total_tax_usd",
                    "order_total_usd",
                }:
                    continue
                if values.get(label_key) is not None:
                    target.value = values[label_key]


def validate_workbook(wb, ws, header_row: int, headers: dict[str, int], order: OrderConfirmation, written_rows: int) -> dict:
    warnings: list[str] = []
    for key in ["quantity", "unit_price"]:
        col = headers.get(key)
        if not col:
            warnings.append(f"Worksheet target column could not be found for {key}.")
            continue
        for idx in range(written_rows):
            if ws.cell(row=header_row + 1 + idx, column=col).value in (None, ""):
                warnings.append(f"A row was skipped or missing {key} at row {header_row + 1 + idx}.")
    formula_cells = 0
    for row in ws.iter_rows():
        for cell in row:
            if _is_formula(cell.value):
                formula_cells += 1
    line_sum = round(sum(item.line_total or 0 for item in order.line_items), 2)
    if order.order_total and line_sum and order.shipping_amount is not None:
        expected_total = round(line_sum + order.shipping_amount + (order.tax_amount or 0), 2)
        if abs(expected_total - order.order_total) > max(1.0, order.order_total * 0.02):
            warnings.append("Sum of line totals plus shipping/tax does not match confirmation total.")
    if not order.currency:
        warnings.append("Currency is unknown.")
    return {
        "warnings": warnings,
        "formula_cells_preserved": formula_cells,
        "line_item_subtotal": line_sum,
        "confirmation_total": order.order_total,
    }


def build_output_filename(order: OrderConfirmation) -> str:
    supplier = _slug(order.supplier_name or "supplier")
    invoice = _slug(order.invoice_number or "invoice")
    day = order.invoice_date or date.today()
    return f"pricing_{supplier}_{invoice}_{day.isoformat()}.xlsx"


def _line_item_write_values(order: OrderConfirmation, item, approved_mapping: dict[str, str]) -> dict[str, str | float | None]:
    combined = " - ".join(part for part in [item.sku, item.description] if part)
    values_by_source = {
        "Number": {"combined_part": combined, "sku": item.sku},
        "Description": {"combined_part": combined, "description": item.description},
        "Qty": {"quantity": item.quantity},
        "Price": {"unit_price": item.unit_price},
        "Currency": {"currency": order.currency},
    }
    result: dict[str, str | float | None] = {}
    for source, targets in values_by_source.items():
        target = approved_mapping.get(source)
        if not target or target == "ignore":
            continue
        result[target] = targets.get(target)
    return result


def _summary_values(order: OrderConfirmation, exchange_rate: float | None) -> dict[str, float | str | None]:
    rate = exchange_rate if exchange_rate is not None else _infer_exchange_rate(order)
    subtotal = round(sum((item.line_total or 0) for item in order.line_items), 2) or None
    foreign_currency = order.foreign_currency or (order.currency if order.currency != "USD" else None)
    usd_order_value = order.order_total if _is_usd(order.order_total_currency or order.currency) else None
    foreign_order_value = order.foreign_order_value
    if foreign_order_value is None and usd_order_value is not None and _is_usd(order.order_total_currency or order.currency):
        foreign_order_value = usd_order_value
    elif foreign_order_value is None and usd_order_value is not None and rate:
        foreign_order_value = usd_order_value / rate
    if usd_order_value is None and foreign_order_value is not None and rate:
        usd_order_value = foreign_order_value * rate
    return {
        "foreign_order_value": foreign_order_value if foreign_order_value is not None else subtotal,
        "usd_order_value": usd_order_value if usd_order_value is not None else (subtotal * rate if subtotal is not None and rate is not None else None),
        "exchange_rate": rate,
        "order_total_usd": usd_order_value,
        "shipping_amount": order.shipping_amount,
        "shipping_currency": order.shipping_currency or order.currency,
        "tax_amount": order.tax_amount,
        "tax_currency": order.tax_currency or order.currency,
        "foreign_currency": foreign_currency,
    }


def _summary_target_cells(ws) -> dict[str, object]:
    targets = {}
    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str) or ":" not in cell.value:
                continue
            key = _summary_key_for_label(cell.value)
            if key:
                targets[key] = ws.cell(row=cell.row, column=cell.column + 1)
    return targets


def _write_order_value_pair(targets: dict[str, object], values: dict[str, float | str | None]) -> None:
    foreign_cell = targets.get("foreign_order_value")
    usd_cell = targets.get("usd_order_value")
    rate_cell = targets.get("exchange_rate")
    if foreign_cell and values["foreign_order_value"] is not None:
        foreign_cell.value = values["foreign_order_value"]
    if usd_cell and values["usd_order_value"] is not None:
        usd_cell.value = values["usd_order_value"]
    if rate_cell and values["exchange_rate"] is None and foreign_cell and usd_cell:
        rate_cell.value = f"={usd_cell.coordinate}/{foreign_cell.coordinate}"


def _write_currency_pair(
    targets: dict[str, object],
    foreign_key: str,
    usd_key: str,
    amount: float | str | None,
    amount_currency: str | None,
    foreign_currency: str | None,
    warnings: list[str],
    label: str,
) -> None:
    foreign_cell = targets.get(foreign_key)
    usd_cell = targets.get(usd_key)
    rate_cell = targets.get("exchange_rate")
    if amount is None:
        warnings.append(f"{label} is missing.")
        return
    if not foreign_cell or not usd_cell:
        warnings.append(f"{label} worksheet summary cells are missing.")
        return
    if _is_usd(amount_currency):
        usd_cell.value = amount
        foreign_cell.value = f"={usd_cell.coordinate}/{rate_cell.coordinate}" if rate_cell else None
        return
    if foreign_currency and amount_currency == foreign_currency:
        foreign_cell.value = amount
        usd_cell.value = f"={foreign_cell.coordinate}*{rate_cell.coordinate}" if rate_cell else None
        return
    if foreign_currency and not amount_currency:
        foreign_cell.value = amount
        usd_cell.value = f"={foreign_cell.coordinate}*{rate_cell.coordinate}" if rate_cell else None
        return
    if amount_currency:
        warnings.append(f"{label} currency {amount_currency} did not match USD or {foreign_currency}.")
    foreign_cell.value = amount
    usd_cell.value = f"={foreign_cell.coordinate}*{rate_cell.coordinate}" if rate_cell else None


def _infer_exchange_rate(order: OrderConfirmation) -> float | None:
    if order.foreign_order_value and order.order_total and _is_usd(order.order_total_currency or order.currency):
        return order.order_total / order.foreign_order_value
    if order.currency == "USD" and not order.foreign_order_value:
        return 1.0
    return None


def _is_usd(currency: str | None) -> bool:
    return currency == "USD"


def _column_for_target(target_key: str, headers: dict[str, int]) -> int | None:
    return headers.get(target_key)


def _target_key_for_label(label: str) -> str | None:
    normalized = normalize_label(label)
    for key, labels in FIELD_LABELS.items():
        if key not in INPUT_KEYS:
            continue
        if normalized in {normalize_label(candidate) for candidate in labels}:
            return key
    return None


def _summary_key_for_label(label: str) -> str | None:
    normalized = normalize_label(label).replace("uds", "usd")
    for key, labels in FIELD_LABELS.items():
        if key in INPUT_KEYS:
            continue
        for candidate in labels:
            if normalized == normalize_label(candidate).replace("uds", "usd"):
                return key
    return None


def _is_formula(value) -> bool:
    return isinstance(value, str) and value.startswith("=")


def _primary_table_ref(ws, header_row: int) -> str | None:
    for table in ws.tables.values():
        min_col, min_row, max_col, max_row = range_boundaries(table.ref)
        if min_row == header_row:
            return table.ref
    return None


def _available_item_rows(table_ref: str | None, header_row: int, max_row: int) -> int:
    if table_ref:
        _, _, _, max_row = range_boundaries(table_ref)
    return max(0, max_row - header_row)


def _extend_tables(ws, added_rows: int, insert_at: int) -> None:
    for table in ws.tables.values():
        min_col, min_row, max_col, max_row = range_boundaries(table.ref)
        if max_row >= insert_at - 1:
            table.ref = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row + added_rows}"


def _copy_row(ws, src_row: int, dst_row: int) -> None:
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for col in range(1, ws.max_column + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        dst._style = copy(src._style)
        if src.has_style:
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format
            dst.protection = copy(src.protection)
        if _is_formula(src.value):
            dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate)
        else:
            dst.value = None


def _slug(value: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9]+", "_", value).strip("_").lower()
    return slug[:60] or "file"
