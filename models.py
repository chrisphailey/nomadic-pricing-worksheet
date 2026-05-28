from __future__ import annotations

from datetime import date, datetime
from typing import Any

from pydantic import BaseModel, Field


class LineItem(BaseModel):
    raw_row: dict[str, Any] = Field(default_factory=dict)
    brand: str | None = None
    sku: str | None = None
    description: str | None = None
    country_of_origin: str | None = None
    hs_code: str | None = None
    quantity: float | None = None
    unit_price: float | None = None
    line_total: float | None = None
    vat: float | None = None
    confidence_score: float = 0.0


class OrderConfirmation(BaseModel):
    supplier_name: str | None = None
    invoice_number: str | None = None
    invoice_date: date | None = None
    currency: str | None = None
    shipping_amount: float | None = None
    shipping_currency: str | None = None
    tax_amount: float | None = None
    tax_currency: str | None = None
    order_total: float | None = None
    order_total_currency: str | None = None
    foreign_order_value: float | None = None
    foreign_currency: str | None = None
    line_items: list[LineItem] = Field(default_factory=list)
    confidence_score: float = 0.0
    extraction_notes: list[str] = Field(default_factory=list)


class CompanyMappingProfile(BaseModel):
    supplier_name: str
    supplier_identifier_patterns: list[str] = Field(default_factory=list)
    header_aliases: dict[str, str] = Field(default_factory=dict)
    column_mapping: dict[str, str] = Field(default_factory=dict)
    currency_rules: dict[str, Any] = Field(default_factory=dict)
    shipping_rules: dict[str, Any] = Field(default_factory=dict)
    tax_rules: dict[str, Any] = Field(default_factory=dict)
    total_rules: dict[str, Any] = Field(default_factory=dict)
    confidence_threshold: float = 0.85
    notes: str = ""
    last_confirmed_at: datetime | None = None


class MappingDecision(BaseModel):
    extracted_field: str
    extracted_value: str | float | int | None = None
    proposed_worksheet_field: str | None = None
    confidence: float = 0.0
    requires_approval: bool = False
    reason: str = ""


class WorkbookWriteResult(BaseModel):
    output_path: str
    warnings: list[str] = Field(default_factory=list)
    written_rows: int = 0
    validation: dict[str, Any] = Field(default_factory=dict)
