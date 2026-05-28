from __future__ import annotations

import json
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from models import CompanyMappingProfile


class MemoryStore:
    def __init__(self, db_path: str | Path = "company_memory.sqlite3") -> None:
        self.db_path = Path(db_path)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        return sqlite3.connect(self.db_path)

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS company_profiles (
                    supplier_name TEXT PRIMARY KEY,
                    supplier_identifier_patterns TEXT NOT NULL,
                    header_aliases TEXT NOT NULL,
                    column_mapping TEXT NOT NULL,
                    currency_rules TEXT NOT NULL,
                    shipping_rules TEXT NOT NULL,
                    tax_rules TEXT NOT NULL,
                    total_rules TEXT NOT NULL,
                    confidence_threshold REAL NOT NULL,
                    notes TEXT NOT NULL,
                    last_confirmed_at TEXT NOT NULL
                )
                """
            )

    def get_profile(self, supplier_name: str | None, source_text: str = "") -> CompanyMappingProfile | None:
        if not supplier_name:
            return None
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM company_profiles WHERE supplier_name = ?", (supplier_name,)).fetchone()
            if not row and source_text:
                rows = conn.execute("SELECT * FROM company_profiles").fetchall()
                for candidate in rows:
                    profile = self._profile_from_row(candidate)
                    if any(pattern.lower() in source_text.lower() for pattern in profile.supplier_identifier_patterns):
                        return profile
                return None
            return self._profile_from_row(row) if row else None

    def save_profile(self, profile: CompanyMappingProfile) -> None:
        profile.last_confirmed_at = datetime.utcnow()
        payload = profile.model_dump(mode="json")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO company_profiles (
                    supplier_name, supplier_identifier_patterns, header_aliases, column_mapping,
                    currency_rules, shipping_rules, tax_rules, total_rules, confidence_threshold,
                    notes, last_confirmed_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(supplier_name) DO UPDATE SET
                    supplier_identifier_patterns=excluded.supplier_identifier_patterns,
                    header_aliases=excluded.header_aliases,
                    column_mapping=excluded.column_mapping,
                    currency_rules=excluded.currency_rules,
                    shipping_rules=excluded.shipping_rules,
                    tax_rules=excluded.tax_rules,
                    total_rules=excluded.total_rules,
                    confidence_threshold=excluded.confidence_threshold,
                    notes=excluded.notes,
                    last_confirmed_at=excluded.last_confirmed_at
                """,
                (
                    profile.supplier_name,
                    json.dumps(payload["supplier_identifier_patterns"]),
                    json.dumps(payload["header_aliases"]),
                    json.dumps(payload["column_mapping"]),
                    json.dumps(payload["currency_rules"]),
                    json.dumps(payload["shipping_rules"]),
                    json.dumps(payload["tax_rules"]),
                    json.dumps(payload["total_rules"]),
                    profile.confidence_threshold,
                    profile.notes,
                    payload["last_confirmed_at"],
                ),
            )

    def list_profiles(self) -> list[CompanyMappingProfile]:
        with self._connect() as conn:
            return [self._profile_from_row(row) for row in conn.execute("SELECT * FROM company_profiles ORDER BY supplier_name")]

    def reset(self) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM company_profiles")

    def _profile_from_row(self, row: Any) -> CompanyMappingProfile:
        fields = [
            "supplier_name",
            "supplier_identifier_patterns",
            "header_aliases",
            "column_mapping",
            "currency_rules",
            "shipping_rules",
            "tax_rules",
            "total_rules",
            "confidence_threshold",
            "notes",
            "last_confirmed_at",
        ]
        data = dict(zip(fields, row))
        for key in [
            "supplier_identifier_patterns",
            "header_aliases",
            "column_mapping",
            "currency_rules",
            "shipping_rules",
            "tax_rules",
            "total_rules",
        ]:
            data[key] = json.loads(data[key] or "{}")
        return CompanyMappingProfile(**data)
