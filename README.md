# Order Confirmation to Pricing Worksheet

Working MVP Streamlit app that extracts line items from an uploaded order confirmation and fills a copied Excel pricing worksheet template without overwriting formula cells.

## Run Locally

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/streamlit run app.py
```

## How To Use

The pricing worksheet is saved in the app at:

```text
templates/pricing_worksheet_template.xlsx
```

For normal use:

1. Upload an order confirmation `.pdf`, `.csv`, or `.txt`.
2. Review the extracted supplier, invoice metadata, totals, and line items.
3. Confirm or correct the proposed worksheet field mappings.
4. Enter an exchange rate if the order is not USD.
5. Click **Approve mapping and generate worksheet**.
6. Download the completed `.xlsx`.

To replace the saved pricing worksheet, use **Replace saved template** in the sidebar.

## Current Sample Behavior

The PDF extractor supports text-based invoice PDFs with a parts table containing columns such as:

- Brand
- Number
- Description
- COO
- HSCode
- Qty
- Price
- Total
- VAT

The app maps:

- `Number` and `Description` to `Part Name / SKU` when the worksheet has a combined column.
- `Qty` to `Quantity`.
- `Price` to `Cost (Local)`.
- `$US`, `US$`, `$ US`, and `USD` to `USD`.
- Shipping and tax/VAT to matching side summary fields when present.

Formula cells are skipped. The app writes only non-formula input cells.

## Company Memory

Confirmed supplier mappings are saved in SQLite at:

```text
company_memory.sqlite3
```

The memory stores supplier name, detection patterns, header aliases, worksheet field decisions, confidence threshold, and notes. When the same supplier appears again, the app reuses the saved mapping profile.

To reset mappings, use the **Reset all mappings** button in the sidebar, or delete `company_memory.sqlite3`.

## Adding Supplier-Specific Rules

Add new supplier detection or parsing logic in `extractor.py`:

- `detect_supplier()` for logo text, domains, company names, or invoice headers.
- `_extract_line_items_from_tables()` for table-specific row cleanup.
- `_extract_common_fields()` for supplier-specific totals, shipping, tax, or invoice metadata.

Add worksheet mapping aliases in `mapper.py` by extending `FIELD_LABELS` and `DEFAULT_SOURCE_TO_TARGET`.

## Validation

After writing the workbook, the app checks that:

- Quantity and unit cost cells were populated.
- Formula cells remain formula cells.
- Line totals plus shipping/tax approximately match the confirmation total when possible.
- Missing shipping, tax, currency, skipped rows, or missing worksheet targets are reported as warnings.
