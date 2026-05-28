# Pricing Worksheet Filler

This tool fills the saved pricing worksheet from an uploaded order confirmation.

## Run Locally

1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Install dependencies:

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

4. Start the app:

```bash
.venv/bin/streamlit run app.py
```

5. Open the local URL shown in the terminal.

## Normal Use

1. Upload the order confirmation PDF.
2. Review extracted invoice fields and line items.
3. Confirm the proposed worksheet mappings.
4. Click **Approve mapping and generate worksheet**.
5. Use the generated file from the app output path or click the download button.

## Pricing Worksheet Template

The saved worksheet template is:

```text
templates/pricing_worksheet_template.xlsx
```

To replace it, expand **Pricing worksheet template** in the app and upload a new `.xlsx`.

## Company Memory

The app creates `company_memory.sqlite3` after mappings are approved. This file stores supplier-specific mapping decisions so future confirmations from that supplier are faster.

To reset memory, use **Reset all mappings** in the sidebar.
