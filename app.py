from __future__ import annotations

import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from extractor import extract_order_confirmation
from mapper import build_mapping_decisions, create_profile_from_decisions, worksheet_target_options
from memory_store import MemoryStore
from models import MappingDecision
from workbook_writer import write_completed_workbook


st.set_page_config(page_title="Order Confirmation to Pricing Worksheet", layout="wide")

DEFAULT_TEMPLATE_PATH = Path("templates/pricing_worksheet_template.xlsx")


def save_upload(uploaded_file, suffix: str) -> Path:
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded_file.getvalue())
    tmp.close()
    return Path(tmp.name)


def decisions_to_rows(decisions: list[MappingDecision]) -> list[dict]:
    return [
        {
            "Extracted field": decision.extracted_field,
            "Extracted value": decision.extracted_value,
            "Proposed worksheet field": decision.proposed_worksheet_field or "ignore",
            "Confidence": round(decision.confidence, 2),
            "Approved": not decision.requires_approval,
            "Reason": decision.reason,
        }
        for decision in decisions
    ]


st.title("Order Confirmation to Pricing Worksheet")
st.caption("Upload an order confirmation, review the extracted fields, then download a completed pricing worksheet.")

store = MemoryStore()

with st.expander("Pricing worksheet template", expanded=False):
    if DEFAULT_TEMPLATE_PATH.exists():
        st.success(f"Using saved template: {DEFAULT_TEMPLATE_PATH.name}")
    else:
        st.error("No saved pricing worksheet template found.")
    main_replacement_template = st.file_uploader("Replace saved pricing worksheet template", type=["xlsx"], key="main_template_upload")
    if main_replacement_template and st.button("Save replacement pricing worksheet", type="secondary"):
        DEFAULT_TEMPLATE_PATH.parent.mkdir(parents=True, exist_ok=True)
        DEFAULT_TEMPLATE_PATH.write_bytes(main_replacement_template.getvalue())
        st.success("Saved the new pricing worksheet template.")
        st.rerun()

with st.sidebar:
    st.header("Pricing worksheet")
    if DEFAULT_TEMPLATE_PATH.exists():
        st.success(f"Using saved template: {DEFAULT_TEMPLATE_PATH.name}")
    else:
        st.error("No saved pricing worksheet template found.")

    replacement_template = st.file_uploader("Replace saved template", type=["xlsx"])
    if replacement_template and st.button("Save replacement template", type="secondary"):
        DEFAULT_TEMPLATE_PATH.parent.mkdir(parents=True, exist_ok=True)
        DEFAULT_TEMPLATE_PATH.write_bytes(replacement_template.getvalue())
        st.success("Saved the new pricing worksheet template.")
        st.rerun()

    st.header("Company memory")
    profiles = store.list_profiles()
    st.write(f"{len(profiles)} saved supplier profile(s)")
    if profiles:
        st.dataframe(pd.DataFrame([p.model_dump(mode="json") for p in profiles])[["supplier_name", "last_confirmed_at", "notes"]])
    if st.button("Reset all mappings", type="secondary"):
        store.reset()
        st.success("Company memory reset.")
        st.rerun()

confirmation_upload = st.file_uploader("Upload order confirmation", type=["pdf", "csv", "txt"])

if not DEFAULT_TEMPLATE_PATH.exists():
    st.info("Save a pricing worksheet template in the sidebar before processing confirmations.")
    st.stop()

if not confirmation_upload:
    st.info("Upload an order confirmation to begin.")
    st.stop()

template_path = DEFAULT_TEMPLATE_PATH

with st.spinner("Extracting order confirmation..."):
    order = extract_order_confirmation(confirmation_upload)

st.subheader("Extracted confirmation")
supplier_name = st.text_input("Supplier name", value=order.supplier_name or "Unknown Supplier")
order.supplier_name = supplier_name.strip() or "Unknown Supplier"

profile = store.get_profile(order.supplier_name)
if profile:
    st.success(f"Found saved mapping profile for {profile.supplier_name}.")
else:
    st.warning("No saved profile found. Proposed mappings were inferred from the file and worksheet headers.")

summary_cols = st.columns(6)
summary_cols[0].metric("Supplier", order.supplier_name or "Unknown")
summary_cols[1].metric("Invoice", order.invoice_number or "Unknown")
summary_cols[2].metric("Date", order.invoice_date.isoformat() if order.invoice_date else "Unknown")
summary_cols[3].metric("Currency", order.currency or "Unknown")
summary_cols[4].metric("Shipping", f"{order.shipping_amount:,.2f}" if order.shipping_amount is not None else "Missing")
summary_cols[5].metric("Total", f"{order.order_total:,.2f}" if order.order_total is not None else "Missing")
if order.foreign_order_value is not None:
    st.caption(f"Foreign order value detected: {order.foreign_order_value:,.2f} {order.foreign_currency or ''}".strip())

if order.extraction_notes:
    st.caption("Notes: " + " ".join(order.extraction_notes))

line_df = pd.DataFrame([item.model_dump() for item in order.line_items])
st.subheader("Line item preview")
if line_df.empty:
    st.error("No line items were found. Try a different confirmation file or add supplier-specific extraction rules.")
    st.stop()
st.dataframe(line_df[["sku", "description", "quantity", "unit_price", "line_total", "vat", "confidence_score"]], use_container_width=True)

decisions = build_mapping_decisions(order, template_path, profile)
options = worksheet_target_options(template_path)

st.subheader("Mapping review")
st.write("Confirm the target worksheet fields before generating the completed workbook.")
edited = st.data_editor(
    pd.DataFrame(decisions_to_rows(decisions)),
    use_container_width=True,
    hide_index=True,
    column_config={
        "Proposed worksheet field": st.column_config.SelectboxColumn("User override dropdown", options=options, required=True),
        "Confidence": st.column_config.ProgressColumn("Confidence", min_value=0, max_value=1),
        "Approved": st.column_config.CheckboxColumn("Approved"),
    },
    disabled=["Extracted field", "Extracted value", "Confidence", "Reason"],
)

needs_user_approval = edited[(edited["Confidence"] < 0.85) | (edited["Approved"] == False)]
if not needs_user_approval.empty:
    st.warning("One or more mappings still need approval. Check Approved after reviewing each proposed field.")

inferred_exchange_rate = None
if order.foreign_order_value and order.order_total and (order.order_total_currency or order.currency) == "USD":
    inferred_exchange_rate = order.order_total / order.foreign_order_value
requires_rate = order.currency != "USD" and inferred_exchange_rate is None
exchange_rate = None
if requires_rate:
    exchange_rate = st.number_input("Exchange rate to USD", min_value=0.0, value=0.0, step=0.01)
    if exchange_rate == 0:
        st.info("Enter an exchange rate before generating.")
        st.stop()
elif inferred_exchange_rate is not None:
    exchange_rate = inferred_exchange_rate
    st.caption(f"Exchange rate inferred from foreign and USD totals: {exchange_rate:.10f}")
else:
    st.caption("USD order detected. Exchange rate will be 1.")

override_margin = st.checkbox("Set a margin override")
margin_value = None
if override_margin:
    margin_value = st.number_input("Margin", min_value=0.0, max_value=10.0, value=0.5, step=0.05)

approved_mapping = dict(zip(edited["Extracted field"], edited["Proposed worksheet field"]))
can_generate = st.button("Approve mapping and generate worksheet", type="primary")

if can_generate:
    if not edited["Approved"].all():
        st.error("Please approve every mapping row before generating the worksheet.")
        st.stop()
    with st.spinner("Writing completed worksheet..."):
        output = write_completed_workbook(
            template_path=template_path,
            order=order,
            approved_mapping=approved_mapping,
            exchange_rate=exchange_rate,
            margin_override=margin_value,
        )
        saved_decisions = [
            MappingDecision(
                extracted_field=row["Extracted field"],
                extracted_value=row["Extracted value"],
                proposed_worksheet_field=row["Proposed worksheet field"],
                confidence=float(row["Confidence"]),
                requires_approval=not bool(row["Approved"]),
                reason=row["Reason"] or "",
            )
            for _, row in edited.iterrows()
        ]
        profile = create_profile_from_decisions(order.supplier_name or "Unknown Supplier", saved_decisions, profile)
        store.save_profile(profile)

    st.success(f"Wrote {output.written_rows} line item row(s). Mapping profile saved.")
    if output.warnings:
        st.warning("Warnings: " + " ".join(output.warnings))
    with open(output.output_path, "rb") as fh:
        st.download_button(
            "Download completed pricing worksheet",
            data=fh,
            file_name=Path(output.output_path).name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
