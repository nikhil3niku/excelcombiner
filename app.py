from __future__ import annotations

import pandas as pd
import streamlit as st

from processor import ProcessConfig, process_excel, to_excel_bytes


st.set_page_config(page_title="Excel Sheets Combiner", layout="wide")

st.title("Excel Sheets Combiner")
st.caption("Upload a raw Excel file with multiple sheets. I’ll combine, organize, and standardize it into one sheet. Credit/Debit notes become negative entries.")

with st.expander("Output columns template", expanded=False):
    st.code(
        "GSTIN_of_supplier,Trade_Legal_name,Document_Number,Document_Date,Document_Value,Taxable_Value,Integrated_Tax,Central_Tax,State_UT_Tax,Cess,Total_Tax",
        language="text",
    )

uploaded = st.file_uploader("Upload Excel file (.xlsx preferred)", type=["xlsx"])

left, right = st.columns([1, 1])
with left:
    negative_notes = st.checkbox("Make debit and credit notes negative", value=True)
with right:
    threshold = st.slider("Column name fuzzy-match threshold", min_value=65, max_value=95, value=80, step=1)

if uploaded is not None:
    cfg = ProcessConfig(
        make_debit_and_credit_negative=negative_notes,
        fuzzy_match_threshold=threshold,
        keep_source_sheet_column=True,
    )
    with st.spinner("Processing..."):
        df, mappings = process_excel(uploaded, cfg)

    st.success(f"Processed {len(mappings)} sheet(s), total rows: {len(df)}")

    with st.expander("Column mapping per sheet"):
        mapping_rows = []
        for sheet, mp in mappings.items():
            for target, matched in mp.items():
                mapping_rows.append({"Sheet": sheet, "Target Column": target, "Matched From": matched})
        st.dataframe(pd.DataFrame(mapping_rows), use_container_width=True, height=240)

    st.subheader("Preview")
    st.dataframe(df.head(1000), use_container_width=True)

    st.download_button(
        "Download CSV",
        data=df.to_csv(index=False).encode("utf-8-sig"),
        file_name="combined.csv",
        mime="text/csv",
    )

    st.download_button(
        "Download Excel",
        data=to_excel_bytes(df, sheet_name="Combined"),
        file_name="combined.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("Upload an Excel file to begin.")