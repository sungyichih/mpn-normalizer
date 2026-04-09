import io
from pathlib import Path

import pandas as pd
import streamlit as st


st.set_page_config(page_title="MPN Normalizer", layout="wide")


def normalize_text(value):
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return text


def read_mpn_sheet(uploaded_file, sheet_name=None, data_start_row=6):
    # Excel row 6 means skip first 5 rows
    skiprows = max(data_start_row - 1, 0)

    if sheet_name:
        df = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None, skiprows=skiprows)
    else:
        df = pd.read_excel(uploaded_file, header=None, skiprows=skiprows)

    if df.shape[1] < 7:
        raise ValueError("The sheet does not contain enough columns. Need at least columns D, F, G.")

    # D=3, F=5, G=6
    work = df.iloc[:, [3, 5, 6]].copy()
    work.columns = ["SPN", "MFG", "MPN"]

    for col in ["SPN", "MFG", "MPN"]:
        work[col] = work[col].apply(normalize_text)

    # Keep rows with SPN + MPN
    work = work[(work["SPN"] != "") & (work["MPN"] != "")].copy()

    # Remove duplicates
    normalized = work.drop_duplicates().reset_index(drop=True)

    return normalized


def build_conflict_report(normalized_df):
    # Find MPN mapped to more than one SPN
    grouped = (
        normalized_df.groupby("MPN")["SPN"]
        .agg(lambda x: sorted(set(x)))
        .reset_index()
    )
    grouped["SPN_Count"] = grouped["SPN"].apply(len)
    grouped["SPN_List"] = grouped["SPN"].apply(lambda x: " / ".join(x))

    conflict_df = grouped[grouped["SPN_Count"] > 1].copy()
    conflict_df = conflict_df[["MPN", "SPN_Count", "SPN_List"]].reset_index(drop=True)

    return conflict_df


def build_summary(normalized_df):
    spn_count = normalized_df["SPN"].nunique()
    mpn_count = normalized_df["MPN"].nunique()
    mfg_count = normalized_df["MFG"].nunique() if "MFG" in normalized_df.columns else 0
    total_rows = len(normalized_df)

    return {
        "total_rows": total_rows,
        "unique_spn": spn_count,
        "unique_mpn": mpn_count,
        "unique_mfg": mfg_count,
    }


def make_excel_file(normalized_df, conflict_df, summary_dict, rule_mode):
    buffer = io.BytesIO()

    summary_df = pd.DataFrame(
        [
            {"Metric": "Rule Mode", "Value": rule_mode},
            {"Metric": "Total Rows", "Value": summary_dict["total_rows"]},
            {"Metric": "Unique SPN", "Value": summary_dict["unique_spn"]},
            {"Metric": "Unique MPN", "Value": summary_dict["unique_mpn"]},
            {"Metric": "Unique MFG", "Value": summary_dict["unique_mfg"]},
            {"Metric": "Shared MPN Count", "Value": len(conflict_df)},
        ]
    )

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        normalized_df.to_excel(writer, sheet_name="Normalized_MPN", index=False)
        conflict_df.to_excel(writer, sheet_name="MPN_Conflict_Report", index=False)
        summary_df.to_excel(writer, sheet_name="Summary", index=False)

    buffer.seek(0)
    return buffer


st.title("MPN Normalizer")
st.caption("Read MPN sheet from Excel, normalize SPN / MFG / MPN mapping, and flag shared MPNs.")

uploaded_file = st.file_uploader(
    "Upload Excel file",
    type=["xlsx", "xls"],
)

col1, col2 = st.columns(2)
with col1:
    sheet_name = st.text_input("Sheet name (optional)", value="")
with col2:
    data_start_row = st.number_input("Data starts at row", min_value=1, value=6, step=1)

rule_mode = st.selectbox(
    "Customer rule for shared MPN (one MPN mapped to multiple SPNs)",
    [
        "Allow shared MPN",
        "Warning only",
        "Not allowed",
    ],
)

process = st.button("Process file", type="primary")

if process:
    if uploaded_file is None:
        st.error("Please upload an Excel file first.")
    else:
        try:
            normalized_df = read_mpn_sheet(
                uploaded_file=uploaded_file,
                sheet_name=sheet_name.strip() or None,
                data_start_row=int(data_start_row),
            )

            conflict_df = build_conflict_report(normalized_df)
            summary = build_summary(normalized_df)

            st.success("File processed successfully.")

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Rows", summary["total_rows"])
            c2.metric("Unique SPN", summary["unique_spn"])
            c3.metric("Unique MPN", summary["unique_mpn"])
            c4.metric("Shared MPN", len(conflict_df))

            st.subheader("Normalized MPN Preview")
            st.dataframe(normalized_df, use_container_width=True)

            st.subheader("Shared MPN Report")
            if conflict_df.empty:
                st.info("No shared MPN found.")
            else:
                if rule_mode == "Allow shared MPN":
                    st.info("Shared MPN is allowed for this customer.")
                elif rule_mode == "Warning only":
                    st.warning("Shared MPN found. Please review before finalizing.")
                elif rule_mode == "Not allowed":
                    st.error("Shared MPN found. This customer rule does not allow it.")

                st.dataframe(conflict_df, use_container_width=True)

            excel_data = make_excel_file(normalized_df, conflict_df, summary, rule_mode)

            st.download_button(
                label="Download result Excel",
                data=excel_data,
                file_name="normalized_mpn_with_conflict_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        except Exception as e:
            st.error(f"Processing failed: {e}")