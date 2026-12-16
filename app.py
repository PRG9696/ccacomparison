import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="CCA Transport Price Comparison", layout="wide")

st.title("🚌 CCA Transport Price Comparison Tool")
st.markdown("Automatically compares **Column D** (Match Key) and **Column U** (Price) across two Excel sheets.")

# Excel column indexes (0-based): D = 3, U = 20
COL_D_IDX = 3
COL_U_IDX = 20

def load_excel_sheet(uploaded_file, label_prefix, header_row):
    if uploaded_file is None:
        return None, None
    excel_file = pd.ExcelFile(uploaded_file)
    sheet = st.selectbox(
        f"Select sheet for {label_prefix}:",
        excel_file.sheet_names,
        key=f"{label_prefix}_sheet"
    )
    df = pd.read_excel(excel_file, sheet_name=sheet, header=header_row - 1)
    return df, sheet

# --- 1. Upload Mode Selection ---
mode = st.radio(
    "Upload Mode:",
    ["Two Separate Excel Files", "Two Sheets in One Excel File"],
    horizontal=True
)

header_row = st.number_input(
    "Header Row Number (e.g., 1 if column titles are on the first row):",
    min_value=1,
    max_value=20,
    value=1
)

df_base, df_new = None, None

if mode == "Two Separate Excel Files":
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("1. Baseline Sheet")
        file_base = st.file_uploader("Upload Baseline Excel (.xlsx / .xls)", type=["xlsx", "xls"], key="base")
        df_base, _ = load_excel_sheet(file_base, "Baseline", header_row)
    with col2:
        st.subheader("2. Comparison / New Sheet")
        file_new = st.file_uploader("Upload Comparison Excel (.xlsx / .xls)", type=["xlsx", "xls"], key="new")
        df_new, _ = load_excel_sheet(file_new, "Comparison", header_row)
else:
    file_single = st.file_uploader("Upload Excel Workbook (.xlsx / .xls)", type=["xlsx", "xls"], key="single")
    if file_single is not None:
        col1, col2 = st.columns(2)
        with col1:
            st.subheader("1. Baseline Sheet")
            df_base, _ = load_excel_sheet(file_single, "Baseline", header_row)
        with col2:
            st.subheader("2. Comparison / New Sheet")
            df_new, _ = load_excel_sheet(file_single, "Comparison", header_row)

# --- 2. Extract Columns D & U and Compare ---
if df_base is not None and df_new is not None:
    st.divider()

    # Validate that both sheets have at least 21 columns (up to Column U)
    if df_base.shape[1] <= COL_U_IDX or df_new.shape[1] <= COL_U_IDX:
        st.error(
            f"One of the selected sheets has fewer than 21 columns (Column U). "
            f"Baseline has {df_base.shape[1]} columns; Comparison has {df_new.shape[1]} columns."
        )
    else:
        base_d_name = str(df_base.columns[COL_D_IDX]).strip()
        base_u_name = str(df_base.columns[COL_U_IDX]).strip()
        new_d_name = str(df_new.columns[COL_D_IDX]).strip()
        new_u_name = str(df_new.columns[COL_U_IDX]).strip()

        st.info(
            f"**Mapped Columns:**  \n"
            f"- **Baseline:** Column D (`{base_d_name}`) & Column U (`{base_u_name}`)  \n"
            f"- **Comparison:** Column D (`{new_d_name}`) & Column U (`{new_u_name}`)"
        )

        # Extract only Column D and Column U by position
        b_sub = df_base.iloc[:, [COL_D_IDX, COL_U_IDX]].copy()
        n_sub = df_new.iloc[:, [COL_D_IDX, COL_U_IDX]].copy()

        b_sub.columns = ["Item_Col_D", "Baseline_Price_U"]
        n_sub.columns = ["Item_Col_D", "New_Price_U"]

        # Clean whitespace/casing on Column D for reliable matching and drop blank rows
        b_sub["Item_Col_D"] = b_sub["Item_Col_D"].astype(str).str.strip()
        n_sub["Item_Col_D"] = n_sub["Item_Col_D"].astype(str).str.strip()
        b_sub = b_sub[~b_sub["Item_Col_D"].isin(["", "nan", "None"])]
        n_sub = n_sub[~n_sub["Item_Col_D"].isin(["", "nan", "None"])]

        # Clean currency symbols (e.g., RM, $) and convert Column U to numeric
        for df_temp, col in [(b_sub, "Baseline_Price_U"), (n_sub, "New_Price_U")]:
            df_temp[col] = (
                df_temp[col]
                .astype(str)
                .str.replace(r"[^\d.-]", "", regex=True)
            )
            df_temp[col] = pd.to_numeric(df_temp[col], errors="coerce").fillna(0.0)

        # Aggregate duplicate entries in Column D (if the same item appears multiple times)
        handle_dups = st.checkbox("Sum prices if Column D has duplicate entries", value=False)
        if handle_dups:
            b_sub = b_sub.groupby("Item_Col_D", as_index=False)["Baseline_Price_U"].sum()
            n_sub = n_sub.groupby("Item_Col_D", as_index=False)["New_Price_U"].sum()

        # Merge on Column D
        merged = pd.merge(b_sub, n_sub, on="Item_Col_D", how="outer", indicator=True)

        status_map = {
            "both": "Matched",
            "left_only": "Only in Baseline",
            "right_only": "Only in Comparison"
        }
        merged["Status"] = merged["_merge"].map(status_map)
        merged.drop(columns=["_merge"], inplace=True)

        merged["Baseline_Price_U"] = merged["Baseline_Price_U"].fillna(0.0)
        merged["New_Price_U"] = merged["New_Price_U"].fillna(0.0)
        merged["Price_Diff"] = merged["New_Price_U"] - merged["Baseline_Price_U"]
        merged["Diff_%"] = merged.apply(
            lambda r: ((r["Price_Diff"] / r["Baseline_Price_U"]) * 100)
            if r["Baseline_Price_U"] != 0 else 0.0,
            axis=1
        )

        # Rename Column D back to its actual header name for clarity
        merged.rename(columns={"Item_Col_D": f"{base_d_name} (Col D)"}, inplace=True)

        # --- 3. Summary Metrics ---
        st.subheader("📊 Price Difference Summary")
        matched_df = merged[merged["Status"] == "Matched"]
        total_base = matched_df["Baseline_Price_U"].sum()
        total_new = matched_df["New_Price_U"].sum()
        net_diff = total_new - total_base

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Baseline Total (Matched)", f"RM {total_base:,.2f}")
        m2.metric("Comparison Total (Matched)", f"RM {total_new:,.2f}", delta=f"{net_diff:+,.2f}", delta_color="inverse")
        m3.metric("Price Increased", int((matched_df["Price_Diff"] > 0).sum()))
        m4.metric("Price Decreased", int((matched_df["Price_Diff"] < 0).sum()))

        # --- 4. Filter & Display ---
        filter_opt = st.radio(
            "Filter Rows:",
            ["All", "Differences Only (Price Changed)", "Price Increased", "Price Decreased", "Unmatched"],
            horizontal=True
        )

        view_df = merged.copy()
        if filter_opt == "Differences Only (Price Changed)":
            view_df = view_df[view_df["Price_Diff"] != 0]
        elif filter_opt == "Price Increased":
            view_df = view_df[view_df["Price_Diff"] > 0]
        elif filter_opt == "Price Decreased":
            view_df = view_df[view_df["Price_Diff"] < 0]
        elif filter_opt == "Unmatched":
            view_df = view_df[view_df["Status"] != "Matched"]

        def highlight_diff(val):
            if pd.isna(val) or val == 0:
                return ""
            return "background-color: #ffcccc; color: black;" if val > 0 else "background-color: #ccffcc; color: black;"

        styled_df = (
            view_df.style
            .map(highlight_diff, subset=["Price_Diff", "Diff_%"])
            .format({
                "Baseline_Price_U": "RM {:,.2f}",
                "New_Price_U": "RM {:,.2f}",
                "Price_Diff": "RM {:+,.2f}",
                "Diff_%": "{:+.2f}%"
            })
        )

        st.dataframe(styled_df, use_container_width=True, height=450)

        # --- 5. Export to Excel ---
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            merged.to_excel(writer, index=False, sheet_name="CCA_Price_Diff")

        st.download_button(
            label="📥 Download Comparison Result (.xlsx)",
            data=output.getvalue(),
            file_name="CCA_Transport_Comparison_ColD_ColU.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
