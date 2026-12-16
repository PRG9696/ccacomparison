import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="CCA Transport Price Comparison", layout="wide")

st.title("🚌 CCA Transport Price Comparison Tool")
st.markdown("Compares **Baseline Sheet (Column D & Column U)** against **Comparison Sheet (`ID` & `FARE`)**.")

# Excel column indexes (0-based) for Baseline: D = 3, U = 20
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

col_h1, col_h2 = st.columns(2)
with col_h1:
    base_header_row = st.number_input(
        "Baseline Header Row Number:",
        min_value=1,
        max_value=20,
        value=1
    )
with col_h2:
    comp_header_row = st.number_input(
        "Comparison Header Row Number:",
        min_value=1,
        max_value=20,
        value=1
    )

df_base, df_new = None, None

if mode == "Two Separate Excel Files":
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("1. Baseline Sheet (Col D & Col U)")
        file_base = st.file_uploader("Upload Baseline Excel (.xlsx / .xls)", type=["xlsx", "xls"], key="base")
        df_base, _ = load_excel_sheet(file_base, "Baseline", base_header_row)
    with col2:
        st.subheader("2. Comparison / New Sheet (ID & FARE)")
        file_new = st.file_uploader("Upload Comparison Excel (.xlsx / .xls)", type=["xlsx", "xls"], key="new")
        df_new, _ = load_excel_sheet(file_new, "Comparison", comp_header_row)
else:
    file_single = st.file_uploader("Upload Excel Workbook (.xlsx / .xls)", type=["xlsx", "xls"], key="single")
    if file_single is not None:
        col1, col2 = st.columns(2)
        with col1:
            st.subheader("1. Baseline Sheet (Col D & Col U)")
            df_base, _ = load_excel_sheet(file_single, "Baseline", base_header_row)
        with col2:
            st.subheader("2. Comparison / New Sheet (ID & FARE)")
            df_new, _ = load_excel_sheet(file_single, "Comparison", comp_header_row)

# --- 2. Extract Baseline (Col D, Col U) & Comparison (ID, FARE) ---
if df_base is not None and df_new is not None:
    st.divider()

    # Clean whitespace in Comparison column names and build case-insensitive lookup
    df_new.columns = df_new.columns.astype(str).str.strip()
    new_cols_upper = {col.upper(): col for col in df_new.columns}

    id_col = new_cols_upper.get("ID")
    fare_col = new_cols_upper.get("FARE")

    # Validate Baseline has at least 21 columns (up to Column U)
    if df_base.shape[1] <= COL_U_IDX:
        st.error(
            f"Baseline sheet has only {df_base.shape[1]} columns, so Column U (21st column) was not found. "
            f"Check your Baseline Header Row Number."
        )
    elif id_col is None or fare_col is None:
        st.error(
            f"Could not find both 'ID' and 'FARE' columns in the Comparison sheet. "
            f"Found columns: {list(df_new.columns)}. Check your Comparison Header Row Number."
        )
    else:
        base_d_name = str(df_base.columns[COL_D_IDX]).strip()
        base_u_name = str(df_base.columns[COL_U_IDX]).strip()

        st.info(
            f"**Mapped Columns:**  \n"
            f"- **Baseline:** Column D (`{base_d_name}`) & Column U (`{base_u_name}`)  \n"
            f"- **Comparison:** `{id_col}` & `{fare_col}`"
        )

        # Extract Baseline Col D & Col U by position
        b_sub = df_base.iloc[:, [COL_D_IDX, COL_U_IDX]].copy()
        b_sub.columns = ["Match_ID", "Baseline_Price"]

        # Extract Comparison ID & FARE by header name
        n_sub = df_new[[id_col, fare_col]].copy()
        n_sub.columns = ["Match_ID", "Comparison_Fare"]

        # Normalize Match_ID (strip spaces, remove trailing '.0' if Excel read numeric IDs as floats)
        for df_temp in [b_sub, n_sub]:
            df_temp["Match_ID"] = (
                df_temp["Match_ID"]
                .astype(str)
                .str.strip()
                .str.replace(r"\.0$", "", regex=True)
            )

        b_sub = b_sub[~b_sub["Match_ID"].isin(["", "nan", "None", "NaN"])]
        n_sub = n_sub[~n_sub["Match_ID"].isin(["", "nan", "None", "NaN"])]

        # Clean currency symbols (e.g., RM, $) and convert prices to numeric
        for df_temp, col in [(b_sub, "Baseline_Price"), (n_sub, "Comparison_Fare")]:
            df_temp[col] = (
                df_temp[col]
                .astype(str)
                .str.replace(r"[^\d.-]", "", regex=True)
            )
            df_temp[col] = pd.to_numeric(df_temp[col], errors="coerce").fillna(0.0)

        # Option to sum duplicate IDs if one ID has multiple trips
        handle_dups = st.checkbox("Sum prices if the same ID appears multiple times", value=False)
        if handle_dups:
            b_sub = b_sub.groupby("Match_ID", as_index=False)["Baseline_Price"].sum()
            n_sub = n_sub.groupby("Match_ID", as_index=False)["Comparison_Fare"].sum()

        # Merge Baseline (Col D) with Comparison (ID)
        merged = pd.merge(b_sub, n_sub, on="Match_ID", how="outer", indicator=True)

        status_map = {
            "both": "Matched",
            "left_only": "Only in Baseline (Col D)",
            "right_only": "Only in Comparison (ID)"
        }
        merged["Status"] = merged["_merge"].map(status_map)
        merged.drop(columns=["_merge"], inplace=True)

        merged["Baseline_Price"] = merged["Baseline_Price"].fillna(0.0)
        merged["Comparison_Fare"] = merged["Comparison_Fare"].fillna(0.0)
        merged["Price_Diff"] = merged["Comparison_Fare"] - merged["Baseline_Price"]
        merged["Diff_%"] = merged.apply(
            lambda r: ((r["Price_Diff"] / r["Baseline_Price"]) * 100)
            if r["Baseline_Price"] != 0 else 0.0,
            axis=1
        )

        merged.rename(columns={"Match_ID": f"ID / {base_d_name} (Col D)"}, inplace=True)

        # --- 3. Summary Metrics ---
        st.subheader("📊 Price Difference Summary")
        matched_df = merged[merged["Status"] == "Matched"]
        total_base = matched_df["Baseline_Price"].sum()
        total_new = matched_df["Comparison_Fare"].sum()
        net_diff = total_new - total_base

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Baseline Total (Col U)", f"RM {total_base:,.2f}")
        m2.metric("Comparison Total (FARE)", f"RM {total_new:,.2f}", delta=f"{net_diff:+,.2f}", delta_color="inverse")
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
                "Baseline_Price": "RM {:,.2f}",
                "Comparison_Fare": "RM {:,.2f}",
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
            file_name="CCA_Transport_Price_Comparison.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
