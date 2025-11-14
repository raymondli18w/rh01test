import streamlit as st
import pandas as pd
import os
from io import BytesIO

# ------------------------- SETTINGS -------------------------
# Path to the filtered XLSX file (updated daily by your script)
DATA_FILE = os.path.join(os.path.dirname(__file__), "Filtered_Piece_Report.xlsx")
# -------------------------------------------------------------

st.set_page_config(page_title="Piece Report Viewer", layout="wide")
st.title("📦 Filtered Piece Report Viewer")

# Upload alternative file option
uploaded_file = st.file_uploader(
    "Or upload a different report file (XLSX)", type=["xlsx"]
)

# --- Load data ---
if uploaded_file:
    try:
        df = pd.read_excel(uploaded_file)
    except Exception as e:
        st.error(f"Failed to read uploaded file: {e}")
        st.stop()
elif os.path.exists(DATA_FILE):
    try:
        df = pd.read_excel(DATA_FILE)
    except Exception as e:
        st.error(f"Failed to read {DATA_FILE}: {e}")
        st.stop()
else:
    st.warning(
        "No report file found. Please ensure the processing script has run and the file exists."
    )
    st.stop()

# --- Rename column if exists ---
if "Header Reference" in df.columns:
    df.rename(columns={"Header Reference": "Container"}, inplace=True)

# --- Convert date columns to datetime ---
for col in df.columns:
    if "date" in col.lower():
        df[col] = pd.to_datetime(df[col], errors="coerce")

# --- Identify datetime columns ---
date_cols = [col for col in df.columns if pd.api.types.is_datetime64_any_dtype(df[col])]
if not date_cols:
    st.info("No date-type column found for filtering.")
    st.dataframe(df)
else:
    # Use the first date column for filtering
    date_col = date_cols[0]

    st.sidebar.header("Filter by Date")
    start_date = st.sidebar.date_input(
        "Start date", value=df[date_col].min().date()
    )
    end_date = st.sidebar.date_input(
        "End date", value=df[date_col].max().date()
    )

    if start_date > end_date:
        st.sidebar.error("Start date must be before end date.")
        filtered_df = df
    else:
        mask = (df[date_col] >= pd.to_datetime(start_date)) & (
            df[date_col] <= pd.to_datetime(end_date)
        )
        filtered_df = df.loc[mask]

    st.write(f"Showing {len(filtered_df)} rows where `{date_col}` is between {start_date} and {end_date}")
    st.dataframe(filtered_df, use_container_width=True)

    # --- Download filtered data ---
    output = BytesIO()
    filtered_df.to_excel(output, index=False)
    output.seek(0)

    st.download_button(
        label="📥 Download filtered data",
        data=output,
        file_name="Filtered_Piece_Report_Subset.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
