import streamlit as st
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io


# ── Constants ──────────────────────────────────────────────────────────────────

# Columns with these sell types are skipped (sub-totals, not needed)
EXCLUDE_SELL_TYPES = {"T. TTL"}

# Branches that are high-level summary targets (not sell type breakdowns)
EXCLUDE_BRANCHES = {"Total", "C&S", "KRG"}


# ── Core Functions ─────────────────────────────────────────────────────────────

def build_branch_map(branches_row, sell_types_row):
    """
    Reads row 1 (branch names) and row 2 (sell types) from the raw file.
    Returns a dict mapping column index -> (branch name, sell type).
    Uses forward-fill to handle merged cells (which appear as blanks).
    """
    current_branch = None
    branch_map = {}

    for col_idx, val in enumerate(branches_row):
        if pd.notna(val) and val != "Models":
            current_branch = val
        if current_branch and col_idx > 1:
            sell_type = sell_types_row[col_idx]
            # HO branch has no sell type row — label it "Target"
            if pd.isna(sell_type):
                sell_type = "Target"
            branch_map[col_idx] = (current_branch, sell_type)

    return branch_map


def transform(uploaded_file):
    """
    Reads the raw target Excel file and returns a clean tabular DataFrame
    with columns: Model, Sell Branch, Sell Type, Target.
    """
    df = pd.read_excel(uploaded_file, sheet_name=0, header=None)

    branches_row   = df.iloc[1].tolist()
    sell_types_row = df.iloc[2].tolist()

    branch_map = build_branch_map(branches_row, sell_types_row)

    records = []

    # Data rows start at row index 3 (0-based)
    for _, row in df.iloc[3:].iterrows():
        model = row.iloc[1]

        # Skip empty rows, totals, and non-model rows
        if pd.isna(model) or str(model).strip() in {"TTL", "nan", "Branch TTL"}:
            continue
        try:
            float(model)  # skip rows that are numbers (e.g. Branch TTL value)
            continue
        except (ValueError, TypeError):
            pass

        for col_idx, (branch, sell_type) in branch_map.items():
            if branch in EXCLUDE_BRANCHES:
                continue
            if sell_type in EXCLUDE_SELL_TYPES:
                continue

            val    = row.iloc[col_idx]
            target = 0 if (pd.isna(val) or val == "") else int(val)

            records.append({
                "Model":       str(model).strip(),
                "Sell Branch": branch,
                "Sell Type":   sell_type,
                "Target":      target,
            })

    return pd.DataFrame(records)


def build_excel(df):
    """
    Takes the clean DataFrame and writes it to a styled Excel file.
    Returns the file as bytes for download.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Tabular Data"

    header_fill = PatternFill("solid", fgColor="1F3864")
    alt_fill    = PatternFill("solid", fgColor="EBF0FA")
    white_fill  = PatternFill("solid", fgColor="FFFFFF")
    thin        = Side(style="thin", color="D0D0D0")
    border      = Border(left=thin, right=thin, top=thin, bottom=thin)

    columns    = ["Model", "Sell Branch", "Sell Type", "Target"]
    col_widths = [22,       28,            20,           12]

    # Write header row
    for col_idx, (col_name, width) in enumerate(zip(columns, col_widths), 1):
        cell           = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=11)
        cell.fill      = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[1].height = 22

    # Write data rows
    for row_num, (_, row) in enumerate(df.iterrows(), 2):
        fill = alt_fill if row_num % 2 == 0 else white_fill
        for col_idx, col_name in enumerate(columns, 1):
            cell           = ws.cell(row=row_num, column=col_idx, value=row[col_name])
            cell.font      = Font(name="Arial", size=10)
            cell.fill      = fill
            cell.border    = border
            cell.alignment = Alignment(
                horizontal="center" if col_name == "Target" else "left"
            )

    ws.freeze_panes    = "A2"
    ws.auto_filter.ref = f"A1:D{len(df) + 1}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── Streamlit App ──────────────────────────────────────────────────────────────

st.title("SAS NV Monthly Target Data Cleaning-Analysis Ready")
st.write("Upload the raw Excel file here and you will get the cleaned version.")

uploaded = st.file_uploader("Upload the Excel Target Here", type=["xlsx"])

if uploaded:
    with st.spinner("Processing Data Now....."):
        try:
            result_df   = transform(uploaded)
            excel_bytes = build_excel(result_df)

            st.success("File processed successfully!")

            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Total Target", f"{result_df['Target'].sum():,}")
            col2.metric("Models",       result_df["Model"].nunique())
            col3.metric("Branches",     result_df["Sell Branch"].nunique())
            col4.metric("Rows",         f"{len(result_df):,}")

            st.subheader("See the output")
            st.dataframe(result_df.head(180), use_container_width=True, hide_index=True)

            output_filename = uploaded.name.replace(".xlsx", "Target.xlsx")
            st.download_button(
                label="Download the processed file as Excel",
                data=excel_bytes,
                file_name=output_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        except Exception as e:
            st.error(f"Error processing file: {e}")