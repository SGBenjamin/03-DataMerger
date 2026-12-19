import io
import zipfile
from decimal import Decimal, InvalidOperation

import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

# This setting gives the app a wide page layout.
st.set_page_config(page_title="Spreadsheet Merger & Joiner", layout="wide")

# This style gives the app a gentle blue background and readable text.
st.markdown(
    """
    <style>
    .stApp {
        background-color: #eef6ff;
        color: #17324d;
    }
    [data-testid="stHeader"] {
        background-color: #eef6ff;
    }
    [data-testid="stMetric"] {
        background-color: #dceeff;
        border: 1px solid #bfdcf5;
        border-radius: 12px;
        padding: 14px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# This function reads an uploaded CSV or Excel file and shows a clear error if it cannot be read.
def read_uploaded_file(uploaded_file, file_label):
    if uploaded_file is None:
        return None

    uploaded_file.seek(0)
    file_name = uploaded_file.name.lower()

    if file_name.endswith(".csv"):
        try:
            return pd.read_csv(uploaded_file)
        except (pd.errors.EmptyDataError, pd.errors.ParserError, UnicodeDecodeError, OSError, ValueError) as error:
            st.error(f"{file_label} could not be read as a CSV file: {error}")
            return None

    if file_name.endswith(".xlsx"):
        try:
            return pd.read_excel(uploaded_file, engine="openpyxl")
        except (InvalidFileException, zipfile.BadZipFile, ImportError, OSError, ValueError) as error:
            st.error(f"{file_label} could not be read as an Excel file: {error}")
            return None

    st.error(f"{file_label} must be an Excel (.xlsx) or CSV file.")
    return None


# This function shows a file's row count, column count, and first five rows.
def show_file_details(file_label, file_data):
    st.subheader(file_label)

    if file_data is None:
        st.info(f"Upload {file_label} to see its details.")
        return

    st.caption(f"{len(file_data)} rows and {len(file_data.columns)} columns")

    if len(file_data.columns) == 0:
        st.warning(f"{file_label} has no column headings.")
        return

    st.dataframe(file_data.head(5), width="stretch", hide_index=True)


# This function turns matching values into consistent keys for comparison.
def normalize_match_value(value):
    if pd.isna(value):
        return ""

    cleaned_value = str(value).strip()

    if cleaned_value == "":
        return ""

    numeric_text = cleaned_value.replace(",", "")

    try:
        numeric_value = Decimal(numeric_text)
        if numeric_value.is_finite():
            return ("number", numeric_value)
    except InvalidOperation:
        pass

    return ("text", cleaned_value.casefold())


# This function joins the two tables using normalized values and counts matching File 1 rows.
def match_side_by_side(file_one_data, file_two_data, file_one_column, file_two_column, keep_matching_rows):
    normalized_keys_file_one = file_one_data[file_one_column].map(normalize_match_value)
    normalized_keys_file_two = file_two_data[file_two_column].map(normalize_match_value)

    matching_keys_file_two = set()
    valid_file_two_row_indexes = []

    for row_index in range(len(normalized_keys_file_two)):
        normalized_key = normalized_keys_file_two.iloc[row_index]
        if normalized_key != "":
            matching_keys_file_two.add(normalized_key)
            valid_file_two_row_indexes.append(row_index)

    matched_file_one_rows = 0

    for normalized_key in normalized_keys_file_one:
        if normalized_key != "" and normalized_key in matching_keys_file_two:
            matched_file_one_rows = matched_file_one_rows + 1

    file_one_with_keys = file_one_data.copy()
    file_two_with_keys = file_two_data.iloc[valid_file_two_row_indexes].copy()

    normalized_column_name = "__normalized_match_key__"

    while normalized_column_name in file_one_with_keys.columns or normalized_column_name in file_two_with_keys.columns:
        normalized_column_name = normalized_column_name + "_"

    file_one_with_keys[normalized_column_name] = normalized_keys_file_one
    file_two_with_keys[normalized_column_name] = normalized_keys_file_two.iloc[valid_file_two_row_indexes]

    if keep_matching_rows:
        merge_type = "inner"
    else:
        merge_type = "left"

    merged_data = pd.merge(
        file_one_with_keys,
        file_two_with_keys,
        on=normalized_column_name,
        how=merge_type,
        suffixes=("_file1", "_file2"),
    )
    merged_data = merged_data.drop(columns=[normalized_column_name])

    return merged_data, matched_file_one_rows


# This heading introduces the app and its two file upload areas.
st.title("Spreadsheet Merger & Joiner")
st.write("Upload two spreadsheets to match them side by side or stack their rows.")

# These two columns keep the upload controls and file previews beside each other.
file_one_column_area, file_two_column_area = st.columns(2)

with file_one_column_area:
    uploaded_file_one = st.file_uploader(
        "Choose File 1",
        type=["xlsx", "csv"],
        key="uploaded_file_one",
    )

with file_two_column_area:
    uploaded_file_two = st.file_uploader(
        "Choose File 2",
        type=["xlsx", "csv"],
        key="uploaded_file_two",
    )

# These lines read both uploads and show their sizes and previews.
file_one_data = read_uploaded_file(uploaded_file_one, "File 1")
file_two_data = read_uploaded_file(uploaded_file_two, "File 2")

file_one_preview_area, file_two_preview_area = st.columns(2)

with file_one_preview_area:
    show_file_details("File 1", file_one_data)

with file_two_preview_area:
    show_file_details("File 2", file_two_data)

# This choice selects matching spreadsheets or stacking spreadsheet rows.
merge_mode = st.radio(
    "How would you like to combine the files?",
    ["Match side-by-side", "Stack rows (Append)"],
    horizontal=True,
)

selected_file_one_column = None
selected_file_two_column = None
keep_matching_rows = False

# These controls let the user choose matching columns and which File 1 rows to keep.
if merge_mode == "Match side-by-side":
    if file_one_data is not None and file_two_data is not None:
        if len(file_one_data.columns) > 0 and len(file_two_data.columns) > 0:
            match_column_area_one, match_column_area_two = st.columns(2)

            with match_column_area_one:
                selected_file_one_column = st.selectbox(
                    "Matching column from File 1",
                    file_one_data.columns,
                )

            with match_column_area_two:
                selected_file_two_column = st.selectbox(
                    "Matching column from File 2",
                    file_two_data.columns,
                )

            row_choice = st.radio(
                "Which File 1 rows should be kept?",
                ["Keep all rows from File 1", "Keep only matching rows"],
                horizontal=True,
            )

            if row_choice == "Keep only matching rows":
                keep_matching_rows = True
        else:
            st.warning("Both files need at least one column before they can be matched.")
    else:
        st.info("Upload both files to choose matching columns.")

# This signature identifies the current files and options so old results are not shown for new choices.
current_merge_signature = None

if file_one_data is not None and file_two_data is not None:
    current_merge_signature = (
        uploaded_file_one.name,
        uploaded_file_one.size,
        uploaded_file_two.name,
        uploaded_file_two.size,
        merge_mode,
        selected_file_one_column,
        selected_file_two_column,
        keep_matching_rows,
    )

# This button starts the selected merge after checking that both files are ready.
if st.button("Merge Files", type="primary"):
    if file_one_data is None or file_two_data is None:
        st.warning("Please upload both files before merging.")
    elif len(file_one_data.columns) == 0 or len(file_two_data.columns) == 0:
        st.warning("Both files need at least one column before they can be merged.")
    elif merge_mode == "Match side-by-side" and (
        selected_file_one_column is None or selected_file_two_column is None
    ):
        st.warning("Choose a matching column from each file before merging.")
    else:
        if merge_mode == "Match side-by-side":
            merged_data, matched_file_one_rows = match_side_by_side(
                file_one_data,
                file_two_data,
                selected_file_one_column,
                selected_file_two_column,
                keep_matching_rows,
            )
            st.session_state["file_one_rows"] = len(file_one_data)
            st.session_state["matched_file_one_rows"] = matched_file_one_rows
            st.session_state["unmatched_file_one_rows"] = len(file_one_data) - matched_file_one_rows
        else:
            merged_data = pd.concat([file_one_data, file_two_data], ignore_index=True, sort=False)
            st.session_state["combined_rows"] = len(merged_data)

        excel_file = io.BytesIO()

        with pd.ExcelWriter(excel_file, engine="openpyxl") as excel_writer:
            merged_data.to_excel(excel_writer, index=False)

        st.session_state["merged_data"] = merged_data
        st.session_state["merged_excel_file"] = excel_file.getvalue()
        st.session_state["merged_mode"] = merge_mode
        st.session_state["merged_signature"] = current_merge_signature

# This section shows saved results only while the current files and choices still match the merge.
if (
    "merged_data" in st.session_state
    and st.session_state.get("merged_signature") == current_merge_signature
):
    st.divider()
    st.subheader("Merged result")

    if st.session_state["merged_mode"] == "Match side-by-side":
        summary_card_one, summary_card_two, summary_card_three = st.columns(3)

        with summary_card_one:
            st.metric("File 1 Rows", st.session_state["file_one_rows"])

        with summary_card_two:
            st.metric("Matched Rows", st.session_state["matched_file_one_rows"])

        with summary_card_three:
            st.metric("Unmatched Rows from File 1", st.session_state["unmatched_file_one_rows"])
    else:
        st.metric("Total Combined Rows", st.session_state["combined_rows"])

    st.caption("Previewing up to the first 100 rows; the download contains the complete result.")
    st.dataframe(st.session_state["merged_data"].head(100), width="stretch", hide_index=True)

    st.download_button(
        "Download Merged Excel",
        data=st.session_state["merged_excel_file"],
        file_name="merged_output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )
