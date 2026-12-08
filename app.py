
import io
import re
from pathlib import Path
from collections import defaultdict

import pdfplumber
import pandas as pd
import streamlit as st


# ==========================================
# PAGE SETTINGS
# ==========================================

st.set_page_config(
    page_title="PDF to Excel Converter",
    page_icon="📄",
    layout="wide"
)

st.title("📄 PDF to Excel Converter")
st.caption("Convert PDF tables into organized Excel worksheets.")

st.markdown("""
Upload your PDF file and extract its tables into Excel.
The application supports multi-page PDF reports.
""")

uploaded_file = st.file_uploader(
    "Upload PDF File",
    type=["pdf"]
)


# ==========================================
# GENERAL FUNCTIONS
# ==========================================

def clean_text(value):
    if value is None:
        return ""

    return re.sub(r"\s+", " ", str(value)).strip()


def unique_sheet_name(name, used_names):

    name = re.sub(r'[\[\]:*?/\\]', '_', name)

    name = name[:31] or "Sheet"

    base = name
    counter = 1

    while name in used_names:
        suffix = f"_{counter}"
        name = base[:31 - len(suffix)] + suffix
        counter += 1

    used_names.add(name)

    return name


# ==========================================
# HEADER DETECTION
# ==========================================

def detect_columns(page):

    words = page.extract_words(
        x_tolerance=2,
        y_tolerance=3,
        keep_blank_chars=False
    )

    headers = [
        "Journal number",
        "Voucher",
        "Date",
        "Year closed",
        "Description",
        "Currency",
        "Posting layer"
    ]

    header_positions = {}

    for word in words:

        text = clean_text(word["text"]).lower()

        for header in headers:

            header_lower = header.lower()

            if text == header_lower:
                header_positions[header] = word["x0"]

    # Some PDF extractors split multi-word headers.
    # Use the first word as an alternative.

    alternatives = {
        "Journal number": ["journal"],
        "Year closed": ["year"],
        "Posting layer": ["posting"]
    }

    for header, alternatives_list in alternatives.items():

        if header not in header_positions:

            for word in words:

                if word["text"].lower() in alternatives_list:

                    header_positions[header] = word["x0"]
                    break

    if len(header_positions) < 5:
        return None

    ordered_headers = [
        header for header in headers
        if header in header_positions
    ]

    positions = [
        header_positions[header]
        for header in ordered_headers
    ]

    return ordered_headers, positions


# ==========================================
# COORDINATE-BASED EXTRACTION
# ==========================================

def extract_rows_by_coordinates(page, column_info):

    headers, positions = column_info

    words = page.extract_words(
        x_tolerance=2,
        y_tolerance=3,
        keep_blank_chars=False
    )

    # Remove header words if present on this page.

    header_y = None

    for word in words:

        if word["text"].lower() in ["journal", "voucher"]:

            if header_y is None:
                header_y = word["top"]
                break

    if header_y is not None:

        words = [
            word for word in words
            if abs(word["top"] - header_y) > 5
        ]

    # Calculate column boundaries from header positions.

    boundaries = []

    for i in range(len(positions) - 1):

        boundaries.append(
            (positions[i] + positions[i + 1]) / 2
        )

    # Group words by their vertical position.

    lines = defaultdict(list)

    for word in words:

        y = round(word["top"] / 3) * 3

        lines[y].append(word)

    extracted_rows = []

    for y in sorted(lines.keys()):

        line_words = sorted(
            lines[y],
            key=lambda item: item["x0"]
        )

        row = [""] * len(headers)

        for word in line_words:

            x = word["x0"]

            column_index = 0

            for boundary in boundaries:

                if x >= boundary:
                    column_index += 1
                else:
                    break

            if column_index < len(row):

                if row[column_index]:
                    row[column_index] += " "

                row[column_index] += word["text"]

        row = [clean_text(cell) for cell in row]

        if any(row):

            extracted_rows.append(row)

    return extracted_rows


# ==========================================
# TABLE EXTRACTION FALLBACK
# ==========================================

def extract_tables_fallback(page):

    tables = page.extract_tables()

    results = []

    for table in tables:

        for row in table:

            cleaned = [
                clean_text(cell)
                for cell in row
            ]

            if any(cleaned):
                results.append(cleaned)

    return results


# ==========================================
# EXCEL CREATION
# ==========================================

def create_excel(pdf_file, extraction_mode):

    output = io.BytesIO()

    all_rows = []

    default_headers = [
        "Journal number",
        "Voucher",
        "Date",
        "Year closed",
        "Description",
        "Currency",
        "Posting layer"
    ]

    column_info = None

    pages_processed = 0

    with pdfplumber.open(pdf_file) as pdf:

        with pd.ExcelWriter(
            output,
            engine="openpyxl"
        ) as writer:

            for page_number, page in enumerate(
                pdf.pages,
                start=1
            ):

                pages_processed += 1

                if column_info is None:

                    column_info = detect_columns(page)

                page_rows = []

                if extraction_mode == "Coordinate Based":

                    if column_info:

                        page_rows = extract_rows_by_coordinates(
                            page,
                            column_info
                        )

                else:

                    page_rows = extract_tables_fallback(page)

                # Fallback to table extraction if coordinate
                # extraction does not return useful rows.

                if not page_rows:

                    page_rows = extract_tables_fallback(page)

                if not page_rows:

                    continue

                # Use the detected report headers.

                headers = (
                    column_info[0]
                    if column_info and extraction_mode == "Coordinate Based"
                    else default_headers
                )

                normalized_rows = []

                for row in page_rows:

                    row = list(row)

                    if len(row) < len(headers):
                        row += [""] * (len(headers) - len(row))

                    if len(row) > len(headers):
                        row = row[:len(headers)]

                    normalized_rows.append(row)

                df = pd.DataFrame(
                    normalized_rows,
                    columns=headers
                )

                # Remove completely empty rows.

                df = df.dropna(how="all")

                df = df[
                    df.astype(str).apply(
                        lambda row: any(
                            value.strip() for value in row
                        ),
                        axis=1
                    )
                ]

                if not df.empty:

                    sheet_name = f"Page_{page_number}"

                    df.to_excel(
                        writer,
                        sheet_name=sheet_name,
                        index=False
                    )

                    # Format worksheet.

                    worksheet = writer.sheets[sheet_name]

                    worksheet.freeze_panes = "A2"
                    worksheet.auto_filter.ref = worksheet.dimensions

                    for column_cells in worksheet.columns:

                        max_length = 0

                        column_letter = column_cells[0].column_letter

                        for cell in column_cells:

                            if cell.value is not None:

                                max_length = max(
                                    max_length,
                                    len(str(cell.value))
                                )

                        worksheet.column_dimensions[
                            column_letter
                        ].width = min(max_length + 3, 45)

                    all_rows.append(df)

            if not all_rows:

                raise ValueError(
                    "No readable tables were found in this PDF."
                )

            # Create a combined worksheet.

            combined_df = pd.concat(
                all_rows,
                ignore_index=True
            )

            combined_df.to_excel(
                writer,
                sheet_name="All_Data",
                index=False
            )

            worksheet = writer.sheets["All_Data"]

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:

                max_length = max(
                    [
                        len(str(cell.value))
                        for cell in column_cells
                        if cell.value is not None
                    ] or [10]
                )

                worksheet.column_dimensions[
                    column_cells[0].column_letter
                ].width = min(max_length + 3, 45)

    output.seek(0)

    return output, pages_processed, len(combined_df)


# ==========================================
# STREAMLIT INTERFACE
# ==========================================

if uploaded_file:

    st.success(
        f"Selected File: {uploaded_file.name}"
    )

    extraction_mode = st.selectbox(
        "Extraction Method",
        [
            "Coordinate Based",
            "Table Extraction"
        ],
        index=0
    )

    if st.button(
        "Convert to Excel",
        type="primary",
        use_container_width=True
    ):

        with st.spinner("Processing PDF file..."):

            try:

                result, pages, rows_count = create_excel(
                    uploaded_file,
                    extraction_mode
                )

                st.success(
                    "PDF converted successfully!"
                )

                col1, col2 = st.columns(2)

                with col1:

                    st.metric(
                        "Pages Processed",
                        pages
                    )

                with col2:

                    st.metric(
                        "Extracted Rows",
                        rows_count
                    )

                output_filename = (
                    Path(uploaded_file.name).stem
                    + ".xlsx"
                )

                st.download_button(
                    label="⬇️ Download Excel File",
                    data=result.getvalue(),
                    file_name=output_filename,
                    mime=(
                        "application/vnd.openxmlformats-officedocument"
                        ".spreadsheetml.sheet"
                    ),
                    type="primary",
                    use_container_width=True
                )

            except Exception as error:

                st.error(
                    f"Conversion Error: {error}"
                )

                st.info(
                    "Please check the PDF file and try another extraction method."
                )

else:

    st.info(
        "Please upload a PDF file to start."
    )


# ==========================================
# FOOTER
# ==========================================

st.divider()

st.caption(
    "PDF to Excel Converter | Powered by Python & Streamlit"
)
