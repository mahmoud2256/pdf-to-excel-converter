from pathlib import Path
import io
import re
import pdfplumber
import pandas as pd
import streamlit as st

st.set_page_config(page_title="PDF to Excel Converter", page_icon="📄", layout="centered")

st.title("📄 PDF to Excel Converter")
st.write("Upload a PDF file and convert its tables into an Excel workbook.")

uploaded_file = st.file_uploader("Choose a PDF file", type=["pdf"])

st.info(
    "Best results are expected with text-based PDFs containing selectable tables. "
    "Scanned/image-only PDFs require OCR and may not produce accurate results."
)

def clean_cell(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()

def unique_sheet_name(name, used):
    name = re.sub(r'[\[\]:*?/\\]', '_', name or "Table")
    name = name[:31] or "Table"
    base, candidate, i = name, name, 1
    while candidate in used:
        suffix = f"_{i}"
        candidate = base[:31-len(suffix)] + suffix
        i += 1
    used.add(candidate)
    return candidate

if uploaded_file:
    st.success(f"Selected: {uploaded_file.name}")
    if st.button("Convert to Excel", type="primary", use_container_width=True):
        try:
            output = io.BytesIO()
            tables_found = 0
            used_names = set()
            preview_frames = []

            with pdfplumber.open(uploaded_file) as pdf:
                if not pdf.pages:
                    st.error("This PDF does not contain any pages.")
                    st.stop()

                with pd.ExcelWriter(output, engine="openpyxl") as writer:
                    for page_number, page in enumerate(pdf.pages, start=1):
                        tables = page.extract_tables()
                        for table_number, table in enumerate(tables, start=1):
                            rows = [[clean_cell(cell) for cell in row] for row in table]
                            rows = [row for row in rows if any(cell for cell in row)]
                            if not rows:
                                continue

                            max_cols = max(len(row) for row in rows)
                            rows = [row + [""] * (max_cols - len(row)) for row in rows]

                            # Treat the first row as column headers when possible.
                            headers = rows[0]
                            if not any(headers):
                                headers = [f"Column {i+1}" for i in range(max_cols)]
                                data = rows
                            else:
                                headers = [
                                    value if value else f"Column {i+1}"
                                    for i, value in enumerate(headers)
                                ]
                                data = rows[1:] if len(rows) > 1 else []

                            # Make duplicate column names unique.
                            seen = {}
                            clean_headers = []
                            for header in headers:
                                key = str(header)
                                seen[key] = seen.get(key, 0) + 1
                                clean_headers.append(key if seen[key] == 1 else f"{key}_{seen[key]}")

                            df = pd.DataFrame(data, columns=clean_headers)
                            sheet = unique_sheet_name(f"Page{page_number}_Table{table_number}", used_names)
                            df.to_excel(writer, sheet_name=sheet, index=False)
                            tables_found += 1
                            preview_frames.append((sheet, df.head(10)))

                    if tables_found == 0:
                        # Fallback: export extracted page text into one worksheet.
                        text_rows = []
                        for page_number, page in enumerate(pdf.pages, start=1):
                            page_text = page.extract_text() or ""
                            if page_text.strip():
                                for line in page_text.splitlines():
                                    text_rows.append({"Page": page_number, "Text": line.strip()})
                        if text_rows:
                            pd.DataFrame(text_rows).to_excel(
                                writer, sheet_name="Extracted_Text", index=False
                            )
                        else:
                            st.error(
                                "No readable tables or text were found. "
                                "This may be a scanned PDF; OCR support is not enabled in this version."
                            )
                            st.stop()

            output.seek(0)
            st.success(
                f"Conversion complete. Found {tables_found} table(s)."
                if tables_found else
                "No tables were detected, so readable page text was exported instead."
            )

            for sheet, frame in preview_frames[:3]:
                with st.expander(f"Preview: {sheet}"):
                    st.dataframe(frame, use_container_width=True)

            output_name = Path(uploaded_file.name).stem + ".xlsx"
            st.download_button(
                "⬇️ Download Excel file",
                data=output.getvalue(),
                file_name=output_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )
        except Exception as exc:
            st.error(f"Could not convert this PDF: {exc}")
            st.caption("Try another PDF or check whether the file is password-protected.")
