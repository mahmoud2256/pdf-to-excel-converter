# PDF to Excel Converter

A simple Streamlit application that extracts tables from text-based PDF files and exports them to an Excel workbook.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository and upload `app.py`, `requirements.txt`, and `README.md`.
2. Sign in to https://share.streamlit.io/ using your GitHub account.
3. Select **Create app**, choose the repository and branch, and set the main file path to `app.py`.
4. Deploy. Streamlit will provide a public app URL.

## Notes

- Supports text-based PDFs with selectable text and tables.
- If no tables are detected, readable page text is exported to Excel.
- Scanned/image-only PDFs need OCR; OCR is not included in this starter version.
- Review the Excel output before using it for accounting or financial reporting.
