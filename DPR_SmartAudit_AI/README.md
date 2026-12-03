# DPR SmartAudit AI

A Streamlit prototype for AI-assisted Detailed Project Report (DPR) review.

## Run locally (Windows / VS Code)

1. Install Python 3.10 or newer.
2. Open this folder in VS Code.
3. Open Terminal -> New Terminal.
4. Create and activate a virtual environment:

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\activate
   ```

5. Install dependencies:

   ```powershell
   pip install -r requirements.txt
   ```

6. Start the app:

   ```powershell
   streamlit run app.py
   ```

## Current prototype capabilities

- Upload PDF, DOCX, XLSX and TXT files.
- Extract selectable PDF text, Word paragraphs/tables and spreadsheet rows.
- Detect recognizable occurrences of road length, project cost, start date and completion date.
- Flag different literal values for the same field across documents.
- Show source document and page/paragraph/sheet location.
- Download a draft PDF report.

## Important limitations

- This starter version does not yet perform OCR on scanned PDFs.
- Extraction uses transparent label/value patterns; alternative wording and complex tables may be missed.
- It does not validate engineering design calculations or official NHAI requirements.
- A mismatch is only a potential issue. Human review is required.
- Use non-confidential sample files unless the hosting and data-handling arrangements have been approved for sensitive DPR documents.

## Deploy to Streamlit Community Cloud

1. Create a GitHub repository and upload `app.py` and `requirements.txt`.
2. In Streamlit Community Cloud, create an app from that repository.
3. Set the main file path to `app.py`.
4. Deploy and test the public URL with sample documents.
