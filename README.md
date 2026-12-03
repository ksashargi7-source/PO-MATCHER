# PO & Tax Invoice Data Matching

Automated Excel-to-Tax-Invoice verification application powered by **Chandra 2 OCR** (`datalab-to/chandra-ocr-2`) and **`gemini-3.5-flash-lite`**.

## How It Works

1. Upload an Excel (`.xlsx`) sheet containing a **PO Number** column and **5 target parameter** columns.
2. For each row, the app looks up the matching **PO Number folder** in your Drive (Local/Mounted Drive or Google Drive API) and locates the **Tax Invoice** file inside it.
3. **Chandra 2 OCR** extracts structured text/tables from the Tax Invoice (PDF or image).
4. **`gemini-2.5-flash-lite`** compares the 5 Excel parameters against the extracted invoice text.
5. The app outputs an **annotated copy of the original Excel file**:
   - **Green**: All 5 parameters match.
   - **Red + Comment**: Only the mismatched or missing parameter box is highlighted Red with a comment explaining what is wrong.
   - **Yellow + Comment**: PO folder or Tax Invoice file is missing in Drive, with a comment explaining why.

## Setup

```bash
pip install -r requirements.txt
# For Chandra 2 OCR local Hugging Face inference:
pip install "chandra-ocr[hf]"
```

Copy `.env.example` to `.env` and set your `GEMINI_API_KEY`:

```bash
cp .env.example .env
```

## Generate Sample Data & Run

```bash
python scripts/create_sample_data.py
streamlit run app.py
```

## Run Tests

```bash
pytest -v
```
