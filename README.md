# HR Resume Screening & Shortlist Exporter

A Python CLI tool built for HR teams to screen batch resume folders or `.zip` archives by **role** and **city/location**, automatically extract text and OCR from scanned/image PDFs, and export:

1. A styled **Excel screening workbook (`.xlsx`)** with:
   - **Summary & Dashboard** (KPI counts, formulas, status breakdown, and chart)
   - **All Candidates** (full extracted details, status dropdown validation, conditional formatting, freeze panes, and filters)
   - **Shortlisted & Backup** (formula-linked shortlist and backup view)
   - **Name & Mobile No.** (quick contact sheet)
2. A **Shortlisted CVs `.zip` archive** containing only the `Shortlisted` resume files.

---

## Quick Start

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

For scanned/image PDFs, make sure `pdftotext` and `pdftoppm` (Poppler) and `tesseract` are installed:
- **Ubuntu / Debian:** `sudo apt-get install -y poppler-utils tesseract-ocr`
- **macOS (Homebrew):** `brew install poppler tesseract`
- **Windows:** Install Poppler and Tesseract OCR and add both to `PATH`.

### 2. Run on a `.zip` Archive or Folder
```bash
python screen_resumes.py \
  --input "Order Booker Multan 02 Dec.zip" \
  --role "Order Booker" \
  --city "Multan" \
  --batch-date "02 Dec 2026" \
  --output-dir "./output"
```

You can also pass a directory of PDFs/DOCX/TXT/images directly:
```bash
python screen_resumes.py \
  --input "./raw_cvs_folder" \
  --role "Warehouse Supervisor" \
  --city "Karachi" \
  --min-exp 1.0
```

---

## Optional LLM-Assisted Scoring (`--use-llm`)

By default, the script runs deterministically using keyword, role, location, and experience rules so it works offline with zero API setup.

If you want LLM-assisted evaluation via an OpenAI-compatible API, pass `--use-llm` and set `OPENAI_API_KEY`:
```bash
export OPENAI_API_KEY="your-api-key"
python screen_resumes.py \
  --input "Order Booker Multan 02 Dec.zip" \
  --role "Order Booker" \
  --city "Multan" \
  --use-llm
```

---

## Repository Structure

```text
hr_cv_screening_tool/
├── README.md
├── requirements.txt
├── .gitignore
├── screen_resumes.py
├── screener/
│   ├── __init__.py
│   ├── extractor.py
│   ├── rules.py
│   └── workbook.py
└── examples/
    └── sample_criteria.json
```
