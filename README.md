# DOCX Converter & Validator

This Python script recursively scans a folder for Word documents and other supported formats, validates `.docx` files, converts other formats to `.docx` (using LibreOffice or pypandoc), and generates a CSV report.

## Features

- Validate real `.docx` files
- Convert `.doc`, `.DOC`, `.odt`, `.rtf`, `.pdf`, `.txt`, `.md`, `.html` to `.docx`
- Preserve document structure and tables
- Extract images and page breaks
- Generate a detailed CSV report

## Requirements

- Python 3.10+
- LibreOffice installed and available in PATH (`soffice`)
- Optional: `pypandoc` and `pandoc` for additional format support

## Installation

```bash
git clone https://github.com/yourusername/docx-converter.git
cd docx-converter
python -m venv venv
source venv/bin/activate      # Linux/macOS
venv\Scripts\activate         # Windows
pip install -r requirements.txt



python prepare_docx_dataset.py /path/to/input_folder \
    --out-valid /path/to/valid_docx \
    --out-converted /path/to/converted_docx \
    --report /path/to/conversion_report.csv \
    [--keep-converted] [--no-soffice]



python prepare_docx_dataset.py ./my_docs \
    --out-valid ./valid_docx \
    --out-converted ./converted_docx \
    --report ./report.csv
