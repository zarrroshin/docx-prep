# docx-prep

Turns a messy folder of documents into a clean .docx dataset, with a report of what was kept, converted or rejected.

<!-- Add a screenshot: docs/report.png showing a few rows of the CSV report -->

## Features

- Recursively scans a folder and validates real .docx files
- Converts .doc, .odt, .rtf, .pdf, .txt, .md and .html to .docx with LibreOffice, or pandoc as an option
- Keeps document structure, tables, images and page breaks
- Writes a CSV report for every file

## Tech stack

Python 3.10+ · LibreOffice (`soffice`) · pypandoc / pandoc (optional)

## Run it

```bash
git clone https://github.com/zarrroshin/docx-prep.git
cd docx-prep
python -m venv venv && source venv/bin/activate
pip install -r requirements.txt

python prepare_docx_dataset.py ./my_docs \
  --out-valid ./valid_docx \
  --out-converted ./converted_docx \
  --report ./report.csv
```

Flags: `--keep-converted`, `--no-soffice`.

## Key decisions

- Validate before converting, so real .docx files are never rewritten.
- LibreOffice first because it keeps layout and tables best; pandoc is optional for text formats.
- Every file gets a report row, including failures, so nothing is silently dropped from the dataset.

## Tests

Tests live in `tests/`.

## Roadmap

- Parallel conversion for large folders
- Docker image with LibreOffice preinstalled
- Optional text extraction to JSONL for LLM training or RAG
