# Week 6 - Day 3 | Task 1: Metadata Extraction

Extracts text chunks from PDF, Word (`.docx`), TXT, and Markdown files. Each JSONL record includes source file, page number (when available), section heading, file modified/created date, chunk index, word count, document type, ingestion timestamp, and text.

## Setup (Windows PowerShell)

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python metadata_extraction.py
```

## Expected output

The included Markdown sample is designed to produce:

```text
Extracted 3 chunks
3 examples:
policy.md, page n/a, Leave Policy
policy.md, page n/a, Sick Leave
policy.md, page n/a, Work From Home
JSONL saved to: output\chunks.jsonl
```

Markdown/TXT documents do not have page numbers, so `page_number` is `null`. PDF extraction uses PyMuPDF `get_text("dict")` and identifies likely headings by font size. Word extraction uses paragraph heading styles.

## Citation helper

`describe_chunk(chunk)` returns a citation such as:

```text
policy.pdf, page 4, Leave Policy
```
