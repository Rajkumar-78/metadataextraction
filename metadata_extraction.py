import json
import re
from datetime import date, datetime, timezone
from pathlib import Path

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

try:
    from docx import Document
except ImportError:
    Document = None

SUPPORTED = {".pdf", ".docx", ".txt", ".md"}


def markdown_or_text_sections(text):
    """Return (section, text) pairs, using Markdown headings when present."""
    section = "Introduction"
    parts = []
    current = []

    def flush():
        nonlocal current
        body = "\n".join(current).strip()
        if body:
            parts.append((section, body))
        current = []

    for line in text.splitlines():
        match = re.match(r"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$", line)
        if match:
            flush()
            section = match.group(2).strip()
        else:
            current.append(line)
    flush()
    return parts or [("Introduction", text.strip())]


def read_pdf(path):
    if fitz is None:
        raise RuntimeError("Install PyMuPDF: pip install pymupdf")
    result = []
    doc = fitz.open(path)
    for page_no, page in enumerate(doc, start=1):
        data = page.get_text("dict")
        spans = []
        sizes = []
        for block in data.get("blocks", []):
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    value = span.get("text", "").strip()
                    if value:
                        spans.append((float(span.get("size", 0)), value))
                        sizes.append(float(span.get("size", 0)))
        if not spans:
            continue
        body_sizes = sorted(sizes)
        median_size = body_sizes[len(body_sizes) // 2]
        section = "Introduction"
        body = []
        for size, value in spans:
            if size >= median_size + 1.5 and len(value) < 100:
                if body:
                    result.append((page_no, section, "\n".join(body).strip()))
                    body = []
                section = value
            else:
                body.append(value)
        if body:
            result.append((page_no, section, "\n".join(body).strip()))
    doc.close()
    return result


def read_docx(path):
    if Document is None:
        raise RuntimeError("Install python-docx: pip install python-docx")
    doc = Document(path)
    result, section, body = [], "Introduction", []
    for para in doc.paragraphs:
        value = para.text.strip()
        if not value:
            continue
        if para.style and para.style.name.lower().startswith("heading"):
            if body:
                result.append((None, section, "\n".join(body).strip()))
                body = []
            section = value
        else:
            body.append(value)
    if body:
        result.append((None, section, "\n".join(body).strip()))
    return result or [(None, "Introduction", "")]


def split_into_chunks(text, max_words=80):
    words = text.split()
    return [" ".join(words[i:i + max_words]) for i in range(0, len(words), max_words)]


def extract_chunks(file_path, max_words=80):
    path = Path(file_path)
    if path.suffix.lower() not in SUPPORTED:
        raise ValueError(f"Unsupported file type: {path.suffix}")

    created_date = date.fromtimestamp(path.stat().st_mtime).isoformat()
    ingested_at = datetime.now(timezone.utc).isoformat()
    doc_type = "Word" if path.suffix.lower() == ".docx" else (
        "PDF" if path.suffix.lower() == ".pdf" else "TXT"
    )

    if path.suffix.lower() == ".pdf":
        sections = read_pdf(path)
    elif path.suffix.lower() == ".docx":
        sections = read_docx(path)
    else:
        raw = path.read_text(encoding="utf-8")
        sections = [(None, heading, content) for heading, content in markdown_or_text_sections(raw)]

    chunks = []
    chunk_index = 0
    for page, heading, content in sections:
        for chunk_text in split_into_chunks(content, max_words):
            chunks.append({
                "source_file": path.name,
                "page_number": page,
                "section_heading": heading,
                "created_date": created_date,
                "chunk_index": chunk_index,
                "word_count": len(chunk_text.split()),
                "doc_type": doc_type,
                "ingested_at": ingested_at,
                "text": chunk_text,
            })
            chunk_index += 1
    return chunks


def describe_chunk(chunk):
    page = f"page {chunk['page_number']}" if chunk.get("page_number") else "page n/a"
    section = chunk.get("section_heading") or "Untitled section"
    return f"{chunk['source_file']}, {page}, {section}"


def main():
    source = Path("sample_docs/policy.md")
    chunks = extract_chunks(source)
    output = Path("output/chunks.jsonl")
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8") as file:
        for chunk in chunks:
            file.write(json.dumps(chunk, ensure_ascii=False) + "\n")

    print(f"Extracted {len(chunks)} chunks")
    print("3 examples:")
    for chunk in chunks[:3]:
        print(describe_chunk(chunk))
    print(f"JSONL saved to: {output}")


if __name__ == "__main__":
    main()
