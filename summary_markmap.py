"""
summary_markmap.py — Generate a Markmap-compatible markdown mind map from a document.

Usage:
    python summary_markmap.py report.pdf
    python summary_markmap.py data.xlsx --model llama3.1:8b
    python summary_markmap.py document.docx --output custom_name.md --model mistral

Supported formats: .pdf, .xlsx, .xls, .docx
Output: a .md file that can be opened in the VS Code Markmap extension or markmap.js
"""

import argparse
import os
import re
import sys

from langchain_ollama import ChatOllama
from langchain_core.messages import HumanMessage

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

CHUNK_SIZE = 12_000          # characters (~3k tokens); leaves room for prompt+output
MODEL_DEFAULT = "llama3.1:8b"

CHUNK_SUMMARY_PROMPT = """\
Extract the key information from this document section as structured bullet points.
Cover main topics, important facts, numbers, and conclusions. Be concise.

Content:
{chunk}"""

MINDMAP_PROMPT = """\
Create a hierarchical markdown mind map from the document content below.
This will be rendered by Markmap, so follow these rules strictly:
- First line must be: # <Document Title>
- Use ## for main topics (aim for 4-8 branches)
- Use ### for subtopics
- Use - for specific details, facts, or data points
- Output ONLY the markdown. No explanations, no code fences.

{content}"""


# ---------------------------------------------------------------------------
# Argument parsing
# ---------------------------------------------------------------------------

def parse_args():
    parser = argparse.ArgumentParser(
        description="Generate a Markmap mind map from a document using a local Ollama LLM."
    )
    parser.add_argument("file", help="Path to the input document (.pdf, .xlsx, .xls, .docx)")
    parser.add_argument(
        "--model",
        default=MODEL_DEFAULT,
        help=f"Ollama model to use (default: {MODEL_DEFAULT})",
    )
    parser.add_argument(
        "--output",
        default=None,
        help="Output .md file path (default: <input_stem>_mindmap.md in the same directory)",
    )
    return parser.parse_args()


# ---------------------------------------------------------------------------
# Text extraction
# ---------------------------------------------------------------------------

def extract_pdf(file_path: str) -> list[str]:
    """Return a list of text chunks, one per page (text + tables combined)."""
    import pdfplumber

    chunks = []
    with pdfplumber.open(file_path) as pdf:
        for page_num, page in enumerate(pdf.pages, 1):
            parts = []

            text = page.extract_text() or ""
            if text.strip():
                parts.append(text)

            for table in page.extract_tables():
                if not table:
                    continue
                rows_text = [
                    " | ".join(str(cell) if cell else "" for cell in row)
                    for row in table
                ]
                parts.append("\n".join(rows_text))

            if parts:
                chunks.append(f"[Page {page_num}]\n" + "\n\n".join(parts))

    return chunks


def extract_excel(file_path: str) -> list[str]:
    """Return a list of text chunks, one per sheet."""
    import pandas as pd

    xl = pd.ExcelFile(file_path)
    chunks = []
    for sheet_name in xl.sheet_names:
        df = xl.parse(sheet_name)
        if df.empty:
            continue
        lines = [f"[Sheet: {sheet_name}]"]
        lines.append(df.to_string(index=False))
        chunks.append("\n".join(lines))
    return chunks


def extract_docx(file_path: str) -> list[str]:
    """Return a list of text chunks from paragraphs and tables."""
    from docx import Document as DocxDocument

    doc = DocxDocument(file_path)
    parts = []

    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            parts.append(text)

    for table in doc.tables:
        rows_text = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            rows_text.append(" | ".join(cells))
        if rows_text:
            parts.append("\n".join(rows_text))

    # Return as a single chunk list; the caller will split if needed
    return ["\n\n".join(parts)] if parts else []


def extract_text(file_path: str) -> list[str]:
    """Dispatch to the correct extractor based on file extension."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        return extract_pdf(file_path)
    elif ext in (".xlsx", ".xls"):
        return extract_excel(file_path)
    elif ext == ".docx":
        return extract_docx(file_path)
    else:
        print(f"Error: unsupported file type '{ext}'. Supported: .pdf, .xlsx, .xls, .docx")
        sys.exit(1)


# ---------------------------------------------------------------------------
# Chunking
# ---------------------------------------------------------------------------

def merge_into_chunks(raw_chunks: list[str], max_size: int = CHUNK_SIZE) -> list[str]:
    """
    Merge the raw per-page/per-sheet chunks into chunks of at most max_size chars.
    Respects natural boundaries: a raw chunk that fits is kept whole; one that
    exceeds the limit is split on newlines.
    """
    output_chunks = []
    current = ""

    for raw in raw_chunks:
        if len(raw) > max_size:
            # Flush current buffer first
            if current.strip():
                output_chunks.append(current.strip())
                current = ""
            # Split oversized raw chunk on newlines
            lines = raw.split("\n")
            bucket = ""
            for line in lines:
                if len(bucket) + len(line) + 1 > max_size:
                    if bucket.strip():
                        output_chunks.append(bucket.strip())
                    bucket = line
                else:
                    bucket = (bucket + "\n" + line) if bucket else line
            if bucket.strip():
                output_chunks.append(bucket.strip())
        else:
            if len(current) + len(raw) + 2 > max_size:
                if current.strip():
                    output_chunks.append(current.strip())
                current = raw
            else:
                current = (current + "\n\n" + raw) if current else raw

    if current.strip():
        output_chunks.append(current.strip())

    return output_chunks


# ---------------------------------------------------------------------------
# LLM calls
# ---------------------------------------------------------------------------

def call_llm(model: ChatOllama, prompt: str) -> str:
    response = model.invoke([HumanMessage(content=prompt)])
    return response.content


def summarize_chunk(model: ChatOllama, chunk: str) -> str:
    prompt = CHUNK_SUMMARY_PROMPT.format(chunk=chunk)
    return call_llm(model, prompt)


def build_mindmap(model: ChatOllama, content: str) -> str:
    prompt = MINDMAP_PROMPT.format(content=content)
    return call_llm(model, prompt)


# ---------------------------------------------------------------------------
# Post-processing
# ---------------------------------------------------------------------------

def postprocess(raw: str, filename: str) -> str:
    """Strip code fences and ensure the output starts with '# '."""
    # Remove markdown code fences (```markdown ... ``` or ``` ... ```)
    cleaned = re.sub(r"^```[a-zA-Z]*\n?", "", raw.strip(), flags=re.MULTILINE)
    cleaned = re.sub(r"\n?```$", "", cleaned.strip(), flags=re.MULTILINE)
    cleaned = cleaned.strip()

    # Ensure it starts with a heading
    if not cleaned.startswith("# "):
        stem = os.path.splitext(os.path.basename(filename))[0].replace("_", " ").title()
        cleaned = f"# {stem}\n\n" + cleaned

    return cleaned


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    args = parse_args()

    file_path = args.file
    if not os.path.isfile(file_path):
        print(f"Error: file not found: {file_path}")
        sys.exit(1)

    # Determine output path
    if args.output:
        output_path = args.output
    else:
        stem = os.path.splitext(file_path)[0]
        output_path = stem + "_mindmap.md"

    print(f"Input:  {file_path}")
    print(f"Model:  {args.model}")
    print(f"Output: {output_path}")
    print()

    # Initialize LLM
    model = ChatOllama(model=args.model, num_ctx=16384)

    # Step 1: Extract text
    print("Extracting text...")
    raw_chunks = extract_text(file_path)
    if not raw_chunks:
        print("Error: no text could be extracted from the document.")
        sys.exit(1)

    total_chars = sum(len(c) for c in raw_chunks)
    print(f"Extracted {total_chars:,} characters from {len(raw_chunks)} section(s).")

    # Step 2: Single-shot or map-reduce
    if total_chars <= CHUNK_SIZE:
        print("\nUsing single-shot mode...")
        combined = "\n\n".join(raw_chunks)
        mindmap_md = build_mindmap(model, combined)
    else:
        chunks = merge_into_chunks(raw_chunks)
        print(f"\nUsing map-reduce mode ({len(chunks)} chunks)...")

        summaries = []
        for i, chunk in enumerate(chunks, 1):
            print(f"  Summarizing chunk {i}/{len(chunks)} ({len(chunk):,} chars)...")
            summary = summarize_chunk(model, chunk)
            summaries.append(summary)

        combined_summaries = "\n\n".join(summaries)
        print("\nGenerating final mind map from summaries...")
        mindmap_md = build_mindmap(model, combined_summaries)

    # Step 3: Post-process and save
    mindmap_md = postprocess(mindmap_md, file_path)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(mindmap_md)

    print(f"\nMind map saved to: {output_path}")
    print("Open it in the VS Code Markmap extension or paste into markmap.js to visualize.")


if __name__ == "__main__":
    main()
