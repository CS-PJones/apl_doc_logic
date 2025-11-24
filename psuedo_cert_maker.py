#!/usr/bin/env python3
import re, sys
from pathlib import Path

# deps: pip install python-docx reportlab pymupdf
import fitz  # PyMuPDF
from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.units import inch

def read_text(src: Path) -> str:
    if src.suffix.lower() == ".docx":
        doc = Document(src)
        return "\n".join(p.text for p in doc.paragraphs)
    if src.suffix.lower() == ".pdf":
        doc = fitz.open(src)
        out = []
        for p in doc:
            out.append(p.get_text("text"))
        doc.close()
        return "\n".join(out)
    return src.read_text(encoding="utf-8", errors="ignore")

def resolve_variability(text: str) -> str:
    # 1) drop editor bullets that often show up in Criteria files
    lines = []
    for ln in text.splitlines():
        if ln.strip().startswith("•"):
            continue
        lines.append(ln)
    text = "\n".join(lines)

    # 2) [x - y] or [x–y] -> pick lower bound x
    text = re.sub(r"\[(\d[\d,]*(?:\.\d+)?)\s*[–—-]\s*(\d[\d,]*(?:\.\d+)?)\]", r"\1", text)

    # 3) [A | B | C] -> pick first token A
    text = re.sub(r"\[([^\[\]]*?)\s*\|\s*([^\[\]]*?)(?:\s*\|\s*[^\[\]]*?)*\]", r"\1", text)

    # 4) Strip single-bracket wrappers and {{curly}} wrappers: keep inside text
    text = re.sub(r"\[([^\[\]]+)\]", r"\1", text)
    text = re.sub(r"\{\{([^}]+)\}\}", r"\1", text)

    # normalize spacing
    text = text.replace("\xa0"," ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s+\n", "\n", text)
    return text.strip()

def write_pdf(text: str, out_pdf: Path, header="SYNTHETIC CERTIFICATE – TEST ONLY"):
    c = canvas.Canvas(str(out_pdf), pagesize=LETTER)
    w, h = LETTER
    left, right, top, bottom = 1*inch, 0.75*inch, h-1*inch, 0.75*inch
    c.setFont("Times-Roman", 11)
    y = top
    c.drawString(left, y, header)
    y -= 18
    for raw_line in text.splitlines():
        # naive wrap
        line = raw_line.strip()
        while len(line) > 0:
            chunk = line[:110]
            c.drawString(left, y, chunk)
            y -= 14
            line = line[110:]
            if y <= bottom:
                c.showPage()
                c.setFont("Times-Roman", 11)
                y = top
    c.showPage()
    c.save()

import fitz, os
from pathlib import Path

def append_pages(base_pdf, extra_pdf, page_numbers_1_based, out_pdf=None):
    base = fitz.open(base_pdf)
    extra = fitz.open(extra_pdf)
    try:
        for p in page_numbers_1_based:
            base.insert_pdf(extra, from_page=p-1, to_page=p-1)
    finally:
        extra.close()
    if not out_pdf:
        stem = Path(base_pdf).stem
        out_pdf = str(Path(base_pdf).with_name(stem + "_with_schedule.pdf"))
    base.save(out_pdf)            # <-- new path, so no incremental save needed
    base.close()
    print(f"Wrote: {out_pdf}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python make_pseudo_cert.py <RL.docx or RL.pdf> [--append-schedule path/to/UT_cert.pdf]")
        sys.exit(1)
    rl_path = Path(sys.argv[1])
    out_pdf = rl_path.with_name("pseudo_cert.pdf")

    text = read_text(rl_path)
    text = resolve_variability(text)
    write_pdf(text, out_pdf)

    # optionally append UT Schedule of Benefits pages (5–8)
    if len(sys.argv) >= 4 and sys.argv[2] == "--append-schedule":
        ut_pdf = Path(sys.argv[3])
        append_pages(out_pdf, ut_pdf, page_numbers_1_based=[5,6,7,8])
    print(f"Wrote {out_pdf}")
