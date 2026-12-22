"""Turn a Word / PDF / text file into sections: [{"heading": ..., "text": ...}]."""
import io
import re
import zipfile

from defusedxml.ElementTree import fromstring as safe_fromstring  # rejects DTDs and entities

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NUMBERED = re.compile(r"^(\d+(\.\d+)*\.?|step\s+\d+\b)", re.I)


def _looks_like_heading(text):
    return len(text) < 90 and not text.endswith(".") and bool(NUMBERED.match(text))


MAX_XML_BYTES = 50_000_000  # guards against zip bombs


def _docx_paragraphs(data):
    archive = zipfile.ZipFile(io.BytesIO(data))
    if archive.getinfo("word/document.xml").file_size > MAX_XML_BYTES:
        raise ValueError("document.xml too large")
    root = safe_fromstring(archive.read("word/document.xml"), forbid_dtd=True)
    for p in root.iter(W + "p"):
        text = "".join(t.text or "" for t in p.iter(W + "t")).strip()
        if not text:
            continue
        style = p.find(f"{W}pPr/{W}pStyle")
        style = style.get(W + "val", "") if style is not None else ""
        runs = [r for r in p.iter(W + "r") if r.find(W + "t") is not None]
        bold = runs and all(r.find(f"{W}rPr/{W}b") is not None for r in runs)
        heading = style.lower().startswith(("heading", "title")) or (bold and len(text) < 90) or _looks_like_heading(text)
        yield text, heading


def _plain_paragraphs(text):
    for line in text.splitlines():
        line = line.strip()
        if line:
            yield line, _looks_like_heading(line)


def _pdf_text(data):
    from pypdf import PdfReader  # only needed for PDFs
    return "\n".join(page.extract_text() or "" for page in PdfReader(io.BytesIO(data)).pages)


def extract_sections(data, filename):
    name = filename.lower()
    if name.endswith(".docx"):
        paragraphs = _docx_paragraphs(data)
    elif name.endswith(".pdf"):
        paragraphs = _plain_paragraphs(_pdf_text(data))
    else:
        paragraphs = _plain_paragraphs(data.decode("utf-8", errors="replace"))

    sections = []
    for text, heading in paragraphs:
        if heading or not sections:
            sections.append({"heading": text if heading else "Introduction", "text": "" if heading else text})
        else:
            sections[-1]["text"] = (sections[-1]["text"] + "\n" + text).strip()
    return sections
