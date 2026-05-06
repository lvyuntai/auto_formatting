from __future__ import annotations

from pathlib import Path

from .docx_utils import open_document


def build_docx_preview(path: str | Path, max_paragraphs: int = 160) -> dict[str, object]:
    doc = open_document(path)
    paragraphs: list[dict[str, object]] = []
    for index, paragraph in enumerate(doc.paragraphs, start=1):
        text = paragraph.text.strip()
        if not text:
            continue
        paragraphs.append(
            {
                "index": index,
                "style": paragraph.style.name if paragraph.style else None,
                "text": text,
            }
        )
        if len(paragraphs) >= max_paragraphs:
            break
    return {
        "document_name": Path(path).name,
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "section_count": len(doc.sections),
        "paragraphs": paragraphs,
    }
