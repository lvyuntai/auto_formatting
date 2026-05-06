from __future__ import annotations

import argparse
import json
from pathlib import Path

from docx import Document


def length_cm(value) -> float | None:
    return round(value.cm, 2) if value is not None else None


def extract(path: Path) -> dict[str, object]:
    doc = Document(str(path))
    return {
        "path": str(path),
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "section_count": len(doc.sections),
        "sections": [
            {
                "page_width_cm": length_cm(section.page_width),
                "page_height_cm": length_cm(section.page_height),
                "top_margin_cm": length_cm(section.top_margin),
                "bottom_margin_cm": length_cm(section.bottom_margin),
                "left_margin_cm": length_cm(section.left_margin),
                "right_margin_cm": length_cm(section.right_margin),
            }
            for section in doc.sections
        ],
        "paragraph_styles": sorted({p.style.name for p in doc.paragraphs if p.style})[:80],
        "samples": [
            {"style": p.style.name if p.style else None, "text": p.text.strip()[:120]}
            for p in doc.paragraphs
            if p.text.strip()
        ][:30],
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("docx", type=Path)
    args = parser.parse_args()
    print(json.dumps(extract(args.docx), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
