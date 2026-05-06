from __future__ import annotations

import re
from dataclasses import dataclass


L1_RE = re.compile(r"^\u7b2c(\d+)\u7ae0\s+\S+")
L1_MISSING_SPACE_RE = re.compile(r"^(\u7b2c\d+\u7ae0)(\S.+)$")
NUMBERED_RE = re.compile(r"^(\d+(?:\.\d+){1,3})\s+\S+")
NUMBERED_MISSING_SPACE_RE = re.compile(r"^(\d+(?:\.\d+){1,3})([^\d\s.].*)$")
OVER_DEEP_RE = re.compile(r"^\d+(?:\.\d+){4,}\s+\S+")
MIXED_STYLE_RE = re.compile(
    r"^("
    r"[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+[\u3001.]"
    r"|[\(\uff08][\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+[\)\uff09]"
    r"|\u7b2c[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e]+\u8282"
    r")"
)


@dataclass(frozen=True)
class HeadingInfo:
    level: int
    normalized_text: str
    needs_spacing_fix: bool = False


def is_reasonable_heading_length(text: str) -> bool:
    stripped = text.strip()
    return 2 <= len(stripped) <= 80


def classify_heading(text: str) -> HeadingInfo | None:
    stripped = text.strip()
    if not is_reasonable_heading_length(stripped):
        return None
    if L1_RE.match(stripped):
        return HeadingInfo(level=1, normalized_text=stripped)
    match = L1_MISSING_SPACE_RE.match(stripped)
    if match:
        return HeadingInfo(level=1, normalized_text=f"{match.group(1)} {match.group(2)}", needs_spacing_fix=True)
    match = NUMBERED_RE.match(stripped)
    if match:
        return HeadingInfo(level=match.group(1).count(".") + 1, normalized_text=stripped)
    match = NUMBERED_MISSING_SPACE_RE.match(stripped)
    if match:
        number = match.group(1)
        return HeadingInfo(level=number.count(".") + 1, normalized_text=f"{number} {match.group(2)}", needs_spacing_fix=True)
    return None


def has_mixed_heading_style(text: str) -> bool:
    stripped = text.strip()
    return is_reasonable_heading_length(stripped) and MIXED_STYLE_RE.match(stripped) is not None


def is_over_deep_heading(text: str) -> bool:
    stripped = text.strip()
    return is_reasonable_heading_length(stripped) and OVER_DEEP_RE.match(stripped) is not None

