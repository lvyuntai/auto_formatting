from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal


IssueSeverity = Literal["info", "warning", "error"]
IssueCategory = Literal[
    "structure",
    "page",
    "header",
    "typography",
    "abstract",
    "keywords",
    "references",
    "figures",
    "tables",
    "formulas",
]


@dataclass
class FormatIssue:
    id: str
    category: IssueCategory
    severity: IssueSeverity
    message: str
    location: str
    expected: str
    actual: str | None = None
    fixable: bool = False

    def to_dict(self) -> dict[str, object]:
        return {
            "id": self.id,
            "category": self.category,
            "severity": self.severity,
            "message": self.message,
            "location": self.location,
            "expected": self.expected,
            "actual": self.actual,
            "fixable": self.fixable,
        }


@dataclass
class AnalysisResult:
    profile_id: str
    document_name: str
    paragraph_count: int
    table_count: int
    section_count: int
    issues: list[FormatIssue] = field(default_factory=list)

    def to_dict(self) -> dict[str, object]:
        return {
            "profile_id": self.profile_id,
            "document_name": self.document_name,
            "paragraph_count": self.paragraph_count,
            "table_count": self.table_count,
            "section_count": self.section_count,
            "issue_count": len(self.issues),
            "issues": [issue.to_dict() for issue in self.issues],
        }
