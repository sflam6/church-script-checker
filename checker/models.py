"""Shared data models for church script checking."""

from dataclasses import dataclass, field
from pathlib import Path
import sys
from typing import Literal, Optional


def get_data_dir() -> Path:
    """Resolve bundled data directory for source, Nix, and PyInstaller builds."""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return Path(meipass) / "data"
    return Path(__file__).resolve().parent.parent / "data"


IssueCategory = Literal["punctuation", "cantonese", "verse"]
Severity = Literal["error", "warning", "info"]


@dataclass(frozen=True)
class TextFix:
    start: int
    end: int
    replacement: str


@dataclass
class ParagraphBlock:
    """A logical paragraph or table cell paragraph extracted from a document."""

    index: int
    text: str
    location: str  # e.g. "段落 12" or "表格 1 (2,1)"


@dataclass
class Issue:
    """A single detected issue anchored to a paragraph and character span."""

    paragraph_index: int
    location: str
    category: IssueCategory
    severity: Severity
    start: int
    end: int
    matched_text: str
    message: str
    suggestion: Optional[str] = None
    auto_fixable: bool = False

    def format_comment(self) -> str:
        """Render a concise comment suitable for LibreOffice Writer annotations."""
        if self.category == "verse" and self.severity == "info":
            prefix = "【經文對照】"
        else:
            prefix_map = {
                "punctuation": "【全形標點】",
                "cantonese": "【粵語用字】",
                "verse": "【經文核對】",
            }
            prefix = prefix_map[self.category]
        lines = [f"{prefix} {self.message}"]
        if self.suggestion and self.category != "verse":
            lines.append(f"建議：{self.suggestion}")
        return "\n".join(lines)


@dataclass
class DocumentReport:
    """Aggregated check result for a single input document."""

    input_path: str
    output_path: Optional[str] = None
    bible_version: str = "RCUV1"
    paragraphs_checked: int = 0
    verse_citations_found: int = 0
    punctuation_fixed_count: int = 0
    cantonese_fixed_count: int = 0
    issues: list[Issue] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
