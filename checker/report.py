"""Terminal and Markdown report formatters."""

from __future__ import annotations

from collections import Counter
import sys

from .models import DocumentReport, Issue


_CATEGORY_LABELS = {
    "verse": "經文核對",
    "cantonese": "粵語用字",
    "punctuation": "全形標點",
}

_SEVERITY_COLORS = {
    "error": "\033[31m",
    "warning": "\033[33m",
    "info": "\033[36m",
}
_RESET = "\033[0m"
_BOLD = "\033[1m"


def format_terminal_report(report: DocumentReport, use_color: Optional_bool = None) -> str:
    """Format a human-readable summary for terminal output."""
    if use_color is None:
        use_color = sys.stdout.isatty()

    counts = Counter(iss.category for iss in report.issues)
    lines: list[str] = []
    title = f"檢查結果：{report.input_path}"
    lines.append(f"{_BOLD}{title}{_RESET}" if use_color else title)
    lines.append(
        f"  已檢查段落：{report.paragraphs_checked} ｜ 偵測經文出處：{report.verse_citations_found} ｜ "
        f"發現問題：{len(report.issues)}（經文 {counts['verse']} / 粵語 {counts['cantonese']} / 標點 {counts['punctuation']}）"
    )
    if report.punctuation_fixed_count:
        lines.append(f"  已自動修正全形標點：{report.punctuation_fixed_count} 處（追蹤修訂）")
    if report.cantonese_fixed_count:
        lines.append(f"  已自動修正粵語用字：{report.cantonese_fixed_count} 處（追蹤修訂＋保留批註）")
    if report.output_path:
        lines.append(f"  已輸出批註檔：{report.output_path}")
    for warn in report.warnings:
        lines.append(f"  [警告] {warn}")

    if not report.issues:
        lines.append("  未發現問題。")
        return "\n".join(lines)

    lines.append("")
    for idx, iss in enumerate(report.issues, start=1):
        cat = _CATEGORY_LABELS[iss.category]
        color = _SEVERITY_COLORS.get(iss.severity, "") if use_color else ""
        reset = _RESET if use_color else ""
        snippet = iss.matched_text.replace("\n", " ")
        if len(snippet) > 40:
            snippet = snippet[:37] + "..."
        lines.append(f"  {idx:>2}. [{iss.location}] {color}[{cat}]{reset} 「{snippet}」")
        for mline in iss.message.splitlines():
            lines.append(f"      {mline}")
        if iss.suggestion and iss.category != "verse":
            lines.append(f"      建議：{iss.suggestion}")

    return "\n".join(lines)


def format_markdown_report(reports: list[DocumentReport]) -> str:
    """Format one or more DocumentReports as Markdown."""
    lines: list[str] = ["# 教會文稿審閱檢查報告", ""]
    for rep in reports:
        counts = Counter(iss.category for iss in rep.issues)
        lines.append(f"## {rep.input_path}")
        lines.append("")
        lines.append(f"- 聖經版本：`{rep.bible_version}`")
        lines.append(f"- 檢查段落數：{rep.paragraphs_checked}")
        lines.append(f"- 偵測經文出處：{rep.verse_citations_found}")
        if rep.punctuation_fixed_count:
            lines.append(f"- 自動修正全形標點：{rep.punctuation_fixed_count} 處（追蹤修訂）")
        if rep.cantonese_fixed_count:
            lines.append(f"- 自動修正粵語用字：{rep.cantonese_fixed_count} 處（追蹤修訂＋保留批註）")
        if rep.output_path:
            lines.append(f"- 批註輸出檔：`{rep.output_path}`")
        lines.append(
            f"- 發現問題共 **{len(rep.issues)}** 項（經文 {counts['verse']}、粵語 {counts['cantonese']}、標點 {counts['punctuation']}）"
        )
        lines.append("")
        if rep.warnings:
            for w in rep.warnings:
                lines.append(f"> **警告**：{w}")
            lines.append("")
        if not rep.issues:
            lines.append("未發現問題。")
            lines.append("")
            continue
        for idx, iss in enumerate(rep.issues, start=1):
            cat = _CATEGORY_LABELS[iss.category]
            snippet = iss.matched_text.replace("\n", " ")
            lines.append(f"{idx}. **{iss.location}** · `{cat}` · `{snippet}`")
            for mline in iss.message.splitlines():
                lines.append(f"   - {mline}")
            if iss.suggestion and iss.category != "verse":
                lines.append(f"   - 建議：`{iss.suggestion}`")
        lines.append("")
    return "\n".join(lines)


Optional_bool = bool | None
