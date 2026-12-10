"""Chinese full-width punctuation checker and optional auto-fixer."""

from __future__ import annotations

import re

from .models import Issue, ParagraphBlock, TextFix
from .rcuv import find_citations


_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf]")
_URL_EMAIL_RE = re.compile(r"https?://\S+|www\.\S+|[\w.+-]+@[\w-]+\.[\w.-]+")
_TIME_OR_NUM_RE = re.compile(r"\b\d+(?::\d+)+\b|\bv?\d+(?:\.\d+)+\b|\b\d{4}-\d{1,2}-\d{1,2}\b")
_LIST_PREFIX_RE = re.compile(r"(?:^|\n)\s*\d+\.(?=\s*[\u4e00-\u9fffA-Za-z])")

_HALF_TO_FULL = {
    ",": "，",
    "?": "？",
    "!": "！",
    ":": "：",
    ";": "；",
    ".": "。",
}


PunctFix = TextFix


def _is_cjk(ch: str) -> bool:
    return bool(ch and _CJK_RE.match(ch))


def _protected_spans(text: str) -> list[tuple[int, int]]:
    spans: list[tuple[int, int]] = []
    for cit in find_citations(text):
        spans.append((cit.start, cit.end))
    for rx in (_URL_EMAIL_RE, _TIME_OR_NUM_RE, _LIST_PREFIX_RE):
        for m in rx.finditer(text):
            spans.append((m.start(), m.end()))
    return spans


def _in_protected(pos: int, spans: list[tuple[int, int]]) -> bool:
    return any(s <= pos < e for s, e in spans)


def _nearest_non_space_left(text: str, pos: int) -> str:
    i = pos - 1
    while i >= 0 and text[i] == " ":
        i -= 1
    return text[i] if i >= 0 else ""


def _nearest_non_space_right(text: str, pos: int) -> str:
    i = pos + 1
    n = len(text)
    while i < n and text[i] == " ":
        i += 1
    return text[i] if i < n else ""


def _scan_paragraph(
    block: ParagraphBlock,
) -> tuple[list[Issue], list[PunctFix]]:
    text = block.text
    if not _CJK_RE.search(text):
        return [], []

    protected = _protected_spans(text)
    issues: list[Issue] = []
    fixes: list[PunctFix] = []
    handled_indices: set[int] = set()

    # 1. Ellipsis "..." or "......" adjacent to CJK
    for m in re.finditer(r"\.{3,6}", text):
        if any(_in_protected(k, protected) for k in range(m.start(), m.end())):
            continue
        left = _nearest_non_space_left(text, m.start())
        right = _nearest_non_space_right(text, m.end() - 1)
        if _is_cjk(left) or _is_cjk(right) or left in "，。？！：「『（" or right in "」』）":
            for k in range(m.start(), m.end()):
                handled_indices.add(k)
            issues.append(
                Issue(
                    paragraph_index=block.index,
                    location=block.location,
                    category="punctuation",
                    severity="warning",
                    start=m.start(),
                    end=m.end(),
                    matched_text=m.group(0),
                    message=f"中文省略號建議使用全形「……」，而非半形「{m.group(0)}」。",
                    suggestion="……",
                    auto_fixable=True,
                )
            )
            fixes.append(PunctFix(m.start(), m.end(), "……"))

    # 2. Half-width parentheses containing CJK
    for m in re.finditer(r"\(([^()]*)\)", text):
        if any(_in_protected(k, protected) for k in range(m.start(), m.end())):
            continue
        inner = m.group(1)
        if _CJK_RE.search(inner):
            handled_indices.add(m.start())
            handled_indices.add(m.end() - 1)
            issues.append(
                Issue(
                    paragraph_index=block.index,
                    location=block.location,
                    category="punctuation",
                    severity="error",
                    start=m.start(),
                    end=m.end(),
                    matched_text=m.group(0),
                    message="中文語境括號應使用全形「（）」而非半形「()」。",
                    suggestion=f"（{inner}）",
                    auto_fixable=True,
                )
            )
            fixes.append(PunctFix(m.start(), m.start() + 1, "（"))
            fixes.append(PunctFix(m.end() - 1, m.end(), "）"))
        else:
            # Skip pure English/ASCII parentheticals from single-char scan below
            handled_indices.update(range(m.start(), m.end()))

    # 2b. Stray mixed brackets e.g. （...) or (...）
    for idx, ch in enumerate(text):
        if idx in handled_indices or _in_protected(idx, protected):
            continue
        if ch in ("(", ")"):
            left = _nearest_non_space_left(text, idx)
            right = _nearest_non_space_right(text, idx)
            if _is_cjk(left) or _is_cjk(right):
                full_ch = "（" if ch == "(" else "）"
                handled_indices.add(idx)
                issues.append(
                    Issue(
                        paragraph_index=block.index,
                        location=block.location,
                        category="punctuation",
                        severity="error",
                        start=idx,
                        end=idx + 1,
                        matched_text=ch,
                        message=f"中文括號應使用全形「{full_ch}」，而非半形「{ch}」。",
                        suggestion=full_ch,
                        auto_fixable=True,
                    )
                )
                fixes.append(PunctFix(idx, idx + 1, full_ch))

    # 3. Straight double quotes containing CJK
    for m in re.finditer(r'"([^"]+)"', text):
        if any(_in_protected(k, protected) for k in range(m.start(), m.end())):
            continue
        inner = m.group(1)
        if _CJK_RE.search(inner):
            handled_indices.add(m.start())
            handled_indices.add(m.end() - 1)
            issues.append(
                Issue(
                    paragraph_index=block.index,
                    location=block.location,
                    category="punctuation",
                    severity="warning",
                    start=m.start(),
                    end=m.end(),
                    matched_text=m.group(0),
                    message="中文引號應使用全形「」而非半形直引號 \"\"。",
                    suggestion=f"「{inner}」",
                    auto_fixable=True,
                )
            )
            fixes.append(PunctFix(m.start(), m.start() + 1, "「"))
            fixes.append(PunctFix(m.end() - 1, m.end(), "」"))

    # 4. Single half-width punctuation marks adjacent to CJK
    for idx, ch in enumerate(text):
        if idx in handled_indices or _in_protected(idx, protected):
            continue
        if ch not in _HALF_TO_FULL:
            continue

        # Skip decimal/abbreviation dots like Mr. or 3.14
        if ch == ".":
            prev_raw = text[idx - 1] if idx > 0 else ""
            next_raw = text[idx + 1] if idx + 1 < len(text) else ""
            if prev_raw.isdigit() and next_raw.isdigit():
                continue
            if prev_raw.isascii() and prev_raw.isalpha() and (not _is_cjk(_nearest_non_space_right(text, idx))):
                continue

        left = _nearest_non_space_left(text, idx)
        right = _nearest_non_space_right(text, idx)

        # In pure English clause inside parens like (Hello, world!), don't convert
        if (left.isascii() and left.isalpha()) and (right.isascii() and right.isalpha()):
            continue

        # Trigger if either immediate side (skipping spaces) is CJK or Chinese closing/opening punct
        cjk_context = (
            _is_cjk(left)
            or _is_cjk(right)
            or left in "」』）"
            or right in "「『（"
        )
        if not cjk_context:
            continue

        full_ch = _HALF_TO_FULL[ch]
        # Absorb redundant spaces immediately after the half-width mark when followed by CJK/full-width opening
        fix_end = idx + 1
        if fix_end < len(text) and text[fix_end] == " ":
            k = fix_end
            while k < len(text) and text[k] == " ":
                k += 1
            if k < len(text) and (_is_cjk(text[k]) or text[k] in "「『（"):
                fix_end = k
        issues.append(
            Issue(
                paragraph_index=block.index,
                location=block.location,
                category="punctuation",
                severity="error",
                start=idx,
                end=fix_end,
                matched_text=text[idx:fix_end],
                message=f"中文內文應使用全形「{full_ch}」，而非半形「{ch}」。",
                suggestion=full_ch,
                auto_fixable=True,
            )
        )
        fixes.append(PunctFix(idx, fix_end, full_ch))

    # 5. Extra ASCII space immediately before Chinese closing/pause punctuation
    for m in re.finditer(r" +([，。？！：；、）」』])", text):
        punct_ch = m.group(1)
        issues.append(
            Issue(
                paragraph_index=block.index,
                location=block.location,
                category="punctuation",
                severity="warning",
                start=m.start(),
                end=m.end(),
                matched_text=m.group(0),
                message=f"全形標點「{punct_ch}」前面多餘半形空格。",
                suggestion=punct_ch,
                auto_fixable=True,
            )
        )
        fixes.append(PunctFix(m.start(), m.end() - 1, ""))

    # 6. Unpaired Chinese brackets/quotes in paragraph
    for open_ch, close_ch in (("（", "）"), ("「", "」"), ("『", "』")):
        balance = 0
        last_open = -1
        for idx, ch in enumerate(text):
            if ch == open_ch:
                balance += 1
                last_open = idx
            elif ch == close_ch:
                if balance == 0:
                    issues.append(
                        Issue(
                            paragraph_index=block.index,
                            location=block.location,
                            category="punctuation",
                            severity="warning",
                            start=idx,
                            end=idx + 1,
                            matched_text=close_ch,
                            message=f"出現未配對的閉合標點「{close_ch}」。",
                        )
                    )
                else:
                    balance -= 1
        if balance > 0 and last_open >= 0:
            issues.append(
                Issue(
                    paragraph_index=block.index,
                    location=block.location,
                    category="punctuation",
                    severity="warning",
                    start=last_open,
                    end=last_open + 1,
                    matched_text=open_ch,
                    message=f"「{open_ch}」缺少對應的「{close_ch}」。",
                )
            )

    issues.sort(key=lambda x: (x.start, x.end))
    return issues, deduplicate_fixes(fixes)


def deduplicate_fixes(fixes: list[PunctFix]) -> list[PunctFix]:
    """Remove overlapping fixes and return sorted non-overlapping fixes."""
    sorted_fixes = sorted(fixes, key=lambda f: (f.start, f.end))
    accepted: list[PunctFix] = []
    last_end = -1
    for f in sorted_fixes:
        if f.start >= last_end:
            accepted.append(f)
            last_end = f.end
    return accepted


def check_punctuation(
    paragraphs: list[ParagraphBlock],
) -> tuple[list[Issue], dict[int, list[PunctFix]]]:
    """Check full-width Chinese punctuation across all paragraphs."""
    all_issues: list[Issue] = []
    fixes_by_para: dict[int, list[PunctFix]] = {}
    for block in paragraphs:
        p_issues, p_fixes = _scan_paragraph(block)
        all_issues.extend(p_issues)
        if p_fixes:
            fixes_by_para[block.index] = p_fixes
    return all_issues, fixes_by_para
