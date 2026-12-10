"""Cantonese wording and typo checker driven by data/cantonese_rules.json."""

from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any, Optional

from .models import Issue, ParagraphBlock, TextFix, get_data_dir


DATA_DIR = get_data_dir()


def _apply_suggest_rule(rule: dict[str, Any], m: re.Match[str]) -> Optional[str]:
    matched = m.group(0)
    if "suggest_template" in rule:
        groups = {f"g{i}": g for i, g in enumerate(m.groups(), start=1) if g is not None}
        return rule["suggest_template"].format(match=matched, **groups)
    if "suggest" in rule:
        return str(rule["suggest"])
    sr = rule.get("suggest_rule", "")
    if sr == "replace_ngaam":
        return matched.replace("O岩", "啱").replace("o岩", "啱").replace("岩", "啱")
    if sr.startswith("replace_") and "_with_" in sr:
        body = sr[len("replace_") :]
        src, dst = body.split("_with_", 1)
        if src == "tail":
            return matched[:-1] + dst
        if src == "d":
            return matched[:-1] + dst
        return matched.replace(src, dst)
    return None


def _is_whitelisted(text: str, start: int, end: int, whitelist: list[str]) -> bool:
    if not whitelist:
        return False
    # Check small window covering the match for whitelisted compound words
    win_start = max(0, start - 4)
    win_end = min(len(text), end + 4)
    window = text[win_start:win_end]
    for w in whitelist:
        idx = window.find(w)
        while idx != -1:
            abs_s = win_start + idx
            abs_e = abs_s + len(w)
            if abs_s < end and abs_e > start:
                return True
            idx = window.find(w, idx + 1)
    return False


def issue_to_minimal_fix(issue: Issue) -> Optional[TextFix]:
    """Convert a Cantonese issue with suggestion into a minimal TextFix."""
    if not issue.suggestion or issue.suggestion == issue.matched_text:
        return None
    old = issue.matched_text
    new = issue.suggestion
    prefix_len = 0
    max_prefix = min(len(old), len(new))
    while prefix_len < max_prefix and old[prefix_len] == new[prefix_len]:
        prefix_len += 1
    old_rem = old[prefix_len:]
    new_rem = new[prefix_len:]
    suffix_len = 0
    max_suffix = min(len(old_rem), len(new_rem))
    while suffix_len < max_suffix and old_rem[len(old_rem) - 1 - suffix_len] == new_rem[len(new_rem) - 1 - suffix_len]:
        suffix_len += 1
    end_old = len(old) - suffix_len
    end_new = len(new) - suffix_len
    return TextFix(
        start=issue.start + prefix_len,
        end=issue.start + end_old,
        replacement=new[prefix_len:end_new],
    )


class CantoneseChecker:
    """Rule-based Cantonese orthography and typo checker."""

    def __init__(self, rules_path: Optional[Path] = None) -> None:
        path = rules_path or (DATA_DIR / "cantonese_rules.json")
        raw = json.loads(path.read_text(encoding="utf-8"))
        self.rules: list[dict[str, Any]] = raw.get("rules", [])
        self._compiled: list[tuple[dict[str, Any], Optional[re.Pattern[str]]]] = []
        for rule in self.rules:
            if rule.get("type") == "regex":
                self._compiled.append((rule, re.compile(rule["pattern"])))
            else:
                self._compiled.append((rule, None))

    def check_paragraph(self, block: ParagraphBlock) -> list[Issue]:
        text = block.text
        issues: list[Issue] = []

        for rule, compiled in self._compiled:
            whitelist = rule.get("whitelist_contains", [])
            severity = rule.get("severity", "warning")
            msg_tpl = rule["message"]

            if compiled is not None:
                for m in compiled.finditer(text):
                    if _is_whitelisted(text, m.start(), m.end(), whitelist):
                        continue
                    groups = {f"g{i}": g for i, g in enumerate(m.groups(), start=1) if g is not None}
                    suggestion = _apply_suggest_rule(rule, m)
                    message = msg_tpl.format(match=m.group(0), **groups)
                    issues.append(
                        Issue(
                            paragraph_index=block.index,
                            location=block.location,
                            category="cantonese",
                            severity=severity,
                            start=m.start(),
                            end=m.end(),
                            matched_text=m.group(0),
                            message=message,
                            suggestion=suggestion,
                        )
                    )
            else:
                needle = rule["match"]
                idx = text.find(needle)
                while idx != -1:
                    end = idx + len(needle)
                    if not _is_whitelisted(text, idx, end, whitelist):
                        issues.append(
                            Issue(
                                paragraph_index=block.index,
                                location=block.location,
                                category="cantonese",
                                severity=severity,
                                start=idx,
                                end=end,
                                matched_text=needle,
                                message=msg_tpl.format(match=needle),
                                suggestion=rule.get("suggest"),
                            )
                        )
                    idx = text.find(needle, idx + len(needle))

        issues.sort(key=lambda x: (x.start, x.end))
        return issues

    def check(self, paragraphs: list[ParagraphBlock]) -> list[Issue]:
        all_issues: list[Issue] = []
        for block in paragraphs:
            all_issues.extend(self.check_paragraph(block))
        return all_issues
