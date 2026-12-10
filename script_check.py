#!/usr/bin/env python3
"""CLI tool to check church scripts (.docx / .odt) for RCUV verses, Cantonese wording, and full-width punctuation."""

from __future__ import annotations

import argparse
from pathlib import Path
import shutil
import sys
import tempfile
from typing import Optional

from checker.cantonese import CantoneseChecker, issue_to_minimal_fix
from checker.docx_io import apply_docx_fixes_and_comments, read_docx_paragraphs
from checker.models import DocumentReport, Issue, ParagraphBlock, TextFix
from checker.odt_io import apply_odt_fixes_and_comments, read_odt_paragraphs
from checker.punctuation import check_punctuation, deduplicate_fixes
from checker.rcuv import RcuvClient, check_verses
from checker.report import format_markdown_report, format_terminal_report


SUPPORTED_EXTS = {".docx", ".odt"}


def _default_output_path(input_path: Path, suffix: str = "-approved") -> Path:
    return input_path.with_name(f"{input_path.stem}{suffix}{input_path.suffix}")


def _read_paragraphs(path: Path) -> list[ParagraphBlock]:
    ext = path.suffix.lower()
    if ext == ".docx":
        return read_docx_paragraphs(path)
    if ext == ".odt":
        return read_odt_paragraphs(path)
    raise ValueError(f"不支援的檔案格式：{path.suffix}")


def _write_output(
    input_path: Path,
    output_path: Path,
    issues: list[Issue],
    fixes_by_para: dict,
    author: str,
) -> int:
    ext = input_path.suffix.lower()
    if ext == ".docx":
        return apply_docx_fixes_and_comments(input_path, output_path, issues, fixes_by_para, author=author)
    if ext == ".odt":
        return apply_odt_fixes_and_comments(input_path, output_path, issues, fixes_by_para, author=author)
    raise ValueError(f"不支援的檔案格式：{input_path.suffix}")


def process_file(
    input_path: Path,
    output_path: Optional[Path],
    cantonese_checker: Optional[CantoneseChecker],
    rcuv_client: Optional[RcuvClient],
    check_punct: bool,
    fix_punctuation: bool,
    author: str,
    verse_mode: str = "assist",
    fix_cantonese: bool = True,
) -> DocumentReport:
    report = DocumentReport(
        input_path=str(input_path),
        output_path=str(output_path) if output_path else None,
        bible_version=rcuv_client.version if rcuv_client else "disabled",
    )

    working_input = input_path
    punct_fixed_count = 0
    canto_fixed_count = 0
    applied_canto_issues: list[Issue] = []
    applied_canto_paras: set[int] = set()
    tmp_dir: Optional[tempfile.TemporaryDirectory[str]] = None

    try:
        if output_path is not None and ((fix_punctuation and check_punct) or (fix_cantonese and cantonese_checker is not None)):
            orig_paragraphs = _read_paragraphs(input_path)
            punct_fixes_by_para: dict[int, list[TextFix]] = {}
            if fix_punctuation and check_punct:
                _, punct_fixes_by_para = check_punctuation(orig_paragraphs)

            canto_pairs_by_para: dict[int, list[tuple[Issue, TextFix]]] = {}
            if fix_cantonese and cantonese_checker is not None:
                for c_iss in cantonese_checker.check(orig_paragraphs):
                    c_fix = issue_to_minimal_fix(c_iss)
                    if c_fix is not None:
                        canto_pairs_by_para.setdefault(c_iss.paragraph_index, []).append((c_iss, c_fix))

            combined_fixes_by_para: dict[int, list[TextFix]] = {}
            for p_idx in set(punct_fixes_by_para.keys()) | set(canto_pairs_by_para.keys()):
                p_fixes = punct_fixes_by_para.get(p_idx, [])
                c_pairs = canto_pairs_by_para.get(p_idx, [])
                accepted = deduplicate_fixes([*p_fixes, *(cf for _, cf in c_pairs)])
                if not accepted:
                    continue
                combined_fixes_by_para[p_idx] = accepted
                accepted_set = set(accepted)
                punct_fixed_count += sum(1 for pf in p_fixes if pf in accepted_set)
                for c_iss, c_fix in c_pairs:
                    if c_fix in accepted_set and c_iss.suggestion is not None:
                        canto_fixed_count += 1
                        applied_canto_paras.add(p_idx)
                        delta_before = sum(
                            len(f.replacement) - (f.end - f.start)
                            for f in accepted
                            if f.end <= c_fix.start
                        )
                        new_start = c_iss.start + delta_before
                        new_end = new_start + len(c_iss.suggestion)
                        applied_canto_issues.append(
                            Issue(
                                paragraph_index=c_iss.paragraph_index,
                                location=c_iss.location,
                                category=c_iss.category,
                                severity=c_iss.severity,
                                start=new_start,
                                end=new_end,
                                matched_text=c_iss.matched_text,
                                message=c_iss.message,
                                suggestion=c_iss.suggestion,
                                auto_fixable=True,
                            )
                        )

            if combined_fixes_by_para:
                tmp_dir = tempfile.TemporaryDirectory()
                staged_path = Path(tmp_dir.name) / f"staged{input_path.suffix}"
                _write_output(input_path, staged_path, [], combined_fixes_by_para, author=author)
                working_input = staged_path

        paragraphs = _read_paragraphs(working_input)
        report.paragraphs_checked = len(paragraphs)
        report.punctuation_fixed_count = punct_fixed_count
        report.cantonese_fixed_count = canto_fixed_count

        issues: list[Issue] = []
        if check_punct:
            p_issues, _ = check_punctuation(paragraphs)
            issues.extend(p_issues)

        if cantonese_checker is not None:
            issues.extend(applied_canto_issues)
            for c_iss in cantonese_checker.check(paragraphs):
                if c_iss.paragraph_index not in applied_canto_paras:
                    issues.append(c_iss)

        if rcuv_client is not None:
            v_issues, cit_count = check_verses(paragraphs, rcuv_client, verse_mode=verse_mode)
            issues.extend(v_issues)
            report.verse_citations_found = cit_count
            report.warnings.extend(rcuv_client.network_warnings)

        issues.sort(key=lambda x: (x.paragraph_index, x.start, x.end))
        report.issues = issues

        if output_path is not None:
            if working_input != input_path and not issues:
                output_path.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(working_input, output_path)
            else:
                _write_output(working_input, output_path, issues, {}, author=author)
    finally:
        if tmp_dir is not None:
            tmp_dir.cleanup()

    return report


def _collect_inputs(targets: list[str]) -> list[Path]:
    files: list[Path] = []
    for raw in targets:
        p = Path(raw).expanduser()
        if p.is_dir():
            for child in sorted(p.iterdir()):
                if (
                    child.is_file()
                    and child.suffix.lower() in SUPPORTED_EXTS
                    and not child.stem.endswith("-approved")
                    and not child.stem.endswith("-chked")
                    and not child.stem.endswith(".checked")
                    and not child.name.startswith("~$")
                    and not child.name.startswith(".~lock.")
                ):
                    files.append(child)
        elif p.is_file():
            if p.suffix.lower() not in SUPPORTED_EXTS:
                print(f"略過不支援的格式：{p}", file=sys.stderr)
            else:
                files.append(p)
        else:
            print(f"找不到檔案或目錄：{p}", file=sys.stderr)
    return files


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="script-check",
        description="檢查教會劇本（.docx / .odt）：《和合本修訂版》經文核對、粵語正字、中文全形標點。",
    )
    parser.add_argument("inputs", nargs="+", help="要檢查的 .docx / .odt 檔案或資料夾")
    parser.add_argument("-o", "--output", type=Path, help="指定輸出批註檔路徑（僅限單一輸入檔時使用）")
    parser.add_argument("--suffix", default="-approved", help="預設輸出檔名後綴（預設：-approved，如 chked 或 --suffix=-chked）")
    parser.add_argument("--no-output", action="store_true", help="只輸出檢查結果，不產生批註檔")
    parser.add_argument(
        "--fix-punctuation",
        action="store_true",
        help="在輸出檔中自動將中文內文的半形標點修正為全形（並保留其他問題批註）",
    )
    parser.add_argument(
        "--bible",
        choices=["RCUV1", "RCUV2", "CUNP1", "CUNP2"],
        default="RCUV1",
        help="聖經版本：RCUV1（和合本修訂版 神版，預設）、RCUV2（上帝版）",
    )
    parser.add_argument("--offline", action="store_true", help="離線模式：僅使用本地快取的經文")
    parser.add_argument("--cache-dir", type=Path, help="自訂經文快取目錄")
    parser.add_argument("--cantonese-dict", type=Path, help="自訂粵語正字規則 JSON 檔案路徑")
    parser.add_argument("--skip-verses", action="store_true", help="跳過經文核對")
    parser.add_argument(
        "--verse-mode",
        choices=["assist", "strict"],
        default="assist",
        help="經文模式：assist（預設，沒引號引文也附上 RCUV 原文對照批註）、strict（只標註不符或無效出處）",
    )
    parser.add_argument("--skip-cantonese", action="store_true", help="跳過粵語用字檢查")
    parser.add_argument(
        "--no-fix-cantonese",
        action="store_true",
        help="只為粵語用字加上批註，不透過追蹤修訂直接修改內文",
    )
    parser.add_argument("--skip-punctuation", action="store_true", help="跳過中文全形標點檢查")
    parser.add_argument("--author", default="Script Checker", help="批註作者名稱（預設：Script Checker）")
    parser.add_argument("--report", type=Path, help="同時輸出 Markdown 檢查報告到指定路徑")
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass

    parser = build_parser()
    args = parser.parse_args(argv)

    files = _collect_inputs(args.inputs)
    if not files:
        print("沒有找到可檢查的 .docx 或 .odt 檔案。", file=sys.stderr)
        return 2

    if args.output and len(files) > 1:
        print("錯誤：批次處理多個檔案時無法同時使用 -o/--output。", file=sys.stderr)
        return 2

    cantonese_checker = None if args.skip_cantonese else CantoneseChecker(args.cantonese_dict)
    rcuv_client = (
        None
        if args.skip_verses
        else RcuvClient(version=args.bible, cache_dir=args.cache_dir, offline=args.offline)
    )

    suffix = args.suffix if args.suffix.startswith(("-", ".")) else f"-{args.suffix}"
    reports: list[DocumentReport] = []
    for fpath in files:
        out_path: Optional[Path] = None
        if not args.no_output:
            out_path = args.output if args.output else _default_output_path(fpath, suffix=suffix)
        rep = process_file(
            input_path=fpath,
            output_path=out_path,
            cantonese_checker=cantonese_checker,
            rcuv_client=rcuv_client,
            check_punct=not args.skip_punctuation,
            fix_punctuation=args.fix_punctuation,
            author=args.author,
            verse_mode=args.verse_mode,
            fix_cantonese=not args.no_fix_cantonese,
        )
        reports.append(rep)
        print(format_terminal_report(rep))
        if len(files) > 1:
            print()

    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(format_markdown_report(reports), encoding="utf-8")
        print(f"已寫入報告：{args.report}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
