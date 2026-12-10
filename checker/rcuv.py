"""RCUV Bible lookup (rcuv.hkbs.org.hk), local caching, citation parsing, and diffing."""

from __future__ import annotations

from dataclasses import dataclass
import difflib
from html.parser import HTMLParser
import json
import os
from pathlib import Path
import re
from typing import Optional
import urllib.error
import urllib.request

from .models import Issue, ParagraphBlock, get_data_dir


DATA_DIR = get_data_dir()
if os.name == "nt" and os.environ.get("LOCALAPPDATA"):
    DEFAULT_CACHE_DIR = Path(os.environ["LOCALAPPDATA"]) / "church-script-checker" / "rcuv"
else:
    DEFAULT_CACHE_DIR = Path.home() / ".cache" / "church-script-checker" / "rcuv"
HKBS_BASE_URL = "https://rcuv.hkbs.org.hk/bb"
CACHE_PARSER_VERSION = 2

_CN_DIGITS = {
    "零": 0,
    "〇": 0,
    "一": 1,
    "二": 2,
    "兩": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
}
_CN_UNITS = {"十": 10, "百": 100}
_CN_SHORTCUTS = {"廿": 20, "卅": 30}


def parse_cn_or_arabic_int(raw: str) -> Optional[int]:
    """Convert Arabic digits or Chinese numerals (1-199, including 廿/卅) to an int."""
    s = raw.strip()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    total = 0
    current = 0
    for ch in s:
        if ch in _CN_DIGITS:
            current = _CN_DIGITS[ch]
        elif ch in _CN_SHORTCUTS:
            total += _CN_SHORTCUTS[ch]
            current = 0
        elif ch in _CN_UNITS:
            unit = _CN_UNITS[ch]
            if current == 0:
                current = 1
            total += current * unit
            current = 0
        else:
            return None
    return total + current


@dataclass(frozen=True)
class BibleBook:
    code: str
    name: str
    abbr: str
    aliases: tuple[str, ...]
    single_chapter: bool = False


@dataclass(frozen=True)
class VerseRange:
    start_chapter: int
    start_verse: int
    end_chapter: int
    end_verse: int
    verse_list: Optional[tuple[int, ...]] = None  # Non-contiguous verses in start_chapter, e.g. 3:2,8
    half_suffix: Optional[str] = None  # "上" or "下"


@dataclass
class CitationMatch:
    book: BibleBook
    verse_range: VerseRange
    start: int
    end: int
    raw_text: str


class _RcuvChapterParser(HTMLParser):
    """Parse HKBS chapter HTML into {verse_num: verse_text}."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.verses: dict[int, str] = {}
        self._in_b = False
        self._span_depth = 0
        self._sup_depth = 0
        self._h_depth = 0
        self._current_num_buf: list[str] = []
        self._current_verse: Optional[int] = None
        self._current_text_buf: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, Optional[str]]]) -> None:
        tag = tag.lower()
        if tag == "sup":
            self._sup_depth += 1
        elif tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._h_depth += 1
        elif tag == "b" and self._h_depth == 0 and self._span_depth == 0:
            self._in_b = True
            self._current_num_buf.clear()
        elif tag == "span" and self._h_depth == 0 and self._current_verse is not None:
            if self._span_depth == 0:
                self._current_text_buf.clear()
            self._span_depth += 1

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "sup":
            self._sup_depth = max(0, self._sup_depth - 1)
        elif tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._h_depth = max(0, self._h_depth - 1)
        elif tag == "b" and self._in_b:
            self._in_b = False
            num_str = "".join(self._current_num_buf).strip()
            if num_str.isdigit():
                self._current_verse = int(num_str)
        elif tag == "span" and self._span_depth > 0:
            self._span_depth -= 1
            if self._span_depth == 0 and self._current_verse is not None:
                text = "".join(self._current_text_buf).strip()
                text = re.sub(r"\s+", " ", text)
                if text:
                    if self._current_verse in self.verses:
                        self.verses[self._current_verse] += text
                    else:
                        self.verses[self._current_verse] = text

    def handle_data(self, data: str) -> None:
        if self._h_depth > 0 or self._sup_depth > 0:
            return
        if self._in_b:
            self._current_num_buf.append(data)
        elif self._span_depth > 0:
            self._current_text_buf.append(data)


def parse_hkbs_chapter_html(html_text: str) -> dict[int, str]:
    """Parse HKBS /bb/<ver>/<book>/<chap>/ HTML response to verse mapping."""
    parser = _RcuvChapterParser()
    parser.feed(html_text)
    parser.close()
    return parser.verses


class RcuvClient:
    """Fetch and cache RCUV Bible chapters from rcuv.hkbs.org.hk."""

    def __init__(
        self,
        version: str = "RCUV1",
        cache_dir: Optional[Path] = None,
        offline: bool = False,
        timeout: float = 10.0,
    ) -> None:
        if version not in ("RCUV1", "RCUV2", "CUNP1", "CUNP2"):
            raise ValueError(f"Unsupported Bible version: {version}")
        self.version = version
        self.cache_dir = (cache_dir or DEFAULT_CACHE_DIR) / version
        self.offline = offline
        self.timeout = timeout
        self._memory_cache: dict[tuple[str, int], dict[int, str]] = {}
        self.network_warnings: list[str] = []

    def get_chapter(self, book_code: str, chapter: int) -> Optional[dict[int, str]]:
        key = (book_code, chapter)
        if key in self._memory_cache:
            return self._memory_cache[key]

        cache_file = self.cache_dir / f"{book_code}_{chapter}.json"
        if cache_file.exists():
            try:
                raw = json.loads(cache_file.read_text(encoding="utf-8"))
                if isinstance(raw, dict) and raw.get("_parser_v") == CACHE_PARSER_VERSION:
                    verses = {int(k): v for k, v in raw["verses"].items()}
                    self._memory_cache[key] = verses
                    return verses
                # Legacy cache without _parser_v: allow in offline mode only
                if self.offline and isinstance(raw, dict) and "_parser_v" not in raw:
                    verses = {int(k): v for k, v in raw.items()}
                    self._memory_cache[key] = verses
                    return verses
            except Exception:
                pass

        if self.offline:
            return None

        url = f"{HKBS_BASE_URL}/{self.version}/{book_code}/{chapter}/"
        req = urllib.request.Request(
            url,
            headers={
                "User-Agent": "church-script-checker/0.1 (+https://rcuv.hkbs.org.hk/)",
                "Accept": "text/html,application/xhtml+xml",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                if resp.status != 200:
                    return None
                html_text = resp.read().decode("utf-8", errors="replace")
        except urllib.error.HTTPError as exc:
            if exc.code == 404:
                return None
            msg = f"無法連線至 rcuv.hkbs.org.hk 取得 {book_code} 第 {chapter} 章（HTTP {exc.code}）"
            if msg not in self.network_warnings:
                self.network_warnings.append(msg)
            return None
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            msg = f"無法連線至 rcuv.hkbs.org.hk 取得 {book_code} 第 {chapter} 章：{exc}"
            if msg not in self.network_warnings:
                self.network_warnings.append(msg)
            return None

        verses = parse_hkbs_chapter_html(html_text)
        if not verses:
            return None

        self._memory_cache[key] = verses
        try:
            self.cache_dir.mkdir(parents=True, exist_ok=True)
            payload = {"_parser_v": CACHE_PARSER_VERSION, "verses": verses}
            cache_file.write_text(
                json.dumps(payload, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError:
            pass
        return verses

    def get_verses(self, book_code: str, vr: VerseRange) -> tuple[Optional[str], Optional[str]]:
        """Return (joined_verse_text, error_message)."""
        if vr.verse_list is not None:
            chap_data = self.get_chapter(book_code, vr.start_chapter)
            if chap_data is None:
                return None, f"找不到或無法讀取 {book_code} 第 {vr.start_chapter} 章資料"
            parts: list[str] = []
            for v in vr.verse_list:
                if v not in chap_data:
                    return None, f"{book_code} 第 {vr.start_chapter} 章沒有第 {v} 節"
                parts.append(chap_data[v])
            return "".join(parts), None

        parts = []
        for chap in range(vr.start_chapter, vr.end_chapter + 1):
            chap_data = self.get_chapter(book_code, chap)
            if chap_data is None:
                return None, f"找不到或無法讀取 {book_code} 第 {chap} 章資料"
            v_start = vr.start_verse if chap == vr.start_chapter else 1
            v_end = vr.end_verse if chap == vr.end_chapter else max(chap_data.keys())
            if v_end < v_start:
                return None, f"經節範圍無效：{chap}:{v_start}-{v_end}"
            for v in range(v_start, v_end + 1):
                if v not in chap_data:
                    return None, f"{book_code} 第 {chap} 章沒有第 {v} 節"
                parts.append(chap_data[v])
        return "".join(parts), None


class BibleBookIndex:
    """Index of Chinese Bible book names and abbreviations."""

    def __init__(self, books_path: Optional[Path] = None) -> None:
        path = books_path or (DATA_DIR / "bible_books.json")
        raw = json.loads(path.read_text(encoding="utf-8"))
        self.books: list[BibleBook] = []
        self.name_to_book: dict[str, BibleBook] = {}
        for item in raw["books"]:
            book = BibleBook(
                code=item["code"],
                name=item["name"],
                abbr=item["abbr"],
                aliases=tuple(item.get("aliases", [])),
                single_chapter=bool(item.get("single_chapter", False)),
            )
            self.books.append(book)
            for label in (book.name, book.abbr, *book.aliases):
                self.name_to_book[label] = book

        # Sort longest first so e.g. 約翰福音 matches before 約翰/約, 撒上 matches before 書
        self.sorted_labels = sorted(self.name_to_book.keys(), key=len, reverse=True)
        escaped = "|".join(re.escape(lbl) for lbl in self.sorted_labels)
        cn_num = r"[一二三四五六七八九十百廿卅兩]+"
        num_pat = rf"(?:\d+|{cn_num})"
        # 1) Book + chap:verse(-chap2:verse2 | -verse2 | ,verse2,verse3) + optional 上/下
        # 2) Book + chap 章/篇 + verse(-verse2) 節? + optional 上/下
        # 3) HK compact: Book + cn_chap + arabic_verse(-cn_chap2? arabic_verse2)
        # 4) Single-chapter book + verse(-verse2) 節
        self.pattern = re.compile(
            rf"(?P<book>{escaped})\s*"
            rf"(?:"
            rf"(?P<c1>\d+)\s*[:：.]\s*(?P<v1>\d+)"
            rf"(?:"
            rf"\s*[-–—~至到]\s*(?:(?P<c2>\d+)\s*[:：.]\s*)?(?P<v2>\d+)"
            rf"|"
            rf"(?P<v_extra>(?:\s*[,，、]\s*\d+)+)"
            rf")?"
            rf"\s*(?P<half1>[上下])?"
            rf"|"
            rf"(?:第\s*)?(?P<cn_c1>{num_pat})\s*[章篇]\s*(?:第\s*)?(?P<cn_v1>{num_pat})"
            rf"(?:\s*[-–—~至到]\s*(?:第\s*)?(?P<cn_v2>{num_pat}))?\s*節?\s*(?P<half2>[上下])?"
            rf"|"
            rf"(?P<hk_c1>{cn_num})\s*(?P<hk_v1>\d+)"
            rf"(?:\s*[-–—~至到]\s*(?:(?P<hk_c2>{cn_num})\s*)?(?P<hk_v2>\d+))?\s*(?P<half3>[上下])?"
            rf"|"
            rf"(?:第\s*)?(?P<sc_v1>{num_pat})(?:\s*[-–—~至到]\s*(?P<sc_v2>{num_pat}))?\s*節"
            rf")"
        )


_BOOK_INDEX: Optional[BibleBookIndex] = None


def get_book_index() -> BibleBookIndex:
    global _BOOK_INDEX
    if _BOOK_INDEX is None:
        _BOOK_INDEX = BibleBookIndex()
    return _BOOK_INDEX


def find_citations(text: str) -> list[CitationMatch]:
    """Find Bible verse citations in a paragraph."""
    idx = get_book_index()
    results: list[CitationMatch] = []
    for m in idx.pattern.finditer(text):
        book_label = m.group("book")
        book = idx.name_to_book[book_label]

        # Guard single-character abbreviations from false positives like 大約 3:16 分
        if len(book_label) == 1:
            before = text[m.start() - 1] if m.start() > 0 else ""
            after = text[m.end() : m.end() + 4].lstrip()
            if book_label == "約" and before == "大":
                continue
            if book_label == "約" and re.match(r"^(?:分|點|秒|小時|分鐘|am|pm)\b", after, re.I):
                continue
            if m.group("hk_c1") is not None and re.match(r"^(?:分|點|秒|小時|分鐘|個|次|年|月|日|天|週|人|元|蚊|歲)", after):
                continue
            if before and re.match(r"[A-Za-z0-9]", before):
                continue

        verse_list: Optional[tuple[int, ...]] = None
        half_suffix: Optional[str] = None

        if m.group("c1") is not None:
            c1 = int(m.group("c1"))
            v1 = int(m.group("v1"))
            half_suffix = m.group("half1")
            if m.group("v_extra"):
                extra = [int(x) for x in re.findall(r"\d+", m.group("v_extra"))]
                verse_list = (v1, *extra)
                c2 = c1
                v2 = extra[-1]
            else:
                c2 = int(m.group("c2")) if m.group("c2") else c1
                v2 = int(m.group("v2")) if m.group("v2") else v1
        elif m.group("cn_c1") is not None:
            c1 = parse_cn_or_arabic_int(m.group("cn_c1")) or 0
            v1 = parse_cn_or_arabic_int(m.group("cn_v1")) or 0
            c2 = c1
            v2 = (parse_cn_or_arabic_int(m.group("cn_v2")) if m.group("cn_v2") else v1) or 0
            half_suffix = m.group("half2")
        elif m.group("hk_c1") is not None:
            c1 = parse_cn_or_arabic_int(m.group("hk_c1")) or 0
            v1 = int(m.group("hk_v1"))
            c2 = (parse_cn_or_arabic_int(m.group("hk_c2")) if m.group("hk_c2") else c1) or 0
            v2 = int(m.group("hk_v2")) if m.group("hk_v2") else v1
            half_suffix = m.group("half3")
        else:
            if not book.single_chapter:
                continue
            c1 = 1
            c2 = 1
            v1 = parse_cn_or_arabic_int(m.group("sc_v1")) or 0
            v2 = (parse_cn_or_arabic_int(m.group("sc_v2")) if m.group("sc_v2") else v1) or 0

        if c1 <= 0 or v1 <= 0 or c2 < c1 or v2 <= 0:
            continue

        results.append(
            CitationMatch(
                book=book,
                verse_range=VerseRange(c1, v1, c2, v2, verse_list=verse_list, half_suffix=half_suffix),
                start=m.start(),
                end=m.end(),
                raw_text=m.group(0),
            )
        )
    return results


_QUOTE_PAIRS = [
    ("「", "」"),
    ("『", "』"),
    ("“", "”"),
    ('"', '"'),
]
_QUOTE_RE = re.compile(r"「([^」]+)」|『([^』]+)』|“([^”]+)”|\"([^\"]+)\"")


def _similarity_to_rcuv(candidate: str, rcuv_text: str) -> float:
    c_cjk = _cjk_only(candidate)
    r_cjk = _cjk_only(rcuv_text)
    if len(c_cjk) < 4 or not r_cjk:
        return 0.0
    if c_cjk == r_cjk or (len(c_cjk) >= 6 and c_cjk in r_cjk):
        return 1.0
    return difflib.SequenceMatcher(None, c_cjk, r_cjk).ratio()


def _trim_inline_to_sentence(rest: str, target_cjk_len: int, force: bool = False) -> tuple[str, int]:
    """Extract an inline unquoted verse prefix, snapping to sentence punctuation near target_cjk_len."""
    if not force and len(_cjk_only(rest)) <= int(target_cjk_len * 1.2) + 4:
        return rest, len(rest)

    cjk_seen = 0
    best_end = len(rest)
    best_dist = 10**9
    for idx, ch in enumerate(rest):
        if "\u4e00" <= ch <= "\u9fff" or "\u3400" <= ch <= "\u4dbf":
            cjk_seen += 1
        if ch in "。！？；\n" and cjk_seen >= max(6, int(target_cjk_len * 0.65)):
            dist = abs(cjk_seen - target_cjk_len)
            if dist < best_dist:
                best_dist = dist
                best_end = idx + 1
            if cjk_seen >= int(target_cjk_len * 1.1):
                break
    return rest[:best_end], best_end


def _extract_nearby_quote(
    paragraphs: list[ParagraphBlock],
    p_idx: int,
    cit: CitationMatch,
    rcuv_text: str,
) -> Optional[tuple[str, int, int, int]]:
    """Locate quoted verse text near a citation: (quote_text, list_idx, span_start, span_end)."""
    text = paragraphs[p_idx].text
    r_cjk_len = len(_cjk_only(rcuv_text))

    # 0. Citation followed by newline inside the same paragraph (e.g. "以賽亞書 6:8\n我聽見主的聲音說：「...」")
    after_text = text[cit.end :]
    m_nl = re.match(r"^[ \t]*[）)]?\s*[:：]?\s*\n+(.+)$", after_text, re.DOTALL)
    if m_nl:
        line_cand = m_nl.group(1).strip()
        trimmed, rel_end = _trim_inline_to_sentence(line_cand, r_cjk_len)
        if _similarity_to_rcuv(trimmed, rcuv_text) >= 0.55:
            start_off = cit.end + m_nl.start(1)
            return trimmed, p_idx, start_off, start_off + rel_end

    # 1. Explicit quote wrapper right after citation in the same paragraph
    m_after = _QUOTE_RE.search(after_text)
    if m_after and m_after.start() <= 35:
        between = after_text[: m_after.start()]
        if "。" not in between and "？" not in between and "！" not in between:
            q = next(g for g in m_after.groups() if g is not None).strip()
            if len(_cjk_only(q)) >= 4:
                return q, p_idx, cit.end + m_after.start(), cit.end + m_after.end()

    # 1b. Unquoted inline verse in the same paragraph after citation (e.g. "詩篇 103:2-5 我的心哪……冠冕。弟兄姊妹……")
    m_inline = re.match(r"^[ \t]*[）)]?\s*[:：]?\s*(.+)$", after_text)
    if m_inline and not after_text.lstrip(" ）):：\n").startswith(("「", "『", "“", '"')):
        cand_raw = m_inline.group(1).strip()
        if len(_cjk_only(cand_raw)) >= 6 and not find_citations(cand_raw[:20]):
            trimmed, rel_end = _trim_inline_to_sentence(cand_raw, r_cjk_len)
            if _similarity_to_rcuv(trimmed, rcuv_text) >= 0.55:
                start_off = cit.end + m_inline.start(1)
                return trimmed, p_idx, start_off, start_off + rel_end

    # 2. Explicit quote wrapper immediately before citation, e.g. 「...」（約3:16）
    before_text = text[: cit.start]
    matches_before = list(_QUOTE_RE.finditer(before_text))
    if matches_before:
        m_prev = matches_before[-1]
        between = before_text[m_prev.end() :]
        if len(between.strip()) <= 8 and "。" not in between.lstrip("」）) "):
            q = next(g for g in m_prev.groups() if g is not None).strip()
            if len(_cjk_only(q)) >= 4:
                return q, p_idx, m_prev.start(), m_prev.end()

    # 3. Citation stands near end of paragraph, followed by 1..4 unquoted/quoted verse paragraphs
    if not after_text.strip(" ）)。:：\n"):
        cit_loc = paragraphs[p_idx].location
        is_table_cell = cit_loc.startswith("表格")
        cand_parts: list[str] = []
        best_sim = 0.0
        best_joined: Optional[str] = None
        first_target_idx: Optional[int] = None

        j = p_idx + 1
        while j < len(paragraphs) and len(cand_parts) < 5:
            # Never cross out of a table cell when looking for the verse body
            if is_table_cell and paragraphs[j].location != cit_loc:
                break
            nt = paragraphs[j].text.strip()
            if not nt:
                j += 1
                continue
            if find_citations(nt):
                break
            # Strip optional outer quote marks only if entire block is quoted
            m_full_q = _QUOTE_RE.fullmatch(nt)
            piece = next(g for g in m_full_q.groups() if g is not None).strip() if m_full_q else nt

            if not cand_parts and len(_cjk_only(piece)) > r_cjk_len + 2:
                trimmed_piece, _ = _trim_inline_to_sentence(piece, r_cjk_len, force=True)
                if _similarity_to_rcuv(trimmed_piece, rcuv_text) > _similarity_to_rcuv(piece, rcuv_text):
                    piece = trimmed_piece

            cand_parts.append(piece)
            joined = "".join(cand_parts)
            sim = _similarity_to_rcuv(joined, rcuv_text)
            if sim > best_sim:
                best_sim = sim
                best_joined = joined
                if first_target_idx is None:
                    first_target_idx = j
            elif cand_parts and sim < best_sim:
                # Adding this paragraph reduced similarity (likely commentary after verse)
                break

            if len(_cjk_only(joined)) >= int(r_cjk_len * 0.95) and best_sim >= 0.9:
                break
            if len(_cjk_only(joined)) >= int(r_cjk_len * 1.15):
                break
            j += 1

        if best_joined is not None and best_sim >= 0.55 and first_target_idx is not None:
            raw_target = paragraphs[first_target_idx].text
            return best_joined, first_target_idx, 0, len(raw_target)

    return None


def _cjk_only(text: str) -> str:
    return "".join(re.findall(r"[\u4e00-\u9fff\u3400-\u4dbf]", text))


def _normalize_verse_text(text: str) -> str:
    # Remove spaces and outer quote chars; keep punctuation for secondary comparison
    s = re.sub(r"\s+", "", text)
    return s.strip("「」『』“”\"")


def _format_diff(quoted: str, expected: str) -> str:
    sm = difflib.SequenceMatcher(None, quoted, expected)
    chunks: list[str] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            chunks.append(expected[j1:j2])
        elif tag == "delete":
            chunks.append(f"[-{quoted[i1:i2]}-]")
        elif tag == "insert":
            chunks.append(f"[+{expected[j1:j2]}+]")
        elif tag == "replace":
            chunks.append(f"[-{quoted[i1:i2]}-/+ {expected[j1:j2]}+]")
    return "".join(chunks)


def compare_quote_with_rcuv(
    quoted: str,
    rcuv_text: str,
    half_suffix: Optional[str] = None,
) -> Optional[str]:
    """Compare quoted text against RCUV verse text. Returns issue message or None if valid."""
    q_norm = _normalize_verse_text(quoted)
    r_norm = _normalize_verse_text(rcuv_text)
    if not q_norm:
        return None

    # Handle ellipsis omissions like …… or ...
    if re.search(r"……+|\.{3,}|⋯+", q_norm):
        segments = [seg for seg in re.split(r"……+|\.{3,}|⋯+", q_norm) if _cjk_only(seg)]
        pos = 0
        all_found = True
        r_cjk = _cjk_only(r_norm)
        for seg in segments:
            seg_cjk = _cjk_only(seg)
            idx = r_cjk.find(seg_cjk, pos)
            if idx == -1:
                all_found = False
                break
            pos = idx + len(seg_cjk)
        if all_found:
            return None
        return f"節錄引文與《和合本修訂版》有出入。\n標準經文：{rcuv_text}"

    if q_norm == r_norm:
        return None

    # Partial quote without ellipsis (or 上/下半節): allow exact substring of ≥ 6 CJK chars
    q_cjk = _cjk_only(q_norm)
    r_cjk = _cjk_only(r_norm)
    if q_cjk == r_cjk:
        if q_norm.rstrip("，。；：？！、」』”\"") == r_norm.rstrip("，。；：？！、」』”\""):
            return None
        return f"文字與《和合本修訂版》一致，但標點略有不同。\n標準經文：{rcuv_text}"

    if len(q_cjk) >= 6 and q_cjk in r_cjk:
        if half_suffix or q_norm.rstrip("，。；：？！、」』”\"") in r_norm:
            return None
        return f"節錄文字吻合，但標點與《和合本修訂版》略有不同。\n標準經文：{rcuv_text}"

    diff_str = _format_diff(q_cjk, r_cjk)
    return f"經文與《和合本修訂版》不符。\n字詞差異：{diff_str}\n標準經文：{rcuv_text}"


def _format_ref_label(cit: CitationMatch) -> str:
    vr = cit.verse_range
    half = vr.half_suffix or ""
    if vr.verse_list is not None:
        nums = ",".join(str(v) for v in vr.verse_list)
        return f"{cit.book.name} {vr.start_chapter}:{nums}{half}"
    if vr.start_chapter == vr.end_chapter and vr.start_verse == vr.end_verse:
        return f"{cit.book.name} {vr.start_chapter}:{vr.start_verse}{half}"
    if vr.start_chapter != vr.end_chapter:
        return f"{cit.book.name} {vr.start_chapter}:{vr.start_verse}-{vr.end_chapter}:{vr.end_verse}{half}"
    return f"{cit.book.name} {vr.start_chapter}:{vr.start_verse}-{vr.end_verse}{half}"


def _same_citation_target(a: CitationMatch, b: CitationMatch) -> bool:
    return a.book.code == b.book.code and a.verse_range == b.verse_range


def check_verses(
    paragraphs: list[ParagraphBlock],
    client: RcuvClient,
    verse_mode: str = "assist",
) -> tuple[list[Issue], int]:
    """Check all Bible verse citations and quotes across paragraphs."""
    issues: list[Issue] = []
    citations_count = 0

    for idx, block in enumerate(paragraphs):
        citations = find_citations(block.text)
        for cit in citations:
            citations_count += 1
            rcuv_text, err = client.get_verses(cit.book.code, cit.verse_range)
            if err is not None:
                if "沒有第" in err or "無效" in err or (client.offline is False and not client.network_warnings):
                    issues.append(
                        Issue(
                            paragraph_index=block.index,
                            location=block.location,
                            category="verse",
                            severity="error",
                            start=cit.start,
                            end=cit.end,
                            matched_text=cit.raw_text,
                            message=f"經文出處「{cit.raw_text}」無法核對：{err}",
                        )
                    )
                continue

            assert rcuv_text is not None
            ref_label = _format_ref_label(cit)
            quote_info = _extract_nearby_quote(paragraphs, idx, cit, rcuv_text)
            if quote_info is None:
                # Skip duplicate assist comment if the very next non-empty paragraph repeats the same citation
                next_cits: list[CitationMatch] = []
                for k in range(idx + 1, min(len(paragraphs), idx + 3)):
                    if paragraphs[k].text.strip():
                        next_cits = find_citations(paragraphs[k].text)
                        break
                if any(_same_citation_target(cit, nc) for nc in next_cits):
                    continue

                if verse_mode == "assist":
                    issues.append(
                        Issue(
                            paragraph_index=block.index,
                            location=block.location,
                            category="verse",
                            severity="info",
                            start=cit.start,
                            end=cit.end,
                            matched_text=cit.raw_text,
                            message=f"（{ref_label}，{client.version}）未偵測到明確引文格式，附上標準經文供核對：\n{rcuv_text}",
                        )
                    )
                continue

            quote_text, target_idx, q_start, q_end = quote_info
            target_block = paragraphs[target_idx]
            mismatch = compare_quote_with_rcuv(quote_text, rcuv_text, half_suffix=cit.verse_range.half_suffix)
            if mismatch:
                issues.append(
                    Issue(
                        paragraph_index=target_block.index,
                        location=target_block.location,
                        category="verse",
                        severity="error",
                        start=q_start,
                        end=q_end,
                        matched_text=quote_text,
                        message=f"（{ref_label}，{client.version}）{mismatch}",
                    )
                )

    return issues, citations_count
