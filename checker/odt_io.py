"""ODT reader, punctuation fixer, and OpenDocument annotation writer."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
import re
from typing import Optional
import xml.etree.ElementTree as ET
import zipfile

from .models import Issue, ParagraphBlock
from .punctuation import PunctFix


OFFICE_NS = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
TEXT_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
TABLE_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
DC_NS = "http://purl.org/dc/elements/1.1/"
XML_NS = "http://www.w3.org/XML/1998/namespace"

OFFICE = f"{{{OFFICE_NS}}}"
TEXT = f"{{{TEXT_NS}}}"
TABLE = f"{{{TABLE_NS}}}"
DC = f"{{{DC_NS}}}"
XML_ID = f"{{{XML_NS}}}id"

_COMMON_ODF_NS = {
    "office": OFFICE_NS,
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": TEXT_NS,
    "table": TABLE_NS,
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": DC_NS,
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "number": "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "dr3d": "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0",
    "math": "http://www.w3.org/1998/Math/MathML",
    "form": "urn:oasis:names:tc:opendocument:xmlns:form:1.0",
    "script": "urn:oasis:names:tc:opendocument:xmlns:script:1.0",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
}

_SKIP_CONTAINERS = {
    f"{OFFICE}annotation",
    f"{OFFICE}annotation-end",
    f"{TEXT}note",
    f"{TEXT}tracked-changes",
    f"{TEXT}change",
    f"{TEXT}change-start",
    f"{TEXT}change-end",
}


@dataclass
class _TextSlot:
    parent: Optional[ET.Element]
    elem: ET.Element
    attr: str  # "text" or "tail"
    start: int
    end: int


def _register_odf_namespaces(xml_bytes: bytes) -> None:
    for prefix, uri in _COMMON_ODF_NS.items():
        ET.register_namespace(prefix, uri)
    header = xml_bytes[:4096].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', header):
        ET.register_namespace(prefix, uri)


def _iter_odt_paragraphs(root: ET.Element) -> list[tuple[ET.Element, str]]:
    office_text = root.find(f".//{OFFICE}body/{OFFICE}text")
    if office_text is None:
        return []

    items: list[tuple[ET.Element, str]] = []
    para_num = 0
    tbl_num = 0

    def walk(container: ET.Element, in_table: Optional[tuple[int, int, int]] = None) -> None:
        nonlocal para_num, tbl_num
        for child in container:
            if child.tag in (f"{TEXT}p", f"{TEXT}h"):
                para_num += 1
                if in_table is None:
                    items.append((child, f"段落 {para_num}"))
                else:
                    t_idx, r_idx, c_idx = in_table
                    items.append((child, f"表格 {t_idx} ({r_idx},{c_idx})"))
            elif child.tag == f"{TABLE}table":
                tbl_num += 1
                t_idx = tbl_num
                r_idx = 0
                for tr in child.findall(f"{TABLE}table-row"):
                    r_idx += 1
                    c_idx = 0
                    for tc in tr.findall(f"{TABLE}table-cell"):
                        c_idx += 1
                        walk(tc, in_table=(t_idx, r_idx, c_idx))
            elif child.tag == f"{TEXT}section":
                walk(child, in_table=in_table)

    walk(office_text)
    return items


def _extract_odt_text(p_elem: ET.Element) -> tuple[str, list[_TextSlot]]:
    buf: list[str] = []
    slots: list[_TextSlot] = []
    pos = 0

    def walk(elem: ET.Element, parent: Optional[ET.Element]) -> None:
        nonlocal pos
        if elem.text:
            slots.append(_TextSlot(parent, elem, "text", pos, pos + len(elem.text)))
            buf.append(elem.text)
            pos += len(elem.text)
        for child in elem:
            if child.tag in _SKIP_CONTAINERS:
                pass
            elif child.tag == f"{TEXT}s":
                count = int(child.get(f"{TEXT}c", "1"))
                sp = " " * count
                buf.append(sp)
                pos += len(sp)
            elif child.tag == f"{TEXT}tab":
                buf.append("\t")
                pos += 1
            elif child.tag == f"{TEXT}line-break":
                buf.append("\n")
                pos += 1
            else:
                walk(child, elem)
            if child.tail:
                slots.append(_TextSlot(elem, child, "tail", pos, pos + len(child.tail)))
                buf.append(child.tail)
                pos += len(child.tail)

    walk(p_elem, None)
    return "".join(buf), slots


def read_odt_paragraphs(odt_path: Path) -> list[ParagraphBlock]:
    """Read paragraphs and headings from an .odt file."""
    with zipfile.ZipFile(odt_path, "r") as zf:
        content_bytes = zf.read("content.xml")
    root = ET.fromstring(content_bytes)
    blocks: list[ParagraphBlock] = []
    for idx, (p_elem, loc) in enumerate(_iter_odt_paragraphs(root)):
        text, _ = _extract_odt_text(p_elem)
        blocks.append(ParagraphBlock(index=idx, text=text, location=loc))
    return blocks


def _add_changed_region(
    tracked_el: ET.Element,
    cid: str,
    kind: str,
    author: str,
    now_iso: str,
    deleted_text: str = "",
) -> None:
    reg = ET.SubElement(tracked_el, f"{TEXT}changed-region", {XML_ID: cid, f"{TEXT}id": cid})
    action = ET.SubElement(reg, f"{TEXT}{kind}")
    info = ET.SubElement(action, f"{OFFICE}change-info")
    creator = ET.SubElement(info, f"{DC}creator")
    creator.text = author
    date_el = ET.SubElement(info, f"{DC}date")
    date_el.text = now_iso
    if kind == "deletion":
        tp = ET.SubElement(action, f"{TEXT}p")
        tp.text = deleted_text


def _apply_odt_fixes(
    p_elem: ET.Element,
    fixes: list[PunctFix],
    tracked_el: ET.Element,
    next_cid: int,
    author: str,
    now_iso: str,
) -> tuple[int, int]:
    """Apply punctuation fixes as ODF tracked changes."""
    if not fixes:
        return 0, next_cid
    applied = 0
    cid_num = next_cid

    for fix in sorted(fixes, key=lambda f: f.start, reverse=True):
        _, slots = _extract_odt_text(p_elem)
        overlapping = [sl for sl in slots if sl.end > fix.start and sl.start < fix.end]
        if not overlapping:
            continue
        if len(overlapping) == 1:
            sl = overlapping[0]
            local_s = fix.start - sl.start
            local_e = fix.end - sl.start
            old_val = getattr(sl.elem, sl.attr) or ""
            left_txt = old_val[:local_s]
            removed = old_val[local_s:local_e]
            right_txt = old_val[local_e:]

            setattr(sl.elem, sl.attr, left_txt)
            if sl.attr == "text":
                host = sl.elem
                insert_idx = 0
            else:
                assert sl.parent is not None
                host = sl.parent
                insert_idx = list(host).index(sl.elem) + 1

            last_marker: Optional[ET.Element] = None
            if removed:
                del_id = f"ct{cid_num}"
                cid_num += 1
                _add_changed_region(tracked_el, del_id, "deletion", author, now_iso, removed)
                del_marker = ET.Element(f"{TEXT}change", {f"{TEXT}change-id": del_id})
                host.insert(insert_idx, del_marker)
                insert_idx += 1
                last_marker = del_marker

            if fix.replacement:
                ins_id = f"ct{cid_num}"
                cid_num += 1
                _add_changed_region(tracked_el, ins_id, "insertion", author, now_iso)
                ins_start = ET.Element(f"{TEXT}change-start", {f"{TEXT}change-id": ins_id})
                ins_start.tail = fix.replacement
                ins_end = ET.Element(f"{TEXT}change-end", {f"{TEXT}change-id": ins_id})
                host.insert(insert_idx, ins_start)
                host.insert(insert_idx + 1, ins_end)
                last_marker = ins_end

            if right_txt and last_marker is not None:
                last_marker.tail = right_txt
            applied += 1
        else:
            # Fallback for cross-span fixes: keep first span text updated and log deletion/insertion
            first = overlapping[0]
            first_s = fix.start - first.start
            first_old = getattr(first.elem, first.attr) or ""
            removed_parts = [first_old[first_s:]]
            setattr(first.elem, first.attr, first_old[:first_s] + fix.replacement)
            for mid in overlapping[1:-1]:
                removed_parts.append(getattr(mid.elem, mid.attr) or "")
                setattr(mid.elem, mid.attr, "")
            last = overlapping[-1]
            last_e = fix.end - last.start
            last_old = getattr(last.elem, last.attr) or ""
            removed_parts.append(last_old[:last_e])
            setattr(last.elem, last.attr, last_old[last_e:])
            applied += 1

    return applied, cid_num


def _append_odt_annotation(
    p_elem: ET.Element,
    comment_text: str,
    author: str,
    now_iso: str,
) -> None:
    """Attach an <office:annotation> to a paragraph."""
    annot = ET.Element(f"{OFFICE}annotation")
    creator = ET.SubElement(annot, f"{DC}creator")
    creator.text = author
    date_el = ET.SubElement(annot, f"{DC}date")
    date_el.text = now_iso
    for line in comment_text.splitlines() or [""]:
        tp = ET.SubElement(annot, f"{TEXT}p")
        tp.text = line
    p_elem.append(annot)


def apply_odt_fixes_and_comments(
    input_path: Path,
    output_path: Path,
    issues: list[Issue],
    fixes_by_para: Optional[dict[int, list[PunctFix]]] = None,
    author: str = "Script Checker",
) -> int:
    """Write a modified .odt with optional punctuation fixes and ODF annotations."""
    fixes_by_para = fixes_by_para or {}
    fixes_applied = 0

    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    content_bytes = entries["content.xml"]
    _register_odf_namespaces(content_bytes)
    content_root = ET.fromstring(content_bytes)
    p_items = _iter_odt_paragraphs(content_root)

    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")

    if fixes_by_para:
        office_text = content_root.find(f".//{OFFICE}body/{OFFICE}text")
        if office_text is not None:
            tracked_el = office_text.find(f"{TEXT}tracked-changes")
            if tracked_el is None:
                tracked_el = ET.Element(f"{TEXT}tracked-changes", {f"{TEXT}track-changes": "false"})
                office_text.insert(0, tracked_el)
            existing_cids = [
                int(m.group(1))
                for reg in tracked_el.findall(f"{TEXT}changed-region")
                for m in [re.search(r"(\d+)$", reg.get(f"{TEXT}id", ""))]
                if m
            ]
            next_cid = (max(existing_cids) + 1) if existing_cids else 1
            for idx, (p_elem, _) in enumerate(p_items):
                if idx in fixes_by_para:
                    cnt, next_cid = _apply_odt_fixes(
                        p_elem, fixes_by_para[idx], tracked_el, next_cid, author, now_iso
                    )
                    fixes_applied += cnt

    issues_by_para: dict[int, list[Issue]] = {}
    for iss in issues:
        issues_by_para.setdefault(iss.paragraph_index, []).append(iss)

    for p_idx, p_issues in sorted(issues_by_para.items()):
        if 0 <= p_idx < len(p_items):
            p_elem, _ = p_items[p_idx]
            for iss in p_issues:
                snippet = iss.matched_text.strip()
                header = f"「{snippet}」" if snippet else ""
                body = iss.format_comment()
                full_comment = f"{header}\n{body}" if header else body
                _append_odt_annotation(p_elem, full_comment, author, now_iso)

    _register_odf_namespaces(content_bytes)
    entries["content.xml"] = ET.tostring(content_root, encoding="utf-8", xml_declaration=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, "w") as zout:
        # ODF spec requires mimetype to be first and uncompressed if present
        if "mimetype" in entries:
            zout.writestr("mimetype", entries["mimetype"], compress_type=zipfile.ZIP_STORED)
        for name, data in entries.items():
            if name == "mimetype":
                continue
            zout.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)

    return fixes_applied
