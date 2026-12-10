"""DOCX reader, punctuation fixer, and OOXML comment writer."""

from __future__ import annotations

import copy
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
import re
from typing import Optional
import xml.etree.ElementTree as ET
import zipfile

from .models import Issue, ParagraphBlock
from .punctuation import PunctFix


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"

W = f"{{{W_NS}}}"
XML_SPACE = f"{{{XML_NS}}}space"

_COMMON_OOXML_NS = {
    "w": W_NS,
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
}


@dataclass
class _Piece:
    """A piece of paragraph text backed by an XML element inside a paragraph."""

    parent: ET.Element
    run: ET.Element
    elem: ET.Element
    kind: str  # "t" | "tab" | "br"
    start: int
    end: int
    text: str
    anchor_parent: ET.Element
    anchor_elem: ET.Element


def _extract_root_xmlns(xml_bytes: bytes) -> dict[str, str]:
    """Capture all xmlns:prefix declarations from the root element so mc:Ignorable stays valid."""
    head = xml_bytes[:8192].decode("utf-8", errors="ignore")
    m_root = re.search(r"<[A-Za-z0-9_.:-]+\b([^>]*)>", head, re.DOTALL)
    if not m_root:
        return {}
    return dict(re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', m_root.group(1)))


def _serialize_ooxml(root: ET.Element, root_xmlns: Optional[dict[str, str]] = None) -> bytes:
    """Serialize OOXML with standalone='yes' and preserved root xmlns:* declarations."""
    body = ET.tostring(root, encoding="unicode")
    if root_xmlns:
        m_open = re.match(r"^(<[A-Za-z0-9_.:-]+)([^>]*)(/?>)", body, re.DOTALL)
        if m_open:
            attrs = m_open.group(2)
            missing = [
                f' xmlns:{prefix}="{uri}"'
                for prefix, uri in root_xmlns.items()
                if f"xmlns:{prefix}=" not in attrs
            ]
            if missing:
                body = f"{m_open.group(1)}{attrs}{''.join(missing)}{m_open.group(3)}{body[m_open.end():]}"
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body).encode("utf-8")


def _register_namespaces_from_bytes(xml_bytes: bytes, default_ns: Optional[str] = None) -> None:
    for prefix, uri in _COMMON_OOXML_NS.items():
        ET.register_namespace(prefix, uri)
    header = xml_bytes[:8192].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', header):
        ET.register_namespace(prefix, uri)
    if default_ns is not None:
        ET.register_namespace("", default_ns)


def _iter_body_paragraphs(root: ET.Element) -> list[tuple[ET.Element, str]]:
    """Collect paragraphs in body order, including table cells, with human locations."""
    body = root.find(f"{W}body")
    if body is None:
        return []

    items: list[tuple[ET.Element, str]] = []
    para_num = 0
    tbl_num = 0

    def walk_container(container: ET.Element, in_table: Optional[tuple[int, int, int]] = None) -> None:
        nonlocal para_num, tbl_num
        for child in container:
            if child.tag == f"{W}p":
                para_num += 1
                if in_table is None:
                    items.append((child, f"段落 {para_num}"))
                else:
                    t_idx, r_idx, c_idx = in_table
                    items.append((child, f"表格 {t_idx} ({r_idx},{c_idx})"))
            elif child.tag == f"{W}tbl":
                tbl_num += 1
                t_idx = tbl_num
                r_idx = 0
                for tr in child.findall(f"{W}tr"):
                    r_idx += 1
                    c_idx = 0
                    for tc in tr.findall(f"{W}tc"):
                        c_idx += 1
                        walk_container(tc, in_table=(t_idx, r_idx, c_idx))

    walk_container(body)
    return items


def _collect_pieces(p_elem: ET.Element) -> tuple[str, list[_Piece]]:
    """Extract effective text and run pieces from a <w:p> element."""
    pieces: list[_Piece] = []
    buf: list[str] = []
    pos = 0

    def walk_run_container(
        container: ET.Element,
        anchor_parent: Optional[ET.Element] = None,
        anchor_elem: Optional[ET.Element] = None,
    ) -> None:
        nonlocal pos
        for child in container:
            tag = child.tag
            ap = anchor_parent if anchor_parent is not None else container
            ae = anchor_elem if anchor_elem is not None else child
            if tag == f"{W}r":
                for sub in child:
                    if sub.tag == f"{W}t":
                        txt = sub.text or ""
                        if txt:
                            pieces.append(_Piece(container, child, sub, "t", pos, pos + len(txt), txt, ap, ae))
                            buf.append(txt)
                            pos += len(txt)
                    elif sub.tag == f"{W}tab":
                        pieces.append(_Piece(container, child, sub, "tab", pos, pos + 1, "\t", ap, ae))
                        buf.append("\t")
                        pos += 1
                    elif sub.tag in (f"{W}br", f"{W}cr"):
                        pieces.append(_Piece(container, child, sub, "br", pos, pos + 1, "\n", ap, ae))
                        buf.append("\n")
                        pos += 1
            elif tag in (f"{W}ins", f"{W}hyperlink", f"{W}smartTag"):
                # Anchor comments around the wrapper inside <w:p> so markers never sit inside <w:hyperlink>/<w:ins>
                walk_run_container(child, anchor_parent=ap, anchor_elem=ae)
            elif tag == f"{W}sdt":
                sdt_content = child.find(f"{W}sdtContent")
                if sdt_content is not None:
                    walk_run_container(sdt_content, anchor_parent=ap, anchor_elem=ae)
            # Ignore <w:del>, <w:pPr>, comment markers, bookmarks, etc.

    walk_run_container(p_elem)
    return "".join(buf), pieces


def read_docx_paragraphs(docx_path: Path) -> list[ParagraphBlock]:
    """Read paragraphs from a .docx file."""
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_bytes = zf.read("word/document.xml")
    root = ET.fromstring(doc_bytes)
    blocks: list[ParagraphBlock] = []
    for idx, (p_elem, loc) in enumerate(_iter_body_paragraphs(root)):
        text, _ = _collect_pieces(p_elem)
        blocks.append(ParagraphBlock(index=idx, text=text, location=loc))
    return blocks


def _set_t_text(t_elem: ET.Element, text: str) -> None:
    t_elem.text = text
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t_elem.set(XML_SPACE, "preserve")
    elif XML_SPACE in t_elem.attrib:
        del t_elem.attrib[XML_SPACE]


def _make_del_elem(
    rev_id: int,
    author: str,
    now_iso: str,
    removed_text: str,
    rpr_template: Optional[ET.Element],
) -> ET.Element:
    del_el = ET.Element(
        f"{W}del",
        {f"{W}id": str(rev_id), f"{W}author": author, f"{W}date": now_iso},
    )
    dr = ET.SubElement(del_el, f"{W}r")
    if rpr_template is not None:
        dr.append(copy.deepcopy(rpr_template))
    dt = ET.SubElement(dr, f"{W}delText")
    _set_t_text(dt, removed_text)
    return del_el


def _make_ins_elem(
    rev_id: int,
    author: str,
    now_iso: str,
    added_text: str,
    rpr_template: Optional[ET.Element],
) -> ET.Element:
    ins_el = ET.Element(
        f"{W}ins",
        {f"{W}id": str(rev_id), f"{W}author": author, f"{W}date": now_iso},
    )
    ir = ET.SubElement(ins_el, f"{W}r")
    if rpr_template is not None:
        ir.append(copy.deepcopy(rpr_template))
    it = ET.SubElement(ir, f"{W}t")
    _set_t_text(it, added_text)
    return ins_el


def _isolate_t_piece_in_run(pc: _Piece) -> _Piece:
    """If pc.run has multiple content children (e.g. <w:br/> + <w:t>), split pc.run so pc.elem is alone."""
    non_rpr = [c for c in pc.run if c.tag != f"{W}rPr"]
    if len(non_rpr) <= 1:
        return pc

    rpr_template = pc.run.find(f"{W}rPr")
    t_idx = non_rpr.index(pc.elem)
    before_nodes = non_rpr[:t_idx]
    after_nodes = non_rpr[t_idx + 1 :]

    for node in [pc.elem, *after_nodes]:
        pc.run.remove(node)

    siblings = list(pc.parent)
    insert_idx = siblings.index(pc.run) + (1 if before_nodes else 0)
    if not before_nodes:
        pc.parent.remove(pc.run)

    mid_run = ET.Element(f"{W}r")
    if rpr_template is not None:
        mid_run.append(copy.deepcopy(rpr_template))
    mid_run.append(pc.elem)
    pc.parent.insert(insert_idx, mid_run)
    insert_idx += 1

    if after_nodes:
        after_run = ET.Element(f"{W}r")
        if rpr_template is not None:
            after_run.append(copy.deepcopy(rpr_template))
        for node in after_nodes:
            after_run.append(node)
        pc.parent.insert(insert_idx, after_run)

    return _Piece(
        pc.parent,
        mid_run,
        pc.elem,
        pc.kind,
        pc.start,
        pc.end,
        pc.text,
        pc.anchor_parent,
        pc.anchor_elem,
    )


def _apply_fixes_to_paragraph(
    p_elem: ET.Element,
    fixes: list[PunctFix],
    next_rev_id: int,
    author: str,
    now_iso: str,
) -> tuple[int, int]:
    """Apply character-level punctuation fixes as OOXML Track Changes (<w:del>/<w:ins>)."""
    if not fixes:
        return 0, next_rev_id
    applied = 0
    rev_id = next_rev_id

    # Apply right-to-left and refresh pieces each step so shared/split runs stay valid
    for fix in sorted(fixes, key=lambda f: f.start, reverse=True):
        _, pieces = _collect_pieces(p_elem)
        overlapping = [
            pc for pc in pieces
            if pc.kind == "t" and pc.end > fix.start and pc.start < fix.end and pc.parent.tag != f"{W}ins"
        ]
        if not overlapping:
            continue
        if len(overlapping) == 1:
            pc = _isolate_t_piece_in_run(overlapping[0])
            local_s = fix.start - pc.start
            local_e = fix.end - pc.start
            old_txt = pc.elem.text or ""
            left_txt = old_txt[:local_s]
            removed = old_txt[local_s:local_e]
            right_txt = old_txt[local_e:]
            rpr_template = pc.run.find(f"{W}rPr")

            parent = pc.parent
            siblings = list(parent)
            run_idx = siblings.index(pc.run)
            insert_pos = run_idx + 1

            if left_txt:
                _set_t_text(pc.elem, left_txt)
            else:
                parent.remove(pc.run)
                insert_pos = run_idx

            if removed:
                del_el = _make_del_elem(rev_id, author, now_iso, removed, rpr_template)
                rev_id += 1
                parent.insert(insert_pos, del_el)
                insert_pos += 1

            if fix.replacement:
                ins_el = _make_ins_elem(rev_id, author, now_iso, fix.replacement, rpr_template)
                rev_id += 1
                parent.insert(insert_pos, ins_el)
                insert_pos += 1

            if right_txt:
                right_run = ET.Element(f"{W}r")
                if rpr_template is not None:
                    right_run.append(copy.deepcopy(rpr_template))
                rt = ET.SubElement(right_run, f"{W}t")
                _set_t_text(rt, right_txt)
                parent.insert(insert_pos, right_run)

            applied += 1
        else:
            isolated = [_isolate_t_piece_in_run(pc) for pc in overlapping]
            first = isolated[0]
            first_local_s = fix.start - first.start
            first_old = first.elem.text or ""
            removed_parts = [first_old[first_local_s:]]
            rpr_template = first.run.find(f"{W}rPr")

            first_parent = first.parent
            first_idx = list(first_parent).index(first.run)
            if first_old[:first_local_s]:
                _set_t_text(first.elem, first_old[:first_local_s])
                insert_pos = first_idx + 1
            else:
                first_parent.remove(first.run)
                insert_pos = first_idx

            for mid in isolated[1:-1]:
                removed_parts.append(mid.elem.text or "")
                mid.parent.remove(mid.run)

            last = isolated[-1]
            last_local_e = fix.end - last.start
            last_old = last.elem.text or ""
            removed_parts.append(last_old[:last_local_e])
            if last_old[last_local_e:]:
                _set_t_text(last.elem, last_old[last_local_e:])
            else:
                last.parent.remove(last.run)

            removed_all = "".join(removed_parts)
            if removed_all:
                del_el = _make_del_elem(rev_id, author, now_iso, removed_all, rpr_template)
                rev_id += 1
                first_parent.insert(insert_pos, del_el)
                insert_pos += 1
            if fix.replacement:
                ins_el = _make_ins_elem(rev_id, author, now_iso, fix.replacement, rpr_template)
                rev_id += 1
                first_parent.insert(insert_pos, ins_el)

            applied += 1

    return applied, rev_id


def _split_piece_at_offsets(p_elem: ET.Element, split_offsets: set[int]) -> list[_Piece]:
    """Split <w:r> elements at exact character offsets so comment boundaries sit between runs."""
    _, pieces = _collect_pieces(p_elem)
    if not split_offsets or not pieces:
        return pieces

    # Only split <w:t> pieces that are the sole content child (plus optional rPr) of <w:r>
    for offset in sorted(split_offsets, reverse=True):
        for pc in pieces:
            if pc.kind != "t" or pc.parent.tag == f"{W}ins":
                continue
            if pc.start < offset < pc.end:
                # Verify run only has rPr and this single w:t
                non_rpr = [c for c in pc.run if c.tag != f"{W}rPr"]
                if len(non_rpr) != 1 or non_rpr[0] is not pc.elem:
                    continue
                local_idx = offset - pc.start
                txt = pc.elem.text or ""
                left_txt = txt[:local_idx]
                right_txt = txt[local_idx:]

                _set_t_text(pc.elem, left_txt)
                new_run = copy.deepcopy(pc.run)
                new_t = new_run.find(f"{W}t")
                if new_t is not None:
                    _set_t_text(new_t, right_txt)

                siblings = list(pc.parent)
                run_idx = siblings.index(pc.run)
                pc.parent.insert(run_idx + 1, new_run)
                break
        _, pieces = _collect_pieces(p_elem)
    return pieces


def _insert_comment_markers(
    p_elem: ET.Element,
    para_issues: list[Issue],
    start_comment_id: int,
    has_comment_ref_style: bool = True,
) -> list[tuple[int, str]]:
    """Anchor commentRangeStart/End/Reference in <w:p> and return [(id, comment_text)]."""
    if not para_issues:
        return []

    split_offsets: set[int] = set()
    for iss in para_issues:
        if iss.start < iss.end:
            split_offsets.add(iss.start)
            split_offsets.add(iss.end)

    pieces = _split_piece_at_offsets(p_elem, split_offsets)
    created: list[tuple[int, str]] = []
    cid = start_comment_id

    for iss in para_issues:
        comment_id = cid
        cid += 1
        created.append((comment_id, iss.format_comment()))

        # Find first and last pieces intersecting [iss.start, iss.end)
        target_pieces = [
            pc for pc in pieces if pc.end > iss.start and pc.start < max(iss.end, iss.start + 1)
        ]

        start_marker = ET.Element(f"{W}commentRangeStart", {f"{W}id": str(comment_id)})
        end_marker = ET.Element(f"{W}commentRangeEnd", {f"{W}id": str(comment_id)})
        ref_run = ET.Element(f"{W}r")
        if has_comment_ref_style:
            rpr = ET.SubElement(ref_run, f"{W}rPr")
            ET.SubElement(rpr, f"{W}rStyle", {f"{W}val": "CommentReference"})
        ET.SubElement(ref_run, f"{W}commentReference", {f"{W}id": str(comment_id)})

        if target_pieces:
            first_pc = target_pieces[0]
            last_pc = target_pieces[-1]

            p_children = list(first_pc.anchor_parent)
            first_idx = p_children.index(first_pc.anchor_elem)
            first_pc.anchor_parent.insert(first_idx, start_marker)

            p_children_after = list(last_pc.anchor_parent)
            last_idx = p_children_after.index(last_pc.anchor_elem)
            last_pc.anchor_parent.insert(last_idx + 1, end_marker)
            last_pc.anchor_parent.insert(last_idx + 2, ref_run)
        else:
            p_elem.append(start_marker)
            p_elem.append(end_marker)
            p_elem.append(ref_run)

    return created


def apply_docx_fixes_and_comments(
    input_path: Path,
    output_path: Path,
    issues: list[Issue],
    fixes_by_para: Optional[dict[int, list[PunctFix]]] = None,
    author: str = "Script Checker",
) -> int:
    """Write a modified .docx with optional punctuation fixes and LibreOffice/Word comments."""
    fixes_by_para = fixes_by_para or {}
    fixes_applied = 0

    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    doc_bytes = entries["word/document.xml"]
    doc_xmlns = _extract_root_xmlns(doc_bytes)
    _register_namespaces_from_bytes(doc_bytes)
    doc_root = ET.fromstring(doc_bytes)
    p_items = _iter_body_paragraphs(doc_root)

    styles_bytes = entries.get("word/styles.xml", b"")
    has_comment_ref_style = b'styleId="CommentReference"' in styles_bytes or b"styleId='CommentReference'" in styles_bytes

    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    # Gather all existing w:id values across revisions and comments to avoid ID collisions in MS Word
    all_existing_ids: list[int] = []
    for tag in (f"{W}del", f"{W}ins", f"{W}commentRangeStart", f"{W}commentRangeEnd", f"{W}commentReference"):
        for el in doc_root.findall(f".//{tag}"):
            raw_id = el.get(f"{W}id") or ""
            if raw_id.isdigit():
                all_existing_ids.append(int(raw_id))

    # 1. Apply fixes as Track Changes if provided
    if fixes_by_para:
        next_rev_id = (max(all_existing_ids) + 1) if all_existing_ids else 1000
        for idx, (p_elem, _) in enumerate(p_items):
            if idx in fixes_by_para:
                count, next_rev_id = _apply_fixes_to_paragraph(
                    p_elem, fixes_by_para[idx], next_rev_id, author, now_iso
                )
                fixes_applied += count
        all_existing_ids.append(next_rev_id - 1)

    # 2. Load or initialize word/comments.xml
    comments_xmlns: Optional[dict[str, str]] = None
    if "word/comments.xml" in entries:
        comments_bytes = entries["word/comments.xml"]
        comments_xmlns = _extract_root_xmlns(comments_bytes)
        _register_namespaces_from_bytes(comments_bytes)
        comments_root = ET.fromstring(comments_bytes)
    else:
        comments_root = ET.Element(f"{W}comments")

    for c in comments_root.findall(f"{W}comment"):
        raw_id = c.get(f"{W}id") or ""
        if raw_id.isdigit():
            all_existing_ids.append(int(raw_id))
    next_id = (max(all_existing_ids) + 1) if all_existing_ids else 1

    # 3. Group issues by paragraph and insert comment markers
    issues_by_para: dict[int, list[Issue]] = {}
    for iss in issues:
        issues_by_para.setdefault(iss.paragraph_index, []).append(iss)

    new_comments: list[tuple[int, str]] = []
    for p_idx, p_issues in sorted(issues_by_para.items()):
        if 0 <= p_idx < len(p_items):
            p_elem, _ = p_items[p_idx]
            created = _insert_comment_markers(
                p_elem, p_issues, next_id, has_comment_ref_style=has_comment_ref_style
            )
            if created:
                new_comments.extend(created)
                next_id = created[-1][0] + 1

    for cid, c_text in new_comments:
        c_elem = ET.SubElement(
            comments_root,
            f"{W}comment",
            {
                f"{W}id": str(cid),
                f"{W}author": author,
                f"{W}date": now_iso,
                f"{W}initials": "SC",
            },
        )
        for line in c_text.splitlines() or [""]:
            cp = ET.SubElement(c_elem, f"{W}p")
            cr = ET.SubElement(cp, f"{W}r")
            ct = ET.SubElement(cr, f"{W}t")
            _set_t_text(ct, line)

    # Serialize word/document.xml and word/comments.xml with preserved root xmlns declarations
    _register_namespaces_from_bytes(doc_bytes)
    entries["word/document.xml"] = _serialize_ooxml(doc_root, doc_xmlns)

    if new_comments or "word/comments.xml" in entries:
        if "word/comments.xml" in entries:
            _register_namespaces_from_bytes(entries["word/comments.xml"])
        else:
            _register_namespaces_from_bytes(doc_bytes)
        entries["word/comments.xml"] = _serialize_ooxml(comments_root, comments_xmlns)

        # Ensure relationship in word/_rels/document.xml.rels
        rels_path = "word/_rels/document.xml.rels"
        if rels_path in entries:
            rels_bytes = entries[rels_path]
            ET.register_namespace("", REL_NS)
            rels_root = ET.fromstring(rels_bytes)
            has_comments_rel = any(
                rel.get("Type") == COMMENTS_REL_TYPE
                for rel in rels_root.findall(f"{{{REL_NS}}}Relationship")
            )
            if not has_comments_rel:
                used_rids = {
                    rel.get("Id", "")
                    for rel in rels_root.findall(f"{{{REL_NS}}}Relationship")
                }
                rid_num = 1
                while f"rId{rid_num}" in used_rids:
                    rid_num += 1
                ET.SubElement(
                    rels_root,
                    f"{{{REL_NS}}}Relationship",
                    {
                        "Id": f"rId{rid_num}",
                        "Type": COMMENTS_REL_TYPE,
                        "Target": "comments.xml",
                    },
                )
                entries[rels_path] = _serialize_ooxml(rels_root)

        # Ensure Override in [Content_Types].xml
        ct_path = "[Content_Types].xml"
        if ct_path in entries:
            ET.register_namespace("", CT_NS)
            ct_root = ET.fromstring(entries[ct_path])
            has_override = any(
                ov.get("PartName") == "/word/comments.xml"
                for ov in ct_root.findall(f"{{{CT_NS}}}Override")
            )
            if not has_override:
                ET.SubElement(
                    ct_root,
                    f"{{{CT_NS}}}Override",
                    {
                        "PartName": "/word/comments.xml",
                        "ContentType": COMMENTS_CT,
                    },
                )
                entries[ct_path] = _serialize_ooxml(ct_root)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    return fixes_applied
