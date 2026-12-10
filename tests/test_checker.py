"""Unit and integration tests for church script checker."""

from __future__ import annotations

import contextlib
import io
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from checker.cantonese import CantoneseChecker
from checker.docx_io import W, read_docx_paragraphs
from checker.models import ParagraphBlock
from checker.odt_io import OFFICE, TEXT, read_odt_paragraphs
from checker.punctuation import check_punctuation
from checker.rcuv import RcuvClient, check_verses, find_citations, parse_hkbs_chapter_html
from script_check import main as cli_main, process_file


def _build_minimal_docx(path: Path, body_xml: str) -> None:
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    doc_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"""
    doc_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    {body_xml}
    <w:sectPr/>
  </w:body>
</w:document>"""
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/_rels/document.xml.rels", doc_rels)
        zf.writestr("word/document.xml", doc_xml)


def _build_minimal_odt(path: Path, body_xml: str) -> None:
    manifest = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>"""
    content_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:dc="http://purl.org/dc/elements/1.1/"
  office:version="1.2">
  <office:body>
    <office:text>
      {body_xml}
    </office:text>
  </office:body>
</office:document-content>"""
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.text", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/manifest.xml", manifest, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("content.xml", content_xml, compress_type=zipfile.ZIP_DEFLATED)


class TestPunctuation(unittest.TestCase):
    def test_detects_and_protects_citations(self) -> None:
        blocks = [
            ParagraphBlock(0, '耶穌說:"你們要彼此相愛," 約 3:16 寫得好清楚!', "段落 1"),
            ParagraphBlock(1, "時間係 10:30，詳情看 https://rcuv.hkbs.org.hk/。", "段落 2"),
            ParagraphBlock(2, "這個地方(真係好靚) ，我好鍾意.", "段落 3"),
            ParagraphBlock(3, "純英文 (Hello, world!) 應該唔會誤報。", "段落 4"),
            ParagraphBlock(4, "1. 宣召：主日崇拜開始。", "表格 1 (3,1)"),
        ]
        issues, fixes = check_punctuation(blocks)
        p0_issues = [i for i in issues if i.paragraph_index == 0]
        self.assertTrue(any(i.matched_text == ":" for i in p0_issues))
        self.assertTrue(any(i.matched_text == "!" for i in p0_issues))
        # 約 3:16 colon should NOT be flagged
        self.assertFalse(any(i.start <= blocks[0].text.index("3:16") + 1 < i.end for i in p0_issues))

        # Paragraph 2 (index 1) has only valid punctuation + time + URL
        p1_issues = [i for i in issues if i.paragraph_index == 1]
        self.assertEqual(p1_issues, [])

        # Paragraph 3 has parens, extra space before comma, half-width period
        self.assertIn(2, fixes)
        self.assertTrue(any(f.replacement == "。" for f in fixes[2]))

        # Paragraph 4 pure English parenthetical should not trigger
        p3_issues = [i for i in issues if i.paragraph_index == 3]
        self.assertEqual(p3_issues, [])

        # Numbered list prefix "1. 宣召" should not trigger
        p4_issues = [i for i in issues if i.paragraph_index == 4]
        self.assertEqual(p4_issues, [])


class TestCantonese(unittest.TestCase):
    def test_catches_typos_and_respects_whitelists(self) -> None:
        checker = CantoneseChecker()
        blocks = [
            ParagraphBlock(0, "佢地去左教會，搵唔到我既聖經，買左啲野，甘樣做唔系幾好，果個人呢d問題要傾計，我好中意佢，咁寫唔岩。", "段落 1"),
            ParagraphBlock(1, "既然如此，我們左右看看野外風景，甘心接受訓練，如果黎明來到，比較一下關係吧，腓立比教會當中意義深遠。", "段落 2"),
        ]
        issues0 = checker.check_paragraph(blocks[0])
        matched = [i.matched_text for i in issues0]
        for expected in ("佢地", "去左", "既", "啲野", "甘樣", "果個", "呢d", "傾計", "中意", "唔岩"):
            self.assertIn(expected, matched)
        ngaam = next(i for i in issues0 if i.matched_text == "唔岩")
        self.assertEqual(ngaam.suggestion, "唔啱")
        self.assertTrue(any("系" in m for m in matched))

        issues1 = checker.check_paragraph(blocks[1])
        self.assertEqual(issues1, [], f"Unexpected false positives: {issues1}")


class TestRcuv(unittest.TestCase):
    def test_html_parser_and_citation_matching(self) -> None:
        sample_html = (
            "<h3>耶穌和尼哥德慕談重生</h3>"
            '<p><b>16</b><span>「神愛世人，甚至將他獨一的兒子賜給他們，'
            '叫一切信他的人不致滅亡<sup title="註釋"></sup>，反得永生。</span>'
            '<b>17</b><span>因為神差他的兒子到世上來，<i>不是要定世人的罪</i>，乃是要叫世人因他得救。」</span></p>'
        )
        verses = parse_hkbs_chapter_html(sample_html)
        self.assertEqual(
            verses[16],
            "「神愛世人，甚至將他獨一的兒子賜給他們，叫一切信他的人不致滅亡，反得永生。",
        )

        # Poetry formatting (e.g. Psalms) splits one verse across multiple <p class="p1/p2"><span>
        psalm_html = (
            "<h6>大衛的詩。</h6><h3>耶和華是我牧者</h3>"
            '<p class="p1"><b>1</b><span>耶和華是我的牧者，</span></p>'
            '<p class="p2"><span>我必不致缺乏。</span></p>'
            '<p class="p1"><b>4</b><span>我雖然行過死蔭的幽谷，</span></p>'
            '<p class="p2"><span>也不怕遭害，</span></p>'
            '<p class="p2"><span>因為你與我同在；</span></p>'
            '<p class="p2"><span>你的杖、你的竿，都安慰我。</span></p>'
        )
        psalm_verses = parse_hkbs_chapter_html(psalm_html)
        self.assertEqual(psalm_verses[1], "耶和華是我的牧者，我必不致缺乏。")
        self.assertEqual(
            psalm_verses[4],
            "我雖然行過死蔭的幽谷，也不怕遭害，因為你與我同在；你的杖、你的竿，都安慰我。",
        )

        cits = find_citations(
            "經文約翰福音三章十六節，另外大約 3:15 分出發，再睇創1:1、約三16、詩廿三1-2、林前十三4-7、約一14 同 約一 4:8，還有傳道書3:2,8、以賽亞書43：2-3上。"
        )
        self.assertEqual(
            [(c.book.code, c.verse_range.start_chapter, c.verse_range.start_verse, c.verse_range.end_verse, c.verse_range.verse_list, c.verse_range.half_suffix) for c in cits],
            [
                ("JHN", 3, 16, 16, None, None),
                ("GEN", 1, 1, 1, None, None),
                ("JHN", 3, 16, 16, None, None),
                ("PSA", 23, 1, 2, None, None),
                ("1CO", 13, 4, 7, None, None),
                ("JHN", 1, 14, 14, None, None),
                ("1JN", 4, 8, 8, None, None),
                ("ECC", 3, 2, 8, (2, 8), None),
                ("ISA", 43, 2, 3, None, "上"),
            ],
        )

    def test_verse_comparison_with_cache(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cache_dir = Path(tmp)
            ver_dir = cache_dir / "RCUV1"
            ver_dir.mkdir(parents=True)
            (ver_dir / "JHN_3.json").write_text(
                json.dumps(
                    {
                        "16": "「神愛世人，甚至將他獨一的兒子賜給他們，叫一切信他的人不致滅亡，反得永生。",
                        "17": "因為神差他的兒子到世上來，不是要定世人的罪，乃是要叫世人因他得救。」",
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            client = RcuvClient(version="RCUV1", cache_dir=cache_dir, offline=True)
            blocks = [
                # Exact match
                ParagraphBlock(0, "約 3:16：「神愛世人，甚至將他獨一的兒子賜給他們，叫一切信他的人不致滅亡，反得永生。」", "段落 1"),
                # Old CUV wording mismatch
                ParagraphBlock(1, "約 3:16：「神愛世人，甚至將他的獨生子賜給他們，叫一切信他的，不至滅亡，反得永生。」", "段落 2"),
                # Ellipsis range match
                ParagraphBlock(2, "「神愛世人……叫一切信他的人不致滅亡……乃是要叫世人因他得救。」（約 3:16-17）", "段落 3"),
                # Non-existent verse
                ParagraphBlock(3, "請睇約 3:99。", "段落 4"),
                # Citation without inline quote (triggers assist reference comment in assist mode)
                ParagraphBlock(4, "大家可以睇約三16，講到神好愛世人。", "段落 5"),
                # Citation on one paragraph, unquoted exact verse on next paragraph + commentary after
                ParagraphBlock(5, "約翰福音 3:16-17", "表格 1 (2,2)"),
                ParagraphBlock(6, "「神愛世人，甚至將他獨一的兒子賜給他們，叫一切信他的人不致滅亡，反得永生。", "表格 1 (2,2)"),
                ParagraphBlock(7, "因為神差他的兒子到世上來，不是要定世人的罪，乃是要叫世人因他得救。」", "表格 1 (2,2)"),
                ParagraphBlock(8, "這段經文好重要，大家要記住。", "表格 1 (2,2)"),
            ]
            issues_strict, count = check_verses(blocks, client, verse_mode="strict")
            self.assertEqual(count, 6)
            self.assertEqual(len(issues_strict), 2)
            self.assertEqual(issues_strict[0].paragraph_index, 1)
            self.assertIn("不符", issues_strict[0].message)
            self.assertEqual(issues_strict[1].paragraph_index, 3)
            self.assertIn("沒有第 99 節", issues_strict[1].message)

            issues_assist, _ = check_verses(blocks, client, verse_mode="assist")
            self.assertEqual(len(issues_assist), 3)
            self.assertEqual(issues_assist[2].paragraph_index, 4)
            self.assertEqual(issues_assist[2].severity, "info")
            self.assertIn("【經文對照】", issues_assist[2].format_comment())
            self.assertIn("獨一的兒子", issues_assist[2].message)


class TestDocxAndOdtIntegration(unittest.TestCase):
    def test_docx_and_odt_roundtrip_and_libreoffice(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            cache_dir = tmp_dir / "cache"
            ver_dir = cache_dir / "RCUV1"
            ver_dir.mkdir(parents=True)
            (ver_dir / "JHN_3.json").write_text(
                json.dumps(
                    {"16": "「神愛世人，甚至將他獨一的兒子賜給他們，叫一切信他的人不致滅亡，反得永生。"},
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            # Build DOCX with bold formatting + shared run (<w:br/> + multiple <w:t>) + table
            docx_in = tmp_dir / "sample.docx"
            docx_out = tmp_dir / "sample-approved.docx"
            _build_minimal_docx(
                docx_in,
                """
                <w:p>
                  <w:r><w:rPr><w:b/></w:rPr><w:t>旁白:</w:t></w:r>
                  <w:r><w:t>佢地真係好開心, 去左教會!</w:t></w:r>
                </w:p>
                <w:p>
                  <w:r><w:t>甲:你好</w:t><w:br/><w:t>, 好開心!</w:t></w:r>
                </w:p>
                <w:tbl>
                  <w:tr><w:tc>
                    <w:p><w:r><w:t>約 3:16：「神愛世人，甚至將他的獨生子賜給他們，叫一切信他的，不至滅亡，反得永生。」</w:t></w:r></w:p>
                  </w:tc></w:tr>
                </w:tbl>
                """,
            )
            rep_docx = process_file(
                input_path=docx_in,
                output_path=docx_out,
                cantonese_checker=CantoneseChecker(),
                rcuv_client=RcuvClient(version="RCUV1", cache_dir=cache_dir, offline=True),
                check_punct=True,
                fix_punctuation=True,
                author="Test Reviewer",
            )
            self.assertEqual(rep_docx.punctuation_fixed_count, 6)
            self.assertEqual(rep_docx.cantonese_fixed_count, 2)
            fixed_paras = read_docx_paragraphs(docx_out)
            self.assertEqual(fixed_paras[0].text, "旁白：佢哋真係好開心，去咗教會！")
            self.assertEqual(fixed_paras[1].text, "甲：你好\n，好開心！")

            with zipfile.ZipFile(docx_out, "r") as zf:
                self.assertIn("word/comments.xml", zf.namelist())
                comments_root = ET.fromstring(zf.read("word/comments.xml"))
                comments = comments_root.findall(f"{W}comment")
                # 佢地, 去左, and verse mismatch = 3 comments (Cantonese comments kept!)
                self.assertEqual(len(comments), 3)
                doc_root = ET.fromstring(zf.read("word/document.xml"))
                self.assertEqual(len(doc_root.findall(f".//{W}commentRangeStart")), 3)
                # Track Changes recorded for 6 punctuation fixes + 2 Cantonese fixes
                self.assertEqual(len(doc_root.findall(f".//{W}del")), 8)
                self.assertEqual(len(doc_root.findall(f".//{W}ins")), 8)

            # Build ODT with span + table
            odt_in = tmp_dir / "sample.odt"
            odt_out = tmp_dir / "sample-approved.odt"
            _build_minimal_odt(
                odt_in,
                """
                <text:p><text:span>旁白:</text:span>佢地去左教會, 真係開心!</text:p>
                <table:table>
                  <table:table-row><table:table-cell>
                    <text:p>約 3:16：「神愛世人，甚至將他的獨生子賜給他們，叫一切信他的，不至滅亡，反得永生。」</text:p>
                  </table:table-cell></table:table-row>
                </table:table>
                """,
            )
            rep_odt = process_file(
                input_path=odt_in,
                output_path=odt_out,
                cantonese_checker=CantoneseChecker(),
                rcuv_client=RcuvClient(version="RCUV1", cache_dir=cache_dir, offline=True),
                check_punct=True,
                fix_punctuation=True,
                author="Test Reviewer",
            )
            self.assertEqual(rep_odt.punctuation_fixed_count, 3)
            self.assertEqual(rep_odt.cantonese_fixed_count, 2)
            odt_paras = read_odt_paragraphs(odt_out)
            self.assertEqual(odt_paras[0].text, "旁白：佢哋去咗教會，真係開心！")

            with zipfile.ZipFile(odt_out, "r") as zf:
                content_root = ET.fromstring(zf.read("content.xml"))
                annots = content_root.findall(f".//{OFFICE}annotation")
                self.assertEqual(len(annots), 3)
                # Track Changes recorded in ODT (3 punct + 2 cantonese = 5 pairs = 10 changed-regions)
                self.assertGreaterEqual(len(content_root.findall(f".//{TEXT}changed-region")), 10)

            # Verify LibreOffice headless can open & convert both output files cleanly
            lo_bin = shutil.which("libreoffice")
            if lo_bin:
                lo_profile = tmp_dir / "lo_profile"
                for target in (docx_out, odt_out):
                    res = subprocess.run(
                        [
                            lo_bin,
                            f"-env:UserInstallation=file://{lo_profile}",
                            "--headless",
                            "--convert-to",
                            "pdf",
                            "--outdir",
                            str(tmp_dir),
                            str(target),
                        ],
                        capture_output=True,
                        text=True,
                        timeout=30,
                    )
                    self.assertEqual(res.returncode, 0, f"LibreOffice failed for {target}: {res.stderr}")
                    pdf_file = tmp_dir / f"{target.stem}.pdf"
                    self.assertTrue(pdf_file.exists() and pdf_file.stat().st_size > 0)

    def test_cli_chked_suffix_and_gui_constants(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            src = td / "講稿.docx"
            _build_minimal_docx(src, "<w:p><w:r><w:t>佢地好開心, 真係!</w:t></w:r></w:p>")
            with contextlib.redirect_stdout(io.StringIO()):
                rc = cli_main([str(src), "--fix-punctuation", "--skip-verses", "--suffix=-chked"])
            self.assertEqual(rc, 0)
            self.assertTrue((td / "講稿-chked.docx").exists())

            with contextlib.redirect_stdout(io.StringIO()):
                rc2 = cli_main([str(src), "--fix-punctuation", "--skip-verses", "--suffix", "chked"])
            self.assertEqual(rc2, 0)
            self.assertTrue((td / "講稿-chked.docx").exists())

        try:
            import gui
        except ModuleNotFoundError as exc:
            if exc.name in ("_tkinter", "customtkinter"):
                return
            raise
        self.assertEqual(gui.BIBLE_VERSION, "RCUV1")
        self.assertEqual(gui.OUTPUT_SUFFIX, "-chked")

    def test_ms_word_ooxml_xmlns_ignorable_and_hyperlink(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            src = td / "word_strict.docx"
            out = td / "word_strict-chked.docx"
            content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
            root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
            doc_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
</Relationships>"""
            doc_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"
  xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
  mc:Ignorable="w14 w15 wp14">
  <w:body>
    <w:p>
      <w:hyperlink r:id="rId2"><w:r><w:t>佢地去左</w:t></w:r></w:hyperlink>
      <w:r><w:t>教會!</w:t></w:r>
    </w:p>
    <w:sectPr/>
  </w:body>
</w:document>"""
            with zipfile.ZipFile(src, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", content_types)
                zf.writestr("_rels/.rels", root_rels)
                zf.writestr("word/_rels/document.xml.rels", doc_rels)
                zf.writestr("word/document.xml", doc_xml)

            rep = process_file(
                input_path=src,
                output_path=out,
                cantonese_checker=CantoneseChecker(),
                rcuv_client=None,
                check_punct=True,
                fix_punctuation=True,
                author="Test",
            )
            self.assertEqual(rep.cantonese_fixed_count, 2)
            with zipfile.ZipFile(out, "r") as zf:
                out_doc = zf.read("word/document.xml").decode("utf-8")
                # All Ignorable prefixes must stay declared on <w:document>
                self.assertIn('xmlns:w14="', out_doc)
                self.assertIn('xmlns:w15="', out_doc)
                self.assertIn('xmlns:wp14="', out_doc)
                self.assertIn('standalone="yes"', out_doc)
                root = ET.fromstring(out_doc)
                # Comment markers must never be placed inside <w:hyperlink>
                for hl in root.findall(f".//{W}hyperlink"):
                    self.assertEqual(hl.findall(f".//{W}commentRangeStart"), [])
                    self.assertEqual(hl.findall(f".//{W}commentRangeEnd"), [])
                    self.assertEqual(hl.findall(f".//{W}commentReference"), [])

    def test_gui_helpers_and_constants(self) -> None:
        import importlib
        import py_compile
        import sys
        import types
        from unittest import mock

        gui_path = Path(__file__).resolve().parent.parent / "gui.py"
        py_compile.compile(str(gui_path), doraise=True)

        try:
            import gui  # type: ignore[import-not-found]
            ctx = contextlib.nullcontext()
        except ModuleNotFoundError as exc:
            if exc.name not in ("_tkinter", "customtkinter"):
                raise
            tk_stub = types.ModuleType("tkinter")
            for sub in ("filedialog", "messagebox"):
                setattr(tk_stub, sub, types.ModuleType(f"tkinter.{sub}"))
            ctk_stub = types.ModuleType("customtkinter")
            ctk_stub.CTk = object  # type: ignore[attr-defined]
            ctx = mock.patch.dict(
                sys.modules,
                {
                    "tkinter": tk_stub,
                    "tkinter.filedialog": tk_stub.filedialog,
                    "tkinter.messagebox": tk_stub.messagebox,
                    "customtkinter": ctk_stub,
                },
            )

        with ctx:
            gui = importlib.import_module("gui")
            self.assertEqual(gui.BIBLE_VERSION, "RCUV1")
            self.assertEqual(gui.OUTPUT_SUFFIX, "-chked")
            self.assertEqual(gui.SUPPORTED_EXTS, {".docx"})
            self.assertEqual(gui.normalize_output_suffix(""), "-chked")
            self.assertEqual(gui.normalize_output_suffix("reviewed"), "-reviewed")
            self.assertEqual(gui.normalize_output_suffix(".checked"), ".checked")
            with self.assertRaises(ValueError):
                gui.normalize_output_suffix("bad/name")

            # Adaptive scaling for 4K / Wine (reports 96 DPI -> 1.0) vs OS HiDPI (2.0)
            self.assertAlmostEqual(gui.compute_adaptive_scale("自動", 1920, 1080, 1.0), 1.0)
            self.assertAlmostEqual(gui.compute_adaptive_scale("自動", 3840, 2160, 1.0), 2.0)
            self.assertAlmostEqual(gui.compute_adaptive_scale("自動", 3840, 2160, 2.0), 1.0)
            self.assertAlmostEqual(gui.compute_adaptive_scale("150%", 3840, 2160, 1.0), 1.5)

            with tempfile.TemporaryDirectory() as tmp:
                td = Path(tmp)
                (td / "a.docx").write_text("", encoding="utf-8")
                (td / "b.odt").write_text("", encoding="utf-8")
                (td / "c.docx").write_text("", encoding="utf-8")
                (td / "a-chked.docx").write_text("", encoding="utf-8")
                (td / "c-reviewed.docx").write_text("", encoding="utf-8")
                (td / "~$temp.docx").write_text("", encoding="utf-8")

                docx_only = gui.collect_docx_from_folder(td, extra_suffix="reviewed")
                self.assertEqual([p.name for p in docx_only], ["a.docx", "c.docx"])

                out_same = gui.resolve_output_path(td / "a.docx", suffix="chked")
                self.assertEqual(out_same, td / "a-chked.docx")
                out_custom = gui.resolve_output_path(td / "a.docx", suffix="-final", output_dir=td / "out")
                self.assertEqual(out_custom, td / "out" / "a-final.docx")

                prefs_file = td / "prefs.json"
                gui.save_ui_prefs({"scale": "150%"}, prefs_file)
                self.assertEqual(gui.load_ui_prefs(prefs_file), {"scale": "150%"})


if __name__ == "__main__":
    unittest.main()
