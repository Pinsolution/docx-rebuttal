"""Tests for low-level OOXML preservation, namespace safety, file locking, and inspection."""

from __future__ import annotations

import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from unittest.mock import patch

from docx_rebuttal import (
    DocxLockedError,
    apply_rebuttal,
    build_rebuttal_template,
    inspect_docx,
    verify_docx,
)
from docx_rebuttal.demo import create_synthetic_manuscript
from docx_rebuttal.ooxml import (
    ParaIdAllocator,
    check_output_writable,
    extract_root_xmlns,
    is_valid_para_id,
    parse_xml_bytes,
    serialize_xml_part,
)


class TestOoxmlAndInspect(unittest.TestCase):
    def test_para_id_allocator_ms_docx_bounds_and_uniqueness(self) -> None:
        alloc = ParaIdAllocator(used_ids=["21B00001"])
        generated: set[str] = set()
        for _ in range(200):
            pid = alloc.allocate()
            self.assertTrue(is_valid_para_id(pid), f"Invalid MS-DOCX paraId: {pid}")
            self.assertLess(int(pid, 16), 0x80000000)
            self.assertGreater(int(pid, 16), 0)
            self.assertNotEqual(pid, "21B00001")
            self.assertNotIn(pid, generated)
            generated.add(pid)

    def test_serialize_preserves_mc_ignorable_vendor_namespaces(self) -> None:
        raw = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            b'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
            b'xmlns:wpsCustomData="http://www.wps.cn/officeDocument/2013/wpsCustomData" '
            b'mc:Ignorable="wp14 wpsCustomData"><w:body/></w:document>'
        )
        root, ns_map = parse_xml_bytes(raw)
        serialized = serialize_xml_part(root, original_ns_map=ns_map)
        declared = extract_root_xmlns(serialized)
        self.assertIn("wp14", declared)
        self.assertIn("wpsCustomData", declared)
        ET.fromstring(serialized)

    def test_lossless_zip_byte_preservation_of_untouched_parts(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "src.docx"
            out = Path(tmp) / "out.docx"
            create_synthetic_manuscript(src)

            # Inject synthetic PNG binary and custom XML part into source .docx
            fake_png = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR_SYNTHETIC_FIGURE_BYTES_12345"
            with zipfile.ZipFile(src, "a") as zf:
                zf.writestr("word/media/image1.png", fake_png)

            with zipfile.ZipFile(src, "r") as zf:
                orig_styles = zf.read("word/styles.xml")
                orig_png = zf.read("word/media/image1.png")

            apply_rebuttal(
                src,
                [{"para_id": "21B00001", "reply": "Addressed in Theorem 1.", "resolved": True}],
                out,
            )

            with zipfile.ZipFile(out, "r") as zf:
                self.assertEqual(zf.read("word/styles.xml"), orig_styles)
                self.assertEqual(zf.read("word/media/image1.png"), orig_png)
            self.assertTrue(verify_docx(out).valid)

    def test_inspect_modern_docx_extracts_threads_anchors_tracked_changes_and_people(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            docx_path = create_synthetic_manuscript(Path(tmp) / "paper.docx")
            report = inspect_docx(docx_path)

            self.assertEqual(len(report.threads), 4)
            self.assertTrue(report.has_comments_extended)
            self.assertTrue(report.has_people_xml)
            self.assertEqual(len(report.people), 3)

            self.assertEqual(report.threads[0].para_id, "21B00001")
            self.assertEqual(report.threads[0].anchor_text, "sparse attention")
            self.assertEqual(report.threads[1].anchor_text, "Figure 2")
            self.assertTrue(report.threads[1].has_complex_field)
            self.assertEqual(report.threads[2].anchor_text, "上下文窗口")

            # Tracked changes (<w:del> "three" -> <w:ins> "five")
            self.assertEqual(len(report.tracked_changes), 2)
            del_items = [c for c in report.tracked_changes if c.change_type == "delete"]
            ins_items = [c for c in report.tracked_changes if c.change_type == "insert"]
            self.assertEqual(del_items[0].text, "three")
            self.assertEqual(ins_items[0].text, "five")
            # Visible context excludes deleted "three" and includes inserted "five"
            self.assertIn("Across five scientific benchmarks", report.threads[3].paragraph_context)
            self.assertNotIn("three", report.threads[3].paragraph_context)

    def test_inspect_legacy_docx_without_comments_extended_or_people(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            legacy = create_synthetic_manuscript(
                Path(tmp) / "legacy.docx",
                include_comments_extended=False,
                include_people_xml=False,
                include_comment_para_ids=False,
            )
            report = inspect_docx(legacy)
            self.assertEqual(len(report.threads), 4)
            self.assertFalse(report.has_comments_extended)
            self.assertFalse(report.has_people_xml)
            self.assertIsNone(report.threads[0].para_id)
            self.assertEqual(report.threads[0].comment_id, "0")

            tpl = build_rebuttal_template(report, author="Dr. Sarah Chen", initials="SC")
            self.assertEqual(tpl["meta"]["author"], "Dr. Sarah Chen")
            self.assertEqual(len(tpl["rebuttals"]), 4)
            self.assertEqual(tpl["rebuttals"][0]["comment_id"], "0")

    def test_locked_output_file_raises_friendly_docx_locked_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            locked = Path(tmp) / "open_in_word.docx"
            locked.write_bytes(b"locked")
            with patch("builtins.open", side_effect=PermissionError("File in use")):
                with self.assertRaises(DocxLockedError) as ctx:
                    check_output_writable(locked)
                self.assertIn("Microsoft Word or WPS Office", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
