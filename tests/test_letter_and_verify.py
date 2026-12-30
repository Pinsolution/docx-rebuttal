"""Tests for Point-by-Point Response Letter export (Markdown & LaTeX) and OOXML corruption detection."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from docx_rebuttal import apply_rebuttal, generate_response_letter, verify_docx
from docx_rebuttal.demo import build_demo_rebuttal_manifest, create_synthetic_manuscript


class TestLetterAndVerify(unittest.TestCase):
    def test_generate_markdown_response_letter_grouped_by_reviewer_and_document(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            rev = Path(tmp) / "rev.docx"
            apply_rebuttal(src, build_demo_rebuttal_manifest(), rev)

            md_by_rev = generate_response_letter(
                rev, fmt="markdown", manuscript_id="TPAMI-2026-99", group_by="reviewer"
            )
            self.assertIn("TPAMI-2026-99", md_by_rev)
            self.assertIn("## Responses to Reviewer #1", md_by_rev)
            self.assertIn("## Responses to Advisor (Prof. Lin)", md_by_rev)
            self.assertIn("[Resolved ✓]", md_by_rev)
            self.assertIn("[Open / Pending ○]", md_by_rev)
            self.assertIn("**O(N log N) block-sparse attention**", md_by_rev)
            self.assertIn("**128K 上下文窗口 (128K context window)**", md_by_rev)

            md_by_doc = generate_response_letter(rev, fmt="markdown", group_by="document")
            self.assertIn("## Point-by-Point Responses", md_by_doc)
            self.assertIn("### Comment 1 — *Reviewer #1*", md_by_doc)

    def test_generate_latex_response_letter_escapes_special_chars_and_highlights(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            rev = Path(tmp) / "rev.docx"
            apply_rebuttal(
                src,
                [
                    {
                        "para_id": "21B00001",
                        "reply": "Reduced memory by 62.5% & improved F1_score ($p < 0.01$).",
                        "resolved": True,
                        "replace_anchor_with": "O(N log N) sparse_attention",
                        "highlight_phrase": "O(N log N) sparse_attention",
                    }
                ],
                rev,
            )
            tex_out = Path(tmp) / "response_letter.tex"
            tex = generate_response_letter(rev, output_path=tex_out, fmt="latex")
            self.assertTrue(tex_out.exists())
            self.assertIn(r"\documentclass[11pt,a4paper]{article}", tex)
            self.assertIn(r"62.5\% \& improved F1\_score (\$p < 0.01\$)", tex)
            self.assertIn(r"\hl{O(N log N) sparse\_attention}", tex)
            self.assertIn(r"\end{document}", tex)

    def test_verify_detects_wps_misaligned_reply_and_marker_inside_field_and_dangling_refs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            rev = Path(tmp) / "rev.docx"
            apply_rebuttal(
                src,
                [{"para_id": "21B00001", "reply": "Valid reply", "resolved": True}],
                rev,
            )
            self.assertTrue(verify_docx(rev).valid)

            # Corrupt 1: Move reply commentReference (id="4") BEFORE parent commentReference (id="0")
            # and inject an unbound prefix 'w16unbound' into mc:Ignorable
            with zipfile.ZipFile(rev, "r") as zf:
                parts = {n: zf.read(n) for n in zf.namelist()}

            doc_xml = parts["word/document.xml"].decode("utf-8")
            doc_xml = doc_xml.replace(
                'mc:Ignorable="w14 w15 wp14"',
                'mc:Ignorable="w14 w15 wp14 w16unbound"',
            )
            # Move reply commentReference (w:id="4") ahead of parent commentRangeStart (w:id="0")
            import re as _re

            reply_run_re = _re.compile(
                r"<w:r>\s*<w:rPr>\s*<w:rStyle[^>]*/>\s*</w:rPr>\s*<w:commentReference w:id=\"4\"\s*/>\s*</w:r>"
            )
            m_reply = reply_run_re.search(doc_xml)
            self.assertIsNotNone(m_reply)
            reply_xml = m_reply.group(0)
            doc_xml = reply_run_re.sub("", doc_xml, count=1)
            doc_xml = _re.sub(
                r"(<w:commentRangeStart w:id=\"0\"\s*/>)",
                lambda m: reply_xml + m.group(1),
                doc_xml,
                count=1,
            )
            # Also put a dangling commentReference id="99" inside the REF field!
            doc_xml = doc_xml.replace(
                "<w:t>Figure 2</w:t>",
                '<w:t>Figure 2</w:t><w:commentReference w:id="99"/>',
            )
            parts["word/document.xml"] = doc_xml.encode("utf-8")

            corrupted = Path(tmp) / "corrupted.docx"
            with zipfile.ZipFile(corrupted, "w") as zf:
                for n, d in parts.items():
                    zf.writestr(n, d)

            v_bad = verify_docx(corrupted)
            self.assertFalse(v_bad.valid)
            codes = {i.code for i in v_bad.issues}
            self.assertIn("UNBOUND_IGNORABLE_PREFIX", codes)
            self.assertIn("WPS_MISALIGNED_REPLY_ORDER", codes)
            self.assertIn("MARKER_INSIDE_COMPLEX_FIELD", codes)
            self.assertIn("DANGLING_COMMENT_REF", codes)


if __name__ == "__main__":
    unittest.main()
