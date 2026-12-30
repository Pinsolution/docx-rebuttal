"""Tests for cross-run text replacement, precision run-splitting highlights, REF field safety, and WPS order."""

from __future__ import annotations

import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from docx_rebuttal import RebuttalApplyError, apply_rebuttal, inspect_docx, verify_docx
from docx_rebuttal.demo import create_synthetic_manuscript
from docx_rebuttal.ooxml import NAMESPACES, XML_DECLARATION, qn


class TestRunSplittingAndFields(unittest.TestCase):
    def test_multi_run_text_replacement_preserves_bold_rpr_formatting(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            # In sample manuscript, "sparse " and "attention" are split across two bold (<w:b/>) runs!
            apply_rebuttal(
                src,
                [
                    {
                        "para_id": "21B00001",
                        "reply": "Updated to exact complexity.",
                        "resolved": True,
                        "replace_text": {
                            "old": "sparse attention",
                            "new": "O(N log N) block-sparse attention",
                        },
                        "highlight_phrase": "O(N log N) block-sparse attention",
                    }
                ],
                out,
            )

            rep = inspect_docx(out)
            self.assertEqual(rep.threads[0].anchor_text, "O(N log N) block-sparse attention")
            self.assertIn(
                "Our proposed O(N log N) block-sparse attention reduces peak memory",
                rep.threads[0].paragraph_context,
            )

            # Verify <w:b/> formatting survived on the replaced & split run
            with zipfile.ZipFile(out) as zf:
                doc_root = ET.fromstring(zf.read("word/document.xml"))
            bold_texts = [
                r.find(qn("w", "t")).text
                for r in doc_root.iter(qn("w", "r"))
                if r.find(qn("w", "rPr")) is not None
                and r.find(qn("w", "rPr")).find(qn("w", "b")) is not None
                and r.find(qn("w", "t")) is not None
            ]
            self.assertIn("O(N log N) block-sparse attention", bold_texts)
            self.assertTrue(verify_docx(out).valid)

    def test_precision_run_splitting_highlight_restoration_mid_run(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            # Split an interior phrase from the surrounding plain-text suffix run
            apply_rebuttal(
                src,
                [
                    {
                        "para_id": "21B00001",
                        "highlight_phrase": "128K-token sequences",
                    }
                ],
                out,
            )
            rep = inspect_docx(out)
            self.assertEqual(rep.threads[0].anchor_text, "128K-token sequences")
            self.assertTrue(verify_docx(out).valid)

    def test_collapsed_caret_anchor_restored_to_full_phrase_highlight(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "collapsed.docx")
            # Simulate Word COM collapsing Comment 0's anchor down to ONLY <w:commentReference w:id="0"/>
            with zipfile.ZipFile(src, "r") as zf:
                files = {name: zf.read(name) for name in zf.namelist()}

            doc_str = files["word/document.xml"].decode("utf-8")
            doc_str = doc_str.replace('<w:commentRangeStart w:id="0"/>', "")
            doc_str = doc_str.replace('<w:commentRangeEnd w:id="0"/>', "")
            files["word/document.xml"] = doc_str.encode("utf-8")

            collapsed_docx = Path(tmp) / "collapsed_only_ref.docx"
            with zipfile.ZipFile(collapsed_docx, "w") as zf:
                for name, data in files.items():
                    zf.writestr(name, data)

            before = inspect_docx(collapsed_docx)
            self.assertEqual(before.threads[0].anchor_text, "")
            self.assertTrue(before.threads[0].anchor_collapsed)

            restored_docx = Path(tmp) / "restored.docx"
            apply_rebuttal(
                collapsed_docx,
                [{"para_id": "21B00001", "highlight_phrase": "sparse attention"}],
                restored_docx,
            )
            after = inspect_docx(restored_docx)
            self.assertEqual(after.threads[0].anchor_text, "sparse attention")
            self.assertFalse(after.threads[0].anchor_collapsed)
            self.assertTrue(verify_docx(restored_docx).valid)

    def test_highlight_phrase_spanning_word_ref_complex_field_is_field_safe(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            apply_rebuttal(
                src,
                [
                    {
                        "para_id": "21B00002",
                        "reply": "Clarified routing topology before Figure 2 REF field.",
                        "resolved": True,
                        "replace_text": {
                            "old": "The token routing topology is shown in ",
                            "new": "The two-stage block routing topology is illustrated in ",
                        },
                        "highlight_phrase": "two-stage block routing topology is illustrated in Figure 2",
                    }
                ],
                out,
            )
            v_rep = verify_docx(out)
            self.assertTrue(v_rep.valid, f"Verification issues: {v_rep.issues}")
            rep = inspect_docx(out)
            self.assertEqual(
                rep.threads[1].anchor_text,
                "two-stage block routing topology is illustrated in Figure 2",
            )

    def test_refuses_destructive_text_overwrite_inside_complex_ref_field(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            with self.assertRaises(RebuttalApplyError) as ctx:
                apply_rebuttal(
                    src,
                    [
                        {
                            "para_id": "21B00002",
                            "replace_text": {"old": "Figure 2", "new": "Figure 9"},
                        }
                    ],
                    out,
                )
            self.assertIn("complex field", str(ctx.exception))

    def test_highlight_only_pass_never_modifies_comments_xml(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            with zipfile.ZipFile(src) as zf:
                orig_comments = zf.read("word/comments.xml")
                orig_ext = zf.read("word/commentsExtended.xml")
                orig_people = zf.read("word/people.xml")

            apply_rebuttal(
                src,
                [{"para_id": "21B00003", "highlight_phrase": "长文档上下文窗口扩展场景"}],
                out,
            )

            with zipfile.ZipFile(out) as zf:
                self.assertEqual(zf.read("word/comments.xml"), orig_comments)
                self.assertEqual(zf.read("word/commentsExtended.xml"), orig_ext)
                self.assertEqual(zf.read("word/people.xml"), orig_people)

            self.assertEqual(inspect_docx(out).threads[2].anchor_text, "长文档上下文窗口扩展场景")

    def test_wps_marker_placement_order_immediately_after_parent(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            res = apply_rebuttal(
                src,
                [{"para_id": "21B00001", "reply": "Reply placed right after parent ref."}],
                out,
            )
            reply_cid = res.actions[0].reply_comment_id

            with zipfile.ZipFile(out) as zf:
                doc_root = ET.fromstring(zf.read("word/document.xml"))

            p1 = doc_root.findall(f".//{qn('w', 'p')}")[1]
            ref_ids_in_order = [
                ref.get(qn("w", "id"))
                for ref in p1.iter(qn("w", "commentReference"))
            ]
            self.assertEqual(ref_ids_in_order, ["0", reply_cid])
            # Also ensure neither commentReference is at child index 0 of the paragraph
            first_child_refs = list(list(p1)[0].iter(qn("w", "commentReference")))
            self.assertEqual(len(first_child_refs), 0)


if __name__ == "__main__":
    unittest.main()
