"""Tests for threaded reply injection, Resolved status, legacy bootstrapping, and idempotency."""

from __future__ import annotations

import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from docx_rebuttal import apply_rebuttal, build_rebuttal_template, inspect_docx, verify_docx
from docx_rebuttal.demo import create_synthetic_manuscript
from docx_rebuttal.ooxml import qn


class TestApplyAndIdempotency(unittest.TestCase):
    def test_apply_threaded_replies_and_resolved_states(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            spec = {
                "meta": {"author": "Dr. Sarah Chen", "initials": "SC"},
                "rebuttals": [
                    {
                        "para_id": "21B00001",
                        "reply": "We proved O(N log N) complexity in Section 3.2.",
                        "resolved": True,
                    },
                    {
                        "para_id": "21B00004",
                        "reply": "Running 256K genomics benchmark; keeping open for now.",
                        "resolved": False,
                    },
                ],
            }
            res = apply_rebuttal(src, spec, out)
            self.assertIsNotNone(res.verification)
            self.assertTrue(res.verification.valid)

            rep = inspect_docx(out)
            self.assertTrue(rep.threads[0].resolved)
            self.assertEqual(len(rep.threads[0].replies), 1)
            self.assertEqual(rep.threads[0].replies[0].author, "Dr. Sarah Chen")
            self.assertEqual(
                rep.threads[0].replies[0].text,
                "We proved O(N log N) complexity in Section 3.2.",
            )

            self.assertFalse(rep.threads[3].resolved)
            self.assertEqual(len(rep.threads[3].replies), 1)

    def test_apply_idempotent_rerun_updates_in_place_without_duplicates(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            spec_v1 = [
                {
                    "para_id": "21B00001",
                    "reply": "Draft v1 response.",
                    "resolved": False,
                }
            ]
            apply_rebuttal(src, spec_v1, out, author="Dr. Sarah Chen", initials="SC")
            rep1 = inspect_docx(out)
            self.assertEqual(rep1.total_comments_count, 5)
            first_reply_id = rep1.threads[0].replies[0].comment_id
            first_reply_pid = rep1.threads[0].replies[0].para_id

            # Re-run in-place on `out` with revised text and resolved=True
            spec_v2 = [
                {
                    "para_id": "21B00001",
                    "reply": "Polished v2 response with Theorem 2 citation.",
                    "resolved": True,
                }
            ]
            res2 = apply_rebuttal(out, spec_v2, out, author="Dr. Sarah Chen", initials="SC")
            self.assertEqual(res2.actions[0].reply_action, "updated")

            rep2 = inspect_docx(out)
            self.assertEqual(rep2.total_comments_count, 5)
            self.assertEqual(len(rep2.threads[0].replies), 1)
            self.assertEqual(rep2.threads[0].replies[0].comment_id, first_reply_id)
            self.assertEqual(rep2.threads[0].replies[0].para_id, first_reply_pid)
            self.assertEqual(
                rep2.threads[0].replies[0].text,
                "Polished v2 response with Theorem 2 citation.",
            )
            self.assertTrue(rep2.threads[0].resolved)
            self.assertTrue(verify_docx(out).valid)

    def test_apply_append_flag_adds_second_reply_in_thread(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            apply_rebuttal(
                src,
                [{"para_id": "21B00001", "reply": "First author note."}],
                out,
                author="Dr. Sarah Chen",
            )
            apply_rebuttal(
                out,
                [{"para_id": "21B00001", "reply": "Follow-up empirical table added."}],
                out,
                author="Dr. Sarah Chen",
                append=True,
            )

            rep = inspect_docx(out)
            self.assertEqual(len(rep.threads[0].replies), 2)
            self.assertEqual(rep.threads[0].replies[0].text, "First author note.")
            self.assertEqual(rep.threads[0].replies[1].text, "Follow-up empirical table added.")
            self.assertTrue(verify_docx(out).valid)

    def test_apply_multi_paragraph_reply_links_last_paragraph_para_id(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"

            multi_text = "Point 1: Theoretical bound proved.\nPoint 2: Latency measured on A100.\nPoint 3: Added to Appendix B."
            res = apply_rebuttal(
                src,
                [{"para_id": "21B00001", "reply": multi_text, "resolved": True}],
                out,
                author="Dr. Sarah Chen",
            )
            reply_cid = res.actions[0].reply_comment_id
            reply_pid = res.actions[0].reply_para_id

            with zipfile.ZipFile(out) as zf:
                c_root = ET.fromstring(zf.read("word/comments.xml"))
                ext_root = ET.fromstring(zf.read("word/commentsExtended.xml"))

            target_comment = next(
                c for c in c_root.findall(qn("w", "comment")) if c.get(qn("w", "id")) == reply_cid
            )
            p_children = target_comment.findall(qn("w", "p"))
            self.assertEqual(len(p_children), 3)
            # [MS-DOCX] 2.5.3.1: commentEx links to the LAST paragraph's w14:paraId
            self.assertEqual(p_children[-1].get(qn("w14", "paraId")), reply_pid)
            self.assertNotEqual(p_children[0].get(qn("w14", "paraId")), reply_pid)

            cex_pids = {
                cex.get(qn("w15", "paraId")): cex.get(qn("w15", "paraIdParent"))
                for cex in ext_root.findall(qn("w15", "commentEx"))
            }
            self.assertEqual(cex_pids.get(reply_pid), "21B00001")
            self.assertEqual(inspect_docx(out).threads[0].replies[0].text, multi_text)

    def test_apply_legacy_docx_bootstraps_comments_extended_and_backfills_para_id(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            legacy = create_synthetic_manuscript(
                Path(tmp) / "legacy.docx",
                include_comments_extended=False,
                include_people_xml=False,
                include_comment_para_ids=False,
            )
            out = Path(tmp) / "legacy_replied.docx"

            res = apply_rebuttal(
                legacy,
                [{"comment_id": "0", "reply": "Bootstrapped threaded reply!", "resolved": True}],
                out,
                author="Dr. Sarah Chen",
            )
            self.assertIn("word/commentsExtended.xml", res.bootstrapped_parts)
            self.assertIn("word/people.xml", res.bootstrapped_parts)
            self.assertTrue(verify_docx(out).valid)

            rep = inspect_docx(out)
            self.assertTrue(rep.has_comments_extended)
            self.assertTrue(rep.has_people_xml)
            self.assertTrue(rep.threads[0].resolved)
            self.assertIsNotNone(rep.threads[0].para_id)
            self.assertEqual(rep.threads[0].replies[0].text, "Bootstrapped threaded reply!")

    def test_people_xml_preserves_existing_reviewer_avatars_intact(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out1 = Path(tmp) / "out1.docx"
            out2 = Path(tmp) / "out2.docx"

            apply_rebuttal(
                src,
                [{"para_id": "21B00003", "reply": "已修订。", "resolved": True}],
                out1,
                author="Dr. Sarah Chen",
            )
            rep = inspect_docx(out1)
            authors = {p.author: p for p in rep.people}
            self.assertIn("Advisor (Prof. Lin)", authors)
            self.assertEqual(authors["Advisor (Prof. Lin)"].provider_id, "WPS")
            self.assertEqual(authors["Advisor (Prof. Lin)"].user_id, "avatar_prof_lin_uid_9842")
            self.assertIn("Dr. Sarah Chen", authors)

            # Second pass by same author leaves word/people.xml byte-for-byte untouched!
            with zipfile.ZipFile(out1) as zf:
                people_bytes_1 = zf.read("word/people.xml")
            apply_rebuttal(
                out1,
                [{"para_id": "21B00003", "reply": "已二次核对。", "resolved": True}],
                out2,
                author="Dr. Sarah Chen",
            )
            with zipfile.ZipFile(out2) as zf:
                people_bytes_2 = zf.read("word/people.xml")
            self.assertEqual(people_bytes_1, people_bytes_2)

    def test_skips_unfilled_template_slots_and_supports_dry_run(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = create_synthetic_manuscript(Path(tmp) / "src.docx")
            out = Path(tmp) / "out.docx"
            dry_out = Path(tmp) / "dry.docx"

            tpl = build_rebuttal_template(inspect_docx(src), author="Dr. Sarah Chen")
            # Fill only comment #1, leaving the other 3 blank ("reply": "")
            tpl["rebuttals"][0]["reply"] = "Only first comment answered so far."

            dry_res = apply_rebuttal(src, tpl, dry_out, dry_run=True)
            self.assertFalse(dry_out.exists())
            self.assertEqual(dry_res.skipped_unfilled, 3)
            self.assertEqual(len(dry_res.actions), 1)

            res = apply_rebuttal(src, tpl, out)
            self.assertEqual(res.skipped_unfilled, 3)
            rep = inspect_docx(out)
            self.assertTrue(rep.threads[0].resolved)
            # Unfilled slots must NOT be prematurely marked resolved!
            self.assertFalse(rep.threads[1].resolved)
            self.assertFalse(rep.threads[2].resolved)
            self.assertFalse(rep.threads[3].resolved)


if __name__ == "__main__":
    unittest.main()
