"""End-to-end CLI tests for `docx-rebuttal` subcommands."""

from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from docx_rebuttal.cli import main
from docx_rebuttal.demo import create_synthetic_manuscript


class TestCliAndDemo(unittest.TestCase):
    def test_cli_demo_end_to_end(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            demo_dir = Path(tmp) / "demo_out"
            rc = main(["demo", "-d", str(demo_dir)])
            self.assertEqual(rc, 0)
            self.assertTrue((demo_dir / "sample_paper.docx").exists())
            self.assertTrue((demo_dir / "rebuttal.json").exists())
            self.assertTrue((demo_dir / "sample_paper_revised.docx").exists())
            self.assertTrue((demo_dir / "response_letter.md").exists())
            self.assertTrue((demo_dir / "response_letter.tex").exists())

            rc_verify = main(["verify", str(demo_dir / "sample_paper_revised.docx")])
            self.assertEqual(rc_verify, 0)

    def test_cli_inspect_init_template_apply_verify_letter_workflow(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            paper = create_synthetic_manuscript(tmp_path / "manuscript.docx")
            tpl_json = tmp_path / "rebuttal.json"
            revised = tmp_path / "manuscript_revised.docx"
            letter_md = tmp_path / "letter.md"
            letter_tex = tmp_path / "letter.tex"

            # 1. inspect + generate template
            rc1 = main(
                [
                    "inspect",
                    str(paper),
                    "-o",
                    str(tpl_json),
                    "--author",
                    "Dr. Sarah Chen",
                    "--initials",
                    "SC",
                ]
            )
            self.assertEqual(rc1, 0)
            self.assertTrue(tpl_json.exists())

            # 2. Fill template programmatically (as an AI agent would)
            manifest = json.loads(tpl_json.read_text(encoding="utf-8"))
            manifest["rebuttals"][0]["reply"] = "Clarified O(N log N) bound."
            manifest["rebuttals"][0]["resolved"] = True
            manifest["rebuttals"][0]["replace_text"] = {
                "old": "sparse attention",
                "new": "O(N log N) block-sparse attention",
            }
            manifest["rebuttals"][0]["highlight_phrase"] = "O(N log N) block-sparse attention"
            tpl_json.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

            # 3. apply
            rc2 = main(["apply", str(paper), str(tpl_json), "-o", str(revised)])
            self.assertEqual(rc2, 0)
            self.assertTrue(revised.exists())

            # 4. verify JSON format
            rc3 = main(["verify", str(revised), "--format", "json"])
            self.assertEqual(rc3, 0)

            # 5. export Markdown and LaTeX letters (auto-detecting .tex extension)
            rc4 = main(["letter", str(revised), "-o", str(letter_md)])
            rc5 = main(["letter", str(revised), "-o", str(letter_tex)])
            self.assertEqual(rc4, 0)
            self.assertEqual(rc5, 0)
            self.assertIn("**O(N log N) block-sparse attention**", letter_md.read_text(encoding="utf-8"))
            self.assertIn(r"\hl{O(N log N) block-sparse attention}", letter_tex.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
