"""Command-line interface for `docx-rebuttal`."""

from __future__ import annotations

import argparse
import io
import json
import sys
from pathlib import Path
from typing import Sequence

from . import __version__
from .demo import run_demo
from .inspect_doc import (
    build_rebuttal_template,
    format_inspection_markdown,
    format_inspection_table,
    inspect_docx,
)
from .letter import generate_response_letter
from .models import DocxRebuttalError
from .patcher import apply_rebuttal
from .verify_doc import format_verification_report, verify_docx


def _ensure_utf8_stdout() -> None:
    """Prevent Windows cp1252/gbk UnicodeEncodeError when printing CJK characters or ✓/○ badges."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if isinstance(stream, io.TextIOWrapper) and stream.encoding:
            if stream.encoding.lower().replace("-", "") != "utf8":
                try:
                    stream.reconfigure(encoding="utf-8", errors="replace")
                except Exception:
                    pass


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docx-rebuttal",
        description=(
            "Lossless Word/WPS .docx reviewer comment reply injector, Resolved-status marker, "
            "precision phrase highlighter, and Point-by-Point Response Letter generator."
        ),
    )
    parser.add_argument(
        "-V", "--version", action="version", version=f"%(prog)s {__version__}"
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # 1. inspect
    p_inspect = sub.add_parser(
        "inspect",
        help="Inspect comments, paraIds, highlight spans, tracked changes, and generate a rebuttal JSON template.",
    )
    p_inspect.add_argument("input", help="Path to reviewer-annotated .docx manuscript.")
    p_inspect.add_argument(
        "-o",
        "--output",
        help="Write ready-to-fill JSON rebuttal manifest to this path (e.g. rebuttal.json).",
    )
    p_inspect.add_argument(
        "--init-template",
        dest="init_template",
        help="Alias for -o/--output: write ready-to-fill JSON rebuttal manifest.",
    )
    p_inspect.add_argument(
        "--format",
        choices=("table", "json", "markdown"),
        default="table",
        help="Terminal display format (default: table).",
    )
    p_inspect.add_argument(
        "--author",
        default="Author",
        help="Default reply author name for generated JSON template (default: 'Author').",
    )
    p_inspect.add_argument(
        "--initials",
        default="AU",
        help="Default reply author initials for generated JSON template (default: 'AU').",
    )

    # 2. apply
    p_apply = sub.add_parser(
        "apply",
        help="Losslessly apply threaded replies, Resolved statuses, text edits, and highlight spans.",
    )
    p_apply.add_argument("input", help="Source reviewer-annotated .docx file.")
    p_apply.add_argument("rebuttal_json", help="Path to JSON rebuttal specification.")
    p_apply.add_argument(
        "-o", "--output", required=True, help="Output path for revised .docx file."
    )
    p_apply.add_argument(
        "--author", help="Override reply author name from JSON metadata."
    )
    p_apply.add_argument(
        "--initials", help="Override reply author initials from JSON metadata."
    )
    p_apply.add_argument(
        "--append",
        action="store_true",
        help="Append an additional reply instead of idempotently updating an existing same-author reply.",
    )
    p_apply.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate and simulate all XML transformations without writing the output .docx.",
    )

    # 3. letter
    p_letter = sub.add_parser(
        "letter",
        help="Compile a submission-ready Point-by-Point Response to Reviewers (Markdown or LaTeX) from .docx threads.",
    )
    p_letter.add_argument("input", help="Path to replied/revised .docx file.")
    p_letter.add_argument(
        "-o",
        "--output",
        help="Output path (e.g. response_letter.md or response_letter.tex). Prints to stdout if omitted.",
    )
    p_letter.add_argument(
        "--format",
        choices=("markdown", "latex"),
        default=None,
        help="Output format ('markdown' or 'latex'; auto-detected from .tex extension if omitted).",
    )
    p_letter.add_argument(
        "--title",
        default="Point-by-Point Response to Reviewers",
        help="Document heading title.",
    )
    p_letter.add_argument(
        "--manuscript-id",
        default=None,
        help="Optional manuscript ID shown in the letter header (e.g. 'IEEE-TPAMI-2026-0192').",
    )
    p_letter.add_argument(
        "--group-by",
        choices=("reviewer", "document"),
        default="reviewer",
        help="Group responses by reviewer name (default) or manuscript paragraph order.",
    )

    # 4. verify
    p_verify = sub.add_parser(
        "verify",
        help="Verify OOXML well-formedness, comment/thread cross-references, field safety, and exact HIGHLIGHT spans.",
    )
    p_verify.add_argument("input", help="Path to .docx file to verify.")
    p_verify.add_argument(
        "--word-com",
        action="store_true",
        help="(Windows only) Also verify Comments.Count and 0 field errors via headless Microsoft Word/WPS COM.",
    )
    p_verify.add_argument(
        "--format",
        choices=("text", "json"),
        default="text",
        help="Output format (default: text).",
    )

    # 5. demo
    p_demo = sub.add_parser(
        "demo",
        help="Generate a synthetic academic manuscript, apply sample rebuttals, and export response letters in 3 seconds.",
    )
    p_demo.add_argument(
        "-d",
        "--dir",
        default="./demo_output",
        help="Target directory for generated demo files (default: ./demo_output).",
    )

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    _ensure_utf8_stdout()
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        if args.command == "inspect":
            report = inspect_docx(args.input)
            template_dest = args.output or args.init_template
            if template_dest:
                tpl = build_rebuttal_template(
                    report, author=args.author, initials=args.initials
                )
                dest_path = Path(template_dest)
                dest_path.parent.mkdir(parents=True, exist_ok=True)
                dest_path.write_text(
                    json.dumps(tpl, ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )

            if args.format == "json":
                print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
            elif args.format == "markdown":
                print(format_inspection_markdown(report))
            else:
                print(format_inspection_table(report))

            if template_dest:
                print(f"\n[OK] Wrote ready-to-fill rebuttal manifest -> {template_dest}")
            return 0

        if args.command == "apply":
            res = apply_rebuttal(
                input_path=args.input,
                spec_source=args.rebuttal_json,
                output_path=args.output,
                author=args.author,
                initials=args.initials,
                append=args.append,
                dry_run=args.dry_run,
            )
            mode_label = "DRY-RUN SIMULATION" if res.dry_run else "APPLIED LOSSLESSLY"
            print(f"[{mode_label}] {res.input_path} -> {res.output_path}")
            if res.bootstrapped_parts:
                print(f"Bootstrapped OOXML parts: {', '.join(res.bootstrapped_parts)}")
            if res.skipped_unfilled:
                print(f"Skipped unfilled template slots: {res.skipped_unfilled}")
            print("-" * 88)
            for act in res.actions:
                res_str = "RESOLVED ✓" if act.resolved else "OPEN ○    "
                edits = []
                if act.reply_action != "none":
                    edits.append(f"reply={act.reply_action}(id={act.reply_comment_id})")
                if act.text_replaced:
                    edits.append("text=revised")
                if act.highlight_reanchored:
                    edits.append("anchor=split")
                edits_str = ", ".join(edits) if edits else "status-only"
                print(
                    f"  parent_id={act.parent_comment_id:<2} para_id={act.parent_para_id} | "
                    f"{res_str} | {edits_str} | HIGHLIGHT='{act.final_highlight}'"
                )
            if res.verification is not None:
                print("-" * 88)
                v_badge = "PASS ✓" if res.verification.valid else "FAIL ✗"
                print(
                    f"Built-in Verification: {v_badge} "
                    f"({res.verification.xml_parts_checked} XML parts valid, "
                    f"{res.verification.total_comments} comments verified, "
                    f"{len(res.verification.issues)} issues)"
                )
                if not res.verification.valid:
                    for issue in res.verification.issues:
                        print(f"  [{issue.severity.upper()}] {issue.code}: {issue.message}")
                    return 2
            return 0

        if args.command == "letter":
            fmt = args.format
            if fmt is None:
                if args.output and str(args.output).lower().endswith(".tex"):
                    fmt = "latex"
                else:
                    fmt = "markdown"
            letter_text = generate_response_letter(
                docx_path=args.input,
                output_path=args.output,
                fmt=fmt,
                title=args.title,
                manuscript_id=args.manuscript_id,
                group_by=args.group_by,
            )
            if args.output:
                print(
                    f"[OK] Generated {fmt.upper()} Point-by-Point Response Letter -> {args.output}"
                )
            else:
                print(letter_text, end="")
            return 0

        if args.command == "verify":
            report = verify_docx(args.input, check_word_com=args.word_com)
            if args.format == "json":
                print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
            else:
                print(format_verification_report(report))
            return 0 if report.valid else 2

        if args.command == "demo":
            paths = run_demo(args.dir)
            print("docx-rebuttal 3-Second Academic Demo Complete!")
            print("-" * 72)
            print(f"  1. Original annotated manuscript : {paths['sample_docx']}")
            print(f"  2. Filled rebuttal JSON manifest : {paths['rebuttal_json']}")
            print(f"  3. Patched & replied manuscript  : {paths['revised_docx']}")
            print(f"  4. Response Letter (Markdown)    : {paths['letter_md']}")
            print(f"  5. Response Letter (LaTeX)       : {paths['letter_tex']}")
            print("-" * 72)
            v_rep = verify_docx(paths["revised_docx"])
            print(format_verification_report(v_rep))
            return 0

    except DocxRebuttalError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1

    return 0
