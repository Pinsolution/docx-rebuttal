"""Point-by-Point Response to Reviewers generator (Markdown & LaTeX) directly from .docx threads."""

from __future__ import annotations

from collections import OrderedDict
from pathlib import Path

from .inspect_doc import inspect_docx
from .models import CommentThread, DocxRebuttalError, InspectionReport


def _highlight_excerpt_markdown(context: str, anchor: str) -> str:
    if not context:
        return f"**{anchor}**" if anchor else "*(No manuscript excerpt)*"
    if not anchor:
        return context
    idx = context.find(anchor)
    if idx == -1:
        return f"{context} *(Anchor: **{anchor}**)*"
    return f"{context[:idx]}**{anchor}**{context[idx + len(anchor):]}"


_LATEX_ESCAPES = {
    "\\": r"\textbackslash{}",
    "&": r"\&",
    "%": r"\%",
    "$": r"\$",
    "#": r"\#",
    "_": r"\_",
    "{": r"\{",
    "}": r"\}",
    "~": r"\textasciitilde{}",
    "^": r"\textasciicircum{}",
}


def _escape_latex(text: str) -> str:
    return "".join(_LATEX_ESCAPES.get(ch, ch) for ch in text)


def _highlight_excerpt_latex(context: str, anchor: str) -> str:
    if not context:
        return rf"\hl{{{_escape_latex(anchor)}}}" if anchor else r"\textit{(No manuscript excerpt)}"
    if not anchor:
        return _escape_latex(context)
    idx = context.find(anchor)
    if idx == -1:
        return rf"{_escape_latex(context)} (\textbf{{{_escape_latex(anchor)}}})"
    prefix = _escape_latex(context[:idx])
    mid = _escape_latex(anchor)
    suffix = _escape_latex(context[idx + len(anchor) :])
    return rf"{prefix}\hl{{{mid}}}{suffix}"


def _group_threads(
    threads: list[CommentThread], group_by: str
) -> list[tuple[str, list[CommentThread]]]:
    if group_by == "document":
        return [("Manuscript Order", list(threads))]
    if group_by != "reviewer":
        raise DocxRebuttalError(f"Unsupported group_by='{group_by}'. Choose 'reviewer' or 'document'.")
    grouped: OrderedDict[str, list[CommentThread]] = OrderedDict()
    for t in threads:
        reviewer_name = t.author or "Reviewer"
        grouped.setdefault(reviewer_name, []).append(t)
    return list(grouped.items())


def render_markdown_letter(
    report: InspectionReport,
    title: str = "Point-by-Point Response to Reviewers",
    manuscript_id: str | None = None,
    group_by: str = "reviewer",
) -> str:
    """Compile a submission-ready Markdown Point-by-Point Response Letter."""
    total = len(report.threads)
    resolved = report.resolved_count
    pending = total - resolved

    lines: list[str] = [f"# {title}", ""]
    if manuscript_id:
        lines.append(f"**Manuscript ID**: `{manuscript_id}`  ")
    lines.append(f"**Source Manuscript**: `{Path(report.file_path).name}`  ")
    lines.append(
        f"**Summary**: {total} Reviewer Comment(s) — "
        f"**{resolved} Resolved (✓)**, **{pending} Open (○)**"
    )
    lines.extend(
        [
            "",
            "We sincerely thank the editor and reviewers for their constructive comments and suggestions. "
            "Below we provide a point-by-point response to each comment, along with the exact revised "
            "excerpts highlighted in the updated manuscript.",
            "",
            "---",
            "",
        ]
    )

    groups = _group_threads(report.threads, group_by=group_by)
    for g_idx, (group_title, items) in enumerate(groups, start=1):
        heading = (
            f"## Responses to {group_title}"
            if group_by == "reviewer"
            else "## Point-by-Point Responses"
        )
        lines.append(heading)
        lines.append("")

        for c_idx, t in enumerate(items, start=1):
            label = f"{g_idx}.{c_idx}" if group_by == "reviewer" else f"{c_idx}"
            badge = "Resolved ✓" if t.resolved else "Open / Pending ○"
            pid_note = f" (`para_id: {t.para_id}`)" if t.para_id else ""
            reviewer_prefix = f" — *{t.author}*" if group_by == "document" and t.author else ""
            lines.append(f"### Comment {label}{reviewer_prefix} [{badge}]{pid_note}")
            lines.append("")
            for c_line in (t.text.splitlines() or [t.text]):
                lines.append(f"> {c_line}")
            lines.append("")

            if t.replies:
                for r_idx, rep in enumerate(t.replies):
                    header = (
                        f"**Author Response ({rep.author}):**"
                        if len(t.replies) > 1
                        else "**Author Response:**"
                    )
                    lines.append(header)
                    lines.append("")
                    lines.append(rep.text)
                    if r_idx < len(t.replies) - 1:
                        lines.append("")
            else:
                lines.append("**Author Response:** *(Pending response)*")
            lines.append("")

            if t.paragraph_context or t.anchor_text:
                excerpt = _highlight_excerpt_markdown(t.paragraph_context, t.anchor_text)
                loc = (
                    f" (Paragraph {t.paragraph_index + 1})"
                    if t.paragraph_index is not None
                    else ""
                )
                lines.append(f"**Revised Manuscript Excerpt{loc}:**")
                lines.append(f"> {excerpt}")
                lines.append("")

            lines.append("---")
            lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def render_latex_letter(
    report: InspectionReport,
    title: str = "Point-by-Point Response to Reviewers",
    manuscript_id: str | None = None,
    group_by: str = "reviewer",
) -> str:
    """Compile a standalone, submission-ready LaTeX Point-by-Point Response Letter."""
    total = len(report.threads)
    resolved = report.resolved_count
    pending = total - resolved

    ms_line = (
        rf"\textbf{{Manuscript ID:}} \texttt{{{_escape_latex(manuscript_id)}}} \\" + "\n"
        if manuscript_id
        else ""
    )

    lines: list[str] = [
        r"\documentclass[11pt,a4paper]{article}",
        r"\usepackage[utf8]{inputenc}",
        r"\usepackage[T1]{fontenc}",
        r"\usepackage[margin=1in]{geometry}",
        r"\usepackage{xcolor}",
        r"\usepackage{soul}",
        r"\usepackage{enumitem}",
        r"\usepackage{hyperref}",
        r"\definecolor{hlamber}{HTML}{FEF08A}",
        r"\definecolor{resolvedgreen}{HTML}{15803D}",
        r"\definecolor{pendingamber}{HTML}{B45309}",
        r"\sethlcolor{hlamber}",
        r"\setlength{\parskip}{0.5em}",
        r"\setlength{\parindent}{0pt}",
        "",
        rf"\title{{{_escape_latex(title)}}}",
        r"\date{\today}",
        r"\begin{document}",
        r"\maketitle",
        "",
        r"\noindent",
        ms_line.rstrip(),
        rf"\textbf{{Source Manuscript:}} \texttt{{{_escape_latex(Path(report.file_path).name)}}} \\",
        rf"\textbf{{Summary:}} {total} Reviewer Comment(s) --- "
        rf"\textcolor{{resolvedgreen}}{{\textbf{{{resolved} Resolved}}}} / "
        rf"\textcolor{{pendingamber}}{{\textbf{{{pending} Open}}}}",
        "",
        r"\vspace{0.75em}",
        r"We sincerely thank the editor and reviewers for their constructive comments and suggestions. "
        r"Below we provide a point-by-point response to each comment, together with the exact revised "
        r"manuscript excerpts highlighted in yellow.",
        r"\hrulefill",
        "",
    ]

    groups = _group_threads(report.threads, group_by=group_by)
    for g_idx, (group_title, items) in enumerate(groups, start=1):
        sec_title = (
            f"Responses to {_escape_latex(group_title)}"
            if group_by == "reviewer"
            else "Point-by-Point Responses"
        )
        lines.append(rf"\section*{{{sec_title}}}")
        lines.append("")

        for c_idx, t in enumerate(items, start=1):
            label = f"{g_idx}.{c_idx}" if group_by == "reviewer" else f"{c_idx}"
            status_tex = (
                r"\textcolor{resolvedgreen}{[Resolved $\checkmark$]}"
                if t.resolved
                else r"\textcolor{pendingamber}{[Open $\circ$]}"
            )
            lines.append(rf"\subsection*{{Comment {label} {status_tex}}}")
            lines.append(r"\begin{quote}")
            lines.append(rf"\textit{{{_escape_latex(t.text)}}}")
            lines.append(r"\end{quote}")

            if t.replies:
                for rep in t.replies:
                    lines.append(
                        rf"\textbf{{Author Response ({_escape_latex(rep.author)}):}}\\"
                    )
                    paragraphs = [
                        _escape_latex(p) for p in rep.text.splitlines() if p.strip()
                    ] or [_escape_latex(rep.text)]
                    lines.append("\n\n".join(paragraphs))
                    lines.append("")
            else:
                lines.append(r"\textbf{Author Response:} \textit{(Pending response)}")
                lines.append("")

            if t.paragraph_context or t.anchor_text:
                excerpt_tex = _highlight_excerpt_latex(t.paragraph_context, t.anchor_text)
                lines.append(r"\textbf{Revised Manuscript Excerpt:}")
                lines.append(r"\begin{quote}")
                lines.append(excerpt_tex)
                lines.append(r"\end{quote}")

            lines.append(r"\hrulefill")
            lines.append("")

    lines.append(r"\end{document}")
    return "\n".join(line for line in lines if line is not None) + "\n"


def generate_response_letter(
    docx_path: str | Path,
    output_path: str | Path | None = None,
    fmt: str = "markdown",
    title: str = "Point-by-Point Response to Reviewers",
    manuscript_id: str | None = None,
    group_by: str = "reviewer",
) -> str:
    """Inspect a `.docx` file and compile a Markdown or LaTeX Point-by-Point Response Letter."""
    report = inspect_docx(docx_path)
    fmt_norm = fmt.lower().strip()
    if fmt_norm in ("markdown", "md"):
        content = render_markdown_letter(
            report, title=title, manuscript_id=manuscript_id, group_by=group_by
        )
    elif fmt_norm in ("latex", "tex"):
        content = render_latex_letter(
            report, title=title, manuscript_id=manuscript_id, group_by=group_by
        )
    else:
        raise DocxRebuttalError(f"Unsupported letter format '{fmt}'. Choose 'markdown' or 'latex'.")

    if output_path is not None:
        dest = Path(output_path)
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(content, encoding="utf-8")
    return content
