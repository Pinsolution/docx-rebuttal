"""OOXML structural & cross-reference integrity verifier (+ optional headless Word COM check)."""

from __future__ import annotations

import os
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

from .inspect_doc import (
    W14_PARA_ID,
    W15_COMMENT_EX,
    W15_PARA_ID,
    W15_PARA_ID_PARENT,
    W_COMMENT,
    W_COMMENT_RANGE_END,
    W_COMMENT_RANGE_START,
    W_COMMENT_REF,
    W_FLD_CHAR,
    W_FLD_CHAR_TYPE,
    W_ID,
    W_P,
    extract_comment_text_and_para_id,
    inspect_docx,
)
from .models import (
    DocxRebuttalError,
    HighlightSpanSummary,
    VerificationIssue,
    VerificationReport,
)
from .ooxml import (
    CT_COMMENTS,
    CT_COMMENTS_EXTENDED,
    CT_PEOPLE,
    REL_COMMENTS,
    REL_COMMENTS_EXTENDED,
    REL_PEOPLE,
    DocxPackage,
    extract_root_xmlns,
    is_valid_para_id,
    qn,
)


def _check_unbound_ignorable_prefixes(part_name: str, raw_bytes: bytes, root: ET.Element) -> list[VerificationIssue]:
    """Ensure every prefix listed in `mc:Ignorable` is declared with `xmlns:<prefix>` on root."""
    issues: list[VerificationIssue] = []
    ign = root.get(qn("mc", "Ignorable"))
    if not ign:
        return issues
    declared = extract_root_xmlns(raw_bytes)
    for pfx in ign.split():
        if pfx not in declared:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="UNBOUND_IGNORABLE_PREFIX",
                    message=(
                        f"{part_name}: mc:Ignorable references prefix '{pfx}', "
                        f"but xmlns:{pfx} is missing on the root element (causes Word repair error)."
                    ),
                )
            )
    return issues


def _run_word_com_verification(docx_path: Path, expected_comments: int) -> tuple[int, int, list[VerificationIssue]]:
    """Open a temporary copy in headless Windows Word/WPS COM to verify comment count & field updates."""
    issues: list[VerificationIssue] = []
    try:
        import win32com.client  # type: ignore[import-untyped]
    except ImportError as exc:
        raise DocxRebuttalError(
            "--word-com requires pywin32 on Windows (`pip install pywin32`)."
        ) from exc

    tmp_dir = Path(tempfile.mkdtemp(prefix="docx_rebuttal_com_"))
    probe_path = tmp_dir / docx_path.name
    shutil.copy2(docx_path, probe_path)

    word = None
    doc = None
    comments_count = 0
    field_errors = 0
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(probe_path.resolve()), ReadOnly=True, AddToRecentFiles=False)
        doc.Fields.Update()
        for fld in doc.Fields:
            res_txt = str(fld.Result.Text or "")
            if "Error!" in res_txt or "错误!" in res_txt or "错误！" in res_txt:
                field_errors += 1
        comments_count = int(doc.Comments.Count)
        if comments_count != expected_comments:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="WORD_COM_COMMENT_COUNT_MISMATCH",
                    message=(
                        f"Word COM reported Comments.Count={comments_count}, "
                        f"expected {expected_comments}."
                    ),
                )
            )
        if field_errors > 0:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="WORD_COM_FIELD_ERRORS",
                    message=f"Word COM Fields.Update() detected {field_errors} broken cross-reference field(s).",
                )
            )
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                # WPS Office auto-exits its COM server when the last document closes
                pass
        shutil.rmtree(tmp_dir, ignore_errors=True)

    return comments_count, field_errors, issues


def verify_docx(path: str | Path, check_word_com: bool = False) -> VerificationReport:
    """Validate OOXML well-formedness, comment/thread cross-references, field safety, and highlight spans."""
    docx_path = Path(path)
    pkg = DocxPackage.open(docx_path)
    issues: list[VerificationIssue] = []
    xml_parts_checked = 0

    # 1. Parse every XML & .rels entry in the archive and verify mc:Ignorable bindings
    for name in pkg.namelist():
        if name.endswith(".xml") or name.endswith(".rels"):
            raw = pkg.read_bytes(name)
            try:
                root = ET.fromstring(raw)
                xml_parts_checked += 1
                issues.extend(_check_unbound_ignorable_prefixes(name, raw, root))
            except ET.ParseError as exc:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="MALFORMED_XML",
                        message=f"Failed to parse XML part '{name}': {exc}",
                    )
                )

    # Return early if core XML is malformed
    if any(i.code == "MALFORMED_XML" for i in issues):
        return VerificationReport(
            file_path=str(docx_path),
            valid=False,
            xml_parts_checked=xml_parts_checked,
            root_comments=0,
            reply_comments=0,
            total_comments=0,
            issues=issues,
        )

    # 2. Check package relationships and [Content_Types].xml overrides
    ct_root = ET.fromstring(pkg.read_bytes("[Content_Types].xml"))
    ct_overrides = {
        child.get("PartName"): child.get("ContentType")
        for child in ct_root
        if child.tag.endswith("Override")
    }
    rels_types: set[str] = set()
    if pkg.has_part("word/_rels/document.xml.rels"):
        rels_root = ET.fromstring(pkg.read_bytes("word/_rels/document.xml.rels"))
        rels_types = {
            child.get("Type", "")
            for child in rels_root
            if child.tag.endswith("Relationship")
        }

    expected_registrations = [
        ("word/comments.xml", "/word/comments.xml", CT_COMMENTS, REL_COMMENTS),
        (
            "word/commentsExtended.xml",
            "/word/commentsExtended.xml",
            CT_COMMENTS_EXTENDED,
            REL_COMMENTS_EXTENDED,
        ),
        ("word/people.xml", "/word/people.xml", CT_PEOPLE, REL_PEOPLE),
    ]
    for part_rel, part_abs, expected_ct, expected_rel in expected_registrations:
        if pkg.has_part(part_rel):
            if ct_overrides.get(part_abs) != expected_ct:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="MISSING_CONTENT_TYPE",
                        message=f"Part '{part_rel}' is missing Override '{expected_ct}' in [Content_Types].xml.",
                    )
                )
            if expected_rel not in rels_types:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="MISSING_DOCUMENT_REL",
                        message=f"Part '{part_rel}' is missing Relationship '{expected_rel}' in document.xml.rels.",
                    )
                )

    doc_root, _ = pkg.read_xml("word/document.xml")

    # 3. Collect document.xml comment markers, ordering, and field-safety boundaries
    range_starts_order: dict[str, int] = {}
    range_ends_order: dict[str, int] = {}
    comment_refs_order: dict[str, int] = {}
    comment_ref_para: dict[str, ET.Element] = {}

    parent_map = {child: parent for parent in doc_root.iter() for child in parent}

    def _enclosing_p(node: ET.Element) -> ET.Element | None:
        cur: ET.Element | None = node
        while cur is not None:
            if cur.tag == W_P:
                return cur
            cur = parent_map.get(cur)
        return None

    seq = 0
    field_depth = 0
    for elem in doc_root.iter():
        seq += 1
        if elem.tag == W_FLD_CHAR:
            ftype = elem.get(W_FLD_CHAR_TYPE)
            if ftype == "begin":
                field_depth += 1
            elif ftype == "end":
                field_depth = max(0, field_depth - 1)
        elif elem.tag == W_COMMENT_RANGE_START:
            cid = elem.get(W_ID, "")
            if cid in range_starts_order:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="DUPLICATE_RANGE_START",
                        message=f"Duplicate <w:commentRangeStart w:id='{cid}'/> in word/document.xml.",
                    )
                )
            range_starts_order[cid] = seq
            if field_depth > 0:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="MARKER_INSIDE_COMPLEX_FIELD",
                        message=f"<w:commentRangeStart w:id='{cid}'/> is trapped inside a complex field (w:fldChar).",
                    )
                )
        elif elem.tag == W_COMMENT_RANGE_END:
            cid = elem.get(W_ID, "")
            if cid in range_ends_order:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="DUPLICATE_RANGE_END",
                        message=f"Duplicate <w:commentRangeEnd w:id='{cid}'/> in word/document.xml.",
                    )
                )
            range_ends_order[cid] = seq
            if field_depth > 0:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="MARKER_INSIDE_COMPLEX_FIELD",
                        message=f"<w:commentRangeEnd w:id='{cid}'/> is trapped inside a complex field (w:fldChar).",
                    )
                )
        elif elem.tag == W_COMMENT_REF:
            cid = elem.get(W_ID, "")
            if cid in comment_refs_order:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="DUPLICATE_COMMENT_REF",
                        message=f"Duplicate <w:commentReference w:id='{cid}'/> in word/document.xml.",
                    )
                )
            comment_refs_order[cid] = seq
            p = _enclosing_p(elem)
            if p is not None:
                comment_ref_para[cid] = p
            if field_depth > 0:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="MARKER_INSIDE_COMPLEX_FIELD",
                        message=f"<w:commentReference w:id='{cid}'/> is trapped inside a complex field (w:fldChar).",
                    )
                )

    # 4. Cross-check word/comments.xml and word/commentsExtended.xml
    comment_ids: set[str] = set()
    pid_to_cid: dict[str, str] = {}
    if pkg.has_part("word/comments.xml"):
        comments_root, _ = pkg.read_xml("word/comments.xml")
        has_ext = pkg.has_part("word/commentsExtended.xml")
        for c_elem in comments_root.findall(W_COMMENT):
            cid = c_elem.get(W_ID, "")
            if cid in comment_ids:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="DUPLICATE_COMMENT_ID",
                        message=f"Duplicate <w:comment w:id='{cid}'> in word/comments.xml.",
                    )
                )
            comment_ids.add(cid)
            _, pid = extract_comment_text_and_para_id(c_elem)
            if pid:
                if not is_valid_para_id(pid):
                    issues.append(
                        VerificationIssue(
                            severity="error",
                            code="INVALID_PARA_ID",
                            message=f"Comment id='{cid}' has out-of-range or invalid w14:paraId='{pid}'.",
                        )
                    )
                if pid in pid_to_cid:
                    issues.append(
                        VerificationIssue(
                            severity="error",
                            code="DUPLICATE_COMMENT_PARA_ID",
                            message=f"Duplicate comment last-paragraph w14:paraId='{pid}' on comments '{pid_to_cid[pid]}' and '{cid}'.",
                        )
                    )
                pid_to_cid[pid] = cid
            elif has_ext:
                issues.append(
                    VerificationIssue(
                        severity="warning",
                        code="MISSING_PARA_ID",
                        message=f"Comment id='{cid}' lacks w14:paraId while commentsExtended.xml is present.",
                    )
                )

            if cid not in comment_refs_order:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="UNANCHORED_COMMENT",
                        message=f"Comment id='{cid}' in word/comments.xml has no <w:commentReference> in word/document.xml.",
                    )
                )

    for cid in comment_refs_order:
        if cid not in comment_ids:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="DANGLING_COMMENT_REF",
                    message=f"<w:commentReference w:id='{cid}'/> in document.xml has no matching <w:comment>.",
                )
            )

    for cid, s_pos in range_starts_order.items():
        if cid not in comment_ids:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="DANGLING_RANGE_START",
                    message=f"<w:commentRangeStart w:id='{cid}'/> has no matching <w:comment>.",
                )
            )
        if cid not in range_ends_order:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="UNCLOSED_COMMENT_RANGE",
                    message=f"<w:commentRangeStart w:id='{cid}'/> has no matching <w:commentRangeEnd/>.",
                )
            )
        elif range_ends_order[cid] < s_pos:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="REVERSED_COMMENT_RANGE",
                    message=f"Comment id='{cid}' has commentRangeEnd before commentRangeStart.",
                )
            )

    for cid in range_ends_order:
        if cid not in range_starts_order:
            issues.append(
                VerificationIssue(
                    severity="error",
                    code="ORPHAN_RANGE_END",
                    message=f"<w:commentRangeEnd w:id='{cid}'/> has no matching <w:commentRangeStart/>.",
                )
            )

    if pkg.has_part("word/commentsExtended.xml"):
        ext_root, _ = pkg.read_xml("word/commentsExtended.xml")
        seen_ext_pids: set[str] = set()
        parent_links: dict[str, str] = {}
        for cex in ext_root.findall(W15_COMMENT_EX):
            pid = (cex.get(W15_PARA_ID) or "").upper()
            if pid in seen_ext_pids:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="DUPLICATE_COMMENT_EX",
                        message=f"Duplicate <w15:commentEx w15:paraId='{pid}'/> in commentsExtended.xml.",
                    )
                )
            seen_ext_pids.add(pid)
            if pid not in pid_to_cid:
                issues.append(
                    VerificationIssue(
                        severity="error",
                        code="DANGLING_COMMENT_EX",
                        message=f"<w15:commentEx w15:paraId='{pid}'/> does not match any comment's last paragraph in comments.xml.",
                    )
                )
            parent_pid = (cex.get(W15_PARA_ID_PARENT) or "").upper()
            if parent_pid:
                parent_links[pid] = parent_pid
                if parent_pid not in pid_to_cid:
                    issues.append(
                        VerificationIssue(
                            severity="error",
                            code="DANGLING_PARENT_PARA_ID",
                            message=f"<w15:commentEx w15:paraId='{pid}'/> references unknown w15:paraIdParent='{parent_pid}'.",
                        )
                    )
                elif pid in pid_to_cid and parent_pid in pid_to_cid:
                    child_cid = pid_to_cid[pid]
                    par_cid = pid_to_cid[parent_pid]
                    if (
                        child_cid in comment_refs_order
                        and par_cid in comment_refs_order
                    ):
                        if comment_ref_para.get(child_cid) is not comment_ref_para.get(par_cid):
                            issues.append(
                                VerificationIssue(
                                    severity="warning",
                                    code="REPLY_REF_DIFFERENT_PARAGRAPH",
                                    message=(
                                        f"Reply id='{child_cid}' commentReference is not in the same paragraph "
                                        f"as parent id='{par_cid}'."
                                    ),
                                )
                            )
                        elif comment_refs_order[child_cid] < comment_refs_order[par_cid]:
                            issues.append(
                                VerificationIssue(
                                    severity="error",
                                    code="WPS_MISALIGNED_REPLY_ORDER",
                                    message=(
                                        f"Reply id='{child_cid}' commentReference precedes parent id='{par_cid}' "
                                        f"(causes off-by-one reply misalignment in WPS Office)."
                                    ),
                                )
                            )

        # Cycle check
        for pid in parent_links:
            visited: set[str] = set()
            cur = pid
            while cur in parent_links:
                if cur in visited:
                    issues.append(
                        VerificationIssue(
                            severity="error",
                            code="COMMENT_THREAD_CYCLE",
                            message=f"Cycle detected in commentsExtended.xml involving paraId='{pid}'.",
                        )
                    )
                    break
                visited.add(cur)
                cur = parent_links[cur]

    inspection = inspect_docx(docx_path)
    highlights = [
        HighlightSpanSummary(
            comment_id=t.comment_id,
            para_id=t.para_id,
            author=t.author,
            resolved=t.resolved,
            reply_count=len(t.replies),
            highlight=t.anchor_text,
            has_complex_field=t.has_complex_field,
        )
        for t in inspection.threads
    ]

    root_count = len(inspection.threads)
    reply_count = sum(len(t.replies) for t in inspection.threads)
    total_count = root_count + reply_count

    com_checked = False
    com_comments: int | None = None
    com_field_errors: int | None = None
    if check_word_com:
        if os.name != "nt":
            raise DocxRebuttalError("--word-com is only available on Windows with Microsoft Word/WPS installed.")
        com_checked = True
        com_comments, com_field_errors, com_issues = _run_word_com_verification(
            docx_path, expected_comments=total_count
        )
        issues.extend(com_issues)

    is_valid = not any(i.severity == "error" for i in issues)
    return VerificationReport(
        file_path=str(docx_path),
        valid=is_valid,
        xml_parts_checked=xml_parts_checked,
        root_comments=root_count,
        reply_comments=reply_count,
        total_comments=total_count,
        highlights=highlights,
        issues=issues,
        word_com_checked=com_checked,
        word_com_comments_count=com_comments,
        word_com_field_errors=com_field_errors,
    )


def format_verification_report(report: VerificationReport) -> str:
    """Format a `VerificationReport` for crisp terminal output."""
    status = "PASS ✓" if report.valid else "FAIL ✗"
    lines: list[str] = [
        f"OOXML Verification : {status} ({report.file_path})",
        f"XML Parts Checked  : {report.xml_parts_checked} well-formed XML/rels parts",
        f"Comment Inventory  : {report.root_comments} root threads + {report.reply_comments} replies = {report.total_comments} total",
    ]
    if report.word_com_checked:
        lines.append(
            f"Word COM Check     : Comments.Count={report.word_com_comments_count} | "
            f"Field Errors={report.word_com_field_errors}"
        )
    lines.append("-" * 88)
    for h in report.highlights:
        res_badge = "RESOLVED ✓" if h.resolved else "OPEN ○    "
        field_tag = " [REF-FIELD SAFE]" if h.has_complex_field else ""
        lines.append(
            f"  [id={h.comment_id:<2} para_id={h.para_id or '-':<8}] {res_badge} | "
            f"replies={h.reply_count} | HIGHLIGHT='{h.highlight}'{field_tag}"
        )
    if report.issues:
        lines.append("-" * 88)
        lines.append("Issues:")
        for issue in report.issues:
            lines.append(f"  [{issue.severity.upper()}] {issue.code}: {issue.message}")
    return "\n".join(lines)
