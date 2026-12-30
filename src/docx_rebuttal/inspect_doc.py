"""Read-only OOXML inspector and rebuttal template builder for Word/WPS .docx files."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

from .models import (
    CommentThread,
    InspectionReport,
    PersonInfo,
    ReplyInfo,
    TrackedChangeInfo,
)
from .ooxml import DocxPackage, qn

W_P = qn("w", "p")
W_R = qn("w", "r")
W_T = qn("w", "t")
W_TAB = qn("w", "tab")
W_BR = qn("w", "br")
W_DEL = qn("w", "del")
W_INS = qn("w", "ins")
W_DEL_TEXT = qn("w", "delText")
W_FLD_CHAR = qn("w", "fldChar")
W_FLD_CHAR_TYPE = qn("w", "fldCharType")
W_COMMENT = qn("w", "comment")
W_COMMENT_RANGE_START = qn("w", "commentRangeStart")
W_COMMENT_RANGE_END = qn("w", "commentRangeEnd")
W_COMMENT_REF = qn("w", "commentReference")
W_ID = qn("w", "id")
W_AUTHOR = qn("w", "author")
W_INITIALS = qn("w", "initials")
W_DATE = qn("w", "date")
W14_PARA_ID = qn("w14", "paraId")
W15_COMMENT_EX = qn("w15", "commentEx")
W15_PARA_ID = qn("w15", "paraId")
W15_PARA_ID_PARENT = qn("w15", "paraIdParent")
W15_DONE = qn("w15", "done")
W15_PERSON = qn("w15", "person")
W15_AUTHOR = qn("w15", "author")
W15_PRESENCE_INFO = qn("w15", "presenceInfo")
W15_PROVIDER_ID = qn("w15", "providerId")
W15_USER_ID = qn("w15", "userId")


def extract_visible_text(elem: ET.Element) -> str:
    """Extract visible plain text from an OOXML subtree, skipping `<w:del>` and `<w:instrText>`."""
    parts: list[str] = []

    def _walk(node: ET.Element) -> None:
        if node.tag == W_DEL:
            return
        if node.tag == W_T and node.text:
            parts.append(node.text)
        elif node.tag == W_TAB:
            parts.append("\t")
        elif node.tag == W_BR:
            parts.append("\n")
        for child in node:
            _walk(child)

    _walk(elem)
    return "".join(parts)


def extract_deleted_text(elem: ET.Element) -> str:
    """Extract deleted text (`<w:delText>`) inside a `<w:del>` element."""
    parts: list[str] = []
    for child in elem.iter():
        if child.tag == W_DEL_TEXT and child.text:
            parts.append(child.text)
        elif child.tag == W_TAB:
            parts.append("\t")
    return "".join(parts)


def extract_comment_text_and_para_id(comment_elem: ET.Element) -> tuple[str, str | None]:
    """Return `(joined_text, last_paragraph_para_id)` for a `<w:comment>` element."""
    paragraphs = [child for child in comment_elem if child.tag == W_P]
    if not paragraphs:
        return extract_visible_text(comment_elem).strip(), None

    para_texts = [extract_visible_text(p) for p in paragraphs]
    last_pid = paragraphs[-1].get(W14_PARA_ID)
    return "\n".join(para_texts).strip(), (last_pid.upper() if last_pid else None)


def _extract_anchors_and_context(
    doc_root: ET.Element,
) -> dict[str, dict[str, Any]]:
    """Scan `word/document.xml` once to capture exact highlighted spans and paragraph contexts."""
    parent_map: dict[ET.Element, ET.Element] = {
        child: parent for parent in doc_root.iter() for child in parent
    }
    all_paragraphs: list[ET.Element] = [elem for elem in doc_root.iter(W_P)]
    para_to_index: dict[ET.Element, int] = {p: idx for idx, p in enumerate(all_paragraphs)}

    def _enclosing_paragraph(node: ET.Element) -> ET.Element | None:
        cur: ET.Element | None = node
        while cur is not None:
            if cur.tag == W_P:
                return cur
            cur = parent_map.get(cur)
        return None

    active_ranges: dict[str, list[str]] = {}
    active_last_para: dict[str, ET.Element | None] = {}
    range_has_field: dict[str, bool] = {}
    seen_starts: set[str] = set()
    seen_ends: set[str] = set()
    completed_anchors: dict[str, str] = {}
    host_para_by_cid: dict[str, ET.Element] = {}

    field_depth = 0

    def _scan(node: ET.Element, in_del: bool = False) -> None:
        nonlocal field_depth
        if node.tag == W_DEL:
            in_del = True

        if node.tag == W_COMMENT_RANGE_START:
            cid = node.get(W_ID)
            if cid is not None:
                seen_starts.add(cid)
                active_ranges[cid] = []
                p = _enclosing_paragraph(node)
                active_last_para[cid] = p
                if p is not None and cid not in host_para_by_cid:
                    host_para_by_cid[cid] = p
                if field_depth > 0:
                    range_has_field[cid] = True
            return

        if node.tag == W_COMMENT_RANGE_END:
            cid = node.get(W_ID)
            if cid is not None:
                seen_ends.add(cid)
                if cid in active_ranges:
                    completed_anchors[cid] = "".join(active_ranges.pop(cid))
                    active_last_para.pop(cid, None)
                p = _enclosing_paragraph(node)
                if p is not None and cid not in host_para_by_cid:
                    host_para_by_cid[cid] = p
            return

        if node.tag == W_COMMENT_REF:
            cid = node.get(W_ID)
            if cid is not None:
                p = _enclosing_paragraph(node)
                if p is not None:
                    # Prefer commentReference paragraph as primary host paragraph
                    host_para_by_cid[cid] = p
            return

        if node.tag == W_FLD_CHAR:
            ftype = node.get(W_FLD_CHAR_TYPE)
            if ftype == "begin":
                field_depth += 1
                for cid in active_ranges:
                    range_has_field[cid] = True
            elif ftype == "end":
                field_depth = max(0, field_depth - 1)
            return

        if not in_del and active_ranges:
            if node.tag == W_P:
                for cid, chunks in active_ranges.items():
                    prev_p = active_last_para.get(cid)
                    if prev_p is not None and prev_p is not node and chunks:
                        chunks.append("\n")
                    active_last_para[cid] = node
            elif node.tag == W_T and node.text:
                for chunks in active_ranges.values():
                    chunks.append(node.text)
            elif node.tag == W_TAB:
                for chunks in active_ranges.values():
                    chunks.append("\t")
            elif node.tag == W_BR:
                for chunks in active_ranges.values():
                    chunks.append("\n")

        for child in node:
            _scan(child, in_del=in_del)

    _scan(doc_root)

    # Flush any unclosed ranges defensively
    for cid, chunks in active_ranges.items():
        completed_anchors[cid] = "".join(chunks)

    para_text_cache: dict[ET.Element, str] = {}
    para_field_cache: dict[ET.Element, bool] = {}

    all_cids = set(host_para_by_cid.keys()) | seen_starts | seen_ends
    result: dict[str, dict[str, Any]] = {}
    for cid in all_cids:
        host_p = host_para_by_cid.get(cid)
        p_idx = para_to_index.get(host_p) if host_p is not None else None
        p_pid = host_p.get(W14_PARA_ID) if host_p is not None else None
        if host_p is not None:
            if host_p not in para_text_cache:
                para_text_cache[host_p] = extract_visible_text(host_p)
                para_field_cache[host_p] = any(
                    fc.tag == W_FLD_CHAR for fc in host_p.iter(W_FLD_CHAR)
                )
            p_ctx = para_text_cache[host_p]
            p_has_field = para_field_cache[host_p]
        else:
            p_ctx = ""
            p_has_field = False

        anchor_txt = completed_anchors.get(cid, "")
        has_range = cid in seen_starts and cid in seen_ends
        collapsed = (not has_range) or (anchor_txt == "")

        result[cid] = {
            "anchor_text": anchor_txt,
            "anchor_collapsed": collapsed,
            "paragraph_index": p_idx,
            "paragraph_para_id": p_pid.upper() if p_pid else None,
            "paragraph_context": p_ctx,
            "has_complex_field": range_has_field.get(cid, False) or p_has_field,
        }
    return result


def _extract_tracked_changes(doc_root: ET.Element) -> list[TrackedChangeInfo]:
    """Extract all `<w:ins>` and `<w:del>` revisions in document order."""
    parent_map: dict[ET.Element, ET.Element] = {
        child: parent for parent in doc_root.iter() for child in parent
    }
    all_paragraphs = list(doc_root.iter(W_P))
    para_to_index = {p: idx for idx, p in enumerate(all_paragraphs)}

    def _para_idx(node: ET.Element) -> int | None:
        cur: ET.Element | None = node
        while cur is not None:
            if cur.tag == W_P:
                return para_to_index.get(cur)
            cur = parent_map.get(cur)
        return None

    changes: list[TrackedChangeInfo] = []
    for elem in doc_root.iter():
        if elem.tag == W_INS:
            changes.append(
                TrackedChangeInfo(
                    change_type="insert",
                    change_id=elem.get(W_ID, ""),
                    author=elem.get(W_AUTHOR, ""),
                    date=elem.get(W_DATE, ""),
                    text=extract_visible_text(elem),
                    paragraph_index=_para_idx(elem),
                )
            )
        elif elem.tag == W_DEL:
            changes.append(
                TrackedChangeInfo(
                    change_type="delete",
                    change_id=elem.get(W_ID, ""),
                    author=elem.get(W_AUTHOR, ""),
                    date=elem.get(W_DATE, ""),
                    text=extract_deleted_text(elem),
                    paragraph_index=_para_idx(elem),
                )
            )
    return changes


def _extract_people(pkg: DocxPackage) -> list[PersonInfo]:
    if not pkg.has_part("word/people.xml"):
        return []
    people_root, _ = pkg.read_xml("word/people.xml")
    people: list[PersonInfo] = []
    for person in people_root.findall(W15_PERSON):
        author = person.get(W15_AUTHOR, "")
        presence = person.find(W15_PRESENCE_INFO)
        provider_id = presence.get(W15_PROVIDER_ID) if presence is not None else None
        user_id = presence.get(W15_USER_ID) if presence is not None else None
        has_ext = any(child.tag != W15_PRESENCE_INFO for child in person)
        people.append(
            PersonInfo(
                author=author,
                provider_id=provider_id,
                user_id=user_id,
                has_custom_extension=has_ext,
            )
        )
    return people


def inspect_docx(path: str | Path) -> InspectionReport:
    """Inspect a `.docx` file's comments, threaded replies, anchors, tracked changes, and avatars."""
    pkg = DocxPackage.open(path)
    doc_root, _ = pkg.read_xml("word/document.xml")

    anchor_map = _extract_anchors_and_context(doc_root)
    tracked_changes = _extract_tracked_changes(doc_root)
    people = _extract_people(pkg)

    media_files = [
        {"name": name, "size_bytes": len(pkg.read_bytes(name))}
        for name in pkg.namelist()
        if name.startswith("word/media/") and not name.endswith("/")
    ]

    has_comments_xml = pkg.has_part("word/comments.xml")
    has_comments_ext = pkg.has_part("word/commentsExtended.xml")
    has_people_xml = pkg.has_part("word/people.xml")

    if not has_comments_xml:
        return InspectionReport(
            file_path=str(Path(path)),
            threads=[],
            tracked_changes=tracked_changes,
            people=people,
            has_comments_xml=False,
            has_comments_extended=has_comments_ext,
            has_people_xml=has_people_xml,
            media_files=media_files,
        )

    comments_root, _ = pkg.read_xml("word/comments.xml")

    # Parse extended comment states and parent links
    done_by_pid: dict[str, bool] = {}
    parent_by_pid: dict[str, str] = {}
    if has_comments_ext:
        ext_root, _ = pkg.read_xml("word/commentsExtended.xml")
        for cex in ext_root.findall(W15_COMMENT_EX):
            pid = (cex.get(W15_PARA_ID) or "").upper()
            if not pid:
                continue
            done_val = cex.get(W15_DONE, "0")
            done_by_pid[pid] = done_val in ("1", "true", "True")
            parent_pid = (cex.get(W15_PARA_ID_PARENT) or "").upper()
            if parent_pid:
                parent_by_pid[pid] = parent_pid

    # Determine document appearance order of comments via commentReference / commentRangeStart
    doc_order_cids: list[str] = []
    seen_order: set[str] = set()
    for elem in doc_root.iter():
        if elem.tag in (W_COMMENT_RANGE_START, W_COMMENT_REF):
            cid = elem.get(W_ID)
            if cid and cid not in seen_order:
                seen_order.add(cid)
                doc_order_cids.append(cid)
    order_rank = {cid: idx for idx, cid in enumerate(doc_order_cids)}

    raw_comments: list[dict[str, Any]] = []
    comment_by_pid: dict[str, dict[str, Any]] = {}

    for idx, c_elem in enumerate(comments_root.findall(W_COMMENT)):
        cid = c_elem.get(W_ID, str(idx))
        author = c_elem.get(W_AUTHOR, "")
        initials = c_elem.get(W_INITIALS, "")
        date = c_elem.get(W_DATE, "")
        text, pid = extract_comment_text_and_para_id(c_elem)
        entry = {
            "cid": cid,
            "pid": pid,
            "author": author,
            "initials": initials,
            "date": date,
            "text": text,
            "xml_order": idx,
            "doc_rank": order_rank.get(cid, 100_000 + idx),
        }
        raw_comments.append(entry)
        if pid:
            comment_by_pid[pid] = entry

    def _resolve_root_pid(pid: str) -> str | None:
        """Follow `paraIdParent` chain safely to its root parent `paraId`."""
        if pid not in parent_by_pid:
            return None
        visited = {pid}
        cur = parent_by_pid[pid]
        while cur in parent_by_pid and cur not in visited:
            visited.add(cur)
            if parent_by_pid[cur] in comment_by_pid:
                cur = parent_by_pid[cur]
            else:
                break
        return cur if cur in comment_by_pid else None

    threads_by_key: dict[str, CommentThread] = {}
    root_entries: list[tuple[str, dict[str, Any]]] = []
    reply_entries: list[tuple[str, dict[str, Any]]] = []

    for entry in raw_comments:
        pid = entry["pid"]
        root_pid = _resolve_root_pid(pid) if pid else None
        if root_pid is not None:
            reply_entries.append((root_pid, entry))
        else:
            key = pid if pid else f"cid:{entry['cid']}"
            root_entries.append((key, entry))

    root_entries.sort(key=lambda item: (item[1]["doc_rank"], item[1]["xml_order"]))

    for key, entry in root_entries:
        cid = entry["cid"]
        pid = entry["pid"]
        anc = anchor_map.get(cid, {})
        thread = CommentThread(
            comment_id=cid,
            para_id=pid,
            author=entry["author"],
            initials=entry["initials"],
            date=entry["date"],
            text=entry["text"],
            resolved=done_by_pid.get(pid, False) if pid else False,
            anchor_text=anc.get("anchor_text", ""),
            paragraph_index=anc.get("paragraph_index"),
            paragraph_para_id=anc.get("paragraph_para_id"),
            paragraph_context=anc.get("paragraph_context", ""),
            has_complex_field=anc.get("has_complex_field", False),
            anchor_collapsed=anc.get("anchor_collapsed", True),
            replies=[],
        )
        threads_by_key[key] = thread

    # Sort replies by document marker rank then XML insertion order
    reply_entries.sort(key=lambda item: (item[1]["doc_rank"], item[1]["xml_order"]))
    for root_pid, entry in reply_entries:
        parent_thread = threads_by_key.get(root_pid)
        if parent_thread is None:
            continue
        parent_thread.replies.append(
            ReplyInfo(
                comment_id=entry["cid"],
                para_id=entry["pid"],
                parent_para_id=parent_by_pid.get(entry["pid"], root_pid),
                author=entry["author"],
                initials=entry["initials"],
                date=entry["date"],
                text=entry["text"],
            )
        )

    return InspectionReport(
        file_path=str(Path(path)),
        threads=list(threads_by_key.values()),
        tracked_changes=tracked_changes,
        people=people,
        has_comments_xml=has_comments_xml,
        has_comments_extended=has_comments_ext,
        has_people_xml=has_people_xml,
        media_files=media_files,
    )


def build_rebuttal_template(
    report: InspectionReport,
    author: str = "Author",
    initials: str = "AU",
) -> dict[str, Any]:
    """Generate a ready-to-fill JSON rebuttal manifest for humans or AI agents."""
    items: list[dict[str, Any]] = []
    for thread in report.threads:
        existing_reply = thread.replies[-1].text if thread.replies else ""
        items.append(
            {
                "para_id": thread.para_id,
                "comment_id": thread.comment_id,
                "reviewer": thread.author,
                "date": thread.date,
                "reviewer_comment": thread.text,
                "original_anchor": thread.anchor_text,
                "paragraph_context": thread.paragraph_context,
                "has_complex_field": thread.has_complex_field,
                "reply": existing_reply,
                "resolved": True if not thread.replies else thread.resolved,
                "replace_text": None,
                "highlight_phrase": None,
            }
        )
    return {
        "meta": {
            "source_file": Path(report.file_path).name,
            "author": author,
            "initials": initials,
            "instructions": (
                "Fill in 'reply', set 'resolved' (true = Resolved/已解决, false = Unresolved/未解决), "
                "and optionally set 'replace_text' ({'old': '...', 'new': '...'}) and "
                "'highlight_phrase' ('exact revised phrase') to revise and re-highlight the manuscript in-place."
            ),
        },
        "rebuttals": items,
    }


def _truncate(text: str, limit: int = 72) -> str:
    clean = " ".join(text.split())
    if len(clean) <= limit:
        return clean
    return clean[: limit - 1] + "…"


def format_inspection_table(report: InspectionReport) -> str:
    """Render a crisp terminal overview of comments, highlights, replies, tracked changes, and avatars."""
    lines: list[str] = []
    lines.append(f"Manuscript : {report.file_path}")
    lines.append(
        f"Threads    : {len(report.threads)} root comments "
        f"({report.resolved_count} resolved ✓, {len(report.threads) - report.resolved_count} open ○) | "
        f"{sum(len(t.replies) for t in report.threads)} threaded replies"
    )
    ins_count = sum(1 for c in report.tracked_changes if c.change_type == "insert")
    del_count = sum(1 for c in report.tracked_changes if c.change_type == "delete")
    people_status = (
        f"present ({len(report.people)} authors: {', '.join(p.author for p in report.people)})"
        if report.has_people_xml
        else "absent (legacy .docx; will preserve/bootstrap cleanly)"
    )
    ext_status = "present" if report.has_comments_extended else "absent (legacy .docx)"
    lines.append(
        f"Revisions  : {ins_count} insertions (<w:ins>), {del_count} deletions (<w:del>) | "
        f"Media: {len(report.media_files)} files"
    )
    lines.append(f"OOXML Meta : commentsExtended.xml={ext_status} | people.xml={people_status}")
    lines.append("-" * 88)

    if not report.threads:
        lines.append("No reviewer comments found in word/comments.xml.")
    else:
        for idx, t in enumerate(report.threads, start=1):
            badge = "[RESOLVED ✓]" if t.resolved else "[OPEN ○]"
            pid_str = t.para_id or "(none)"
            field_tag = " [REF-FIELD]" if t.has_complex_field else ""
            lines.append(
                f"#{idx:02d} {badge} id={t.comment_id} para_id={pid_str} | "
                f"{t.author} ({t.date or 'no-date'}){field_tag}"
            )
            anchor_disp = f"'{t.anchor_text}'" if t.anchor_text else "(collapsed / point anchor)"
            lines.append(f"    Anchor  : {anchor_disp}")
            if t.paragraph_context:
                lines.append(f"    Context : {_truncate(t.paragraph_context, 84)}")
            lines.append(f"    Comment : {t.text}")
            for r in t.replies:
                lines.append(
                    f"      ↳ Reply [id={r.comment_id} para_id={r.para_id or '-'}] "
                    f"{r.author}: {r.text}"
                )
            lines.append("-" * 88)

    if report.tracked_changes:
        lines.append("Tracked Changes Preview:")
        for tc in report.tracked_changes[:10]:
            symbol = "+" if tc.change_type == "insert" else "-"
            lines.append(
                f"  [{symbol}] (p#{tc.paragraph_index}) {tc.author}: '{_truncate(tc.text, 64)}'"
            )
        if len(report.tracked_changes) > 10:
            lines.append(f"  ... and {len(report.tracked_changes) - 10} more tracked changes.")

    return "\n".join(lines)


def format_inspection_markdown(report: InspectionReport) -> str:
    """Render an inspection summary in clean Markdown format."""
    lines: list[str] = [
        f"# Manuscript Review Inspection: `{Path(report.file_path).name}`",
        "",
        f"- **Root Comments**: {len(report.threads)} "
        f"({report.resolved_count} Resolved, {len(report.threads) - report.resolved_count} Open)",
        f"- **Threaded Replies**: {sum(len(t.replies) for t in report.threads)}",
        f"- **Tracked Changes**: "
        f"{sum(1 for c in report.tracked_changes if c.change_type == 'insert')} insertions, "
        f"{sum(1 for c in report.tracked_changes if c.change_type == 'delete')} deletions",
        f"- **Avatars (`people.xml`)**: {'Present' if report.has_people_xml else 'Not present'} "
        f"({len(report.people)} entries)",
        "",
        "## Comment Threads",
        "",
    ]
    for idx, t in enumerate(report.threads, start=1):
        status = "Resolved ✓" if t.resolved else "Open ○"
        lines.append(
            f"### {idx}. {t.author} — `{t.para_id or t.comment_id}` ({status})"
        )
        lines.append(f"- **Highlighted Anchor**: `{t.anchor_text or '(collapsed)'}`")
        if t.paragraph_context:
            lines.append(f"- **Paragraph Context**: {t.paragraph_context}")
        lines.append(f"- **Reviewer Comment**: {t.text}")
        for r in t.replies:
            lines.append(f"  - **Reply ({r.author})**: {r.text}")
        lines.append("")
    return "\n".join(lines)
