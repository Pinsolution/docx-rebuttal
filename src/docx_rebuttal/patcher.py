"""Surgical, lossless OOXML comment reply injector, text reviser, and run-splitting highlighter."""

from __future__ import annotations

import copy
import json
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .inspect_doc import (
    W14_PARA_ID,
    W15_AUTHOR,
    W15_COMMENT_EX,
    W15_DONE,
    W15_PARA_ID,
    W15_PARA_ID_PARENT,
    W15_PERSON,
    W15_PRESENCE_INFO,
    W15_PROVIDER_ID,
    W15_USER_ID,
    W_AUTHOR,
    W_BR,
    W_COMMENT,
    W_COMMENT_RANGE_END,
    W_COMMENT_RANGE_START,
    W_COMMENT_REF,
    W_DATE,
    W_DEL,
    W_FLD_CHAR,
    W_FLD_CHAR_TYPE,
    W_ID,
    W_INITIALS,
    W_P,
    W_R,
    W_T,
    W_TAB,
    extract_comment_text_and_para_id,
    extract_visible_text,
)
from .models import (
    AppliedActionSummary,
    ApplyResult,
    RebuttalApplyError,
    RebuttalItem,
    RebuttalSpec,
    TextReplacement,
)
from .ooxml import DocxPackage, ParaIdAllocator, check_output_writable, is_valid_para_id, qn, XML_SPACE
from .verify_doc import verify_docx

W_P_PR = qn("w", "pPr")
W_P_STYLE = qn("w", "pStyle")
W_R_PR = qn("w", "rPr")
W_R_STYLE = qn("w", "rStyle")
W_VAL = qn("w", "val")
W_ANNOTATION_REF = qn("w", "annotationRef")
W14_TEXT_ID = qn("w14", "textId")


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _derive_initials(author: str) -> str:
    tokens = [tok for tok in author.replace(".", " ").split() if tok]
    if not tokens:
        return "AU"
    if len(tokens) == 1:
        return tokens[0][:2].upper()
    return "".join(tok[0] for tok in tokens[:3]).upper()


def load_rebuttal_spec(
    source: str | Path | dict[str, Any] | list[Any],
    cli_author: str | None = None,
    cli_initials: str | None = None,
) -> RebuttalSpec:
    """Parse a JSON rebuttal manifest from a file path, dict, or list."""
    if isinstance(source, (str, Path)):
        spec_path = Path(source)
        if not spec_path.exists():
            raise RebuttalApplyError(f"Rebuttal JSON file not found: {spec_path}")
        try:
            raw_data = json.loads(spec_path.read_text(encoding="utf-8-sig"))
        except json.JSONDecodeError as exc:
            raise RebuttalApplyError(f"Invalid JSON in '{spec_path}': {exc}") from exc
    else:
        raw_data = source

    meta_author = "Author"
    meta_initials: str | None = None
    meta_date: str | None = None

    if isinstance(raw_data, list):
        raw_items = raw_data
    elif isinstance(raw_data, dict):
        meta = raw_data.get("meta") if isinstance(raw_data.get("meta"), dict) else {}
        meta_author = (
            raw_data.get("author")
            or meta.get("author")
            or "Author"
        )
        meta_initials = raw_data.get("initials") or meta.get("initials")
        meta_date = raw_data.get("date") or meta.get("date")
        if "rebuttals" in raw_data:
            raw_items = raw_data["rebuttals"]
        elif "items" in raw_data:
            raw_items = raw_data["items"]
        elif "comments" in raw_data:
            raw_items = raw_data["comments"]
        else:
            raise RebuttalApplyError(
                "Rebuttal JSON object must contain a 'rebuttals' (or 'items' / 'comments') list."
            )
    else:
        raise RebuttalApplyError("Rebuttal JSON root must be an object or a list.")

    effective_author = cli_author or meta_author or "Author"
    effective_initials = cli_initials or meta_initials or _derive_initials(effective_author)

    parsed_items: list[RebuttalItem] = []
    for idx, entry in enumerate(raw_items):
        if not isinstance(entry, dict):
            raise RebuttalApplyError(f"Rebuttal entry #{idx} must be a JSON object.")
        para_id = entry.get("para_id") or entry.get("paraId")
        if para_id is not None:
            para_id = str(para_id).strip().upper() or None

        cid_raw = entry.get("comment_id") if "comment_id" in entry else entry.get("id")
        comment_id = str(cid_raw).strip() if cid_raw is not None and str(cid_raw).strip() != "" else None

        if not para_id and comment_id is None:
            raise RebuttalApplyError(
                f"Rebuttal entry #{idx} must specify 'para_id' or 'comment_id'."
            )

        replacements: list[TextReplacement] = []
        raw_rep = entry.get("replace_text")
        if isinstance(raw_rep, dict):
            if "old" not in raw_rep or "new" not in raw_rep:
                raise RebuttalApplyError(
                    f"Rebuttal entry #{idx}: 'replace_text' dict must have 'old' and 'new' keys."
                )
            replacements.append(TextReplacement(old=str(raw_rep["old"]), new=str(raw_rep["new"])))
        elif isinstance(raw_rep, list):
            for r_item in raw_rep:
                if not isinstance(r_item, dict) or "old" not in r_item or "new" not in r_item:
                    raise RebuttalApplyError(
                        f"Rebuttal entry #{idx}: each item in 'replace_text' list must have 'old' and 'new'."
                    )
                replacements.append(
                    TextReplacement(old=str(r_item["old"]), new=str(r_item["new"]))
                )
        elif raw_rep is not None:
            raise RebuttalApplyError(
                f"Rebuttal entry #{idx}: 'replace_text' must be an object, list, or null."
            )

        resolved_val = entry.get("resolved")
        if resolved_val is not None and not isinstance(resolved_val, bool):
            raise RebuttalApplyError(
                f"Rebuttal entry #{idx}: 'resolved' must be a boolean (true/false) or null."
            )

        parsed_items.append(
            RebuttalItem(
                para_id=para_id,
                comment_id=comment_id,
                reply=entry.get("reply"),
                resolved=resolved_val,
                author=entry.get("author"),
                initials=entry.get("initials"),
                date=entry.get("date"),
                replace_text=replacements,
                replace_anchor_with=entry.get("replace_anchor_with"),
                highlight_phrase=entry.get("highlight_phrase"),
            )
        )

    return RebuttalSpec(
        author=effective_author,
        initials=effective_initials,
        date=meta_date,
        items=parsed_items,
    )


@dataclass
class _TextSegment:
    """Maps a visible `<w:t>` (or `<w:tab/>`) node inside a paragraph to character offsets."""

    run: ET.Element
    run_parent: ET.Element
    text_node: ET.Element
    start: int
    end: int
    in_field: bool
    is_plain_splittable_t: bool


def _is_plain_splittable_run(run: ET.Element, t_node: ET.Element) -> bool:
    """Return True if `run` contains only optional `<w:rPr>` and this single `<w:t>`."""
    if run.tag != W_R or t_node.tag != W_T:
        return False
    t_count = 0
    for child in run:
        if child.tag == W_R_PR:
            continue
        if child is t_node:
            t_count += 1
        else:
            return False
    return t_count == 1


def _collect_paragraph_segments(p_elem: ET.Element) -> tuple[str, list[_TextSegment]]:
    """Build character-offset map of all visible text segments in `p_elem`."""
    segments: list[_TextSegment] = []
    cursor = 0
    field_depth = 0

    def _walk(container: ET.Element) -> None:
        nonlocal cursor, field_depth
        if container.tag == W_DEL:
            return
        for child in container:
            if child.tag == W_DEL:
                continue
            if child.tag == W_R:
                for r_child in child:
                    if r_child.tag == W_FLD_CHAR:
                        ftype = r_child.get(W_FLD_CHAR_TYPE)
                        if ftype == "begin":
                            field_depth += 1
                        elif ftype == "end":
                            field_depth = max(0, field_depth - 1)
                    elif r_child.tag == W_T:
                        txt = r_child.text or ""
                        start = cursor
                        end = cursor + len(txt)
                        cursor = end
                        segments.append(
                            _TextSegment(
                                run=child,
                                run_parent=container,
                                text_node=r_child,
                                start=start,
                                end=end,
                                in_field=(field_depth > 0),
                                is_plain_splittable_t=(
                                    field_depth == 0 and _is_plain_splittable_run(child, r_child)
                                ),
                            )
                        )
                    elif r_child.tag == W_TAB:
                        start = cursor
                        cursor += 1
                        segments.append(
                            _TextSegment(
                                run=child,
                                run_parent=container,
                                text_node=r_child,
                                start=start,
                                end=cursor,
                                in_field=(field_depth > 0),
                                is_plain_splittable_t=False,
                            )
                        )
                    elif r_child.tag == W_BR:
                        start = cursor
                        cursor += 1
                        segments.append(
                            _TextSegment(
                                run=child,
                                run_parent=container,
                                text_node=r_child,
                                start=start,
                                end=cursor,
                                in_field=(field_depth > 0),
                                is_plain_splittable_t=False,
                            )
                        )
            else:
                _walk(child)

    _walk(p_elem)
    full_text = extract_visible_text(p_elem)
    return full_text, segments


def _get_comment_char_span_in_paragraph(
    p_elem: ET.Element, cid: str
) -> tuple[int | None, int | None, int | None]:
    """Return `(range_start_offset, range_end_offset, ref_offset)` for comment `cid` in `p_elem`."""
    cursor = 0
    r_start: int | None = None
    r_end: int | None = None
    ref_pos: int | None = None

    def _walk(node: ET.Element, in_del: bool = False) -> None:
        nonlocal cursor, r_start, r_end, ref_pos
        if node.tag == W_DEL:
            in_del = True
        if node.tag == W_COMMENT_RANGE_START and node.get(W_ID) == cid:
            r_start = cursor
            return
        if node.tag == W_COMMENT_RANGE_END and node.get(W_ID) == cid:
            r_end = cursor
            return
        if node.tag == W_COMMENT_REF and node.get(W_ID) == cid:
            ref_pos = cursor
            return
        if not in_del:
            if node.tag == W_T and node.text:
                cursor += len(node.text)
            elif node.tag in (W_TAB, W_BR):
                cursor += 1
        for child in node:
            _walk(child, in_del=in_del)

    _walk(p_elem)
    return r_start, r_end, ref_pos


def _choose_best_occurrence(
    haystack: str, needle: str, preferred_pos: int | None
) -> tuple[int, int]:
    """Find `[start, end)` of `needle` in `haystack`, preferring proximity to `preferred_pos`."""
    if not needle:
        raise RebuttalApplyError("Search phrase cannot be empty.")
    matches: list[tuple[int, int]] = []
    pos = 0
    while True:
        idx = haystack.find(needle, pos)
        if idx == -1:
            break
        matches.append((idx, idx + len(needle)))
        pos = idx + 1
    if not matches:
        raise RebuttalApplyError(
            f"Phrase '{needle}' was not found in target paragraph text: '{haystack}'"
        )
    if len(matches) == 1 or preferred_pos is None:
        return matches[0]
    matches.sort(key=lambda span: min(abs(span[0] - preferred_pos), abs(span[1] - preferred_pos)))
    return matches[0]


def _replace_char_span_in_paragraph(
    p_elem: ET.Element, match_start: int, match_end: int, new_text: str
) -> None:
    """Replace visible character span `[match_start, match_end)` across runs preserving `<w:rPr>`."""
    _, segments = _collect_paragraph_segments(p_elem)
    overlapping = [
        seg for seg in segments if seg.end > match_start and seg.start < match_end
    ]
    if not overlapping:
        raise RebuttalApplyError(
            f"Unable to map character span [{match_start}, {match_end}) to editable text runs."
        )

    for seg in overlapping:
        if seg.in_field:
            raise RebuttalApplyError(
                "Refusing to overwrite text inside a Word complex field (e.g., REF cross-reference) "
                "because Word's Fields.Update() would revert or break the field. Replace text outside "
                "the REF field and use 'highlight_phrase' to span across the field safely."
            )
        if seg.text_node.tag != W_T:
            raise RebuttalApplyError(
                "Replacement span crosses a non-text control element (<w:tab/> or <w:br/>)."
            )

    first_seg = overlapping[0]
    last_seg = overlapping[-1]

    first_orig = first_seg.text_node.text or ""
    local_start = match_start - first_seg.start

    if first_seg is last_seg:
        local_end = match_end - first_seg.start
        updated = first_orig[:local_start] + new_text + first_orig[local_end:]
        first_seg.text_node.text = updated
        first_seg.text_node.set(XML_SPACE, "preserve")
        return

    # Multi-run match: preserve first run's <w:rPr> for the replacement text
    first_seg.text_node.text = first_orig[:local_start] + new_text
    first_seg.text_node.set(XML_SPACE, "preserve")

    last_orig = last_seg.text_node.text or ""
    local_last_end = match_end - last_seg.start
    last_suffix = last_orig[local_last_end:]
    last_seg.text_node.text = last_suffix
    if last_suffix:
        last_seg.text_node.set(XML_SPACE, "preserve")

    # Empty out strictly interior segments, removing pure-text empty runs cleanly
    to_check_empty = overlapping[1:-1] + ([last_seg] if not last_suffix else [])
    for seg in to_check_empty:
        seg.text_node.text = ""
        if _is_plain_splittable_run(seg.run, seg.text_node):
            try:
                seg.run_parent.remove(seg.run)
            except ValueError:
                pass


def _split_paragraph_at_char_offset(p_elem: ET.Element, char_offset: int) -> None:
    """Split a plain `<w:r><w:t>` run at `char_offset` via `copy.deepcopy(run)` if interior."""
    _, segments = _collect_paragraph_segments(p_elem)
    for seg in segments:
        if seg.start < char_offset < seg.end:
            if seg.in_field or not seg.is_plain_splittable_t:
                # Never split inside a Word complex field (w:fldChar begin..end)
                return
            local_idx = char_offset - seg.start
            orig_text = seg.text_node.text or ""
            left_text = orig_text[:local_idx]
            right_text = orig_text[local_idx:]

            right_run = copy.deepcopy(seg.run)
            seg.text_node.text = left_text
            seg.text_node.set(XML_SPACE, "preserve")

            right_t = right_run.find(W_T)
            if right_t is not None:
                right_t.text = right_text
                right_t.set(XML_SPACE, "preserve")

            children = list(seg.run_parent)
            run_idx = children.index(seg.run)
            seg.run_parent.insert(run_idx + 1, right_run)
            return


def _compute_field_blocks_in_container(container: ET.Element) -> dict[ET.Element, tuple[ET.Element, ET.Element]]:
    """Map every child inside a top-level `w:fldChar` `begin..end` block to `(begin_child, end_child)`."""
    blocks: dict[ET.Element, tuple[ET.Element, ET.Element]] = {}
    depth = 0
    current_begin: ET.Element | None = None
    current_members: list[ET.Element] = []

    for child in list(container):
        fld_chars = list(child.iter(W_FLD_CHAR))
        if not fld_chars:
            if depth > 0:
                current_members.append(child)
            continue

        was_in_field = depth > 0
        for fc in fld_chars:
            ftype = fc.get(W_FLD_CHAR_TYPE)
            if ftype == "begin":
                if depth == 0:
                    current_begin = child
                    current_members = [child]
                depth += 1
            elif ftype == "end":
                depth = max(0, depth - 1)
                if depth == 0 and current_begin is not None:
                    if child not in current_members:
                        current_members.append(child)
                    for m in current_members:
                        blocks[m] = (current_begin, child)
                    current_begin = None
                    current_members = []
        if was_in_field and depth > 0 and child not in current_members:
            current_members.append(child)

    return blocks


def _find_comment_ref_run(doc_root: ET.Element, cid: str) -> tuple[ET.Element, ET.Element] | None:
    """Return `(parent_container, run_elem)` for `<w:r>...<w:commentReference w:id="cid"/>...</w:r>`."""
    parent_map: dict[ET.Element, ET.Element] = {
        child: parent for parent in doc_root.iter() for child in parent
    }
    for ref in doc_root.iter(W_COMMENT_REF):
        if ref.get(W_ID) == cid:
            run = parent_map.get(ref)
            if run is not None and run.tag == W_R:
                container = parent_map.get(run)
                if container is not None:
                    return container, run
    return None


def _find_host_paragraph(doc_root: ET.Element, cid: str) -> ET.Element | None:
    """Find the host `<w:p>` of comment `cid` via `commentReference`, falling back to range markers."""
    parent_map: dict[ET.Element, ET.Element] = {
        child: parent for parent in doc_root.iter() for child in parent
    }

    def _up_to_p(node: ET.Element) -> ET.Element | None:
        cur: ET.Element | None = node
        while cur is not None:
            if cur.tag == W_P:
                return cur
            cur = parent_map.get(cur)
        return None

    for ref in doc_root.iter(W_COMMENT_REF):
        if ref.get(W_ID) == cid:
            p = _up_to_p(ref)
            if p is not None:
                return p
    for tag in (W_COMMENT_RANGE_START, W_COMMENT_RANGE_END):
        for marker in doc_root.iter(tag):
            if marker.get(W_ID) == cid:
                p = _up_to_p(marker)
                if p is not None:
                    return p
    return None


def _make_comment_ref_run(template_run: ET.Element | None, cid: str) -> ET.Element:
    """Create `<w:r>...<w:commentReference w:id="cid"/></w:r>` matching the document's native style."""
    if template_run is not None:
        cloned = copy.deepcopy(template_run)
        ref = cloned.find(W_COMMENT_REF)
        if ref is not None:
            ref.set(W_ID, cid)
            return cloned

    run = ET.Element(W_R)
    rpr = ET.SubElement(run, W_R_PR)
    rstyle = ET.SubElement(rpr, W_R_STYLE)
    rstyle.set(W_VAL, "CommentReference")
    cref = ET.SubElement(run, W_COMMENT_REF)
    cref.set(W_ID, cid)
    return run


def _reanchor_highlight_phrase(
    doc_root: ET.Element,
    p_elem: ET.Element,
    parent_cid: str,
    reply_cids: list[str],
    phrase: str,
) -> None:
    """Split boundary runs and wrap `phrase` cleanly with `commentRangeStart` .. `commentRangeEnd`.

    Safely snaps around Word `REF` / complex fields (`w:fldChar` `begin..end`) so `Fields.Update()`
    never drops comment markers.
    """
    r_start, _, ref_pos = _get_comment_char_span_in_paragraph(p_elem, parent_cid)
    preferred = r_start if r_start is not None else ref_pos
    full_text, _ = _collect_paragraph_segments(p_elem)
    match_start, match_end = _choose_best_occurrence(full_text, phrase, preferred)

    # Split end boundary first so match_start character index does not shift
    _split_paragraph_at_char_offset(p_elem, match_end)
    _split_paragraph_at_char_offset(p_elem, match_start)

    _, segments = _collect_paragraph_segments(p_elem)
    phrase_segs = [seg for seg in segments if seg.end > match_start and seg.start < match_end]
    if not phrase_segs:
        raise RebuttalApplyError(f"Could not isolate runs for highlight_phrase '{phrase}'.")

    # Capture existing template reference runs before removing old markers
    found_parent_ref = _find_comment_ref_run(doc_root, parent_cid)
    template_ref_run = found_parent_ref[1] if found_parent_ref is not None else None
    parent_ref_run = _make_comment_ref_run(template_ref_run, parent_cid)
    reply_ref_runs = [_make_comment_ref_run(template_ref_run, rcid) for rcid in reply_cids]

    target_cids = {parent_cid, *reply_cids}

    # Remove old rangeStart, rangeEnd, and commentReference runs for parent & its replies across doc_root
    parent_map: dict[ET.Element, ET.Element] = {
        child: parent for parent in doc_root.iter() for child in parent
    }
    for elem in list(doc_root.iter()):
        if elem.tag in (W_COMMENT_RANGE_START, W_COMMENT_RANGE_END) and elem.get(W_ID) in target_cids:
            par = parent_map.get(elem)
            if par is not None:
                try:
                    par.remove(elem)
                except ValueError:
                    pass
        elif elem.tag == W_COMMENT_REF and elem.get(W_ID) in target_cids:
            run = parent_map.get(elem)
            if run is not None and run.tag == W_R:
                run_par = parent_map.get(run)
                if run_par is not None:
                    try:
                        run_par.remove(run)
                    except ValueError:
                        pass

    first_seg = phrase_segs[0]
    last_seg = phrase_segs[-1]

    start_container = first_seg.run_parent
    start_anchor_child = first_seg.run
    start_field_blocks = _compute_field_blocks_in_container(start_container)
    if start_anchor_child in start_field_blocks:
        start_anchor_child = start_field_blocks[start_anchor_child][0]

    end_container = last_seg.run_parent
    end_anchor_child = last_seg.run
    end_field_blocks = _compute_field_blocks_in_container(end_container)
    if end_anchor_child in end_field_blocks:
        end_anchor_child = end_field_blocks[end_anchor_child][1]

    # Insert <w:commentRangeStart w:id="parent_cid"/> immediately before start_anchor_child
    start_children = list(start_container)
    start_idx = start_children.index(start_anchor_child)
    range_start_el = ET.Element(W_COMMENT_RANGE_START, {W_ID: parent_cid})
    start_container.insert(start_idx, range_start_el)

    # Insert <w:commentRangeEnd w:id="parent_cid"/> + parent & reply commentReference runs after end_anchor_child
    end_children = list(end_container)
    end_idx = end_children.index(end_anchor_child)
    tail_nodes = [
        ET.Element(W_COMMENT_RANGE_END, {W_ID: parent_cid}),
        parent_ref_run,
        *reply_ref_runs,
    ]
    for offset, node in enumerate(tail_nodes, start=1):
        end_container.insert(end_idx + offset, node)


def _populate_comment_paragraphs(
    comment_elem: ET.Element,
    reply_text: str,
    last_para_id: str,
    allocator: ParaIdAllocator,
    template_parent_comment: ET.Element | None = None,
) -> None:
    """Populate `<w:p>` children of a reply `<w:comment>`, matching native style and `annotationRef`."""
    template_ppr: ET.Element | None = None
    template_annot_run: ET.Element | None = None

    if template_parent_comment is not None:
        first_p = template_parent_comment.find(W_P)
        if first_p is not None:
            ppr = first_p.find(W_P_PR)
            if ppr is not None:
                template_ppr = copy.deepcopy(ppr)
            for r in first_p.findall(W_R):
                if r.find(W_ANNOTATION_REF) is not None:
                    template_annot_run = copy.deepcopy(r)
                    break

    # Clear existing children if updating an existing reply in-place
    for child in list(comment_elem):
        comment_elem.remove(child)

    lines = reply_text.splitlines() or [reply_text]
    for idx, line in enumerate(lines):
        is_last = idx == len(lines) - 1
        pid = last_para_id if is_last else allocator.allocate()
        p = ET.SubElement(comment_elem, W_P)
        p.set(W14_PARA_ID, pid)
        p.set(W14_TEXT_ID, "77777777")

        if template_ppr is not None:
            p.append(copy.deepcopy(template_ppr))

        if idx == 0 and template_annot_run is not None:
            p.append(copy.deepcopy(template_annot_run))

        r = ET.SubElement(p, W_R)
        t = ET.SubElement(r, W_T)
        t.text = line
        t.set(XML_SPACE, "preserve")


def _ensure_person_entry(people_root: ET.Element, author: str) -> bool:
    """Ensure `<w15:person w15:author="...">` exists without modifying existing reviewer avatars."""
    for person in people_root.findall(W15_PERSON):
        if person.get(W15_AUTHOR) == author:
            return False
    person = ET.SubElement(people_root, W15_PERSON, {W15_AUTHOR: author})
    ET.SubElement(
        person,
        W15_PRESENCE_INFO,
        {W15_PROVIDER_ID: "None", W15_USER_ID: author},
    )
    return True


def apply_rebuttal(
    input_path: str | Path,
    spec_source: str | Path | dict[str, Any] | list[Any] | RebuttalSpec,
    output_path: str | Path,
    author: str | None = None,
    initials: str | None = None,
    append: bool = False,
    dry_run: bool = False,
) -> ApplyResult:
    """Losslessly apply threaded replies, resolved statuses, text edits, and highlight spans."""
    in_path = Path(input_path)
    out_path = Path(output_path)

    if not dry_run:
        check_output_writable(out_path)

    if isinstance(spec_source, RebuttalSpec):
        spec = spec_source
        if author:
            spec.author = author
        if initials:
            spec.initials = initials
    else:
        spec = load_rebuttal_spec(spec_source, cli_author=author, cli_initials=initials)

    pkg = DocxPackage.open(in_path)
    if not pkg.has_part("word/comments.xml"):
        raise RebuttalApplyError(
            f"'{in_path}' has no 'word/comments.xml' — there are no reviewer comments to reply to."
        )

    doc_root, doc_ns = pkg.read_xml("word/document.xml")
    comments_root, comments_ns = pkg.read_xml("word/comments.xml")
    needs_extended = any(
        (it.reply is not None and it.reply.strip() != "") or (it.resolved is not None)
        for it in spec.items
    )
    if pkg.has_part("word/commentsExtended.xml") or needs_extended:
        ext_root, ext_ns = pkg.ensure_comments_extended_xml()
    else:
        ext_root, ext_ns = None, {}
    has_people_initially = pkg.has_part("word/people.xml")
    people_root, people_ns = pkg.ensure_people_xml() if has_people_initially else (None, {})

    allocator = ParaIdAllocator()
    allocator.scan_element(doc_root)
    allocator.scan_element(comments_root)
    allocator.scan_element(ext_root)

    # Index existing comments and allocate missing w14:paraId on legacy comments if needed
    comment_by_id: dict[str, ET.Element] = {}
    comment_by_pid: dict[str, ET.Element] = {}
    pid_by_cid: dict[str, str] = {}
    max_cid_int = -1
    comments_modified = False

    for c_elem in comments_root.findall(W_COMMENT):
        cid = c_elem.get(W_ID, "0")
        comment_by_id[cid] = c_elem
        if cid.isdigit():
            max_cid_int = max(max_cid_int, int(cid))
        _, pid = extract_comment_text_and_para_id(c_elem)
        if pid and is_valid_para_id(pid):
            comment_by_pid[pid] = c_elem
            pid_by_cid[cid] = pid

    # Index commentsExtended entries
    cex_by_pid: dict[str, ET.Element] = {}
    children_pids_by_parent: dict[str, list[str]] = {}
    if ext_root is not None:
        for cex in ext_root.findall(W15_COMMENT_EX):
            pid = (cex.get(W15_PARA_ID) or "").upper()
            if pid:
                cex_by_pid[pid] = cex
                parent_pid = (cex.get(W15_PARA_ID_PARENT) or "").upper()
                if parent_pid:
                    children_pids_by_parent.setdefault(parent_pid, []).append(pid)

    doc_modified = False
    ext_modified = False
    people_modified = False
    skipped_unfilled = 0
    actions: list[AppliedActionSummary] = []

    for item in spec.items:
        # Skip untouched template slots where reply == "" and no edits/highlights are specified
        is_blank_template_slot = (
            item.reply == ""
            and not item.replace_text
            and item.replace_anchor_with is None
            and not item.highlight_phrase
        )
        if is_blank_template_slot:
            skipped_unfilled += 1
            continue

        # Locate parent comment by immutable para_id first, then fallback to comment_id
        parent_comment: ET.Element | None = None
        if item.para_id and item.para_id in comment_by_pid:
            parent_comment = comment_by_pid[item.para_id]
        elif item.comment_id is not None and item.comment_id in comment_by_id:
            parent_comment = comment_by_id[item.comment_id]

        if parent_comment is None:
            selector = (
                f"para_id='{item.para_id}'"
                if item.para_id
                else f"comment_id='{item.comment_id}'"
            )
            raise RebuttalApplyError(
                f"Target reviewer comment ({selector}) was not found in 'word/comments.xml'."
            )

        parent_cid = parent_comment.get(W_ID, "0")
        parent_paragraphs = [p for p in parent_comment if p.tag == W_P]
        if not parent_paragraphs:
            p_new = ET.SubElement(parent_comment, W_P)
            parent_paragraphs = [p_new]
            comments_modified = True

        item_needs_extended = (
            (item.reply is not None and item.reply.strip() != "")
            or (item.resolved is not None)
        )
        last_parent_p = parent_paragraphs[-1]
        parent_pid = (last_parent_p.get(W14_PARA_ID) or "").upper()
        if not is_valid_para_id(parent_pid) and item_needs_extended:
            parent_pid = allocator.allocate()
            last_parent_p.set(W14_PARA_ID, parent_pid)
            if not last_parent_p.get(W14_TEXT_ID):
                last_parent_p.set(W14_TEXT_ID, "77777777")
            comment_by_pid[parent_pid] = parent_comment
            pid_by_cid[parent_cid] = parent_pid
            comments_modified = True

        host_p = _find_host_paragraph(doc_root, parent_cid)
        if host_p is None:
            raise RebuttalApplyError(
                f"Parent comment id='{parent_cid}' (para_id='{parent_pid}') has no anchor in 'word/document.xml'."
            )

        # 1. Optional in-place text revisions inside host paragraph
        did_replace_text = False
        if item.replace_anchor_with is not None:
            a_start, a_end, _ = _get_comment_char_span_in_paragraph(host_p, parent_cid)
            if a_start is None or a_end is None or a_start == a_end:
                raise RebuttalApplyError(
                    f"Comment id='{parent_cid}' has an empty/collapsed anchor span; "
                    f"use 'replace_text': {{'old': '...', 'new': '...'}} instead of 'replace_anchor_with'."
                )
            _replace_char_span_in_paragraph(host_p, a_start, a_end, item.replace_anchor_with)
            did_replace_text = True
            doc_modified = True

        if item.replace_text:
            for rep_rule in item.replace_text:
                a_start, _, ref_pos = _get_comment_char_span_in_paragraph(host_p, parent_cid)
                preferred = a_start if a_start is not None else ref_pos
                full_text, _ = _collect_paragraph_segments(host_p)
                m_start, m_end = _choose_best_occurrence(full_text, rep_rule.old, preferred)
                _replace_char_span_in_paragraph(host_p, m_start, m_end, rep_rule.new)
                did_replace_text = True
                doc_modified = True

        # 2. Optional threaded reply injection or idempotent in-place update
        reply_action = "none"
        reply_cid: str | None = None
        reply_pid: str | None = None

        reply_author = item.author or spec.author
        reply_initials = item.initials or (
            _derive_initials(item.author) if item.author else spec.initials
        )
        reply_date = item.date or spec.date or _utc_now_iso()

        if item.reply is not None and item.reply.strip() != "":
            existing_same_author_pid: str | None = None
            if not append:
                for child_pid in reversed(children_pids_by_parent.get(parent_pid, [])):
                    child_elem = comment_by_pid.get(child_pid)
                    if child_elem is not None and child_elem.get(W_AUTHOR) == reply_author:
                        existing_same_author_pid = child_pid
                        break

            if existing_same_author_pid is not None:
                # Idempotent in-place update
                reply_elem = comment_by_pid[existing_same_author_pid]
                reply_cid = reply_elem.get(W_ID, "")
                reply_pid = existing_same_author_pid
                reply_elem.set(W_DATE, reply_date)
                reply_elem.set(W_INITIALS, reply_initials)
                _populate_comment_paragraphs(
                    reply_elem,
                    item.reply,
                    last_para_id=reply_pid,
                    allocator=allocator,
                    template_parent_comment=parent_comment,
                )
                comments_modified = True
                reply_action = "updated"
            else:
                # Append brand-new reply comment
                max_cid_int += 1
                reply_cid = str(max_cid_int)
                reply_pid = allocator.allocate()
                reply_elem = ET.SubElement(
                    comments_root,
                    W_COMMENT,
                    {
                        W_ID: reply_cid,
                        W_AUTHOR: reply_author,
                        W_DATE: reply_date,
                        W_INITIALS: reply_initials,
                    },
                )
                _populate_comment_paragraphs(
                    reply_elem,
                    item.reply,
                    last_para_id=reply_pid,
                    allocator=allocator,
                    template_parent_comment=parent_comment,
                )
                comment_by_id[reply_cid] = reply_elem
                comment_by_pid[reply_pid] = reply_elem
                pid_by_cid[reply_cid] = reply_pid
                comments_modified = True

                # Link reply in commentsExtended.xml
                reply_cex = ET.SubElement(
                    ext_root,
                    W15_COMMENT_EX,
                    {
                        W15_PARA_ID: reply_pid,
                        W15_PARA_ID_PARENT: parent_pid,
                        W15_DONE: "1" if item.resolved else "0",
                    },
                )
                cex_by_pid[reply_pid] = reply_cex
                children_pids_by_parent.setdefault(parent_pid, []).append(reply_pid)
                ext_modified = True

                # Place <w:r>...<w:commentReference w:id="reply_cid"/></w:r> immediately after
                # the parent's (or its previous sibling replies') commentReference run!
                anchor_after_cid = parent_cid
                for sib_pid in children_pids_by_parent.get(parent_pid, []):
                    if sib_pid == reply_pid:
                        continue
                    sib_elem = comment_by_pid.get(sib_pid)
                    if sib_elem is not None:
                        sib_cid = sib_elem.get(W_ID, "")
                        if _find_comment_ref_run(doc_root, sib_cid) is not None:
                            anchor_after_cid = sib_cid

                ref_loc = _find_comment_ref_run(doc_root, anchor_after_cid)
                if ref_loc is not None:
                    ref_container, ref_run = ref_loc
                    new_ref_run = _make_comment_ref_run(ref_run, reply_cid)
                    children_list = list(ref_container)
                    insert_pos = children_list.index(ref_run) + 1
                    ref_container.insert(insert_pos, new_ref_run)
                else:
                    # Fallback if legacy .docx lacked parent commentReference: append at end of host_p
                    parent_ref_new = _make_comment_ref_run(None, parent_cid)
                    reply_ref_new = _make_comment_ref_run(None, reply_cid)
                    host_p.append(parent_ref_new)
                    host_p.append(reply_ref_new)

                doc_modified = True
                reply_action = "inserted"

            # Register author in word/people.xml (bootstrap if legacy .docx lacked people.xml)
            if people_root is None:
                people_root, people_ns = pkg.ensure_people_xml()
                people_modified = True
            if _ensure_person_entry(people_root, reply_author):
                people_modified = True

        # 3. Ensure parent commentEx exists and update Resolved (w15:done="1"|"0") status
        final_resolved = False
        if ext_root is not None and parent_pid:
            parent_cex = cex_by_pid.get(parent_pid)
            if parent_cex is None and item_needs_extended:
                done_str = "1" if item.resolved else "0"
                parent_cex = ET.SubElement(
                    ext_root,
                    W15_COMMENT_EX,
                    {W15_PARA_ID: parent_pid, W15_DONE: done_str},
                )
                cex_by_pid[parent_pid] = parent_cex
                ext_modified = True
            elif parent_cex is not None and item.resolved is not None:
                done_str = "1" if item.resolved else "0"
                if parent_cex.get(W15_DONE) != done_str:
                    parent_cex.set(W15_DONE, done_str)
                    ext_modified = True
                # Keep child commentEx entries consistent if resolved explicitly toggled
                for child_pid in children_pids_by_parent.get(parent_pid, []):
                    c_cex = cex_by_pid.get(child_pid)
                    if c_cex is not None and c_cex.get(W15_DONE) != done_str:
                        c_cex.set(W15_DONE, done_str)
                        ext_modified = True
            if parent_cex is not None:
                final_resolved = parent_cex.get(W15_DONE, "0") == "1"

        # 4. Optional precision run-splitting highlight restoration
        did_reanchor = False
        if item.highlight_phrase:
            thread_reply_cids = [
                comment_by_pid[cpid].get(W_ID, "")
                for cpid in children_pids_by_parent.get(parent_pid, [])
                if cpid in comment_by_pid
            ]
            _reanchor_highlight_phrase(
                doc_root=doc_root,
                p_elem=host_p,
                parent_cid=parent_cid,
                reply_cids=[rc for rc in thread_reply_cids if rc],
                phrase=item.highlight_phrase,
            )
            did_reanchor = True
            doc_modified = True

        # Measure exact final highlighted text in host_p (or document)
        a_start, a_end, _ = _get_comment_char_span_in_paragraph(host_p, parent_cid)
        para_visible = extract_visible_text(host_p)
        if a_start is not None and a_end is not None and a_end >= a_start:
            final_hl = para_visible[a_start:a_end]
        else:
            final_hl = ""

        actions.append(
            AppliedActionSummary(
                parent_comment_id=parent_cid,
                parent_para_id=parent_pid,
                reply_comment_id=reply_cid,
                reply_para_id=reply_pid,
                reply_action=reply_action,
                resolved=final_resolved,
                text_replaced=did_replace_text,
                highlight_reanchored=did_reanchor,
                final_highlight=final_hl,
            )
        )

    if doc_modified:
        pkg.write_xml("word/document.xml", doc_root, original_ns_map=doc_ns, ensure_prefixes=("w", "w14"))
    if comments_modified:
        # Ensure w14 is ignorable if we added w14:paraId to a legacy comments.xml
        mc_ign = qn("mc", "Ignorable")
        cur_ign = comments_root.get(mc_ign, "")
        if "w14" not in cur_ign.split():
            comments_root.set(mc_ign, (cur_ign + " w14").strip())
        pkg.write_xml(
            "word/comments.xml",
            comments_root,
            original_ns_map=comments_ns,
            ensure_prefixes=("w", "w14", "mc"),
        )
    if ext_root is not None and (ext_modified or "word/commentsExtended.xml" in pkg.bootstrapped_parts):
        pkg.write_xml(
            "word/commentsExtended.xml",
            ext_root,
            original_ns_map=ext_ns,
            ensure_prefixes=("w15", "mc"),
        )
    if people_root is not None and (people_modified or "word/people.xml" in pkg.bootstrapped_parts):
        pkg.write_xml(
            "word/people.xml",
            people_root,
            original_ns_map=people_ns,
            ensure_prefixes=("w15", "mc"),
        )

    verification = None
    if not dry_run:
        pkg.save(out_path)
        verification = verify_docx(out_path)

    return ApplyResult(
        input_path=str(in_path),
        output_path=str(out_path),
        dry_run=dry_run,
        actions=actions,
        skipped_unfilled=skipped_unfilled,
        bootstrapped_parts=list(pkg.bootstrapped_parts),
        verification=verification,
    )
