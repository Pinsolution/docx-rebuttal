"""Synthetic academic manuscript & 3-second end-to-end demo builder for docx-rebuttal."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any

from .letter import generate_response_letter
from .ooxml import (
    CT_COMMENTS,
    CT_COMMENTS_EXTENDED,
    CT_PEOPLE,
    NAMESPACES,
    REL_COMMENTS,
    REL_COMMENTS_EXTENDED,
    REL_PEOPLE,
    XML_DECLARATION,
)
from .patcher import apply_rebuttal


def create_synthetic_manuscript(
    output_path: str | Path,
    include_comments_extended: bool = True,
    include_people_xml: bool = True,
    include_comment_para_ids: bool = True,
) -> Path:
    """Create a realistic, valid OOXML `.docx` manuscript with reviewer comments, `REF` fields,
    tracked changes, styles, and `people.xml` reviewer avatar metadata.
    """
    dest = Path(output_path)
    dest.parent.mkdir(parents=True, exist_ok=True)

    ct_overrides = [
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
        f'<Override PartName="/word/comments.xml" ContentType="{CT_COMMENTS}"/>',
    ]
    doc_rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
        f'<Relationship Id="rId2" Type="{REL_COMMENTS}" Target="comments.xml"/>',
    ]
    if include_comments_extended:
        ct_overrides.append(
            f'<Override PartName="/word/commentsExtended.xml" ContentType="{CT_COMMENTS_EXTENDED}"/>'
        )
        doc_rels.append(
            f'<Relationship Id="rId3" Type="{REL_COMMENTS_EXTENDED}" Target="commentsExtended.xml"/>'
        )
    if include_people_xml:
        ct_overrides.append(
            f'<Override PartName="/word/people.xml" ContentType="{CT_PEOPLE}"/>'
        )
        doc_rels.append(
            f'<Relationship Id="rId4" Type="{REL_PEOPLE}" Target="people.xml"/>'
        )

    content_types_xml = (
        XML_DECLARATION
        + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        + '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(ct_overrides)
        + "</Types>"
    )

    root_rels_xml = (
        XML_DECLARATION
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        + "</Relationships>"
    )

    document_rels_xml = (
        XML_DECLARATION
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(doc_rels)
        + "</Relationships>"
    )

    styles_xml = (
        XML_DECLARATION
        + f'<w:styles xmlns:w="{NAMESPACES["w"]}" xmlns:mc="{NAMESPACES["mc"]}" '
        + f'xmlns:w14="{NAMESPACES["w14"]}" mc:Ignorable="w14">'
        + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        + '<w:name w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>'
        + '<w:style w:type="paragraph" w:styleId="Heading1">'
        + '<w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>'
        + '<w:style w:type="paragraph" w:styleId="CommentText">'
        + '<w:name w:val="annotation text"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>'
        + '<w:style w:type="character" w:styleId="CommentReference">'
        + '<w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>'
        + "</w:styles>"
    )

    # Note: includes multi-run bold formatting, a Word REF _Ref_Fig2 \h complex field,
    # CJK/English mixed sentence, and a tracked insertion/deletion pair!
    document_xml = (
        XML_DECLARATION
        + f'<w:document xmlns:w="{NAMESPACES["w"]}" xmlns:w14="{NAMESPACES["w14"]}" '
        + f'xmlns:w15="{NAMESPACES["w15"]}" xmlns:r="{NAMESPACES["r"]}" '
        + f'xmlns:mc="{NAMESPACES["mc"]}" xmlns:wp14="{NAMESPACES["wp14"]}" '
        + f'xmlns:wpsCustomData="{NAMESPACES["wpsCustomData"]}" '
        + 'mc:Ignorable="w14 w15 wp14">'
        + "<w:body>"
        # Title
        + '<w:p w14:paraId="10A00001" w14:textId="77777777">'
        + '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
        + "<w:r><w:t>Block-Sparse Linear Attention for Long-Context Scientific Document Modeling</w:t></w:r>"
        + "</w:p>"
        # Paragraph 1: Multi-run formatted phrase ("sparse " + "attention") with Comment 0
        + '<w:p w14:paraId="10A00002" w14:textId="77777777">'
        + '<w:r><w:t xml:space="preserve">1. Methodology: Our proposed </w:t></w:r>'
        + '<w:commentRangeStart w:id="0"/>'
        + '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">sparse </w:t></w:r>'
        + '<w:r><w:rPr><w:b/></w:rPr><w:t>attention</w:t></w:r>'
        + '<w:commentRangeEnd w:id="0"/>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>'
        + '<w:r><w:t xml:space="preserve"> reduces peak memory consumption on 128K-token sequences while maintaining high recall.</w:t></w:r>'
        + "</w:p>"
        # Paragraph 2: Complex Word REF _Ref_Fig2 \h field with Comment 1
        + '<w:p w14:paraId="10A00003" w14:textId="77777777">'
        + '<w:r><w:t xml:space="preserve">2. Routing Architecture: The token routing topology is shown in </w:t></w:r>'
        + '<w:commentRangeStart w:id="1"/>'
        + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        + '<w:r><w:instrText xml:space="preserve"> REF _Ref_Fig2 \\h </w:instrText></w:r>'
        + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + "<w:r><w:t>Figure 2</w:t></w:r>"
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        + '<w:commentRangeEnd w:id="1"/>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="1"/></w:r>'
        + '<w:r><w:t xml:space="preserve"> alongside kernel latency benchmarks.</w:t></w:r>'
        + "</w:p>"
        # Paragraph 3: Bilingual / CJK terminology sentence (WPS & Word CJK test) with Comment 2
        + '<w:p w14:paraId="10A00004" w14:textId="77777777">'
        + "<w:r><w:t>3. Multilingual Evaluation: 实验结果表明，该模块在长文档</w:t></w:r>"
        + '<w:commentRangeStart w:id="2"/>'
        + "<w:r><w:t>上下文窗口</w:t></w:r>"
        + '<w:commentRangeEnd w:id="2"/>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="2"/></w:r>'
        + "<w:r><w:t>扩展场景下显著降低了显存开销。</w:t></w:r>"
        + "</w:p>"
        # Paragraph 4: Ablation & Tracked Changes (<w:del> + <w:ins>) with Comment 3
        + '<w:p w14:paraId="10A00005" w14:textId="77777777">'
        + '<w:r><w:t xml:space="preserve">4. Ablation Study: Across </w:t></w:r>'
        + '<w:del w:id="10" w:author="Reviewer #2" w:date="2026-03-10T09:15:00Z">'
        + '<w:r><w:delText>three</w:delText></w:r></w:del>'
        + '<w:ins w:id="11" w:author="Reviewer #2" w:date="2026-03-10T09:15:00Z">'
        + '<w:r><w:t>five</w:t></w:r></w:ins>'
        + '<w:r><w:t xml:space="preserve"> scientific benchmarks, </w:t></w:r>'
        + '<w:commentRangeStart w:id="3"/>'
        + "<w:r><w:t>sliding-window warmup</w:t></w:r>"
        + '<w:commentRangeEnd w:id="3"/>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="3"/></w:r>'
        + '<w:r><w:t xml:space="preserve"> stabilizes early gradient norms.</w:t></w:r>'
        + "</w:p>"
        # Bookmark target for Figure 2 caption
        + '<w:p w14:paraId="10A00006" w14:textId="77777777">'
        + '<w:bookmarkStart w:id="1" w:name="_Ref_Fig2"/>'
        + "<w:r><w:rPr><w:b/></w:rPr><w:t>Figure 2</w:t></w:r>"
        + '<w:bookmarkEnd w:id="1"/>'
        + '<w:r><w:t xml:space="preserve">: Hierarchical block-sparse routing topology across local and global tokens.</w:t></w:r>'
        + "</w:p>"
        + "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr>"
        + "</w:body></w:document>"
    )

    def _pid_attrs(hex_id: str) -> str:
        if not include_comment_para_ids:
            return ""
        return f' w14:paraId="{hex_id}" w14:textId="77777777"'

    comments_xml = (
        XML_DECLARATION
        + f'<w:comments xmlns:w="{NAMESPACES["w"]}" xmlns:w14="{NAMESPACES["w14"]}" '
        + f'xmlns:w15="{NAMESPACES["w15"]}" xmlns:mc="{NAMESPACES["mc"]}" '
        + 'mc:Ignorable="w14 w15">'
        + '<w:comment w:id="0" w:author="Reviewer #1" w:date="2026-03-10T08:30:00Z" w:initials="R1">'
        + f"<w:p{_pid_attrs('21B00001')}>"
        + '<w:pPr><w:pStyle w:val="CommentText"/></w:pPr>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>'
        + "<w:r><w:t>Please state the exact asymptotic complexity bound here instead of calling it generic sparse attention.</w:t></w:r>"
        + "</w:p></w:comment>"
        + '<w:comment w:id="1" w:author="Reviewer #1" w:date="2026-03-10T08:42:00Z" w:initials="R1">'
        + f"<w:p{_pid_attrs('21B00002')}>"
        + '<w:pPr><w:pStyle w:val="CommentText"/></w:pPr>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>'
        + "<w:r><w:t>Clarify that Figure 2 depicts the two-stage block routing topology rather than a generic flow diagram.</w:t></w:r>"
        + "</w:p></w:comment>"
        + '<w:comment w:id="2" w:author="Advisor (Prof. Lin)" w:date="2026-03-11T14:10:00Z" w:initials="PL">'
        + f"<w:p{_pid_attrs('21B00003')}>"
        + '<w:pPr><w:pStyle w:val="CommentText"/></w:pPr>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>'
        + "<w:r><w:t>建议补充具体窗口长度（128K context window），并将批注高亮锚定到完整修订短语上。</w:t></w:r>"
        + "</w:p></w:comment>"
        + '<w:comment w:id="3" w:author="Reviewer #2" w:date="2026-03-12T11:05:00Z" w:initials="R2">'
        + f"<w:p{_pid_attrs('21B00004')}>"
        + '<w:pPr><w:pStyle w:val="CommentText"/></w:pPr>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>'
        + "<w:r><w:t>Could you also evaluate zero-warmup convergence on 256K-token genomics sequences in the camera-ready version?</w:t></w:r>"
        + "</w:p></w:comment>"
        + "</w:comments>"
    )

    comments_ext_xml = (
        XML_DECLARATION
        + f'<w15:commentsEx xmlns:w15="{NAMESPACES["w15"]}" xmlns:mc="{NAMESPACES["mc"]}" '
        + 'mc:Ignorable="w15">'
        + '<w15:commentEx w15:paraId="21B00001" w15:done="0"/>'
        + '<w15:commentEx w15:paraId="21B00002" w15:done="0"/>'
        + '<w15:commentEx w15:paraId="21B00003" w15:done="0"/>'
        + '<w15:commentEx w15:paraId="21B00004" w15:done="0"/>'
        + "</w15:commentsEx>"
    )

    people_xml = (
        XML_DECLARATION
        + f'<w15:people xmlns:w15="{NAMESPACES["w15"]}" xmlns:mc="{NAMESPACES["mc"]}" '
        + f'xmlns:wpsCustomData="{NAMESPACES["wpsCustomData"]}" mc:Ignorable="w15">'
        + '<w15:person w15:author="Reviewer #1">'
        + '<w15:presenceInfo w15:providerId="AD" w15:userId="reviewer1@conference.org"/>'
        + "</w15:person>"
        + '<w15:person w15:author="Advisor (Prof. Lin)">'
        + '<w15:presenceInfo w15:providerId="WPS" w15:userId="avatar_prof_lin_uid_9842"/>'
        + "</w15:person>"
        + '<w15:person w15:author="Reviewer #2">'
        + '<w15:presenceInfo w15:providerId="AD" w15:userId="reviewer2@conference.org"/>'
        + "</w15:person>"
        + "</w15:people>"
    )

    with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("word/_rels/document.xml.rels", document_rels_xml.encode("utf-8"))
        zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))
        zf.writestr("word/comments.xml", comments_xml.encode("utf-8"))
        if include_comments_extended:
            zf.writestr("word/commentsExtended.xml", comments_ext_xml.encode("utf-8"))
        if include_people_xml:
            zf.writestr("word/people.xml", people_xml.encode("utf-8"))

    return dest


def build_demo_rebuttal_manifest() -> dict[str, Any]:
    """Return a ready-to-apply demo rebuttal JSON specification."""
    return {
        "meta": {
            "source_file": "sample_paper.docx",
            "author": "Dr. Sarah Chen",
            "initials": "SC",
            "date": "2026-03-15T16:20:00Z",
        },
        "rebuttals": [
            {
                "para_id": "21B00001",
                "comment_id": "0",
                "reviewer": "Reviewer #1",
                "reply": (
                    "Thank you for pointing this out. We have updated Section 1 to explicitly "
                    "state the O(N log N) block-sparse linear attention bound and proved it in Appendix A."
                ),
                "resolved": True,
                "replace_text": {
                    "old": "sparse attention",
                    "new": "O(N log N) block-sparse attention",
                },
                "highlight_phrase": "O(N log N) block-sparse attention",
            },
            {
                "para_id": "21B00002",
                "comment_id": "1",
                "reviewer": "Reviewer #1",
                "reply": (
                    "Clarified! We revised the prose preceding the cross-reference to explicitly "
                    "specify the two-stage block routing topology while keeping the native Word REF field intact."
                ),
                "resolved": True,
                "replace_text": {
                    "old": "The token routing topology is shown in ",
                    "new": "The two-stage block routing topology is illustrated in ",
                },
                "highlight_phrase": "two-stage block routing topology is illustrated in Figure 2",
            },
            {
                "para_id": "21B00003",
                "comment_id": "2",
                "reviewer": "Advisor (Prof. Lin)",
                "reply": "已按建议补充 128K context window 定量指标，并将高亮范围精确对齐至修订后的完整术语短语。",
                "resolved": True,
                "replace_text": {
                    "old": "上下文窗口",
                    "new": "128K 上下文窗口 (128K context window)",
                },
                "highlight_phrase": "128K 上下文窗口 (128K context window)",
            },
            {
                "para_id": "21B00004",
                "comment_id": "3",
                "reviewer": "Reviewer #2",
                "reply": (
                    "Great suggestion! Preliminary 128K zero-warmup runs already converge within 1.2% perplexity.\n"
                    "We are currently running the full 256K genomics benchmark cluster job and are keeping this "
                    "thread marked Open until Table 4 is finalized for the camera-ready version."
                ),
                "resolved": False,
                "replace_text": None,
                "highlight_phrase": "sliding-window warmup",
            },
        ],
    }


def run_demo(output_dir: str | Path = "./demo_output") -> dict[str, Path]:
    """Generate synthetic manuscript + rebuttal JSON, apply replies & highlights, and export response letters."""
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    sample_docx = out_dir / "sample_paper.docx"
    rebuttal_json = out_dir / "rebuttal.json"
    revised_docx = out_dir / "sample_paper_revised.docx"
    letter_md = out_dir / "response_letter.md"
    letter_tex = out_dir / "response_letter.tex"

    create_synthetic_manuscript(sample_docx)
    manifest = build_demo_rebuttal_manifest()
    rebuttal_json.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    apply_rebuttal(sample_docx, rebuttal_json, revised_docx)
    generate_response_letter(
        revised_docx,
        output_path=letter_md,
        fmt="markdown",
        manuscript_id="ICML-2026-4812",
    )
    generate_response_letter(
        revised_docx,
        output_path=letter_tex,
        fmt="latex",
        manuscript_id="ICML-2026-4812",
    )

    return {
        "sample_docx": sample_docx,
        "rebuttal_json": rebuttal_json,
        "revised_docx": revised_docx,
        "letter_md": letter_md,
        "letter_tex": letter_tex,
    }
