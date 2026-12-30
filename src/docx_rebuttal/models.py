"""Data models and exceptions for docx-rebuttal."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any


class DocxRebuttalError(Exception):
    """Base exception for all docx-rebuttal errors."""


class DocxLockedError(DocxRebuttalError, PermissionError):
    """Raised when a target .docx file is locked by Word or WPS Office."""


class RebuttalApplyError(DocxRebuttalError):
    """Raised when a rebuttal specification cannot be safely applied."""


@dataclass
class ReplyInfo:
    """An existing or newly injected threaded reply comment."""

    comment_id: str
    para_id: str | None
    parent_para_id: str
    author: str
    initials: str
    date: str
    text: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class CommentThread:
    """A root reviewer comment and its anchor, context, status, and replies."""

    comment_id: str
    para_id: str | None
    author: str
    initials: str
    date: str
    text: str
    resolved: bool
    anchor_text: str
    paragraph_index: int | None
    paragraph_para_id: str | None
    paragraph_context: str
    has_complex_field: bool = False
    anchor_collapsed: bool = False
    replies: list[ReplyInfo] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class TrackedChangeInfo:
    """A Word tracked insertion (<w:ins>) or deletion (<w:del>)."""

    change_type: str  # "insert" | "delete"
    change_id: str
    author: str
    date: str
    text: str
    paragraph_index: int | None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class PersonInfo:
    """An author entry in word/people.xml (preserves native avatars/presence)."""

    author: str
    provider_id: str | None = None
    user_id: str | None = None
    has_custom_extension: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class InspectionReport:
    """Complete read-only inspection result for a .docx manuscript."""

    file_path: str
    threads: list[CommentThread]
    tracked_changes: list[TrackedChangeInfo]
    people: list[PersonInfo]
    has_comments_xml: bool
    has_comments_extended: bool
    has_people_xml: bool
    media_files: list[dict[str, Any]] = field(default_factory=list)

    @property
    def total_comments_count(self) -> int:
        return len(self.threads) + sum(len(t.replies) for t in self.threads)

    @property
    def resolved_count(self) -> int:
        return sum(1 for t in self.threads if t.resolved)

    def to_dict(self) -> dict[str, Any]:
        return {
            "file_path": self.file_path,
            "summary": {
                "root_comments": len(self.threads),
                "total_replies": sum(len(t.replies) for t in self.threads),
                "total_comments": self.total_comments_count,
                "resolved_threads": self.resolved_count,
                "unresolved_threads": len(self.threads) - self.resolved_count,
                "tracked_insertions": sum(
                    1 for c in self.tracked_changes if c.change_type == "insert"
                ),
                "tracked_deletions": sum(
                    1 for c in self.tracked_changes if c.change_type == "delete"
                ),
                "people_entries": len(self.people),
                "has_comments_xml": self.has_comments_xml,
                "has_comments_extended": self.has_comments_extended,
                "has_people_xml": self.has_people_xml,
                "media_count": len(self.media_files),
            },
            "threads": [t.to_dict() for t in self.threads],
            "tracked_changes": [c.to_dict() for c in self.tracked_changes],
            "people": [p.to_dict() for p in self.people],
            "media_files": self.media_files,
        }


@dataclass
class TextReplacement:
    """Single text replacement rule inside a comment's host paragraph."""

    old: str
    new: str


@dataclass
class RebuttalItem:
    """Single revision + reply instruction targeting a reviewer comment."""

    para_id: str | None = None
    comment_id: str | None = None
    reply: str | None = None
    resolved: bool | None = None
    author: str | None = None
    initials: str | None = None
    date: str | None = None
    replace_text: list[TextReplacement] = field(default_factory=list)
    replace_anchor_with: str | None = None
    highlight_phrase: str | None = None


@dataclass
class RebuttalSpec:
    """Parsed JSON rebuttal specification."""

    author: str = "Author"
    initials: str = "AU"
    date: str | None = None
    items: list[RebuttalItem] = field(default_factory=list)


@dataclass
class AppliedActionSummary:
    """Summary of what changed for a single parent comment thread."""

    parent_comment_id: str
    parent_para_id: str
    reply_comment_id: str | None
    reply_para_id: str | None
    reply_action: str  # "inserted" | "updated" | "none"
    resolved: bool
    text_replaced: bool
    highlight_reanchored: bool
    final_highlight: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class ApplyResult:
    """Outcome of applying a RebuttalSpec to a .docx file."""

    input_path: str
    output_path: str
    dry_run: bool
    actions: list[AppliedActionSummary]
    skipped_unfilled: int = 0
    bootstrapped_parts: list[str] = field(default_factory=list)
    verification: VerificationReport | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "input_path": self.input_path,
            "output_path": self.output_path,
            "dry_run": self.dry_run,
            "skipped_unfilled": self.skipped_unfilled,
            "bootstrapped_parts": self.bootstrapped_parts,
            "actions": [a.to_dict() for a in self.actions],
            "verification": self.verification.to_dict() if self.verification else None,
        }


@dataclass
class VerificationIssue:
    """Single structural or cross-reference issue detected during verification."""

    severity: str  # "error" | "warning"
    code: str
    message: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class HighlightSpanSummary:
    """Verified highlight span for a root comment thread."""

    comment_id: str
    para_id: str | None
    author: str
    resolved: bool
    reply_count: int
    highlight: str
    has_complex_field: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class VerificationReport:
    """Complete OOXML + optional Word COM verification report."""

    file_path: str
    valid: bool
    xml_parts_checked: int
    root_comments: int
    reply_comments: int
    total_comments: int
    highlights: list[HighlightSpanSummary] = field(default_factory=list)
    issues: list[VerificationIssue] = field(default_factory=list)
    word_com_checked: bool = False
    word_com_comments_count: int | None = None
    word_com_field_errors: int | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "file_path": self.file_path,
            "valid": self.valid,
            "xml_parts_checked": self.xml_parts_checked,
            "root_comments": self.root_comments,
            "reply_comments": self.reply_comments,
            "total_comments": self.total_comments,
            "highlights": [h.to_dict() for h in self.highlights],
            "issues": [i.to_dict() for i in self.issues],
            "word_com_checked": self.word_com_checked,
            "word_com_comments_count": self.word_com_comments_count,
            "word_com_field_errors": self.word_com_field_errors,
        }
