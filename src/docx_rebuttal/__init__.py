"""docx-rebuttal: Lossless Word/WPS .docx reviewer comment reply injector & rebuttal letter generator."""

from .demo import run_demo
from .inspect_doc import build_rebuttal_template, inspect_docx
from .letter import generate_response_letter
from .models import (
    ApplyResult,
    CommentThread,
    DocxLockedError,
    DocxRebuttalError,
    InspectionReport,
    PersonInfo,
    RebuttalApplyError,
    RebuttalItem,
    RebuttalSpec,
    ReplyInfo,
    TrackedChangeInfo,
    VerificationIssue,
    VerificationReport,
)
from .patcher import apply_rebuttal, load_rebuttal_spec
from .verify_doc import verify_docx

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "ApplyResult",
    "CommentThread",
    "DocxLockedError",
    "DocxRebuttalError",
    "InspectionReport",
    "PersonInfo",
    "RebuttalApplyError",
    "RebuttalItem",
    "RebuttalSpec",
    "ReplyInfo",
    "TrackedChangeInfo",
    "VerificationIssue",
    "VerificationReport",
    "apply_rebuttal",
    "build_rebuttal_template",
    "generate_response_letter",
    "inspect_docx",
    "load_rebuttal_spec",
    "run_demo",
    "verify_docx",
]
