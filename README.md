<div align="center">

# `docx-rebuttal`

**Lossless Word & WPS `.docx` Reviewer Comment Reply Injector, `Resolved` Status Marker, Precision Phrase Highlighter & Point-by-Point Response Letter Compiler**

[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Zero Dependencies](https://img.shields.io/badge/Dependencies-Zero%20(Pure%20Stdlib)-10B981)](#why-docx-rebuttal)
[![Word & WPS Compatible](https://img.shields.io/badge/OOXML-Word%202016--365%20%26%20WPS-2563EB)](#ooxml-engineering-deep-dive)
[![AI Agent Skill](https://img.shields.io/badge/Agent%20Skill-Claude%20Code%20%7C%20Codex%20%7C%20Cursor%20%7C%20Antigravity-8B5CF6)](#ai-coding-agent-skill-claude-code--codex--cursor--antigravity)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B)](./LICENSE)

**English** | [简体中文](./README_zh-CN.md)

<br/>

<img src="./assets/hero.svg" alt="docx-rebuttal vs python-docx comparison" width="900"/>

</div>

---

## Why `docx-rebuttal`?

Every researcher, graduate student, lawyer, and AI coding-agent user hits the same wall when revising an advisor- or reviewer-annotated `.docx` manuscript:

- **High-level libraries like `python-docx` rebuild XML destructively** — wiping out native reviewer avatars (`word/people.xml`), flattening threaded replies (`word/commentsExtended.xml`), erasing `Resolved / 已解决` checkmarks (`w15:done="1"`), or collapsing phrase-level comment highlights (`w:commentRangeStart` .. `w:commentRangeEnd`) down to a zero-width `|` caret.
- **Existing comment CLI tools only *extract* comments out to a table** — they cannot write threaded replies, `Resolved` badges, and revised phrase highlights **losslessly back into the `.docx`**.
- **Authors maintain two drifting files** — manually copy-pasting margin replies between the `.docx` manuscript and a separate journal *Point-by-Point Response to Reviewers* document.

**`docx-rebuttal` closes the entire single-file academic & legal review loop** using pure Python 3.10+ standard library (`zipfile` + `xml.etree.ElementTree`, **zero external runtime dependencies**) and ships with a ready-to-drop [`SKILL.md`](./skills/docx-rebuttal/SKILL.md) for **Claude Code, OpenAI Codex, Cursor, and Antigravity**.

### How It Compares

| Capability | `python-docx` / Naive XML Edit | Comment Extractors (`docx-reply`, etc.) | Pandoc / Markdown Round-Trip | **`docx-rebuttal`** |
| :--- | :---: | :---: | :---: | :---: |
| Byte-for-byte preservation of untouched `.docx` parts (`media/*`, `styles.xml`, equations) | ❌ | ➖ *(Read-only)* | ❌ | ✅ |
| Preserves native reviewer avatars & presence (`word/people.xml`) | ❌ | ➖ *(Read-only)* | ❌ | ✅ |
| Injects native **threaded replies** (`word/commentsExtended.xml` `w15:paraIdParent`) | ❌ | ❌ | ❌ | ✅ |
| Toggles **`Resolved` (`已解决`, `w15:done="1"`)** / **`Open` (`未解决`)** status | ❌ | ❌ | ❌ | ✅ |
| In-place cross-run text revision preserving `<w:rPr>` bold/italic/fonts | ⚠️ Fragile | ❌ | ❌ | ✅ |
| Precision `<w:r>` run-splitting to highlight the exact revised phrase | ❌ | ❌ | ❌ | ✅ |
| Word `REF` cross-reference (`Figure 2`, `Table 1`) field-update (`F9`) safe | ❌ | ➖ | ❌ | ✅ |
| **Idempotent AI re-runs** (updates replies in-place without duplicates) | ❌ | ❌ | ❌ | ✅ |
| Auto-compiles **Point-by-Point Response Letter** (`.md` & `.tex`) from `.docx` | ❌ | ⚠️ Table only | ❌ | ✅ |
| External runtime dependencies | `lxml` | Varies | Pandoc binary | **0 (Pure Python stdlib)** |

---

## 3-Second Quick Start

Try the built-in synthetic academic manuscript demo immediately (no external packages required):

```bash
# Run directly from GitHub with uvx (zero install)
uvx --from git+https://github.com/Pinsolution/docx-rebuttal docx-rebuttal demo -d ./demo_output

# Or install globally via uv / pipx / pip
uv tool install git+https://github.com/Pinsolution/docx-rebuttal
# or: pip install git+https://github.com/Pinsolution/docx-rebuttal.git
docx-rebuttal demo -d ./demo_output
```

Want to inspect the output in Microsoft Word or WPS Office right now without installing anything? Download [`examples/quick_demo/sample_paper_revised.docx`](./examples/quick_demo/sample_paper_revised.docx) and [`examples/quick_demo/response_letter.md`](./examples/quick_demo/response_letter.md) directly from this repository!

---

## The 4-Step Review & Rebuttal Workflow

### 1. `inspect` — Extract Comments, `paraId`s, Highlights & Generate a JSON Manifest

```bash
docx-rebuttal inspect manuscript.docx -o rebuttal.json --author "Dr. Sarah Chen" --initials "SC"
```

Prints a clean terminal audit of every reviewer thread, exact highlighted `Anchor`, host paragraph context, tracked changes (`<w:ins>` / `<w:del>`), and `people.xml` avatar status, while writing a ready-to-fill `rebuttal.json`:

```text
Manuscript : manuscript.docx
Threads    : 4 root comments (0 resolved ✓, 4 open ○) | 0 threaded replies
Revisions  : 1 insertions (<w:ins>), 1 deletions (<w:del>) | Media: 0 files
OOXML Meta : commentsExtended.xml=present | people.xml=present (3 authors)
----------------------------------------------------------------------------------------
#01 [OPEN ○] id=0 para_id=21B00001 | Reviewer #1 (2026-03-10T08:30:00Z)
    Anchor  : 'sparse attention'
    Context : 1. Methodology: Our proposed sparse attention reduces peak memory consumption…
    Comment : Please state the exact asymptotic complexity bound here.
```

### 2. Fill `rebuttal.json` (Manually or via Claude Code / Codex / Cursor / Antigravity)

```json
{
  "meta": {
    "source_file": "manuscript.docx",
    "author": "Dr. Sarah Chen",
    "initials": "SC"
  },
  "rebuttals": [
    {
      "para_id": "21B00001",
      "comment_id": "0",
      "reply": "Thank you for pointing this out. We updated Section 1 to explicitly state the O(N log N) block-sparse linear attention bound and proved it in Appendix A.",
      "resolved": true,
      "replace_text": {
        "old": "sparse attention",
        "new": "O(N log N) block-sparse attention"
      },
      "highlight_phrase": "O(N log N) block-sparse attention"
    },
    {
      "para_id": "21B00002",
      "comment_id": "1",
      "reply": "Clarified! We revised the prose preceding Figure 2 while keeping the native Word REF cross-reference intact.",
      "resolved": true,
      "replace_text": {
        "old": "The token routing topology is shown in ",
        "new": "The two-stage block routing topology is illustrated in "
      },
      "highlight_phrase": "two-stage block routing topology is illustrated in Figure 2"
    }
  ]
}
```

> **Tip — Partial Templates & Highlight-Only Passes:**
> - Any template slot left with `"reply": ""` (and no edits) is automatically skipped without altering its resolved status—so you can address comments incrementally!
> - Set `"reply": null` with `"highlight_phrase": "..."` to re-anchor a highlight span **without touching `word/comments.xml`** (preserving hand-edited replies in Word/WPS byte-for-byte).

### 3. `apply` — Patch the `.docx` Losslessly & Verify Every `HIGHLIGHT` Span

```bash
docx-rebuttal apply manuscript.docx rebuttal.json -o manuscript_revised.docx
```

```text
[APPLIED LOSSLESSLY] manuscript.docx -> manuscript_revised.docx
----------------------------------------------------------------------------------------
  parent_id=0  para_id=21B00001 | RESOLVED ✓ | reply=inserted(id=4), text=revised, anchor=split | HIGHLIGHT='O(N log N) block-sparse attention'
  parent_id=1  para_id=21B00002 | RESOLVED ✓ | reply=inserted(id=5), text=revised, anchor=split | HIGHLIGHT='two-stage block routing topology is illustrated in Figure 2'
----------------------------------------------------------------------------------------
Built-in Verification: PASS ✓ (8 XML parts valid, 8 comments verified, 0 issues)
```

Re-running `apply` on `manuscript_revised.docx` is **idempotent by default**: existing replies by the same `author` are updated in-place rather than duplicated (pass `--append` when you intentionally want an additional follow-up reply in the thread, or `--dry-run` to simulate first).

### 4. `letter` & `verify` — Export Journal Response Letters & Run Deep Integrity Checks

Single source of truth: reply once inside the `.docx`, then compile a submission-ready **Point-by-Point Response to Reviewers** in **Markdown** or standalone compilable **LaTeX**:

```bash
# Export Markdown response letter grouped by Reviewer
docx-rebuttal letter manuscript_revised.docx -o response_letter.md --manuscript-id "ICML-2026-4812"

# Export standalone LaTeX response letter (with \hl{...} yellow manuscript highlights!)
docx-rebuttal letter manuscript_revised.docx -o response_letter.tex --format latex --manuscript-id "ICML-2026-4812"

# Run deep OOXML cross-reference & field-safety verification (+ optional Windows Word/WPS COM check)
docx-rebuttal verify manuscript_revised.docx
docx-rebuttal verify manuscript_revised.docx --word-com
```

---

## AI Coding Agent Skill (Claude Code / Codex / Cursor / Antigravity)

`docx-rebuttal` includes a portable [`skills/docx-rebuttal/SKILL.md`](./skills/docx-rebuttal/SKILL.md) that teaches AI coding agents how to inspect `.docx` comments, draft surgical JSON revisions, apply threaded replies idempotently, and export formal response letters—without ever reaching for destructive XML rebuilders.

### One-Line Skill Installation

```bash
# Claude Code (project or global ~/.claude/skills/)
mkdir -p .claude/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .claude/skills/docx-rebuttal/SKILL.md

# OpenAI Codex CLI
mkdir -p .agents/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .agents/skills/docx-rebuttal/SKILL.md

# Cursor
mkdir -p .cursor/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .cursor/skills/docx-rebuttal/SKILL.md

# Google Antigravity
mkdir -p .agent/skills/docx-rebuttal && curl -fsSL https://raw.githubusercontent.com/Pinsolution/docx-rebuttal/main/skills/docx-rebuttal/SKILL.md -o .agent/skills/docx-rebuttal/SKILL.md
```

*(Or clone this repo and copy `skills/docx-rebuttal/SKILL.md` into your agent's `skills/` folder.)*

### Example Prompt for Your AI Agent

> *"Inspect `advisor_review.docx` using `docx-rebuttal`, revise the manuscript paragraphs to address every comment, inject polite point-by-point threaded replies as `'Dr. Sarah Chen'`, mark completed comments Resolved while leaving open empirical questions Unresolved, save to `advisor_review_v2.docx`, and generate `response_letter.md`."*

---

## Python Library API

Use `docx-rebuttal` directly inside your own Python pipelines:

```python
from docx_rebuttal import (
    inspect_docx,
    apply_rebuttal,
    generate_response_letter,
    verify_docx,
)

report = inspect_docx("manuscript.docx")
for thread in report.threads:
    print(thread.para_id, thread.author, thread.anchor_text, thread.text)

result = apply_rebuttal(
    input_path="manuscript.docx",
    spec_source=[
        {
            "para_id": report.threads[0].para_id,
            "reply": "Clarified asymptotic complexity in Section 1.",
            "resolved": True,
            "replace_text": {"old": "sparse attention", "new": "O(N log N) block-sparse attention"},
            "highlight_phrase": "O(N log N) block-sparse attention",
        }
    ],
    output_path="manuscript_revised.docx",
    author="Dr. Sarah Chen",
    initials="SC",
)

assert verify_docx("manuscript_revised.docx").valid
generate_response_letter("manuscript_revised.docx", output_path="response_letter.md")
```

---

## OOXML Engineering Deep-Dive

Why do almost all custom `.docx` scripts trigger repair warnings or misalign replies across Microsoft Word and WPS Office? `docx-rebuttal` solves five subtle OOXML specification traps under the hood:

1. **The `ElementTree` + `mc:Ignorable` Repair-Dialog Trap**:
   Word documents declare `<w:document ... mc:Ignorable="w14 w15 w16se wp14 wpsCustomData">`. Python's `xml.etree.ElementTree.tostring()` silently drops `xmlns:*` declarations for prefixes not actively used on an element tag—causing Microsoft Word to refuse to open the file with *"Unspecified error — Part: /word/document.xml, Line: 2"*. `docx-rebuttal` captures and re-binds every root vendor namespace and `mc:Ignorable` prefix losslessly, and validates them in `docx-rebuttal verify`.
2. **Immutable 31-Bit `w14:paraId` Last-Paragraph Threading (`[MS-DOCX] §2.5.3.1`)**:
   Word renumbers integer `w:id` attributes whenever comments are deleted. True comment threading in `word/commentsExtended.xml` (`<w15:commentEx w15:paraId="..." w15:paraIdParent="..." w15:done="1"/>`) keys on the `w14:paraId` of the **last `<w:p>` paragraph** inside each `<w:comment>`, restricted to positive signed 32-bit hex values (`0 < id < 0x80000000`). On legacy `.docx` files (e.g., Google Docs or LibreOffice exports) missing `w14:paraId` or `commentsExtended.xml`, `docx-rebuttal` automatically backfills compliant `paraId`s and registers `[Content_Types].xml` + `word/_rels/document.xml.rels`.
3. **WPS Office Off-by-One Reply Marker Placement**:
   Piling `<w:commentReference>` runs at paragraph index `0` causes WPS Office to shift reply ownership by one thread. `docx-rebuttal` clones the document's native `CommentReference` `<w:r>` wrapper and inserts each reply's `<w:commentReference>` **immediately after** its parent's `<w:commentReference>` right after `<w:commentRangeEnd>`.
4. **Precision Boundary `<w:r>` Run-Splitting**:
   Manuscript phrases frequently span multiple runs due to spellcheck or `rsidR` history, or sit inside a much longer run. `docx-rebuttal` splits only the exact start/end boundary `<w:r><w:t>` elements via `copy.deepcopy(run)`, preserving 100% of `<w:rPr>` character styling (bold, fonts, colors, East Asian font hints) and `xml:space="preserve"`.
5. **Word `w:fldChar` Complex `REF` Field Snapping**:
   If a `<w:commentRangeEnd>` or `<w:commentReference>` lands inside a `w:fldChar` `begin .. separate .. end` block (such as an automated `Figure 2` cross-reference), pressing `F9` (`doc.Fields.Update()`) in Word regenerates the field result and **deletes the comment**. `docx-rebuttal` detects complex field boundaries automatically and snaps comment range markers cleanly outside `fldCharType="begin"` and `fldCharType="end"`.

---

## Development & Testing

```bash
git clone https://github.com/Pinsolution/docx-rebuttal.git
cd docx-rebuttal
pip install -e .
python -m unittest discover -s tests -v
```

## License

Released under the [MIT License](./LICENSE).
