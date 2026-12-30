---
name: docx-rebuttal
description: >-
  Lossless Word/WPS `.docx` reviewer comment reply injector, Resolved (`已解决`)
  status marker, precision phrase-level highlight restorer, and Point-by-Point
  Response Letter generator (Markdown & LaTeX). Use whenever inspecting,
  revising, or replying to advisor, peer-reviewer, or legal comments inside a
  `.docx` manuscript without breaking avatars (`people.xml`), threaded comment
  hierarchies (`commentsExtended.xml`), styles, or Word `REF` cross-references.
---

# `docx-rebuttal` — Lossless Word/WPS `.docx` Review & Rebuttal Workflow

Use `docx-rebuttal` whenever a user asks you to inspect, address, reply to, or
compile a response letter from an advisor- or reviewer-annotated `.docx` file.

## Golden Rules for AI Coding Agents

1. **NEVER rebuild a reviewer-annotated `.docx` from scratch with `python-docx`**
   — rebuilding wipes `word/people.xml` (reviewer avatars), flattens
   `word/commentsExtended.xml` (threaded replies & `Resolved / 已解决` badges),
   and collapses phrase-level comment highlights.
2. **Always write to a distinct output filename first** (e.g.,
   `manuscript_revised.docx`) unless the user explicitly asks to overwrite in
   place — and verify the file is not locked open in Word/WPS.
3. **Target comments by immutable `para_id` (`w14:paraId`), with fallback to
   `comment_id` (`w:id`)** — Word renumbers integer `w:id` when comments are
   deleted, whereas `w14:paraId` is permanent.
4. **Never overwrite dynamic text inside a Word `REF` complex field** (`Figure 2`,
   `Table 1`) via `replace_text` — revise prose *outside* the `REF` field and
   use `highlight_phrase` to wrap across the prose + `REF` field safely.

## Installation Check

`docx-rebuttal` uses pure Python 3.10+ standard library (zero external packages):

```bash
docx-rebuttal --version || pip install docx-rebuttal
# Or run directly without installation via uv:
uvx docx-rebuttal --version
```

## Standard 4-Step Agent Workflow

### Step 1: Inspect the Manuscript & Generate a JSON Rebuttal Manifest

```bash
docx-rebuttal inspect manuscript.docx -o rebuttal.json --author "Author Name" --initials "AN"
```

Read `rebuttal.json`. Each entry in `"rebuttals"` provides:
- `para_id` / `comment_id`: immutable comment identifiers
- `reviewer` & `reviewer_comment`: who asked what
- `original_anchor`: exact text currently highlighted by the reviewer
- `paragraph_context`: full visible text of the host paragraph
- `has_complex_field`: `true` if the paragraph contains a Word `REF` field

### Step 2: Fill `rebuttal.json` with Replies, Edits & Exact Highlight Spans

Edit `rebuttal.json` for each comment you are addressing:

```json
{
  "meta": {
    "author": "Dr. Sarah Chen",
    "initials": "SC"
  },
  "rebuttals": [
    {
      "para_id": "21B00001",
      "comment_id": "0",
      "reply": "Thank you for pointing this out. We updated Section 1 to state the exact O(N log N) bound and added the proof in Appendix A.",
      "resolved": true,
      "replace_text": {
        "old": "sparse attention",
        "new": "O(N log N) block-sparse attention"
      },
      "highlight_phrase": "O(N log N) block-sparse attention"
    }
  ]
}
```

Key capabilities per item:
- `"reply"`: Supports multi-paragraph responses separated by `\n`. Leave `""` to skip an item for later, or `null` for a highlight-only / status-only update that leaves existing comment text untouched.
- `"resolved"`: `true` marks the thread **Resolved (`已解决`, `w15:done="1"`)** in Word 2016–365 & WPS Office; `false` keeps it **Open (`未解决`, `w15:done="0"`)**.
- `"replace_text"`: `{"old": "...", "new": "..."}` (or a list of `{old, new}` objects) replaces text cleanly across split XML runs while preserving `<w:rPr>` bold/italic/font formatting.
- `"highlight_phrase"`: Splits boundary `<w:r><w:t>` runs via `deepcopy` and wraps `<w:commentRangeStart>` .. `<w:commentRangeEnd>` + parent & reply `<w:commentReference>` markers around the exact revised phrase.

### Step 3: Apply Losslessly (Idempotent by Default)

```bash
docx-rebuttal apply manuscript.docx rebuttal.json -o manuscript_revised.docx
```

- **Idempotent iteration**: Re-running `apply` on `manuscript_revised.docx` with the same `author` updates existing replies **in-place** without creating duplicate reply bubbles. Pass `--append` only when intentionally adding a second follow-up reply to the same thread.
- Built-in verification prints every thread's status and exact `HIGHLIGHT='...'` span automatically.

### Step 4: Verify Integrity & Export the Point-by-Point Response Letter

```bash
# Deep OOXML referential & field-safety verification (add --word-com on Windows if Word/WPS is installed)
docx-rebuttal verify manuscript_revised.docx

# Export formal journal submission Point-by-Point Response to Reviewers (Markdown or LaTeX)
docx-rebuttal letter manuscript_revised.docx -o response_letter.md --manuscript-id "MS-2026-01"
docx-rebuttal letter manuscript_revised.docx -o response_letter.tex --format latex
```
