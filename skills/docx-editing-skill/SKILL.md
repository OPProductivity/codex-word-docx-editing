---
name: docx-editing-skill
description: Safe Microsoft Word .docx editing workflow for Codex agents. Use when editing, commenting, rewriting, reordering, validating, or inspecting Word DOCX files while preserving formatting and avoiding Word repair/corruption warnings. Use the Windows live Word helper for an open DOCX, including italics, highlights, strikethrough, native comments, tracked changes, grouped Undo and guarded save/close/reopen for package edits. Covers lxml OOXML edits, Open XML SDK, Word COM validation, comments, backups, copy-first tests, strikethrough review proposals, multi-pass pipelines, and optional visual layout checks.
---

# DOCX Editing Skill

Use this skill whenever a task edits an existing `.docx` or adds Word comments while preserving formatting. The main risk is not invalid XML; it is XML that generic tools accept but Microsoft Word opens as corrupted. Follow the protocol, not intuition.

## Desktop setup

Use the scripts beside this SKILL.md, including when another DOCX skill is installed. On Windows check for `$HOME/.local/share/docx-live/Scripts/python.exe` and the packages in requirements.txt before contacting Word. If absent, explain the local requirements and get permission before installing dependencies. For a first install with uv, set $skill to the directory containing this file and run the following in PowerShell. Never reset an existing environment.

```powershell
$venv = "$HOME/.local/share/docx-live"
if (Test-Path $venv) { throw "Inspect existing environment first" }
uv venv $venv --python 3.14
$py = "$venv/Scripts/python.exe"
uv pip install --python $py -r "$skill/requirements.txt"
& $py "$skill/scripts/word_plan_tests.py"
```

## First check whether the target is open

Prefer background automation. Reserve computer use for operations that genuinely require UI interaction. Use the installed helper for supported tasks. Do not write an alternative Word automation script.

For an open Word document read [the live Word procedure](references/live-word.md) first. Use live editing whenever it covers the entire request, preserving Word's Undo history. For authorized edits requiring closed-file features such as creating or moving bookmarks, splitting paragraphs or adding page breaks, use [guarded save, close and reopen](references/word-session.md) with scripts/word_session.py. Tell the writer in a working message that the helper keeps the last saved version, saves pending work by default and keeps that version too, that they can change this setting, and that closing loses Undo history. Ask whether to proceed now or later unless previously authorized for this scope. Never switch modes to bypass a live safety stop. On a guarded interruption inspect interruption.json if present. Report the saved file, remaining working copy and reopen state separately. Never repeat a replacement just because reopening failed. For planning only, never save or close.

If the writer closes a document for the requested edit, automatically reopen the verified original in Word after the edit succeeds, unless the writer prefers otherwise. Respect standing reopening preferences. If the document was already closed before the task, leave it closed unless the writer asks to open it or has a standing preference to do so.

### Standard live edits
For live access use scripts/live_word.py list to identify the exact process, active target, saved state and tracking. For a live task, including planning only, read [editing plans](references/editing-plans.md). Use snapshot --for-edit for authorized edits. Use plain snapshot for read-only inspection. Run preview --snapshot ... --edits ... --out ... and inspect its exact context and warnings. Apply requires that original --preview file. Plain check is syntax only. When given a helper snapshot for offline planning, use it directly and do not run list, open Word or contact Word. A sample is in scripts/example-plan.json and the reusable synthetic end-to-end test is scripts/word_selfcheck.py. Use the existing engine in the dedicated interpreter. Never rebuild it from scratch. Use snapshot for package inspection of an open file. Apply already includes a backup, rehearsal and verification. Use one JSON plan for text, specific spans, italics, highlighting, single strikethrough, native comments and tracked edits. Existing point bookmarks at paragraph starts can stay in place. Let preview check eligibility. Leave the reader's current window alone during planning and the private rehearsal. When authorized to switch documents, use `apply --temporary-focus` for an inactive saved target. Honor standing authorization. The helper waits for quiet input, selects the target just before live editing and attempts to return to the previous Word window after verification. A skipped return does not justify another edit. Without authorization require an active target for apply. Keep explicit activation for a persistent switch or guarded closure. See live-word.md. Pause typing, saving and switching documents during apply. If the file changed on disk, inspect any intermediate save before recovery. The private trial tests grouped Undo. Never Undo on the user's behalf. Stop on any conflict or unresolved write. Never substitute untracked text for requested revisions. Never improvise a COM editor, interact with multiple instances during writes, terminate hidden Word processes or publish an offline file over an open document. Test on copies and preserve the original if the helper refuses. All package-writing examples below apply only to closed files and staged copies. Use a fresh --out for SDK comments.

If a live write is interrupted, warn the writer that Undo can also remove their typing. Preserve new typing separately before considering Undo. Never automatically retry or clear a pending marker.


## Recovery for open Word documents

Read [recovery storage](references/word-recovery.md). The installed helpers manage their own backups. If temporary recovery links are reported, wait for the same command to finish. It checks every 500 ms for up to 12 seconds. Never start a second writer or remove links manually. Never add a separate sibling backup or run cleanup on a stopped operation. Pass the prepare run’s source.json to word_session.py commit. The receipt identifies the recovery snapshot and the only editable candidate.

## Global Path Behavior

For plugin installs resolve scripts and references relative to this SKILL.md. The PowerShell examples assume a standalone installation under $HOME/.agents/skills. For insertions use a uniformly formatted anchor even when the context includes italics.

This is a global skill. It must work from any current folder and must not assume a project, course, or workspace path. Resolve target files from the user's explicit path or from the current working directory. Place backups, temp files, method-test folders, and default outputs next to the target document or in the current working directory for the active task. For example, if called from `$HOME\Desktop`, keep task artifacts under `$HOME\Desktop` unless the user gives another path.

## Golden Rules

1. Work from a backup before changing a live document.
2. Test any new edit method on a copy before applying it to the target file.
3. Never rewrite DOCX XML with Python `xml.etree.ElementTree`.
4. Use `lxml` for lightweight OOXML edits and native comments.
5. Use `python-docx` (which wraps `lxml`) for paragraph-level prose rewrites.
6. Use Open XML SDK for structured DOCX edits when .NET SDK is available.
7. Use the guarded helper for open documents. For closed files, use Word COM primarily for private validation.
8. Validate with Word `OpenNoRepairDialog` on a temporary copy after package-level edits.
9. Use Poppler/PDF rendering only when visual layout matters.
10. Report exact applied/not-found counts for every edit pass. Never silently skip unmatched edits.

## First Step

For an open document select the appropriate installed helper as described above. For closed-file work read [references/protocol.md](references/protocol.md) before doing nontrivial edits. For closed-file comment-only tasks, you may use `scripts/add_comments_lxml.py` directly after reading its usage below.

## Closed or staged copies only

The commands below are for closed files or disposable snapshots. Never use --replace-live on an open Word document. Closed pipeline match modes, numbering and normalized text are not live plan syntax.

### Inspect DOCX text before editing

Use `scripts/inspect_docx_text.py --json` on a closed copy before building edit needles or comments. Check raw_text and the surrounding passage. The default text collapses whitespace. It exports stable paragraph indices, scopes, styles, part names, structure flags, and text previews.

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\inspect_docx_text.py" `
  --docx "C:\path\file.docx" `
  --scope all `
  --summary `
  --out "C:\path\paragraph-map.txt"
```

Use `--json` when another script or agent step needs structured paragraph metadata.

### Run a safe multi-step pipeline

Use `scripts/docx_pipeline.py` for multi-pass jobs. It creates a backup, runs all steps on a staged copy, validates after each step, and can replace a closed input only after every staged validation passes.

It also writes a `manifest.json` in the pipeline workdir. Successful runs record staged outputs, step payloads, validation payloads, and `final_staged`; failed runs record `failed_step`, `failure_kind`, captured stdout/stderr, and the stopping command so a later session can inspect the exact stopping point.
Use `--preflight-only` when you want every step to run in `--dry-run` mode without writing staged outputs.
Successful pipeline workdirs are temporary unless you pass `--keep-workdir`. Failed pipeline workdirs are kept so their manifest remains inspectable.

Pipeline JSON:

```json
[
  {"type": "transform", "args": {"builtin": ["smart-quotes"]}},
  {"type": "comments-sdk", "args": {"comments": "C:\\path\\comments.json", "match_mode": "normalized"}}
]
```

Command:

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\docx_pipeline.py" `
  --docx "C:\path\file.docx" `
  --pipeline "C:\path\pipeline.json" `
  --word-open `
  --replace-live
```

### Apply general text transforms

Use `scripts/text_transform.py` for document-wide text normalization or regex edits. It supports `--dry-run`, scoped traversal, and count reporting.

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\text_transform.py" `
  --docx "C:\path\file.docx" `
  --builtin smart-quotes `
  --scope all `
  --dry-run
```

For configurable regex transforms, pass a JSON list of `{ "pattern": "...", "replacement": "...", "count": 0 }` through `--regex-edits`.

### Add native Word comments safely

Use `scripts/add_comments_lxml.py` for comment-only passes. It:
- creates a backup,
- preflights all comment anchors before writing,
- supports `--dry-run`,
- anchors comments to paragraphs found by exact or normalized text needles,
- requires every needle for one comment item to resolve within the same paragraph,
- reports closest paragraph candidates when a needle fails,
- creates/updates `word/comments.xml`,
- preserves namespace maps with `lxml`,
- accepts UTF-8 JSON with or without a Windows BOM,
- writes atomically through a temp DOCX.

Input JSON:

```json
[
  {
    "id": "VOICE-01",
    "needles": ["The strongest counterargument"],
    "comment": "Consider making this more direct."
  }
]
```

Command:

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\add_comments_lxml.py" `
  --docx "C:\path\file.docx" `
  --comments "C:\path\comments.json" `
  --match-mode normalized
```

Use `--out "C:\path\output.docx"` to write a separate output file instead of replacing the input. Use `--json` when another script or agent step needs machine-readable preflight or result data.

If a target idea spans multiple table cells or multiple paragraphs, split it into multiple comment items. One native comment anchor must resolve to one paragraph.

### Add native Word comments with Open XML SDK

Use `scripts/add_comments_openxml_sdk.py` when you want comment insertion to go through a reusable C# / Open XML SDK helper instead of the `lxml` path. It:
- accepts the same JSON shape as `add_comments_lxml.py`,
- supports `--dry-run`,
- supports `body`, `tables`, `headers`, `footers`, or `all`,
- appends to an existing comments part instead of replacing it,
- is the right starting point when you want to extend the skill with more structured OOXML logic later.

Important default:
- header/footer comments are blocked unless you explicitly pass `--allow-header-footer-comments`, because Word may validate the package but still not surface those comments as normal review comments.
- this wrapper now runs the same Python-side preflight as the `lxml` comment path before calling the C# helper, so split-needle and ambiguous-anchor diagnostics surface earlier and more clearly.

Command:

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\add_comments_openxml_sdk.py" `
  --out "C:\path\fresh-commented.docx" `
  --docx "C:\path\file.docx" `
  --comments "C:\path\comments.json" `
  --scope body,tables `
  --match-mode normalized
```

### Rewrite prose with targeted sentence-level edits

Use `scripts/prose_rewrite.py` for targeted prose rewrites. It:
- accepts a list of `(original_substring, replacement_substring)` pairs,
- locates each original in the concatenated paragraph `.text`,
- supports `--dry-run`, `--scope`, and `--match-mode`,
- rebuilds the paragraph safely using `rebuild_paragraph_text()`,
- preserves `w:pPr` (paragraph style) and `w:rPr` (run formatting) from the first run,
- reports applied count and a list of unmatched needles,
- writes atomically through a temp DOCX.

Input JSON:

```json
[
  {
    "original": "The distinction is therefore epistemic as well as structural.",
    "replacement": "What this means is that the distinction is not just structural—it is also about who gets to define what counts as knowledge."
  }
]
```

Command:

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\prose_rewrite.py" `
  --docx "C:\path\file.docx" `
  --edits "C:\path\edits.json" `
  --out "C:\path\output.docx" `
  --dry-run
```

Use normalized match modes for preflight. Use `--match-mode exact` or `--match-mode regex` for writing. Use `--preserve-runs` only for simple replacements where assigning `paragraph.text` is acceptable; otherwise use the default paragraph rebuild mode. Use `--json` when another step needs structured preflight results, applied counts, or guardrail failures.

### Insert strikethrough proposals (review layer)

Use `scripts/strikethrough_proposals.py` to insert inline proposals without native tracked changes. It:
- preflights all proposal anchors before writing,
- renders the original sentence as `w:strike` (strikethrough),
- appends the replacement inline as plain text with a `[PROPOSED: ...]` marker,
- leaves paragraph structure and styles intact,
- is the correct tool when the user wants to review and accept proposals manually in Word.

> **Note:** This is distinct from faking tracked changes. Strikethrough-as-diff is a legitimate human-readable review layer, not a tracked-revision simulation.

Input JSON: same format as `prose_rewrite.py`.

Command:

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\strikethrough_proposals.py" `
  --docx "C:\path\file.docx" `
  --edits "C:\path\edits.json" `
  --out "C:\path\output_proposals.docx"
```

### Accept strikethrough proposals (clean pass)

Use `scripts/accept_proposals.py` to strip all strikethrough runs and clean `[PROPOSED: ...]` markers, producing a final clean document from a proposals file.

Command:

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\accept_proposals.py" `
  --docx "C:\path\output_proposals.docx" `
  --out "C:\path\output_clean.docx"
```

### Validate DOCX

Use `scripts/validate_docx.py` after edits:

```powershell
& "$HOME/.local/share/docx-live/Scripts/python.exe" "$HOME\.agents\skills\docx-editing-skill\scripts\validate_docx.py" `
  --docx "C:\path\file.docx" `
  --word-open
```

This checks ZIP CRC, XML parseability, comment anchor consistency, relationship targets, and optionally Word `OpenNoRepairDialog` on a temp copy. The validator identifies its own private Word process. Bulk cleanup is disabled.

Use --json for structured results including word, comment and revision counts.

## Tool Choice

- **Inspection / paragraph maps**: `inspect_docx_text.py`.
- **General text normalization**: `text_transform.py`.
- **Comments only**: `lxml` via `add_comments_lxml.py`.
- **Comments only, Open XML SDK path**: `add_comments_openxml_sdk.py`.
- **Targeted prose rewrite (single or multi-pass)**: `python-docx` via `prose_rewrite.py`.
- **Review layer (human approval required before accepting)**: `strikethrough_proposals.py` → user reviews in Word → `accept_proposals.py`.
- **Multi-pass pipeline**: prefer `docx_pipeline.py`; validate after every pass.
- **Paragraph rewrite/reorder where formatting must remain**: `prose_rewrite.py` first; escalate to Open XML SDK if paragraph structure is complex.
- **Structured OOXML edits**: Open XML SDK preferred; `lxml` acceptable for narrow patches.
- **Word count / no-repair validation**: Word COM on a temp copy via `validate_docx.py --word-open`.
- **Layout / image / table changes**: export/render visually; use Poppler if available.

Avoid Pandoc, QPDF, ImageMagick, and LibreOffice as default gates for ordinary DOCX text/comment edits. They are optional helpers, not proof that Word will open the file.

Structured paragraph guardrail:
- `prose_rewrite.py`, `strikethrough_proposals.py`, and `text_transform.py` now refuse by default when a matched paragraph contains hyperlinks, bookmarks, fields, drawings, comments, or similar OOXML structure. Use comments instead, choose another paragraph, or override only after manual review.

Run-formatting guardrail:
- `prose_rewrite.py` also refuses by default when a matched paragraph has mixed run formatting, because a paragraph rebuild can flatten visible inline styling even when the package stays valid.
- `strikethrough_proposals.py` and `text_transform.py` refuse by default when a matched paragraph has nontrivial run formatting, because those operations can silently collapse bold/italic/highlight/subscript/superscript or similar inline distinctions.
- If the target text carries visible inline styling that matters, prefer comments, a manual Word review step, or a narrower helper that edits runs structurally instead of treating the paragraph as plain text.

## Validation Minimums

For comment-only or prose-only edits:

1. ZIP/XML validation.
2. Comment anchor consistency if comments were added.
3. Word `OpenNoRepairDialog` on a temporary copy.

For layout-affecting edits, also render to PDF/pages and inspect relevant pages.

## Failure Rule

If Word `OpenNoRepairDialog` fails, stop and preserve both versions. Never automatically roll back an open path. Do not argue from "XML is valid" or "Pandoc parsed it." Word is the compatibility target.
