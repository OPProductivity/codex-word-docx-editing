# Safe DOCX Editing Protocol

## Windows open-document priority

Read [live-word.md](live-word.md) before touching an open target. Its rules govern open Word sessions. All offline recipes here are restricted to closed documents and staging files. For an open target needing an unsupported package edit, use [word-session.md](word-session.md). Only edit the working duplicate from prepare. Use commit for guarded publication and reopening.

If the writer closes a document for the requested edit, automatically reopen the verified original in Word after the edit succeeds, unless the writer prefers otherwise. Respect standing reopening preferences. If the document was already closed before the task, leave it closed unless the writer asks to open it or has a standing preference to do so. Verify that the editable document is open at the original path. Never open a backup or staging copy in its place.

## Purpose

This protocol exists because DOCX files can pass ZIP/XML checks and still trigger Microsoft Word repair/corruption warnings. The goal is to give a fresh Codex agent a low-interpretation workflow that works in practice.

## What a New Agent Needs to Know

DOCX is a ZIP package of XML parts. Editing one part can require matching changes in relationships and content types. Word is stricter than generic XML parsers. A file can be:

- valid ZIP,
- parseable XML,
- readable by Pandoc,
- but still rejected by Word.

That happened when Python `xml.etree.ElementTree` rewrote `word/document.xml` and collapsed Word's namespace map into generic prefixes. Generic XML tools accepted it; Word opened it as corrupted. Therefore, preserving Word's namespace declarations and compatibility attributes is not cosmetic.

## Installing or Locating This Skill on Windows

Install the skill under `$HOME/.agents/skills/docx-editing-skill`. For plugin installs resolve all script paths from the installed SKILL.md instead.

Folder layout:

```text
docx-editing-skill\
  SKILL.md
  agents\
    openai.yaml
  references\
    protocol.md
  scripts\
    live_word.py
    word_access.py
    docx_common.py
    inspect_docx_text.py
    text_transform.py
    docx_pipeline.py
    add_comments_lxml.py
    validate_docx.py
    prose_rewrite.py
    strikethrough_proposals.py
    accept_proposals.py
```

Important startup detail: Codex discovers skill metadata when a session starts. If a skill was just created or renamed, start a fresh Codex session before relying on automatic skill triggering.

The local `skill-creator` validator expects Python package `PyYAML`. If it fails with `ModuleNotFoundError: No module named 'yaml'`, install `PyYAML` into the Python runtime used to run the validator, then rerun validation.

## Global Path Behavior

This skill is intentionally global. It must activate and work the same way from any folder, including course folders, Desktop, Downloads, or another workspace. Do not assume paths from a previous DOCX task, a course folder, or a personal project folder.

Path rules:

1. Use the user's explicit `.docx` path when provided.
2. If the user provides a relative path, resolve it against the current working directory for the active Codex task.
3. If the user asks to operate on a document in the current folder, keep backups, comments JSON, method-test folders, temp files, and default outputs in that same folder or a clearly named subfolder of it.
4. If the user gives `--out` or a requested output path, write there.
5. Do not write helper files into unrelated folders such as a course directory, Desktop, Downloads, or Documents unless that folder is the current task folder or the user explicitly requested it.

## First 15 Minutes on a New DOCX Task

Do this before writing any script:

1. Identify the target `.docx` absolute path.
2. Check whether Word has the document open. If open, switch to live-word.md now. The remaining steps here are for closed files.
3. Create a sibling backup with a descriptive timestamp.
4. Copy the target into a sibling test folder such as `_method_tests`.
5. Decide the edit class:
   - comments only,
   - body text replacement (single-pass or multi-pass),
   - strikethrough review layer,
   - paragraph reorder,
   - layout-affecting edit,
   - tracked-change edit.
6. Run `inspect_docx_text.py` when the task depends on text anchors, paragraph structure, or scope.
7. Choose the smallest reliable tool from the matrix below.
8. Use each script's `--dry-run` or `docx_pipeline.py` preflight before writing when matches are involved.
9. Run the method on the copy first.
10. Validate the copy with package checks and Word `OpenNoRepairDialog`.
11. Apply to the real file only after the copy passes.
12. Validate the real file or a temp copy of the real file.

Do not skip the copy test merely because the edit sounds simple. The failed `xml.etree.ElementTree` attempt looked simple and still produced a Word corruption warning.

## Required Concepts

### DOCX Package Parts

Common parts:

- `[Content_Types].xml`: declares content types for package parts.
- `_rels/.rels`: package-level relationships.
- `word/document.xml`: main body.
- `word/_rels/document.xml.rels`: relationships from the main body.
- `word/comments.xml`: Word comments.
- `word/styles.xml`: styles.

### Native Word Comment Anatomy

Adding a native comment requires:

1. A `w:comment` in `word/comments.xml`.
2. A relationship from `word/document.xml` to `comments.xml`.
3. A content-type override for `/word/comments.xml`.
4. In `word/document.xml`, a matching:
   - `w:commentRangeStart w:id="N"`
   - `w:commentRangeEnd w:id="N"`
   - `w:commentReference w:id="N"`

All IDs must match.

If the document already has comments, do not replace `word/comments.xml`. Parse the existing comments part, find the highest existing comment ID from both `word/comments.xml` and `word/document.xml`, then append new comments with higher IDs. A script that works on a clean document can still destroy an already-commented document if it rewrites comments from scratch.

### Anchors

Use text needles, not paragraph numbers. Paragraph numbers shift after edits. Prefer multiple stable substrings:

```json
{ "needles": ["Grace already sees", "elite institutions manufacture official reality"] }
```

All needles for one comment item must match the same paragraph. They disambiguate one anchor; they do not form a document-wide search set.

If every individual needle is found somewhere but no single paragraph contains all of them, treat that as a split-anchor failure. Usually this means the user tried to anchor one comment across multiple table cells or paragraphs. Split it into multiple comment items.

Fail if:

- no paragraph matches,
- more than one paragraph matches and the script is not explicitly told to allow duplicates.

## Tool Matrix

### inspect_docx_text.py

Use for:

- paragraph maps before comments or rewrites,
- diagnosing failed text needles,
- exporting scoped document text in plain text or JSON.

Preferred command:

```powershell
python scripts\inspect_docx_text.py --docx file.docx --scope all --out paragraph-map.txt
```

Scopes:

- `body`,
- `tables`,
- `headers`,
- `footers`,
- `all`.

### text_transform.py

Use for:

- general document-wide text transforms,
- regex-based cleanup,
- quote normalization,
- whitespace cleanup,
- countable non-argument-specific text passes.

Rules:

- Run `--dry-run` first.
- Use `--scope all` only when headers, footers, and tables should also change.
- Prefer built-ins for common normalization and JSON regex edits for repeatable transformations.
- Do not use it on paragraphs with meaningful inline formatting unless you deliberately accept formatting loss or add a narrower structured helper first. The current guardrail blocks paragraphs with nontrivial run formatting by default.

### docx_pipeline.py

Use for:

- any multi-pass edit,
- edit sequences where one pass changes text needles for later passes,
- copy-first runs where the live document should be replaced only after all validations pass.

Pipeline behavior:

- creates a timestamped backup,
- copies the input into a sibling `_docx_pipeline_*` folder,
- runs each configured step against the previous staged output,
- validates after each step,
- writes `manifest.json` for both successful and failed runs,
- records step JSON payloads, validation JSON payloads, and per-step Word metrics when available,
- replaces a closed input only with `--replace-live`.

Step types:

- `transform`,
- `comments`,
- `comments-sdk`,
- `rewrite`,
- `proposals`,
- `accept-proposals`.

Use `--keep-workdir` when you need to inspect intermediate outputs after a successful run. On failure, inspect `manifest.json` first; it records the failing step, `failure_kind`, planned output path, exact commands, and captured stdout/stderr. Failed pipeline workdirs are intentionally left in place.

Use `--preflight-only` when you want the entire pipeline to run in dry-run mode without writing staged outputs. This is the right first pass for expensive multi-step jobs with many anchors.

### lxml

Use for:

- adding comments,
- simple XML patches,
- relationship/content-type updates,
- reading paragraph text.

Rules:

- Use `lxml.etree`, not stdlib `xml.etree.ElementTree`.
- Parse with `remove_blank_text=False`.
- Preserve untouched ZIP entries byte-for-byte.
- Write modified parts only.
- Write the modified package to a temp file, then replace.

### python-docx (for prose rewrites)

`python-docx` uses `lxml` internally and is the preferred tool for targeted paragraph-level prose rewrites. It avoids raw XML manipulation while still being safe for Word.

**Core pattern — `rebuild_paragraph_text()`:**

```python
import copy
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def rebuild_paragraph_text(paragraph, new_text):
    """
    Replace all runs in a paragraph with a single run containing new_text.
    Preserves w:pPr (paragraph style/indent/spacing) and w:rPr from the first
    run (font, size, bold, etc.). Sets xml:space="preserve" when needed.
    """
    p_elem = paragraph._p

    # Capture first-run formatting before clearing
    first_run_rPr = None
    first_r = p_elem.find(qn('w:r'))
    if first_r is not None:
        first_run_rPr = first_r.find(qn('w:rPr'))

    # Remove all inline content except pPr
    for child in list(p_elem):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag != 'pPr':
            p_elem.remove(child)

    # Build a clean replacement run
    new_r = OxmlElement('w:r')
    if first_run_rPr is not None:
        new_r.append(copy.deepcopy(first_run_rPr))
    new_t = OxmlElement('w:t')
    new_t.text = new_text
    if new_text.startswith(' ') or new_text.endswith(' '):
        new_t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    new_r.append(new_t)
    p_elem.append(new_r)
```

**Why this is safe:**
- `w:pPr` (heading level, indentation, spacing, style name) is always preserved.
- `w:rPr` (font, size, bold, italic) is carried from the first run of the original paragraph.
- No raw XML string manipulation; all edits use the lxml object model.
- `xml:space="preserve"` prevents Word from stripping leading/trailing spaces from `w:t`.

**Multi-run fragmentation warning:** `paragraph.text` concatenates runs correctly, but the underlying runs may be fragmented by spell-check marks, bold/italic boundaries, or tracked-change artifacts. Always do substring matching on `paragraph.text` (the concatenated string) and rebuild with `rebuild_paragraph_text()` rather than trying to patch individual runs directly.

### EDITS Data Structure

Separate editing *data* from editing *logic* using a list of `(original, replacement)` tuples:

```python
EDITS = [
    (
        "The distinction is therefore epistemic as well as structural.",
        "What this means is that the distinction is not just structural—it is also about who gets to define what counts as knowledge."
    ),
    # ... more pairs
]
```

Benefits:
- The intent of every edit is human-readable independently of the script logic.
- Easy to review, reject, or adjust individual entries.
- Enables not-found reporting (see below).

### Not-Found Reporting

Every edit pass must track and report unmatched needles. Silent misses are the most common source of "I applied 38 edits" when 3 actually did nothing.

```python
applied = 0
not_found = []

for (orig, repl) in EDITS:
    found = False
    for para in doc.paragraphs:
        if orig in para.text:
            new_text = para.text.replace(orig, repl, 1)
            rebuild_paragraph_text(para, new_text)
            applied += 1
            found = True
            break
    if not found:
        not_found.append(orig[:80])

print(f"Applied: {applied} / {len(EDITS)}")
if not_found:
    print("NOT FOUND:")
    for s in not_found:
        print(f"  {s!r}")
```

Common reasons a needle fails: smart quotes vs. straight quotes, em-dashes vs. hyphens, nonbreaking spaces, a previous edit already changed the text, or the needle spans a multi-run boundary that `paragraph.text` joins but the literal string differs slightly.

### Open XML SDK

Use for:

- structured DOCX edits,
- comments if a C# helper exists,
- paragraph/run/content-control operations,
- cases where OOXML object modeling is safer than manual XML.

Requirements:

- .NET SDK installed, not only runtime.
- NuGet package `DocumentFormat.OpenXml`.

Baseline expectation:

- Adding a native comment through the Open XML SDK path should preserve Word openability and comment integrity.

Skill-local helper:

```powershell
python scripts\add_comments_openxml_sdk.py --docx file.docx --out fresh-commented.docx --comments comments.json --scope body,tables --match-mode normalized
```

Use this when you want the comment pass to live on the `.NET` side while keeping the rest of the skill's Python workflow intact.

Default restriction:
- Header/footer comments are blocked unless explicitly overridden, because Word may accept the OOXML package but fail to surface those comments as ordinary review comments.

### Word COM

Use scripts/live_word.py for a supported open document and validate_docx.py --word-open for a separate staged file. Follow [the live Word procedure](live-word.md). Never select a Word process for cleanup by window title or document count. Generic COM attachment and ad hoc Save As recovery are unsafe.

### Poppler

Use only when visual layout matters:

- tables,
- images,
- headers/footers,
- page breaks,
- spacing,
- complex styles.

Do not require Poppler for comment-only edits.

### Tools Not Required by Default

- Pandoc: useful for reading/extraction, not a Word compatibility proof.
- QPDF: useful for PDFs, irrelevant for DOCX safety.
- ImageMagick: useful for image-heavy QA, not DOCX safety.
- LibreOffice: useful as a secondary renderer, but not the primary Word compatibility gate.

## Standard Workflows

### Comment-Only Workflow

1. Create a backup.
2. Prepare comments JSON with stable needles. On Windows, expect JSON written by PowerShell to possibly contain a UTF-8 BOM; scripts should read it with `utf-8-sig` or the agent should write UTF-8 without BOM.
3. Run `add_comments_lxml.py` or `add_comments_openxml_sdk.py`.
4. Run `validate_docx.py --word-open`.
5. If validation passes, deliver.
6. If validation fails, preserve the current state and backup for inspection.

Baseline check for this workflow:

1. Add one comment to a clean copy with no existing comments.
2. Validate that Word opens it and sees one comment.
3. Add one comment to a copy that already has comments.
4. Validate that Word opens it and the comment count increased by exactly one.

The second check catches accidental `comments.xml` overwrite bugs.

### Prose Rewrite Workflow

1. Create a backup.
2. Extract all paragraph texts for orientation (`[index]: text` format).
3. Build `EDITS` list of `(original_substring, replacement_substring)` pairs.
4. Run `prose_rewrite.py --docx copy --edits edits.json --dry-run`.
5. Fix every no-match or duplicate-match diagnostic before writing.
6. Run `prose_rewrite.py --docx copy --edits edits.json --out output.docx`.
7. Check: applied count matches expected; not-found list is empty.
8. Run `validate_docx.py --word-open` on the output.
9. If validation passes, deliver.
10. If not-found list is non-empty, inspect and fix needles before delivering.

Structured-paragraph rule:
- If a matched paragraph contains `w:hyperlink`, bookmarks, fields, drawings, comment anchors, or similar OOXML structure, the script should refuse by default.
- Use comments instead, choose a different paragraph, or override only after manual review.

Run-formatting rule:
- If a matched paragraph contains mixed visible run formatting, the script should also refuse by default.
- A paragraph rebuild can preserve package integrity while still flattening visible inline styling. Treat that as a failed method unless the formatting loss is explicitly acceptable.

**Implementation using `rebuild_paragraph_text()`:**

For each `(orig, repl)` pair:

```python
for para in doc.paragraphs:
    if orig in para.text:
        new_text = para.text.replace(orig, repl, 1)
        rebuild_paragraph_text(para, new_text)
        applied += 1
        found = True
        break
```

Do not try to patch individual runs in the generic rewrite path. Always match on `paragraph.text` and rebuild, but only after the paragraph passes both the structural and run-formatting guardrails.

### Strikethrough Review Workflow

Use when the user wants to approve or reject proposed changes in Word before they are accepted. This is *not* Word's tracked-changes system; it is a human-readable diff layer using inline formatting.

**What "strikethrough review" means:**

Within each edited paragraph, the original sentence is rendered with `w:strike` (strikethrough) and the replacement is inserted inline as `[PROPOSED: replacement text]` in plain formatting. The user opens the document in Word, reads both versions side-by-side, manually deletes what they do not want, and saves.

**Phase 1 — Insert proposals:**

```python
def make_strike_run(paragraph, text):
    run = paragraph.add_run(text)
    rPr = OxmlElement('w:rPr')
    strike = OxmlElement('w:strike')
    rPr.append(strike)
    run._r.insert(0, rPr)
    return run

def make_normal_run(paragraph, text):
    return paragraph.add_run(text)

def apply_strikethrough_proposal(paragraph, original, replacement):
    full_text = paragraph.text
    idx = full_text.find(original)
    if idx == -1:
        return False
    pre  = full_text[:idx]
    post = full_text[idx + len(original):]
    # Clear all inline content
    p_elem = paragraph._p
    for child in list(p_elem):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag != 'pPr':
            p_elem.remove(child)
    if pre:
        make_normal_run(paragraph, pre)
    make_strike_run(paragraph, original)
    make_normal_run(paragraph, " [PROPOSED: " + replacement + "]")
    if post:
        make_normal_run(paragraph, post)
    return True
```

Use `scripts/strikethrough_proposals.py` for this phase.

Structured-paragraph rule:
- Do not insert proposal markup into paragraphs that contain hyperlinks, bookmarks, fields, drawings, or similar OOXML structure unless the run is explicitly reviewed and the override is intentional.

Run-formatting rule:
- Do not insert proposal markup into paragraphs that already contain meaningful inline formatting such as bold/italic/highlight/subscript/superscript unless flattening that formatting is acceptable for the review layer.

**Phase 2 — Accept proposals (clean pass):**

After user review, run `accept_proposals.py` to:
- remove all runs with `w:strike` formatting,
- strip `[PROPOSED: ` prefix and `]` suffix from proposal runs,
- produce a clean document.

```python
def run_has_strike(run):
    rPr = run._r.find(qn('w:rPr'))
    if rPr is None:
        return False
    return rPr.find(qn('w:strike')) is not None
```

> **Important distinction from "What Not to Do":** The existing rule says "do not use bold/red/underline to simulate Word suggestions." Strikethrough-as-diff is explicitly permitted because it is a *review layer*, not a tracked-revision simulation. The difference is intent and workflow: tracked changes integrate with Word's accept/reject UI; strikethrough proposals are plain formatting the user manages manually.

### Multi-Pass Pipeline Workflow

When an edit task requires multiple sequential transformations — e.g., transform text → add comments → rewrite tone → inline refinements — prefer `docx_pipeline.py`. If a manual workflow is necessary, use a numbered pass pattern:

1. **Pass N** operates on the output of Pass N-1 (never on the live file).
2. Each pass has its own `EDITS` list and script invocation.
3. Validate after every pass. Do not proceed to the next pass if validation fails.
4. Keep named intermediate files (`pass1_clean.docx`, `pass2_inline.docx`) until the final file is confirmed.
5. Clean up intermediate files after delivery.

Example three-pass pipeline:

```
base.docx
  → pass1_restructure.docx   (paragraph reorder or large rewrites)
  → pass2_proposals.docx     (strikethrough review layer — optional human gate)
  → pass3_final.docx         (inline tonal refinements after approval)
```

Each pass: dry-run/preflight → apply edits → check not-found → validate → proceed or fix.

Example pipeline JSON:

```json
[
  {"type": "transform", "args": {"builtin": ["smart-quotes"], "scope": "body,tables"}},
  {"type": "rewrite", "args": {"edits": "edits.json", "match_mode": "exact"}},
  {"type": "comments-sdk", "args": {"comments": "comments.json", "match_mode": "normalized"}}
]
```

Command:

```powershell
python scripts\docx_pipeline.py --docx file.docx --pipeline pipeline.json --word-open --replace-live
```

### Paragraph Reorder Workflow

1. Backup.
2. Extract paragraph map with stable previews.
3. Move entire `w:p` elements using `lxml` or Open XML SDK.
4. Avoid splitting runs unless necessary.
5. Validate with Word no-repair open.
6. If layout changed significantly, render relevant pages.

### Tracked Changes

Do not fake tracked changes by applying red/bold/underline formatting. Use live_word.py with track true for approved revisions on supported open documents. Use a staged revision-aware helper for unsupported requests. Never silently substitute comments.

Strikethrough proposals (see above) are not tracked changes. They are a legitimate review-layer tool for human-in-the-loop editing.

## Copy-First Testing

Before using a new method on a live file:

1. Copy the target to a sibling path such as `_method_test\base.docx`.
2. Apply the method to that same sibling test folder, such as `_method_test\output.docx`.
3. Run:
   - ZIP/XML validation,
   - Word `OpenNoRepairDialog`,
   - optional layout render if relevant.
4. Only apply the method to the real file if the copy passes.

PowerShell warning: `$ErrorActionPreference='Stop'` does not automatically stop after a failed external program such as `python.exe`. Wrap external calls and check `$LASTEXITCODE`, otherwise a failed edit can be followed by a validation of the unchanged file.

Example:

```powershell
function Run-Step([scriptblock]$step) {
  & $step
  if ($LASTEXITCODE -ne 0) {
    throw "step failed with exit code $LASTEXITCODE"
  }
}

Run-Step { & $py $script --docx $copy --edits $json --out $output }
Run-Step { & $py $validator --docx $output --word-open }
```

## Atomic Write Pattern

Never write directly into the original ZIP. Use:

1. Read original entries.
2. Modify entries in memory.
3. Write a unique temporary DOCX.
4. Validate the staged copy.
5. Use the closed-file publication guard.

If the task modifies the original immediately, a backup is mandatory.

## Validation Levels

### Level 1: Package Safety

Use for every DOCX edit:

- ZIP CRC check.
- Parse all `.xml` and `.rels` parts.
- Check required parts exist.
- Check relationship targets exist.

### Level 2: Word Safety

Use after any package edit:

- Word `OpenNoRepairDialog` on a temp copy.

This is the main safety gate.

### Level 3: Layout Safety

Use only when layout changed:

- export/render PDF,
- render pages with Poppler,
- inspect pages likely affected.

## Practical Lessons from Testing

### Failed Method

Python `xml.etree.ElementTree` comment insertion:

- ZIP/XML passed.
- Pandoc passed.
- Word failed with "file appears to be corrupted."

Cause: namespace map collapse and Word compatibility loss.

### Passing Methods

- `lxml` comment insertion preserving namespace maps.
- `python-docx` paragraph rebuild via `rebuild_paragraph_text()` — preserves `w:pPr` and `w:rPr`, validated `word_open_ok=True` across all tested documents.
- Open XML SDK native comment insertion.
- Word COM native comment insertion when run cleanly.
- docx4j load/edit/save.

## Open XML SDK Notes

Open XML SDK is not reinventing the wheel. It is Microsoft's structured library for OOXML.

Use it when:

- .NET SDK is installed,
- structured operations are more complex than a narrow XML patch,
- you need stronger typed object modeling.

Minimal setup:

```powershell
dotnet new console -o openxml-tool --framework net8.0
cd openxml-tool
dotnet add package DocumentFormat.OpenXml
```

In practice, prefer a reusable C# helper rather than generating a new project every task.

## docx4j Notes

docx4j is viable on a 32GB Ryzen 7 laptop.

Tested local footprint:

- Portable JDK: about 328 MB.
- Portable Maven: about 10 MB.
- Maven repository after docx4j test: about 25 MB.
- Run after dependencies: about 6 seconds for load/edit/save on the test DOCX.

Use docx4j when:

- the environment is already Java-based,
- you need high-level DOCX manipulation,
- Open XML SDK is unavailable.

Do not make docx4j the default on Windows if .NET/Open XML SDK is available; it adds more operational setup.

## Common Failure Modes

- Word hangs because a visible Word document or review pane is active.
- Hidden WINWORD process remains from a failed COM script.
- Installer processes continue in background.
- Comments are added without a relationship or content-type override.
- Existing `word/comments.xml` is overwritten instead of appended.
- Comment IDs mismatch between `comments.xml` and `document.xml`.
- Generic XML tools validate a file that Word rejects.
- Long paths with spaces break Java/Maven command-line args.
- PowerShell writes Java source with UTF-8 BOM, causing `javac` errors.
- PowerShell-written JSON may include a UTF-8 BOM; parse JSON inputs with `utf-8-sig` in Python scripts.
- PowerShell continues after a failed external command, causing validation to run against an unchanged file.
- Needles are too broad, matching multiple paragraphs.
- Needles are too narrow after smart quotes, nonbreaking spaces, em-dashes, or minor edits.
- **Multi-run fragmentation**: a needle matches `paragraph.text` but fails because the run boundaries fragment the target string. Fix: always match on `.text` and rebuild the whole paragraph with `rebuild_paragraph_text()`.
- **Silent not-found**: a script reports "N edits applied" without tracking which needles matched nothing. Fix: always maintain a `not_found` list and print it explicitly.
- **Partial-success-looking output**: a script prints `added` before all matches are verified. Fix: preflight every match first, then write.
- **Brittle exact needles after quote/spacing normalization**: exact needles fail after earlier passes. Fix: run `inspect_docx_text.py`, use dry-run, and use normalized match modes for preflight.
- **Accidental unscoped edits**: body text, tables, headers, and footers get mixed unintentionally. Fix: choose `--scope` explicitly.
- **Remove-then-replace output writes**: deleting an existing output before replacement creates an unnecessary gap. Fix: write a temp file in the target directory and atomically replace.
- **Strikethrough proposals confused with tracked changes**: strikethrough-as-diff is a plain formatting layer and is safe; do not conflate it with `w:ins`/`w:del` tracked revisions, which require Word COM or Open XML SDK.

## Decision Checklist

Before editing:

- Is this comments only?
- Is body text being changed?
- Is a review layer (strikethrough proposals) needed before changes are accepted?
- Is this a multi-pass pipeline?
- Is layout being changed?
- Is Word currently open?
- Is there a backup?
- Did dry-run/preflight confirm every intended text anchor?
- Which text scope is intended: body, tables, headers, footers, or all?
- What validation level is required?

After editing:

- Did the script report exact applied/not-found counts?
- Is the not-found list empty? If not, investigate before delivering.
- Did ZIP/XML validation pass?
- Did Word no-repair open pass on a copy?
- Are comments/revisions counts expected?
- Did the task leave helper files that should be deleted?

## Recommended Default Stack

Required:

- Python with `python-docx` (which includes `lxml`).
- Word COM for `OpenNoRepairDialog` validation on Windows.

Preferred when available:

- .NET SDK + Open XML SDK.

Optional:

- Poppler for visual layout QA.

Not default:

- Pandoc.
- QPDF.
- ImageMagick.
- LibreOffice.

## What Not to Do

- Do not use formatting such as bold/red/underline to simulate Word suggestions unless the user explicitly wants visual markup. (Strikethrough proposals are explicitly permitted — see Strikethrough Review Workflow.)
- Do not strip and rebuild `word/document.xml`.
- Do not run a formatter over OOXML.
- Do not normalize all namespaces.
- Do not validate with Pandoc or XML parsing alone.
- Never kill a user Word process, visible or hidden.
- Do not edit the live file first when testing a new method.
- Do not assume a script that succeeds on a no-comment document will also preserve existing comments.
- Do not treat “Word opens it” as proof that inline formatting survived. Safe package structure and safe formatting preservation are separate concerns.
- Do not try to patch individual runs when doing prose rewrites. Match on `paragraph.text`, rebuild with `rebuild_paragraph_text()`, and refuse paragraphs that fail the structural or run-formatting guardrails.
- Do not report an edit count without also reporting unmatched needles.

## Definition of Done

A DOCX edit is done only when:

- a backup exists,
- the intended edit count is reported and the not-found list is empty (or explicitly reconciled),
- package validation passes,
- Word `OpenNoRepairDialog` passes on a temp copy,
- Word reports expected comment/revision counts when relevant,
- the live file, not only a test copy, is at the requested path,
- any remaining test artifacts are either clearly named or cleaned up.
