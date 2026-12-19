# Live editing with Microsoft Word on Windows

For authorized operations outside the live plan schema use [the coordinated package workflow](word-session.md). Its prepare step can save pending work by default after advance notice. Its commit step requires authorization to close and lose Undo history. The ordinary live procedure below continues to require a saved document. Never switch routes following a safety refusal.

Use this for supported edits to an authorized open, saved local DOCX. Do not copy historical project scripts. Keep the person's Word window open and let that document perform its own Save. If the file is closed, follow the package workflow in protocol.md. Never use an offline writer over an open file.

## Minimal recipe for any Codex model

Use the installed helper. Do not regenerate the Python editor. The helper owns Word access, backup, trial, grouping, verification and recovery checks. Your tasks are to identify the right file, plan only approved changes and verify the outcome. Check $LASTEXITCODE after each command and stop on failure. Never retry by changing access methods.

1. If given a helper snapshot for offline planning only, go to step 2 without contacting Word. For live work run list. Choose the unique full path and PID. Require active True, saved True and readOnly False on the target. An unsaved document elsewhere may remain open. If the target itself is unsaved, leave it untouched and ask the writer to save or resolve it. Do not save unrelated work. If the exact saved target is inactive and activation is authorized, use the activate command below once before planning. Otherwise ask the writer to select it. Never send keystrokes, close windows or move the caret.
2. Read [editing-plans.md](editing-plans.md) before constructing a plan. For offline planning from a supplied helper snapshot, skip list and snapshot and never contact Word. Otherwise use snapshot even if an anchor is known. Plan from that specific snapshot. Do not feed normalized map text back to the helper.
3. Preview the plan offline and review every proposed location and change. Use --preview for trial or apply. The plan, target and saved version must still match. Only apply if authorized. It rehearses automatically. A shell polling timeout is not a failed save. Poll the existing command rather than submitting another.
4. Only claim success when the process exits successfully and prints the applied count and saved copy confirmation. Verify the requested formatting and review details against the plan, verification output and event journal. The live helper checks the saved package in memory. A successful apply no longer leaves saved.docx. If the helper stops, report the last completed stage and any pending changes accurately. Do not acknowledge an interrupted run automatically.
5. Native Word comments and revisions use the current reviewer identity. Mention that to the writer when relevant. Do not change global Word preferences. Treat the writer's wording and citations separately from these file-safety instructions.

The following example validates the bundled synthetic plan without editing anything.

```powershell
$tools = Join-Path $HOME '.agents/skills/docx-editing-skill/scripts'
$py = Join-Path $HOME '.local/share/docx-live/Scripts/python.exe'
& $py (Join-Path $tools 'live_word.py') check --edits (Join-Path $tools 'example-plan.json')
if ($LASTEXITCODE -ne 0) { throw 'Invalid plan. Stop.' }
```

This example is independent of the test suite. Never apply the sample to an actual document. For end-to-end testing with four synthetic documents use word_selfcheck.py only while Word is closed.


## Run from any folder

Use PowerShell. Resolve the skill relative to the installed SKILL.md if installed somewhere else. This interpreter is separate from system Python.

```powershell
$tools = Join-Path $HOME '.agents/skills/docx-editing-skill/scripts'
$py = Join-Path $HOME '.local/share/docx-live/Scripts/python.exe'
$live = Join-Path $tools 'live_word.py'
& $py $live list
```

List shows PID, window handle, name, saved and read-only state. Match the user's exact local path and the corresponding PID. The target must already be the active document within its own Word instance. It need not be the foreground desktop application. Never reopen the original or rely on the default instance. When authorized to make an edit and switch documents, automatically select the exact inactive saved target once before planning via the command below. It may bring Word forward. Respect user foreground preferences. Do not activate for inspection alone. Do not reactivate during or after an interrupted edit. No navigation or selection change is needed.

```powershell
& $py $live activate --pid $wordPid --docx $fullPath --workdir $audit
if ($LASTEXITCODE -ne 0) { throw 'Activation stopped' }
& $py $live list
if ($LASTEXITCODE -ne 0) { throw 'Inventory stopped' }
```

Verify the same active path and PID before snapshot. In tests, Word accepted StartCustomRecord on an inactive document but silently dropped the group. Stop on any ambiguous identity, busy dialog, unknown instance, protected view or unsaved target.

Use an absolute local path for each variable below. Write the approved UTF-8 plan to $plan. Put $audit in a local working folder away from unrelated files. Each command creates its own run folder. Treat copies as confidential.

```powershell
# For authorized editing, set $snapshot to the exact snapshot.docx path printed below.
& $py $live snapshot --for-edit --docx $fullPath --workdir $audit
if ($LASTEXITCODE -ne 0) { throw 'Snapshot failed' }
# Review raw_text and nearby paragraphs, then write the UTF-8 plan.
& $py (Join-Path $tools 'inspect_docx_text.py') --docx $snapshot --json --out (Join-Path $audit 'map.json')
if ($LASTEXITCODE -ne 0) { throw 'Inspection failed' }
# Use a fresh path for $preview. The JSON file is both the preview and the required receipt.
& $py $live preview --snapshot $snapshot --edits $plan --out $preview
if ($LASTEXITCODE -ne 0) { throw 'Plan failed' }
```

For a read-only request omit --for-edit to keep a separate planning snapshot inside the private audit folder. For an authorized edit --for-edit lets apply reuse the planning snapshot as the recovery copy. See [recovery storage](word-recovery.md).

Pause here. Inspect the preview. For planning only, return the plan and findings now. Keep the receipt unmodified. Snapshot and source.json must remain together. Plain check --edits validates schema and cross-edit conflicts only. Adding --snapshot and --out to check performs the same offline checks as preview.

For an authorized live edit, pause typing, switching documents and manual saves. Use a single command for the batch. Substitute trial for apply only for a separately requested rehearsal. Never queue batches.

```powershell
& $py $live apply --pid $wordPid --docx $fullPath --edits $plan --preview $preview --workdir $audit
if ($LASTEXITCODE -ne 0) { throw 'Stopped. Inspect the journal.' }
```

Disk monitoring samples file identity, size and timestamp between live operations and before the helper Save. It holds no read stream. A changed file triggers a journal entry and warning. If Word still reports unsaved work the helper stops. If Word reports saved it can continue after the normal content checks. This cannot identify the writer or catch every save. A stop before the helper Save never guarantees that disk is unchanged. Check a fresh snapshot against the recovery version in events.jsonl and inspect the open state. A manual Undo after a save can leave the prior changes on disk.

## Navigation bookmarks

A visible point bookmark at the start of a paragraph can stay in place for a supported edit. Use normal snapshot, preview and apply. Preview checks the paired XML markers. The live helper checks the Word range and compares bookmark names, paragraph numbers and offsets in the private trial, Undo, reopen and saved output. Word may renumber internal IDs. Ranged bookmarks, interior points and hidden bookmarks still block their affected paragraphs. Malformed bookmarks can stop the whole plan. Never remove bookmarks to pass validation.

## Plans

A plain array preserves Word's current Track Changes setting. One edit per exact main-body target, unique alone or with an exact context field in the **original** text. Anchors may be in any order. Keep replacements narrow.

```json
[
  {"old":"an exact phrase","new":"the approved replacement"},
  {"old":"The book is Winter Notes.","spans":[{"text":"Winter Notes","italic":true}]},
  {"old":"another distinct phrase","highlight":"yellow","comment":"Check this source."},
  {"old":"This sentence is a proposed cut.","strike":true}
]
```

To explicitly request native tracked edits, wrap the array. Only do this when authorized. Temporary tracking restores the previous document setting. Existing tracking stays enabled. Never disable tracking to avoid revisions. Native comments and changes inherit the Word account's reviewer identity. If the user needs distinct reviewer attribution, use a separate staged approach. Do not change global identity settings.

```json
{
  "track": true,
  "edits": [
    {"old":"a short phrase","new":"an updated phrase","spans":[{"text":"updated","italic":true,"highlight":"yellow","comment":"Review this word."}]},
    {"old":"a stable anchor","insertBefore":"First, "},
    {"old":"a different anchor","insertAfter":" in this chapter"},
    {"old":"unneeded words ","delete":true}
  ]
}
```

- A replacement can have formatting and a comment. Without new, only the annotation changes. Use italic false, highlight "none" or strike false to clear the corresponding direct formatting. Single strikethrough uses the boolean strike on an anchor or span. A strike leaves the text intact. Double strikethrough is unsupported. Native comments require nonblank single-line text up to 2,000 characters. Additions only. No comment replies, removals or resolutions. Never accept or reject revisions as part of live editing.
- Use spans for unambiguous substrings of the resulting phrase. Either annotate the whole phrase or use spans. Combine properties on one span. Distinct spans must not overlap. For a common title, anchor a unique surrounding sentence but format only the title. No rewriting mixed-style text.
- Insertions and deletions take a separate anchor with just old and one action. Include intentional spaces explicitly. An empty new value is invalid. The helper checks tracked insertions and deletions against exact strings. Word may include deleted text in the automation text. Never accept changes to work around an offset error.
- Highlight values are none, black, blue, turquoise, brightGreen, pink, red, yellow, white, darkBlue, teal, green, violet, darkRed, darkYellow, gray50 and gray25.
- Existing reviews can remain elsewhere. Do not touch or abut an existing comment or revision. Reject structured target paragraphs, tables, hidden or ambiguous ranges, or unsupported requests. Word may have Track Formatting disabled. Do not change that setting. For complex edits propose separate staged work and explain the limitation. Never silently omit a requested action.

## Hard stops and recovery

One cooperating writer, one synchronous request at a time, no wait queue. Up to 16 anchors and 32 planned content changes per run. Each text edit, italic operation, highlight and comment counts once. Up to 120 existing main-story revisions plus comments at a review check, including resulting reviews. Split by coherent passages before running. Recheck the new state between batches. These are local policy limits, not Microsoft throughput limits.

Use shorter batches for review-heavy work. A cap is not a target. Before contacting Word, the helper probes the window with WM_NULL and a 1.5-second timeout. It checks window availability again during live operations. This is a responsiveness check and cannot diagnose the underlying cause. The five-second live threshold applies to individual calls and gaps in progress. A sequence of completed checks does not count as one stalled call.

The watchdog collects stall.json after about five seconds without progress during the live phase or twenty seconds elsewhere, except during private Word COM activation. Activation reports a wait after about 20 seconds and blocks further editing after 60 seconds. This does not cancel a blocked call. List waits up to 30 seconds for an existing Word process to expose its windows without queuing COM calls. Window responsiveness and identity checks remain mandatory. A closed file needs no window activation. Use protocol.md after confirming it is closed. Run scripts/word_startup_tests.py for isolated startup and activation tests. A slow live operation or thirty seconds elapsed during live work blocks the next guarded mutation or Save. These are checkpoints. A call already sent can remain blocked or complete. Ending Undo and restoring tracking are cleanup operations. Never assume a blocked call has been cancelled. Do not submit a second run while waiting.

Read the last few entries of events.jsonl. Inspect the window and compare saved state, the recovery snapshot listed in events.jsonl, trial.docx and saved.docx when available. A failure before Save may leave partial unsaved edits. A failure after Save may already have reached disk. One Undo is a convenience and can also contain a person's intervening edits. Never automatically retry, Undo, Save As, discard, kill Word or restore over the file. Preserve unrelated edits. If uncertain, ask what the person sees, and coordinate recovery before doing more work.


The helper checks the main body text against the expected intermediate result before and after each content operation. It checks the active document and Undo level too. A mismatch interrupts the batch and attempts to close its Undo group without saving. These checks cannot prevent a keystroke from entering the same group or detect every formatting-only change or edit in another story. Keep typing paused. After an interruption leave the documents open, preserve any new typing separately before Undo, inspect every involved document and verify the journal for group closure and Save status. Never assume a stopped run reverted earlier operations.

A durable pending marker in the user's LocalAppData/CodexWordLive directory blocks another apply on this path after an unresolved live write. Only after inspecting and resolving the previous operation with the writer, use its exact run folder name. This command records review only.

```powershell
& $py $live acknowledge --docx $fullPath --reviewed-run $previousRunId
```

## Why the safeguards matter

- A global named mutex covers cooperating live sessions and closed publication. It cannot stop other software or people. Two Word processes have reported the same path writable while Restart Manager identified only one. Check window inventory, PID, path and holders together. A holder check may refuse even a harmless reader.
- Use short shared reads allowing read/write/delete and release before any edits. An ordinary Python file or ZIP reader held during Word Save can cause a permission error. Sharing delete permits compatible replacement attempts. The old handle can still see old data. Snapshot checks two reads and retains one copy. Apply reuses or creates one independent backup, rehearses on a separate trial, checks the original digest again and verifies the saved file. Only a verified apply can recycle its trial. A separately requested trial is retained. The helper does not send files to a model. Keep full XML and journals out of chat. Inspect only the text or evidence needed.
- The private trial uses a newly identified invisible Word process. Windows Job Object ownership starts after identification. Quit and verify exit before live writes. A crash before job assignment needs inspection. Never terminate other processes by title, including blank titles. No private instance may edit the original.
- During live editing only the existing Word document handles content. Restart Manager queries metadata. The private trial checks one Undo after Save against the starting state, closes without saving that Undo, then verifies the saved file on reopen. During live editing the helper checks the active document and Undo level around each content change. The helper verifies the private reopen, main text, selected formatting, review anchors and saved package against the trial. It does not certify every style, footer, object or layout. Render layout-sensitive staged output. Report successful counts and any limits.
- Closed-file publishing probes exclusive access and compares hashes. There is a short check-to-replacement race with unrelated programs. Keep the document closed through publication. Never remove an owner marker just to force access.

## Setup and regression check

On a different Windows computer with desktop Word, install uv if needed, then create the dedicated environment once. Never reset an existing working environment by routine.

```powershell
uv venv "$HOME/.local/share/docx-live" --python 3.14
uv pip install --python $py pywin32==312 psutil lxml python-docx
# Optional installation test with Word closed. Generates four synthetic documents.
& $py (Join-Path $tools 'word_selfcheck.py')
```

The self-check is optional and independent of any manuscript. It may undo only its own synthetic edits. The live helper never performs Undo on the user's document.
