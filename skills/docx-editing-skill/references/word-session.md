# Guarded Word save, close and reopen

Use this route only for an authorized package edit of an open local Windows DOCX that the live editor cannot perform. Examples include creating or moving bookmarks, page breaks, paragraph splits and removing existing comments. The live editor remains the first choice for supported changes. A planning request, a refusal, a stalled session or an ambiguous anchor never authorizes switching routes. Do not start a second writer.

## Before touching the draft

1. Read live-word.md and protocol.md. Run live_word.py list. Require a unique exact local path and process, active within Word, one document window, no modal dialog, protection or read-only flag. Other documents may stay open and unsaved. Do not operate on a sync folder, shared/coauthored file, untrusted download or protected view. For a closed file, follow [protocol.md](protocol.md). If the writer closed it for this edit, reopen the verified original after success unless the writer prefers otherwise. Respect standing reopening preferences.
2. **Tell the writer in the working message** which file will be saved, briefly closed and reopened. Explain that closing loses the target's Undo history and pending work will be saved by default. Say the setting is adjustable. Example wording — “I’ll keep the last saved version, save your pending changes in Word and keep that version too. I’ll briefly close and reopen the draft. Closing clears its Undo history. Automatic saving can be turned off.” If saving is disabled, say so instead.
3. Unless the writer already authorized automatic closure for this scope, offer **now or later** before preparing. If deferred, do not save or close. Offer to collect these changes for one later pass. A preference for automatic saves does not itself authorize closing. Use --accept-undo-loss only with permission. Never assume a quick reopen restores Undo.
4. Ask the writer to pause typing, saving and switching in Word during prepare and commit. They can resume between steps, but any intervening edits require preparing again and reviewing the new version. Do not move focus with desktop input. An authorized inactive, saved target can use the existing guarded activate command before starting. Never use a global Save All, Documents.Close, user Application.Quit, simulated shortcuts, process termination or an improvised COM editor.

## Commands

Use the installed skill interpreter and scripts. Run each step separately. Substitute the absolute paths and numeric PID from list. Use a private local audit folder outside sync folders, accessible only to the intended user. Check the exit code and printed result each time.

```powershell
$tools = Join-Path $HOME '.agents/skills/docx-editing-skill/scripts'
$py = Join-Path $HOME '.local/share/docx-live/Scripts/python.exe'
$live = Join-Path $tools 'live_word.py'
$session = Join-Path $tools 'word_session.py'
& $py $live list
if ($LASTEXITCODE) { throw 'Stop and inspect Word.' }
# Set $fullPath, $wordPid and $audit from the task. Do not use the PowerShell $PID.
& $py $session prepare --docx $fullPath --pid $wordPid --workdir $audit
if ($LASTEXITCODE) { throw 'Stop. Inspect checkpoint and journal.' }
```

Preparation keeps the document open and stores the last saved version first. Only if the target has pending edits does it save them in Word and capture the resulting version. Identical versions share one recovery file. Keep the receipt and recovery files unchanged. Set $source to the **source.json** path printed by this prepare command. A recovery folder also has source.json metadata. Never use that file as the receipt or infer the right receipt by date. A commit requires a version 3 receipt. Word may reuse its outer window after the document is closed and reopened. Preparation records the file IDs of any matching temporary Word owner files. The helper checks those IDs again before validation, after validation and before closing. It never reads their contents or removes them. A change prompts a stop, even if another document has a similar owner filename. If no owner file is available, the window, process, open document, saved file and other checks still apply. No check can detect every possible session change.

```powershell
$run = Split-Path -Parent $source
$receipt = Get-Content -LiteralPath $source -Raw -Encoding UTF8 | ConvertFrom-Json
$edit = $receipt.candidate
$original = $receipt.original
& $py (Join-Path $tools 'inspect_docx_text.py') --docx $original --json --out (Join-Path $run 'map.json')
if ($LASTEXITCODE) { throw 'Stop and inspect the source.' }
```

Apply the approved package changes **only to edit.docx**. Inspect the diff against $original, including unchanged text, run formatting, references and review data. Do not replace edit.docx with a different document. Respect tracked-change requirements. Raw package writes do not automatically record revisions. Render and check layout-sensitive changes. Bind the hash of the exact reviewed candidate, never a later copy. No arbitrary callbacks run against Word.

```powershell
$reviewHash = (Get-FileHash -LiteralPath $edit -Algorithm SHA256).Hash
# After approval for closure, use the same path, PID, source and reviewed hash.
& $py $session commit --docx $fullPath --pid $wordPid --workdir $audit --source $source --sha256 $reviewHash --accept-undo-loss
if ($LASTEXITCODE) { throw 'Stop. Inspect operation.json and events.jsonl.' }
& $py $live list
```

Commit tests edit.docx read-only in a private Word process, releases the private validation process, then checks the target again. The helper holds the existing Word application reference while closing just the target. An empty application is allowed only within this verified transition. It waits up to six seconds for a transient file reservation, checks for other holders, checks the source identity and hash and uses Windows file replacement with a rollback file in the document’s recovery directory. Other applications can still race the final check. The helper checks the reopened path, process, active window, saved state, other document names and saved states, hash, body and review counts. Verify the exact edits on the reviewed candidate before commit. The final hash ties the reopened file to those bytes. Publication consumes edit.docx. Never recreate it or repeat commit after a successful replacement. Context matching can restore a collapsed main-story caret. Do not promise to restore selections, scroll position, other panes or Undo history.

## Settings and recovery

- See [recovery storage](word-recovery.md). Use one preparation and one reviewed candidate per edit. Avoid a separate snapshot, backup or second package writer. Use a private work directory on the same volume when possible. A different volume places the candidate inside the recovery area.
- On verification success the program attempts to send only this run’s redundant rollback to the Recycle Bin. If it reports a retention warning, inspect and report the path. Do not retry the edit or force cleanup.

- scripts/word_session.json contains allow_save_unsaved_target and restore_caret. Both default to true. Change either to false to disable it globally. --no-save-unsaved on prepare stops on a dirty document without saving or closing. --no-restore-caret on commit skips caret placement. No setting permits discarding unsaved edits. Do not change Word’s own AutoSave settings. Ordinary live edits still refuse a dirty target.
- Keep the audit files private. They contain document copies and paths. A journal entry is a progress report, not proof that a write failed or succeeded. A blocked COM call can still finish. Never queue another operation after a timeout.
- On interruption, preserve and report the last completed phase before further edits. Check operation.json in the commit log folder, events.jsonl, the real path and hashes, the prior and original versions named by the preparation receipt, any remaining candidate and the rollback file if present. If the original is confirmed closed and unchanged and publication has not succeeded, the helper can reopen the verified original once. A changed, busy or ambiguous path remains untouched. After publication do not automatically replace the new document or retry reopening. A failed operation may have reached disk.
- A pending record blocks additional coordinated writes. Use the existing live-word.md recovery procedure and exact reviewed run ID only after explicit inspection. Never clear a pending record automatically. An unrelated blank Word process remains a stop condition.

## Reading an interruption report

When a guarded command stops, look for `interruption.json` beside `events.jsonl`. Reports are best effort. A crash or blocked call may leave no report. A missing document can mean a closure or Save As. A missing window or changed owner file alone does not establish why the session changed.

- Read the stopped phase, checkpoint save status, replacement outcome and observed disk match separately. A disk match describes saved bytes at inspection time. It cannot establish whether unsaved typing survives. Unknown means the helper could not check safely.
- If the working copy still matches the reviewed edit, preserve it. After reporting the interruption and resolving any pending write, use a fresh guarded preparation in the intended open session. Compare the new source hash with the old one. Reuse unchanged reviewed content in the new candidate only if the sources match. Otherwise reconcile the edits with the new source. Review and verify the new candidate before a separately authorized commit. Never reuse the old receipt or automatically switch to closed-file editing.
- A completed replacement can still have an interrupted reopening. If the disk matches the reviewed edit, do not apply it again. If publication is uncertain, check the actual file, rollback and recovery versions before taking action. Never infer success from the existence of a window.

## Local regression check

Run scripts/word_session_tests.py with the skill interpreter when Word is idle. It uses four new synthetic documents in a private host, tests opt-out, defer, the configured save behavior, commit, rollback hashes and sibling protection. It closes only its disposable documents. Run this separately from other tests and writes. The standard plan, startup and live editing checks remain independent.

With Word closed, run `scripts/word_interruption_tests.py` separately. It uses synthetic files in an isolated Word host and simulates failures around closing, replacement and reopening.
