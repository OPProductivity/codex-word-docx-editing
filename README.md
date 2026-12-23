# DOCX Guard for Word | Microsoft Word DOCX editing for Codex

Edit a saved .docx while it stays open in Microsoft Word on Windows. The Codex agent skill can replace text, italicize titles, highlight passages, mark or restore proposed cuts with strikethrough, add native Word comments and request tracked changes. The live helper rehearses each batch on a copy, groups the live changes for Undo and checks the saved result.

For example, ask Codex to do this with a disposable document:

> Use $docx-editing-skill to find “Winter Notes” in the sentence “My copy of Winter Notes disappeared.” Show me the context first. After I approve, italicize the title and add a Word comment asking me to verify the edition. Leave other mentions alone.

## Windows safeguards for open documents

OpenAI’s bundled Documents skill (version 26.1130.10127 reviewed here) describes file editing with python-docx and OOXML helpers. DOCX Guard for Word adds a Windows workflow for the case where a writer keeps the document open in Word. These are differences in safeguards. We have no comparative crash-rate measurements.

| Risk when using a file editor on an open document | What the live helper does |
| --- | --- |
| The saved file omits recent typing or a replacement collides with Word’s file lock | Requires a saved target, releases snapshot handles, then asks the existing Word instance to save. |
| Several open files make the wrong document active | Matches the path and process and checks the active document around live changes. |
| An ambiguous phrase or a mix of run styles could affect the wrong text | Checks exact context and rehearses on a copy before live edits. |
| More requests could pile up when Word stops responding | Serializes cooperating writers, probes the window and stops on detected stalls. A blocked automation call can still take time. |
| An interruption leaves partial edits | Records progress, watches for intermediate saves and checks the saved result against the rehearsal. Recovery can still require the writer. |

The desktop plugin contains one skill and local scripts. It has no MCP server, hooks or remote service. OpenAI neither maintains nor endorses this project.

## Install the standalone skill

Use Windows, desktop Microsoft Word, Git and [uv](https://docs.astral.sh/uv/). Review the source before running it. Run these PowerShell commands in a new working directory. If you already have this skill or its Python environment, inspect that installation before updating it.

```powershell
git clone https://github.com/OPProductivity/codex-word-docx-editing.git
Set-Location codex-word-docx-editing
$skill = "$HOME/.agents/skills/docx-editing-skill"
$venv = "$HOME/.local/share/docx-live"
if ((Test-Path $skill) -or (Test-Path $venv)) { throw "Existing installation found" }
New-Item -ItemType Directory -Force "$HOME/.agents/skills" | Out-Null
Copy-Item -Recurse ./skills/docx-editing-skill $skill
uv venv $venv --python 3.14
$py = "$venv/Scripts/python.exe"
uv pip install --python $py -r "$skill/requirements.txt"
& $py "$skill/scripts/word_plan_tests.py"
& $py "$skill/scripts/live_word.py" check --edits "$skill/scripts/example-plan.json"
```

Start a fresh Codex session and mention `$docx-editing-skill`. The repository also includes a portable [plugin manifest](plugin.json). Choose one installation method to avoid duplicate skills. Plugin users need the same Python environment with dependencies from the packaged requirements file.

## How to work with Word

1. Save your document locally. Other documents may stay open. With your permission the agent can leave the document you are reading active until the private rehearsal finishes. The live edit may bring Word forward. Closed documents use the separate staged workflow and need no click. Start with a disposable copy.
2. Ask the agent to preview changes. Review the exact sentences, spaces, references and formatting. A snapshot only includes saved content.
3. **Pause typing, saving, Undo and switching documents during the live change.** The helper checks the active document and verifies the saved copy. Wait for the agent to report the result.
4. If interrupted, preserve new typing separately and inspect Word and the run journal before recovery. Undo may also remove your typing. A manual save can put an intermediate version on disk. Never assume a stopped edit rolled back.

### Reading one document while editing another

Ask the agent to use `apply --temporary-focus` for an authorized switch. The helper waits for 1.2 seconds without desktop input before switching a visible Word window. Continued activity can defer the edit after six seconds. Mouse movement and scrolling count too. The activity check reads the Windows last-input timestamp without recording keystrokes or mouse positions. It cannot prevent every collision with typing.

After a verified save, the helper tries to return to the previous Word window. If you have switched windows or resumed input, it can leave the new selection alone. An unconfirmed return does not mean the save failed. Check the result before doing anything else. This applies to live edits. The separate close and reopen workflow still needs a selected target.

The helper uses Windows COM automation through pywin32. It checks window responsiveness, document identity and unexpected changes. It cannot guarantee that Word will remain responsive or catch every concurrent save. Each successful live batch has its own Undo group.

## Editing paragraphs with bookmarks

A document can stay open while you edit text in paragraphs with a navigation bookmark at the very start. The helper checks whether the bookmark covers any text and verifies its name and position during rehearsal, after Undo and in the saved document. Bookmarks that span text or sit inside a paragraph still protect that part of the document.

For example, ask the agent to mark a sentence as a possible cut with single strikethrough. The text stays in the document. You can ask the agent to remove the strike later. Both operations support grouped Undo.

## When an edit requires closing Word’s document

For a paragraph split, new bookmark or page break, the agent can ask whether to proceed now or later. **Closing clears Undo history for that document.** The helper saves pending changes by default after advance notice and authorization. Disable this with `--no-save-unsaved` during preparation or set `allow_save_unsaved_target` to false in [word_session.json](skills/docx-editing-skill/scripts/word_session.json). A document with unsaved edits then stays open and untouched. The ordinary live editor still requires a saved target.

The guarded workflow checks an edited copy in a private Word process, then briefly closes only the target in the original Word session. It verifies the replacement and reopens it. Other documents may stay open with unsaved changes. An interrupted replacement can leave the file closed. Check the journal and any `interruption.json` report before acting. The report distinguishes changes saved to disk from an interrupted reopen and identifies any remaining working copy. If Word reuses a window after a close and reopen, a change in its temporary owner file can still stop the edit. The helper compares file IDs without reading the owner file contents. Use a local file outside synced folders. Do not use a safety refusal as a reason to switch workflows.

If you close the document yourself for an edit, the skill instructs the agent to reopen it in Word after verifying the saved result. You can ask to leave it closed. Documents that were already closed before the task stay closed by default.

## Where recovery files go

The helpers use a **Word recovery** folder alongside the document, inside **With Codex** if that directory already exists. They do not create a With Codex folder. Each document has a separate folder of timestamped versions. An identical saved version can be reused. Saving pending changes can add a second version. These are private local files and can include confidential writing. Keep the document, audit folder and recovery area outside shared repositories and synced folders.

If a sync client temporarily creates extra hard links to a recovery file, the helper can wait up to 12 seconds per command. It checks every half second without calling Word, then verifies the files again. Leave the command running. Persistent links or changed files stop verification. The helper does not wait on links to your original document or a staged replacement. These checks do not enable coauthoring.

After verification the helper asks Windows to send a redundant trial or rollback file to the Recycle Bin. If recycling is blocked, check the reported path. The helper never empties the Bin or expires recovery versions. Journals, read-only inspection snapshots and files from interrupted operations are retained. The [recovery guide](skills/docx-editing-skill/references/word-recovery.md) explains how to locate them.

## Startup and testing

The inventory waits up to 30 seconds for Word windows. The private rehearsal allows 60 seconds for Word activation and reports a delay after 20 seconds. The five-second live progress check stays in place. These checks cannot cancel a blocked COM call. Run `& $py "$skill/scripts/word_startup_tests.py"` for startup and activation tests using four synthetic documents.

For offline recovery checks run `& $py "$skill/scripts/word_recovery_tests.py"`. For a guarded save, close and reopen test with four synthetic files run `& $py "$skill/scripts/word_session_tests.py"` while Word is idle. With Word closed, run `& $py "$skill/scripts/word_interruption_tests.py"` to test manual closes and interrupted replacements. Run tests one at a time. The recovery tests deliberately report simulated retention warnings. Check the final result.

Run `& $py "$skill/scripts/word_focus_checks.py" --word` for window and activity checks. Run `& $py "$skill/scripts/word_focus_tests.py" --rounds 2` separately to test 2, 4, 10 and 22 synthetic documents in a hidden Word instance. These counts are test cases. The helper imposes no document-count limit. See the [live Word guide](skills/docx-editing-skill/references/live-word.md) for what these tests cover.

Run `& $py "$skill/scripts/word_link_tests.py"` for recovery link and timeout tests. Add `--word` for the hidden Word tests. Run `word_session_tests.py --with-links` separately to test the guarded workflow on a local NTFS volume.

## Scope and testing

- Live edits target exact main-body text within a paragraph. Use surrounding context to distinguish repeated phrases. Avoid mixed-format anchors, tables, existing reviews and paragraph breaks.
- Each batch supports up to 16 anchors and 32 content operations. These are helper limits. Native comments and revisions use the current Word reviewer identity.
- The offline tests above do not open Word. For the optional four-document integration test, first close Word normally, then run `& $py "$skill/scripts/word_selfcheck.py"`. It uses synthetic documents.
- For closed documents the skill includes Python XML tools, staged edits and validation. The optional Open XML SDK comment tool requires the .NET 8 SDK and NuGet restore. Never publish an offline rewrite over an open file.
- Backups, snapshots, edit plans and logs may contain private content. Keep them outside shared repositories. The helper works locally. Your agent may send selected content to its model provider.

## Agent references

[Skill entry point](skills/docx-editing-skill/SKILL.md) · [Live Word workflow](skills/docx-editing-skill/references/live-word.md) · [Edit plan examples](skills/docx-editing-skill/references/editing-plans.md) · [Guarded save and reopen](skills/docx-editing-skill/references/word-session.md) · [Closed DOCX protocol](skills/docx-editing-skill/references/protocol.md)

Independent community project. [MIT license](LICENSE).
