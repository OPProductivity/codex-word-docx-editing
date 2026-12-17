# DOCX Guard for Word | Microsoft Word DOCX editing for Codex

Edit a saved .docx while it stays open in Microsoft Word on Windows. The Codex agent skill can replace text, italicize titles, highlight passages, add native Word comments and request tracked changes. The live helper rehearses each batch on a copy, groups the live changes for Undo and checks the saved result.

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

1. Save your document locally. Other documents may stay open. With your permission the agent can activate the exact saved target once before planning. It may bring Word forward. Closed documents use the separate staged workflow and need no click. Start with a disposable copy.
2. Ask the agent to preview changes. Review the exact sentences, spaces, references and formatting. A snapshot only includes saved content.
3. **Pause typing, saving, Undo and switching documents during the edit.** The helper checks the active document, runs a private rehearsal and verifies the saved copy. Wait for the agent to report the result.
4. If interrupted, preserve new typing separately and inspect Word and the run journal before recovery. Undo may also remove your typing. A manual save can put an intermediate version on disk. Never assume a stopped edit rolled back.

The helper uses Windows COM automation through pywin32. It checks window responsiveness, document identity and unexpected changes. It cannot guarantee that Word will remain responsive or catch every concurrent save. Each successful batch has its own Undo group.

## Startup and testing

The inventory waits up to 30 seconds for Word windows. The private rehearsal allows 60 seconds for Word activation and reports a delay after 20 seconds. The five-second live progress check stays in place. These checks cannot cancel a blocked COM call. Run `& $py "$skill/scripts/word_startup_tests.py"` for startup and activation tests using four synthetic documents.

## Scope and testing

- Live edits target exact main-body text within a paragraph. Use surrounding context to distinguish repeated phrases. Avoid mixed-format anchors, tables, existing reviews and paragraph breaks.
- Each batch supports up to 16 anchors and 32 content operations. These are helper limits. Native comments and revisions use the current Word reviewer identity.
- The offline tests above do not open Word. For the optional four-document integration test, first close Word normally, then run `& $py "$skill/scripts/word_selfcheck.py"`. It uses synthetic documents.
- For closed documents the skill includes Python XML tools, staged edits and validation. The optional Open XML SDK comment tool requires the .NET 8 SDK and NuGet restore. Never publish an offline rewrite over an open file.
- Backups, snapshots, edit plans and logs may contain private content. Keep them outside shared repositories. The helper works locally. Your agent may send selected content to its model provider.

## Agent references

[Skill entry point](skills/docx-editing-skill/SKILL.md) · [Live Word workflow](skills/docx-editing-skill/references/live-word.md) · [Edit plan examples](skills/docx-editing-skill/references/editing-plans.md) · [Closed DOCX protocol](skills/docx-editing-skill/references/protocol.md)

Independent community project. [MIT license](LICENSE).
