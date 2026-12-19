"""Run from the skill interpreter with Word closed. Uses new synthetic files only."""

from pathlib import Path
import tempfile, subprocess, sys, json
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import live_word as live


def main():
    if live.words():
        raise SystemExit("Self-test uses an isolated host. Defer until Word is closed.")
    with tempfile.TemporaryDirectory(prefix="codex-docx-test-") as name:
        work = Path(name)
        files = []
        for i in range(4):
            path = work / f"fixture-{i}.docx"
            d = Document()
            d.add_paragraph("Monday was quiet.")
            d.add_paragraph("The title is Winter Notes.")
            d.add_paragraph("A separate anchor for deletion.")
            for n, paragraph in enumerate(d.paragraphs, 1):
                start, end = [OxmlElement("w:bookmark" + kind) for kind in ("Start", "End")]
                for node in (start, end):
                    node.set(qn("w:id"), str(n))
                start.set(qn("w:name"), f"P{n}")
                paragraph._p.insert(0, start)
                paragraph._p.insert(1, end)
            d.save(path)
            files.append(path)
        plan = work / "edits.json"
        plan.write_text(
            json.dumps(
                {
                    "track": True,
                    "edits": [
                        {"old": "Monday", "new": "Tuesday"},
                        {
                            "old": "Winter Notes",
                            "italic": True,
                            "strike": True,
                            "highlight": "yellow",
                            "comment": "Check the title.",
                        },
                        {"old": "separate ", "delete": True},
                    ],
                }
            )
        )
        with live.private() as word:
            docs = [live.open_copy(word, p, False) for p in reversed(files)][::-1]
            target = docs[0]
            pid = live.pidof(target.ActiveWindow.Hwnd)
            try:
                live.focused(docs[1])
            except RuntimeError:
                pass
            else:
                raise RuntimeError("Inactive document was not refused")
            before = [live.signature(doc) for doc in docs]
            cli = [sys.executable, live.__file__]
            subprocess.run(
                cli + ["snapshot", "--for-edit", "--docx", str(files[0]), "--workdir", str(work)],
                check=True,
            )
            snap = next(work.rglob("snapshot.docx"))
            receipt = work / "preview.json"
            subprocess.run(
                cli
                + [
                    "preview",
                    "--snapshot",
                    str(snap),
                    "--edits",
                    str(plan),
                    "--out",
                    str(receipt),
                ],
                check=True,
            )
            subprocess.run(
                [
                    sys.executable,
                    live.__file__,
                    "apply",
                    "--preview",
                    str(receipt),
                    "--pid",
                    str(pid),
                    "--docx",
                    str(files[0]),
                    "--edits",
                    str(plan),
                ],
                check=True,
            )
            live.require(
                not target.TrackRevisions and target.Revisions.Count >= 3,
                "Missing revisions",
            )
            live.require(
                len(list(work.rglob("snapshot.docx"))) == 1
                and not any(work.rglob("trial.docx"))
                and not any(work.rglob("saved.docx")),
                "Inspect retained trial or backup count",
            )
            c = target.Comments(1)
            live.require(
                c.Range.Text == "Check the title."
                and c.Scope.Text == "Winter Notes"
                and c.Scope.Italic == -1
                and c.Scope.Font.StrikeThrough == -1
                and c.Scope.HighlightColorIndex == 7,
                "Missing annotation",
            )
            for n in range(1, 4):
                mark = target.Bookmarks(f"P{n}").Range
                live.require(mark.Start == mark.End == target.Paragraphs(n).Range.Start,
                             "Navigation bookmark moved")
            live.require(
                target.Undo(1) and before == [live.signature(doc) for doc in docs],
                "Grouped Undo or non-target state changed",
            )
            print(
                "PASS. Four synthetic documents, tracked text, format, comment and one Undo."
            )


if __name__ == "__main__":
    main()
