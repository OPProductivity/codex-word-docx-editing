"""Private four-document smoke test. Never targets a real user path."""

import json
import os
import threading
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document

import live_word as lw
import word_session as ws


def main(*, with_links=False):
    with tempfile.TemporaryDirectory(prefix="docx-session-check-") as tmp:
        base = Path(tmp).resolve()
        files = [base / f"sample-{n}.docx" for n in range(4)]
        for p in files:
            obj = Document()
            obj.add_paragraph(
                "This is an isolated example. This sentence should survive."
            )
            obj.save(p)
        with lw.private() as word:
            docs = [lw.open_copy(word, p, False) for p in files]
            try:
                docs[1].Range(0, 0).InsertBefore("leave unsaved ")
                target = docs[-1]
                target.Activate()
                target.Range(0, 0).InsertBefore("new writing ")
                target.Range(15, 15).Select()
                pid = lw.pidof(target.ActiveWindow.Hwnd)

                def others():
                    return [
                        (d.FullName, d.Saved, lw.text(d), ws.disk(p, base))
                        for d, p in zip(docs[:-1], files[:-1])
                    ]

                initial = others()
                path = files[-1]
                before = ws.disk(path, base)

                def run(mode, *args, refusal=None):
                    res = subprocess.run(
                        [
                            sys.executable,
                            ws.__file__,
                            mode,
                            "--docx",
                            str(path),
                            "--pid",
                            str(pid),
                            "--workdir",
                            str(base),
                            *args,
                        ],
                        check=False,
                        capture_output=True,
                        text=True,
                    )
                    if refusal:
                        lw.require(
                            res.returncode and refusal in res.stderr,
                            res.stdout + res.stderr,
                        )
                    else:
                        lw.require(res.returncode == 0, res.stdout + res.stderr)

                    return res.stdout

                run("prepare", "--no-save-unsaved", refusal="Pending changes")
                lw.require(
                    not target.Saved and before == ws.disk(path, base),
                    "Unexpected save",
                )
                if not ws.settings()["allow_save_unsaved_target"]:
                    target.Save()
                run("prepare")
                receipt = next(base.glob("*/source.json"))
                source = Path(json.loads(receipt.read_text())["original"])
                edit = receipt.with_name("edit.docx")
                first = Document(source)
                lw.require(
                    first.paragraphs[0].text.startswith("new writing "),
                    "Missing writing",
                )
                first.add_paragraph("New paragraph.").runs[0].font.strike = True
                first.save(edit)
                approved = ws.digest(edit)
                args = ["--source", str(receipt), "--sha256", approved]
                run("commit", *args, refusal="Undo loss not accepted")
                # An edited receipt may not redirect which working file Windows consumes.
                old = receipt.read_bytes()
                changed = json.loads(old)
                changed["candidate"] = str(files[0])
                receipt.write_text(json.dumps(changed))
                run("commit", *args, "--accept-undo-loss", refusal="Wrong checkpoint")
                receipt.write_bytes(old)
                lw.require(
                    len(list(base.rglob("snapshot.docx"))) ==
                    (2 if ws.settings()["allow_save_unsaved_target"] else 1)
                    and ws.digest(edit) == approved,
                    "Unexpected recovery copy count or changed candidate",
                )
                lw.require(
                    word.Documents.Count == 4 and target.Saved,
                    "Deferred edit closed file",
                )
                if with_links:
                    # Only the disposable recovery pair, never the trusted receipt.
                    alias = base / "temporary-sync-name"
                    os.link(source, alias)
                    release = threading.Timer(3.0, alias.unlink)
                    release.start()
                    try:
                        output = run("commit", *args, "--accept-undo-loss")
                    finally:
                        release.join()
                    lw.require("snapshot.docx=2" in output and
                               "Recovery links verified" in output, "Missing recovery wait")
                    print("PASS temporary link during guarded commit")
                else:
                    run("commit", *args, "--accept-undo-loss")
                result = json.loads(next(base.glob("*/operation.json")).read_text())
                lw.require(
                    result["phase"] == "verified"
                    and ws.digest(Path(result["recovery"])) == ws.digest(source)
                    and not Path(result["rollback"]).exists() and not edit.exists(),
                    "Recovery mismatch",
                )
                lw.require(
                    word.Documents.Count == 4
                    and word.ActiveDocument.FullName == str(path)
                    and word.ActiveDocument.Saved,
                    "Identity mismatch",
                )
                lw.require(
                    others() == initial and ws.disk(path, base) == approved,
                    "Unexpected sibling or target change",
                )
                if ws.settings()["restore_caret"]:
                    lw.require(
                        word.ActiveWindow.Selection.Start == 15, "Caret mismatch"
                    )
            finally:
                for doc in list(word.Documents):
                    lw.require(Path(doc.FullName) in files, "Unexpected document")
                    doc.Close(0)
    print(
        "PASS isolated checkpoint, opt-out, defer, replacement, reopen, caret and other documents"
    )


if __name__ == "__main__":
    main(with_links="--with-links" in sys.argv)
