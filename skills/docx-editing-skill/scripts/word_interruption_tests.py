"""Run with Word closed. Four synthetic documents in a private Word host."""
import contextlib
import io
import json
import os
import shutil
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch

from docx import Document

import live_word as lw
import word_session as ws


def sample(path, number):
    doc = Document()
    doc.add_paragraph(f"Test document {number}. Keep all of this original text.")
    doc.save(path)


def run(folder, mode, path, pid, *args, stop=False):
    audit = folder / mode
    argv = [ws.__file__, mode, "--docx", str(path), "--pid", str(pid),
            "--workdir", str(audit), *args]
    output = io.StringIO()
    with patch.object(sys, "argv", argv), patch.object(lw, "LOG", None), \
            patch.object(lw, "journal", None), contextlib.redirect_stderr(output), \
            contextlib.redirect_stdout(output):
        code = ws.main()
    lw.require(code == int(stop), folder.name + " " + output.getvalue())
    journal, = audit.glob("*/events.jsonl")
    if stop:
        return json.loads(journal.with_name("interruption.json").read_text())
    return journal.parent


def exercise(base, word, files):
    siblings = [lw.open_copy(word, p, False) for p in files[1:]]
    siblings[0].Range(0, 0).InsertBefore("unsaved sibling ")

    def other_state():
        return [(d.FullName, d.Saved, lw.text(d), ws.disk(p, base))
                for d, p in zip(siblings, files[1:])]

    initial = other_state()
    for case in ("closed", "save-close", "switched", "typing", "reopened",
                 "tampered", "after-trial", "release-failed", "publish-uncertain",
                 "reopen-interrupted", "normal"):
        folder = base / case
        folder.mkdir()
        target = folder / "target.docx"
        shutil.copyfile(files[0], target)
        doc = lw.open_copy(word, target, False)
        doc.Activate()
        pid = lw.pidof(doc.ActiveWindow.Hwnd)
        lw.require(not word.Visible and word.Documents.Count == 4, "Expected private host")
        if case == "closed" and ws.settings()["allow_save_unsaved_target"]:
            doc.Range(0, 0).InsertBefore("new writing ")
        ready = run(folder, "prepare", target, pid)
        receipt = ready / "source.json"
        plan = json.loads(receipt.read_text())
        old = plan["sha"]
        stage = Path(plan["candidate"])
        edit = Document(stage)
        edit.add_paragraph("Approved addition.").runs[0].font.strike = True
        edit.save(stage)
        new = ws.digest(stage)
        opts = ["--source", str(receipt), "--sha256", new, "--accept-undo-loss"]

        def after_trial(*args):
            result = real_trial(*args)
            doc.Close(0)
            return result

        def uncertain(*args):
            real_replace(*args)
            raise RuntimeError("Simulated lost publication acknowledgement")

        def during_reopen(opened, _):
            lw.require(Path(opened.FullName) == target and lw.pidof(opened.ActiveWindow.Hwnd) == pid,
                       "Unexpected reopened document")
            opened.Close(0)
            raise RuntimeError("Simulated close during final verification")

        real_trial, real_replace = ws.rehearse, ws.replace
        injection = contextlib.nullcontext()
        if case in ("closed", "save-close", "reopened"):
            if case == "save-close":
                doc.Range(0, 0).InsertBefore("external save ")
                doc.Save()
            doc.Close(0)
            if case == "reopened":
                doc = lw.open_copy(word, target, False)
                doc.Activate()
        elif case == "switched":
            siblings[1].Activate()
        elif case == "typing":
            doc.Range(0, 0).InsertBefore("unsaved target ")
        elif case == "tampered":
            edit.add_paragraph("Unreviewed change.")
            edit.save(stage)
        elif case == "after-trial":
            injection = patch.object(ws, "rehearse", after_trial)
        elif case == "release-failed":
            injection = patch.object(ws, "wait_release", side_effect=RuntimeError("test release"))
        elif case == "publish-uncertain":
            injection = patch.object(ws, "replace", uncertain)
        elif case == "reopen-interrupted":
            injection = patch.object(ws, "restore", during_reopen)
        before = ws.disk(target, base)
        candidate = ws.digest(stage)
        with injection:
            info = run(folder, "commit", target, pid, *opts, stop=case != "normal")
        assert other_state() == initial and ws.digest(Path(plan["original"])) == old
        pending = lw.Recovery(target, folder).pending()
        if case == "normal":
            assert not pending and not stage.exists() and ws.disk(target, base) == new
            assert json.loads((info / "operation.json").read_text())["phase"] == "verified"
        elif case in ("reopen-interrupted", "publish-uncertain"):
            assert pending and not stage.exists() and ws.disk(target, base) == new
            assert info["disk"] == "matches reviewed edit" and ws.digest(Path(info["rollback"])) == old
            assert word.Documents.Count == 3
            if case == "reopen-interrupted":
                assert info["published"] and info["reopened"] and info["phase"] == "opened"
                assert info["outcome"].startswith("Replacement completed")
            else:
                assert not info["published"] and "uncertain" in info["outcome"]
        else:
            assert ws.disk(target, base) == before and ws.digest(stage) == candidate
            assert info["candidate_status"] == ("differs from reviewed edit" if case == "tampered"
                                                else "reviewed bytes preserved")
            assert info["disk"] == ("differs from known versions" if case == "save-close"
                                    else "matches checkpoint")
            assert bool(pending) == (case == "release-failed")
            if case == "release-failed":
                assert info["phase"] == "original reopened" and info["interrupted_at"] == "closed"
            if case in ("closed", "save-close", "after-trial"):
                assert info.get("target_missing_from_inventory") or info.get("original_window_missing"), info
                assert word.Documents.Count == 3
            if case == "closed" and plan["saved_pending"]:
                assert info["save"] == "verified" and old != plan["prior_sha"]
            if case == "after-trial":
                assert info["phase"] == "rechecking session"
            if case == "switched":
                assert "active" in info["error"] and word.ActiveDocument.FullName == siblings[1].FullName
            if case == "typing":
                assert not doc.Saved and lw.text(doc).startswith("unsaved target ")
        if case == "closed":
            # Simulate a separate decision to reuse the work after reviewing the stop.
            fresh = folder / "fresh"
            reopened = lw.open_copy(word, target, False)
            reopened.Activate()
            again = run(fresh, "prepare", target, pid) / "source.json"
            checked = json.loads(again.read_text())
            lw.require(checked["sha"] == old and ws.digest(stage) == new,
                       "Cannot reuse an edit on a different source")
            shutil.copyfile(stage, checked["candidate"])
            assert ws.digest(Path(checked["candidate"])) == new
            run(fresh, "commit", target, pid, "--source", str(again),
                "--sha256", new, "--accept-undo-loss")
            assert ws.disk(target, base) == new and ws.digest(stage) == new
            assert other_state() == initial
            print("PASS fresh checkpoint reuse", flush=True)
        for opened in list(word.Documents):
            if Path(opened.FullName) == target:
                opened.Close(0)
        assert word.Documents.Count == 3
        print("PASS", case, flush=True)
    for doc in siblings:
        doc.Close(0)


def main():
    lw.require(not lw.words(), "Close Word normally before running this test.")
    with tempfile.TemporaryDirectory(prefix="docx-interruption-") as tmp:
        base = Path(tmp).resolve()
        files = [base / f"sample-{n}.docx" for n in range(4)]
        for n, path in enumerate(files):
            sample(path, n)
        # Keep test-only receipts and pending markers outside the user's recovery store.
        with patch.dict(os.environ, LOCALAPPDATA=str(base)), lw.private() as word:
            exercise(base, word, files)


if __name__ == "__main__":
    main()
