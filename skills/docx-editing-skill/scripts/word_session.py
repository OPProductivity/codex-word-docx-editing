"""Guarded local DOCX package edits. Only the exact active document may close."""

import argparse
import hashlib
import json
import os
import word_recovery as versions
import sys
import threading
import time
import uuid
from pathlib import Path
from zipfile import ZipFile

import live_word as lw
import word_access as access
from live_word import norm, require

CONFIG = Path(__file__).with_name("word_session.json")
DEFAULTS = {"allow_save_unsaved_target": True, "restore_caret": True}
NOTICE = (
    "Closing clears Word Undo for this document. Pending edits are saved "
    "by default. Use --no-save-unsaved to opt out."
)


def settings():
    opts = json.loads(CONFIG.read_text(encoding="utf-8-sig"))
    require(
        opts.keys() == DEFAULTS.keys() and all(type(v) is bool for v in opts.values()),
        "Invalid word_session.json. Refusing to guess settings.",
    )
    return opts


def atomic(path, obj):
    tmp = path.with_suffix("." + uuid.uuid4().hex)
    with tmp.open("x", encoding="utf8") as f:
        json.dump(obj, f, indent=2)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, path)


def local(path):
    require(
        path.is_absolute()
        and path.suffix.lower() == ".docx"
        and not str(path).startswith("\\")
        and path.is_file()
        and not path.is_symlink()
        and path.stat().st_nlink == 1
        and norm(path.resolve()) == norm(path)
        and lw.win32file.GetDriveType(path.anchor) == 3,
        "Expected an ordinary, local, unlinked DOCX",
    )
    for key in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        if os.getenv(key):
            require(
                not path.is_relative_to(Path(os.environ[key])),
                "Sync folder not supported",
            )


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def disk(path, folder):
    return lw.snapshot(path, folder / "digest.docx", retain=False)


def identity(path):
    stat = path.stat()
    return [stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns]


def check_file(path, expected, stamp):
    local(path)
    require(
        identity(path) == stamp and access.exclusive_digest(path).hex() == expected,
        "Document changed or remained reserved. No replacement allowed.",
    )


def wait_release(path, expected, stamp, limit=6):
    end = time.monotonic() + limit
    while True:
        lw.guard()
        try:
            check_file(path, expected, stamp)
            return
        except (OSError, RuntimeError) as err:
            transient = getattr(err, "winerror", None) in (
                32,
                33,
            ) or "Word owner file present" in str(err)
            if not transient or time.monotonic() >= end:
                raise
            time.sleep(0.2)


def members(app):
    return sorted(
        (norm(d.FullName), bool(d.Saved), d.Windows.Count) for d in app.Documents
    )


def preflight(d, path, hwnd, dirty_ok=False):
    lw.guard()
    lw.check_ui(hwnd)
    lw.focused(d)
    require(
        not lw.dialogs()
        and norm(d.FullName) == norm(path)
        and d.Windows.Count == 1
        and d.ActiveWindow.Hwnd == hwnd,
        "Target, window count or dialog state changed",
    )
    require(
        not d.ReadOnly
        and d.ProtectionType == -1
        and not d.Application.BackgroundSavingStatus
        and not d.Application.UndoRecord.CustomRecordLevel
        and not d.Application.ProtectedViewWindows.Count
        and not d.HasPassword
        and not d.WriteReserved,
        "Unsafe document, protected file, background save or open Undo group",
    )
    require(not getattr(d, "AutoSaveOn", False), "Cloud AutoSave unsupported")
    require(
        dirty_ok or d.Saved,
        "Pending changes. Keep Word open and prepare from the latest version.",
    )


def locate(path, pid):
    local(path)
    require(pid > 0 and pid in lw.words(), "Expected Word process is no longer available.")
    _, hwnd, _, d = lw.target(path, pid)
    lw.verify_holders(path, pid)
    return hwnd, d


def owner_ids(path):
    # Word can recycle its outer window and rebuild document panes during normal use.
    # Inspect only file IDs, never the contents of the temporary owner files.
    ids = []
    for name in sorted({"~$" + path.name[2:], "~$" + path.name}):
        try:
            item = path.with_name(name).lstat()
        except FileNotFoundError:
            continue
        if item.st_ino:
            ids.append([name, item.st_dev, item.st_ino])
    return ids


def proof(folder):
    # A caller-supplied JSON file alone must never authorize consuming a staged file.
    return Path(os.environ["LOCALAPPDATA"]) / "CodexWordLive" / ("prepare-" + folder.name + ".json")


def observed(path):
    """One local read, no Word calls, retries, or guesses about unsaved text."""
    if lw.stalled.is_set():
        return None
    try:
        local(path)
        versions.plain(path)
        before = identity(path)
        data = lw.shared_bytes(path, path)
        if before == identity(path):
            return versions.sha(data)
    except Exception:
        pass
    return None


def interruption(folder, state, error):
    """Diagnostics are evidence only. They never authorize a write or clear recovery."""
    report = dict(state, error=str(error))
    if isinstance(error, lw.TargetMissing):
        report["target_missing_from_inventory"] = True
    elif state.get("hwnd") and not lw.stalled.is_set():
        try:
            hwnd = state["hwnd"]
            # A surviving HWND is not proof the document is still open.
            if not lw.win32gui.IsWindow(hwnd) or lw.pidof(hwnd) != state["pid"]:
                report["original_window_missing"] = True
        except Exception:
            pass
    actual = observed(Path(state["path"])) if state.get("old") else None
    disk_state = "unknown"
    if actual:
        if actual == state["old"]:
            disk_state = "matches checkpoint"
        elif actual == state.get("new"):
            disk_state = "matches reviewed edit"
        else:
            disk_state = "differs from known versions"
    report["disk"] = disk_state
    candidate = state.get("stage")
    if candidate:
        found = observed(Path(candidate))
        if not found:
            status = "consumed by replacement" if state.get("published") else "missing or unverified"
        elif found == state.get("new"):
            status = "reviewed bytes preserved"
        elif state.get("new"):
            status = "differs from reviewed edit"
        else:
            status = "present, not reviewed"
        report["candidate_status"] = status
    if state.get("phase") == "verified":
        outcome = "Replacement and reopen verified before interruption."
    elif state.get("published"):
        outcome = "Replacement completed. Reopen or final checks incomplete."
    elif state.get("phase") == "publishing" or state.get("interrupted_at") == "publishing":
        outcome = "Replacement status uncertain. Verify the file and rollback before recovery."
    else:
        outcome = "No replacement attempted in this run."
    report["outcome"] = outcome
    print(outcome, "Stage:", state["phase"], "Disk:", disk_state, file=sys.stderr)
    print("Checkpoint save:", state.get("save", "unknown"), file=sys.stderr)
    if state.get("interrupted_at") and state["interrupted_at"] != state["phase"]:
        print("Interrupted during:", state["interrupted_at"], file=sys.stderr)
    if candidate:
        print("Working copy:", candidate, "-", status, file=sys.stderr)
    if report.get("candidate_status") == "reviewed bytes preserved":
        print("Keep the copy. A fresh checkpoint and review are required before reuse.", file=sys.stderr)
    if report.get("original_window_missing") and not state.get("closed"):
        print("Original Word window gone or changed. Check for closure.", file=sys.stderr)
    result = folder / "interruption.json"
    atomic(result, report)
    print("Inspect", result, "and Word. No automatic retry.", file=sys.stderr)


def checkpoint(path, pid, folder, save, state=None):
    if state is None:
        state = {}
    state.update(phase="locating", save="not attempted")
    recovery = lw.Recovery(path, folder)
    recovery.check()
    hwnd, d = locate(path, pid)
    state.update(phase="checking target", hwnd=hwnd)
    preflight(d, path, hwnd, save)
    owners = owner_ids(path)
    initial = members(d.Application)
    budget = versions.LinkBudget(lw.log)
    prior, old = lw.backup(path, folder, budget)
    state.update(phase="backed up", before_save=str(prior), old=old)
    require(disk(path, folder) == old, "Unstable original")
    changed = not d.Saved
    if changed:
        require(save, "Automatic saving disabled")
        previous = lw.text(d)
        preflight(d, path, hwnd, True)
        require(not d.Saved and disk(path, folder) == old, "Concurrent save")
        require(lw.text(d) == previous, "Human input while preparing save")
        recovery.record("pending")
        state.update(phase="saving", save="attempted, unverified")
        lw.mutate("checkpoint save", d.Save)
        end = time.monotonic() + 15
        while d.Application.BackgroundSavingStatus:
            require(time.monotonic() < end, "Save still pending")
            time.sleep(0.2)
        require(
            lw.text(d) == previous, "Body changed during save. Inspect saved document."
        )
    preflight(d, path, hwnd)
    snap, sha = lw.backup(path, folder, budget) if changed else (prior, old)
    versions.verify_version(path, prior, old, budget)
    stamp = identity(path)
    require(
        disk(path, folder) == sha and (changed or sha == old), "Saved version changed"
    )
    state.update(phase="checkpoint verified", old=sha, recovery=str(snap),
                 save="verified" if changed else "not needed")
    siblings = [x for x in initial if x[0] != norm(path)]
    require(
        members(d.Application) == sorted(siblings + [(norm(path), True, 1)]),
        "Other documents changed",
    )
    preflight(d, path, hwnd)
    require(owner_ids(path) == owners, "Word owner file changed during preparation.")
    # Stage on the target volume. ReplaceFileW consumes this exact reviewed file.
    work = folder
    if folder.stat().st_dev != path.stat().st_dev:
        work = versions.root(path) / folder.name
        work.mkdir()
    versions.plain(work)
    candidate = work / "edit.docx"
    state.update(phase="staging", stage=str(candidate))
    with candidate.open("xb") as out:
        out.write(snap.read_bytes())
    versions.verify(candidate, sha)
    atomic(
        folder / "source.json",
        {
            "version": 3,
            "owners": owners,
            "original": str(snap),
            "prior": str(prior),
            "prior_sha": old,
            "candidate": str(candidate),
            "path": str(path),
            "pid": pid,
            "hwnd": hwnd,
            "created": lw.psutil.Process(pid).create_time(),
            "sha": sha,
            "stamp": stamp,
            "saved_pending": changed,
            "tracking": bool(d.TrackRevisions),
            "run": folder.name,
        },
    )
    receipt = folder / "source.json"
    token = proof(folder)
    token.parent.mkdir(parents=True, exist_ok=True)
    atomic(token, {"receipt": str(receipt), "sha": digest(receipt)})
    if changed:
        recovery.record("complete")
    print("Checkpoint ready. Still open. Saved pending edits:", changed, flush=True)
    print("source", receipt, "original", snap, "edit", candidate, flush=True)


def caret(d):
    # Store only in memory. Word offsets may count hidden fields or surrogate pairs.
    s = d.ActiveWindow.Selection
    if s.StoryType != 1 or s.Start != s.End:
        return None
    start = s.Start
    a = max(0, start - 36)
    b = min(d.Content.End, start + 36)
    return (start, a, b, d.Range(a, b).Text)


def restore(d, mark):
    if not mark:
        return False
    start, a, b, context = mark
    if not context or d.ActiveWindow.Selection.Start != d.ActiveWindow.Selection.End:
        return False
    if b <= d.Content.End and d.Range(a, b).Text == context:
        pos = start
    else:
        body = lw.text(d)
        if len(context) < 20 or body.count(context) != 1:
            return False
        offset = len(body[: body.index(context)].encode("utf-16-le")) // 2
        if (
            offset + b - a > d.Content.End
            or d.Range(offset, offset + b - a).Text != context
        ):
            return False
        pos = offset + start - a
    lw.focused(d)
    lw.guard()
    d.Range(pos, pos).Select()
    return d.ActiveWindow.Selection.Start == pos


def rehearse(candidate, folder, approved):
    local(candidate)
    require(
        access.exclusive_digest(candidate).hex() == approved, "Review hash mismatch"
    )
    staged = candidate
    lw.check_package(staged)
    versions.verify(staged, approved)
    with ZipFile(staged) as z:
        require(
            not any(k.lower().endswith("vbaproject.bin") for k in z.namelist()),
            "Macros unsupported",
        )
    with lw.private() as word:
        doc = lw.open_copy(word, staged, True)
        body = lw.text(doc)
        result = (
            body,
            doc.Comments.Count,
            doc.Revisions.Count,
            bool(doc.TrackRevisions),
        )
        doc.Close(0)
        del doc, word
    require(digest(staged) == approved, "Validation changed the copy")
    lw.guard()
    return result


def replace(path, tmp, rollback):
    kernel = lw.ct.WinDLL("kernel32", use_last_error=True)
    if not kernel.ReplaceFileW(str(path), str(tmp), str(rollback), 0, None, None):
        raise lw.ct.WinError(lw.ct.get_last_error())


def commit(path, pid, folder, source, approved, accept, restore_position, state=None):
    if state is None:
        state = {}
    state.update(phase="checking receipt")
    require(accept, "Undo loss not accepted. Leave Word open and offer now or later.")
    require(
        source and source.is_absolute() and source.name == "source.json" and approved,
        "Specify the checkpoint source and reviewed candidate SHA-256",
    )
    rec = lw.Recovery(path, folder)
    rec.check()
    versions.plain(source)
    require(source.parent.name == uuid.UUID(hex=source.parent.name).hex,
            "Invalid preparation folder")
    token = json.loads(proof(source.parent).read_text(encoding="utf8"))
    data = source.read_bytes()
    require(token == {"receipt": str(source), "sha": versions.sha(data)},
            "Wrong checkpoint or source")
    plan = json.loads(data)
    original_file = Path(plan["original"])
    prior = Path(plan["prior"])
    tmp = Path(plan["candidate"])
    require(
        plan["version"] == 3
        and plan["run"] == source.parent.name
        and norm(plan["path"]) == norm(path)
        and plan["pid"] == pid
        and plan["sha"] == digest(original_file),
        "Wrong checkpoint or source",
    )
    require(tmp.name == "edit.docx" and tmp.parent.name == source.parent.name
            and norm(tmp) != norm(path), "Invalid candidate path")
    sha, stamp = plan["sha"], plan["stamp"]
    state.update(phase="checking checkpoint", source=str(source), hwnd=plan["hwnd"],
                 old=sha, stage=str(tmp), recovery=str(original_file), before_save=str(prior),
                 save="verified" if plan["saved_pending"] else "not needed",
                 closed=False, published=False, reopened=False)

    local(tmp)
    require(tmp.stat().st_dev == path.stat().st_dev, "Invalid candidate volume")

    budget = versions.LinkBudget(lw.log)

    def backups(*, wait=True):
        # Never prolong the closed interval for a sync client.
        limit = budget if wait else versions.LinkBudget(lw.log, seconds=0)
        versions.verify_version(path, original_file, sha, limit)
        if prior != original_file:
            versions.verify_version(path, prior, plan["prior_sha"], limit)
    backups()
    approved = approved.lower()
    require(sha != approved, "Unchanged candidate. Leave Word open.")

    state["new"] = approved

    def check_owners():
        require(owner_ids(path) == plan["owners"],
                "Word owner file changed. Check for a close and reopen.")

    def bind():
        require(pid in lw.words() and lw.psutil.Process(pid).create_time() == plan["created"],
                "Original Word process exited or changed.")
        require(lw.win32gui.IsWindow(plan["hwnd"]) and lw.pidof(plan["hwnd"]) == pid,
                "Original Word window no longer exists or changed. Check for closure.")
        hwnd, d = locate(path, pid)
        require(
            hwnd == plan["hwnd"]
            and lw.psutil.Process(pid).create_time() == plan["created"],
            "Target window or Word process changed. Check for a close and reopen.",
        )
        check_owners()
        preflight(d, path, hwnd)
        require(
            identity(path) == stamp
            and disk(path, folder) == sha
            and bool(d.TrackRevisions) == plan["tracking"],
            "Stale checkpoint. Start a fresh review.",
        )
        return hwnd, d

    hwnd, d = bind()
    initial = members(d.Application)
    hosts = lw.words()
    del d
    state["phase"] = "validating copy"
    expected = rehearse(tmp, folder, approved)
    state["phase"] = "rechecking session"
    hwnd, d = bind()
    app = d.Application
    require(
        members(app) == initial and lw.words() == hosts,
        "Open documents changed during rehearsal",
    )
    siblings = [x for x in initial if x[0] != norm(path)]
    require(len(initial) == len(siblings) + 1, "Ambiguous target")
    # A fully unrelated candidate must never overwrite a manuscript by mistake.
    original = lw.text(d)
    if len(original) >= 400:
        import re

        tokens = lambda t: set(re.findall(r"\w+", t.casefold()))
        a, b = tokens(original), tokens(expected[0])
        require(
            len(a & b) >= 0.30 * len(a),
            "Candidate is too different. Review separately.",
        )
    require(expected[-1] == plan["tracking"], "Tracking setting changed")
    mark = caret(d) if restore_position else None
    visible = bool(app.Visible)
    rollback = versions.root(path) / ("rollback-" + folder.name + ".docx")
    record = state
    record["rollback"] = str(rollback)

    def phase(name, **changes):
        record.update(phase=name, **changes)
        atomic(folder / "operation.json", record)
        lw.log(name)

    def released():
        # A pinned Application may legitimately have zero Documents here.
        lw.guard()
        require(
            lw.words() == hosts
            and not lw.dialogs()
            and not app.ProtectedViewWindows.Count
            and not app.BackgroundSavingStatus
            and members(app) == siblings,
            "Word instance, document list or dialog state changed",
        )
        lw.verify_holders(path, -1)

    def reopen(expected_hash, after):
        released()
        require(
            access.exclusive_digest(path).hex() == expected_hash,
            "File changed before reopen",
        )
        phase("reopening")
        lw.guard()
        opened = app.Documents.OpenNoRepairDialog(
            str(path), False, False, False, Visible=visible, OpenAndRepair=False
        )
        phase("opened", reopened=True)
        handle = opened.ActiveWindow.Hwnd
        require(lw.pidof(handle) == pid, "Unexpected PID after reopen")
        preflight(opened, path, handle)
        require(
            members(app) == initial and disk(path, folder) == expected_hash,
            "Check reopened file or other documents",
        )
        if after:
            require(
                (
                    lw.text(opened),
                    opened.Comments.Count,
                    opened.Revisions.Count,
                    bool(opened.TrackRevisions),
                )
                == expected,
                "Reopen differs from rehearsal",
            )
        restored = restore(opened, mark)
        preflight(opened, path, handle)
        phase("verified" if after else "original reopened", caret_restored=restored)

    backups()
    with tmp.open("r+b") as candidate:
        os.fsync(candidate.fileno())
    require(
        not rollback.exists() and access.exclusive_digest(tmp).hex() == approved,
        "Invalid stage",
    )
    require(
        disk(path, folder) == sha, "Saved version changed"
    )
    phase("ready")
    lw.verify_holders(path, pid)
    require(
        lw.words() == hosts and members(app) == initial and identity(path) == stamp,
        "Concurrent change",
    )
    preflight(d, path, hwnd)
    rec.record("pending")
    try:
        phase("closing")
        preflight(d, path, hwnd)
        check_owners()
        require(d.Saved, "Last-minute edits. Refusing close.")
        # Prompt if an edit races the last check. Never discard changes or suppress alerts.
        require(app.DisplayAlerts != 0 or not visible, "Word alerts disabled")
        lw.mutate("close target", lambda doc=d: doc.Close(-2))
        del d
        require(
            app.Documents.Count == len(siblings), "Close cancelled or documents changed"
        )
        phase("closed", closed=True)
        wait_release(path, sha, stamp)
        released()
        require(access.exclusive_digest(tmp).hex() == approved, "Staged file changed")
        check_file(path, sha, stamp)
        backups(wait=False)
        local(tmp)
        require(access.exclusive_digest(tmp).hex() == approved, "Candidate changed")
        phase("publishing")
        versions.plain(rollback.parent)
        require(not rollback.exists() and access.exclusive_digest(tmp).hex() == approved,
                "Unexpected publication path or candidate")
        check_file(path, sha, stamp)
        lw.guard()
        replace(path, tmp, rollback)
        phase("published", published=True)
        require(
            digest(rollback) == sha and access.exclusive_digest(path).hex() == approved,
            "Replacement verification failed. Preserve both copies.",
        )
        reopen(approved, True)
        backups()
        rec.record("complete")
        print(
            "Verified replacement and reopen. Caret restored:", record["caret_restored"]
        )
        print("Before save:", prior, "Before edit:", original_file)
    except BaseException as exc:
        record["interrupted_at"] = record["phase"]
        lw.log("interrupted", phase=record["phase"], error=str(exc))
        if record["phase"] in ("closed", "publishing") and not rollback.exists():
            try:
                check_file(path, sha, stamp)
                reopen(sha, False)
            except Exception as other:  # noqa: BLE001 - record recovery failure without hiding first error
                lw.log("recovery stopped", error=str(other))
        print(
            "Inspect",
            folder / "operation.json",
            "and the actual Word state. No automatic retry.",
            flush=True,
        )
        raise

    def witness():
        backups()
        require(disk(path, folder) == approved, "Saved file changed")
    versions.recycle_duplicate(rollback, sha, witness, lw.log)


def main():
    ap = argparse.ArgumentParser(description=NOTICE)
    ap.add_argument("mode", choices=("prepare", "commit"))
    ap.add_argument("--docx", type=Path, required=True)
    ap.add_argument("--pid", type=int, required=True)
    ap.add_argument("--workdir", type=Path, required=True)
    ap.add_argument("--source", type=Path)
    ap.add_argument("--sha256")
    ap.add_argument("--accept-undo-loss", action="store_true")
    ap.add_argument("--no-save-unsaved", action="store_true")
    ap.add_argument("--no-restore-caret", action="store_true")
    a = ap.parse_args()
    cfg = settings()
    save = cfg["allow_save_unsaved_target"] and not a.no_save_unsaved
    print(NOTICE, "Checkpoint save enabled:", save, flush=True)
    with lw.lock():
        folder = a.workdir.resolve() / uuid.uuid4().hex
        folder.mkdir(parents=True, exist_ok=False)
        lw.LOG = folder / "events.jsonl"
        lw.log("start", mode=a.mode, path=str(a.docx))
        print("log", lw.LOG, flush=True)
        stop = threading.Event()
        mon = threading.Thread(target=lw.monitor, args=(a.docx, stop), daemon=True)
        mon.start()
        state = dict(mode=a.mode, path=str(a.docx), pid=a.pid, phase="starting")
        try:
            if a.mode == "prepare":
                checkpoint(a.docx, a.pid, folder, save, state)
            else:
                commit(
                    a.docx,
                    a.pid,
                    folder,
                    a.source,
                    a.sha256,
                    a.accept_undo_loss,
                    cfg["restore_caret"] and not a.no_restore_caret,
                    state,
                )
            lw.log("done")
        except BaseException as exc:  # noqa: BLE001 - report failure at CLI boundary
            print("STOP:", str(exc), file=sys.stderr)
            try:
                lw.log("stopped", error=str(exc))
            except Exception:
                pass
            try:
                interruption(folder, state, exc)
            except Exception as diagnostic:
                print("Incomplete interruption report:", diagnostic, file=sys.stderr)
            return 1
        finally:
            stop.set()
            mon.join(2)
            if lw.journal:
                lw.journal.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
