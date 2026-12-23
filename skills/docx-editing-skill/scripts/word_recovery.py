"""Private, per-document recovery versions. No scanning or pruning of older runs."""
from datetime import datetime
import hashlib
import time
import os
from pathlib import Path
import stat
from word_access import exclusive_digest
from word_preview import norm, bind, load


def require(ok, message):
    if not ok:
        raise RuntimeError(message)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def _stat(path):
    info = path.lstat()
    require(not info.st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT
            and norm(path.resolve(strict=True)) == norm(path), "Linked recovery path")
    return info


def plain(path):
    info = _stat(path)
    require(stat.S_ISDIR(info.st_mode) or
            (stat.S_ISREG(info.st_mode) and info.st_nlink == 1), "Unsafe recovery file")


def root(path):
    require(path.is_absolute() and not str(path).startswith("\\"),
            "Local absolute recovery path required")
    base = path.parent
    plain(base)
    if (base / "With Codex").is_dir():
        base /= "With Codex"
        plain(base)
    name = path.stem[-24:].strip(" .") + "-" + sha(norm(path).encode())[:12]
    for part in ("Word recovery", name):
        base /= part
        base.mkdir(exist_ok=True)
        plain(base)
    return base


def verify(file, expected):
    plain(file)
    require(sha(file.read_bytes()) == expected, "Recovery digest mismatch: " + str(file))


class LinkBudget:
    """One cumulative recovery-only sleep budget per command, never a Word retry."""

    def __init__(self, log=None, *, seconds=12.0):
        self.log = log
        self.remaining = min(12.0, max(0.0, seconds))

    def report(self, event, files, elapsed, reason=""):
        counts = ", ".join(f"{p.name}={count}" for p, count in files.items())
        msg = f"Recovery links {event}: {counts}, waited {elapsed:.2f}s"
        if reason:
            msg += f". {reason}"
        if self.log:
            self.log("recovery links " + event, counts=counts, seconds=round(elapsed, 3),
                     reason=reason)
        if not reason:
            print(msg, flush=True)
        return msg


def _identity(p):
    state = _stat(p)
    require(stat.S_ISREG(state.st_mode) and state.st_nlink > 0 and state.st_ino,
            f"Invalid recovery file {p.name}, links={state.st_nlink}")
    return ((state.st_dev, state.st_ino, state.st_size, state.st_mtime_ns), state.st_nlink)


def verify_version(path, file, expected, budget, *, creating=False):
    """Check both members together. Never read a linked file as a trusted backup."""
    require(file.name == "snapshot.docx" and file.parent.parent == root(path)
            and file.parent.name.endswith("-" + expected[:16]), "Unexpected recovery location")
    info = file.with_name("source.json")
    files = (file,) if creating else (info, file)
    original = {}
    counts = {}
    start = None
    try:
        while True:
            plain(file.parent)
            for p in files:
                identity, counts[p] = _identity(p)
                require(original.setdefault(p, identity) == identity,
                        "Recovery file changed: " + p.name)
            if all(count == 1 for count in counts.values()):
                break
            if start is None:
                start = time.monotonic()
                if budget.remaining:
                    budget.report("waiting", counts, 0)
            left = budget.remaining - (time.monotonic() - start)
            require(left > 0, "Hard links persist. No recovery file was accepted.")
            time.sleep(min(0.5, left))

        # Recheck path, identity, link count, mapping and digest after the wait.
        require(root(path) == file.parent.parent, "Recovery location changed")
        plain(file.parent)
        if not creating:
            plain(info)
            require(load(info.read_bytes()) == {"source": norm(path), "sha256": expected},
                    "Recovery metadata mismatch: source.json")
        verify(file, expected)
        for p in files:
            identity, counts[p] = _identity(p)
            require(identity == original[p] and counts[p] == 1,
                    f"Recovery file changed during verification: {p.name}, links={counts[p]}")
    except Exception as exc:
        if start is None:
            raise
        msg = budget.report("stopped", counts, time.monotonic() - start, str(exc))
        raise RuntimeError(msg) from exc
    if start is not None:
        elapsed = time.monotonic() - start
        budget.remaining = max(0.0, budget.remaining - elapsed)
        budget.report("verified", counts, elapsed)


def find(path, expected, budget=None):
    require(len(expected) == 64 and all(c in "0123456789abcdef" for c in expected),
            "Invalid version identifier")
    budget = budget or LinkBudget()
    for folder in root(path).glob("*-" + expected[:16]):
        plain(folder)
        file = folder / "snapshot.docx"
        info = folder / "source.json"
        try:
            info.lstat()
        except FileNotFoundError:
            continue  # interrupted creation, never modify it
        verify_version(path, file, expected, budget)
        return file


def store(path, data, check, budget=None):
    budget = budget or LinkBudget()
    digest = sha(data)
    saved = find(path, digest, budget)
    if saved is None:
        directory = root(path) / (datetime.now().strftime("%Y%m%d-%H%M%S-%f") +
                                  "-" + digest[:16])
        directory.mkdir()
        plain(directory)
        saved = directory / "snapshot.docx"
        with saved.open("xb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        check(saved)
        verify_version(path, saved, digest, budget, creating=True)
        bind(saved, path, digest)
        verify_version(path, saved, digest, budget)
    else:
        check(saved)
    return saved, digest


def recycle_duplicate(path, digest, witness, log):
    """Only for this run's generated rollback or private trial. Never remove a version."""
    try:
        import re
        require((path.name == "trial.docx" and re.fullmatch("[0-9a-f]{32}", path.parent.name))
                or (re.fullmatch(r"rollback-[0-9a-f]{32}\.docx", path.name) and
                    path.parent.parent.name == "Word recovery"), "Unknown disposable path")
        plain(path)
        require(exclusive_digest(path).hex() == digest, "Changed or busy duplicate")
        witness()  # revalidate the retained source or the verified live result
        _recycle(path, digest)
        log("recycled", file=str(path))
        return True
    except Exception as exc:
        log("retention warning", file=str(path), error=str(exc))
        print("Edit verified. Check retained file:", path, exc, flush=True)
        return False


def _recycle(path, digest):
    import pythoncom
    from win32com.shell import shell, shellcon
    from win32com.server.util import wrap
    from win32com.server.exception import COMException

    class Sink:
        _com_interfaces_ = [shell.IID_IFileOperationProgressSink]
        _public_methods_ = ["PreDeleteItem", "PostDeleteItem", "UpdateProgress",
                            "StartOperations", "FinishOperations", "ResetTimer",
                            "PauseTimer", "ResumeTimer"]
        done = False

        def PreDeleteItem(self, flags, item):

            if (not flags & 0x80 or norm(item.GetDisplayName(0x80058000)) != norm(path)
                    or sha(path.read_bytes()) != digest):
                raise COMException(desc="Recycling unavailable", scode=-2147467260)

        def PostDeleteItem(self, flags, item, hr, recycled):
            self.done = 0 <= hr < 0x80000000 and recycled is not None

        def UpdateProgress(self, *args):
            pass
        StartOperations = FinishOperations = ResetTimer = PauseTimer = ResumeTimer = UpdateProgress

    shell.SHQueryRecycleBin(path.anchor)
    op = pythoncom.CoCreateInstance(shell.CLSID_FileOperation, None,
                                    pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IFileOperation)
    # FOFX_RECYCLEONDELETE and a pre-delete veto. Never fall back to unlink.
    op.SetOperationFlags(shellcon.FOF_NO_UI | shellcon.FOF_ALLOWUNDO |
                         shellcon.FOFX_EARLYFAILURE | 0x00080000)
    item = shell.SHCreateItemFromParsingName(str(path), None, shell.IID_IShellItem)
    sink = Sink()
    op.DeleteItem(item, wrap(sink))
    op.PerformOperations()
    require(not op.GetAnyOperationsAborted() and sink.done and not path.exists(),
            "Recycle Bin move not confirmed")
