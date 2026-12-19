"""Private, per-document recovery versions. No scanning or pruning of older runs."""
from datetime import datetime
import hashlib
import json
import os
from pathlib import Path
import stat
from word_access import exclusive_digest
from word_preview import norm, bind


def require(ok, message):
    if not ok:
        raise RuntimeError(message)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def plain(path):
    info = path.lstat()
    require(not info.st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT
            and norm(path.resolve(strict=True)) == norm(path), "Linked recovery path")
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


def find(path, expected):
    require(len(expected) == 64 and all(c in "0123456789abcdef" for c in expected),
            "Invalid version identifier")
    for folder in root(path).glob("*-" + expected[:16]):
        plain(folder)
        file = folder / "snapshot.docx"
        info = folder / "source.json"
        if not info.is_file():
            continue  # interrupted creation, never modify it
        plain(info)
        meta = json.loads(info.read_text(encoding="utf8"))
        if meta == {"source": norm(path), "sha256": expected}:
            verify(file, expected)
            return file


def store(path, data, check):
    digest = sha(data)
    saved = find(path, digest)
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
        verify(saved, digest)
        bind(saved, path, digest)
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
