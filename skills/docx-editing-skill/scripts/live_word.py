import win32gui, win32process, win32com.client as com, pythoncom, ctypes as ct, uuid, psutil
from ctypes import wintypes as wt


def pidof(hwnd):
    return win32process.GetWindowThreadProcessId(hwnd)[1]


def native(hwnd):
    addr = ct.c_void_p()
    iid = (ct.c_ubyte * 16).from_buffer_copy(
        uuid.UUID(str(pythoncom.IID_IDispatch)).bytes_le
    )
    hr = ct.oledll.oleacc.AccessibleObjectFromWindow(
        wt.HWND(hwnd), wt.DWORD(-16), ct.byref(iid), ct.byref(addr)
    )
    try:
        return com.Dispatch(
            pythoncom.ObjectFromAddress(addr.value, pythoncom.IID_IDispatch)
        )
    finally:
        if addr.value:
            table = ct.cast(addr, ct.POINTER(ct.POINTER(ct.c_void_p)))[0]
            ct.WINFUNCTYPE(ct.c_ulong, ct.c_void_p)(table[2])(addr)


def roots():
    result = {}

    def add(h, _):
        if win32gui.GetClassName(h) == "OpusApp":
            result.setdefault(pidof(h), []).append(h)

    win32gui.EnumWindows(add, None)
    return result


def panes(root):
    r = []

    def add(h, _):
        if win32gui.GetClassName(h) == "_WwG":
            r.append(h)

    win32gui.EnumChildWindows(root, add, None)
    return r


import os, sys, time, json, datetime, hashlib, contextlib, shutil, subprocess, threading, traceback, gc
from pathlib import Path
import win32api, win32event, win32job, win32con, win32file, pywintypes
from validate_docx import package_checks

LOCK = r"Global\CodexWordLiveV1"
LOG = None
journal = None
stalled = threading.Event()
deadline = float("inf")
last_event = (time.monotonic(), "preflight")
STARTUP_SECONDS = 60


def progress_limit(phase, live):
    if live:
        return 5
    return STARTUP_SECONDS if phase == "activation" else 20


def startup_phase(event, op):
    return "activation" if event == "before" and op == "DispatchEx" else "preflight"


def log(event, **kw):
    if LOG:
        global journal, last_event
        last_event = (time.monotonic(), startup_phase(event, kw.get("op")))
        if not journal:
            journal = LOG.open("a", encoding="utf8", buffering=1)
        print(
            json.dumps(
                dict(
                    time=datetime.datetime.now().astimezone().isoformat(),
                    event=event,
                    **kw,
                )
            ),
            file=journal,
            flush=True,
        )


def require(cond, why):
    if not cond:
        raise RuntimeError(why)


sequence = 0


def call(op, fun):
    global sequence
    sequence += 1
    entry = sequence
    start = time.monotonic()
    log("before", op=op)
    try:
        result = fun()
    except Exception as exc:
        log("failure", op=op, error=str(exc))
        raise
    if sequence == entry and deadline < float("inf") and time.monotonic() - start > 5:
        stalled.set()
    if op == "DispatchEx":
        elapsed = time.monotonic() - start
        if elapsed > progress_limit("activation", deadline < float("inf")):
            stalled.set()
        log("activation completed", seconds=round(elapsed, 3))
    log("after", op=op)
    return result


@contextlib.contextmanager
def lock():
    h = win32event.CreateMutex(None, False, LOCK)
    try:
        rc = win32event.WaitForSingleObject(h, 0)
        require(rc == 0, "Another run or abandoned Word mutex. Inspect before retry.")
        try:
            yield
        finally:
            win32event.ReleaseMutex(h)
    finally:
        h.Close()


class Trace:
    """Trace dispatch boundaries without recording manuscript text or arguments."""

    def __init__(self, obj, label):
        object.__setattr__(self, "obj", obj)
        object.__setattr__(self, "label", label)

    def __getattr__(self, key):
        name = self.label + "." + key
        return traced(call("get " + name, lambda: getattr(self.obj, key)), name)

    def __setattr__(self, key, value):
        call("set " + self.label + "." + key, lambda: setattr(self.obj, key, value))

    def __call__(self, *args, **kwargs):
        return traced(
            call("invoke " + self.label, lambda: self.obj(*args, **kwargs)),
            self.label + "()",
        )

    def __iter__(self):
        return iter(
            [
                traced(v, self.label + "[]")
                for v in call("list " + self.label, lambda: list(self.obj))
            ]
        )


def traced(v, label):
    return Trace(v, label) if LOG and callable(v) else v


def words():
    return {
        p.pid
        for p in psutil.process_iter(["name"])
        if (p.info["name"] or "").lower() == "winword.exe"
    }


def diagnostics(path):
    # Register exactly one path. No shutdown or restart request.
    rm = ct.WinDLL("rstrtmgr")

    class Info(ct.Structure):
        _fields_ = [
            ("pid", wt.DWORD),
            ("started", wt.FILETIME),
            ("app", wt.WCHAR * 256),
            ("service", wt.WCHAR * 64),
            ("type", wt.DWORD),
            ("status", wt.DWORD),
            ("session", wt.DWORD),
            ("restartable", wt.BOOL),
        ]

    session = wt.DWORD()
    require(
        rm.RmStartSession(ct.byref(session), 0, ct.create_unicode_buffer(33)) == 0,
        "RM start",
    )
    try:
        require(
            rm.RmRegisterResources(
                session, 1, (wt.LPCWSTR * 1)(str(path)), 0, None, 0, None
            )
            == 0,
            "RM register",
        )
        arr = (Info * 128)()
        n = wt.UINT(128)
        require(
            rm.RmGetList(
                session, ct.byref(wt.UINT()), ct.byref(n), arr, ct.byref(wt.DWORD())
            )
            == 0,
            "RM query",
        )
        return [(p.pid, p.app) for p in arr[: n.value]]
    finally:
        rm.RmEndSession(session)


def dialogs():
    out = []
    pids = words()

    def check(h, _):
        if pidof(h) in pids and win32gui.GetClassName(h) in (
            "#32770",
            "bosa_sdm_msword",
            "NUIDialog",
        ):
            out.append((pidof(h), win32gui.GetWindowText(h)))

    win32gui.EnumWindows(check, None)
    return out


def responsive(hwnd):
    # WM_NULL with SMTO_BLOCK | SMTO_ABORTIFHUNG | SMTO_ERRORONEXIT.
    result = ct.c_size_t()
    return bool(
        ct.windll.user32.SendMessageTimeoutW(
            wt.HWND(hwnd), 0, 0, 0, 0x23, 1500, ct.byref(result)
        )
    )


def check_ui(hwnd):
    require(
        win32gui.IsWindow(hwnd), "Word window no longer exists. Check for closure."
    )
    require(
        responsive(hwnd),
        "Word window did not respond. Inspect it before retrying.",
    )
    require(
        win32gui.IsWindowEnabled(hwnd), "Word window disabled, possibly a modal dialog."
    )


def wait_for_word_windows():
    """Only during list. Wait for a newly starting host without issuing COM requests."""
    until = time.monotonic() + 30
    initial = words()
    while initial and initial == words() and not dialogs():
        windows = roots()
        if set(windows) == initial and all(
            any(win32gui.IsWindowVisible(h) and win32gui.IsWindowEnabled(h) for h in handles)
            for handles in windows.values()
        ):
            return
        if time.monotonic() >= until:
            raise RuntimeError("Word windows still starting or hidden. Inspect Word before editing.")
        time.sleep(0.5)


def inventory():
    r = roots()
    pids = words()
    require(set(r) == pids, "Unidentified Word process. Inspect before editing.")
    require(not dialogs(), "Word dialog present")
    entries = []
    for pid, handles in r.items():
        app = None
        for h in handles:
            check_ui(h)
            for pane in panes(h):
                try:
                    win = traced(
                        call("native window " + str(h), lambda: native(pane)), "window"
                    )
                    require(pidof(win.Hwnd) == pid, "Window changed")
                    app = win.Application
                    break
                except OSError:
                    continue
            if app is not None:
                break
        require(app is not None, "Cannot identify Word PID " + str(pid))
        require(not app.ProtectedViewWindows.Count, "Protected View in Word")
        docs = call("enumerate " + str(pid), lambda: list(app.Documents))
        require(docs, "Unidentified empty instance")
        for d in docs:
            hwnd = d.ActiveWindow.Hwnd
            require(pidof(hwnd) == pid, "Document PID changed")
            entries.append((pid, hwnd, d.FullName, d))
    require(pids == words(), "Word process set changed")
    return entries


def norm(p):
    return os.path.normcase(os.path.abspath(p))


class TargetMissing(RuntimeError):
    """The completed Word inventory contains no document at this path."""


def target(path, pid):
    rows = inventory()
    log("inventory", docs=[x[:3] for x in rows])
    hits = [r for r in rows if norm(r[2]) == norm(path)]
    if not hits:
        raise TargetMissing("Target is no longer open at this path. Check for closure or Save As.")
    require(len(hits) == 1, "Ambiguous target: multiple open documents at this path.")
    require(hits[0][0] == pid, "Target is open in a different Word process.")
    return hits[0]


@contextlib.contextmanager
def private():
    # A new empty hidden COM instance only. Never assign an attached application.
    before = words()
    job = win32job.CreateJobObject(None, str(uuid.uuid4()))
    limits = win32job.QueryInformationJobObject(
        job, win32job.JobObjectExtendedLimitInformation
    )
    limits["BasicLimitInformation"]["LimitFlags"] |= (
        win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    )
    win32job.SetInformationJobObject(
        job, win32job.JobObjectExtendedLimitInformation, limits
    )
    app = traced(
        call("DispatchEx", lambda: com.DispatchEx("Word.Application")), "private"
    )
    require(
        not app.Visible and app.Documents.Count == 0, "Private activation ambiguous"
    )
    proc = None
    owned = False
    try:
        app.AutomationSecurity = 3
        app.DisplayAlerts = 0
        blank = call("private blank", lambda: app.Documents.Add(Visible=False))
        pid = pidof(blank.ActiveWindow.Hwnd)
        require(
            pid not in before
            and pid in words()
            and not app.Visible
            and app.Documents.Count == 1,
            "Not new private Word",
        )
        proc = psutil.Process(pid)
        owned = True
        h = win32api.OpenProcess(0x101 | 0x100000, False, pid)
        try:
            win32job.AssignProcessToJobObject(job, h)
        finally:
            h.Close()
        log("private protected", pid=pid)
        blank.Close(0)
        del blank
        guard()
        yield app
    finally:
        try:
            if owned:
                call("private Quit", lambda: app.Quit(0))
                del app
                gc.collect()
                try:
                    proc.wait(12)
                except psutil.TimeoutExpired:
                    log("private exit delayed", pid=proc.pid)
        finally:
            job.Close()
            if proc:
                proc.wait(10)
                log("private exited", pid=proc.pid)


def open_copy(w, path, ro):
    d = call(
        "private open " + path.name,
        lambda: w.Documents.OpenNoRepairDialog(
            str(path), False, ro, False, Visible=False, OpenAndRepair=False
        ),
    )
    require(
        norm(d.FullName) == norm(path) and bool(d.ReadOnly) == ro and not w.Visible,
        "Private open mismatch",
    )
    return d


def check_package(path):
    ok, errors = package_checks(path)
    require(ok, str(errors))


def shared_bytes(src, dst):
    log("snapshot start", name=dst.name)
    h = win32file.CreateFile(
        str(src), win32con.GENERIC_READ, 7, None, win32con.OPEN_EXISTING, 0, None
    )
    try:
        size = win32file.GetFileSize(h)
        require(0 < size <= 128 * 1024**2, "Unexpected size")
        data = win32file.ReadFile(h, size)[1]
        require(len(data) == size, "Incomplete snapshot")
    finally:
        h.Close()
    log("snapshot released", name=dst.name)
    return data


def snapshot(src, dst, retain=True):
    data = shared_bytes(src, dst)
    if retain:
        with dst.open("xb") as f:
            f.write(data)
        check_package(dst)
    return hashlib.sha256(data).hexdigest()


import word_recovery as versions


def backup(path, folder, budget=None):
    budget = budget or versions.LinkBudget(log)
    remaining = budget.remaining
    data = shared_bytes(path, folder / "recovery.docx")
    saved, digest = versions.store(path, data, check_package, budget)
    if budget.remaining < remaining:
        require(snapshot(path, folder / "recheck.docx", retain=False) == digest,
                "Saved target changed while waiting for recovery links. Inspect before editing.")
    log("recovery version", file=str(saved), sha256=digest)
    print("Recovery version:", saved, flush=True)
    return saved, digest


def validate(path):
    with private() as app:
        d = open_copy(app, path, True)
        print(
            f"words={d.Words.Count} comments={d.Comments.Count} revisions={d.Revisions.Count}",
            flush=True,
        )
        d.Close(0)
        del d, app


import word_plan as wp
import word_preview as preview
import word_focus


def focused(d):
    require(
        d.Application.ActiveWindow.Hwnd == d.ActiveWindow.Hwnd
        and norm(d.Application.ActiveDocument.FullName) == norm(d.FullName),
        "Target must be active in its Word instance. The active document or window differs from the target.",
    )


def activate_window(d, path, hwnd, source=None, stamp=None):
    ready(d, path)
    require(d.Windows.Count == 1 and d.ActiveWindow.Hwnd == hwnd, "Ambiguous target window")
    check_ui(hwnd)
    current = d.Application.ActiveWindow.Hwnd
    require(source is None or current == source, "Active Word window changed before activation")
    if current != hwnd:
        if source is None and d.Application.Visible:
            stamp = word_focus.quiet(guard, log)
            ready(d, path)
        check_ui(current)
        require(not dialogs() and d.Application.ActiveWindow.Hwnd == current, "Word state changed")
        window = d.ActiveWindow
        require(window.Hwnd == hwnd, "Changed target window")
        guard()
        word_focus.unchanged(stamp)
        call("activate target window", lambda: window.Activate())
    state(d, path)
    require(d.ActiveWindow.Hwnd == hwnd, "Window changed during activation")


def state(d, path, phase="initial"):
    focused(d)
    ready(d, path, phase)


def ready(d, path, phase="initial"):
    require(
        norm(d.FullName) == norm(path), "Document path changed. No live edits made."
    )
    if not d.Saved:
        reason = {
            "initial": "The target already has unsaved changes at the initial check.",
            "trial": "The private rehearsal copy has unsaved changes.",
            "live": "Word reports new unsaved changes since the initial check, during rehearsal or live preparation.",
        }[phase]
        raise RuntimeError(
            reason + " No live edits made. The helper did not save the open document."
        )
    require(not d.ReadOnly, "Document is read-only. No live edits made.")
    require(d.ProtectionType == -1, "Document is protected. No live edits made.")
    require(
        not d.Application.BackgroundSavingStatus,
        "Word is saving in the background. No live edits made.",
    )
    require(
        not d.Application.UndoRecord.CustomRecordLevel,
        "Another Undo group is open. No live edits made.",
    )


def text(d):
    return call("read body", lambda: d.Content.Text)


def review(d):
    require(
        d.Comments.Count + d.Revisions.Count <= 120, "Review load exceeds live budget"
    )
    return (
        bool(d.TrackRevisions),
        bool(d.TrackFormatting),
        [
            (c.Scope.Start, c.Scope.End, c.Scope.Text, c.Range.Text, c.Author)
            for c in d.Comments
        ],
        [(v.Type, v.Range.Start, v.Range.End, v.Range.Text) for v in d.Revisions],
    )


def signature(d):
    return text(d), review(d), wp.fingerprint(d)


def next_body(body, i, a, b, op, tracking):
    if op == "insertAfter":
        i += len(a)
    if op in ("insertBefore", "insertAfter"):
        return body[:i] + b + body[i:]
    if a == b:
        return body
    return body[:i] + b + (a if tracking else "") + body[i + len(a) :]


def analyze(d, old, edits):
    track, items = wp.parse(edits)
    plans = []
    preview.validate_set(edits)
    for entry, (a, b, specs, op) in zip(preview.rows(edits), items):
        i = preview.index(old, entry)
        pos = wp.chars(old[:i])
        end = pos + wp.chars(a)
        r = d.Range(pos, end)
        require(
            r.Text == a and r.Paragraphs.Count == 1 and not r.Information(12),
            "Range mismatch or table",
        )
        p = r.Paragraphs(1).Range
        marks = p.Bookmarks
        if marks.Count:
            origin = p.Start
            for mark in marks:
                point = mark.Range
                require(not mark.Name.startswith("_") and point.Start == point.End == origin,
                        "Only paragraph-start navigation bookmarks are supported")
        require(
            not any(
                getattr(p, k).Count
                for k in (
                    "Fields",
                    "Hyperlinks",
                    "ContentControls",
                    "InlineShapes",
                    "Footnotes",
                    "Endnotes",
                )
            ),
            "Structured paragraph",
        )
        require(
            not r.Revisions.Count and not r.Comments.Count,
            "Anchor contains review markup",
        )
        for c in d.Comments:
            s = c.Scope
            require(
                s.StoryType != 1 or s.End < pos or s.Start > end,
                "Touches an existing comment",
            )
        for v in d.Revisions:
            s = v.Range
            require(s.End < pos or s.Start > end, "Touches an existing revision")
        require(r.Font.Hidden == 0, "Hidden or mixed hidden target. Stop.")
        fmt = style(r)
        if a != b:
            require(
                9999999 not in fmt and "" not in fmt and None not in fmt,
                "Mixed formatting replacement",
            )
        plans.append((i, pos, end, a, b, fmt, op, specs))
    plans.sort(key=lambda t: t[0], reverse=True)
    expected = old
    last = len(old)
    tracking = bool(d.TrackRevisions) or track is True
    for i, _, _, a, b, _, op, specs in plans:
        require(i + len(a) <= last, "Overlapping edits")
        expected = next_body(expected, i, a, b, op, tracking)
        if tracking and any(
            {"highlight", "italic", "strike"}.intersection(s) for _, _, s in specs
        ):
            require(
                d.TrackFormatting,
                "Word formatting tracking disabled. Restore it manually or use a copy.",
            )
        last = i
    return plans, expected, tracking


def style(r):
    f = r.Font
    return (
        f.Name,
        f.Size,
        f.Bold,
        f.Italic,
        f.Underline,
        f.StrikeThrough,
        f.Color,
        r.HighlightColorIndex,
        f.Subscript,
        f.Superscript,
        r.Style.NameLocal,
    )


def guard():
    if time.monotonic() > deadline:
        stalled.set()
    require(
        not stalled.is_set(), "Slow call or elapsed budget. Stop before next write."
    )


def mutate(op, fn):
    guard()
    return call(op, fn)


def change(d, r, pos, b, specs, mutate):
    for offset, length, spec in specs:
        t = d.Range(pos + offset, pos + offset + length)
        require(t.Text == spec["text"], "Span mismatch")
        if "italic" in spec:
            val = -int(spec["italic"])
            mutate("italic", lambda: setattr(t.Font, "Italic", val))
            require(t.Font.Italic == val, "Italic mismatch")
        if "strike" in spec:
            val = -int(spec["strike"])
            require(t.Font.DoubleStrikeThrough == 0, "Double strikethrough unsupported")
            mutate("strike", lambda: setattr(t.Font, "StrikeThrough", val))
            require(t.Font.StrikeThrough == val and t.Font.DoubleStrikeThrough == 0,
                    "Strikethrough mismatch")
        if "highlight" in spec:
            val = wp.COLORS[spec["highlight"]]
            mutate("highlight", lambda: setattr(t, "HighlightColorIndex", val))
            require(t.HighlightColorIndex == val, "Highlight mismatch")
        if "comment" in spec:
            c = mutate(
                "native comment",
                lambda: d.Comments.Add(getattr(t, "obj", t), spec["comment"]),
            )
            require(
                c.Range.Text == spec["comment"]
                and c.Scope.Text == spec["text"]
                and c.Scope.Start == pos + offset,
                "Comment mismatch",
            )


class SaveWatch:
    """Observe metadata only. Never hold a read handle across a Word operation."""

    def __init__(self, path):
        self.path = path
        self.last = self.stamp()
        self.count = 0
        self.saving = False

    def stamp(self):
        st = self.path.stat()
        return st.st_ino, st.st_size, st.st_mtime_ns

    def poll(self, stage, d):
        try:
            now = self.stamp()
        except OSError:
            log("disk status unavailable", stage=stage)
            if stage == "before helper Save":
                raise RuntimeError("Cannot verify target on disk before Save.")
            return
        if now != self.last:
            self.last = now
            self.count += 1
            saved = bool(d.Saved)
            log("intermediate disk change", stage=stage, saved=saved, stamp=now)
            print(
                "Warning: file changed on disk during editing. An intermediate version may have been saved.",
                flush=True,
            )
            require(
                saved,
                "Disk changed while Word reports unsaved work. Inspect both versions before continuing.",
            )


def apply(
    d, path, edits, reference=None, group=True, session=None, watch=None, receipt=None,
    focus=None,
):
    global deadline
    check = ready if focus else state
    call("state", lambda: check(d, path, "live" if session else "trial"))
    before = signature(d)
    old, info, _ = before
    if not session:
        require(before[2][1] == wp.saved_bookmarks(path), "Word opened different bookmarks")
    plans, expected, tracking = call(
        "anchors and formatting", lambda: analyze(d, old, edits)
    )
    if receipt is not None:
        for entry, preview_row in zip(
            preview.rows(edits), receipt["changes"], strict=True
        ):
            i = preview.index(old, entry)
            j = i + len(entry["old"])
            left, right = preview_row["left"], preview_row["right"]
            require(
                old[:i].endswith(left) and old[j:].startswith(right),
                "Word text around anchor differs from preview. Review the intended location.",
            )
    if reference is not None:
        require(reference[:2] == (before, plans), "Live and trial baseline differ")
    if focus:
        focus.enter(sys.modules[__name__], d, path)
    u = d.Application.UndoRecord
    call("last state", lambda: state(d, path, "live" if session else "trial"))
    require(
        signature(d) == before,
        "Document content or review state changed before editing. No live edits made.",
    )
    require(not dialogs(), "Word dialog appeared before editing. No live edits made.")
    require(
        d.Saved, "Unsaved changes appeared just before editing. No live edits made."
    )
    guard()
    focused(d)
    if session:
        recovery, pid = session
        target_hwnd = d.ActiveWindow.Hwnd
        check_ui(target_hwnd)
        verify_holders(path, pid)
        if watch:
            require(
                watch.stamp() == watch.last,
                "Disk changed during live preparation. No live edits made.",
            )
        if focus:
            word_focus.unchanged(focus.stamp)
        recovery.record("pending")
    if group:
        mutate("start undo", lambda: u.StartCustomRecord("Codex approved edits"))

    def intact():
        if session:
            check_ui(target_hwnd)
        focused(d)
        require(
            not group or u.CustomRecordLevel == 1, "Word lost the Undo group. Stop."
        )

    current = old
    completed = 0

    def checkpoint(stage):
        intact()
        if watch:
            watch.poll(stage, d)
        if text(d) != current:
            log("unexpected body", stage=stage, completed=completed)
            raise RuntimeError(
                f"Unexpected main text {stage}. Operations completed: {completed}. Stopped before Save."
            )
        if session:
            focused(d)

    def write(op, fn, updated=None):
        nonlocal current, completed
        checkpoint("before " + op)
        result = mutate(op, fn)
        completed += 1
        if updated is not None:
            current = updated
        checkpoint("after " + op)
        return result

    temporary = tracking and not info[0]
    try:
        intact()
        try:
            if temporary:
                write("enable tracking", lambda: setattr(d, "TrackRevisions", True))
            for i, pos, end, a, b, fmt, op, specs in plans:
                require(
                    bool(d.TrackRevisions) == tracking
                    and norm(d.FullName) == norm(path),
                    "Tracking or path changed",
                )
                r = call("range " + str(pos), lambda: d.Range(pos, end))
                require(r.Text == a and style(r) == fmt, "Anchor changed")
                updated = next_body(current, i, a, b, op, tracking)
                if op == "delete":
                    write("delete", lambda: setattr(r, "Text", ""), updated)
                    continue
                if op in ("insertBefore", "insertAfter"):
                    at = pos if op == "insertBefore" else end
                    insert = d.Range(at, at)
                    write(op, lambda: setattr(insert, "Text", b), updated)
                    require(insert.Text == b, "Insertion mismatch")
                    continue
                if a != b:
                    write("write " + str(pos), lambda: setattr(r, "Text", b), updated)
                    require(
                        r.Text == b and style(r) == fmt, "Changed formatting or text"
                    )
                change(d, r, pos, b, specs, write)
        finally:
            if temporary:
                call("restore tracking", lambda: setattr(d, "TrackRevisions", False))
        intact()
    finally:
        if group and u.CustomRecordLevel == 1:
            call("end undo", lambda: u.EndCustomRecord())
    after = signature(d)
    require(before[2][1] == after[2][1], "Bookmark changed. Stop before Save.")
    require(
        after[0] == expected,
        (
            "Text differs from the planned result after live edits. The helper stopped before Save. "
            "Inspect the open document. Typing and automated edits may share an Undo group."
            if session
            else "Private rehearsal text differs from the plan. No live edits made."
        ),
    )
    require(after[1][:2] == info[:2], "Tracking setting changed")
    count = sum("comment" in span for *_, specs in plans for _, _, span in specs)
    require(len(after[1][2]) == len(info[2]) + count, "Comment count changed")
    from collections import Counter

    for kind in (1, 2):
        prior = Counter(v[3] for v in info[3] if v[0] == kind)
        if tracking:
            for _, _, _, a, b, _, op, _ in plans:
                if (
                    (op == "standard" and a != b)
                    or (kind == 1 and op.startswith("insert"))
                    or (kind == 2 and op == "delete")
                ):
                    prior[b if kind == 1 else a] += 1
        require(
            Counter(v[3] for v in after[1][3] if v[0] == kind) == prior,
            "Tracked revision text differs from requested boundary",
        )
    if not tracking:
        require(len(after[1][3]) == len(info[3]), "Unexpected revision count")
    if reference is not None:
        require(after == reference[2], "Unexpected markup, no Save")
    require(
        norm(d.FullName) == norm(path)
        and not d.ReadOnly
        and not dialogs()
        and text(d) == expected
        and bool(d.TrackRevisions) == info[0],
        "Changed before Save",
    )
    focused(d)
    if session:
        check_ui(target_hwnd)
        verify_holders(path, pid)
        require(signature(d) == after, "Changed just before Save")
    if watch:
        watch.poll("before helper Save", d)
        watch.saving = True
    mutate("Save", lambda: d.Save())
    require(
        norm(d.FullName) == norm(path) and d.Saved and text(d) == expected,
        "Save incomplete",
    )
    deadline = float("inf")
    return before, plans, after


# A missed return from a live write must also block a fresh client after process death.
class Recovery:
    def __init__(self, path, folder):
        self.path = path
        self.folder = folder
        self.file = (
            Path(os.environ["LOCALAPPDATA"])
            / "CodexWordLive"
            / (hashlib.sha256(norm(path).encode()).hexdigest() + ".json")
        )

    def pending(self):
        if not self.file.exists():
            return None
        record = json.loads(self.file.read_text(encoding="utf8"))
        return record if record["state"] == "pending" else None

    def check(self):
        prior = self.pending()
        require(
            not prior,
            "Unresolved live write. Inspect the document and journal first: "
            + str(prior),
        )

    def record(self, state):
        self.file.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.file.with_suffix("." + uuid.uuid4().hex)
        with tmp.open("x", encoding="utf8") as fp:
            json.dump(
                dict(state=state, run=self.folder.name, folder=str(self.folder)), fp
            )
            fp.flush()
            os.fsync(fp.fileno())
        os.replace(tmp, self.file)

    def acknowledge(self, run):
        rec = self.pending()
        require(
            rec and run and rec["run"] == run,
            "Specify the exact pending run after manual review",
        )
        self.folder = Path(rec["folder"])
        self.record("reviewed")
        print("Recorded review. No document was changed or retried.")


def verify_holders(path, pid):
    holders = diagnostics(path)
    log("path holders", holders=holders)
    require(
        all(p == pid for p, _ in holders),
        "Additional application using target. Inspect path holders.",
    )


def process(path, pid, edits, folder, commit, receipt, raw, temporary_focus=False):
    require(
        not str(path).startswith("\\\\\\\\")
        and path.suffix.lower() == ".docx"
        and path.is_file()
        and not path.is_symlink(),
        "Local DOCX required",
    )
    wp.parse(edits)
    require(pid and pid > 0, "Need explicit PID")
    recovery = Recovery(path, folder)
    recovery.check()
    trial = folder / "trial.docx"
    owner = psutil.Process(pid)
    require(pid in words(), "Expected running Word PID")
    first = target(path, pid)
    check = ready if temporary_focus or not commit else state
    call("initial state", lambda doc=first[3]: check(doc, path))
    hwnd = first[1]
    focus = word_focus.TemporaryFocus(first[3], hwnd) if temporary_focus else None
    del first
    gc.collect()

    def ownership():
        holders = diagnostics(path)
        log("path holders", holders=holders)
        require(
            all(p == pid for p, _ in holders),
            "Additional application using target. Inspect path holders.",
        )

    ownership()
    budget = versions.LinkBudget(log)
    original, digest = backup(path, folder, budget)
    preview.verify(receipt, path, raw, original, digest)
    with original.open("rb") as src, trial.open("xb") as dst:
        shutil.copyfileobj(src, dst)
    versions.verify(trial, digest)
    with private() as app:
        d = open_copy(app, trial, False)
        reference = apply(d, trial, edits, receipt=receipt)
        require(
            d.Undo(1) and signature(d) == reference[0],
            "Private Undo did not restore trial. Do not edit live.",
        )
        call("trial close", lambda doc=d: doc.Close(0))
        check_package(trial)
        require(wp.saved_bookmarks(trial) == reference[0][2][1],
                "Saved trial lost or moved a bookmark. No live edits made.")
        d = open_copy(app, trial, True)
        require(signature(d) == reference[2], "Reopened trial differs")
        call("trial reclose", lambda doc=d: doc.Close(0))
        del d, app
    trial_hash = versions.sha(trial.read_bytes())
    versions.verify_version(path, original, digest, budget)
    if not commit:
        print("trial verified, no live writes. Separate trial retained for inspection.")
        return
    ownership()
    watch = SaveWatch(path)
    require(
        digest == snapshot(path, folder / "recheck.docx", retain=False),
        "Disk changed during trial",
    )
    require(owner.is_running(), "PID expired")
    row = target(path, pid)
    require(row[1] == hwnd, "Document window changed")
    global deadline
    deadline = time.monotonic() + 30
    log("live begin", pid=pid, hwnd=hwnd)
    try:
        apply(
            row[3],
            path,
            edits,
            reference,
            session=(recovery, pid),
            watch=watch,
            receipt=receipt,
            focus=focus,
        )
    except Exception as exc:
        if recovery.pending():
            warning = (
                "Leave affected documents open. Manual typing may share the automated Undo group. "
                "Copy any new typing somewhere safe before Undo. Inspect both documents if focus switched. "
                "Do not retry or save automatically."
            )
            try:
                changed = watch.stamp() != watch.last
            except OSError:
                changed = True
            if changed or watch.count or watch.saving:
                warning += " Disk may already contain partial or final changes. Compare a fresh snapshot with the recovery version in events.jsonl before recovery."
            log("recovery warning", reason=str(exc), advice=warning)
            raise RuntimeError(f"{exc} {warning}") from exc
        raise
    log("live end", intermediate_disk_changes=watch.count)
    from io import BytesIO
    result = folder / "saved.docx"
    data = shared_bytes(path, result)
    try:
        check_package(BytesIO(data))
        require(
            wp.package(trial) == wp.package(BytesIO(data)),
            "Saved package differs from trial. Inspect manually.",
        )
        versions.verify(trial, trial_hash)
        versions.verify_version(path, original, digest, budget)
        final_hash = versions.sha(data)
        require(snapshot(path, result, retain=False) == final_hash, "Changed during verification")
        log("saved verified", sha256=final_hash, source=str(original))
        recovery.record("verified")
    except BaseException:
        with result.open("xb") as output:
            output.write(data)
        raise
    print(f"{len(reference[1])} applied, 0 missing. Saved copy verified.")
    if focus:
        focus.restore(sys.modules[__name__], row[3], path)
    del row, focus
    gc.collect()

    def witness():
        versions.verify_version(path, original, digest, budget)
        require(snapshot(path, result, retain=False) == final_hash, "Saved file changed")
    versions.recycle_duplicate(trial, trial_hash, witness, log)


def monitor(path, stop):
    last = notified = None
    while not stop.wait(2):
        try:
            observed = last_event
            stamp, phase = observed
            elapsed = time.monotonic() - stamp
            if phase == "activation" and elapsed >= 20 and stamp != notified:
                notified = stamp
                print("Waiting for private Word startup. No live edits. Do not start another writer.", file=sys.stderr, flush=True)
            limit = progress_limit(phase, deadline < float("inf"))
            if stamp != last and elapsed > limit and last_event is observed:
                stalled.set()
                last = stamp
                report = {
                    "time": time.time(),
                    "phase": phase, "elapsed": elapsed, "limit": limit,
                    "pids": sorted(words()),
                    "dialogs": dialogs(),
                    "windows": [
                        (p, h, responsive(h)) for p, hs in roots().items() for h in hs
                    ],
                    "last": LOG.read_text(encoding="utf8").splitlines()[-1],
                }
                out = LOG.with_name("stall.json")
                out.write_text(json.dumps(report), encoding="utf8")
                if path:
                    report["holders"] = diagnostics(path)
                    out.write_text(json.dumps(report), encoding="utf8")
                print(
                    "Slow operation. Inspect",
                    out,
                    "Do not start a second writer.",
                    file=sys.stderr,
                    flush=True,
                )
        except Exception as exc:
            print("Monitor:", exc, file=sys.stderr)


def main():
    global LOG
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument(
        "mode",
        choices=[
            "preview",
            "check",
            "list",
            "activate",
            "acknowledge",
            "snapshot",
            "trial",
            "apply",
            "validate",
        ],
    )
    ap.add_argument("--docx", type=Path)
    ap.add_argument("--pid", type=int)
    ap.add_argument("--edits", type=Path)
    ap.add_argument("--workdir", type=Path)
    ap.add_argument("--snapshot", type=Path)
    ap.add_argument("--preview", type=Path)
    ap.add_argument("--out", type=Path)
    ap.add_argument("--reviewed-run")
    ap.add_argument("--for-edit", action="store_true", help="Reuse a project recovery snapshot for an authorized live edit")
    ap.add_argument("--temporary-focus", action="store_true",
                    help="Authorized apply only: switch after rehearsal, then restore if safe")
    args = ap.parse_args()
    require(not args.temporary_focus or args.mode == "apply",
            "--temporary-focus is only valid for apply")
    if args.mode in ("check", "preview", "trial", "apply"):
        require(args.edits, "Use --edits with a JSON plan")
        raw = args.edits.read_bytes()
        edits = preview.load(raw)
        track, items = wp.parse(edits)
        preview.validate_set(edits)
    if args.mode == "preview" or (args.mode == "check" and args.snapshot):
        require(args.snapshot, "Use --snapshot with the original snapshot.docx")
        result = preview.build(args.snapshot, raw)
        output = json.dumps(result, indent=2, ensure_ascii=False)
        if args.out:
            with args.out.open("x", encoding="utf-8") as fh:
                fh.write(output)
        print(json.dumps(result, indent=2, ensure_ascii=True))
        return
    if args.mode in ("apply", "trial"):
        require(
            args.preview,
            "Missing reviewed --preview. Use snapshot, then preview --snapshot ... --edits ... --out ...",
        )
        receipt = preview.load(args.preview.read_bytes())
        require(
            isinstance(receipt, dict)
            and receipt.get("plan_sha256") == preview.digest(raw),
            "Plan changed after preview. Inspect a fresh preview.",
        )
    if args.mode == "check":
        require(args.edits, "Use --edits with a JSON plan")
        writes = sum(
            int(a != b or op != "standard")
            + sum(len(wp.FIELDS.intersection(spec)) for _, _, spec in specs)
            for a, b, specs, op in items
        )
        print(
            f"Schema only. {len(items)} anchors, {writes} content actions, track={track}. No document opened."
        )
        return
    with lock():
        if args.mode == "list":
            wait_for_word_windows()
            for pid, h, name, d in inventory():
                active = d.Application.ActiveWindow.Hwnd == h
                print(
                    pid,
                    h,
                    name,
                    "active",
                    active,
                    "saved",
                    d.Saved,
                    "readOnly",
                    d.ReadOnly,
                    "tracking",
                    d.TrackRevisions,
                )
            return
        require(
            args.docx and args.docx.is_absolute() and args.docx.is_file(),
            "Provide an existing absolute path",
        )
        path = args.docx.absolute()
        if args.mode == "acknowledge":
            Recovery(path, None).acknowledge(args.reviewed_run)
            return
        folder = (args.workdir or path.parent / "Word runs") / uuid.uuid4().hex
        folder.mkdir(parents=True, exist_ok=False)
        LOG = folder / "events.jsonl"
        log("start", mode=args.mode, path=str(path))
        print("log", LOG, flush=True)
        stop = threading.Event()
        threading.Thread(target=monitor, args=(path, stop), daemon=True).start()
        try:
            if args.mode == "snapshot":
                if args.for_edit:
                    saved, digest = backup(path, folder)
                else:
                    saved = folder / "snapshot.docx"
                    digest = snapshot(path, saved)
                require(
                    digest == snapshot(path, folder / "recheck.docx", retain=False),
                    "Unstable saved copy",
                )
                if not args.for_edit:
                    preview.bind(saved, path, digest)
                print("Saved disk text only. Unsaved changes are excluded.", saved)
            elif args.mode == "activate":
                require(args.pid and args.pid > 0 and path.suffix.lower() == ".docx"
                        and not path.is_symlink() and not str(path).startswith(chr(92)*2),
                        "Use a local DOCX and explicit Word PID")
                Recovery(path, folder).check()
                _, hwnd, _, doc = target(path, args.pid)
                activate_window(doc, path, hwnd)
                print("Verified active target. No edits or save.", hwnd, path)
            elif args.mode == "validate":
                copy = folder / "open-test.docx"
                snapshot(path, copy)
                validate(copy)
            else:
                process(
                    path, args.pid, edits, folder, args.mode == "apply", receipt, raw,
                    temporary_focus=args.temporary_focus,
                )
            log("done")
        except BaseException as e:
            log("stopped", error=str(e))
            raise
        finally:
            stop.set()
            if journal:
                journal.close()


if __name__ == "__main__":
    main()
