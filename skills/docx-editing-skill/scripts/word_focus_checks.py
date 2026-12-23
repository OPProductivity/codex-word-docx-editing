"""Deterministic activity checks and optional isolated Word interference tests."""

import argparse
from pathlib import Path
import tempfile
from unittest.mock import patch, Mock

import live_word as lw
import word_focus as wf
from word_focus_tests import fixture, sample


def refused(fn, message):
    try:
        fn()
    except RuntimeError as err:
        lw.require(message in str(err), f"{message}: unexpected error {err}")
    else:
        raise AssertionError("Expected refusal: " + message)


def activity():
    # Simulate clock, input timestamps and foreground changes, never keystrokes.
    def run(ticks, windows, timeout=1.0):
        with patch.object(wf, "time") as clock, patch.object(wf, "foreground", side_effect=windows), \
                patch.object(wf, "input_tick", side_effect=ticks):
            clock.monotonic.side_effect = [0, 0] + [i/10 for i in range(20)]
            return wf.quiet(lambda: None, lambda _: None, timeout, .25)
    lw.require(run([1]*20, [23]*20) == (23, 1), "Quiet input")
    lw.require(run([1, 2, 3, 5]+[5]*20, [23]*20) == (23, 5), "Delayed input")
    lw.require(run([0xffffffff, 7]+[7]*20, [23]*20) == (23, 7), "Tick wrap")
    refused(lambda: run(range(30), [23]*20), "Deferred")
    refused(lambda: run([0]*20, [23, 23, 99]), "Foreground changed")
    with patch.object(wf, "foreground", return_value=23), \
            patch.object(wf, "input_tick", return_value=6):
        wf.unchanged((23, 6))
        refused(lambda: wf.unchanged((23, 5)), "Input")
        refused(lambda: wf.unchanged((94, 6)), "focus")
    with patch.object(wf.win32gui, "GetForegroundWindow", return_value=0):
        refused(wf.foreground, "unavailable")
    lw.require(isinstance(wf.input_tick(), int), "Windows input timer")
    print("PASS activity reset, idle, timeout, tick wrap, late input, focus loss and Windows timer")


def activity_with_word(target, path, reader):
    # Exercise the visible-window decisions against real hidden Word documents.
    # Only visibility and desktop events are simulated. No desktop input is sent.
    class App:
        Visible = True

        def __getattr__(self, key):
            return getattr(target.Application, key)

    class WindowTarget:
        Application = App()

        def __getattr__(self, key):
            return getattr(target, key)

    doc = WindowTarget()
    hwnd = target.ActiveWindow.Hwnd
    source = reader.ActiveWindow.Hwnd
    focus = wf.TemporaryFocus(doc, hwnd)
    with patch.object(wf, "foreground", return_value=source), \
            patch.object(wf, "input_tick", side_effect=range(200)), \
            patch.object(wf, "time") as clock:
        clock.monotonic.side_effect = [i/10 for i in range(120)]
        refused(lambda: focus.enter(lw, doc, path), "Deferred")
        lw.focused(reader)
    focus = wf.TemporaryFocus(doc, hwnd)
    with patch.object(wf, "foreground", side_effect=lambda: doc.Application.ActiveWindow.Hwnd), \
            patch.object(wf, "input_tick", side_effect=[11, 12, 13] + [14]*100):
        focus.enter(lw, doc, path)
        lw.focused(target)
        lw.require(focus.stamp == (hwnd, 14), "Input or focus stamp mismatch")
        focus.restore(lw, doc, path)
        lw.focused(reader)
    print("PASS simulated typing prevents activation, pause permits switch and return")


def interrupt_live(target, path, reader):
    # Switch after the first real write in a private host, without saving.
    reader.Activate()
    focus = wf.TemporaryFocus(target, target.ActiveWindow.Hwnd)
    pending = Mock()
    old = lw.versions.sha(path.read_bytes())
    original = lw.mutate
    changes = []

    def switch(op, fn):
        result = original(op, fn)
        if op.startswith("write "):
            changes.append(op)
            reader.Activate()
        return result

    edits = [{"old": "disposable", "new": "ignored", "context": "A disposable sample"},
             {"old": "sample", "new": "item", "context": "disposable sample for testing."}]
    with patch.object(lw, "mutate", side_effect=switch):
        refused(lambda: lw.apply(target, path, edits, focus=focus,
                                 session=(pending, lw.pidof(target.ActiveWindow.Hwnd))),
                "must be active")
    pending.record.assert_called_once_with("pending")
    lw.focused(reader)
    lw.require(len(changes) == 1 and not target.Saved
               and lw.text(target).startswith("A disposable item for testing.")
               and target.Application.UndoRecord.CustomRecordLevel == 0
               and old == lw.versions.sha(path.read_bytes()), "Unsafe interruption")
    print("PASS focus lost after write one, no second edit, no save, Undo group closed")


def guarded_switches(work, seeds):
    files = [work / f"guard-{i}.docx" for i in range(4)]
    for i, path in enumerate(files):
        fixture(path, seeds[i % len(seeds)] if seeds else None)
    other = work / "separate" / files[0].name
    other.parent.mkdir()
    fixture(other, None)
    with lw.lock(), lw.private() as word, lw.private() as independent:
        docs = [lw.open_copy(word, path, False) for path in files]
        neighbor = lw.open_copy(independent, other, False)
        initial = sample(neighbor, other)
        target, reader, third, fourth = docs
        reader.Activate()
        reader.Range(0, 0).InsertBefore("An unsaved note. ")
        reader.Range(1, 6).Select()
        saved = sample(target, files[0])
        untouched = sample(reader, files[1])
        hwnd = target.ActiveWindow.Hwnd
        pid = lw.pidof(hwnd)
        lw.require(lw.target(files[0], pid)[1] == hwnd, "Duplicate filename confusion")
        refused(lambda: lw.target(other, pid), "different Word process")
        refused(lambda: lw.state(target, files[0]), "must be active")
        refused(lambda: lw.ready(reader, files[1]), "unsaved")
        activity_with_word(target, files[0], reader)
        focus = wf.TemporaryFocus(target, hwnd)
        third.Activate()
        refused(lambda: focus.enter(lw, target, files[0]), "changed during preparation")
        lw.focused(third)
        reader.Activate()
        focus = wf.TemporaryFocus(target, hwnd)
        fourth.Close(0)
        current = word.ActiveWindow.Hwnd
        if current != focus.source:
            refused(lambda: focus.enter(lw, target, files[0]), "changed during preparation")
            lw.require(word.ActiveWindow.Hwnd == current, "Overrode Word after close")
            print("PASS closing a sibling changed Word focus and stopped the switch")
            reader.Activate()
            focus = wf.TemporaryFocus(target, hwnd)
        else:
            print("PASS closing a sibling left the reader active")
        focus.enter(lw, target, files[0])
        lw.focused(target)
        third.Activate()
        focus.restore(lw, target, files[0])
        lw.focused(third)
        reader.Activate()
        focus = wf.TemporaryFocus(target, hwnd)
        focus.enter(lw, target, files[0])
        focus.stamp = (17, 1)
        with patch.object(wf, "foreground", return_value=17), patch.object(wf, "input_tick", return_value=2):
            focus.restore(lw, target, files[0])
        lw.focused(target)
        lw.require(sample(reader, files[1]) == untouched, "Unsaved reader changed")
        reader.Activate()
        lw.require((word.ActiveWindow.Selection.Start, word.ActiveWindow.Selection.End) == (1, 6),
                   "Selection lost")
        third.Activate()
        focus = wf.TemporaryFocus(target, hwnd)
        focus.enter(lw, target, files[0])
        third.Close(0)
        current = word.ActiveWindow.Hwnd
        focus.restore(lw, target, files[0])
        lw.require(word.ActiveWindow.Hwnd == current, "Stale window reactivated")
        target.Activate()
        lw.focused(target)
        focus = wf.TemporaryFocus(target, hwnd)
        focus.enter(lw, target, files[0])
        lw.require(not focus.switched, "Unnecessary switch")
        lw.require(sample(target, files[0]) == saved, "Target changed")
        lw.require(sample(neighbor, other) == initial, "Other instance changed")
        lw.focused(neighbor)
        interrupt_live(target, files[0], reader)
        lw.require(sample(reader, files[1]) == untouched, "Interrupted reader changed")
        print("PASS two hosts, same name, unsaved reader, selection, closed sibling, "
              "changed focus, late activity, missing reader and active target")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--word", action="store_true")
    parser.add_argument("--fixtures", type=Path, nargs="+", default=[])
    args = parser.parse_args()
    activity()
    if args.word:
        with tempfile.TemporaryDirectory(prefix="word-guard-") as tmp:
            guarded_switches(Path(tmp), args.fixtures)
