"""Temporary Word window selection. Never sample key values or inject input."""

import ctypes as ct
from ctypes import wintypes as wt
import time

import win32gui


class LastInput(ct.Structure):
    _fields_ = [("cbSize", wt.UINT), ("dwTime", wt.DWORD)]


def input_tick():
    event = LastInput(ct.sizeof(LastInput), 0)
    if not ct.windll.user32.GetLastInputInfo(ct.byref(event)):
        raise ct.WinError()
    return event.dwTime


def foreground():
    hwnd = win32gui.GetForegroundWindow()
    if not hwnd:
        raise RuntimeError("Foreground window unavailable. Do not switch Word windows.")
    return hwnd


def quiet(guard, log, timeout=6.0, pause=1.2):
    """Bounded wait outside Undo. No Word requests, typing capture or replay."""
    end = time.monotonic() + timeout
    window = foreground()
    tick = input_tick()
    start = time.monotonic()
    # Observe a full interval. No dependence on ordering or wraparound of DWORDs.
    while True:
        guard()
        if foreground() != window:
            raise RuntimeError("Foreground changed while waiting. No activation.")
        new = input_tick()
        now = time.monotonic()
        if new != tick:
            start, tick = now, new
            log("activity deferred activation")
        if now >= end:
            raise RuntimeError("User activity. Deferred without switching or editing. No queued retry.")
        if now - start >= pause:
            return window, tick
        time.sleep(0.10)


def unchanged(stamp):
    if stamp is not None and (foreground(), input_tick()) != stamp:
        raise RuntimeError("Input or focus changed. Do not switch Word windows.")


class TemporaryFocus:
    """Hold only the original window in the target instance. Never search by title."""

    def __init__(self, doc, hwnd):
        self.target = hwnd
        self.previous = doc.Application.ActiveWindow
        self.source = self.previous.Hwnd
        self.switched = False
        self.stamp = None

    def check_source(self, doc):
        if (doc.Application.ActiveWindow.Hwnd != self.source
                or self.previous.Hwnd != self.source
                or doc.ActiveWindow.Hwnd != self.target):
            raise RuntimeError("Word window changed during preparation. No activation.")

    def enter(self, lw, doc, path):
        self.check_source(doc)
        if self.source == self.target:
            lw.focused(doc)
            return
        lw.check_ui(self.source)
        lw.require(lw.pidof(self.source) == lw.pidof(self.target), "Different Word instance")
        # Hidden private hosts do not take desktop input.
        visible = bool(doc.Application.Visible)
        stamp = quiet(lw.guard, lw.log) if visible else None
        self.check_source(doc)
        lw.activate_window(doc, path, self.target, self.source, stamp)
        self.switched = True
        if visible:
            now = foreground()
            lw.require(now in (stamp[0], self.target), "User changed foreground during activation.")
            self.stamp = (now, stamp[1])
            unchanged(self.stamp)
        lw.log("temporary activation verified")

    def restore(self, lw, doc, path):
        """A focus issue after verification is never an edit failure or a reason to retry."""
        if not self.switched:
            return
        try:
            lw.guard()
            unchanged(self.stamp)
            lw.check_ui(self.source)
            lw.check_ui(self.target)
            lw.require(not lw.dialogs(), "Word dialog present")
            lw.state(doc, path)
            lw.require(doc.ActiveWindow.Hwnd == self.target
                       and self.previous.Hwnd == self.source
                       and lw.pidof(self.source) == lw.pidof(self.target),
                       "Previous window unavailable")
            lw.focused(doc)
            lw.guard()
            unchanged(self.stamp)
            lw.call("restore previous Word window", lambda: self.previous.Activate())
            lw.require(doc.Application.ActiveWindow.Hwnd == self.source,
                       "Word did not confirm the previous window")
        except Exception as exc:
            lw.log("restore unconfirmed", reason=str(exc))
            print("Edit verified. Previous Word window not restored or unconfirmed:", exc)
            return
        lw.log("previous Word window restored")
        print("Previous Word window restored.")
