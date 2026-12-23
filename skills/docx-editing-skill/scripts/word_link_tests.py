"""Temporary link tests. All links point only to disposable test files."""
import argparse
import json
import os
from pathlib import Path
import tempfile
import threading
import time
from unittest.mock import patch

import live_word as lw
import word_focus_tests as focus_tests
import word_recovery as v


def reject(fn, reason):
    try:
        fn()
    except (OSError, RuntimeError, ValueError) as err:
        lw.require(reason in str(err), f"Unexpected error {err}")
        return str(err)
    raise AssertionError("Expected refusal: " + reason)


def live_test(folder, seeds, count, duration):
    command = focus_tests.cli

    def simulate_sync(mode, *args):
        if mode != "apply":
            return command(mode, *args)
        snap, = folder.rglob("snapshot.docx")
        audit = Path(args[args.index("--workdir") + 1])
        files = [snap.with_name("source.json"), snap]
        aliases = [folder / f"temporary-{n}" for n in range(2)]
        for actual, alias in zip(files, aliases):
            os.link(actual, alias)
        errors = []

        def release():
            try:
                end = time.monotonic() + 25
                while time.monotonic() < end:
                    if any(b'"event": "recovery links waiting"' in f.read_bytes()
                           for f in audit.glob("*/events.jsonl")):
                        break
                    time.sleep(.025)
                else:
                    raise RuntimeError("Wait never started")
                time.sleep(duration)
                for actual, alias in zip(files, aliases):
                    lw.require(alias.samefile(actual), "Unexpected test link")
                    alias.unlink()  # only this disposable alias in TemporaryDirectory
            except Exception as exc:
                errors.append(exc)

        thread = threading.Thread(target=release)
        thread.start()
        try:
            result = command(mode, *args)
        finally:
            thread.join()
        lw.require(not errors, str(errors))
        events = [json.loads(line) for p in audit.glob("*/events.jsonl")
                  for line in p.read_text(encoding="utf8").splitlines()]
        keys = [e["event"] for e in events]
        a, b = keys.index("recovery links waiting"), keys.index("recovery links verified")
        lw.require(b == a + 1 and b < keys.index("temporary activation verified"),
                   "Unexpected Word calls or activation during wait")
        lw.require(duration <= events[b]["seconds"] < duration + 1.25, "Unexpected delay")
        lw.require("source.json=2, snapshot.docx=2" in result and
                   "source.json=1, snapshot.docx=1" in result, "Missing diagnostics")
        lw.require(list(folder.rglob("snapshot.docx")) == [snap], "Extra recovery copy")
        print(f"PASS released after {duration}s, verified after {events[b]['seconds']}s, "
              "one recovery version, no Word calls in wait", flush=True)
        return result

    with patch.object(focus_tests, "cli", side_effect=simulate_sync):
        focus_tests.exercise(folder, seeds, count, 1)


def local_test(base, seeds):
    def make(name):
        folder = base / name
        folder.mkdir()
        target = folder / "test.docx"
        focus_tests.fixture(target, seeds[0] if seeds else None)
        saved, digest = v.store(target, target.read_bytes(), lw.check_package)
        return target, saved, saved.with_name("source.json"), digest

    target, saved, meta, digest = make("normal")
    with patch.object(v.time, "sleep", side_effect=AssertionError("Unnecessary wait")):
        lw.require(v.find(target, digest) == saved, "Reuse")
        for other in ["edit.docx", "trial.docx", "rollback-test.docx", "source.json"]:
            candidate = base / other
            candidate.write_bytes(b"fixture")
            os.link(candidate, base / ("alias-" + other))
            reject(lambda: v.verify(candidate, v.sha(b"fixture")), "Unsafe recovery file")
    print("PASS normal reuse without sleep and immediate rejection outside recovery")
    for item in (meta, saved):
        alias = base / ("temporary-" + item.name)
        os.link(item, alias)
        with patch.object(v.time, "sleep", side_effect=lambda delay: alias.unlink()) as pause:
            lw.require(v.find(target, digest) == saved, "Release")
            pause.assert_called_once_with(.5)
    print("PASS independent links on metadata and snapshot")

    for case, reason in [
        ("replace", "changed"), ("metadata", "metadata mismatch"),
        ("damage", "digest mismatch"), ("overwrite", "changed"),
        ("missing", "snapshot.docx"), ("target", "Saved target changed"),
        ("relinked", "changed during verification")]:
        target, saved, meta, digest = make(case)
        alias = target.with_name("alias")
        os.link(meta, alias)

        def interfere(delay):
            alias.unlink()
            if case == "replace":
                new = target.with_name("same-content")
                new.write_bytes(saved.read_bytes())
                new.replace(saved)
            elif case == "missing":
                saved.rename(target.with_name("moved"))
            elif case == "overwrite":
                saved.write_bytes(b"short")
            elif case == "target":
                target.write_bytes(b"changed")
            elif case in ("metadata", "damage"):
                p = meta if case == "metadata" else saved
                old = p.stat()
                data = p.read_bytes()
                if case == "metadata":
                    data = data.replace(b"test.docx", b"else.docx")
                else:
                    data = data[:-1] + bytes([data[-1] ^ 1])
                p.write_bytes(data)
                os.utime(p, ns=(old.st_atime_ns, old.st_mtime_ns))

        def verify_then_link(p, h):
            original_verify(p, h)
            os.link(meta, alias)

        original_verify = v.verify
        with patch.object(v.time, "sleep", side_effect=interfere), \
                patch.object(v, "verify", verify_then_link if case == "relinked" else original_verify):
            reject(lambda: lw.backup(target, target.parent), reason)
        lw.require(len(list(target.parent.rglob("source.json"))) == 1, "Duplicate created")
        print("PASS refused", case)

    target, saved, meta, digest = make("persistent")
    alias = target.with_name("extra-name")
    os.link(meta, alias)
    budget = v.LinkBudget()
    started = time.monotonic()
    message = reject(lambda: v.find(target, digest, budget), "Hard links persist")
    elapsed = time.monotonic() - started
    lw.require(11.9 <= elapsed < 13.5 and "source.json=2" in message and "waited" in message,
               f"Wrong timeout {elapsed}: {message}")
    print(f"PASS persistent link rejected in {elapsed:.2f}s")
    budget = v.LinkBudget(seconds=1.5)
    release = threading.Timer(.15, alias.unlink)
    release.start()
    try:
        v.find(target, digest, budget)
    finally:
        release.join()
    os.link(saved, alias)
    started = time.monotonic()
    reject(lambda: v.find(target, digest, budget), "Hard links persist")
    lw.require(.7 < time.monotonic() - started < 1.4, "Second wait restarted the budget")
    print("PASS shared budget across two waits")
    with patch.object(v.time, "sleep", side_effect=AssertionError("Slept during publication")):
        reject(lambda: v.find(target, digest, v.LinkBudget(seconds=0)), "Hard links persist")
    print("PASS no delay permitted during closed-file publication")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--word", action="store_true")
    parser.add_argument("--counts", type=int, nargs="+", default=[2, 4, 10, 22])
    parser.add_argument("--fixtures", type=Path, nargs="+", default=[])
    args = parser.parse_args()
    with tempfile.TemporaryDirectory(prefix="recovery-links-") as tmp:
        base = Path(tmp).resolve()
        if args.word:
            for n, count in enumerate(args.counts):
                lw.require(count >= 2, "Two documents required for a temporary switch")
                live_test(base / f"run-{n}", args.fixtures, count, 8.05 if n == 0 else 1.1)
        else:
            local_test(base, args.fixtures)


if __name__ == "__main__":
    main()
