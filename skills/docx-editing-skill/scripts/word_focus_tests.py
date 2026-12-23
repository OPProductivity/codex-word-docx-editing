"""Exercise temporary focus using only disposable copies in hidden Word hosts."""

import argparse
from pathlib import Path
import json
import subprocess
import sys
import tempfile
import time
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET

import live_word as lw


def fixture(path, seed):
    if not seed:
        Document().save(path)
    else:
        lw.require(seed.suffix.lower() == ".docx" and seed.is_file(), "Local DOCX required")
    # Change only a throwaway package. Identical anchors expose wrong-file edits.
    source = seed or path
    data = lw.versions.sha(source.read_bytes())
    marker = "A disposable sample for testing."
    part = "word/document.xml"
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with ZipFile(source) as z, ZipFile(path.with_suffix(".stage"), "x") as out:
        for i in z.infolist():
            content = z.read(i)
            if i.filename == part:
                root = ET.fromstring(content)
                p = ET.Element(w+"p")
                ET.SubElement(ET.SubElement(p, w+"r"), w+"t").text = marker
                root.find(w+"body").insert(0, p)
                content = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
            out.writestr(i, content)
    lw.require(lw.versions.sha(source.read_bytes()) == data, "Source changed")
    path.with_suffix(".stage").replace(path)
    lw.check_package(path)


def cli(*args):
    result = subprocess.run([sys.executable, lw.__file__, *map(str, args)],
                            capture_output=True, text=True)
    lw.require(result.returncode == 0, result.stdout + result.stderr)
    return result.stdout


def sample(d, path):
    return (lw.norm(d.FullName), bool(d.Saved), lw.text(d), d.Revisions.Count,
            d.Comments.Count, d.Bookmarks.Count, lw.versions.sha(path.read_bytes()))


def exercise(work, seeds, n, rounds):
    work.mkdir()
    files = [work / f"sample-{k}.docx" for k in range(n)]
    for i, path in enumerate(files):
        fixture(path, seeds[i % len(seeds)] if seeds else None)
    with lw.private() as word:
        docs = [lw.open_copy(word, path, False) for path in files]
        reader = docs[-1]
        reader.Activate()
        reader.Range(0, 0).InsertBefore("Unsaved material. ")
        reader.Range(1, 5).Select()
        lw.require(not reader.Saved and not word.Visible and word.Documents.Count == n,
                   "Missing unsaved test state")
        pid = lw.pidof(reader.ActiveWindow.Hwnd)
        for k in range(rounds):
            index = k % (n - 1)
            target, path = docs[index], files[index]
            run = work / f"run-{k}"
            run.mkdir()
            before = [sample(d, p) for d, p in zip(docs, files)]
            before_target = lw.signature(target)
            old = "disposable" if k < n - 1 else f"example{k-(n-1)}"
            new = f"example{k}"
            plan, receipt = run / "plan.json", run / "preview.json"
            plan.write_text(json.dumps([{"old":old, "new":new, "italic":True,
                                         "context":f"A {old} sample for testing."}]))
            result = cli("snapshot", "--for-edit", "--docx", path, "--workdir", run)
            snap = Path(result.split("Recovery version: ")[1].splitlines()[0])
            cli("preview", "--snapshot", snap, "--edits", plan, "--out", receipt)
            lw.focused(reader)
            start = time.monotonic()
            result = cli("apply", "--temporary-focus", "--docx", path, "--pid", pid,
                         "--edits", plan, "--preview", receipt, "--workdir", run)
            elapsed = time.monotonic() - start
            lw.require("1 applied, 0 missing" in result and "Previous Word window restored." in result,
                       result)
            lw.focused(reader)
            selection = word.ActiveWindow.Selection
            lw.require((selection.Start, selection.End) == (1, 5), "Reading selection changed")
            after = [sample(d, p) for d, p in zip(docs, files)]
            lw.require([i for i in range(n) if after[i] != before[i]] == [index],
                       "Sibling changed or target missing")
            lw.require(target.Saved and lw.text(target).startswith(f"A {new} sample")
                       and target.Range(2, 2+len(new)).Italic == -1, "Wrong target result")
            events = [json.loads(line) for p in run.glob("*/events.jsonl")
                      for line in p.read_text(encoding="utf8").splitlines()]
            order = [e["event"] for e in events]
            keys = ["private exited", "temporary activation verified", "saved verified",
                    "previous Word window restored"]
            steps = [order.index(key) for key in keys]
            lw.require(steps == sorted(steps), "Wrong activation order")
            from datetime import datetime
            period = (datetime.fromisoformat(events[steps[-1]]["time"]) -
                      datetime.fromisoformat(events[steps[1]]["time"])).total_seconds()
            print(f"PASS documents={n} target={index} apply={elapsed:.2f}s "
                  f"temporary={period:.2f}s unsaved selection, sibling hashes and text verified",
                  flush=True)
            if k == rounds-1:
                target.Activate()
                lw.require(target.Undo(1) and lw.signature(target) == before_target,
                           "Undo did not reverse just the final edit")
                lw.require(sample(reader, files[-1]) == before[-1], "Undo affected reader")
                print("PASS single Undo in private target", flush=True)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--counts", nargs="+", type=int, default=[2, 4, 10, 22])
    parser.add_argument("--rounds", type=int, default=1)
    parser.add_argument("--fixtures", type=Path, nargs="+", default=[],
                        help="Trusted, closed, local disposable DOCX seeds only")
    args = parser.parse_args()
    lw.require(min(args.counts) >= 2 and args.rounds >= 1, "Invalid test size")
    with tempfile.TemporaryDirectory(prefix="word-focus-") as tmp:
        for i,n in enumerate(args.counts):
            exercise(Path(tmp) / str(i), args.fixtures, n, args.rounds)


if __name__ == "__main__":
    main()
