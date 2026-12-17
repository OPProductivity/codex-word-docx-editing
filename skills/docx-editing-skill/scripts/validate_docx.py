from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import tempfile
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from docx_common import emit_json_payload

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"w": W}


def normalize_part(base: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    pieces = []
    for piece in (base + "/" + target).split("/"):
        if piece in ("", "."):
            continue
        if piece == "..":
            if pieces:
                pieces.pop()
        else:
            pieces.append(piece)
    return "/".join(pieces)


def package_checks(path: Path) -> tuple[bool, list[str]]:
    errors: list[str] = []
    required = {"[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/_rels/document.xml.rels"}
    with ZipFile(path) as z:
        names = set(z.namelist())
        bad = z.testzip()
        if bad:
            errors.append(f"zip CRC failure: {bad}")
        missing = required - names
        if missing:
            errors.append(f"missing required parts: {sorted(missing)}")
        for name in names:
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    etree.fromstring(z.read(name))
                except Exception as exc:
                    errors.append(f"xml parse failure {name}: {exc}")
        for rel_name in [n for n in names if n.endswith(".rels")]:
            root = etree.fromstring(z.read(rel_name))
            base = str(Path(rel_name).parent)
            if Path(base).name == "_rels":
                base = str(Path(base).parent)
            if base == ".":
                base = ""
            for rel in root.findall(f"{{{PKG_REL}}}Relationship"):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target")
                if not target or target.startswith("#"):
                    continue
                part = normalize_part(base, target)
                if part not in names:
                    errors.append(f"broken relationship {rel_name}: {target} -> {part}")
        if "word/comments.xml" in names:
            comments = etree.fromstring(z.read("word/comments.xml"))
            document = etree.fromstring(z.read("word/document.xml"))
            comment_ids = set(comments.xpath("//w:comment/@w:id", namespaces=NS))
            starts = set(document.xpath("//w:commentRangeStart/@w:id", namespaces=NS))
            ends = set(document.xpath("//w:commentRangeEnd/@w:id", namespaces=NS))
            refs = set(document.xpath("//w:commentReference/@w:id", namespaces=NS))
            if not refs <= comment_ids:
                errors.append(f"comment refs without comment entries: {sorted(refs - comment_ids)}")
            if starts != ends:
                errors.append(f"comment start/end mismatch: starts={sorted(starts)} ends={sorted(ends)}")
            if starts and not starts <= refs:
                errors.append(f"comment ranges without references: {sorted(starts - refs)}")
    return not errors, errors


def word_open_check(path: Path, cleanup_hidden_word: bool = False) -> tuple[bool, str]:
    if cleanup_hidden_word:
        return False, "Bulk Word cleanup removed"
    py = Path.home()/".local/share/docx-live/Scripts/python.exe"
    if not py.exists(): return False, "Install the private Windows runtime in references/live-word.md"
    with tempfile.TemporaryDirectory() as td:
        cmd = [str(py), str(Path(__file__).with_name("live_word.py")), "validate", "--docx", str(path.resolve()), "--workdir", td]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=100)
        except subprocess.TimeoutExpired:
            return False, "Private Word validation timed out. Inspect Word processes."
        return proc.returncode == 0, (proc.stdout + proc.stderr).strip()


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx", required=True)
    ap.add_argument("--word-open", action="store_true")
    ap.add_argument("--cleanup-hidden-word", action="store_true", help="Retired. Refuses unsafe cleanup.")
    ap.add_argument("--json", action="store_true", help="Emit a machine-readable result payload after the normal text output.")
    args = ap.parse_args()
    if args.cleanup_hidden_word: ap.error("Bulk Word cleanup removed")
    path = Path(args.docx)
    ok, errors = package_checks(path)
    payload: dict[str, object] = {
        "docx": str(path),
        "package_ok": ok,
        "errors": errors,
    }
    print(f"package_ok={ok}")
    for err in errors:
        print(f"ERROR {err}")
    if args.word_open:
        w_ok, msg = word_open_check(path, cleanup_hidden_word=args.cleanup_hidden_word)
        payload["word_open_ok"] = w_ok
        payload["word_open_output"] = msg
        metrics: dict[str, int] = {}
        for part in msg.split():
            if "=" in part:
                key, value = part.split("=", 1)
                if value.isdigit():
                    metrics[key] = int(value)
        if metrics:
            payload["word_metrics"] = metrics
        print(f"word_open_ok={w_ok}")
        print(msg)
        ok = ok and w_ok
    if args.json:
        emit_json_payload(payload)
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
