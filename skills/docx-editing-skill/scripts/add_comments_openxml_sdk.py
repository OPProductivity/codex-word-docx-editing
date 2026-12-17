from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path
from docx_common import TextBlock, emit_json_payload, load_json, package_paragraph_rows, preflight_items, print_preflight


SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT = SCRIPT_DIR / "openxml_docx_tool" / "openxml_docx_tool.csproj"


def main() -> int:
    ap = argparse.ArgumentParser(description="Add native Word comments with Open XML SDK.")
    ap.add_argument("--docx", required=True)
    ap.add_argument("--comments", required=True, help="JSON list of {id, needles, comment}")
    ap.add_argument("--out", help="Output DOCX. If omitted, replaces --docx after backup.")
    ap.add_argument("--scope", default="body,tables", help="body,tables,headers,footers, or all")
    ap.add_argument("--match-mode", default="exact", choices=["exact", "normalized"])
    ap.add_argument("--author", default="Codex")
    ap.add_argument("--initials", default="CX")
    ap.add_argument("--allow-header-footer-comments", action="store_true", help="Allow header/footer comments even though Word may not surface them as normal comments.")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--json", action="store_true", help="Emit a machine-readable result payload after the normal text output.")
    args = ap.parse_args()
    from word_access import prepare, unique_tmp
    if not getattr(args, "dry_run", False):
        prepare(args.out or args.docx)

    if not args.dry_run and (not args.out or Path(args.out).exists()):
        raise SystemExit("SDK writes require a fresh --out path")
    if not PROJECT.exists():
        raise SystemExit(f"ERROR: Open XML SDK project not found: {PROJECT}")
    if shutil.which("dotnet") is None:
        raise SystemExit("ERROR: dotnet SDK is not available on PATH")
    if ("headers" in args.scope or "footers" in args.scope) and not args.allow_header_footer_comments:
        raise SystemExit("ERROR: header/footer comments are blocked by default. Rerun with --allow-header-footer-comments only after manual review.")

    data = load_json(args.comments)
    if not isinstance(data, list):
        raise SystemExit("comments JSON must be a list")
    scopes = {part.strip() for part in args.scope.split(",") if part.strip()}
    rows = package_paragraph_rows(Path(args.docx).resolve(), scopes, include_empty=False)
    blocks = [
        TextBlock(index=row["index"], scope=row["scope"], paragraph=None, text=row["raw_text"], style=row["style"], part=row["part"])
        for row in rows
    ]
    ok, reports = preflight_items(blocks, data, needles_func=lambda item: item["needles"], mode=args.match_mode)
    print_preflight(ok, reports)
    base_payload = {
        "script": "add_comments_openxml_sdk",
        "docx": str(Path(args.docx).resolve()),
        "out": str(Path(args.out).resolve()) if args.out else str(Path(args.docx).resolve()),
        "dry_run": args.dry_run,
        "scope": args.scope,
        "match_mode": args.match_mode,
        "preflight_ok": ok,
        "reports": reports,
    }
    if args.dry_run:
        if args.json:
            emit_json_payload({**base_payload, "status": "dry_run"})
        return 0 if ok else 1
    if not ok:
        if args.json:
            emit_json_payload({**base_payload, "status": "failed", "failure_kind": "preflight"})
        return 1

    cmd = [
        "dotnet",
        "run",
        "--project",
        str(PROJECT),
        "--",
        "add-comments",
        "--docx",
        str(Path(args.docx).resolve()),
        "--comments",
        str(Path(args.comments).resolve()),
        "--scope",
        args.scope,
        "--match-mode",
        args.match_mode,
        "--author",
        args.author,
        "--initials",
        args.initials,
    ]
    if args.out:
        cmd.extend(["--out", str(Path(args.out).resolve())])
    if args.allow_header_footer_comments:
        cmd.append("--allow-header-footer-comments")
    print("RUN " + " ".join(f'"{part}"' if " " in part else part for part in cmd))
    proc = subprocess.run(cmd, text=True, capture_output=True)
    if proc.stdout:
        print(proc.stdout.rstrip())
    if proc.stderr:
        print(proc.stderr.rstrip(), file=sys.stderr)
    if args.json:
        payload = {
            **base_payload,
            "status": "ok" if proc.returncode == 0 else "failed",
            "returncode": proc.returncode,
            "stdout_lines": proc.stdout.splitlines(),
            "stderr_lines": proc.stderr.splitlines(),
        }
        for line in proc.stdout.splitlines():
            if "=" in line and not line.startswith("RUN "):
                key, value = line.split("=", 1)
                payload.setdefault("fields", {})[key.strip()] = value.strip()
        if proc.returncode != 0:
            payload["failure_kind"] = "tool_error"
        emit_json_payload(payload)
    return proc.returncode


if __name__ == "__main__":
    raise SystemExit(main())
