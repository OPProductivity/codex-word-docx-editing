from __future__ import annotations

import argparse
import os
import sys

from docx import Document
from docx.oxml.ns import qn

from docx_common import atomic_replace, emit_json_payload, iter_docx_blocks, parse_scopes


def run_has_strike(run) -> bool:
    rpr = run._r.find(qn("w:rPr"))
    return rpr is not None and rpr.find(qn("w:strike")) is not None


def main() -> int:
    parser = argparse.ArgumentParser(description="Accept all strikethrough proposals in a DOCX.")
    parser.add_argument("--docx", required=True)
    parser.add_argument("--out", default=None)
    parser.add_argument("--scope", default="body", help="Comma list: body,tables,headers,footers, or all")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--json", action="store_true", help="Emit a machine-readable result payload after the normal text output.")
    args = parser.parse_args()
    from word_access import prepare, unique_tmp
    if not getattr(args, "dry_run", False):
        prepare(args.out or args.docx)

    docx_path = os.path.abspath(args.docx)
    out_path = os.path.abspath(args.out) if args.out else docx_path
    if not os.path.exists(docx_path):
        sys.exit(f"ERROR: docx not found: {docx_path}")

    doc = Document(docx_path)
    blocks = iter_docx_blocks(doc, parse_scopes(args.scope))
    strikes_removed = 0
    proposals_cleaned = 0
    for block in blocks:
        paragraph = block.paragraph
        struck = [run._r for run in paragraph.runs if run_has_strike(run)]
        strikes_removed += len(struck)
        if not args.dry_run:
            for elem in struck:
                paragraph._p.remove(elem)
        for run in paragraph.runs:
            text = run.text
            if text.startswith(" [PROPOSED: ") and text.endswith("]"):
                proposals_cleaned += 1
                if not args.dry_run:
                    run.text = text[len(" [PROPOSED: "):-1]

    print(f"Strikethrough runs removed : {strikes_removed}")
    print(f"Proposal markers cleaned   : {proposals_cleaned}")
    print(f"dry_run                    : {args.dry_run}")
    payload = {
        "script": "accept_proposals",
        "docx": docx_path,
        "out": out_path,
        "dry_run": args.dry_run,
        "scope": args.scope,
        "strikes_removed": strikes_removed,
        "proposals_cleaned": proposals_cleaned,
    }
    if args.dry_run:
        if args.json:
            emit_json_payload({**payload, "status": "dry_run"})
        return 0

    tmp = unique_tmp(out_path)
    doc.save(tmp)
    atomic_replace(tmp, out_path)
    print(f"Saved                      : {out_path}")
    if args.json:
        emit_json_payload({**payload, "status": "ok"})
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
