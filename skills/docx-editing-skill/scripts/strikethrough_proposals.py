from __future__ import annotations

import argparse
import os
import sys

from docx import Document
from docx.oxml import OxmlElement

from docx_common import (
    atomic_replace,
    blocks_with_structure,
    blocks_with_run_formatting,
    iter_docx_blocks,
    load_json,
    parse_scopes,
    preflight_items,
    print_preflight,
    summarize_block,
    emit_json_payload,
)


def make_strike_run(paragraph, text: str):
    run = paragraph.add_run(text)
    rpr = OxmlElement("w:rPr")
    rpr.append(OxmlElement("w:strike"))
    run._r.insert(0, rpr)
    return run


def apply_proposal(paragraph, original: str, replacement: str) -> bool:
    full_text = paragraph.text
    idx = full_text.find(original)
    if idx == -1:
        return False
    pre = full_text[:idx]
    post = full_text[idx + len(original):]
    for child in list(paragraph._p):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag != "pPr":
            paragraph._p.remove(child)
    if pre:
        paragraph.add_run(pre)
    make_strike_run(paragraph, original)
    paragraph.add_run(" [PROPOSED: " + replacement + "]")
    if post:
        paragraph.add_run(post)
    return True


def main() -> int:
    parser = argparse.ArgumentParser(description="Insert strikethrough proposal markup into a DOCX.")
    parser.add_argument("--docx", required=True)
    parser.add_argument("--edits", required=True, help="JSON list of {original,replacement}")
    parser.add_argument("--out", default=None)
    parser.add_argument("--scope", default="body", help="Comma list: body,tables,headers,footers, or all")
    parser.add_argument("--match-mode", default="exact", choices=["exact", "normalized", "quote-normalized", "whitespace-normalized", "case-insensitive"])
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--json", action="store_true", help="Emit a machine-readable result payload after the normal text output.")
    parser.add_argument("--allow-structured-paragraphs", action="store_true", help="Allow writes to paragraphs containing hyperlinks, bookmarks, fields, drawings, comments, or similar OOXML structure.")
    args = parser.parse_args()
    from word_access import prepare, unique_tmp
    if not getattr(args, "dry_run", False):
        prepare(args.out or args.docx)

    docx_path = os.path.abspath(args.docx)
    out_path = os.path.abspath(args.out) if args.out else docx_path
    if not os.path.exists(docx_path):
        sys.exit(f"ERROR: docx not found: {docx_path}")
    edits = load_json(args.edits)
    if not isinstance(edits, list):
        sys.exit("ERROR: edits JSON must be a list")

    doc = Document(docx_path)
    blocks = iter_docx_blocks(doc, parse_scopes(args.scope))
    ok, reports = preflight_items(blocks, edits, needles_func=lambda item: [item["original"]], mode=args.match_mode)
    print_preflight(ok, reports)
    base_payload = {
        "script": "strikethrough_proposals",
        "docx": docx_path,
        "out": out_path,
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
    if args.match_mode != "exact":
        sys.exit("ERROR: writing strikethrough proposals requires --match-mode exact after preflight")

    matched_blocks = []
    for entry in edits:
        for block in blocks:
            if entry["original"] in block.paragraph.text:
                matched_blocks.append(block)
                break
    structured = blocks_with_structure(matched_blocks)
    formatted = blocks_with_run_formatting(matched_blocks, mixed_only=False)
    if (structured or formatted) and not args.allow_structured_paragraphs:
        print("structured_paragraphs_blocked=True")
        for block, tags in structured:
            print(f"  {summarize_block(block)} tags={','.join(tags)}")
        for block, tags in formatted:
            print(f"  {summarize_block(block)} tags={','.join(tags)}")
        if args.json:
            emit_json_payload({
                **base_payload,
                "status": "failed",
                "failure_kind": "guardrail",
                "guardrail_reason": "structured_or_nontrivial_run_formatting",
                "structured_blocks": [{"block": summarize_block(block), "tags": tags} for block, tags in structured],
                "formatted_blocks": [{"block": summarize_block(block), "tags": tags} for block, tags in formatted],
            })
        sys.exit("ERROR: refusing to insert proposals into paragraphs that contain hyperlinks, bookmarks, fields, drawings, comments, or similar OOXML structure, or that use run-level formatting likely to be flattened by proposal markup. Use comments instead, target a different paragraph, or rerun with --allow-structured-paragraphs after manual review.")

    applied = 0
    for entry in edits:
        for block in blocks:
            if apply_proposal(block.paragraph, entry["original"], entry["replacement"]):
                applied += 1
                break

    tmp = unique_tmp(out_path)
    doc.save(tmp)
    atomic_replace(tmp, out_path)
    print(f"Proposals inserted : {applied} / {len(edits)}")
    print(f"Saved              : {out_path}")
    if args.json:
        emit_json_payload({**base_payload, "status": "ok", "applied": applied, "requested": len(edits)})
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
