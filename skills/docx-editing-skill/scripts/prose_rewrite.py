from __future__ import annotations

import argparse
import os
import sys

from docx import Document

from docx_common import (
    atomic_replace,
    blocks_with_structure,
    blocks_with_run_formatting,
    iter_docx_blocks,
    load_json,
    parse_scopes,
    preflight_items,
    print_preflight,
    rebuild_paragraph_text,
    replace_text_once,
    summarize_block,
    emit_json_payload,
)


def main() -> int:
    parser = argparse.ArgumentParser(description="Targeted DOCX prose rewriter with dry-run preflight.")
    parser.add_argument("--docx", required=True)
    parser.add_argument("--edits", required=True, help="JSON list of {original,replacement}")
    parser.add_argument("--out", default=None)
    parser.add_argument("--scope", default="body", help="Comma list: body,tables,headers,footers, or all")
    parser.add_argument("--match-mode", default="exact", choices=["exact", "regex", "normalized", "quote-normalized", "whitespace-normalized", "case-insensitive"])
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--json", action="store_true", help="Emit a machine-readable result payload after the normal text output.")
    parser.add_argument("--preserve-runs", action="store_true", help="Assign paragraph.text instead of rebuilding with first-run formatting.")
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
        "script": "prose_rewrite",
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
    if args.match_mode not in {"exact", "regex"}:
        sys.exit("ERROR: write mode requires --match-mode exact or regex; normalized modes are preflight-only")

    matched_blocks = []
    for entry in edits:
        for block in blocks:
            _, matched = replace_text_once(block.paragraph.text, entry["original"], entry["replacement"], args.match_mode)
            if matched:
                matched_blocks.append(block)
                break
    structured = blocks_with_structure(matched_blocks)
    mixed_runs = blocks_with_run_formatting(matched_blocks, mixed_only=True)
    if (structured or mixed_runs) and not args.allow_structured_paragraphs:
        print("structured_paragraphs_blocked=True")
        for block, tags in structured:
            print(f"  {summarize_block(block)} tags={','.join(tags)}")
        for block, tags in mixed_runs:
            print(f"  {summarize_block(block)} tags={','.join(tags)}")
        if args.json:
            emit_json_payload({
                **base_payload,
                "status": "failed",
                "failure_kind": "guardrail",
                "guardrail_reason": "structured_or_mixed_run_formatting",
                "structured_blocks": [{"block": summarize_block(block), "tags": tags} for block, tags in structured],
                "formatted_blocks": [{"block": summarize_block(block), "tags": tags} for block, tags in mixed_runs],
            })
        sys.exit("ERROR: refusing to rewrite paragraphs that contain hyperlinks, bookmarks, fields, drawings, comments, or similar OOXML structure, or that use mixed run formatting likely to be flattened by paragraph rebuild. Use comments instead, target a simpler paragraph, or rerun with --allow-structured-paragraphs after manual review.")

    applied = 0
    for entry in edits:
        for block in blocks:
            new_text, matched = replace_text_once(block.paragraph.text, entry["original"], entry["replacement"], args.match_mode)
            if matched:
                if args.preserve_runs:
                    block.paragraph.text = new_text
                else:
                    rebuild_paragraph_text(block.paragraph, new_text)
                applied += 1
                break

    tmp = unique_tmp(out_path)
    doc.save(tmp)
    atomic_replace(tmp, out_path)
    print(f"Applied  : {applied} / {len(edits)}")
    print(f"Saved    : {out_path}")
    if args.json:
        emit_json_payload({**base_payload, "status": "ok", "applied": applied, "requested": len(edits)})
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
