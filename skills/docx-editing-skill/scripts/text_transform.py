from __future__ import annotations

import argparse
import re
from pathlib import Path

from docx import Document

from docx_common import atomic_replace, blocks_with_run_formatting, blocks_with_structure, emit_json_payload, iter_docx_blocks, load_json, make_backup, parse_scopes, summarize_block


def smart_quotes(text: str) -> str:
    out: list[str] = []
    for i, ch in enumerate(text):
        prev = out[-1] if out else ""
        next_nonspace = next((c for c in text[i + 1 :] if not c.isspace()), "")
        if ch == '"':
            out.append("“" if (not prev or prev.isspace() or prev in "([{/\\-–—") else "”")
        elif ch == "'":
            prev_nonspace = next((c for c in reversed(out) if not c.isspace()), "")
            if prev_nonspace.isalnum() and (next_nonspace.isalnum() or not next_nonspace):
                out.append("’")
            elif not prev or prev.isspace() or prev in "([{/\\-–—":
                out.append("‘")
            else:
                out.append("’")
        else:
            out.append(ch)
    return "".join(out)


def apply_builtin(text: str, name: str) -> str:
    if name == "smart-quotes":
        return smart_quotes(text)
    if name == "collapse-spaces":
        return re.sub(r"[ \t]{2,}", " ", text)
    if name == "trim":
        return text.strip()
    raise ValueError(f"unknown transform: {name}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply reusable text transforms to DOCX paragraphs.")
    parser.add_argument("--docx", required=True)
    parser.add_argument("--out", help="Output DOCX. If omitted, replaces input after backup.")
    parser.add_argument("--backup", help="Backup path when replacing input.")
    parser.add_argument("--scope", default="body", help="Comma list: body,tables,headers,footers, or all")
    parser.add_argument("--builtin", action="append", default=[], help="Built-in transform: smart-quotes, collapse-spaces, trim")
    parser.add_argument("--regex-edits", help="JSON list of {pattern,replacement,count?}; applied after built-ins.")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--json", action="store_true", help="Emit a machine-readable result payload after the normal text output.")
    parser.add_argument("--allow-structured-paragraphs", action="store_true", help="Allow writes to paragraphs containing hyperlinks, bookmarks, fields, drawings, comments, or similar OOXML structure.")
    args = parser.parse_args()
    from word_access import prepare, unique_tmp
    if not getattr(args, "dry_run", False):
        prepare(args.out or args.docx)

    docx = Path(args.docx)
    out = Path(args.out) if args.out else docx
    regex_edits = load_json(args.regex_edits) if args.regex_edits else []
    if not isinstance(regex_edits, list):
        raise SystemExit("regex edits JSON must be a list")

    doc = Document(docx)
    blocks = iter_docx_blocks(doc, parse_scopes(args.scope))
    changed_blocks = 0
    builtin_counts = {name: 0 for name in args.builtin}
    regex_counts = [0 for _ in regex_edits]
    pending_changes: list[tuple[object, str]] = []

    for block in blocks:
        old = block.paragraph.text
        new = old
        for name in args.builtin:
            before = new
            new = apply_builtin(new, name)
            if new != before:
                builtin_counts[name] += 1
        for idx, edit in enumerate(regex_edits):
            count = int(edit.get("count", 0))
            new, n = re.subn(edit["pattern"], edit["replacement"], new, count=count)
            regex_counts[idx] += n
        if new != old:
            changed_blocks += 1
            pending_changes.append((block, new))

    print(f"dry_run={args.dry_run}")
    print(f"blocks_seen={len(blocks)}")
    print(f"blocks_changed={changed_blocks}")
    for name, count in builtin_counts.items():
        print(f"builtin_{name}_paragraphs_changed={count}")
    for idx, count in enumerate(regex_counts, start=1):
        print(f"regex_{idx}_replacements={count}")
    base_payload = {
        "script": "text_transform",
        "docx": str(docx),
        "out": str(out),
        "dry_run": args.dry_run,
        "scope": args.scope,
        "blocks_seen": len(blocks),
        "blocks_changed": changed_blocks,
        "builtin_counts": builtin_counts,
        "regex_counts": regex_counts,
    }

    if args.dry_run:
        if args.json:
            emit_json_payload({**base_payload, "status": "dry_run"})
        return 0

    changed_structured = blocks_with_structure([block for block, _ in pending_changes])
    changed_formatted = blocks_with_run_formatting([block for block, _ in pending_changes], mixed_only=False)
    if (changed_structured or changed_formatted) and not args.allow_structured_paragraphs:
        print("structured_paragraphs_blocked=True")
        seen = set()
        for block, tags in changed_structured:
            key = (block.index, tuple(tags))
            if key in seen:
                continue
            seen.add(key)
            print(f"  {summarize_block(block)} tags={','.join(tags)}")
        for block, tags in changed_formatted:
            key = (block.index, tuple(tags))
            if key in seen:
                continue
            seen.add(key)
            print(f"  {summarize_block(block)} tags={','.join(tags)}")
        if args.json:
            emit_json_payload({
                **base_payload,
                "status": "failed",
                "failure_kind": "guardrail",
                "guardrail_reason": "structured_or_nontrivial_run_formatting",
                "structured_blocks": [{"block": summarize_block(block), "tags": tags} for block, tags in changed_structured],
                "formatted_blocks": [{"block": summarize_block(block), "tags": tags} for block, tags in changed_formatted],
            })
        raise SystemExit("ERROR: refusing to transform paragraphs that contain hyperlinks, bookmarks, fields, drawings, comments, or similar OOXML structure, or that use run-level formatting likely to be flattened by paragraph.text assignment. Narrow the scope, use comments instead, or rerun with --allow-structured-paragraphs after manual review.")

    for block, new in pending_changes:
        block.paragraph.text = new

    if out == docx:
        backup = Path(args.backup) if args.backup else make_backup(docx, "backup-before-transform")
        if args.backup:
            with backup.open("xb") as f:
                f.write(docx.read_bytes())
        print(f"backup={backup}")
    tmp = unique_tmp(out)
    doc.save(tmp)
    atomic_replace(tmp, out)
    print(f"output={out}")
    if args.json:
        emit_json_payload({**base_payload, "status": "ok", "backup": str(backup) if out == docx else None})
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
