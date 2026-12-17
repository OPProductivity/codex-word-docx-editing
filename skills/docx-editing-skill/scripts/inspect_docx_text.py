from __future__ import annotations

import argparse
import json
from collections import Counter
from pathlib import Path

from docx_common import package_paragraph_rows, parse_scopes


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect DOCX paragraphs with scopes, part names, and OOXML structure flags.")
    parser.add_argument("--docx", required=True)
    parser.add_argument("--scope", default="body", help="Comma list: body,tables,headers,footers, or all")
    parser.add_argument("--out", help="Optional output file. Defaults to stdout.")
    parser.add_argument("--json", action="store_true", help="Emit JSON instead of plain text.")
    parser.add_argument("--include-empty", action="store_true")
    parser.add_argument("--max-chars", type=int, default=0, help="Truncate paragraph text; 0 means no truncation.")
    parser.add_argument("--summary", action="store_true", help="Include counts by scope and structured-paragraph summary.")
    args = parser.parse_args()

    rows = package_paragraph_rows(
        args.docx,
        parse_scopes(args.scope),
        include_empty=args.include_empty,
        max_chars=args.max_chars,
    )
    payload: list[dict[str, object]] | dict[str, object]
    if args.summary:
        payload = {
            "rows": rows,
            "counts_by_scope": dict(Counter(row["scope"] for row in rows)),
            "structured_by_scope": dict(Counter(row["scope"] for row in rows if row["flags"])),
        }
    else:
        payload = rows

    if args.json:
        output = json.dumps(payload, ensure_ascii=False, indent=2)
    else:
        lines: list[str] = []
        row_source = rows
        if args.summary:
            lines.append(f"counts_by_scope={payload['counts_by_scope']}")
            lines.append(f"structured_by_scope={payload['structured_by_scope']}")
            lines.append("")
            row_source = payload["rows"]
        for row in row_source:
            lines.append(
                f"[{row['index']}] scope={row['scope']} style={row['style']!r} part={row['part']} "
                f"flags={','.join(row['flags']) or '-'} numbering={row['has_numbering']}"
            )
            lines.append(row["text"])
            lines.append("")
        output = "\n".join(lines).rstrip() + "\n"

    if args.out:
        if Path(args.out).suffix.lower() not in (".txt",".json",".md"):
            raise SystemExit("Use a text output path")
        Path(args.out).write_text(output, encoding="utf-8")
        print(f"output={args.out}")
        print(f"blocks={len(rows)}")
    else:
        print(output, end="")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
