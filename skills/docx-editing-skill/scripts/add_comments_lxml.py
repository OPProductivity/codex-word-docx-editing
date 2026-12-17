from __future__ import annotations

import argparse
import shutil
from datetime import datetime, timezone
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

from docx_common import TextBlock, atomic_replace, emit_json_payload, find_blocks, load_json, preflight_items, print_preflight, timestamp

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"w": W}


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def para_text(p: etree._Element) -> str:
    return "".join(p.xpath(".//w:t/text()", namespaces=NS))


def paragraph_scope(p: etree._Element) -> str:
    parent = p.getparent()
    while parent is not None:
        local = etree.QName(parent).localname
        if local == "tc":
            return "tables"
        if local == "body":
            return "body"
        parent = parent.getparent()
    return "body"


def add_anchor(p: etree._Element, cid: int) -> None:
    start = etree.Element(w("commentRangeStart"))
    start.set(w("id"), str(cid))
    end = etree.Element(w("commentRangeEnd"))
    end.set(w("id"), str(cid))
    run = etree.Element(w("r"))
    rpr = etree.SubElement(run, w("rPr"))
    style = etree.SubElement(rpr, w("rStyle"))
    style.set(w("val"), "CommentReference")
    ref = etree.SubElement(run, w("commentReference"))
    ref.set(w("id"), str(cid))
    insert_at = 1 if len(p) and p[0].tag == w("pPr") else 0
    p.insert(insert_at, start)
    p.append(end)
    p.append(run)


def comments_xml(comment_texts: list[str], start_id: int, existing: bytes | None) -> bytes:
    root = etree.fromstring(existing) if existing else etree.Element(w("comments"), nsmap={"w": W})
    now = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    for offset, text in enumerate(comment_texts):
        cid = start_id + offset
        c = etree.SubElement(root, w("comment"))
        c.set(w("id"), str(cid))
        c.set(w("author"), "Codex")
        c.set(w("initials"), "CX")
        c.set(w("date"), now)
        p = etree.SubElement(c, w("p"))
        r = etree.SubElement(p, w("r"))
        t = etree.SubElement(r, w("t"))
        t.text = text
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def ensure_rels(data: bytes) -> bytes:
    root = etree.fromstring(data)
    for rel in root.findall(f"{{{PKG_REL}}}Relationship"):
        if rel.get("Type") == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments":
            return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    ids = {rel.get("Id") for rel in root.findall(f"{{{PKG_REL}}}Relationship")}
    n = 1
    while f"rId{n}" in ids:
        n += 1
    rel = etree.SubElement(root, f"{{{PKG_REL}}}Relationship")
    rel.set("Id", f"rId{n}")
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments")
    rel.set("Target", "comments.xml")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def ensure_content_type(data: bytes) -> bytes:
    root = etree.fromstring(data)
    for override in root.findall(f"{{{CT}}}Override"):
        if override.get("PartName") == "/word/comments.xml":
            return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    override = etree.SubElement(root, f"{{{CT}}}Override")
    override.set("PartName", "/word/comments.xml")
    override.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def main() -> int:
    ap = argparse.ArgumentParser(description="Add native Word comments with all-anchor preflight.")
    ap.add_argument("--docx", required=True)
    ap.add_argument("--comments", required=True, help="JSON list of {id, needles, comment}")
    ap.add_argument("--out", help="Output DOCX. If omitted, replaces --docx after backup.")
    ap.add_argument("--backup", help="Backup path. Defaults to sibling timestamp backup when replacing input.")
    ap.add_argument("--scope", default="body,tables", help="body, tables, or body,tables. Comments cannot target headers/footers with this script.")
    ap.add_argument("--match-mode", default="exact", choices=["exact", "normalized", "quote-normalized", "whitespace-normalized", "case-insensitive", "regex"])
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--json", action="store_true", help="Emit a machine-readable result payload after the normal text output.")
    args = ap.parse_args()
    from word_access import prepare, unique_tmp
    if not getattr(args, "dry_run", False):
        prepare(args.out or args.docx)

    docx = Path(args.docx)
    out = Path(args.out) if args.out else docx
    data = load_json(args.comments)
    if not isinstance(data, list):
        raise SystemExit("comments JSON must be a list")

    with ZipFile(docx, "r") as zin:
        name_order = zin.namelist()
        entries = {name: zin.read(name) for name in name_order}

    parser = etree.XMLParser(remove_blank_text=False, recover=False)
    document = etree.fromstring(entries["word/document.xml"], parser)
    scopes = {part.strip() for part in args.scope.split(",") if part.strip()}
    paragraphs = document.xpath("//w:p", namespaces=NS)
    blocks = [
        TextBlock(index=i, scope=paragraph_scope(p), paragraph=p, text=para_text(p), style="", part="word/document.xml")
        for i, p in enumerate(paragraphs)
        if paragraph_scope(p) in scopes
    ]

    ok, reports = preflight_items(blocks, data, needles_func=lambda item: item["needles"], mode=args.match_mode)
    print_preflight(ok, reports)
    base_payload = {
        "script": "add_comments_lxml",
        "docx": str(docx),
        "out": str(out),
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

    if out == docx:
        backup = Path(args.backup) if args.backup else docx.with_name(f"{docx.stem}.backup-before-comments-{timestamp()}{docx.suffix}")
        with backup.open("xb") as f:
            f.write(docx.read_bytes())
        print(f"backup={backup}")

    existing_start_ids = [int(x) for x in document.xpath("//w:commentRangeStart/@w:id", namespaces=NS) if str(x).isdigit()]
    existing_comment_ids: list[int] = []
    if "word/comments.xml" in entries:
        existing_comments = etree.fromstring(entries["word/comments.xml"])
        existing_comment_ids = [int(x) for x in existing_comments.xpath("//w:comment/@w:id", namespaces=NS) if str(x).isdigit()]
    start_id = max(existing_start_ids + existing_comment_ids, default=-1) + 1

    added_texts: list[str] = []
    for item in data:
        label = item.get("id", f"COMMENT-{len(added_texts)+1}")
        matches = find_blocks(blocks, item["needles"], args.match_mode)
        cid = start_id + len(added_texts)
        add_anchor(matches[0].paragraph, cid)
        added_texts.append(f"[{label}] {item['comment']}")
        print(f"{label}=added")

    entries["word/document.xml"] = etree.tostring(document, xml_declaration=True, encoding="UTF-8", standalone="yes")
    entries["word/comments.xml"] = comments_xml(added_texts, start_id, entries.get("word/comments.xml"))
    entries["word/_rels/document.xml.rels"] = ensure_rels(entries["word/_rels/document.xml.rels"])
    entries["[Content_Types].xml"] = ensure_content_type(entries["[Content_Types].xml"])

    tmp = unique_tmp(out)
    with ZipFile(tmp, "w", ZIP_DEFLATED) as zout:
        known_names = set(name_order)
        for name in name_order:
            zout.writestr(name, entries[name])
        for name, part in entries.items():
            if name not in known_names:
                zout.writestr(name, part)
    atomic_replace(tmp, out)
    print(f"output={out}")
    print(f"comments_added={len(added_texts)}")
    if args.json:
        emit_json_payload({
            **base_payload,
            "status": "ok",
            "comments_added": len(added_texts),
            "backup": str(backup) if out == docx else None,
            "comment_labels": [item.get("id", f"COMMENT-{pos}") for pos, item in enumerate(data, start=1)],
        })
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
