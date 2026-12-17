from __future__ import annotations

import copy
import json
import os
import re
import shutil
import subprocess
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Callable, Iterable
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
JSON_RESULT_PREFIX = "JSON_RESULT="

QUOTE_TRANSLATION = str.maketrans({
    "“": '"',
    "”": '"',
    "„": '"',
    "‟": '"',
    "‘": "'",
    "’": "'",
    "‚": "'",
    "‛": "'",
})


@dataclass
class TextBlock:
    index: int
    scope: str
    paragraph: Any
    text: str
    style: str
    part: str = ""


def load_json(path: str | Path) -> Any:
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def timestamp() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S-%f")


def make_backup(path: str | Path, label: str = "backup") -> Path:
    src = Path(path)
    backup = src.with_name(f"{src.stem}.{label}-{timestamp()}{src.suffix}")
    shutil.copy2(src, backup)
    return backup


def atomic_replace(tmp: str | Path, out: str | Path) -> None:
    from word_access import publish
    publish(Path(tmp),Path(out))


def normalize_text(text: str, *, whitespace: bool = False, quotes: bool = False, case: bool = False, unicode: bool = False) -> str:
    value = text
    if unicode:
        value = unicodedata.normalize("NFKC", value)
    if quotes:
        value = value.translate(QUOTE_TRANSLATION)
    if whitespace:
        value = re.sub(r"\s+", " ", value).strip()
    if case:
        value = value.casefold()
    return value


def paragraph_text(paragraph: Any) -> str:
    return paragraph.text or ""


def iter_table_paragraphs(table: Any) -> Iterable[Any]:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                yield paragraph
            for nested in cell.tables:
                yield from iter_table_paragraphs(nested)


def iter_docx_blocks(doc: Document, scopes: set[str] | None = None) -> list[TextBlock]:
    scopes = scopes or {"body"}
    blocks: list[TextBlock] = []

    def add(scope: str, paragraph: Any, part: str = "") -> None:
        blocks.append(TextBlock(
            index=len(blocks),
            scope=scope,
            paragraph=paragraph,
            text=paragraph_text(paragraph),
            style=getattr(getattr(paragraph, "style", None), "name", ""),
            part=part,
        ))

    if "body" in scopes:
        for paragraph in doc.paragraphs:
            add("body", paragraph, "word/document.xml")
    if "tables" in scopes:
        for table in doc.tables:
            for paragraph in iter_table_paragraphs(table):
                add("tables", paragraph, "word/document.xml")
    if "headers" in scopes or "footers" in scopes:
        for section_i, section in enumerate(doc.sections):
            if "headers" in scopes:
                for paragraph in section.header.paragraphs:
                    add("headers", paragraph, f"header:{section_i}")
                for table in section.header.tables:
                    for paragraph in iter_table_paragraphs(table):
                        add("headers", paragraph, f"header:{section_i}")
            if "footers" in scopes:
                for paragraph in section.footer.paragraphs:
                    add("footers", paragraph, f"footer:{section_i}")
                for table in section.footer.tables:
                    for paragraph in iter_table_paragraphs(table):
                        add("footers", paragraph, f"footer:{section_i}")
    return blocks


def parse_scopes(value: str | None) -> set[str]:
    if not value:
        return {"body"}
    if value == "all":
        return {"body", "tables", "headers", "footers"}
    return {part.strip() for part in value.split(",") if part.strip()}


def match_text(haystack: str, needle: str, mode: str = "exact") -> bool:
    if mode == "regex":
        return re.search(needle, haystack) is not None
    if mode == "normalized":
        return normalize_text(needle, whitespace=True, quotes=True, unicode=True) in normalize_text(haystack, whitespace=True, quotes=True, unicode=True)
    if mode == "quote-normalized":
        return normalize_text(needle, quotes=True) in normalize_text(haystack, quotes=True)
    if mode == "whitespace-normalized":
        return normalize_text(needle, whitespace=True) in normalize_text(haystack, whitespace=True)
    if mode == "case-insensitive":
        return needle.casefold() in haystack.casefold()
    return needle in haystack


def replace_text_once(haystack: str, needle: str, replacement: str, mode: str = "exact") -> tuple[str, bool]:
    if mode == "exact":
        if needle not in haystack:
            return haystack, False
        return haystack.replace(needle, replacement, 1), True
    if mode == "regex":
        new, count = re.subn(needle, replacement, haystack, count=1)
        return new, count == 1
    raise ValueError(f"replacement mode {mode!r} cannot preserve exact text positions; use exact or regex")


def closest_blocks(blocks: list[TextBlock], needle: str, limit: int = 3) -> list[tuple[float, TextBlock]]:
    normalized_needle = normalize_text(needle, whitespace=True, quotes=True, case=True, unicode=True)
    scored: list[tuple[float, TextBlock]] = []
    for block in blocks:
        if not block.text.strip():
            continue
        text = normalize_text(block.text, whitespace=True, quotes=True, case=True, unicode=True)
        if not text:
            continue
        ratio = SequenceMatcher(None, normalized_needle[:500], text[:1000]).ratio()
        if normalized_needle[:80] in text:
            ratio += 0.35
        scored.append((ratio, block))
    return sorted(scored, key=lambda item: item[0], reverse=True)[:limit]


def summarize_block(block: TextBlock, max_chars: int = 220) -> str:
    text = normalize_text(block.text, whitespace=True)
    if len(text) > max_chars:
        text = text[: max_chars - 1] + "…"
    return f"#{block.index} {block.scope} style={block.style!r} part={block.part!r}: {text}"


def find_blocks(blocks: list[TextBlock], needles: list[str], mode: str = "exact") -> list[TextBlock]:
    return [block for block in blocks if all(match_text(block.text, needle, mode) for needle in needles)]


def emit_json_payload(payload: dict[str, Any]) -> None:
    print(JSON_RESULT_PREFIX + json.dumps(payload, ensure_ascii=False, sort_keys=True))


def extract_json_payload(output: str) -> dict[str, Any] | None:
    for line in reversed(output.splitlines()):
        if line.startswith(JSON_RESULT_PREFIX):
            return json.loads(line[len(JSON_RESULT_PREFIX):])
    return None


STRUCTURE_TAGS = {
    "hyperlink",
    "bookmarkStart",
    "bookmarkEnd",
    "fldSimple",
    "instrText",
    "footnoteReference",
    "endnoteReference",
    "drawing",
    "object",
    "pict",
    "txbxContent",
    "sdt",
    "smartTag",
    "commentRangeStart",
    "commentRangeEnd",
    "commentReference",
}


def paragraph_structure_tags(paragraph: Any) -> list[str]:
    tags: set[str] = set()
    p_elem = getattr(paragraph, "_p", None)
    if p_elem is None:
        return []
    for elem in p_elem.iter():
        tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
        if tag in STRUCTURE_TAGS:
            tags.add(tag)
    return sorted(tags)


def blocks_with_structure(blocks: list[TextBlock]) -> list[tuple[TextBlock, list[str]]]:
    flagged: list[tuple[TextBlock, list[str]]] = []
    for block in blocks:
        tags = paragraph_structure_tags(block.paragraph)
        if tags:
            flagged.append((block, tags))
    return flagged


def run_format_signature(run: Any) -> tuple[object, ...]:
    font = getattr(run, "font", None)
    style = getattr(getattr(run, "style", None), "name", "")
    if font is None:
        return (style,)
    return (
        style,
        bool(font.bold),
        bool(font.italic),
        bool(font.underline),
        bool(font.strike),
        str(font.highlight_color) if font.highlight_color is not None else "",
        bool(font.subscript),
        bool(font.superscript),
    )


def paragraph_has_nontrivial_run_formatting(paragraph: Any) -> bool:
    runs = getattr(paragraph, "runs", None) or []
    signatures = [run_format_signature(run) for run in runs if getattr(run, "text", "")]
    if not signatures:
        return False
    default_signature = ("Default Paragraph Font", False, False, False, False, "", False, False)
    for sig in signatures:
        if sig != default_signature and sig != ("", False, False, False, False, "", False, False):
            return True
    return False


def paragraph_has_mixed_run_formatting(paragraph: Any) -> bool:
    runs = getattr(paragraph, "runs", None) or []
    text_runs = [run for run in runs if getattr(run, "text", "")]
    if len(text_runs) < 2:
        return False
    signatures = {run_format_signature(run) for run in text_runs}
    return len(signatures) > 1 or paragraph_has_nontrivial_run_formatting(paragraph)


def blocks_with_run_formatting(blocks: list[TextBlock], *, mixed_only: bool) -> list[tuple[TextBlock, list[str]]]:
    flagged: list[tuple[TextBlock, list[str]]] = []
    for block in blocks:
        if mixed_only:
            if paragraph_has_mixed_run_formatting(block.paragraph):
                flagged.append((block, ["mixed_run_formatting"]))
        else:
            if paragraph_has_nontrivial_run_formatting(block.paragraph):
                flagged.append((block, ["nontrivial_run_formatting"]))
    return flagged


def preflight_items(
    blocks: list[TextBlock],
    items: list[dict[str, Any]],
    *,
    label_key: str = "id",
    needles_func: Callable[[dict[str, Any]], list[str]],
    mode: str = "exact",
    closest_limit: int = 3,
) -> tuple[bool, list[dict[str, Any]]]:
    reports: list[dict[str, Any]] = []
    ok = True
    for pos, item in enumerate(items, start=1):
        label = item.get(label_key, f"ITEM-{pos}")
        needles = needles_func(item)
        matches = find_blocks(blocks, needles, mode)
        report: dict[str, Any] = {
            "id": label,
            "match_count": len(matches),
            "matches": [summarize_block(block) for block in matches],
        }
        if len(matches) != 1:
            ok = False
            report["failure_kind"] = "ambiguous_match" if len(matches) > 1 else "not_found"
            if len(matches) == 0:
                needle_hits = []
                for needle in needles:
                    per_needle_matches = find_blocks(blocks, [needle], mode)
                    needle_hits.append({
                        "needle": needle,
                        "match_count": len(per_needle_matches),
                        "examples": [summarize_block(block) for block in per_needle_matches[:2]],
                    })
                report["needle_hits"] = needle_hits
                if needles and all(item["match_count"] > 0 for item in needle_hits):
                    report["failure_kind"] = "split_needles"
            report["closest"] = [f"{score:.3f} {summarize_block(block)}" for score, block in closest_blocks(blocks, " ".join(needles), closest_limit)]
        reports.append(report)
    return ok, reports


def print_preflight(ok: bool, reports: list[dict[str, Any]]) -> None:
    print(f"preflight_ok={ok}")
    for report in reports:
        print(f"{report['id']}: matches={report['match_count']}")
        if report.get("failure_kind"):
            print(f"  failure_kind={report['failure_kind']}")
        for match in report.get("matches", []):
            print(f"  match {match}")
        for hit in report.get("needle_hits", []):
            print(f"  needle {hit['needle']!r}: matches={hit['match_count']}")
            for example in hit.get("examples", []):
                print(f"    example {example}")
        for close in report.get("closest", []):
            print(f"  closest {close}")


def rebuild_paragraph_text(paragraph: Any, new_text: str) -> None:
    p_elem = paragraph._p
    first_run_rpr = None
    first_r = p_elem.find(qn("w:r"))
    if first_r is not None:
        rpr = first_r.find(qn("w:rPr"))
        if rpr is not None:
            first_run_rpr = copy.deepcopy(rpr)
    for child in list(p_elem):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag != "pPr":
            p_elem.remove(child)
    new_r = OxmlElement("w:r")
    if first_run_rpr is not None:
        new_r.append(first_run_rpr)
    new_t = OxmlElement("w:t")
    new_t.text = new_text
    if new_text.startswith(" ") or new_text.endswith(" "):
        new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    new_r.append(new_t)
    p_elem.append(new_r)


def run_external(cmd: list[str], *, timeout: int = 180, cwd: str | None = None) -> subprocess.CompletedProcess[str]:
    print("RUN " + " ".join(f'"{part}"' if " " in part else part for part in cmd))
    proc = subprocess.run(cmd, text=True, capture_output=True, timeout=timeout, cwd=cwd)
    if proc.stdout:
        print(proc.stdout.rstrip())
    if proc.stderr:
        print(proc.stderr.rstrip())
    if proc.returncode != 0:
        raise SystemExit(proc.returncode)
    return proc


STRUCTURE_XPATHS = {
    "hyperlink": ".//w:hyperlink",
    "bookmark": ".//w:bookmarkStart | .//w:bookmarkEnd",
    "field": ".//w:fldSimple | .//w:instrText | .//w:fldChar",
    "drawing": ".//w:drawing | .//w:pict | .//w:object",
    "comment_anchor": ".//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference",
    "footnote_ref": ".//w:footnoteReference",
    "endnote_ref": ".//w:endnoteReference",
    "smart_tag": ".//w:smartTag",
    "sdt": ".//w:sdt",
    "proof_err": ".//w:proofErr",
    "perm": ".//w:permStart | .//w:permEnd",
}


def package_paragraph_rows(
    docx_path: str | Path,
    scopes: set[str],
    *,
    include_empty: bool = False,
    max_chars: int = 0,
) -> list[dict[str, Any]]:
    docx_path = Path(docx_path)
    rows: list[dict[str, Any]] = []
    with ZipFile(docx_path) as z:
        names = set(z.namelist())
        parts: list[tuple[str, str]] = [("body", "word/document.xml")]
        parts.extend(("headers", name) for name in sorted(n for n in names if n.startswith("word/header") and n.endswith(".xml")))
        parts.extend(("footers", name) for name in sorted(n for n in names if n.startswith("word/footer") and n.endswith(".xml")))
        for part_scope, name in parts:
            if part_scope not in scopes and not (part_scope == "body" and "tables" in scopes):
                continue
            root = etree.fromstring(z.read(name))
            if part_scope == "body":
                body = root.find("w:body", NS)
                paragraphs = body.xpath("./w:p | .//w:tbl//w:p", namespaces=NS)
            else:
                paragraphs = root.xpath(".//w:p", namespaces=NS)
            for p in paragraphs:
                in_table = any(etree.QName(a).localname == "tc" for a in p.iterancestors())
                scope = "tables" if (part_scope == "body" and in_table) else part_scope
                if scope not in scopes:
                    continue
                text = "".join(p.xpath(".//w:t/text()", namespaces=NS))
                if not include_empty and not text.strip():
                    continue
                style = p.find("./w:pPr/w:pStyle", NS)
                flags = [label for label, xp in STRUCTURE_XPATHS.items() if p.xpath(xp, namespaces=NS)]
                normalized = normalize_text(text, whitespace=True)
                if max_chars and len(normalized) > max_chars:
                    normalized = normalized[: max_chars - 1] + "…"
                rows.append({
                    "index": len(rows),
                    "scope": scope,
                    "part": name,
                    "style": style.get(f"{{{W}}}val") if style is not None else "",
                    "text": normalized,
                    "raw_text": text,
                    "flags": flags,
                    "has_numbering": p.find("./w:pPr/w:numPr", NS) is not None,
                    "has_straight_double_quote": '"' in text,
                    "has_straight_single_quote": "'" in text,
                })
    return rows
