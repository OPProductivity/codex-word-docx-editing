"""Local, exact-text preview shared by CLI validation and live execution."""

from pathlib import Path
import json, hashlib, re, os, unicodedata
from zipfile import ZipFile
from lxml import etree as ET
import word_plan as wp
from word_plan import W, need


def digest(data):
    return hashlib.sha256(data).hexdigest()


def norm(path):
    return os.path.normcase(os.path.abspath(path))


def load(data):
    def strict(pairs):
        obj = {}
        for k, v in pairs:
            need(
                k not in obj,
                f"Duplicate JSON key {k!r}. Combine properties explicitly.",
            )
            obj[k] = v
        return obj

    return json.loads(data.decode("utf-8-sig"), object_pairs_hook=strict)


def rows(value):
    return value if isinstance(value, list) else value["edits"]


def collapse(s):
    return re.sub(r"\s+", " ", s).strip()


def offsets(s, needle):
    start = 0
    while (j := s.find(needle, start)) >= 0:
        yield j
        start = j + 1


def index(body, edit):
    a = edit["old"]
    key = edit.get("context", a)
    need(
        wp.unique(body, key),
        "Missing or repeated literal anchor/context. Check raw text and surrounding words.",
    )
    return body.index(key) + key.index(a)


def word(c):
    return bool(c) and (
        c.isalnum() or c == "_" or unicodedata.category(c).startswith("M")
    )


def partial(t, i, j):
    return (i > 0 and word(t[i - 1]) and word(t[i])) or (
        j < len(t) and word(t[j - 1]) and word(t[j])
    )


def paragraphs(file):
    with ZipFile(file) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
    controls = {
        W + "tab": "\t",
        W + "br": "\n",
        W + "cr": "\n",
        W + "noBreakHyphen": "\u2011",
        W + "softHyphen": "\xad",
    }
    active = set()
    blocked = {
        W + k
        for k in (
            "fldSimple",
            "fldChar",
            "instrText",
            "hyperlink",
            "drawing",
            "sdt",
            "footnoteReference",
            "endnoteReference",
            "txbxContent",
        )
    }
    _, blocked_marks = wp.bookmarks(doc)
    for n, p in enumerate(doc.iter(W + "p"), 1):
        if any(a.tag == W + "txbxContent" for a in p.iterancestors()):
            continue
        buf = []
        protected = []
        pos = 0
        unsafe = n in blocked_marks or any(a.tag in {W + "tbl", W + "sdt"} for a in p.iterancestors())
        for el in p.iter():
            if el.tag in blocked:
                unsafe = True
            if el.tag in (
                W + "commentRangeStart",
                W + "commentRangeEnd",
                W + "commentReference",
            ):
                protected.append((pos, pos))
                if el.tag == W + "commentRangeStart":
                    active.add(el.get(W + "id"))
                if el.tag == W + "commentRangeEnd":
                    active.discard(el.get(W + "id"))
            if el.tag not in controls and el.tag not in (W + "t", W + "delText"):
                continue
            content = controls.get(el.tag, el.text or "")
            run = el.getparent()
            if (
                active
                or any(
                    a.tag in (W + "ins", W + "del", W + "moveFrom", W + "moveTo")
                    for a in el.iterancestors()
                )
                or any(
                    run.find(W + "rPr/" + W + k) is not None
                    for k in ("vanish", "webHidden", "rPrChange")
                )
            ):
                protected.append((pos, pos + len(content)))
            buf.append(content)
            pos += len(content)
        yield n, "".join(buf), unsafe, protected


def validate_set(value):
    edits = rows(value)
    keys = set()
    for e in edits:
        key = e.get("context", e["old"])
        need(
            (key, e["old"]) not in keys,
            "Duplicate anchor. Combine formatting on one edit.",
        )
        keys.add((key, e["old"]))
        for other in edits:
            if other is e:
                continue
            produced = other.get(
                "new", other.get("insertAfter", other.get("insertBefore", ""))
            )
            if produced != other["old"] and e["old"] in produced:
                need(
                    "context" in e,
                    "Possible chained reference. Combine changes on new, or specify context for the original occurrence.",
                )


def describe(value, source):
    track, items = wp.parse(value)
    validate_set(value)
    data = list(paragraphs(source))
    edits = rows(value)
    protected = {n: q for n, _, _, q in data}
    plans = []
    actions = 0
    occupied = {}
    gaps = set()
    for num, (e, (a, b, specs, op)) in enumerate(zip(edits, items), 1):
        key = e.get("context", a)
        matches = [(n, t, bad, k) for n, t, bad, _ in data for k in offsets(t, key)]
        need(
            len(matches) == 1,
            f"Edit {num}: {len(matches)} exact matches. Use unique literal context in one paragraph.",
        )
        n, t, bad, k = matches[0]
        need(not bad, f"Edit {num}: structured paragraph or table. Use staged review.")
        i = k + key.index(a)
        j = i + len(a)
        need(
            all(j < l or i > r for l, r in protected[n]),
            f"Edit {num}: touches review markup or hidden text.",
        )
        # Compare actual positions with whitespace-insensitive alternatives, including overlapping ones.
        fuzzy = collapse(key)
        count = sum(1 for _, line, _, _ in data for _ in offsets(collapse(line), fuzzy))
        need(
            count == 1,
            f"Edit {num}: ambiguous after whitespace normalization. Supply distinguishing context.",
        )
        need(
            not partial(t, i, j) or e.get("allowPartialWord") is True,
            f"Edit {num}: partial word. Use whole words or explicitly confirm intentional fragment with context.",
        )
        for l, r in occupied.setdefault(n, []):
            need(j <= l or i >= r, f"Edit {num}: overlapping original ranges.")
        occupied[n].append((i, j))
        if op.startswith("insert"):
            gap = (n, i if op == "insertBefore" else j)
            need(gap not in gaps, "Two insertions at one boundary. Combine them.")
            gaps.add(gap)
        new = {"insertBefore": b + a, "insertAfter": a + b}.get(op, b)
        left, right = t[max(0, i - 55) : i], t[j : j + 55]
        warnings = []
        for token in e.get("spans", []):
            s = b.index(token["text"])
            need(
                not partial(b, s, s + len(token["text"]))
                or e.get("allowPartialWord") is True,
                f"Edit {num}: span splits a word. Review the exact span.",
            )
        if a != new:
            x, y = left + new + right, len(left)
            for edge in {y, y + len(new)}:
                if 0 < edge < len(x) and (
                    (x[edge - 1].isspace() and x[edge].isspace())
                    or (word(x[edge - 1]) and word(x[edge]))
                ):
                    warnings.append(
                        "Check joined words or doubled spaces at edit boundary."
                    )
            if op.startswith("insert") and new.strip():
                edge = len(b) if op == "insertBefore" else len(a)
                if (word(new[edge - 1]) and word(new[edge])) or (
                    new[edge - 1].isspace() and new[edge].isspace()
                ):
                    warnings.append("Check spacing between insertion and anchor.")
        if e.get("allowPartialWord"):
            warnings.append("Intentional partial word requested. Verify manually.")
        cost = int(op != "standard" or a != b) + sum(
            len(wp.FIELDS.intersection(v)) for _, _, v in specs
        )
        actions += cost
        plans.append(
            dict(
                edit=num,
                paragraph=n,
                offset=i,
                left=left,
                before=a,
                after=new,
                right=right,
                annotations=[v for _, _, v in specs],
                actions=cost,
                warnings=sorted(set(warnings)),
            )
        )
    # Resolve the full paragraph in execution order so adjacent edits are visible together.
    combined = []
    for n, line, _, _ in data:
        if len(occupied.get(n, [])) < 2:
            continue
        proposed = line
        for row in sorted(
            (c for c in plans if c["paragraph"] == n),
            key=lambda c: c["offset"],
            reverse=True,
        ):
            i = row["offset"]
            proposed = proposed[:i] + row["after"] + proposed[i + len(row["before"]) :]
        combined.append(dict(paragraph=n, after=proposed))
    return dict(track=track, actions=actions, changes=plans, combined=combined)


def bind(snapshot, path, sha):
    meta = dict(source=norm(path), sha256=sha)
    snapshot.with_name("source.json").write_text(
        json.dumps(meta, indent=2), encoding="utf8"
    )


def build(snapshot, raw):
    need(
        snapshot.name == "snapshot.docx", "Use snapshot.docx from the snapshot command."
    )
    meta = load(snapshot.with_name("source.json").read_bytes())
    need(
        meta["sha256"] == digest(snapshot.read_bytes()),
        "Snapshot changed. Inspect before replanning.",
    )
    return dict(
        version=1, **meta, plan_sha256=digest(raw), **describe(load(raw), snapshot)
    )


def verify(receipt, path, raw, original, sha):
    need(receipt.get("source") == norm(path), "Preview target path differs.")
    need(
        receipt.get("sha256") == sha,
        "Document version changed since planning. Review the new text.",
    )
    expected = dict(
        version=1,
        source=norm(path),
        sha256=sha,
        plan_sha256=digest(raw),
        **describe(load(raw), original),
    )
    need(
        receipt == expected,
        "Plan or preview changed. Inspect a fresh preview before applying.",
    )
