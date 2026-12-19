"""Plan validation and Word body / review comparison. No COM activation."""

from zipfile import ZipFile
from lxml import etree as ET
import hashlib

COLORS = {
    "none": 0,
    "black": 1,
    "blue": 2,
    "turquoise": 3,
    "brightGreen": 4,
    "pink": 5,
    "red": 6,
    "yellow": 7,
    "white": 8,
    "darkBlue": 9,
    "teal": 10,
    "green": 11,
    "violet": 12,
    "darkRed": 13,
    "darkYellow": 14,
    "gray50": 15,
    "gray25": 16,
}
FIELDS = {"italic", "highlight", "comment", "strike"}
MAX_ANCHORS = 16
MAX_WRITES = 32


def need(test, msg):
    if not test:
        raise ValueError(msg)


def chars(s):
    return len(s.encode("utf-16le")) // 2


def literal(v):
    return (
        isinstance(v, str)
        and v.strip()
        and all(c.isprintable() or c == "\xa0" for c in v)
    )


def parse(value):
    if isinstance(value, list):
        value = {"edits": value}
    need(
        isinstance(value, dict) and set(value) <= {"track", "edits"},
        "Use edits and optional track",
    )
    track = value.get("track", "inherit")
    need(
        track == "inherit" or track is True,
        "Only inherit or true. Never disable tracking.",
    )
    edits = value.get("edits")
    need(
        isinstance(edits, list) and 0 < len(edits) <= MAX_ANCHORS,
        f"Expected 1 to {MAX_ANCHORS} anchors",
    )
    result = []
    budget = 0
    for entry in edits:
        need(isinstance(entry, dict), "Expected an edit object")
        e = entry.copy()
        if "context" in e:
            ctx = e.pop("context")
            need(
                literal(ctx) and literal(e.get("old")) and unique(ctx, e["old"]),
                "context must contain old exactly once",
            )
        if "allowPartialWord" in e:
            need(
                e.pop("allowPartialWord") is True
                and "context" in entry
                and entry["context"] != entry["old"],
                "Intentional fragments require allowPartialWord true and wider original context",
            )
        special = (
            set(e).intersection({"delete", "insertAfter", "insertBefore"})
            if isinstance(e, dict)
            else set()
        )
        if special:
            op = next(iter(special))
            need(
                set(e) == {"old", op} and literal(e["old"]),
                "Separate insert or delete from formatting",
            )
            if op == "delete":
                need(e[op] is True, "Use delete true")
            else:
                need(literal(e[op]), "Missing insertion text")
            result.append((e["old"], "" if op == "delete" else e[op], [], op))
            budget += 1
            continue
        need(
            isinstance(e, dict) and set(e) <= {"old", "new", "spans"} | FIELDS,
            "Unknown edit field",
        )
        a = e.get("old")
        b = e.get("new", a)
        need(literal(a) and literal(b), "Single paragraph literal anchors only")
        need(
            "spans" not in e or not FIELDS.intersection(e),
            "Use either whole or span properties",
        )
        spans = e.get(
            "spans",
            [dict(text=b, **{k: e[k] for k in FIELDS if k in e})]
            if FIELDS.intersection(e)
            else [],
        )
        need(isinstance(spans, list) and (a != b or spans), "Empty edit")
        specs = []
        budget += int(a != b)
        for span in spans:
            need(
                isinstance(span, dict)
                and set(span) <= {"text"} | FIELDS
                and FIELDS.intersection(span),
                "Bad span",
            )
            token = span.get("text")
            need(literal(token) and unique(b, token), "Span missing or repeated")
            if "italic" in span:
                need(type(span["italic"]) is bool, "Boolean italic required")
            if "strike" in span:
                need(type(span["strike"]) is bool, "Boolean strike required")
            if "highlight" in span:
                need(
                    isinstance(span["highlight"], str) and span["highlight"] in COLORS,
                    "Unknown highlight",
                )
            if "comment" in span:
                need(
                    literal(span["comment"]) and len(span["comment"]) <= 2000,
                    "Use a short plain comment",
                )
            budget += len(FIELDS.intersection(span))
            specs.append((chars(b[: b.index(token)]), chars(token), span))
        specs.sort(key=lambda t: t[0])
        need(
            all(p[0] + p[1] <= q[0] for p, q in zip(specs, specs[1:])),
            "Overlapping spans",
        )
        result.append((a, b, specs, "standard"))
    need(
        budget <= MAX_WRITES,
        f"More than {MAX_WRITES} planned content changes. Split before starting.",
    )
    return track, result


def unique(s, needle):
    return s.find(needle) >= 0 and s.find(needle) == s.rfind(needle)


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def body(xml):
    # Compare visible text, typography, review markup and comment boundaries.
    # Ignore run splits, proofing flags, timestamps and generated identifiers.
    values = []
    run = None
    for el in xml.iter():
        t = el.tag
        if t == W + "r":
            pr = el.find(W + "rPr")
            run = (
                tuple(
                    sorted(
                        (p.tag, p.get(W + "val", "1"))
                        for p in pr
                        if p.tag
                        in {
                            W + k
                            for k in (
                                "i",
                                "b",
                                "u",
                                "strike",
                                "dstrike",
                                "highlight",
                                "color",
                                "sz",
                                "rStyle",
                                "vertAlign",
                            )
                        }
                    )
                )
                if pr is not None
                else ()
            )
        elif t in (W + "t", W + "delText", W + "instrText"):
            key = (t, run)
            if values and values[-1][0] == key:
                values[-1] = (key, values[-1][1] + (el.text or ""))
            else:
                values.append((key, el.text or ""))
        elif t in (
            W + "ins",
            W + "del",
            W + "rPrChange",
            W + "pPrChange",
            W + "commentRangeStart",
            W + "commentRangeEnd",
            W + "commentReference",
            W + "p",
            W + "br",
            W + "tab",
        ):
            values.append((t, el.get(W + "author", "")))
    return hashlib.sha256(repr(values).encode()).hexdigest()


def bookmarks(xml):
    """Return a stable main-story layout and the paragraphs unsafe for edits.

    Word can renumber IDs on save. Pair by ID, compare by name, paragraph
    and offset. Only collapsed, visible markers at the start are eligible.
    """
    starts, ends, names, blocked = {}, {}, set(), set()
    points = {W + "bookmarkStart", W + "bookmarkEnd"}
    text = {W + tag for tag in ("t", "delText", "instrText", "delInstrText")}
    units = {W + tag for tag in ("tab", "br", "cr", "noBreakHyphen", "softHyphen",
                                 "drawing", "object", "sym", "fldChar", "footnoteReference",
                                 "endnoteReference", "commentReference")}
    layout = []
    for n, par in enumerate(xml.iter(W + "p"), 1):
        offset = 0
        for el in par.iter():
            if el.tag in text:
                offset += len(el.text or "")
            elif el.tag in units:
                offset += 1
            elif el.tag in points:
                if next(el.iterancestors(W + "p"), None) is not par:
                    continue
                key = el.get(W + "id")
                need(key is not None, "Missing bookmark ID")
                if el.tag == W + "bookmarkStart":
                    name = el.get(W + "name", "")
                    need(name and key not in starts and name.casefold() not in names,
                         "Missing or duplicate bookmark")
                    names.add(name.casefold())
                    starts[key] = (name, n, offset, el)
                else:
                    need(key in starts and key not in ends, "Unpaired bookmark end")
                    ends[key] = (n, offset, el)
    need(len(starts) == len(ends) and
         len(starts) + len(ends) == sum(1 for el in xml.iter() if el.tag in points),
         "Unsupported bookmark outside paragraph or unmatched bookmark")
    for key, (name, start, left, a) in starts.items():
        end, right, b = ends[key]
        layout.append((name, start, left, end, right))
        if (start != end or left or right or name.startswith("_")
                or a.getparent().tag != W + "p" or a.getnext() is not b
                or a.get(W + "colFirst") is not None or a.get(W + "colLast") is not None):
            blocked.update(range(start, end + 1))
    return tuple(sorted(layout)), blocked


def saved_bookmarks(path):
    with ZipFile(path) as z:
        return bookmarks(ET.fromstring(z.read("word/document.xml")))[0]


def fingerprint(d):
    x = ET.fromstring(d.Content.WordOpenXML.encode("utf8"))
    b = x.find(".//" + W + "document/" + W + "body")
    need(b is not None, "Missing main story")
    return body(b), bookmarks(b)[0]


def package(path):
    with ZipFile(path) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        cs = (
            ET.fromstring(z.read("word/comments.xml"))
            if "word/comments.xml" in z.namelist()
            else []
        )
        return body(doc), bookmarks(doc)[0], sorted(
            (c.get(W + "author"), "".join(t.text or "" for t in c.iter(W + "t")))
            for c in cs
        )
