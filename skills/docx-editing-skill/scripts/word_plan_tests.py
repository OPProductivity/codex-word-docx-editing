"""Offline regression tests. Run with the DOCX skill interpreter, even while Word is open."""

from pathlib import Path
import tempfile, json
from docx import Document
import word_preview as V
from word_plan import parse


def main():
    checks = []

    def reject(label, fn, reason):
        try:
            fn()
        except (ValueError, RuntimeError) as e:
            assert reason.lower() in str(e).lower(), (label, e)
        else:
            raise AssertionError(label)
        checks.append(label)

    with tempfile.TemporaryDirectory() as work:
        p = Path(work) / "snapshot.docx"
        d = Document()
        for line in [
            "A  book",
            "A book",
            "Monday",
            "Tuesday",
            "concatenate",
            "A spare word.",
            "My copy of Winter Notes.",
            "Another Winter Notes.",
            "Read the book.",
            "Book ABC",
            "Left twin",
            "Right twin",
            "AB",
            "This note is final.",
            "A\u00a0book",
        ]:
            d.add_paragraph(line)
        d.add_table(1, 1).cell(0, 0).text = "tabletarget"
        d.save(p)

        def run(*edits):
            return V.describe(list(edits), p)["changes"]

        def bad(label, reason, *edits):
            reject(label, lambda: run(*edits), reason)

        for k, r in [
            ("new", '[{"old":"Monday","new":"a","new":"b"}]'),
            ("italic", '[{"spans":[{"italic":true,"italic":false}]}]'),
            ("track", '{"track":true,"track":false}'),
        ]:
            reject(k, lambda: V.load(r.encode()), "Duplicate JSON")
        for s in ["A book", "A  book", "A\u00a0book"]:
            bad(s, "whitespace", dict(old=s, italic=True))
        bad("fragment", "partial word", dict(old="cat", new="dog"))
        assert run(
            dict(old="cat", context="concatenate", new="dog", allowPartialWord=True)
        )[0]["warnings"]
        bad(
            "span fragment",
            "span splits",
            dict(old="concatenate", spans=[dict(text="cat", italic=True)]),
        )
        bad(
            "wrong context",
            "context",
            dict(old="twin", context="Left stone", italic=True),
        )
        bad("repeated", "matches", dict(old="twin", italic=True))
        assert (
            run(dict(old="twin", context="Right twin", italic=True))[0]["left"]
            == "Right "
        )
        bad("table", "structured", dict(old="tabletarget", italic=True))
        bad(
            "chain",
            "chained",
            dict(old="Monday", new="Tuesday"),
            dict(old="Tuesday", italic=True),
        )
        bad(
            "duplicate",
            "Duplicate anchor",
            dict(old="Monday", italic=True),
            dict(old="Monday", comment="x"),
        )
        bad(
            "overlap",
            "overlapping",
            dict(old="My copy", italic=True),
            dict(old="copy of", highlight="yellow"),
        )
        bad(
            "shared gap",
            "boundary",
            dict(old="Left ", insertAfter="x"),
            dict(old="twin", context="Left twin", insertBefore="y"),
        )
        bad("spelling", "highlight", dict(old="Monday", highlight=["yellow"]))
        bad("unsupported unicode", "literal", dict(old="Monday", new="ab\u00adcd"))
        bad(
            "wrong span",
            "Span missing",
            dict(old="Monday", new="Tuesday", spans=[dict(text="Monday", italic=True)]),
        )
        reject("track false", lambda: parse(dict(track=False, edits=[])), "inherit")
        bad("multiline", "literal", dict(old="Monday", new="line\nbreak"))
        bad(
            "two properties",
            "Separate",
            dict(old="Monday", insertAfter=" noon", italic=True),
        )
        assert run(dict(old="spare", delete=True))[0]["warnings"]
        assert not run(dict(old="spare ", delete=True))[0]["warnings"]
        assert run(dict(old="Monday", insertBefore="last"))[0]["warnings"]
        assert run(dict(old="Monday", new="Tuesday", italic=True))[0]["actions"] == 2
        assert (
            run(
                dict(
                    old="Winter Notes",
                    context="My copy of Winter Notes.",
                    italic=True,
                    highlight="yellow",
                    comment="Title?",
                )
            )[0]["actions"]
            == 3
        )
        assert (
            run(
                dict(
                    old="the book",
                    new="Winter Notes",
                    spans=[dict(text="Winter", italic=True)],
                )
            )[0]["actions"]
            == 2
        )
        raw = b'[{"old":"Monday","new":"Tuesday","italic":true}]'
        sha = V.digest(p.read_bytes())
        V.bind(p, p, sha)
        receipt = V.build(p, raw)
        V.verify(receipt, p, raw, p, sha)
        reject(
            "wrong path",
            lambda: V.verify(receipt, p.parent / "wrong.docx", raw, p, sha),
            "path",
        )
        reject(
            "wrong version",
            lambda: V.verify(receipt, p, raw, p, "different"),
            "version",
        )
        reject("changed plan", lambda: V.verify(receipt, p, raw + b" ", p, sha), "plan")
        reject(
            "changed report",
            lambda: V.verify(dict(receipt, actions=3), p, raw, p, sha),
            "preview",
        )
        p.write_bytes(b"changed")
        reject("changed snapshot", lambda: V.build(p, raw), "snapshot changed")
        print(
            "PASS",
            len(checks),
            "expected refusals plus positive targeting, spacing, budget and binding checks",
        )


if __name__ == "__main__":
    main()
