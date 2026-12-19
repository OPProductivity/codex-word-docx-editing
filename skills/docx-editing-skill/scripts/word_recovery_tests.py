"""Local verification without opening Word. Only fresh synthetic data in the test directory."""
import io
import uuid
from pathlib import Path
from unittest.mock import patch
import tempfile
from docx import Document
import word_recovery as v
import live_word as lw


def test(base):
    def example(content):
        buf = io.BytesIO()
        d = Document()
        d.add_paragraph(content)
        d.save(buf)
        return buf.getvalue()

    def refusal(fn):
        try:
            fn()
        except (RuntimeError, OSError):
            return
        raise AssertionError("Expected refusal")

    path = base / "Memo.docx"
    path.write_bytes(example("one"))
    (base / "With Codex").mkdir()
    first = path.read_bytes()
    other = example("two")
    saved, h = v.store(path, first, lw.check_package)
    assert saved.is_relative_to(base / "With Codex" / "Word recovery")
    assert saved.read_bytes() == first and saved.stat().st_nlink == 1
    assert v.store(path, first, lw.check_package) == (saved, h)
    alt, h2 = v.store(path, other, lw.check_package)
    assert alt != saved and h != h2 and alt.read_bytes() == other
    assert v.store(path, first, lw.check_package) == (saved, h)
    assert len(list(base.rglob("snapshot.docx"))) == 2
    assert v.store(base / "Memo two.docx", first, lw.check_package)[0] != saved
    assert len(list(base.rglob("snapshot.docx"))) == 3
    saved.write_bytes(b"synthetic damaged backup")
    refusal(lambda: v.store(path, first, lw.check_package))
    assert saved.read_bytes() == b"synthetic damaged backup"
    directory = base / uuid.uuid4().hex
    directory.mkdir()
    temp = directory / "trial.docx"
    temp.write_bytes(first)
    events = []
    def log(event, **kw):
        events.append(event)

    def verify():
        v.verify(alt, h2)
    with patch.object(v, "_recycle", side_effect=PermissionError("blocked")) as recycle:
        assert not v.recycle_duplicate(temp, h2, verify, log)
        assert not v.recycle_duplicate(temp, h, lambda: v.verify(saved, h), log)
        assert not v.recycle_duplicate(path, h, verify, log)
        assert not v.recycle_duplicate(alt, h2, verify, log)
        assert not recycle.called
        assert not v.recycle_duplicate(temp, h, verify, log)
        assert recycle.call_count == 1
        assert temp.read_bytes() == first
    assert events == ["retention warning"] * 5 and path.read_bytes() == first
    print("PASS version reuse, distinct states, document separation, damaged archive, "
          "changed file, failed witness, wrong names, unavailable Recycle Bin")


if __name__ == "__main__":
    with tempfile.TemporaryDirectory(prefix="docx-recovery-test-") as work:
        test(Path(work).resolve())
