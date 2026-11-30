from pathlib import Path
from xlsx_lists.scan import scan

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert scan(EX / "clean.xlsx") == []


def test_lists():
    findings = scan(EX / "lists.xlsx")
    assert len(findings) == 3
    sources = {f.source for f in findings}
    assert sources == {"inline", "range", "name"}
    kinds = {f.kind for f in findings}
    assert kinds == {"list"}
    inline = next(f for f in findings if f.source == "inline")
    assert "open,held,done" in inline.formula
    assert inline.ref == "A2:A20"
