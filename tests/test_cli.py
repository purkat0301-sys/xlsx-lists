import json
from pathlib import Path
from xlsx_lists.cli import main

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert main([str(EX / "clean.xlsx")]) == 0


def test_lists(capsys):
    assert main([str(EX / "lists.xlsx"), "--format", "json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["lists"] == 3


def test_missing():
    assert main(["/no/file.xlsx"]) == 2
