"""Read data-validation dropdowns and other validations from an xlsx."""
from __future__ import annotations

import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


@dataclass(frozen=True)
class Finding:
    sheet: str
    kind: str  # list, whole, decimal, date, textLength, custom, other
    ref: str
    source: str  # inline, range, name, formula, empty
    formula: str

    def line(self) -> str:
        return f"{self.sheet} {self.ref}: {self.kind}: {self.source}: {self.formula}"


def _sheet_targets(zf: zipfile.ZipFile) -> dict[str, str]:
    try:
        data = zf.read("xl/_rels/workbook.xml.rels")
    except KeyError:
        return {}
    root = ET.fromstring(data)
    out: dict[str, str] = {}
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rid = rel.attrib.get("Id") or rel.attrib.get("id") or ""
        target = rel.attrib.get("Target") or ""
        typ = rel.attrib.get("Type") or ""
        if "worksheet" not in typ and not target.startswith("worksheets/"):
            continue
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = "xl/" + target.lstrip("./")
        out[rid] = path
    return out


def _classify(formula: str) -> str:
    f = formula.strip()
    if f == "":
        return "empty"
    if len(f) >= 2 and f[0] == '"' and f[-1] == '"':
        return "inline"
    # A1, $A$1:$B$10, Sheet1!$A$1:$A$5
    if "!" in f or ":" in f or (f[:1].isalpha() and any(ch.isdigit() for ch in f)):
        if "!" in f or ":" in f or (f.replace("$", "").replace(":", "").isalnum() and any(ch.isdigit() for ch in f)):
            # named ranges are usually letters; A1-style has a digit
            body = f.replace("$", "").replace("'", "")
            if any(ch.isdigit() for ch in body):
                return "range"
    # function-like
    if "(" in f:
        return "formula"
    return "name"


def _text(el: ET.Element | None) -> str:
    if el is None:
        return ""
    parts = []
    if el.text:
        parts.append(el.text)
    for c in el:
        parts.append(_text(c))
        if c.tail:
            parts.append(c.tail)
    return "".join(parts).strip()


def scan(path: Path) -> list[Finding]:
    path = Path(path)
    if not zipfile.is_zipfile(path):
        raise ValueError(f"{path}: not a zip/xlsx file")
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        if "EncryptedPackage" in names:
            raise ValueError(f"{path}: encrypted workbooks are refused")
        if "xl/workbook.xml" not in names:
            raise ValueError(f"{path}: no xl/workbook.xml")
        rels = _sheet_targets(zf)
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: list[tuple[str, str]] = []
        for el in wb.iter():
            if _local(el.tag) == "sheet":
                name = el.attrib.get("name") or ""
                rid = el.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id") or el.attrib.get("id") or ""
                sheets.append((name, rels.get(rid, "")))
        findings: list[Finding] = []
        for name, target in sheets:
            if not target or target not in names:
                continue
            root = ET.fromstring(zf.read(target))
            for el in root.iter():
                loc = _local(el.tag)
                if loc != "dataValidation":
                    continue
                kind = el.attrib.get("type") or "other"
                ref = el.attrib.get("sqref") or ""
                formula = ""
                for child in el:
                    if _local(child.tag) == "formula1":
                        formula = _text(child)
                        break
                findings.append(Finding(name, kind, ref, _classify(formula), formula))
        return findings
