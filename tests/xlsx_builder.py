"""Build a minimal xlsx with data validations."""
from __future__ import annotations

import zipfile
from pathlib import Path

CT = """<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

WB = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Orders" sheetId="1" r:id="rId1"/>
  </sheets>
  <definedNames>
    <definedName name="StatusList">Orders!$D$1:$D$3</definedName>
  </definedNames>
</workbook>
"""

WB_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>
"""

SHEET = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Status</t></is></c><c r="D1" t="inlineStr"><is><t>open</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t></t></is></c><c r="D2" t="inlineStr"><is><t>held</t></is></c></row>
    <row r="3"><c r="D3" t="inlineStr"><is><t>done</t></is></c></row>
  </sheetData>
  {validations}
</worksheet>
"""

VALIDATIONS = """  <dataValidations count="3">
    <dataValidation type="list" sqref="A2:A20" allowBlank="1">
      <formula1>"open,held,done"</formula1>
    </dataValidation>
    <dataValidation type="list" sqref="B2:B20">
      <formula1>$D$1:$D$3</formula1>
    </dataValidation>
    <dataValidation type="list" sqref="C2:C20">
      <formula1>StatusList</formula1>
    </dataValidation>
  </dataValidations>
"""


def build(dest: Path, *, with_validations: bool = True) -> Path:
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    sheet = SHEET.format(validations=VALIDATIONS if with_validations else "")
    parts = {
        "[Content_Types].xml": CT,
        "_rels/.rels": ROOT_RELS,
        "xl/workbook.xml": WB,
        "xl/_rels/workbook.xml.rels": WB_RELS,
        "xl/worksheets/sheet1.xml": sheet,
    }
    with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
    return dest
