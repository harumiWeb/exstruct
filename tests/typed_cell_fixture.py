"""Deterministic stored-value workbook fixture for Issue #167."""

from __future__ import annotations

from pathlib import Path
from typing import Literal
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT = "http://schemas.openxmlformats.org/package/2006/content-types"


def make_typed_cell_workbook(
    path: Path, *, date_system: Literal["1900", "1904"] = "1900"
) -> Path:
    """Write a small fixed-timestamp XLSX with source types and cache states."""
    parts = {
        "[Content_Types].xml": f'''<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="{_CT}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>''',
        "_rels/.rels": f'''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="{_PKG}">
  <Relationship Id="rId1" Type="{_REL}/officeDocument" Target="xl/workbook.xml"/>
</Relationships>''',
        "xl/workbook.xml": f'''<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="{_MAIN}" xmlns:r="{_REL}">
  <workbookPr date1904="{1 if date_system == "1904" else 0}"/>
  <sheets><sheet name="Probe" sheetId="1" r:id="rId1"/></sheets>
</workbook>''',
        "xl/_rels/workbook.xml.rels": f'''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="{_PKG}">
  <Relationship Id="rId1" Type="{_REL}/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="{_REL}/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="{_REL}/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>''',
        "xl/styles.xml": f'''<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="{_MAIN}">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
    <numFmt numFmtId="165" formatCode="hh:mm:ss"/>
    <numFmt numFmtId="166" formatCode="[h]:mm:ss"/>
    <numFmt numFmtId="167" formatCode="00000"/>
  </numFmts>
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>''',
        "xl/sharedStrings.xml": f'''<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="{_MAIN}" count="13" uniqueCount="13">
  <si><t>00123</t></si>
  <si><t>NA</t></si>
  <si><t>PO-00123</t></si>
  <si><t>N/A</t></si>
  <si><t>NULL</t></si>
  <si><t xml:space="preserve"> NA </t></si>
  <si><t>01.20</t></si>
  <si><t>+123</t></si>
  <si><t>1E3</t></si>
  <si><r><t>rich </t></r><r><t>string</t></r><rPh sb="0" eb="1"><t>ignored</t></rPh></si>
  <si><t>sampled</t></si>
  <si><t>merged</t></si>
  <si><t>#N/A</t></si>
</sst>''',
        "xl/worksheets/sheet1.xml": f'''<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="{_MAIN}" xmlns:r="{_REL}">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>label</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>0</v></c>
      <c r="B2" s="1"><v>123</v></c>
      <c r="C2"><v>123</v></c>
      <c r="D2" t="s"><v>1</v></c>
      <c r="F2" t="s"><v>2</v></c>
      <c r="G2" t="s"><v>3</v></c>
      <c r="H2" t="s"><v>4</v></c>
      <c r="I2" t="s"><v>5</v></c>
      <c r="J2"><v>0</v></c>
      <c r="K2" t="s"><v>6</v></c>
      <c r="L2" t="s"><v>7</v></c>
      <c r="M2" t="s"><v>8</v></c>
      <c r="N2" t="e"><v>#N/A</v></c>
    </row>
    <row r="4">
      <c r="A4" t="s"><v>9</v></c>
      <c r="B4" t="e"><v>#N/A</v></c>
      <c r="C4" t="inlineStr"><is><t></t></is></c>
      <c r="D4" t="inlineStr"><is><t xml:space="preserve">   </t></is></c>
      <c r="E4" t="b"><v>1</v></c>
      <c r="F4" t="b"><v>0</v></c>
      <c r="G4"><f>1+1</f><v>2</v></c>
      <c r="H4" t="str"><f>""</f><v></v></c>
      <c r="I4"><f>1+2</f></c>
      <c r="J4" s="2"><v>45292</v></c>
      <c r="K4" s="3"><v>0.5</v></c>
      <c r="L4" s="4"><v>1.5</v></c>
      <c r="M4" t="d"><v>2026-01-02T03:04:05</v></c>
      <c r="N4" t="s"><v>12</v></c>
      <c r="O4" t="e"><f>NA()</f><v>#N/A</v></c>
    </row>
    <row r="6"><c r="D6" t="s"><v>11</v></c></row>
    <row r="1000"><c r="A1000" t="s"><v>10</v></c></row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="D6:E6"/></mergeCells>
  <hyperlinks><hyperlink ref="A2" r:id="rId1"/></hyperlinks>
</worksheet>''',
        "xl/worksheets/_rels/sheet1.xml.rels": f'''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="{_PKG}">
  <Relationship Id="rId1" Type="{_REL}/hyperlink" Target="https://example.test/product/00123" TargetMode="External"/>
</Relationships>''',
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as archive:
        for name, text in sorted(parts.items()):
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            archive.writestr(info, text.encode("utf-8"))
    return path
