#!/usr/bin/env python3
"""Generate a valid .xlsx file for this project (no external deps).

Creates a minimal Office Open XML workbook containing one sheet named "Users"
with headers:
  ID, Name, Email, Phone, City, Status

The output is meant to be uploaded into the browser app in index.html.
"""

from __future__ import annotations

import datetime as _dt
import os
import zipfile
from dataclasses import dataclass


@dataclass(frozen=True)
class Cell:
    row: int  # 1-based
    col: int  # 1-based
    value: object


def _xml_escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def _col_name(col_index_1based: int) -> str:
    # 1 -> A, 26 -> Z, 27 -> AA
    n = col_index_1based
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(ord("A") + rem) + out
    return out


def _cell_ref(row: int, col: int) -> str:
    return f"{_col_name(col)}{row}"


def _worksheet_xml(rows: list[list[object]]) -> str:
    # Use inline strings to avoid sharedStrings.xml.
    # Numbers are written as numeric cells.
    sheet_rows = []
    for r_idx_0, row in enumerate(rows):
        r = r_idx_0 + 1
        cells_xml = []
        for c_idx_0, value in enumerate(row):
            c = c_idx_0 + 1
            r_ref = _cell_ref(r, c)
            if value is None:
                # empty cell
                cells_xml.append(f'<c r="{r_ref}"/>')
                continue

            # Booleans: store as inline string to keep things simple.
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cells_xml.append(f'<c r="{r_ref}"><v>{value}</v></c>')
            else:
                text = _xml_escape(str(value))
                # Preserve whitespace/newlines per OOXML spec with xml:space="preserve"
                cells_xml.append(
                    f'<c r="{r_ref}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'
                )

        sheet_rows.append(f'<row r="{r}">{"".join(cells_xml)}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheetData>{"".join(sheet_rows)}</sheetData>'
        '</worksheet>'
    )


def _content_types_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        '</Types>'
    )


def _rels_root_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
        'Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
        'Target="docProps/app.xml"/>'
        '</Relationships>'
    )


def _workbook_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets>'
        '<sheet name="Users" sheetId="1" r:id="rId1"/>'
        '</sheets>'
        '</workbook>'
    )


def _workbook_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        '</Relationships>'
    )


def _styles_xml() -> str:
    # Minimal stylesheet (avoid theme references).
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font></fonts>'
        '<fills count="2">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '</fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>'
    )


def _core_props_xml() -> str:
    now = _dt.datetime.utcnow().replace(microsecond=0).isoformat() + "Z"
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties '
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>xlsxToSql Sample</dc:title>'
        '<dc:creator>xlsxToSql</dc:creator>'
        '<cp:lastModifiedBy>xlsxToSql</cp:lastModifiedBy>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
        '</cp:coreProperties>'
    )


def _app_props_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<Application>xlsxToSql</Application>'
        '<DocSecurity>0</DocSecurity>'
        '<ScaleCrop>false</ScaleCrop>'
        '<HeadingPairs>'
        '<vt:vector size="2" baseType="variant">'
        '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>'
        '<vt:variant><vt:i4>1</vt:i4></vt:variant>'
        '</vt:vector>'
        '</HeadingPairs>'
        '<TitlesOfParts>'
        '<vt:vector size="1" baseType="lpstr">'
        '<vt:lpstr>Users</vt:lpstr>'
        '</vt:vector>'
        '</TitlesOfParts>'
        '<Company></Company>'
        '<LinksUpToDate>false</LinksUpToDate>'
        '<SharedDoc>false</SharedDoc>'
        '<HyperlinksChanged>false</HyperlinksChanged>'
        '<AppVersion>16.0000</AppVersion>'
        '</Properties>'
    )


def build_sample_rows() -> list[list[object]]:
    headers = ['ID', 'Name', 'Email', 'Phone', 'City', 'Status']
    data = [
        [1, "User 1", "user1@example.com", "555-1001", "New York", "Active"],
        [2, "O'Reilly", "oreilly@example.com", "555-1002", "Los Angeles", "Inactive"],
        [3, "Alice", "alice@example.com", "555-1003", "Chicago", "Pending"],
        [4, "Bob", "bob@example.com", "555-1004", "Houston", "Active"],
        [5, "Jane Doe", "jane.doe@example.com", "555-1005", "Phoenix", "Active"],
        [6, "Multi\nLine", "multiline@example.com", "555-1006", "New York", "Pending"],
        [7, "Emoji 🙂", "emoji@example.com", "555-1007", "Chicago", "Inactive"],
        [8, "Empty Email", "", "555-1008", "Houston", "Active"],
        [9, "Quoted \"Name\"", "quoted@example.com", "555-1009", "Phoenix", "Active"],
        [10, "Ampersand & Co", "amp@example.com", "555-1010", "Los Angeles", "Pending"],
    ]
    return [headers] + data


def write_xlsx(path: str, rows: list[list[object]]) -> None:
    parts: dict[str, str] = {
        '[Content_Types].xml': _content_types_xml(),
        '_rels/.rels': _rels_root_xml(),
        'xl/workbook.xml': _workbook_xml(),
        'xl/_rels/workbook.xml.rels': _workbook_rels_xml(),
        'xl/worksheets/sheet1.xml': _worksheet_xml(rows),
        'xl/styles.xml': _styles_xml(),
        'docProps/core.xml': _core_props_xml(),
        'docProps/app.xml': _app_props_xml(),
    }

    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, mode='w', compression=zipfile.ZIP_DEFLATED) as zf:
        for arcname, content in parts.items():
            zf.writestr(arcname, content)


def main() -> int:
    repo_root = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
    out_path = os.path.join(repo_root, 'samples', 'users_sample.xlsx')
    write_xlsx(out_path, build_sample_rows())
    print(f"Wrote: {out_path}")
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
