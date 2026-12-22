"""Small .xlsx exporter using only Python's standard library.

This helper keeps Excel internals separate from the linguistic extraction code.
Values are always written as text or numbers (never executable formulas).
"""
from __future__ import annotations

import re
import textwrap
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CTRL = re.compile(r'[\x00-\x08\x0B\x0C\x0E-\x1F]')


def xml(value: object) -> str:
    """Escape text for OOXML, dropping invalid XML control characters."""
    return escape(CTRL.sub('', str(value)), {'"': '&quot;', "'": '&apos;'})


def excel_column(number: int) -> str:
    """Convert 1-based column numbers to Excel letters (1 -> A)."""
    letters = ''
    while number:
        number, digit = divmod(number - 1, 26)
        letters = chr(65 + digit) + letters
    return letters


def width_for(column: str) -> int:
    if column in {'left_context', 'right_context'}:
        return 52
    if column == 'field':
        return 30
    if column == 'meaning':
        return 42
    if column == 'rule_or_source':
        return 78
    if column in {'origin', 'values_or_example'}:
        return 36
    if column in {'sent_id', 'review_flags', 'grew_patterns'}:
        return 30
    if column in {'pivot', 'subj_form', 'obj_form'}:
        return 19
    return min(32, max(14, len(column) + 5))


def workbook_xml(sheets) -> str:
    names = ''.join(f'<sheet name="{xml(name)}" sheetId="{i}" r:id="rId{i}"/>'
                    for i, (name, _, _) in enumerate(sheets, 1))
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets>{names}</sheets></workbook>')


def styles_xml() -> str:
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<styleSheet xmlns="{NS}">'
            '<fonts count="2"><font><sz val="10"/><name val="Aptos"/></font>'
            '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Aptos"/></font></fonts>'
            '<fills count="3"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FF24415E"/></patternFill></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFill="1" '
            'applyFont="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/>'
            '</xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" '
            'applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf></cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>')


def save_sheet(archive: ZipFile, index: int, columns: list[str], rows) -> None:
    """Write one worksheet directly into the ZIP without holding its XML in memory."""
    dictionary = 'rule_or_source' in columns
    sheet_path = f'xl/worksheets/sheet{index}.xml'
    last_column = excel_column(len(columns))
    last_row = len(rows) + 1
    col_defs = ''.join(
        f'<col min="{i}" max="{i}" width="{width_for(name)}" customWidth="1"/>'
        for i, name in enumerate(columns, 1)
    )

    with archive.open(sheet_path, 'w', force_zip64=True) as out:
        def send(text: str) -> None:
            out.write(text.encode('utf-8'))

        send(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             f'<worksheet xmlns="{NS}">'
             f'<dimension ref="A1:{last_column}{last_row}"/>'
             '<sheetViews><sheetView workbookViewId="0">'
             '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
             '</sheetView></sheetViews>'
             '<sheetFormatPr defaultRowHeight="18"/>'
             f'<cols>{col_defs}</cols><sheetData>')
        for row_number, row in enumerate([dict(zip(columns, columns)), *rows], 1):
            # All cells of the header row use a dark fill and white text.
            header = row_number == 1
            height = 30 if header else 0
            if dictionary and not header:
                # Keep the full rule visible in the data dictionary.
                lines = max(len(textwrap.wrap(str(row[c]), width_for(c) - 5)) for c in columns)
                height = min(405, 16 * lines + 8)
            row_size = f' ht="{height}" customHeight="1"' if height else ''
            send(f'<row r="{row_number}"{row_size}>')
            for col_index, column in enumerate(columns, 1):
                cell_ref = f'{excel_column(col_index)}{row_number}'
                value = row.get(column, '')
                if value is None or value == '':
                    continue
                style = ' s="1"' if header else ' s="2"' if dictionary else ''
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    send(f'<c r="{cell_ref}"{style}><v>{value}</v></c>')
                else:
                    # Inline strings prevent formula execution in Excel.
                    send(f'<c r="{cell_ref}"{style} t="inlineStr">'
                         f'<is><t xml:space="preserve">{xml(value)}</t></is></c>')
            send('</row>')
        send(f'</sheetData><autoFilter ref="A1:{last_column}{last_row}"/></worksheet>')


def save_workbook(path: Path, sheets: list[tuple[str, list[str], list[dict]]]) -> None:
    """Create one valid XLSX containing the given (name, columns, rows) sheets."""
    path.parent.mkdir(parents=True, exist_ok=True)
    content_types = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                     '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
                     '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
                     '<Default Extension="xml" ContentType="application/xml"/>',
                     '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
                     '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    for i in range(1, len(sheets) + 1):
        content_types.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                             'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    content_types.append('</Types>')

    with ZipFile(path, 'w', ZIP_DEFLATED, compresslevel=6) as archive:
        archive.writestr('[Content_Types].xml', ''.join(content_types))
        archive.writestr('_rels/.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>')
        archive.writestr('xl/workbook.xml', workbook_xml(sheets))
        rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
        for i in range(1, len(sheets) + 1):
            rels.append(f'<Relationship Id="rId{i}" '
                        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                        f'Target="worksheets/sheet{i}.xml"/>')
        rels.append(f'<Relationship Id="rId{len(sheets)+1}" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                    'Target="styles.xml"/></Relationships>')
        archive.writestr('xl/_rels/workbook.xml.rels', ''.join(rels))
        archive.writestr('xl/styles.xml', styles_xml())
        for i, (_, columns, rows) in enumerate(sheets, 1):
            save_sheet(archive, i, columns, rows)
