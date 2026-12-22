"""Write a formatted .xlsx file with the standard library only (no openpyxl needed)."""
import re
import zipfile
from xml.sax.saxutils import escape, quoteattr

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
PLAIN, HEADER, FLAGGED, LINK = 0, 1, 2, 3  # positions in cellXfs below

STYLES = f"""{HEAD}<styleSheet xmlns="{MAIN}">
<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
<font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/></font></fonts>
<fills count="4"><fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="4">
<xf applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf fontId="1" fillId="2" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf fillId="3" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf fontId="2" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""


def column_letter(n):
    letters = ""
    while n:
        n, rest = divmod(n - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def cell(ref, value, style):
    if isinstance(value, int):
        return f'<c r="{ref}" s="{style}"><v>{value}</v></c>'
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", str(value))[:32000]
    return (f'<c r="{ref}" s="{style}" t="inlineStr"><is>'
            f'<t xml:space="preserve">{escape(text)}</t></is></c>')


def sheet(header, rows, widths, flag_column=None, link_column=None, table=True):
    """Return (sheet xml, relationships xml or None)."""
    body, links, rels = [], [], []
    for r, values in enumerate([header, *rows], 1):
        cells = []
        for c, value in enumerate(values, 1):
            ref, style = f"{column_letter(c)}{r}", PLAIN
            if r == 1:
                style = HEADER
            elif header[c - 1] == flag_column and value != "ok":
                style = FLAGGED
            elif header[c - 1] == link_column and value:
                style = LINK
                rels.append(f'<Relationship Id="rId{len(rels) + 1}" Type="{REL}/hyperlink" '
                            f'Target={quoteattr(value)} TargetMode="External"/>')
                links.append(f'<hyperlink ref="{ref}" r:id="rId{len(rels)}"/>')
            cells.append(cell(ref, value, style))
        body.append(f'<row r="{r}">{"".join(cells)}</row>')
    cols = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
                   for i, w in enumerate(widths, 1))
    view = '<sheetView workbookViewId="0">'
    if table:
        view += '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
    last = f"{column_letter(len(header))}{len(rows) + 1}"
    xml = (f'{HEAD}<worksheet xmlns="{MAIN}" xmlns:r="{REL}">'
           '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
           f'<sheetViews>{view}</sheetView></sheetViews><cols>{cols}</cols>'
           f'<sheetData>{"".join(body)}</sheetData>'
           + (f'<autoFilter ref="A1:{last}"/>' if table else "")
           + (f'<hyperlinks>{"".join(links)}</hyperlinks>' if links else "")
           + '<pageSetup orientation="landscape" fitToHeight="0"/></worksheet>')
    rel_xml = f'{HEAD}<Relationships xmlns="{PKG}/relationships">{"".join(rels)}</Relationships>'
    return xml, rel_xml if rels else None


def write_workbook(path, sheets):
    """sheets: list of (name, (sheet xml, relationships xml or None))."""
    sheet_type = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    numbers = range(1, len(sheets) + 1)
    files = {
        "[Content_Types].xml": f'{HEAD}<Types xmlns="{PKG}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{sheet_type}sheet.main+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{sheet_type}styles+xml"/>'
            + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                      f'ContentType="{sheet_type}worksheet+xml"/>' for i in numbers) + "</Types>",
        "_rels/.rels": f'{HEAD}<Relationships xmlns="{PKG}/relationships"><Relationship Id="rId1" '
            f'Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'{HEAD}<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
            + "".join(f'<sheet name={quoteattr(sheets[i - 1][0])} sheetId="{i}" r:id="rId{i}"/>'
                      for i in numbers) + "</sheets></workbook>",
        "xl/_rels/workbook.xml.rels": f'{HEAD}<Relationships xmlns="{PKG}/relationships">'
            + "".join(f'<Relationship Id="rId{i}" Type="{REL}/worksheet" '
                      f'Target="worksheets/sheet{i}.xml"/>' for i in numbers)
            + f'<Relationship Id="rId{len(sheets) + 1}" Type="{REL}/styles" Target="styles.xml"/>'
              "</Relationships>",
        "xl/styles.xml": STYLES,
    }
    for i, (_, (xml, rels)) in enumerate(sheets, 1):
        files[f"xl/worksheets/sheet{i}.xml"] = xml
        if rels:
            files[f"xl/worksheets/_rels/sheet{i}.xml.rels"] = rels
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in files.items():
            z.writestr(name, content)
    tmp.replace(path)
