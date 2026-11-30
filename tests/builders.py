"""Build tiny Office files for the tests, byte by byte."""

import zipfile

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def make_docx(path, body):
    document = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document xmlns:w="%s"><w:body>%s</w:body></w:document>' % (W, body)
    )
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", document)
    return path


def paragraph(text, style=None, list_item=False):
    properties = ""
    if style:
        properties += '<w:pStyle w:val="%s"/>' % style
    if list_item:
        properties += "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>"
    prefix = "<w:pPr>%s</w:pPr>" % properties if properties else ""
    return '<w:p>%s<w:r><w:t>%s</w:t></w:r></w:p>' % (prefix, text)


def table(rows):
    cells = []
    for row in rows:
        inner = "".join(
            '<w:tc><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:tc>' % value for value in row
        )
        cells.append("<w:tr>%s</w:tr>" % inner)
    return "<w:tbl>%s</w:tbl>" % "".join(cells)


def make_xlsx(path, sheet_name, rows, shared=("Name", "Score")):
    workbook = (
        '<?xml version="1.0"?>'
        '<workbook xmlns="%s" xmlns:r="%s"><sheets>'
        '<sheet name="%s" sheetId="1" r:id="rId1"/></sheets></workbook>' % (S, R, sheet_name)
    )
    relationships = (
        '<?xml version="1.0"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )
    shared_xml = (
        '<?xml version="1.0"?><sst xmlns="%s" count="%d" uniqueCount="%d">%s</sst>'
        % (S, len(shared), len(shared), "".join("<si><t>%s</t></si>" % value for value in shared))
    )
    sheet_rows = []
    for row_index, row in enumerate(rows, start=1):
        cells = []
        for column_index, value in enumerate(row):
            reference = "%s%d" % (chr(65 + column_index), row_index)
            if isinstance(value, tuple) and value[0] == "shared":
                cells.append('<c r="%s" t="s"><v>%d</v></c>' % (reference, value[1]))
            else:
                cells.append('<c r="%s"><v>%s</v></c>' % (reference, value))
        sheet_rows.append('<row r="%d">%s</row>' % (row_index, "".join(cells)))
    sheet = '<?xml version="1.0"?><worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>' % (
        S,
        "".join(sheet_rows),
    )
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/_rels/workbook.xml.rels", relationships)
        archive.writestr("xl/sharedStrings.xml", shared_xml)
        archive.writestr("xl/worksheets/sheet1.xml", sheet)
    return path


def make_pptx(path, slides):
    with zipfile.ZipFile(path, "w") as archive:
        for index, lines in enumerate(slides, start=1):
            paragraphs = "".join(
                '<a:p><a:r><a:t>%s</a:t></a:r></a:p>' % line for line in lines
            )
            slide = (
                '<?xml version="1.0"?><p:sld xmlns:a="%s" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                "<p:cSld><p:spTree>%s</p:spTree></p:cSld></p:sld>" % (A, paragraphs)
            )
            archive.writestr("ppt/slides/slide%d.xml" % index, slide)
    return path
