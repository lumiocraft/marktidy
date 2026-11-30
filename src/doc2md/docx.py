"""Word documents to Markdown."""

import zipfile

from .ooxml import DocumentError, W, collapse, paragraph_text, read_xml

HEADING_STYLES = {
    "Heading1": "#", "Heading2": "##", "Heading3": "###",
    "Heading4": "####", "Heading5": "#####", "Heading6": "######",
    "Title": "#",
}


def _style(element):
    properties = element.find(W + "pPr")
    if properties is None:
        return ""
    style = properties.find(W + "pStyle")
    return style.get(W + "val", "") if style is not None else ""


def _is_list_item(element):
    properties = element.find(W + "pPr")
    return properties is not None and properties.find(W + "numPr") is not None


def _table_rows(element):
    rows = []
    for row in element.findall(W + "tr"):
        cells = []
        for cell in row.findall(W + "tc"):
            text = " ".join(collapse(paragraph_text(paragraph, W + "t")) for paragraph in cell.findall(W + "p"))
            cells.append(collapse(text).replace("|", "\\|"))
        rows.append(cells)
    return rows


def _render_table(rows):
    if not rows:
        return []
    width = max(len(row) for row in rows)
    rows = [row + [""] * (width - len(row)) for row in rows]
    lines = ["| " + " | ".join(rows[0]) + " |", "|" + "|".join([" --- "] * width) + "|"]
    for row in rows[1:]:
        lines.append("| " + " | ".join(row) + " |")
    return lines


def to_markdown(path):
    try:
        archive = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as error:
        raise DocumentError("cannot open %s as a .docx file: %s" % (path, error))
    with archive:
        document = read_xml(archive, "word/document.xml")
        if document is None:
            raise DocumentError("%s has no word/document.xml, so it is not a Word document" % path)
        body = document.find(W + "body")
        if body is None:
            return ""
        lines = []
        for element in body:
            if element.tag == W + "p":
                text = collapse(paragraph_text(element, W + "t"))
                if not text:
                    continue
                style = _style(element)
                if style in HEADING_STYLES:
                    lines.append("%s %s" % (HEADING_STYLES[style], text))
                elif _is_list_item(element):
                    lines.append("- %s" % text)
                else:
                    lines.append(text)
                lines.append("")
            elif element.tag == W + "tbl":
                table = _render_table(_table_rows(element))
                if table:
                    lines.extend(table)
                    lines.append("")
        return "\n".join(lines).strip() + "\n"
