"""Spreadsheets to Markdown tables."""

import zipfile

from .ooxml import DocumentError, S, R, collapse, read_xml


def _shared_strings(archive):
    root = read_xml(archive, "xl/sharedStrings.xml")
    if root is None:
        return []
    strings = []
    for item in root.findall(S + "si"):
        strings.append("".join(node.text or "" for node in item.iter(S + "t")))
    return strings


def _sheet_paths(archive):
    """Return [(sheet name, zip path)] in workbook order."""
    workbook = read_xml(archive, "xl/workbook.xml")
    if workbook is None:
        raise DocumentError("no xl/workbook.xml, so this is not an Excel file")
    relationships = read_xml(archive, "xl/_rels/workbook.xml.rels")
    targets = {}
    if relationships is not None:
        for relation in relationships:
            targets[relation.get("Id")] = relation.get("Target", "")
    sheets = []
    container = workbook.find(S + "sheets")
    for sheet in (container if container is not None else []):
        name = sheet.get("name", "Sheet")
        target = targets.get(sheet.get(R + "id"), "")
        if not target:
            continue
        path = target[1:] if target.startswith("/") else "xl/" + target
        sheets.append((name, path))
    return sheets


def _cell_value(cell, shared):
    kind = cell.get("t")
    if kind == "inlineStr":
        return "".join(node.text or "" for node in cell.iter(S + "t"))
    value = cell.find(S + "v")
    if value is None or value.text is None:
        return ""
    text = value.text
    if kind == "s":
        try:
            return shared[int(text)]
        except (ValueError, IndexError):
            return ""
    return text


def _column_index(reference):
    letters = "".join(character for character in reference if character.isalpha())
    index = 0
    for character in letters:
        index = index * 26 + (ord(character.upper()) - 64)
    return max(0, index - 1)


def to_markdown(path):
    try:
        archive = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as error:
        raise DocumentError("cannot open %s as a .xlsx file: %s" % (path, error))
    with archive:
        shared = _shared_strings(archive)
        blocks = []
        for name, sheet_path in _sheet_paths(archive):
            sheet = read_xml(archive, sheet_path)
            if sheet is None:
                continue
            rows = []
            for row in sheet.iter(S + "row"):
                values = {}
                for cell in row.findall(S + "c"):
                    values[_column_index(cell.get("r", "A1"))] = collapse(_cell_value(cell, shared))
                if not any(values.values()):
                    continue
                width = max(values) + 1
                rows.append([values.get(index, "").replace("|", "\\|") for index in range(width)])
            if not rows:
                continue
            width = max(len(row) for row in rows)
            rows = [row + [""] * (width - len(row)) for row in rows]
            blocks.append("## %s" % name)
            blocks.append("")
            blocks.append("| " + " | ".join(rows[0]) + " |")
            blocks.append("|" + "|".join([" --- "] * width) + "|")
            for row in rows[1:]:
                blocks.append("| " + " | ".join(row) + " |")
            blocks.append("")
        return "\n".join(blocks).strip() + "\n" if blocks else ""
