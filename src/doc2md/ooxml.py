"""Small helpers for reading the XML inside an Office file."""

import re
import zipfile
import xml.etree.ElementTree as ElementTree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


class DocumentError(Exception):
    pass


def read_xml(archive, name):
    try:
        data = archive.read(name)
    except KeyError:
        return None
    try:
        return ElementTree.fromstring(data)
    except ElementTree.ParseError as error:
        raise DocumentError("%s is not valid XML: %s" % (name, error))


def paragraph_text(element, text_tag):
    """Join every text run under a paragraph element."""
    return "".join(node.text or "" for node in element.iter(text_tag))


def escape(text):
    """Escape the characters Markdown treats specially at the start of a line."""
    return re.sub(r"([\\`*_{}\[\]<>|])", r"\\\1", text)


def collapse(text):
    return re.sub(r"\s+", " ", text).strip()
