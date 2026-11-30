"""Presentations to Markdown."""

import re
import zipfile

from .ooxml import A, DocumentError, collapse, read_xml

SLIDE_RE = re.compile(r"ppt/slides/slide(\d+)\.xml$")


def _slide_number(path):
    match = SLIDE_RE.search(path)
    return int(match.group(1)) if match else 0


def to_markdown(path):
    try:
        archive = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as error:
        raise DocumentError("cannot open %s as a .pptx file: %s" % (path, error))
    with archive:
        names = [name for name in archive.namelist() if SLIDE_RE.search(name)]
        if not names:
            raise DocumentError("%s has no slides, so it is not a presentation" % path)
        blocks = []
        for name in sorted(names, key=_slide_number):
            slide = read_xml(archive, name)
            if slide is None:
                continue
            blocks.append("## Slide %d" % _slide_number(name))
            blocks.append("")
            for paragraph in slide.iter(A + "p"):
                text = collapse("".join(node.text or "" for node in paragraph.iter(A + "t")))
                if text:
                    blocks.append(text)
                    blocks.append("")
        return "\n".join(blocks).strip() + "\n"
