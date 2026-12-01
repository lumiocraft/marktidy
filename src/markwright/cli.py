"""Command line entry point."""

import argparse
import os
import sys

from . import __version__
from .docx import to_markdown as docx_to_markdown
from .ooxml import DocumentError
from .pptx import to_markdown as pptx_to_markdown
from .xlsx import to_markdown as xlsx_to_markdown

DESCRIPTION = "Turn Word, Excel and PowerPoint files into Markdown, with no dependencies."
CONVERTERS = {".docx": docx_to_markdown, ".xlsx": xlsx_to_markdown, ".pptx": pptx_to_markdown}
EPILOG = """exit codes:
  0  every file was converted
  1  a file was skipped because of its type (with --strict)
  2  a file could not be read
"""


def build_parser():
    parser = argparse.ArgumentParser(
        prog="markwright",
        description=DESCRIPTION,
        epilog=EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("files", nargs="+", help=".docx, .xlsx or .pptx files")
    parser.add_argument("--out", metavar="DIR", help="write the Markdown files here (default: next to each input)")
    parser.add_argument("--stdout", action="store_true", help="print the Markdown instead of writing files")
    parser.add_argument("--overwrite", action="store_true", help="replace an existing .md file")
    parser.add_argument("--strict", action="store_true", help="exit 1 when a file is skipped for its type")
    parser.add_argument("--version", action="version", version="markwright " + __version__)
    return parser


def main(argv=None):
    args = build_parser().parse_args(argv)
    failures = 0
    skipped = 0
    printed = False
    for path in args.files:
        suffix = os.path.splitext(path)[1].lower()
        converter = CONVERTERS.get(suffix)
        if converter is None:
            sys.stderr.write("markwright: skipping %s: only .docx, .xlsx and .pptx are supported\n" % path)
            skipped += 1
            continue
        try:
            markdown = converter(path)
        except DocumentError as error:
            sys.stderr.write("markwright: %s\n" % error)
            failures += 1
            continue
        if args.stdout:
            if printed:
                sys.stdout.write("\n")
            sys.stdout.write(markdown)
            printed = True
            continue
        target = os.path.join(args.out, os.path.basename(path)) if args.out else path
        target = os.path.splitext(target)[0] + ".md"
        if os.path.exists(target) and not args.overwrite:
            sys.stderr.write("markwright: %s exists, use --overwrite\n" % target)
            failures += 1
            continue
        if args.out:
            os.makedirs(args.out, exist_ok=True)
        with open(target, "w", encoding="utf-8") as handle:
            handle.write(markdown)
        print("wrote %s" % target)

    if failures:
        return 2
    if args.strict and skipped:
        return 1
    return 0
