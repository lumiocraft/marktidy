# marktidy

Turn Word, Excel and PowerPoint files into Markdown, with no dependencies.

Office documents are zipped XML. Most converters pull in a stack of libraries to read them; `marktidy` reads the zip and the XML itself, so it installs in a second and runs anywhere Python runs. Word headings become `#` headings, lists become `-` items, tables become Markdown tables, Excel sheets become one table each, and slides become sections.

![marktidy converting a Word file and an Excel sheet to Markdown](docs/terminal.png)

The two example files in `examples/` were made by LibreOffice and read back by `marktidy`; that is the run in the screenshot.

## Install

```sh
python3 -m pip install git+https://github.com/lumiocraft/marktidy
```

Or from a checkout:

```sh
PYTHONPATH=src python3 -m marktidy report.docx --stdout
```

Python 3.8 or newer. Nothing outside the standard library.

## Use

```sh
marktidy notes.docx                 # writes notes.md next to it
marktidy report.docx --stdout       # print instead
marktidy *.docx *.xlsx --out md/    # write everything into md/
marktidy report.docx --overwrite    # replace an existing .md
```

Real output. These files were made by LibreOffice, then read back:

```
$ marktidy examples/notes.docx examples/scores.xlsx --stdout
# Lumio notes

This is an intro paragraph with some text.

## Heading two

- First point
- Second point with bold text

| Task | Owner |
| --- | --- |
| Ship release | Lumio |
| Write docs | Ahmed |

## scores

| Team | Points | Status |
| --- | --- | --- |
| Lumio | 42 | Done |
| Ahmed | 17 | In progress |
| Nadia | 9 | Blocked |
```

## What it converts

**Word (`.docx`)**

- paragraphs, in document order
- `Title` and `Heading 1`-`Heading 6` styles to `#`-`######`
- numbered and bulleted list paragraphs to `-` items
- tables to Markdown tables, with `|` escaped inside cells
- empty paragraphs dropped

**Excel (`.xlsx`)**

- every sheet to its own `## Sheet name` section and table
- shared strings, inline strings and numbers
- empty rows and empty sheets skipped
- ragged rows padded to the widest row

**PowerPoint (`.pptx`)**

- one `## Slide N` section per slide, in slide order
- every text frame paragraph, in order

## Options

| Option | What it does |
| --- | --- |
| `--out DIR` | write the Markdown files here instead of next to the inputs |
| `--stdout` | print the Markdown, write nothing |
| `--overwrite` | replace an existing `.md` file |
| `--strict` | exit 1 when a file is skipped for its type |
| `--version` | print the version |

## Exit codes

| Code | Meaning |
| --- | --- |
| 0 | every supported file was converted |
| 1 | a file was skipped because of its type, with `--strict` |
| 2 | a file could not be read |

## Limits

- Text formatting inside a paragraph is flattened: bold, italic, colours and fonts are lost, because Markdown has no reliable equivalent.
- Images, charts, comments, footnotes, headers and footers are not extracted. Images are skipped rather than turned into broken links.
- Only `.docx`, `.xlsx` and `.pptx` are read. The old binary formats (`.doc`, `.xls`, `.ppt`) are not zip files and are refused with a message.
- Word list numbering restarts are not reproduced; every list item becomes a `-` at the same level.
- Excel formulas are read as their cached values, not as formulas.

## Tests

```sh
PYTHONPATH=src python3 -m unittest discover -s tests -v
```

17 tests. The Office fixtures are built byte by byte in `tests/builders.py`, so the readers are tested against the real zip layout. The README example was also checked against files produced by LibreOffice.

## License

MIT

---

Made by Lumiocraft - https://github.com/lumiocraft
