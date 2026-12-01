import os
import shutil
import tempfile
import unittest

from markwright.docx import to_markdown
from markwright.ooxml import DocumentError
from tests.builders import make_docx, paragraph, table


class DocxTests(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.root)

    def test_headings_paragraphs_and_lists(self):
        path = make_docx(
            os.path.join(self.root, "a.docx"),
            paragraph("Title of the thing", style="Title")
            + paragraph("Intro paragraph.")
            + paragraph("A heading", style="Heading2")
            + paragraph("First point", list_item=True)
            + paragraph("Second point", list_item=True),
        )
        markdown = to_markdown(path)
        self.assertIn("# Title of the thing", markdown)
        self.assertIn("## A heading", markdown)
        self.assertIn("- First point", markdown)
        self.assertIn("Intro paragraph.", markdown)

    def test_table(self):
        path = make_docx(
            os.path.join(self.root, "t.docx"),
            table([["Name", "Score"], ["Ada", "10"]]),
        )
        markdown = to_markdown(path)
        self.assertIn("| Name | Score |", markdown)
        self.assertIn("| Ada | 10 |", markdown)

    def test_pipe_in_cell_is_escaped(self):
        path = make_docx(os.path.join(self.root, "p.docx"), table([["a|b", "c"]]))
        self.assertIn("a\\|b", to_markdown(path))

    def test_empty_body(self):
        path = make_docx(os.path.join(self.root, "e.docx"), "")
        self.assertEqual(to_markdown(path), "\n")

    def test_not_a_zip(self):
        path = os.path.join(self.root, "bad.docx")
        with open(path, "w", encoding="utf-8") as handle:
            handle.write("not a zip")
        with self.assertRaises(DocumentError):
            to_markdown(path)

    def test_zip_without_document(self):
        import zipfile

        path = os.path.join(self.root, "empty.docx")
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr("hello.txt", "hi")
        with self.assertRaises(DocumentError):
            to_markdown(path)


if __name__ == "__main__":
    unittest.main()


class JoinBlocksTests(unittest.TestCase):
    def test_consecutive_list_items_are_not_split_by_blank_lines(self):
        from markwright.docx import _join_blocks

        text = _join_blocks(
            [
                ("paragraph", "## Steps"),
                ("list", "- one"),
                ("list", "- two"),
                ("paragraph", "Done."),
            ]
        )
        self.assertEqual(text, "## Steps\n\n- one\n- two\n\nDone.\n")

    def test_a_table_stays_separated_from_surrounding_text(self):
        from markwright.docx import _join_blocks

        text = _join_blocks([("paragraph", "Intro"), ("paragraph", "| a |\n| --- |"), ("paragraph", "Outro")])
        self.assertEqual(text, "Intro\n\n| a |\n| --- |\n\nOutro\n")
