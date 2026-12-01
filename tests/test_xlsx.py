import os
import shutil
import tempfile
import unittest

from markwright.xlsx import to_markdown
from tests.builders import make_xlsx


class XlsxTests(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.root)

    def test_sheet_becomes_a_table(self):
        path = make_xlsx(
            os.path.join(self.root, "s.xlsx"),
            "Scores",
            [[("shared", 0), ("shared", 1)], [("shared", 2), 10], [("shared", 3), 7]],
            shared=("Name", "Score", "Ada", "Linus"),
        )
        markdown = to_markdown(path)
        self.assertIn("## Scores", markdown)
        self.assertIn("| Name | Score |", markdown)
        self.assertIn("| Ada | 10 |", markdown)

    def test_numbers_stay_numbers(self):
        path = make_xlsx(os.path.join(self.root, "n.xlsx"), "Numbers", [[("shared", 0), 42]])
        self.assertIn("42", to_markdown(path))

    def test_empty_sheet_is_skipped(self):
        path = make_xlsx(os.path.join(self.root, "e.xlsx"), "Empty", [])
        self.assertEqual(to_markdown(path), "")


if __name__ == "__main__":
    unittest.main()
