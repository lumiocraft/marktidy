import os
import shutil
import tempfile
import unittest

from markwright.ooxml import DocumentError
from markwright.pptx import to_markdown
from tests.builders import make_pptx


class PptxTests(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.root)

    def test_slides_in_order(self):
        path = make_pptx(
            os.path.join(self.root, "d.pptx"),
            [["Quarterly plan", "Grow by doing less"], ["Next steps", "Ship on Friday"]],
        )
        markdown = to_markdown(path)
        self.assertLess(markdown.index("## Slide 1"), markdown.index("## Slide 2"))
        self.assertIn("Grow by doing less", markdown)

    def test_no_slides(self):
        import zipfile

        path = os.path.join(self.root, "none.pptx")
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr("hello.txt", "hi")
        with self.assertRaises(DocumentError):
            to_markdown(path)


if __name__ == "__main__":
    unittest.main()
