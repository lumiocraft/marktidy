import io
import os
import shutil
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout

from markwright import cli
from tests.builders import make_docx, make_pptx, paragraph


class CliTests(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.root)
        self.docx = make_docx(os.path.join(self.root, "notes.docx"), paragraph("Hello there"))

    def run_cli(self, argv):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = cli.main(argv)
        return code, out.getvalue(), err.getvalue()

    def test_writes_a_file_next_to_the_input(self):
        code, out, _ = self.run_cli([self.docx])
        target = os.path.join(self.root, "notes.md")
        self.assertEqual(code, 0)
        self.assertTrue(os.path.exists(target))
        self.assertIn("wrote", out)
        with open(target, encoding="utf-8") as handle:
            self.assertIn("Hello there", handle.read())

    def test_stdout_mode(self):
        code, out, _ = self.run_cli([self.docx, "--stdout"])
        self.assertEqual(code, 0)
        self.assertIn("Hello there", out)

    def test_out_directory(self):
        code, _, _ = self.run_cli([self.docx, "--out", os.path.join(self.root, "out")])
        self.assertEqual(code, 0)
        self.assertTrue(os.path.exists(os.path.join(self.root, "out", "notes.md")))

    def test_existing_file_needs_overwrite(self):
        open(os.path.join(self.root, "notes.md"), "w").close()
        code, _, err = self.run_cli([self.docx])
        self.assertEqual(code, 2)
        self.assertIn("--overwrite", err)

    def test_unsupported_type_is_skipped(self):
        path = os.path.join(self.root, "notes.txt")
        open(path, "w").close()
        code, _, err = self.run_cli([path])
        self.assertEqual(code, 0)
        self.assertIn("only .docx, .xlsx and .pptx", err)
        code, _, _ = self.run_cli([path, "--strict"])
        self.assertEqual(code, 1)

    def test_version_exits_zero(self):
        with self.assertRaises(SystemExit) as caught:
            self.run_cli(["--version"])
        self.assertEqual(caught.exception.code, 0)


if __name__ == "__main__":
    unittest.main()
