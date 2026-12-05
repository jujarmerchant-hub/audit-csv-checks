import contextlib
import io
from pathlib import Path
import tempfile
import unittest
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from pdf_tools import merge, extract, rotate, text_export, form_fields, fill_form, parse_pages, main


class PDFTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.a = self.root / "a.pdf"
        self.b = self.root / "b.pdf"
        for path, labels in [(self.a, ["Alpha", "Beta", "Gamma"]), (self.b, ["Delta"])]:
            c = canvas.Canvas(str(path))
            for label in labels:
                c.drawString(72, 720, label)
                c.showPage()
            c.save()
        self.form = self.root / "form.pdf"
        c = canvas.Canvas(str(self.form))
        c.drawString(72, 720, "Name:")
        c.acroForm.textfield(name="name", x=120, y=710, width=200, height=22, maxlen=25)
        c.showPage()
        c.save()
        self.out = self.root / "out.pdf"

    def texts(self, path):
        return [p.extract_text().strip() for p in PdfReader(path).pages]

    def test_merge_order(self):
        self.assertEqual(self.texts(merge([self.a, self.b], self.out)), ["Alpha", "Beta", "Gamma", "Delta"])

    def test_extract_order(self):
        self.assertEqual(self.texts(extract(self.a, self.out, "3,1-2")), ["Gamma", "Alpha", "Beta"])

    def test_invalid_ranges(self):
        for spec in ("0", "4", "3-1", "1,1", "", "1-2-3", "a"):
            with self.subTest(spec=spec), self.assertRaises(ValueError):
                parse_pages(spec, 3)

    def test_rotation(self):
        before = self.a.read_bytes()
        rotate(self.a, self.out, "2", 90)
        self.assertEqual([p.rotation for p in PdfReader(self.out).pages], [0, 90, 0])
        self.assertEqual(self.a.read_bytes(), before)

    def test_bad_rotation(self):
        with self.assertRaises(ValueError):
            rotate(self.a, self.out, "1", 45)

    def test_text(self):
        output = text_export(self.a, self.root / "out.txt")
        self.assertIn("--- Page 2 ---\nBeta", output.read_text())

    def test_fields(self):
        self.assertEqual(form_fields(self.form)["name"]["type"], "/Tx")

    def test_fill_and_appearance(self):
        before = self.form.read_bytes()
        fill_form(self.form, self.out, {"name": "Alex Example"})
        self.assertEqual(form_fields(self.out)["name"]["value"], "Alex Example")
        widget = PdfReader(self.out).pages[0]["/Annots"][0].get_object()
        self.assertIn(b"Alex Example", widget["/AP"]["/N"].get_data())
        self.assertEqual(self.form.read_bytes(), before)

    def test_bad_fields(self):
        for values in ({"wrong": "x"}, {"name": 3}, {"name": "x"*26}, {}):
            with self.subTest(values=values), self.assertRaises(ValueError):
                fill_form(self.form, self.out, values)
        self.assertFalse(self.out.exists())

    def test_overwrite(self):
        self.out.write_bytes(b"keep")
        with self.assertRaises(FileExistsError):
            merge([self.a, self.b], self.out)
        self.assertEqual(self.out.read_bytes(), b"keep")
        with self.assertRaises(ValueError):
            extract(self.a, self.a, "1")

    def test_form_page_operation_rejected(self):
        with self.assertRaises(ValueError):
            extract(self.form, self.out, "1")

    def test_encrypted_rejected(self):
        path = self.root / "encrypted.pdf"
        writer = PdfWriter(clone_from=str(self.a))
        writer.encrypt("secret")
        writer.write(path)
        with self.assertRaises(ValueError):
            extract(path, self.out, "1")

    def test_cli(self):
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(main(["extract", str(self.a), "--pages", "1", "-o", str(self.out)]), 0)
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(main(["extract", str(self.a), "--pages", "0", "-o", str(self.out)]), 2)

if __name__ == "__main__":
    unittest.main()
