import unittest
from tempfile import TemporaryDirectory
from unittest.mock import patch
from pypdf import PdfWriter
from openpyxl import load_workbook
from invoice_review import ROOT, process, classify, parse, Path

class ReviewTests(unittest.TestCase):
    def test_batch(self):
        import shutil
        with TemporaryDirectory() as tmp:
            folder=Path(tmp)/"input"
            shutil.copytree(ROOT/"samples",folder)
            output,_=process(folder)
            w=load_workbook(output)
            good=list(w["Accepted"].values)[1:]
            bad=list(w["Review"].values)[1:]
            self.assertEqual((len(good),len(bad)),(18,6))
            self.assertEqual(sorted(r[0] for r in good+bad),[f"{i:02}.pdf" for i in range(1,25)])
            self.assertEqual([r[6] for r in bad[1:3]],[1210,1320])
            self.assertEqual([r[7] for r in bad],["Duplicate of 01.pdf"]+["Conflicting or incomplete ID group"]*2+["Invalid date","Missing Tax","Subtotal + tax differs from total"])
            self.assertEqual(sum(r[6] for r in good),11385)
    def test_unreadable(self):
        with TemporaryDirectory() as tmp:
            paths=[Path(tmp)/f"{i}.pdf" for i in range(3)]
            for i in range(2):
                w=PdfWriter()
                w.add_blank_page(100,100)
                if i:w.encrypt("sample")
                w.write(paths[i])
            paths[2].write_bytes(b"%PDF-1.4\n%%EOF")
            rows=classify(paths+[ROOT/"samples"/"01.pdf"])
            self.assertEqual(sum(bool(r[2]) for r in rows),3)
            self.assertEqual({r[2][0].split(":")[0] for r in rows if r[2]},
                             {"No text / OCR required","Encrypted PDF","Unreadable PDF"})
    def test_different_suppliers(self):
        with patch("invoice_review.read_pdf",side_effect=[({"Invoice ID":"X","Supplier":s},[]) for s in ("A","B")]):
            self.assertFalse(any(r[2] for r in classify([Path("1"),Path("2")])))
    def test_duplicate_labels(self):
        self.assertIn("Ambiguous Tax",parse("Tax: USD 0.00\nTax: USD 0.00")[1])
    def test_currency(self):
        self.assertIn("Check currency or format: Total",parse("Total: EUR 5.00")[1])
    def test_no_files(self):
        with TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError):process(Path(tmp))
if __name__=="__main__":
    unittest.main()
