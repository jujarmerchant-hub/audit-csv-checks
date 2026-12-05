import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook
from excel_tools.core import merge, split, compare, clean, inventory
from excel_tools.__main__ import main

class ToolsTest(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)
    def write(self, name, rows):
        path = self.folder / name
        book = Workbook()
        for row in rows: book.active.append(row)
        book.save(path)
        book.close()
        return path
    def output(self, name="out.xlsx"):
        return self.folder / name
    def read(self, path, sheet):
        book = load_workbook(path)
        try: return list(book[sheet].values)
        finally: book.close()
    def test_merge(self):
        a=self.write("a.xlsx",[["ID","Amount"],[1,5]])
        b=self.write("b.xlsx",[["ID","Amount"],[2,8]])
        out=merge([a,b],self.output())
        self.assertEqual(self.read(out,"Merged"),[("_source_file","ID","Amount"),("a.xlsx",1,5),("b.xlsx",2,8)])
    def test_merge_schema(self):
        a=self.write("a.xlsx",[["ID"],[1]])
        b=self.write("b.xlsx",[["Different"],[2]])
        with self.assertRaises(ValueError): merge([a,b],self.output())
        self.assertFalse(self.output().exists())
    def test_split(self):
        a=self.write("a.xlsx",[["ID","Team"],[1,"East/West"],[2,"East:West"],[3,None]])
        out=split(a,self.output(),"Team")
        rows=self.read(out,"Split summary")
        self.assertEqual(len(rows),4)
        self.assertEqual(len({r[2] for r in rows[1:]}),3)
        self.assertEqual(sum(r[3] for r in rows[1:]),3)
    def test_compare(self):
        a=self.write("a.xlsx",[["ID","Amount"],[1,5],[2,7]])
        b=self.write("b.xlsx",[["ID","Amount"],[1,6],[3,8]])
        out=compare(a,b,self.output(),"ID")
        self.assertEqual(self.read(out,"Changed cells")[1:],[(1,"Amount",5,6)])
        self.assertEqual(self.read(out,"Only left")[1:],[(2,7)])
        self.assertEqual(self.read(out,"Only right")[1:],[(3,8)])
    def test_duplicate_key(self):
        a=self.write("a.xlsx",[["ID"],[1],[1]])
        b=self.write("b.xlsx",[["ID"],[1]])
        with self.assertRaises(ValueError): compare(a,b,self.output(),"ID")
    def test_clean(self):
        a=self.write("a.xlsx",[["Name","Amount"],[" A ",1],["A",1],[None,None],["B",2]])
        out=clean(a,self.output(),deduplicate=True)
        self.assertEqual(self.read(out,"Cleaned")[1:],[("A",1),("B",2)])
        self.assertIn(("Duplicate rows removed",1),self.read(out,"Cleanup summary"))
    def test_clean_preserves_duplicates_by_default(self):
        a=self.write("a.xlsx",[["ID"],[1],[1]])
        self.assertEqual(len(self.read(clean(a,self.output()),"Cleaned")),3)
    def test_formula_rejection_and_inventory(self):
        a=self.write("a.xlsx",[["Amount"],["=1+1"]])
        with self.assertRaises(ValueError): clean(a,self.output())
        out=inventory([a],self.output())
        self.assertEqual(self.read(out,"Inventory")[1][6],1)
    def test_literal_formula_like_text(self):
        a=self.write("a.xlsx",[["Text"],[" =1+1"]])
        out=clean(a,self.output())
        book=load_workbook(out)
        try:
            self.assertEqual(book["Cleaned"]["A2"].value,"=1+1")
            self.assertEqual(book["Cleaned"]["A2"].data_type,"s")
        finally: book.close()
    def test_no_overwrite(self):
        a=self.write("a.xlsx",[["ID"],[1]])
        b=self.write("out.xlsx",[["Keep"]])
        original=b.read_bytes()
        with self.assertRaises(ValueError): clean(a,b)
        self.assertEqual(b.read_bytes(),original)
    def test_no_inplace(self):
        a=self.write("a.xlsx",[["ID"],[1]])
        before=a.read_bytes()
        with self.assertRaises(ValueError): clean(a,a)
        self.assertEqual(a.read_bytes(),before)
    def test_cli(self):
        a=self.write("a.xlsx",[["ID"],[1]])
        self.assertEqual(main(["inventory",str(a),"-o",str(self.output())]),0)
        self.assertTrue(self.output().exists())

if __name__ == "__main__": unittest.main()
