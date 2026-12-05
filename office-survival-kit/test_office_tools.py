import json
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook
from pypdf import PdfReader
from reportlab.pdfgen import canvas
from office_tools import *

class Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
    def write(self,name,body):
        p=self.root/name
        p.write_text(body,encoding='utf-8')
        return p
    def xlsx(self,name,formula):
        p=self.root/name
        w=Workbook(); w.active['A1']=formula; w.active['A2']=7
        w.create_sheet('Hidden').sheet_state='hidden'; w.save(p); w.close()
        return p
    def pdf(self,name,text):
        p=self.root/name; c=canvas.Canvas(str(p)); c.drawString(60,500,text); c.showPage(); c.save(); return p
    def test_excelorcist(self):
        a=self.xlsx('a.xlsx','=SUM(#REF!)')
        self.assertEqual({r[2] for r in excelorcist(a)}, {'hidden_sheet','broken_reference','numeric_constant'})
    def test_crime_scene(self):
        a=self.xlsx('a.xlsx','=1+1'); b=self.xlsx('b.xlsx','=1+2')
        self.assertEqual(crime_scene(a,b)['changed_cells'],[['Sheet','A1',('f','=1+1'),('f','=1+2')]])
    def test_final(self):
        self.write('final_v7.txt','same'); self.write('copy.txt','same'); self.write('other.txt','different')
        self.assertEqual(final_final(self.root)['duplicates'],[['copy.txt','final_v7.txt']])
    def test_final_bad(self):
        with self.assertRaises(ValueError): final_final(self.root/'missing')
    def test_trust(self):
        a=self.write('a.csv','id,amount\na,1.01\nb,4\n'); b=self.write('b.csv','id,amount\na,1\nc,5\n')
        self.assertEqual(trust_me(a,b)['exceptions'],[['a','within_tolerance','0.01'],['b','only_left','4'],['c','only_right','5']])
    def test_trust_duplicate(self):
        a=self.write('a.csv','id,amount\na,1\na,2\n')
        with self.assertRaises(ValueError): trust_me(a,a)
    def test_pdf_pack(self):
        a=self.pdf('a.pdf','Alpha'); b=self.pdf('b.pdf','Beta'); out=self.root/'out.pdf'
        before=a.read_bytes(); pdf_frankenstein([a,b],out)
        r=PdfReader(out); self.assertEqual(len(r.pages),3); self.assertEqual(len(r.outline),2)
        self.assertIn('page 2',r.pages[0].extract_text()); self.assertIn('Alpha',r.pages[1].extract_text()); self.assertIn('Pack page 3',r.pages[2].extract_text()); self.assertEqual(a.read_bytes(),before)
        with self.assertRaises(FileExistsError): pdf_frankenstein([a,b],out)
    def test_pdf_bad(self):
        with self.assertRaises(ValueError): pdf_frankenstein([],self.root/'out.pdf')
    def test_translate(self):
        self.assertEqual(corporate_translator('Circle back and leverage synergies.'),'follow up and work together.')
        self.assertEqual(corporate_translator('abc ABCD',{'abc':'x'}),'x ABCD')
    def test_translate_bad(self):
        with self.assertRaises(ValueError): corporate_translator('hi',{'':'x'})
    def test_attachment(self):
        self.assertEqual(attachment_police('Attached. TODO tomorrow'),['attachment_mentioned_but_none_listed','possible_placeholder','relative_deadline','no_recipients_listed'])
        self.assertEqual(attachment_police('Attached.', ['a.pdf'], ['a@example.test']),[])
    def test_sample(self):
        a=self.write('a.csv','id,team\na,A\nb,A\nc,B\nd,B\n')
        x=ctrl_alt_audit(a,1,42,'team'); self.assertEqual(x,ctrl_alt_audit(a,1,42,'team')); self.assertEqual(x['population'],{'A':2,'B':2})
        self.assertEqual(len(x['samples']['A']),1)
        with self.assertRaises(ValueError): ctrl_alt_audit(a,3,42,'team')
    def test_sample_duplicate(self):
        a=self.write('a.csv','id\na\na\n')
        with self.assertRaises(ValueError): ctrl_alt_audit(a,1,0)
    def test_deadline(self):
        a=self.write('a.csv','task,due,hours,status\nA,2026-01-01,2,open\nB,2026-01-02,8,open\nC,2026-01-02,99,done\n')
        x=deadline_denial(a,'2026-01-02'); self.assertTrue(x[0]['overdue']); self.assertTrue(x[1]['cumulative_over_capacity']); self.assertEqual(len(x),2)
    def test_deadline_bad(self):
        a=self.write('a.csv','task,due,hours,status\nA,2026-01-01,-2,open\n')
        with self.assertRaises(ValueError): deadline_denial(a,'2026-01-02')
    def test_reply(self):
        a=self.write('a.json',json.dumps([{'body':'Why?','recipients':['a','b']},{'body':'Why?','recipients':['a']}]))
        self.assertEqual(reply_all_survivor(a,1),[[0,'many_recipients'],[0,'contains_question'],[1,'repeated_body'],[1,'contains_question']])
    def test_reply_bad(self):
        a=self.write('a.json','[{}]')
        with self.assertRaises(ValueError): reply_all_survivor(a)
    def test_money(self):
        a=self.write('a.csv','date,merchant,category,amount\n2026-01-01,Stream,Media,10\n2026-02-01,stream,Media,10\n2026-02-02,Shop,Food,-2\n')
        self.assertEqual(money_go(a),{'category_totals':{'Food':'-2','Media':'20'},'total':'18','possible_recurring':[['stream','10',2]]})
    def test_money_bad(self):
        a=self.write('a.csv','date,merchant,category,amount\n2026-01-01,X,Y,NaN\n')
        with self.assertRaises(ValueError): money_go(a)
    def test_cli(self):
        a=self.write('args.json','{"text":"circle back"}')
        self.assertEqual(main(['corporate-translator',str(a)]),0)

if __name__=='__main__': unittest.main()
