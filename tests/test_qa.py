import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Font
from pptx import Presentation
from pptx.util import Inches
from reportlab.pdfgen.canvas import Canvas

ROOT = Path(__file__).resolve().parents[1]
QA = ROOT/'skills/document-qa/scripts/qa.py'


def sample(path, size):
    sizes = [11,11,size]
    if path.suffix == '.docx':
        d = Document()
        for n in sizes:
            d.add_paragraph().add_run('Budget').font.size = Pt(n)
        d.save(path)
    elif path.suffix == '.xlsx':
        d = Workbook()
        d.active.append(['Title'])
        for i,n in enumerate(sizes,2):
            d.active.cell(i,1,'Budget').font = Font(size=n)
        d.save(path)
    elif path.suffix == '.pptx':
        d = Presentation()
        s = d.slides.add_slide(d.slide_layouts[6])
        for i,n in enumerate(sizes):
            box = s.shapes.add_textbox(Inches(1),Inches(i+1),Inches(3),Inches(1))
            box.text = 'Budget'
            box.text_frame.paragraphs[0].runs[0].font.size = Pt(n)
        d.save(path)
    else:
        c = Canvas(str(path))
        for i,n in enumerate(sizes):
            c.setFont('Helvetica',n)
            c.drawString(50,700-i*30,'Budget')
        c.save()


class Check(unittest.TestCase):
    def verify(self, ext):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp)/('sample.'+ext)
            rules = Path(tmp)/'rules.json'
            rules.write_text('{"required":["Budget","Missing"]}')
            for size in [13,11]:
                sample(source,size)
                original = source.read_bytes()
                out = Path(tmp)/str(size)
                cmd = [sys.executable,QA,source,out,'--rules',rules]
                if size == 13:
                    cmd.append('--render')
                subprocess.run(cmd, check=True)
                r = json.loads((out/'report.json').read_text())
                self.assertEqual(source.read_bytes(),original)
                self.assertEqual(r['required'],{'Budget':True,'Missing':False})
                self.assertEqual([a[3:] for a in r['findings'] if a[2]=='size'],
                                 [[13,11]] if size==13 else [])
                if size == 13:
                    self.assertGreater(r['rendered_pages'],0,r)
                    self.assertTrue((out/'page-0001.png').is_file())

    def test_word(self): self.verify('docx')
    def test_excel(self): self.verify('xlsx')
    def test_slides(self): self.verify('pptx')
    def test_pdf(self): self.verify('pdf')

    def test_policy(self):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import RGBColor
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)/'policy.docx'
            doc = Document()
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            f = p.add_run('月次報告').font
            f.name = 'Arial'
            f.color.rgb = RGBColor.from_string('123456')
            doc.sections[0].left_margin = Pt(60)
            doc.save(path)
            rules = Path(tmp)/'rules.json'
            rules.write_text(json.dumps({'roles':{
                'Normal':{'font':'Calibri','color':'000000','align':'LEFT'},
                'section':{'left':72},'Absent':{'size':10}}}))
            out = Path(tmp)/'review'
            subprocess.run([sys.executable,QA,path,out,'--rules',rules],check=True)
            r = json.loads((out/'report.json').read_text())
            self.assertEqual({v[2] for v in r['findings']},{'font','color','align','left'})
            self.assertIn('Absent.size',r['unknown'])
