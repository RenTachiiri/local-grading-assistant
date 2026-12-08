"""All fixtures below are fictional; no real submissions are used."""
import base64
import json
from pathlib import Path
import tempfile
import threading
import unittest
import urllib.request
import urllib.error
import xml.etree.ElementTree as ET
import zipfile
from grader import GradeBook, Handler, NS, ThreadingHTTPServer, digest, docx_preview, read_book


def fixture(folder):
    sheet = ET.Element('worksheet', xmlns=NS['s'])
    data = ET.SubElement(sheet, 'sheetData')
    rows = [
        ['#title courseoid','coursename','courserel','role','userid','numid','name','name_en','mailaddr','grade','symgrade','comment','','','',''],
        ['# ID','# コース名','','# ロール','# ユーザID','# 学籍番号','# 氏名','','','# 合計点','','','# 提出','','','# フォルダ'],
        ['demo','架空の授業','','履修生','demo-a','DEMO001','サンプル 花子','','','','','','提出済','','','開く'],
        ['demo','架空の授業','','履修生','demo-b','DEMO002','サンプル 太郎','','','','','','未提出','','',''],
        ['demo','架空の授業','','担当教員','demo-t','STAFF','架空 教員','','','','','','未提出','','',''],
        ['demo','架空の授業','','履修生','demo-c','DEMO003','サンプル 三郎','','','','','','提出済','','','開く'],
    ]
    for n, row in enumerate(rows,1):
        r = ET.SubElement(data,'row',r=str(n))
        for i, value in enumerate(row):
            if value == '': continue
            c = ET.SubElement(r,'c',r=chr(65+i)+str(n),t='inlineStr')
            ET.SubElement(ET.SubElement(c,'is'),'t').text=value
    # Include an empty styled grade cell to check attributes are retained.
    r = list(data)[2]
    c = ET.Element('c',r='J3',s='0'); r.insert(9,c)
    links = ET.SubElement(sheet,'hyperlinks')
    for n in (3,6): ET.SubElement(links,'hyperlink',{'ref':'P'+str(n),'{'+NS['r']+'}id':'h'+str(n)})
    book = '<workbook xmlns="'+NS['s']+'" xmlns:r="'+NS['r']+'"><sheets><sheet name="Grades" sheetId="1" r:id="r1"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>'
    relationships = 'http://schemas.openxmlformats.org/package/2006/relationships'
    with zipfile.ZipFile(folder/'reportlist.xlsx','w') as z:
        z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr('_rels/.rels','<Relationships xmlns="'+relationships+'"><Relationship Id="r1" Type="'+NS['r']+'/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml',book)
        z.writestr('xl/_rels/workbook.xml.rels','<Relationships xmlns="'+relationships+'"><Relationship Id="r1" Type="'+NS['r']+'/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr('xl/worksheets/sheet1.xml',ET.tostring(sheet,encoding='utf-8'))
        z.writestr('xl/worksheets/_rels/sheet1.xml.rels','<Relationships xmlns="'+relationships+'"><Relationship Id="h3" Type="'+NS['r']+'/hyperlink" Target="demo-a\\" TargetMode="External"/><Relationship Id="h6" Type="'+NS['r']+'/hyperlink" Target="demo-c/" TargetMode="External"/></Relationships>')
    for d in ('demo-a','demo-c'): (folder/d).mkdir()
    # Simple valid PDF, constructed solely from a fictional label.
    content=b'BT /F1 24 Tf 55 740 Td (DEMO ANSWER - FICTIONAL DATA) Tj 0 -50 Td (1. F = ma) Tj ET'
    objects=[b'<< /Type /Catalog /Pages 2 0 R >>',b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',b'<< /Length '+str(len(content)).encode()+b' >>\nstream\n'+content+b'\nendstream']
    pdf=b'%PDF-1.4\n'; offsets=[0]
    for n,obj in enumerate(objects,1):
        offsets.append(len(pdf));pdf+=str(n).encode()+b' 0 obj\n'+obj+b'\nendobj\n'
    start=len(pdf);pdf+=b'xref\n0 6\n0000000000 65535 f \n'+b''.join(('%010d 00000 n \n'%x).encode() for x in offsets[1:])+b'trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n'+str(start).encode()+b'\n%%EOF'
    (folder/'demo-a'/'sample.pdf').write_bytes(pdf)
    (folder/'demo-a'/'sample.png').write_bytes(base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))
    with zipfile.ZipFile(folder/'demo-c'/'sample.docx','w') as z:
        z.writestr('word/document.xml','<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>FICTIONAL ANSWER: &lt;script&gt; is plain text.</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Sample table</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>')
    return folder/'reportlist.xlsx'


class GraderTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.folder=Path(self.temp.name)
        self.source=fixture(self.folder);self.original=digest(self.source);self.book=GradeBook(self.source)
    def tearDown(self): self.temp.cleanup()
    def test_student_only_zero_and_mapping(self):
        self.assertEqual(len(self.book.records),3);self.assertEqual(self.book.excluded,1)
        self.assertEqual([r['grade'] for r in self.book.records],[None,0,None])
        self.assertEqual([len(r['files']) for r in self.book.records],[2,0,1])
        _,rows,_=read_book(self.book.output);self.assertEqual(rows[1]['grade'],0)
    def test_grade_resume_and_original_preservation(self):
        self.book.grade(3,8.5,0);self.book.grade(6,10,1)
        again=GradeBook(self.source)
        self.assertEqual([r['grade'] for r in again.records],[8.5,0,10])
        self.assertEqual(digest(self.source),self.original)
        with zipfile.ZipFile(self.source) as a,zipfile.ZipFile(again.output) as b:
            for name in a.namelist():
                if name!=self.book.part:self.assertEqual(a.read(name),b.read(name))
            original=ET.fromstring(a.read(self.book.part));saved=ET.fromstring(b.read(self.book.part))
            for tree in (original,saved):
                for row in tree.findall('.//s:sheetData/s:row',NS):
                    for cell in list(row):
                        if cell.attrib.get('r') in ('J3','J4','J6'):row.remove(cell)
            self.assertEqual(ET.tostring(original),ET.tostring(saved))
    def test_validation_and_stale_tab(self):
        for score in (-1,11,float('nan'),True,'9'):
            with self.assertRaises(ValueError):self.book.grade(3,score,0)
        with self.assertRaises(ValueError):self.book.grade(4,8,0)
        self.book.grade(3,0,0)
        with self.assertRaises(ValueError):self.book.grade(6,9,0)
        self.assertIsNone(self.book.records[2]['grade'])
    def test_external_edit_does_not_lose_grade(self):
        self.book.output.write_bytes(b'external edit')
        with self.assertRaises(ValueError):self.book.grade(3,9,0)
        self.assertIsNone(self.book.records[0]['grade'])
        self.assertEqual(self.book.output.read_bytes(),b'external edit')
    def test_missing_submission_not_zero(self):
        for p in (self.folder/'demo-a').iterdir():p.unlink()
        again=GradeBook(self.source)
        self.assertIsNone(again.records[0]['grade']);self.assertTrue(again.records[0]['warning'])
    def test_resume_rejects_changed_source_metadata(self):
        with zipfile.ZipFile(self.source) as z:
            parts={n:z.read(n) for n in z.namelist()}
        parts[self.book.part]=parts[self.book.part].replace('架空の授業'.encode(),'変更した授業'.encode())
        with zipfile.ZipFile(self.source,'w') as z:
            for n,content in parts.items():z.writestr(n,content)
        with self.assertRaises(ValueError):GradeBook(self.source)
    def test_docx_safe_preview(self):
        result=docx_preview(self.folder/'demo-c'/'sample.docx').decode()
        self.assertIn('&lt;script&gt;',result);self.assertNotIn('<script>',result);self.assertIn('<table>',result)
    def test_http_authorization_save_and_file(self):
        server=ThreadingHTTPServer(('127.0.0.1',0),Handler);server.book=self.book;server.token='fictional-test-token'
        thread=threading.Thread(target=server.serve_forever,daemon=True);thread.start()
        base='http://127.0.0.1:%d/'%server.server_port
        try:
            with self.assertRaises(urllib.error.HTTPError):urllib.request.urlopen(base+'state')
            self.assertEqual(json.load(urllib.request.urlopen(base+server.token+'/state'))['excluded'],1)
            data=json.dumps({'row':3,'score':7,'version':0}).encode()
            with self.assertRaises(urllib.error.HTTPError):urllib.request.urlopen(urllib.request.Request(base+server.token+'/grade',data=data))
            request=urllib.request.Request(base+server.token+'/grade',data=data,headers={'X-Grading-Token':server.token})
            self.assertEqual(json.load(urllib.request.urlopen(request))['version'],1)
            self.assertTrue(urllib.request.urlopen(base+server.token+'/file/3/0').read().startswith(b'%PDF'))
        finally:server.shutdown();server.server_close();thread.join()


if __name__=='__main__':unittest.main()
