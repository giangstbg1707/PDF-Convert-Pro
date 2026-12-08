"""Deterministic tests. All generated PDFs are fictional; no patient data bundled."""
import sys, tempfile, unittest, shutil, hashlib, os
from pathlib import Path
from decimal import Decimal
from collections import Counter
import fitz
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from fixtures import make_pdf
from engine import parse_pdf, ConversionError, audit, numeric, marker_end
from exporter import write_book,available_name
from runner import run_batch


class ConverterTests(unittest.TestCase):
    def setUp(self):self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
    def tearDown(self):self.tmp.cleanup()
    def file(self,name='test.pdf',**kwargs):
        p=self.root/name;expected=make_pdf(p,**kwargs);return p,expected
    def test_multi_page_multi_block_30_days(self):
        p,ex=self.file(blocks=(25,5),rows_per_block=7,per_page=5,wrap=True)
        r=parse_pdf(p);self.assertEqual((len(r.rows),r.blocks,len(r.dates),r.pages),(14,2,30,4))
        self.assertEqual(r.page_stats,[(1,5),(2,2),(3,5),(4,2)])
        self.assertTrue(r.warnings)
        for row,(block,stt,name,day,q,amount) in zip(r.rows,ex):
            self.assertEqual((row.block,row.stt,row.name,row.quantities[day],row.money[1]),(block,stt,name,Decimal(q),Decimal(amount)))
        dest=self.root/'out.xlsx';s=write_book(r,dest);self.assertEqual(s['rows'],14)
        w=load_workbook(dest,data_only=True)
        try:
            self.assertEqual(w.sheetnames,['Form_goc','Bao_cao','Du_lieu','Doi_soat','Nguon'])
            self.assertEqual(w['Du_lieu']['G5'].value,.00019);self.assertEqual(w['Du_lieu']['G6'].value,0);self.assertIsNone(w['Du_lieu']['H6'].value)
            self.assertEqual(w['Doi_soat']['K5'].value,'Khớp');self.assertEqual(w['Doi_soat']['P6'].value,'Thiếu dữ liệu')
        finally:w.close()
    def test_form_header_glyph_runs_unicode_and_field_gaps(self):
        import unicodedata
        from form_export import line_items
        def glyphs(text,x,y,form):
            out=[]
            for c in unicodedata.normalize(form,text):
                if unicodedata.combining(c):
                    out.append((c,x-2,x-2,y-2))
                else:
                    out.append((c,x,x+4,y));x+=4
            return out
        title='PHI\u1ebeU C\u00d4NG KHAI D\u1ecaCH V\u1ee4'
        note='Ghi ch\u00fa: D\u1eef li\u1ec7u gi\u1ea3 l\u1eadp'
        for form in ('NFC','NFD'):
            chars=glyphs(title,435,18,form)+glyphs('DEMO-001',17,18,form)+glyphs(note,17,42,form)
            self.assertEqual([item[3] for item in line_items(chars)],['DEMO-001',title,note])
    def test_original_form_layout_and_value_parity(self):
        from form_export import raw_value,HEADERS,DAY_HEADING
        p,_=self.file(wrap=True);r=parse_pdf(p);target=self.root/'form.xlsx';write_book(r,target)
        w=load_workbook(target,data_only=False)
        try:
            ws=w['Form_goc'];self.assertEqual(w.active.title,'Form_goc')
            self.assertEqual(ws.max_column,33)
            self.assertEqual(ws.page_setup.orientation,'landscape')
            self.assertEqual(str(ws.page_setup.paperSize),str(ws.PAPERSIZE_A4))
            hr=next(row for row in range(1,ws.max_row+1) if ws.cell(row,1).value=='STT')
            for j,label in HEADERS.items():self.assertEqual(ws.cell(hr,j).value,label)
            self.assertEqual(ws.cell(hr,4).value,DAY_HEADING)
            self.assertEqual(str(ws.cell(hr+1,4).value),'01.01')
            self.assertIsNone(ws.cell(hr+1,28).value)
            self.assertIn(f'D{hr}:AB{hr}',[str(a) for a in ws.merged_cells.ranges])
            self.assertIn(f'A{hr+2}:AG{hr+2}',[str(a) for a in ws.merged_cells.ranges])
            rows=[tuple(c.value for c in row) for row in ws.iter_rows(max_col=33) if isinstance(row[0].value,int)]
            self.assertEqual(rows,[tuple(raw_value(k,c) for k,c in enumerate(x.cells)) for x in r.rows])
            self.assertEqual(rows[0][3],.00019);self.assertEqual(rows[1][3],0);self.assertIsNone(rows[1][4])
            self.assertTrue(any('DEMO-001' in str(c.value) for row in ws.iter_rows(max_col=33) for c in row if c.value))
            self.assertTrue(any(str(c.value).startswith('Ghi chú:') for row in ws.iter_rows(max_col=33) for c in row if c.value))
            self.assertFalse(any(c.data_type=='f' for row in ws.iter_rows(max_col=33) for c in row))
            self.assertEqual(w['Nguon']['K4'].value,'Ô Form gốc')
        finally:w.close()
    def test_wrapped_text_and_decimal(self):
        p,_=self.file(wrap=True);r=parse_pdf(p);c=r.rows[0].cells[3]
        self.assertEqual(c.fragments,['0.000','19']);self.assertEqual(c.raw,'0.00019');self.assertEqual(r.wrapped_numbers,1)
    def test_invalid_structural_inputs_fail_closed(self):
        for defect in ('duplicate_date','missing_row','duplicate_stt','unlabeled_qty','bad_number','duplicate_glyph','no_footer','extra_page','rotated','password'):
            with self.subTest(defect=defect):
                p,_=self.file(name=defect+'.pdf',defect=defect)
                result=run_batch([p],self.root/'out')[0]
                self.assertEqual(result['status'],'KHÔNG XUẤT',result)
                self.assertFalse((self.root/'out'/(p.stem+'.xlsx')).exists())
    def test_corrupt_pdf(self):
        p=self.root/'corrupt.pdf';p.write_bytes(b'not a PDF')
        with self.assertRaises(ConversionError):parse_pdf(p)
    def test_image_only_pdf(self):
        p,_=self.file();q=self.root/'scan.pdf'
        with fitz.open(p) as d,fitz.open() as out:
            pix=d[0].get_pixmap();page=out.new_page(width=d[0].rect.width,height=d[0].rect.height);page.insert_image(page.rect,stream=pix.tobytes('png'));out.save(q)
        with self.assertRaises(ConversionError):parse_pdf(q)
    def test_batch_deduplication_no_overwrite(self):
        a,_=self.file('a.pdf');b=self.root/'b.pdf';shutil.copy2(a,b);c,_=self.file('c.pdf',wrap=True)
        dest=self.root/'out';dest.mkdir();old=dest/'a.xlsx';old.write_bytes(b'existing workbook sentinel');before=hashlib.sha256(a.read_bytes()).hexdigest()
        results=run_batch([a,b,c],dest);self.assertEqual([x['status'] for x in results],['CẦN ĐỐI SOÁT','TRÙNG PDF','CẦN ĐỐI SOÁT'])
        self.assertEqual(old.read_bytes(),b'existing workbook sentinel');self.assertTrue((dest/'a_2.xlsx').exists());self.assertFalse((dest/'b.xlsx').exists());self.assertTrue((dest/'c.xlsx').exists())
        self.assertEqual(hashlib.sha256(a.read_bytes()).hexdigest(),before)
        with self.assertRaises(FileExistsError):write_book(parse_pdf(a),old)
        self.assertEqual(old.read_bytes(),b'existing workbook sentinel')
        self.assertFalse(list(dest.glob('.pdfconvert-*')))
    def test_formula_injection_stays_text(self):
        p,_=self.file(defect='formula_injection');r=parse_pdf(p);target=self.root/'x.xlsx';write_book(r,target)
        w=load_workbook(target,data_only=False)
        try:self.assertEqual(w['Du_lieu']['E5'].value,'=1+1');self.assertEqual(w['Du_lieu']['E5'].data_type,'s');self.assertTrue(any(c.value=='=1+1' and c.data_type=='s' for row in w['Form_goc'].iter_rows() for c in row))
        finally:w.close()
    def test_no_guess_on_blank_and_zero(self):
        p,_=self.file();r=parse_pdf(p);row=r.rows[1]
        self.assertEqual(row.quantities['01.01'],Decimal('0'));self.assertIsNone(row.quantities['02.01']);self.assertIsNone(row.money[2]);self.assertEqual(audit(row)[-1],'Thiếu dữ liệu')
    def test_unicode_marker_source_indices(self):
        import unicodedata
        for form in ('NFC','NFD'):
            for marker in ('Ghi chú','Ghi chú:'):
                raw=unicodedata.normalize(form,marker)
                for glyphs in (list(raw), [raw]):
                    chars=[(ch,0,1,2) for ch in glyphs]+[('1',0,1,2)]
                    self.assertEqual(marker_end(chars,0,marker),len(glyphs))
        self.assertIsNone(marker_end([('G',0,1,2)],0,'Ghi chú'))
    def test_decimal_precision_limits(self):
        for bad in ('1,2','nan','0.0000000000000001','1234567890123456','1e3'):
            with self.subTest(bad=bad),self.assertRaises(ConversionError):numeric(bad)
        self.assertEqual(numeric('0.00019'),Decimal('0.00019'));self.assertIsNone(numeric(''));self.assertEqual(numeric('1,000.50'),Decimal('1000.50'))
    def test_unwritable_destination(self):
        p,_=self.file();bad=self.root/'not-a-folder';bad.write_text('sentinel');r=run_batch([p],bad)[0]
        self.assertEqual(r['status'],'KHÔNG XUẤT');self.assertEqual(bad.read_text(),'sentinel')
    def test_batch_progress_and_duration(self):
        p,_=self.file();events=[]
        res=run_batch([p],self.root/'out',notify=lambda k,v:events.append((k,v)))
        kinds=[k for k,v in events]
        self.assertEqual(kinds[0],'start');self.assertEqual(kinds[-1],'result')
        self.assertLess(kinds.index('page'),kinds.index('stage'))
        self.assertEqual(res[0]['status'],'CẦN ĐỐI SOÁT')
        self.assertGreaterEqual(res[0]['duration_seconds'],0)
    def test_cancel_between_files(self):
        p,_=self.file();res=run_batch([p],self.root/'out',cancel=lambda:True);self.assertEqual(res,[])
    @unittest.skipUnless(os.environ.get('PDFCONVERT_STRESS')=='1','Set PDFCONVERT_STRESS=1 for full 1000-row test')
    def test_stress_1000_rows(self):
        p,ex=self.file(blocks=(25,),rows_per_block=1000,per_page=45,wrap=True)
        r=parse_pdf(p);self.assertEqual(len(r.rows),1000);self.assertEqual(r.pages,23);self.assertEqual(r.comparisons,33000)
        for rr,(block,stt,name,day,q,a) in zip(r.rows,ex):self.assertEqual((rr.stt,rr.name,rr.quantities[day],rr.money[1]),(stt,name,Decimal(q),Decimal(a)))
        stats=write_book(r,self.root/'stress.xlsx');self.assertEqual(stats['rows'],1000);self.assertEqual(stats['audit_cells'],11000)

if __name__=='__main__':unittest.main(verbosity=2)
