"""Synthetic, non-patient PDF fixtures for regression testing."""
from pathlib import Path
from datetime import date,timedelta
import os
import fitz

B=[15.51,35.17,162.51,192.85]+[192.85+17.0932*i for i in range(1,26)]+[653.51,691.97,732.57,774.02,838.54]
assert len(B)==34


def font_path():
    candidates=[Path(os.environ.get('WINDIR','C:/Windows'))/'Fonts'/'arial.ttf',Path('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'),Path('/System/Library/Fonts/Supplemental/Arial.ttf')]
    return next((str(p) for p in candidates if p.exists()),None)


def make_pdf(path, *, blocks=(7,), rows_per_block=5, per_page=40, defect=None, wrap=False):
    """Each date block is an independent set of report rows. Data and headers are synthetic."""
    path=Path(path); font=font_path();assert font,'Need Arial/DejaVu Sans for synthetic fixture.'
    d=fitz.open(); all_expected=[];first_day=date(2024,1,1)
    for block,n_dates in enumerate(blocks,1):
        days=[(first_day+timedelta(days=i)).strftime('%d.%m') for i in range(n_dates)];first_day+=timedelta(days=n_dates)
        for first in range(0,rows_per_block,per_page):
            p=d.new_page(width=841.68,height=595.44); p.insert_font(fontname='testfont',fontfile=font); shape=p.new_shape()
            def txt(x,y,t,sz=5):
                p.insert_text((x,y),t,fontsize=sz,fontname='testfont')
            def lines(y,h):
                for x in B:shape.draw_line((x,y),(x,y+h))
                for a,z in zip(B,B[1:]):shape.draw_line((a,y),(z,y));shape.draw_line((a,y+h),(z,y+h))
            y=94 if first==0 else 10
            if first==0:
                txt(435,18,'PHIẾU CÔNG KHAI DỊCH VỤ',10);txt(435,31,'KHÁM, CHỮA BỆNH NỘI TRÚ',10)
                txt(17,18,'Bộ Y tế (Sở Y tế): GIẢ LẬP',8);txt(17,31,'BV: BỆNH VIỆN GIẢ LẬP',8);txt(17,44,'Khoa: KHOA GIẢ LẬP',8)
                txt(17,58,'Họ tên người bệnh: NGƯỜI BỆNH GIẢ LẬP',8);txt(314,58,'Mã bệnh nhân: DEMO-001',8)
                txt(17,70,'Ngày sinh: 01/01/2000',8);txt(164,70,'Giới tính: Nam',8);txt(280,70,'Số giường: DEMO',8);txt(485,70,'Ngày vào viện: 01/01/2024',8)
                txt(17,82,'Chẩn đoán: Dữ liệu giả lập',8)
                # Header follows the same source-paint ordering as the real form.
                lines(y,18);txt(B[0]+2,y+8,'STT');txt(B[1]+2,y+8,'Tên dịch vụ');txt(B[2]+2,y+8,'Đơn vị');txt(B[10]+2,y+6,'Số lượng (theo ngày/tháng)')
                for k,s in zip(range(28,33),['Đơn Giá','Thành Tiền','Bảo Hiểm','Bệnh Nhân','Ghi chú']):txt(B[k]+1,y+8,s,4)
                for j,day in enumerate(days):txt(B[3+j]+1,y+15,days[0] if defect=='duplicate_date' and j==1 else day,4)
                y+=18;lines(y,9);txt(B[0]+1.5,y+6,'I. Xét nghiệm');y+=9
            for z in range(first,min(rows_per_block,first+per_page)):
                lines(y,10);stt=z+1
                if defect=='missing_row' and stt==2:y+=10;continue
                txt(B[0]+5,y+6,str(stt if defect!='duplicate_stt' or stt!=2 else 1),4.5)
                name='Dịch vụ giả lập '+str(stt)
                if defect=='formula_injection' and stt==1:name='=1+1'
                txt(B[1]+2,y+6,name,4.5)
                if wrap and stt==1:txt(B[1]+2,y+12,'(dòng tiếp)',4.5);name+=' (dòng tiếp)'
                txt(B[2]+2,y+6,'lần',4.5)
                q='0.00019' if wrap and stt==1 else '0' if stt==2 else '2'
                if q=='0.00019':txt(B[3]+1,y+6,'0.000',4);txt(B[3]+1,y+12,'19',4)
                else:txt(B[3]+1,y+6,q,4.5)
                if defect=='unlabeled_qty' and stt==1:txt(B[27]+1,y+6,'1',4.5)
                if defect=='bad_number' and stt==1:txt(B[4]+1,y+6,'1,2',4.5)
                if defect=='duplicate_glyph' and stt==1:txt(B[3]+1,y+6,q,4.5)
                txt(B[28]+1,y+6,'100',4.5)
                # Retain blank insurance/payment on row 2; distinguish zero from blank.
                a='0.019' if q=='0.00019' else '0' if q=='0' else '200'
                txt(B[29]+1,y+6,a,4.5)
                if stt!=2:txt(B[30]+1,y+6,'0' if q=='0.00019' else '160',4.5);txt(B[31]+1,y+6,a if q=='0.00019' else '40',4.5)
                y+=10;all_expected.append((block,stt,name,days[0],q,a))
            if block==len(blocks) and first+per_page>=rows_per_block and defect!='no_footer':txt(B[0]+1.5,y+12,'Ghi chú: Dữ liệu tổng hợp giả lập',5)
            shape.finish(width=.2,color=(0,0,0));shape.commit(overlay=False)
    if defect=='extra_page':
        p=d.new_page();p.insert_text((40,40),'UNEXPECTED DATA 123')
    if defect=='rotated':d[0].set_rotation(90)
    if defect=='password':d.save(path,encryption=fitz.PDF_ENCRYPT_AES_256,owner_pw='owner',user_pw='test')
    else:d.save(path)
    d.close();return all_expected
