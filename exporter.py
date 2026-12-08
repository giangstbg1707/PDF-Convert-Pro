"""Build a traceable workbook. Raw cells are never formulas; only the audit sheet calculates."""
from __future__ import annotations
from decimal import Decimal, localcontext, ROUND_HALF_UP
from pathlib import Path
from collections import Counter
import math, os, tempfile, zipfile, xml.etree.ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.table import Table, TableStyleInfo
from engine import VERSION, MONEY, audit, numeric, ConversionError
from form_export import add_form, verify_form

NAVY='183B50'; TEAL='176D79'; GREEN='147349'; GRAY='55616A'; ORANGE='9A5A12'; PURPLE='6848A4'; DARK='1B2B36'
AMBER='FFF0D8'; RED='FCE3E4'; PALE='E6F4EA'


def number(d):
    if d is None:return None
    return int(d) if d==d.to_integral_value() else float(d)


def fmt(n):
    if n is None:return '#,##0.###############'
    if n==n.to_integral_value():return '#,##0'
    return '#,##0.'+'0'*min(15,max(1,-n.as_tuple().exponent))


def textcell(ws,row,col,value,raw=False,flag=False,format=None):
    c=ws.cell(row,col,value)
    # Prevent formula/URL injection from service names or notes.
    if isinstance(value,str):c.data_type='s'
    c.font=Font(name='Calibri',size=11,color=ORANGE if flag else GREEN if raw else GRAY)
    c.alignment=Alignment(vertical='center',wrap_text=isinstance(value,str),horizontal='right' if isinstance(value,(float,int)) else 'left')
    if format:c.number_format=format
    if flag:c.fill=PatternFill('solid',fgColor=AMBER)
    elif row%2==0:c.fill=PatternFill('solid',fgColor='F2F7F8')
    return c


def setup(ws,title,note,headers,widths,freeze='E5'):
    ws.sheet_view.showGridLines=False;ws.sheet_view.zoomScale=90
    n=len(headers);ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=min(n,5));ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=min(n,6))
    for j in range(1,n+1):ws.cell(1,j).fill=PatternFill('solid',fgColor=NAVY)
    c=ws['A1'];c.value=title;c.font=Font(name='Calibri',size=19,color='FFFFFF',bold=True);c.alignment=Alignment(vertical='center');ws.row_dimensions[1].height=34
    c=ws['A2'];c.value=note;c.font=Font(name='Calibri',size=10,color=GRAY);c.alignment=Alignment(vertical='center',wrap_text=True);ws.row_dimensions[2].height=32
    for j,(h,w) in enumerate(zip(headers,widths),1):
        c=ws.cell(4,j,h);c.font=Font(name='Calibri',size=11,bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor=TEAL);c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True);ws.column_dimensions[L(j)].width=w
    ws.row_dimensions[4].height=36;ws.freeze_panes=freeze


def filter_table(ws,name,end,n):
    if end<5:return
    t=Table(displayName=name,ref=f'A4:{L(n)}{end}');t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=False);ws.add_table(t)


def write_book(report,path,tolerance=Decimal('0.5')):
    """Temporary output then publish without replacing any existing file."""
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    if not tolerance.is_finite() or tolerance<0 or tolerance>1000:raise ConversionError('Ngưỡng làm tròn phải từ 0 đến 1000 đồng.')
    n=len(report.dates);start=5;end=start+len(report.rows)-1
    wb=Workbook();summary=wb.active;summary.title='Bao_cao';data=wb.create_sheet('Du_lieu');check=wb.create_sheet('Doi_soat');trace=wb.create_sheet('Nguon')
    form_plan=add_form(wb,report)
    audit_xml=f'xl/worksheets/sheet{wb.sheetnames.index("Doi_soat")+1}.xml'
    wb.properties.creator='PDF Convert Pro';wb.properties.title='Bảng kê dịch vụ — dữ liệu nguồn và đối soát';wb.properties.description='Không xác nhận tính đúng đắn của số liệu tài chính nguồn.'
    headers=['Trang PDF','Khối ngày','Nhóm dịch vụ','STT','Tên dịch vụ','Đơn vị']+[x.replace('.','/') for x in report.dates]+[m+' (đ)' for m in MONEY]+['Ghi chú PDF']
    setup(data,'DỮ LIỆU TRÍCH XUẤT','Chỉ lấy bảng dịch vụ; ô trống khác 0. Ngày giữ nguyên dd/mm, không suy diễn năm.',headers,[11,10,25,8,63,13]+[14]*n+[19]*4+[30],freeze='G5')
    audit_headers=['Trang PDF','Khối ngày','Nhóm dịch vụ','STT','Tên dịch vụ','Tổng SL','Đơn giá (đ)','Thành tiền PDF (đ)','SL × đơn giá (đ)','Chênh lệch (đ)','Đối soát thành tiền','BH thanh toán (đ)','BN thanh toán (đ)','BH + BN (đ)','Chênh lệch (đ)','Đối soát thanh toán']
    setup(check,'ĐỐI SOÁT SỐ LIỆU','So sánh tham chiếu; không tự sửa nguồn. Thiếu dữ liệu khác 0. Không tổng hợp xuyên khối ngày.',audit_headers,[11,10,25,8,60,18,19,20,20,20,24,20,20,20,20,24],freeze='F5')
    check['R1']='Ngưỡng (đ)';check['R1'].font=Font(name='Calibri',bold=True,color=PURPLE);check['R2']=number(tolerance);check['R2'].font=Font(name='Calibri',color='2857B7');check['R2'].number_format='0.00';check.column_dimensions['R'].width=16
    trace_headers=['Ô Excel','Trang PDF','Khối ngày','Nhóm dịch vụ','STT','Tên cột','Giá trị nguồn','Mảnh ký tự (thứ tự PDF)','Tọa độ (pt; x0,y0,x1,y1)','Trạng thái','Ô Form gốc']
    setup(trace,'BẰNG CHỨNG NGUỒN','Mỗi ô nguồn có địa chỉ, trang, mảnh ký tự và tọa độ đường baseline. Không chứa thông tin hành chính ngoài bảng.',trace_headers,[17,11,11,25,8,24,60,63,34,22,18],freeze='F5')
    caches={};tr=5;counts1=Counter();counts2=Counter()
    for i,r in enumerate(report.rows,start):
        values=[r.page,r.block,r.group,r.stt,r.name,r.cells[2].raw]+[number(r.quantities.get(d)) for d in report.dates]+[number(v) for v in r.money]+[r.cells[32].raw or None]
        source_idx={4:0,5:1,6:2,**{7+j:next((k for k,v in r.date_map.items() if v==d),None) for j,d in enumerate(report.dates)},**{7+n+j:28+j for j in range(5)}}
        for j,v in enumerate(values,1):
            k=source_idx.get(j);src=r.cells[k] if k is not None else None
            dec=numeric(src.raw) if src and 3<=k<=31 else None
            c=textcell(data,i,j,v,raw=True,flag=bool(src and len(src.fragments)>1),format=fmt(dec) if dec is not None else None)
            if src is not None:
                status='Ghép nhiều dòng' if len(src.fragments)>1 else 'Ô trống' if not src.raw else 'Đọc trực tiếp'
                rect=', '.join(str(v) for v in src.rect) if src.rect else ''
                if src.raw:
                    c.comment=Comment(f'PDF trang {r.page}; nhóm {r.group}; STT {r.stt}; {headers[j-1]}\nMảnh gốc: '+ ' | '.join(src.fragments)+'\nTọa độ baseline: '+rect+'\nNguon!A'+str(tr),'PDF Convert Pro')
                fields=[c.coordinate,r.page,r.block,r.group,r.stt,headers[j-1],src.raw,' | '.join(src.fragments),rect,status,L(k+1)+str(form_plan[0][i-start])]
                for col,vv in enumerate(fields,1):textcell(trace,tr,col,vv,raw=True,flag=status=='Ghép nhiều dòng')
                trace.row_dimensions[tr].height=max(24,min(180,15*math.ceil(max(len(src.raw),len(fields[7]))/55)+5));tr+=1
        data.row_dimensions[i].height=max(28,min(210,15*math.ceil(len(r.name)/56)+10))
        total,p,a,expected,delta,s1,bh,bn,paid,diff,s2=audit(r,tolerance);counts1[s1]+=1;counts2[s2]+=1
        for j,v in enumerate(values[:5],1):textcell(check,i,j,v,raw=True)
        def formula(j,expr,val,numberfmt=None):
            c=check.cell(i,j,expr);c.font=Font(name='Calibri',size=11,color=DARK);c.alignment=Alignment(vertical='center',wrap_text=True,horizontal='left' if isinstance(val,str) else 'right')
            if numberfmt:c.number_format=numberfmt
            caches[c.coordinate]=number(val) if isinstance(val,Decimal) else val
        dfirst='G';dlast=L(6+n);pr,am,bhcol,bncol=(L(7+n+j) for j in range(4))
        formula(6,f'=IF(COUNT(Du_lieu!{dfirst}{i}:{dlast}{i})=0,"",SUM(Du_lieu!{dfirst}{i}:{dlast}{i}))',total,'#,##0.###############')
        for j,l,val in [(7,pr,p),(8,am,a),(12,bhcol,bh),(13,bncol,bn)]:formula(j,f'=IF(ISNUMBER(Du_lieu!{l}{i}),Du_lieu!{l}{i},"")',val,fmt(val))
        # Round only the comparison to 10 decimals to suppress floating-point residue, never source values.
        def rounded(v):
            if v is None:return None
            with localcontext() as ctx:
                ctx.prec=60
                return v.quantize(Decimal('0.0000000001'),rounding=ROUND_HALF_UP)
        formula(9,f'=IF(COUNT(F{i}:G{i})<2,"",ROUND(F{i}*G{i},10))',rounded(expected),'#,##0.##########')
        d2=rounded(a-rounded(expected)) if a is not None and expected is not None else None
        formula(10,f'=IF(COUNT(H{i}:I{i})<2,"",ROUND(H{i}-I{i},10))',d2,'#,##0.##########')
        def state(d):return 'Thiếu dữ liệu' if d is None else 'Khớp' if d==0 else 'Trong ngưỡng' if abs(d)<=tolerance else 'Cần kiểm tra'
        s1_cached=state(d2)
        formula(11,f'=IF(NOT(ISNUMBER(J{i})),"Thiếu dữ liệu",IF(J{i}=0,"Khớp",IF(ABS(J{i})<=$R$2,"Trong ngưỡng","Cần kiểm tra")))',s1_cached)
        formula(14,f'=IF(COUNT(L{i}:M{i})<2,"",ROUND(L{i}+M{i},10))',rounded(paid),'#,##0.##########')
        pd=rounded(a-rounded(paid)) if a is not None and paid is not None else None
        formula(15,f'=IF(COUNT(H{i},N{i})<2,"",ROUND(H{i}-N{i},10))',pd,'#,##0.##########')
        formula(16,f'=IF(NOT(ISNUMBER(O{i})),"Thiếu dữ liệu",IF(O{i}=0,"Khớp",IF(ABS(O{i})<=$R$2,"Trong ngưỡng","Cần kiểm tra")))',state(pd))
        if s1_cached!=s1:counts1[s1]-=1;counts1[s1_cached]+=1
        if state(pd)!=s2:counts2[s2]-=1;counts2[state(pd)]+=1
        check.row_dimensions[i].height=data.row_dimensions[i].height
    filter_table(data,'DataPDF',end,len(headers));filter_table(check,'AuditPDF',end,16);filter_table(trace,'EvidencePDF',tr-1,11)
    for c in ['K','P']:
        for label,color in [('Cần kiểm tra',RED),('Thiếu dữ liệu',AMBER),('Trong ngưỡng',AMBER),('Khớp',PALE)]:
            check.conditional_formatting.add(f'{c}5:{c}{end}',FormulaRule(formula=[f'{c}5="{label}"'],fill=PatternFill('solid',fgColor=color)))
    setup(summary,'PDF CONVERT PRO','Báo cáo kiểm tra tại thời điểm xuất. Kết quả chuyển đổi không phải phê duyệt thanh toán.',['Chỉ tiêu','Giá trị','Diễn giải'],[35,38,88],freeze='A5')
    meta=[('Phiên bản',VERSION,'Bản ứng viên phát hành, cần nghiệm thu Windows.'),('Nguồn',report.source.name,'PDF gốc không bị sửa.'),('SHA-256',report.sha256,'Dấu vết nhận diện PDF; không lưu bản sao trong workbook.'),('Trạng thái','CẦN ĐỐI SOÁT' if report.warnings or any(counts1[k] or counts2[k] for k in ('Cần kiểm tra','Thiếu dữ liệu','Trong ngưỡng')) else 'ĐẠT KIỂM TRA KỸ THUẬT','Hai bộ đọc đồng thuận, không thay thế kiểm tra thủ công.'),('Trang PDF',report.pages,str(report.page_stats)),('Dòng dịch vụ',len(report.rows),'Đếm theo đường kẻ và STT.'),('Ngày có nhãn',n,'Ngày dd/mm, không tự bổ sung năm.'),('Khối ngày',report.blocks,'Không gộp dòng / không cộng tổng tiền giữa khối ngày.'),('Ô so sánh',report.comparisons,'33 ô mỗi dòng, gồm ô trống.'),('Ô ghép nhiều dòng',report.wrapped,'Tất cả ô khôi phục cần rà soát.'),('Ô số ghép nhiều dòng',report.wrapped_numbers,'Không làm tròn giá trị nguồn.'),('Hành chính người bệnh','Form_goc','Giữ chữ đầu/cuối phiếu. Chỉ lưu cục bộ; cần bảo mật.')]
    for status in ('Khớp','Trong ngưỡng','Cần kiểm tra','Thiếu dữ liệu'):
        meta.append(('SL × đơn giá: '+status,counts1[status],'Số dòng tại thời điểm xuất.'))
        meta.append(('BH + BN: '+status,counts2[status],'Số dòng tại thời điểm xuất.'))
    for warning in report.warnings:meta.append(('Cảnh báo',warning,'Xem dữ liệu và nguồn trước khi dùng.'))
    for i,fields in enumerate(meta,5):
        for j,v in enumerate(fields,1):textcell(summary,i,j,v,raw=j==2,flag=fields[0] in ('Trạng thái','Cảnh báo'))
        summary.row_dimensions[i].height=44 if fields[0] in ('SHA-256','Cảnh báo','Nguồn','Trạng thái') else 28
    # Cache the independently computed Decimal results without altering source text or formats.
    fd,tmpname=tempfile.mkstemp(prefix='.pdfconvert-',suffix='.xlsx',dir=path.parent);os.close(fd);tmp=Path(tmpname)
    tmp2=tmp.with_suffix('.cache')
    try:
        wb.save(tmp)
        ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';ET.register_namespace('',ns)
        with zipfile.ZipFile(tmp) as zin,zipfile.ZipFile(tmp2,'w',zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw=zin.read(item.filename)
                if item.filename==audit_xml:
                    root=ET.fromstring(raw)
                    for c in root.iter('{'+ns+'}c'):
                        if c.attrib.get('r') not in caches:continue
                        val=caches[c.attrib['r']];v=c.find('{'+ns+'}v')
                        if v is None:v=ET.SubElement(c,'{'+ns+'}v')
                        if val is None or isinstance(val,str):c.set('t','str');v.text='' if val is None else val
                        else:c.set('t','n');v.text=str(val)
                    raw=ET.tostring(root,encoding='utf-8',xml_declaration=True)
                zout.writestr(item,raw)
        tmp2.replace(tmp)
        verify_book(tmp,report,caches,form_plan)
        # Atomic no-overwrite publish on NTFS and POSIX local filesystems. No fallback that overwrites.
        if os.name=='nt':os.rename(tmp,path)
        else:os.link(tmp,path)
        return {'path':path,'rows':len(report.rows),'dates':n,'comparisons':report.comparisons,'audit_cells':len(caches),'qty_status':dict(counts1),'payment_status':dict(counts2),'warnings':bool(report.warnings or any(counts1[k] or counts2[k] for k in ('Cần kiểm tra','Thiếu dữ liệu','Trong ngưỡng')))}
    finally:
        tmp.unlink(missing_ok=True);tmp2.unlink(missing_ok=True);wb.close()


def verify_book(path,report,caches,form_plan):
    with zipfile.ZipFile(path) as z:
        if z.testzip():raise ConversionError('Workbook bị lỗi ZIP.')
    w=load_workbook(path,read_only=True,data_only=True)
    try:
        verify_form(w,form_plan)
        sheet=w['Du_lieu'];sheet.reset_dimensions()
        actual=list(sheet.iter_rows(min_row=5,values_only=True))
        if len(actual)!=len(report.rows):raise ConversionError('Excel xuất ra thiếu hoặc thừa dòng.')
        for i,(r,row) in enumerate(zip(report.rows,actual),5):
            expected=[r.page,r.block,r.group,r.stt,r.name,r.cells[2].raw]+[number(r.quantities.get(d)) for d in report.dates]+[number(v) for v in r.money]+[r.cells[32].raw or None]
            if list(row[:len(expected)])!=expected:raise ConversionError(f'Kiểm tra Excel sau lưu không khớp tại dòng {i}.')
        a=w['Doi_soat'];a.reset_dimensions()
        for row in a.iter_rows(min_row=5,max_row=4+len(report.rows),min_col=6,max_col=16):
            for c in row:
                val=caches[c.coordinate]
                if c.value!=val and not (val is None and c.value in ('',None)):
                    raise ConversionError('Kết quả công thức lưu không khớp: '+c.coordinate)
    finally:w.close()


def available_name(folder,stem):
    folder=Path(folder)
    for i in range(1,10001):
        p=folder/(stem+('' if i==1 else f'_{i}')+'.xlsx')
        if not p.exists():return p
    raise ConversionError('Quá nhiều file trùng tên.')
