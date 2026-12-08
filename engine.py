"""Strict parser for the fixed 33-column inpatient service disclosure form."""
from __future__ import annotations
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from datetime import datetime
from pathlib import Path
import bisect, hashlib, re, unicodedata
import fitz
import pdfplumber

VERSION = '1.0.0-rc3'
MAX_BYTES = 100 * 1024 * 1024
MAX_PAGES = 500
MAX_ROWS = 20000
MONEY = ('Đơn giá', 'Thành tiền PDF', 'BH thanh toán', 'BN thanh toán')
DATE_RE = re.compile(r'\d{2}\.\d{2}')
NUM_RE = re.compile(r'-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?')
GROUP_RE = re.compile(r'^([IVXLCDM]+)\.\s+\S')

class ConversionError(Exception):
    """An unsupported/ambiguous input. Do not publish a normal workbook."""


def require(ok, msg):
    if not ok:
        raise ConversionError(msg)


def norm(s):
    return re.sub(r'\s+', ' ', unicodedata.normalize('NFC', s)).strip()


def marker_end(chars, start, marker):
    """Match a source-stream marker using NFC without assuming glyph count.

    Fonts can expose precomposed or decomposed Vietnamese characters.
    Return the exclusive source-stream index, not a normalized string index.
    """
    for end in range(start+1, min(len(chars), start+len(marker)*3+4)+1):
        raw=''.join(a[0] for a in chars[start:end])
        if norm(raw)==marker:
            return end
    return None


def numeric(s):
    if not s:
        return None
    require(s.isascii() and NUM_RE.fullmatch(s) is not None, 'Định dạng số không được hỗ trợ: ' + s[:50])
    try:
        n = Decimal(s.replace(',', ''))
    except InvalidOperation as e:
        raise ConversionError('Không đọc được số.') from e
    require(n.is_finite() and len(n.normalize().as_tuple().digits) <= 15 and abs(n) < Decimal('1e15') and n.as_tuple().exponent >= -15,
            'Giá trị vượt giới hạn độ chính xác Excel; không làm tròn tự động.')
    return n


@dataclass
class Cell:
    raw: str
    fragments: list[str]
    # Coordinates in PDF points, top-left; baseline extent rather than full glyph bbox.
    rect: tuple[float,float,float,float] | None = None


@dataclass
class Row:
    page: int
    block: int
    group: str
    stt: int
    cells: list[Cell]
    date_map: dict[int,str]
    band: tuple[float,float]
    @property
    def name(self): return self.cells[1].raw
    @property
    def quantities(self): return {label: numeric(self.cells[k].raw) for k,label in self.date_map.items()}
    @property
    def money(self): return [numeric(self.cells[k].raw) for k in range(28,32)]


@dataclass
class Report:
    source: Path
    sha256: str
    pages: int
    rows: list[Row]
    dates: list[str]
    page_stats: list[tuple[int,int]]
    warnings: list[str] = field(default_factory=list)
    blocks: int = 1
    @property
    def wrapped(self): return sum(len(c.fragments)>1 for r in self.rows for c in r.cells)
    @property
    def wrapped_numbers(self): return sum(len(c.fragments)>1 for r in self.rows for c in r.cells[3:32])
    @property
    def comparisons(self): return len(self.rows)*33


def col(bounds,x0,x1): return bisect.bisect_right(bounds,(x0+x1)/2)-1


def grid(vertical,horizontal):
    counts=Counter(round(x,2) for x,h in vertical if h>1)
    if not counts: return [],[]
    b=sorted(x for x,n in counts.items() if n>=min(max(counts.values()),max(3,min(10,int(max(counts.values())*.05)))))
    require(len(b)==34,'Không nhận diện đúng 34 đường biên (33 cột).')
    require(all(y-x>8 for x,y in zip(b,b[1:])), 'Cột bảng bị biến dạng.')
    # Independent count of physical row bands: each horizontal edge across first column.
    yy=sorted(set(round(y,2) for x0,x1,y in horizontal if abs(x0-b[0])<.15 and x1>=b[1]-.15))
    require(len(yy)>=2 and all(y-x>2 for x,y in zip(yy,yy[1:])), 'Không xác định được đường ngang của bảng.')
    return b,yy


def fitz_grid(p):
    vertical=[]; horizontal=[]
    for d in p.get_drawings():
        for item in d['items']:
            if item[0]=='l':
                a,z=item[1:]; x0,x1=sorted((a.x,z.x)); y0,y1=sorted((a.y,z.y))
                if x1-x0<.1: vertical.append((x0,y1-y0))
                if y1-y0<.1: horizontal.append((x0,x1,y0))
    return grid(vertical,horizontal)


def plumber_grid(p):
    return grid([(e['x0'],e['height']) for e in p.edges if e['orientation']=='v'],
                [(e['x0'],e['x1'],e['top']) for e in p.edges if e['orientation']=='h'])


def fitz_chars(p):
    return [(chr(c[0]),c[3][0],c[3][2],c[2][1]) for s in p.get_texttrace() for c in s['chars']]


def plumber_chars(p):
    return [(c['text'],c['x0'],c['x1'],p.height-c['y0']) for c in p.chars]


def parse_cells(segment,b):
    cells=defaultdict(list)
    for t,x0,x1,y in segment:
        if not t: continue
        k=col(b,x0,x1)
        require(0<=k<33,'Có ký tự nằm ngoài vùng cột của bảng.')
        require('\ufffd' not in t and '\x00' not in t,'Ký tự nguồn không giải mã được.')
        cells[k].append((t,x0,x1,y))
    result=[]
    for k in range(33):
        v=cells[k]; lines=[]; part=''; last_y=None; last_x=None
        for t,x0,x1,y in v:
            if last_y is not None and abs(y-last_y)>2:
                lines.append(part); part='';last_x=None
            if last_x is not None and x0 < last_x-.5 and t.strip():
                raise ConversionError('Thứ tự ký tự trong ô bị đảo/đè; cần xác minh.')
            if last_x is not None and abs(x0-last_x)<.01 and t.strip() and part and part[-1]==t:
                raise ConversionError('Phát hiện lớp ký tự trùng vị trí.')
            part+=t;last_y=y;last_x=x0
        if part: lines.append(part)
        lines=[unicodedata.normalize('NFC',s.strip()) for s in lines if s.strip()]
        raw=norm(' '.join(lines)) if k in (1,2,32) else ''.join(lines)
        rect=(round(min(a[1] for a in v),2),round(min(a[3] for a in v),2),round(max(a[2] for a in v),2),round(max(a[3] for a in v),2)) if v else None
        result.append(Cell(raw,lines,rect))
    require(result[0].raw.isascii() and result[0].raw.isdigit() and int(result[0].raw)>0 and len(result[0].fragments)==1,'STT không hợp lệ.')
    require(result[1].raw and result[2].raw,'Thiếu tên dịch vụ hoặc đơn vị.')
    for c in result[3:32]: numeric(c.raw)
    return result


def page_stream(chars,b,ys,prior_dates,prior_group,prior_block,page_number,first,footer_before):
    stream=''.join(t for t,*_ in chars)
    # Determine one source-stream anchor for every physical grid band.
    anchors=[]
    # indexed by row-band for speed; select first glyph in column 0
    byband=defaultdict(list)
    for i,(t,x0,x1,y) in enumerate(chars):
        if t.strip() and col(b,x0,x1)==0 and ys[0]-.05<=y<ys[-1]+.05:
            k=bisect.bisect_right(ys,y)-1
            if 0<=k<len(ys)-1: byband[k].append(i)
    for k in range(len(ys)-1):
        require(byband[k],f'Trang {page_number}: hàng vật lý {k+1} không có STT/nhóm.')
        i=byband[k][0]; start=''.join(a[0] for a in chars[i:i+45]);
        kind='header' if start.startswith('STT') else 'group' if GROUP_RE.match(start) else 'row' if chars[i][0].isascii() and chars[i][0].isdigit() else 'unknown'
        require(kind!='unknown',f'Trang {page_number}: hàng {k+1} không xác định được loại.')
        require(not anchors or i>anchors[-1][0],f'Trang {page_number}: thứ tự hàng trong PDF không liên tục.')
        require(kind!='header' or k==0,'Tiêu đề mới ở giữa trang chưa được hỗ trợ.')
        anchors.append((i,kind,k))
    if first:
        prefix=''.join(x[0] for x in chars[:anchors[0][0]])
        require('PHIẾU CÔNG KHAI DỊCH VỤ' in norm(prefix) and 'KHÁM, CHỮA BỆNH NỘI TRÚ' in norm(prefix),'Không đúng biểu mẫu Phiếu công khai dịch vụ nội trú.')
        require(anchors[0][1]=='header','Trang đầu không có tiêu đề ngày.')
    elif anchors[0][0]>0:
        prefix=''.join(x[0] for x in chars[:anchors[0][0]]).strip()
        require(not prefix or (anchors[0][1]=='header' and 'PHIẾU CÔNG KHAI DỊCH VỤ' in norm(prefix)),'Có dữ liệu không xác định trước bảng.')
    # A continuation page after a footer would be a different record/report.
    require(not footer_before,'Phát hiện một bảng khác sau chân trang kết thúc; không tự ghép nhiều phiếu.')
    footer=None
    for i in range(anchors[-1][0],len(chars)):
        t,x0,x1,y=chars[i]
        if t=='G' and y>ys[-1] and abs(x0-b[0])<5 and marker_end(chars,i,'Ghi chú:') is not None:
            footer=i;break
    rows=[]; dates=dict(prior_dates);group=prior_group;block=prior_block; new_block=False
    for j,(i,kind,k) in enumerate(anchors):
        end=anchors[j+1][0] if j+1<len(anchors) else (footer if footer is not None else len(chars))
        segment=chars[i:end]; content=norm(''.join(x[0] for x in segment));
        if kind=='header':
            header=''.join(x[0] for x in segment)
            for label in ('Tên dịch vụ','Đơn vị','Số lượng','Đơn Giá','Thành Tiền','Bảo Hiểm','Bệnh Nhân','Ghi chú'):
                require(label.casefold() in norm(header).casefold(), 'Thiếu nhãn cột bắt buộc: '+label)
            # On this form date labels are painted after the last column caption.
            ends=[marker_end(segment,z,'Ghi chú') for z,a in enumerate(segment)
                  if a[0].startswith('G') and col(b,a[1],a[2])==32]
            ends=[e for e in ends if e is not None]
            require(len(ends)==1,'Không xác định duy nhất vùng nhãn ngày.')
            datechars=defaultdict(list)
            for t,x0,x1,y in segment[ends[0]:]:
                if not t.strip():continue
                c=col(b,x0,x1);require(3<=c<28,'Nhãn ngày nằm ngoài vùng số lượng.')
                datechars[c].append(t)
            d={c:''.join(v) for c,v in sorted(datechars.items())}
            require(d,'Không có cột ngày sử dụng.')
            require(len(set(d.values()))==len(d),'Trùng nhãn ngày trong cùng khối.')
            for day in d.values():
                require(DATE_RE.fullmatch(day) is not None,'Nhãn ngày không đúng dd.mm.')
                try:datetime.strptime(day+'.2000','%d.%m.%Y')
                except ValueError as e:raise ConversionError('Ngày/tháng không hợp lệ.') from e
            if dates and d!=dates:
                block+=1;new_block=True;group=None
            dates=d
        elif kind=='group':
            require(GROUP_RE.match(content) is not None,'Tên nhóm không hợp lệ.')
            group=content
        else:
            require(bool(dates) and group is not None,'Thiếu tiêu đề ngày hoặc nhóm dịch vụ trước dòng.')
            c=parse_cells(segment,b)
            for j,cell in enumerate(c):
                if cell.rect is None:cell.rect=(b[j],ys[k],b[j+1],ys[k+1])
            # A non-empty amount in an unlabeled date column is never silently discarded.
            require(all(not c[z].raw for z in range(3,28) if z not in dates),'Có số lượng ở cột chưa có nhãn ngày.')
            rows.append(Row(page_number,block,group,int(c[0].raw),c,dict(dates),(ys[k],ys[k+1])))
    require(rows,'Trang có lưới nhưng không có dòng dịch vụ.')
    return rows,dates,group,block,footer is not None,new_block


def compare_rows(a,b):
    require(len(a)==len(b),'Hai bộ đọc không thống nhất số dòng.')
    for x,y in zip(a,b):
        require((x.page,x.block,x.group,x.stt,x.date_map)==(y.page,y.block,y.group,y.stt,y.date_map),'Hai bộ đọc không thống nhất cấu trúc dòng.')
        for j,(c,d) in enumerate(zip(x.cells,y.cells)):
            require(c.raw==d.raw and c.fragments==d.fragments,f'Trang {x.page}, STT {x.stt}, cột {j+1}: hai bộ đọc không thống nhất.')


def parse_pdf(path,progress=None):
    path=Path(path)
    require(path.is_file() and path.suffix.lower()=='.pdf','Hãy chọn một tệp PDF hợp lệ.')
    require(0<path.stat().st_size<=MAX_BYTES,'PDF rỗng hoặc vượt giới hạn 100 MB.')
    digest=hashlib.sha256(path.read_bytes()).hexdigest()
    try:
        return _parse(path,digest,progress)
    except ConversionError: raise
    except Exception as e: raise ConversionError('Không thể đọc PDF hoặc cấu trúc không được hỗ trợ ('+type(e).__name__+').') from e


def _parse(path,digest,progress):
    rows=[];date_list=[];stats=[];warnings=[];dates={};grp=None;block=1;footer=False;last={}; seen_groups=set(); original_prefix=None
    with fitz.open(path) as fd:
        require(not fd.needs_pass and not fd.is_encrypted,'PDF có mật khẩu; hãy xuất lại PDF không khóa.')
        require(fd.is_pdf and 0<len(fd)<=MAX_PAGES,'PDF không hợp lệ hoặc vượt giới hạn 500 trang.')
        with pdfplumber.open(path) as pd:
            require(len(fd)==len(pd.pages),'Hai bộ đọc không thống nhất số trang.')
            for i,(p,q) in enumerate(zip(fd,pd.pages),1):
                if progress:progress(i,len(fd))
                require(p.rotation==0,'Trang PDF xoay chưa được hỗ trợ; hãy xuất đúng chiều.')
                a,ys=fitz_grid(p);b,zs=plumber_grid(q)
                if not a and not b:
                    text=norm(p.get_text()); other=norm(q.extract_text() or '')
                    require(footer and text==other and not p.get_images() and (not text or re.fullmatch(r'(?:BSCK(?:I{1,2})?\.?|BS\.?|ThS\.?|TS\.?|PGS\.?|GS\.?)\s+[^\d\n]{1,100}',text)),f'Trang {i}: không có lưới bảng hoặc trang chữ ký không xác định.')
                    stats.append((i,0));warnings.append(f'Trang {i}: chỉ có chữ ký/trang trống sau chân phiếu.');continue
                require(len(a)==len(b)==34 and len(ys)==len(zs) and all(abs(x-y)<.1 for x,y in zip(a,b)) and all(abs(x-y)<.1 for x,y in zip(ys,zs)),f'Trang {i}: hai bộ đọc không thống nhất đường kẻ.')
                fc=fitz_chars(p); pc=plumber_chars(q)
                text=''.join(c[0] for c in fc)
                if 'PHIẾU CÔNG KHAI DỊCH VỤ' in text:
                    prefix=norm(text.split('STTTên dịch vụ',1)[0])
                    require('STTTên dịch vụ' in text,'Không xác định được đầu bảng.')
                    if original_prefix is None:original_prefix=prefix
                    else:require(prefix==original_prefix,'Thông tin đầu phiếu thay đổi; không tự ghép các phiếu khác nhau.')
                x=page_stream(fc,a,ys,dates,grp,block,i,not rows,footer)
                y=page_stream(pc,b,zs,dates,grp,block,i,not rows,footer)
                require(x[1:]==y[1:],'Hai bộ đọc không thống nhất tiêu đề/nhóm/chân trang.')
                compare_rows(x[0],y[0]); rs,dates,grp,block,footer,changed=x
                if changed:warnings.append(f'Trang {i}: khối ngày mới {block}; không tự gộp dòng hoặc cộng chi phí giữa các khối.')
                for day in dates.values():
                    if day not in date_list:date_list.append(day)
                for r in rs:
                    key=(r.block,r.group)
                    expected=last.get(key,0)+1
                    require(r.stt==expected,f'Trang {i}: STT {r.stt} không liên tục (cần {expected}) trong nhóm.')
                    if rows and (rows[-1].block,rows[-1].group)!=key:
                        require(key not in seen_groups,'Nhóm xuất hiện lại không liên tục; cần kiểm tra.')
                    seen_groups.add(key);last[key]=r.stt;rows.append(r)
                require(len(rows)<=MAX_ROWS,'Vượt giới hạn 20.000 dòng.')
                stats.append((i,len(rs)))
                # release pdfplumber's per-page cached chars/edges after use
                q.close()
        pages=len(fd)
    require(rows and footer,'Không tìm thấy đầy đủ bảng và chân phiếu; có thể PDF bị cắt trang.')
    require(hashlib.sha256(path.read_bytes()).hexdigest()==digest,'PDF bị thay đổi trong lúc đọc; hãy thử lại.')
    report=Report(path,digest,pages,rows,date_list,stats,warnings,block)
    if report.wrapped:warnings.append(f'{report.wrapped} ô ghép nhiều dòng; kiểm tra bằng chứng tại sheet Nguon.')
    return report


def audit(row,tolerance=Decimal('0.5')):
    q=[v for v in row.quantities.values() if v is not None]
    total=sum(q,Decimal(0)) if q else None
    p,a,bh,bn=row.money
    expected=total*p if total is not None and p is not None else None
    delta=a-expected if a is not None and expected is not None else None
    paid=bh+bn if bh is not None and bn is not None else None
    diff=a-paid if a is not None and paid is not None else None
    def status(d):return 'Thiếu dữ liệu' if d is None else 'Khớp' if d==0 else 'Trong ngưỡng' if abs(d)<=tolerance else 'Cần kiểm tra'
    return total,p,a,expected,delta,status(delta),bh,bn,paid,diff,status(diff)
