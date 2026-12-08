"""Editable reconstruction of the source statement, separate from audit sheets."""
from __future__ import annotations
from bisect import bisect_right
from hashlib import sha256
from itertools import groupby
from math import ceil
from unicodedata import normalize
import fitz
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.page import PageMargins
from engine import ConversionError, fitz_grid, numeric

COLS=33
HEADERS={1:'STT',2:'T\u00ean d\u1ecbch v\u1ee5 kh\u00e1m b\u1ec7nh, ch\u1eefa b\u1ec7nh',3:'\u0110\u01a1n v\u1ecb',29:'\u0110\u01a1n Gi\u00e1',30:'Th\u00e0nh Ti\u1ec1n',31:'B\u1ea3o Hi\u1ec3m\nThanh To\u00e1n',32:'B\u1ec7nh Nh\u00e2n\nThanh To\u00e1n',33:'Ghi ch\u00fa'}
DAY_HEADING='S\u1ed1 l\u01b0\u1ee3ng (theo ng\u00e0y/th\u00e1ng)'
LINE=Side(style='thin',color='000000')
GRID=Border(left=LINE,right=LINE,top=LINE,bottom=LINE)
NORMAL=Font(name='Times New Roman',size=10,color='000000')
BOLD=Font(name='Times New Roman',size=10,bold=True,color='000000')
TITLE=Font(name='Times New Roman',size=13,bold=True,color='000000')
LEFT=Alignment(horizontal='left',vertical='center',wrap_text=True)
CENTER=Alignment(horizontal='center',vertical='center',wrap_text=True)
NUMBER=Alignment(horizontal='right',vertical='center',shrink_to_fit=True)


def raw_value(k,cell):
    if not cell.raw:return None
    if k==0:return int(cell.raw)
    if 3<=k<=31:
        d=numeric(cell.raw)
        return int(d) if d==d.to_integral_value() else float(d)
    return cell.raw


def raw_format(k,cell):
    if not cell.raw or not 3<=k<=31:return None
    d=numeric(cell.raw)
    decimals=max(0,-d.as_tuple().exponent)
    return ('#,##0' if k>=28 else '0')+('.'+'0'*decimals if decimals else '')


def line_items(page):
    out=[]
    for block in page.get_text('dict',flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)['blocks']:
        for line in block.get('lines',[]):
            text=normalize('NFC',''.join(s['text'] for s in line['spans']).strip())
            if not text:continue
            x,y,_,bottom=line['bbox']
            out.append((x,y,bottom,text))
    return sorted(out,key=lambda item:(item[1],item[0]))


def surroundings(report):
    if sha256(report.source.read_bytes()).hexdigest()!=report.sha256:
        raise ConversionError('PDF changed before form export.')
    first={}
    for r in report.rows:first.setdefault(r.block,r.page)
    last=report.rows[-1].page;heads={};foot=[];note_found=False
    with fitz.open(report.source) as doc:
        for block,pgno in first.items():
            page=doc[pgno-1];bounds,ys=fitz_grid(page)
            head=[x for x in line_items(page) if x[1]<ys[0]-0.5]
            if not any('PHI\u1ebeU C\u00d4NG KHAI D\u1ecaCH V\u1ee4' in x[3] for x in head):
                raise ConversionError('Cannot preserve the source form heading.')
            heads[block]=(bounds,head)
        for pgno in range(last,len(doc)+1):
            page=doc[pgno-1];items=line_items(page)
            if pgno==last:
                _,ys=fitz_grid(page)
                candidates=[x for x in items if x[1]>=ys[-1]-1 and x[3].startswith('Ghi ch\u00fa:')]
                if not candidates:raise ConversionError('Cannot preserve the source form footer.')
                start=min(x[1] for x in candidates);items=[x for x in items if x[1]>=start-0.5];note_found=True
            if items:foot.append(items)
    if not note_found or sha256(report.source.read_bytes()).hexdigest()!=report.sha256:
        raise ConversionError('Source form missing or changed during export.')
    return heads,foot


def line_bands(items):
    bands=[]
    for item in items:
        if not bands or item[1]-bands[-1][0][1]>2.5:bands.append([item])
        else:bands[-1].append(item)
    return [sorted(b,key=lambda item:item[0]) for b in bands]


def add_form(wb,report):
    """Return the form's original-column row map and expected values for read-back."""
    heads,foot=surroundings(report)
    ws=wb.create_sheet('Form_goc',0);wb.active=0
    ws.sheet_view.showGridLines=False;ws.sheet_view.zoomScale=90
    widths=[5,44,9]+[5.5]*25+[12,13,14,14,21]
    for r in report.rows:
        for k in range(3,32):
            if r.cells[k].raw:widths[k]=max(widths[k],min(24,len(r.cells[k].raw)+2))
    widths[3:28]=[max(widths[3:28])]*25
    for j,width in enumerate(widths,1):ws.column_dimensions[L(j)].width=width
    expected={};data_rows=[];first_header=None;row=1
    def put(r,c,value,font=NORMAL,alignment=LEFT,border=None,fmt=None):
        cell=ws.cell(r,c,value)
        if isinstance(value,str):cell.data_type='s'
        cell.font=font;cell.alignment=alignment
        if border:cell.border=border
        if fmt:cell.number_format=fmt
        expected.setdefault(r,[None]*COLS)[c-1]=value
    def merge(r,c,z,value,font=NORMAL,alignment=LEFT,endrow=None,bordered=False):
        e=r if endrow is None else endrow
        if bordered:
            for rr in range(r,e+1):
                for cc in range(c,z+1):ws.cell(rr,cc).border=GRID
        if c!=z or r!=e:ws.merge_cells(start_row=r,start_column=c,end_row=e,end_column=z)
        put(r,c,value,font,alignment,GRID if bordered else None)
    def height_for(text,width):
        return min(409,max(16,13*sum(max(1,ceil(len(line)/max(5,width*0.9))) for line in text.split('\n'))+3))
    def write_bands(items,bounds):
        nonlocal row
        prev=None
        for band in line_bands(items):
            if prev is not None and band[0][1]-prev>26:
                ws.row_dimensions[row].height=18;row+=1
            prev=band[0][1]
            positioned={}
            for x,_,__,text in band:
                c=max(1,min(COLS,bisect_right(bounds,x)))
                positioned.setdefault(c,[]).append(text)
            starts=sorted(positioned);h=18
            for idx,c in enumerate(starts):
                z=starts[idx+1]-1 if idx+1<len(starts) else COLS
                text='\n'.join(positioned[c]);title=text.startswith(('PHI\u1ebeU C\u00d4NG KHAI','KH\u00c1M, CH\u1eeeA B\u1ec6NH'))
                merge(row,c,z,text,TITLE if title else NORMAL,CENTER if title else LEFT)
                h=max(h,22 if title else 18,height_for(text,sum(widths[c-1:z])))
            ws.row_dimensions[row].height=h;row+=1
    for block,items in groupby(report.rows,key=lambda r:r.block):
        rows=list(items);bounds,head=heads[block]
        if row>1:
            ws.row_breaks.append(Break(id=row-1));row+=1
        write_bands(head,bounds);ws.row_dimensions[row].height=9;row+=1
        if first_header is None:first_header=row
        for c,label in HEADERS.items():merge(row,c,c,label,BOLD,CENTER,endrow=row+1,bordered=True)
        merge(row,4,28,DAY_HEADING,BOLD,CENTER,bordered=True)
        for c in range(4,29):put(row+1,c,rows[0].date_map.get(c-1),BOLD,CENTER,GRID)
        ws.row_dimensions[row].height=23;ws.row_dimensions[row+1].height=20;row+=2
        previous=None
        for r in rows:
            if r.group!=previous:
                merge(row,1,COLS,r.group,BOLD,LEFT,bordered=True);ws.row_dimensions[row].height=18;row+=1;previous=r.group
            data_rows.append(row)
            for k,cell in enumerate(r.cells):
                value=raw_value(k,cell)
                align=LEFT if k in (1,32) else NUMBER if 3<=k<=31 else CENTER
                put(row,k+1,value,NORMAL,align,GRID,raw_format(k,cell))
            ws.row_dimensions[row].height=max(height_for(r.name,widths[1]),height_for(r.cells[32].raw,widths[32]),height_for(r.cells[2].raw,widths[2]))
            row+=1
    row+=1
    for items in foot:write_bands(items,bounds)
    ws.freeze_panes=f'D{first_header+2}'
    ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A4;ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0
    ws.page_margins=PageMargins(left=.2,right=.2,top=.25,bottom=.25,header=.1,footer=.1)
    ws.print_options.horizontalCentered=True;ws.print_area=f'A1:AG{row-1}'
    if report.blocks==1:ws.print_title_rows=f'{first_header}:{first_header+1}'
    return data_rows,expected,row-1


def verify_form(workbook,plan):
    _,expected,last=plan
    sheet=workbook['Form_goc'];sheet.reset_dimensions()
    for row,values in enumerate(sheet.iter_rows(min_row=1,max_row=last,max_col=COLS,values_only=True),1):
        if tuple(expected.get(row,[None]*COLS))!=values:
            raise ConversionError(f'Form read-back mismatch at row {row}.')
