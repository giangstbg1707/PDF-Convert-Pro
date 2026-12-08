"""PDF Convert Pro - Windows desktop UI and command-line runner."""
from __future__ import annotations
import argparse, json, os, queue, subprocess, sys, threading
from pathlib import Path
from decimal import Decimal, InvalidOperation
from engine import VERSION, parse_pdf, numeric, ConversionError
from exporter import write_book, available_name
from runner import run_batch


def open_local(path):
    if sys.platform=='win32':os.startfile(str(path))
    elif sys.platform=='darwin':subprocess.Popen(['open',str(path)])
    else:subprocess.Popen(['xdg-open',str(path)])


def gui():
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    import fitz
    root=tk.Tk();root.title('PDF Convert Pro | '+VERSION);root.geometry('1100x700');root.minsize(850,560)
    root.configure(bg='#F3F5F7');style=ttk.Style(root)
    style.theme_use('clam');style.configure('.',font=('Segoe UI',10),background='#F3F5F7',foreground='#20313D')
    style.configure('TButton',padding=(13,8));style.configure('Accent.TButton',background='#176D79',foreground='white',font=('Segoe UI',10,'bold'));style.map('Accent.TButton',background=[('active','#115D68'),('disabled','#A0B8BA')])
    style.configure('Treeview',rowheight=31,fieldbackground='white',background='white');style.configure('Treeview.Heading',font=('Segoe UI',10,'bold'),padding=7)
    style.configure('Card.TFrame',background='white');style.configure('Card.TLabel',background='white');style.configure('Title.TLabel',font=('Segoe UI',25,'bold'));style.configure('Sub.TLabel',font=('Segoe UI',10),foreground='#526572')
    files=[];results={};q=queue.Queue();cancel=threading.Event();busy=False
    folder=tk.StringVar(value=str(Path.home()/'Documents'/'PDF Convert Pro'));tolerance=tk.StringVar(value='0.5');status=tk.StringVar(value='Chọn PDF để bắt đầu.');count=tk.StringVar(value='0 tệp đã chọn');progress_var=tk.DoubleVar(value=0)
    outer=ttk.Frame(root,padding=24);outer.pack(fill='both',expand=True)
    ttk.Label(outer,text='PDF Convert Pro',style='Title.TLabel').pack(anchor='w')
    ttk.Label(outer,text='Bảng kê dịch vụ → Excel   •   Xử lý tại máy tính   •   Đối soát và truy xuất nguồn',style='Sub.TLabel').pack(anchor='w',pady=(0,20))
    controls=ttk.Frame(outer);controls.pack(fill='x',pady=(0,10))
    def choose():
        picks=filedialog.askopenfilenames(title='Chọn PDF bảng kê',filetypes=[('PDF','*.pdf')])
        for p in picks:
            pp=Path(p)
            if pp not in files:files.append(pp);tree.insert('','end',iid=str(len(files)-1),values=(pp.name,'Chờ xử lý',''))
        count.set(f'{len(files)} tệp đã chọn')
    def clear():
        files.clear();results.clear();tree.delete(*tree.get_children());count.set('0 tệp đã chọn');status.set('Đã xóa danh sách.');progress_var.set(0)
    add=ttk.Button(controls,text='+ Chọn PDF',command=choose);add.pack(side='left')
    clear_btn=ttk.Button(controls,text='Xóa danh sách',command=clear);clear_btn.pack(side='left',padx=8)
    ttk.Label(controls,textvariable=count,style='Sub.TLabel').pack(side='left',padx=12)
    settings=ttk.Frame(outer,padding=(0,8));settings.pack(fill='x');settings.columnconfigure(1,weight=1)
    ttk.Label(settings,text='Thư mục Excel').grid(row=0,column=0,sticky='w',padx=(0,12));entry=ttk.Entry(settings,textvariable=folder);entry.grid(row=0,column=1,sticky='ew',ipady=5)
    def browse():
        p=filedialog.askdirectory(title='Chọn thư mục lưu Excel')
        if p:folder.set(p)
    browse_btn=ttk.Button(settings,text='Chọn thư mục',command=browse);browse_btn.grid(row=0,column=2,padx=(8,0))
    ttk.Label(settings,text='Ngưỡng đối soát (đ)').grid(row=1,column=0,sticky='w',pady=7);tol=ttk.Entry(settings,textvariable=tolerance,width=12);tol.grid(row=1,column=1,sticky='w',pady=7)
    ttk.Label(settings,text='Mặc định 0,5 đ; không tự sửa dữ liệu.',style='Sub.TLabel').grid(row=1,column=1,sticky='w',padx=(105,0))
    frame=ttk.Frame(outer);frame.pack(fill='both',expand=True,pady=(6,12));frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
    tree=ttk.Treeview(frame,columns=('pdf','status','info'),show='headings',selectmode='browse')
    for k,t,w in [('pdf','Tệp PDF',270),('status','Trạng thái',170),('info','Kết quả / Cảnh báo',520)]:tree.heading(k,text=t);tree.column(k,width=w,minwidth=100,anchor='w')
    y=ttk.Scrollbar(frame,orient='vertical',command=tree.yview);x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview);tree.configure(yscrollcommand=y.set,xscrollcommand=x.set);tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew')
    tree.tag_configure('warning',foreground='#9A5A12');tree.tag_configure('fail',foreground='#A12433');tree.tag_configure('success',foreground='#147349')
    bar=ttk.Progressbar(outer,variable=progress_var,maximum=100);bar.pack(fill='x');ttk.Label(outer,textvariable=status,style='Sub.TLabel',wraplength=1000).pack(anchor='w',pady=(6,12))
    actions=ttk.Frame(outer);actions.pack(fill='x')
    def selected():
        s=tree.selection();return results.get(s[0]) if s else None
    def show_details():
        r=selected()
        if not r:messagebox.showinfo('Chi tiết','Chọn một dòng đã xử lý.');return
        s=r.get('stats');lines=[r['status'],r['detail']]
        if s:
            lines+=['', 'Đối soát SL × đơn giá: '+str(s['qty_status']), 'Đối soát BH + BN: '+str(s['payment_status']), '']+r['report'].warnings
        messagebox.showinfo('Chi tiết kiểm tra','\n'.join(lines))
    def open_result():
        r=selected()
        if r and r.get('output'):
            try:open_local(r['output'])
            except OSError:messagebox.showerror('Không mở được','Hãy mở Excel từ thư mục lưu.')
        else:messagebox.showinfo('Mở Excel','Chọn tệp đã xuất thành công.')
    def preview():
        r=selected()
        if not r or not r.get('report'):messagebox.showinfo('Xem nguồn','Chọn tệp đã xuất thành công.');return
        report=r['report'];win=tk.Toplevel(root);win.title('Data Inspector | '+report.source.name);win.geometry('1120x660');win.minsize(800,480)
        ttk.Label(win,text='Nhấp đúp vào một ô để xem bằng chứng PDF',font=('Segoe UI',13,'bold'),padding=12).pack(anchor='w')
        info=tk.StringVar(value='Ô ghép nhiều dòng được ghi lại tại sheet Nguon.');ttk.Label(win,textvariable=info,wraplength=1000,padding=(12,0,12,8)).pack(anchor='w')
        cols=['Trang','Khối','Nhóm','STT','Tên dịch vụ','Đơn vị']+report.dates+['Đơn giá','Thành tiền','BHYT','BN','Ghi chú'];ids=[str(i) for i in range(len(cols))]
        body=ttk.Frame(win,padding=10);body.pack(fill='both',expand=True);body.columnconfigure(0,weight=1);body.rowconfigure(0,weight=1)
        tv=ttk.Treeview(body,columns=ids,show='headings',selectmode='browse');
        for i,t in enumerate(cols):tv.heading(str(i),text=t);tv.column(str(i),width=340 if i==4 else 190 if i==2 else 110 if i>=6 else 65,stretch=False)
        sy=ttk.Scrollbar(body,orient='vertical',command=tv.yview);sx=ttk.Scrollbar(body,orient='horizontal',command=tv.xview);tv.configure(yscrollcommand=sy.set,xscrollcommand=sx.set);tv.grid(row=0,column=0,sticky='nsew');sy.grid(row=0,column=1,sticky='ns');sx.grid(row=1,column=0,sticky='ew')
        for i,row in enumerate(report.rows):
            d={v:row.cells[k].raw for k,v in row.date_map.items()};tv.insert('','end',iid=str(i),values=[row.page,row.block,row.group,row.stt,row.name,row.cells[2].raw]+[d.get(day,'') for day in report.dates]+[c.raw for c in row.cells[28:33]])
        def inspect(event):
            item=tv.identify_row(event.y);cid=tv.identify_column(event.x)
            if not item or not cid:return
            ri=int(item);ci=int(cid[1:])-1;row=report.rows[ri];n=len(report.dates)
            idx={3:0,4:1,5:2}.get(ci)
            if 6<=ci<6+n:idx=next((k for k,v in row.date_map.items() if v==report.dates[ci-6]),None)
            if 6+n<=ci<11+n:idx=28+ci-6-n
            if idx is None:info.set('Đây là trường cấu trúc hoặc ngày không có trong khối nguồn.');return
            c=row.cells[idx];info.set(f'Trang {row.page} · STT {row.stt} · {cols[ci]} · '+(' | '.join(c.fragments) or '(ô trống)'))
            if not c.rect:return
            try:
                import hashlib
                if hashlib.sha256(report.source.read_bytes()).hexdigest()!=report.sha256:raise ValueError('PDF đã thay đổi')
                with fitz.open(report.source) as doc:
                    pg=doc[row.page-1];a,b,z,w=c.rect;highlight=fitz.Rect(a-1,b-7,z+1,w+2)&pg.rect
                    clip=fitz.Rect(a-45,b-25,max(z+45,a+120),w+25)&pg.rect
                    scale=min(4,920/max(1,clip.width),500/max(1,clip.height));pix=pg.get_pixmap(matrix=fitz.Matrix(scale,scale),clip=clip,alpha=False)
                    image=tk.PhotoImage(data=pix.tobytes('png'))
                ev=tk.Toplevel(win);ev.title('Bằng chứng PDF — trang '+str(row.page));ev.configure(bg='white');ttk.Label(ev,text='Mảnh nguồn: '+(' | '.join(c.fragments) or '(ô trống)'),wraplength=900,padding=10).pack(anchor='w')
                canvas=tk.Canvas(ev,width=image.width(),height=image.height(),bg='white',highlightthickness=0);canvas.pack(padx=12,pady=8);canvas.create_image(0,0,image=image,anchor='nw');canvas.image=image
                canvas.create_rectangle((highlight.x0-clip.x0)*scale,(highlight.y0-clip.y0)*scale,(highlight.x1-clip.x0)*scale,(highlight.y1-clip.y0)*scale,outline='#D97706',width=2)
                ttk.Label(ev,text='Khung chỉ vị trí xấp xỉ ký tự/baseline; dữ liệu bị chồng cần xác minh thủ công.',wraplength=900,padding=10).pack(anchor='w')
            except Exception:messagebox.showerror('Không xem được nguồn','PDF không còn tại vị trí cũ, đã thay đổi hoặc không đọc được.')
        tv.bind('<Double-1>',inspect)
    def start():
        nonlocal busy
        if busy or not files:return
        try:
            t=Decimal(tolerance.get().strip().replace(',','.'));assert t.is_finite() and 0<=t<=1000
            out=Path(folder.get().strip());assert folder.get().strip();out.mkdir(parents=True,exist_ok=True)
        except (InvalidOperation,AssertionError,OSError):messagebox.showerror('Thiết lập không hợp lệ','Kiểm tra thư mục xuất và ngưỡng từ 0 đến 1000 đồng.');return
        busy=True;cancel.clear();results.clear();progress_var.set(0)
        for i,p in enumerate(files):tree.item(str(i),values=(p.name,'Chờ xử lý',''),tags=())
        for b in (add,clear_btn,browse_btn,convert,entry,tol):b.configure(state='disabled')
        stop.configure(state='normal')
        def worker():
            try:run_batch(list(files),out,t,lambda k,v:q.put((k,v)),cancel.is_set)
            finally:q.put(('done',None))
        threading.Thread(target=worker,daemon=True).start()
    convert=ttk.Button(actions,text='Chuyển đổi sang Excel',style='Accent.TButton',command=start);convert.pack(side='left')
    stop=ttk.Button(actions,text='Dừng sau tệp hiện tại',command=lambda:cancel.set(),state='disabled');stop.pack(side='left',padx=8)
    ttk.Button(actions,text='Chi tiết',command=show_details).pack(side='right');ttk.Button(actions,text='Xem nguồn',command=preview).pack(side='right',padx=8);ttk.Button(actions,text='Mở Excel',command=open_result).pack(side='right')
    def drain():
        nonlocal busy
        try:
            while True:
                k,v=q.get_nowait()
                if k=='start':i,n,p=v;status.set(f'Đang xử lý {i}/{n}: {p.name}');tree.item(str(i-1),values=(p.name,'Đang xử lý',''))
                elif k=='page':p,n=v;status.set(f'Đang kiểm tra trang {p}/{n}…')
                elif k=='result':
                    idx=str(files.index(v['file']));results[idx]=v;tag='fail' if v['status']=='KHÔNG XUẤT' else 'success' if v['status']=='ĐẠT KỸ THUẬT' else 'warning';tree.item(idx,values=(v['file'].name,v['status'],v['detail']),tags=(tag,));progress_var.set(len(results)/len(files)*100)
                elif k=='done':
                    busy=False
                    for b in (add,clear_btn,browse_btn,convert,entry,tol):b.configure(state='normal')
                    stop.configure(state='disabled');status.set(f'Đã xử lý {len(results)}/{len(files)} tệp. Chọn một dòng để xem kết quả hoặc nguồn.')
        except queue.Empty:pass
        root.after(120,drain)
    def closing():
        if busy:
            messagebox.showinfo('Đang chuyển đổi','Hãy dừng và chờ tệp hiện tại hoàn tất để tránh ngắt ghi dữ liệu.');return
        root.destroy()
    root.protocol('WM_DELETE_WINDOW',closing);root.after(120,drain)
    if os.environ.get('PDFCONVERT_GUI_SMOKE')=='1':root.after(600,root.destroy)
    root.mainloop()


def main(argv=None):
    parser=argparse.ArgumentParser(description='PDF Convert Pro - local fixed-form converter')
    parser.add_argument('--cli',nargs='+',metavar='PDF');parser.add_argument('--out',type=Path,default=Path.cwd());parser.add_argument('--tolerance',default='0.5');parser.add_argument('--smoke',nargs=3,metavar=('PDF','XLSX','REPORT'))
    args=parser.parse_args(argv)
    if args.smoke:
        src,dest,report_path=map(Path,args.smoke)
        try:
            r=parse_pdf(src);s=write_book(r,dest);report_path.write_text(json.dumps({'ok':True,'rows':s['rows'],'dates':s['dates']},ensure_ascii=False),encoding='utf-8');return 0
        except Exception as e:report_path.write_text(json.dumps({'ok':False,'error':str(e)},ensure_ascii=False),encoding='utf-8');return 1
    if args.cli:
        try:t=Decimal(args.tolerance.replace(',','.'))
        except InvalidOperation:return 2
        res=run_batch(args.cli,args.out,t)
        for r in res:print(r['file'].name,r['status'],r['detail'])
        return 1 if any(r['status']=='KHÔNG XUẤT' for r in res) else 0
    gui();return 0


if __name__=='__main__':raise SystemExit(main())
