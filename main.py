"""PDF Convert Pro - Windows desktop UI and command-line runner."""
from __future__ import annotations
import argparse, json, os, queue, subprocess, sys, threading, time
from pathlib import Path
from decimal import Decimal, InvalidOperation
from engine import VERSION, parse_pdf, numeric, ConversionError
from exporter import write_book, available_name
from runner import run_batch


def open_local(path):
    if sys.platform=='win32':os.startfile(str(path))
    elif sys.platform=='darwin':subprocess.Popen(['open',str(path)])
    else:subprocess.Popen(['xdg-open',str(path)])


def gui(smoke=None):
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    import fitz
    root=tk.Tk();root.title('PDF Convert Pro | '+VERSION)
    # Leave room for the Windows taskbar; never reserve the table's requested height
    # ahead of the action controls.
    sw,sh=root.winfo_screenwidth(),root.winfo_screenheight()
    root.minsize(min(760,max(360,sw-40)),min(480,max(300,sh-90)))
    root.geometry(f'{min(1100,max(360,sw-40))}x{min(700,max(300,sh-100))}')
    if smoke:root.tk.call('tk','scaling',2.6667)  # simulated high font scale for GUI regression

    root.configure(bg='#F3F5F7');style=ttk.Style(root)
    style.theme_use('clam');style.configure('.',font=('Segoe UI',10),background='#F3F5F7',foreground='#20313D')
    style.configure('TButton',padding=(9,5));style.configure('Accent.TButton',background='#176D79',foreground='white',font=('Segoe UI',10,'bold'));style.map('Accent.TButton',background=[('active','#115D68'),('disabled','#A0B8BA')])
    style.configure('Treeview',rowheight=31,fieldbackground='white',background='white');style.configure('Treeview.Heading',font=('Segoe UI',10,'bold'),padding=7)
    style.configure('Card.TFrame',background='white');style.configure('Card.TLabel',background='white');style.configure('Title.TLabel',font=('Segoe UI',25,'bold'));style.configure('Sub.TLabel',font=('Segoe UI',10),foreground='#526572')
    files=[];results={};q=queue.Queue();cancel=threading.Event();busy=False;active_since=None;worker_error=None;smoke_code=1
    folder=tk.StringVar(value=str(Path.home()/'Documents'/'PDF Convert Pro'));tolerance=tk.StringVar(value='0.5');status=tk.StringVar(value='Chọn PDF để bắt đầu.');count=tk.StringVar(value='0 tệp đã chọn');progress_var=tk.DoubleVar(value=0)
    elapsed=tk.StringVar(value='');outer=ttk.Frame(root,padding=16);outer.pack(fill='both',expand=True)
    ttk.Label(outer,text='PDF Convert Pro',style='Title.TLabel').pack(anchor='w')
    ttk.Label(outer,text='Bảng kê dịch vụ → Excel   •   Xử lý tại máy tính   •   Đối soát và truy xuất nguồn',style='Sub.TLabel').pack(anchor='w',pady=(0,8))
    controls=ttk.Frame(outer);controls.pack(fill='x',pady=(0,5))
    def add_paths(picks):
        for p in picks:
            pp=Path(p)
            if pp not in files:
                files.append(pp);tree.insert('','end',iid=str(len(files)-1),values=(pp.name,'Chờ xử lý',''))
        count.set(f'{len(files)} tệp')
        if files:
            convert.configure(state='normal')
            status.set('Đã chọn PDF. Nhấn Chuyển đổi Excel để bắt đầu.')
    def choose():
        add_paths(filedialog.askopenfilenames(title='Chọn PDF bảng kê',filetypes=[('PDF','*.pdf')]))
    def clear():
        files.clear();results.clear();tree.delete(*tree.get_children());count.set('0 tệp');status.set('Đã xóa danh sách.');progress_var.set(0);elapsed.set('')
        convert.configure(state='disabled')
    add=ttk.Button(controls,text='+ Chọn PDF',command=choose);add.pack(side='left')
    settings=ttk.Frame(outer,padding=(0,3));settings.pack(fill='x');settings.columnconfigure(1,weight=1)
    ttk.Label(settings,text='Thư mục Excel').grid(row=0,column=0,sticky='w',padx=(0,12));entry=ttk.Entry(settings,textvariable=folder);entry.grid(row=0,column=1,sticky='ew',ipady=5)
    def browse():
        p=filedialog.askdirectory(title='Chọn thư mục lưu Excel')
        if p:folder.set(p)
    browse_btn=ttk.Button(settings,text='Chọn thư mục',command=browse);browse_btn.grid(row=0,column=2,padx=(8,0))
    ttk.Label(settings,text='Ngưỡng đối soát (đ)').grid(row=1,column=0,sticky='w',pady=7);tol=ttk.Entry(settings,textvariable=tolerance,width=12);tol.grid(row=1,column=1,sticky='w',pady=7)
    ttk.Label(settings,text='Không sửa số liệu nguồn.',style='Sub.TLabel').grid(row=1,column=2,sticky='e')
    actions=ttk.Frame(outer);actions.pack(fill='x',pady=(2,5))
    for j in range(4):actions.columnconfigure(j,weight=1,uniform='action')
    clear_btn=ttk.Button(actions,text='Xóa danh sách',command=clear);clear_btn.grid(row=0,column=0,sticky='ew',padx=(0,3))
    statusline=ttk.Frame(outer);statusline.pack(fill='x')
    ttk.Label(statusline,textvariable=elapsed,style='Sub.TLabel').pack(side='right',padx=(8,0))
    ttk.Label(statusline,textvariable=count,style='Sub.TLabel').pack(side='right',padx=(8,0))
    ttk.Label(statusline,textvariable=status,style='Sub.TLabel').pack(side='left',fill='x',expand=True)
    bar=ttk.Progressbar(outer,variable=progress_var,maximum=100);bar.pack(fill='x',pady=(3,5))
    # The only expanding widget is packed LAST, so it shrinks before controls.
    frame=ttk.Frame(outer);frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
    tree=ttk.Treeview(frame,columns=('pdf','status','info'),show='headings',selectmode='browse',height=4)
    for k,t,w in [('pdf','Tệp PDF',270),('status','Trạng thái',170),('info','Kết quả / Cảnh báo',520)]:tree.heading(k,text=t);tree.column(k,width=w,minwidth=100,anchor='w')
    y=ttk.Scrollbar(frame,orient='vertical',command=tree.yview);x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview);tree.configure(yscrollcommand=y.set,xscrollcommand=x.set);tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew')
    tree.tag_configure('warning',foreground='#9A5A12');tree.tag_configure('fail',foreground='#A12433');tree.tag_configure('success',foreground='#147349')
    frame.pack(fill='both',expand=True,pady=(3,0))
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
        nonlocal busy,active_since,worker_error
        if busy or not files:return
        try:
            t=Decimal(tolerance.get().strip().replace(',','.'));assert t.is_finite() and 0<=t<=1000
            out=Path(folder.get().strip());assert folder.get().strip();out.mkdir(parents=True,exist_ok=True)
        except (InvalidOperation,AssertionError,OSError):messagebox.showerror('Thiết lập không hợp lệ','Kiểm tra thư mục xuất và ngưỡng từ 0 đến 1000 đồng.');return
        busy=True;worker_error=None;cancel.clear();results.clear();progress_var.set(0);active_since=time.monotonic()
        status.set('Đang bắt đầu chuyển đổi…');elapsed.set('0,0 s')
        for i,p in enumerate(files):tree.item(str(i),values=(p.name,'Chờ xử lý',''),tags=())
        for b in (add,clear_btn,browse_btn,convert,entry,tol):b.configure(state='disabled')
        stop.configure(state='normal')
        snapshot=list(files)
        def worker():
            try:run_batch(snapshot,out,t,lambda k,v:q.put((k,v)),cancel.is_set)
            except Exception as exc:q.put(('error',type(exc).__name__))
            finally:q.put(('done',None))
        try:threading.Thread(target=worker,daemon=True).start()
        except Exception as exc:q.put(('error',type(exc).__name__));q.put(('done',None))
    convert=ttk.Button(controls,text='Chuyển đổi Excel',style='Accent.TButton',command=start,state='disabled');convert.pack(side='left',padx=8)
    def request_stop():
        cancel.set();stop.configure(state='disabled')
    stop=ttk.Button(controls,text='Dừng sau tệp này',command=request_stop,state='disabled');stop.pack(side='left')
    detail_btn=ttk.Button(actions,text='Chi tiết',command=show_details);detail_btn.grid(row=0,column=1,sticky='ew',padx=3)
    preview_btn=ttk.Button(actions,text='Xem nguồn',command=preview);preview_btn.grid(row=0,column=2,sticky='ew',padx=3)
    open_btn=ttk.Button(actions,text='Mở Excel',command=open_result);open_btn.grid(row=0,column=3,sticky='ew',padx=(3,0))
    def drain():
        nonlocal busy,active_since,worker_error
        try:
            for _ in range(150):
                k,v=q.get_nowait()
                if k=='start':
                    i,n,src=v;active_since=time.monotonic();status.set(f'Đang đọc PDF {i}/{n}');tree.item(str(i-1),values=(src.name,'Đang đọc PDF',''))
                elif k=='page':
                    pg,n=v;status.set(f'Đang đọc và đối chiếu trang {pg}/{n}')
                elif k=='stage':
                    src,stage=v
                    idx=str(files.index(src));status.set(stage)
                    tree.item(idx,values=(src.name,stage,''))
                elif k=='result':
                    idx=str(files.index(v['file']));results[idx]=v;tag='fail' if v['status']=='KHÔNG XUẤT' else 'success' if v['status']=='ĐẠT KỸ THUẬT' else 'warning'
                    detail=v['detail']+f" · {v.get('duration_seconds',0):.2f} s"
                    tree.item(idx,values=(v['file'].name,v['status'],detail),tags=(tag,))
                    progress_var.set(len(results)/len(files)*100)
                elif k=='error':
                    worker_error=v
                elif k=='done':
                    busy=False;active_since=None;elapsed.set('')
                    for b in (add,clear_btn,browse_btn,entry,tol):b.configure(state='normal')
                    convert.configure(state='normal' if files else 'disabled');stop.configure(state='disabled')
                    if worker_error:status.set(f'Lỗi tác vụ ({worker_error}). Kiểm tra thư mục xuất và thử lại.')
                    elif cancel.is_set() and len(results)<len(files):status.set(f'Đã dừng: {len(results)}/{len(files)} tệp hoàn tất.')
                    else:status.set(f'Đã xử lý {len(results)}/{len(files)} tệp. Chọn dòng để mở Excel hoặc xem nguồn.')
        except queue.Empty:pass
        except Exception as exc:
            worker_error=type(exc).__name__;status.set(f'Lỗi cập nhật trạng thái ({worker_error}).')
        finally:
            if busy and active_since is not None:
                elapsed.set(f'{time.monotonic()-active_since:.1f} s'+(' · Đang dừng' if cancel.is_set() else ''))
            root.after(120,drain)
    def closing():
        if busy:
            messagebox.showinfo('Đang chuyển đổi','Hãy dừng và chờ tệp hiện tại hoàn tất để tránh ngắt ghi dữ liệu.');return
        root.destroy()
    root.protocol('WM_DELETE_WINDOW',closing);root.after(120,drain)
    if smoke:
        src,out,proof=map(Path,smoke)
        started=time.monotonic()
        def finish(ok,error=None):
            nonlocal smoke_code
            result={'ok':ok,'version':VERSION,'simulated_tk_scaling':float(root.tk.call('tk','scaling')),'geometry':root.winfo_geometry(),'layout_checked':ok,'gui_conversion_checked':ok}
            if ok:
                r=results['0'];result.update(rows=r['stats']['rows'],dates=r['stats']['dates'],duration_seconds=r['duration_seconds'])
            if error:result['error']=str(error)
            proof.write_text(json.dumps(result,ensure_ascii=False),encoding='utf-8')
            smoke_code=0 if ok else 1;root.destroy()
        def check_visible(widget):
            x=widget.winfo_rootx()-root.winfo_rootx();y=widget.winfo_rooty()-root.winfo_rooty()
            if not widget.winfo_viewable() or widget.winfo_width()<=1 or widget.winfo_height()<=1 or x<0 or y<0 or x+widget.winfo_width()>root.winfo_width() or y+widget.winfo_height()>root.winfo_height():
                raise RuntimeError('Action not fully visible: '+widget.cget('text'))
        def poll():
            try:
                if busy:
                    if time.monotonic()-started>50:raise RuntimeError('GUI conversion timed out')
                    root.after(100,poll);return
                r=results.get('0')
                if not r or not r.get('output') or not r['output'].is_file():raise RuntimeError('GUI did not export a workbook')
                from openpyxl import load_workbook
                w=load_workbook(r['output'],read_only=True,data_only=True)
                try:
                    if r['stats']['rows']!=5 or r['stats']['dates']!=7 or w['Du_lieu']['G5'].value!=.00019 or w.active.title!='Form_goc' or w['Form_goc'].max_column!=33:raise RuntimeError('Unexpected GUI workbook values')
                finally:w.close()
                root.update_idletasks();check_visible(convert)
                if convert.instate(['disabled']):raise RuntimeError('Convert action remained disabled')
                finish(True)
            except Exception as exc:finish(False,exc)
        def begin_smoke():
            try:
                root.geometry('850x560');root.update_idletasks()
                for w in (add,convert,stop,clear_btn,detail_btn,preview_btn,open_btn):check_visible(w)
                folder.set(str(out))
                # Invoke the same selection and button callbacks as normal use;
                # substitute only the native file picker to avoid manual input.
                original=filedialog.askopenfilenames
                try:
                    filedialog.askopenfilenames=lambda **kw:(str(src),)
                    add.invoke()
                finally:filedialog.askopenfilenames=original
                if len(files)!=1 or convert.instate(['disabled']):raise RuntimeError('PDF selection did not enable convert')
                convert.invoke()
                if not busy:raise RuntimeError('Convert action did not start worker')
                root.after(100,poll)
            except Exception as exc:finish(False,exc)
        root.after(200,begin_smoke)
    elif os.environ.get('PDFCONVERT_GUI_SMOKE')=='1':root.after(600,root.destroy)
    root.mainloop()
    return smoke_code if smoke else 0


def main(argv=None):
    parser=argparse.ArgumentParser(description='PDF Convert Pro - local fixed-form converter')
    parser.add_argument('--cli',nargs='+',metavar='PDF');parser.add_argument('--out',type=Path,default=Path.cwd());parser.add_argument('--tolerance',default='0.5');parser.add_argument('--smoke',nargs=3,metavar=('PDF','XLSX','REPORT'))
    parser.add_argument('--gui-smoke',nargs=3,metavar=('PDF','OUTPUT_DIR','REPORT'))
    args=parser.parse_args(argv)
    if args.gui_smoke:return gui(args.gui_smoke)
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
    return gui()


if __name__=='__main__':raise SystemExit(main())
