"""Local batch execution, no networking or persistent logs."""
from pathlib import Path
from decimal import Decimal
import hashlib, time
from engine import parse_pdf, ConversionError
from exporter import write_book,available_name


def run_batch(files,out_dir,tolerance=Decimal('0.5'),notify=None,cancel=None):
    seen=set();results=[]
    for i,file in enumerate(files,1):
        if cancel and cancel():break
        file=Path(file)
        def send(kind,payload):
            if notify:notify(kind,payload)
        started=time.perf_counter();send('start',(i,len(files),file))
        try:
            report=parse_pdf(file,lambda p,n:send('page',(p,n)))
            if report.sha256 in seen:
                result={'file':file,'status':'TRÙNG PDF','detail':'Nội dung giống một PDF đã chuyển đổi trong đợt này.'}
            else:
                target=available_name(out_dir,file.stem)
                send('stage',(file,'Đang xuất Excel'))
                stats=write_book(report,target,tolerance)
                seen.add(report.sha256)
                result={'file':file,'status':'CẦN ĐỐI SOÁT' if stats['warnings'] else 'ĐẠT KỸ THUẬT','detail':f"{stats['rows']} dòng · {stats['dates']} ngày · {stats['comparisons']} ô đối chiếu",'output':target,'report':report,'stats':stats}
        except ConversionError as e:result={'file':file,'status':'KHÔNG XUẤT','detail':str(e)}
        except (OSError,ValueError) as e:result={'file':file,'status':'KHÔNG XUẤT','detail':f'Không đọc/ghi được tệp ({type(e).__name__}). Kiểm tra quyền, tệp đang mở và dung lượng.'}
        except Exception as e:result={'file':file,'status':'KHÔNG XUẤT','detail':f'Lỗi ngoài dự kiến ({type(e).__name__}); giữ nguyên PDF, không xác nhận kết quả.'}
        result['duration_seconds']=round(time.perf_counter()-started,3)
        results.append(result);send('result',result)
    return results
