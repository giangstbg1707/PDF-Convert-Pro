# PDF Convert Pro v1.0.0-RC3

## Cách sử dụng bản Windows portable
1. Tải artifact PDFConvertPro-Windows-x64 từ GitHub Actions khi cả hai job đều thành công.
2. Giải nén artifact, kiểm tra SHA-256 của PDFConvertPro_Windows_x64.zip theo SHA256SUMS.txt, sau đó giải nén ZIP này.
3. Giữ nguyên thư mục PDFConvertPro cùng toàn bộ thư mục _internal; chạy PDFConvertPro.exe. Không cần Python hoặc mạng.
4. Chọn một hoặc nhiều PDF đúng biểu mẫu Phiếu công khai dịch vụ khám, chữa bệnh nội trú, chọn thư mục lưu Excel rồi nhấn **Chuyển đổi Excel** ngay cạnh nút Chọn PDF. Trạng thái Chờ xử lý nghĩa là chưa bấm chuyển đổi. Trạng thái đọc PDF / xuất Excel và thời gian sẽ hiện phía trên bảng.
5. Kiểm tra trạng thái, xem chi tiết, mở Excel hoặc dùng Xem nguồn và nhấp đúp vào ô để đối chiếu PDF.

## Kết quả
- Bao_cao: thống kê và cảnh báo kỹ thuật.
- Du_lieu: dữ liệu dịch vụ nguồn, số lượng theo ngày, tiền và ghi chú.
- Doi_soat: công thức tham chiếu SL x đơn giá và BH + BN; ngưỡng mặc định 0,5 đồng không làm thay đổi nguồn.
- Nguon: trang, tọa độ, mảnh ký tự và địa chỉ ô Excel.

## Bảo mật và giới hạn
Chuyển đổi hoàn toàn tại máy; không có truyền dữ liệu, API hay nhật ký lưu lâu dài. Dữ liệu xuất vẫn nhạy cảm. Không tải PDF/Excel bệnh nhân lên GitHub. Không ghi đè tệp cũ. PDF scan, PDF khóa, mẫu khác, cột không rõ hoặc hai bộ đọc không đồng thuận sẽ bị từ chối. Giới hạn 100 MB, 500 trang, 20.000 dòng. Không suy diễn năm, không gộp tiền giữa các khối ngày; giữ ô trống khác số 0. Kiểm tra thủ công những ô được ghép và dữ liệu không khớp. Bản RC chưa ký số và không phải phê duyệt thanh toán. Chỉ triển khai thực tế sau khi nghiệm thu tại đơn vị và đánh giá giấy phép thư viện.

## Build từ mã nguồn
Windows: Python 3.13 x64 cùng Tcl/Tk; SETUP.bat, RUN.bat, TEST.bat, BUILD_EXE.bat. Đặt PDFCONVERT_STRESS=1 để chạy kiểm thử 1.000 dòng. GitHub Actions tự chạy toàn bộ quy trình khi mã nguồn thay đổi.

## Form gốc
Excel mở tại sheet Form_goc: giữ đúng 33 cột (25 cột ngày, kể cả ô trống), nhóm dịch vụ, ô gộp, đường kẻ, chữ đầu/cuối phiếu và bố cục A4 ngang. Các số là ô Excel, không phải hình ảnh. Các sheet Bao_cao, Du_lieu, Doi_soat, Nguon là bản đối chiếu tại thời điểm chuyển đổi, không đồng bộ khi người dùng sửa Form_goc. File xuất có thông tin hành chính nhạy cảm, chỉ lưu tại máy, không đưa lên GitHub. Không sao chép ảnh, chữ ký viết tay hoặc cam kết ngắt trang giống từng pixel PDF.
