# Crossrail — Independent NCR validation

## Chạy trên Windows
Cần Python 3.10 trở lên. Phiên bản thực tế khi kiểm chứng nằm trong validation_log.txt. Đặt script, requirements và hai workbook đầu vào trong cùng thư mục. Mở PowerShell tại thư mục đó:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe validate_quality.py --raw "Non-Conformance-Reporting-data.xlsx" --master "Crossrail_Quality_Master_Data.xlsx" --out validation_output
```

Nếu tên file có hậu tố (2), (3), sửa tham số cho đúng tên thực tế. Không cần file validation cũ. Script chỉ đọc hai workbook đầu vào; không lấy kết quả cũ hay gán cứng số NCR/KPI. Mỗi lần chạy ghi đè báo cáo và log trong thư mục output; dùng thư mục mới nếu đã phê duyệt thủ công. Exit code 0: không có FAIL; 1: có FAIL; lỗi thực thi cũng trả mã khác 0 và ghi traceback nếu đã khởi tạo log.

## Phương pháp
- Đọc schema thực tế của sheet NCR Data, giữ tên cột XML bất thường và ánh xạ sang NCR Classification. Bản ghi có Type=NCR; báo cáo các dòng khác. Kiểm tra thiếu theo từng trường và kiểu Python, trùng toàn bộ trường, mã PTR lặp và ngày không hợp lệ. Không loại bản ghi lặp PTR.
- Lọc Date Initiated từ 2018-01-01 (bao gồm) đến 2022-01-01 (không bao gồm). Đối chiếu bằng Source Excel row, phát hiện thiếu/thừa/lặp dòng nguồn. So sánh cả 15 trường chung và 2 cờ dẫn xuất. Ngày ISO được chuyển thành datetime; số dạng text được chuyển thành số; không chuẩn hóa tùy tiện nội dung văn bản. Mỗi bản ghi có một dòng tổng số trường khớp; ô lệch được lưu riêng. Các trường nguồn không có trong Master không được đối chiếu nội dung.
- Pareto theo NCR Classification, đếm tất cả dòng, tỷ trọng trên toàn cohort, tích lũy theo thứ tự hiển thị, kiểm tra thứ tự giảm dần và đầy đủ nhóm. Root Cause và Disposition giữ nhóm thiếu. Monthly theo tháng khởi tạo, đủ 48 tháng; annual so sánh tổng các tháng Master với tổng độc lập.
- Closed: ngày đóng hợp lệ, không trước ngày khởi tạo, trước 2022-01-01. Not closed = tổng trừ closed; đây là proxy dựa trên ngày đóng, không chứng minh lịch sử reopen. Late: so sánh ngày lịch đóng và hạn; chỉ áp dụng cho bản ghi đã đóng và có hạn hợp lệ. Cờ Late among closed để trống khi không áp dụng, không gán False. Tỷ lệ trễ = số đóng trễ / số đã đóng có hạn hợp lệ. Median = trung vị ngày lịch từ khởi tạo đến đóng của nhóm đã đóng. Cost = tổng các ước tính số hợp lệ, không thay thiếu bằng 0, không phải chi phí thực tế. Không tính rework rate thiếu ACWP. Root cause, disposition, cost và hạn có thể thay đổi sau cutoff; cần lịch sử hệ thống eB để xác nhận as-of.
- Sai số tuyệt đối 1e-8, tương đối 1e-10; tiền 0.005 GBP tuyệt đối (hoặc sai số tương đối nhỏ nêu trên). Ngày so sánh chính xác sau chuyển đổi kiểu.

## Đọc kết quả
Summary có công thức đếm trạng thái và snapshot kết quả thực thi; Excel tính công thức khi mở. PASS = khớp phép kiểm tra; FAIL = sai lệch hoặc vi phạm điều kiện; NOT TESTED = thống kê mô tả hoặc KPI thiếu đối chứng, hay không đủ bằng chứng lịch sử. Không hiểu NOT TESTED là sai. Cột Human Validation Status có dropdown, để trống; chỉ người nghiên cứu được chọn Correct để phê duyệt. Summary đếm từng dòng kiểm tra, không phải số NCR; nếu có lệch, cả dòng tổng và dòng chi tiết có thể được tính FAIL. Log chứa hash SHA-256 hai đầu vào và script, phiên bản và chi tiết kiểm tra chính. Script kiểm tra lại hash đầu vào sau khi tính toán.

## Kiểm thử bàn giao
Đã chạy trên hai file thực tế được cung cấp. Lần chạy đầu gặp giới hạn thời gian khi xuất báo cáo từng ô; đã chuyển sang lưu một dòng tổng hợp mỗi bản ghi và chi tiết riêng cho các ô lệch. Lần chạy tiếp theo phát hiện khác biệt blank/False của cờ đóng trễ trên NCR chưa đóng; đã sửa quy tắc vì chỉ tiêu không áp dụng cho NCR chưa đóng. Lần chạy cuối trả 0, 6107 PASS, 0 FAIL, 35 NOT TESTED. Các tỷ lệ và median không có dòng tương ứng trong Master nên NOT TESTED dù đã tính độc lập. Không dùng file validation cũ làm đối chứng. Đây không phải xác nhận dữ liệu lịch sử tuyệt đối hoặc phê duyệt con người.
