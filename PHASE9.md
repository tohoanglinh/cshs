# Phase 9 — hiệu năng & độ ổn định

Phạm vi: giữ nguyên cách thao tác, bố cục, cấu trúc dữ liệu năm học và công thức nghiệp vụ. Các đường ghi chỉ được kiểm thử trên dữ liệu giả lập/QA riêng. Không triển khai phiên bản /exec.

## Các cải tiến và tiêu chí kiểm thử

- Đề nghị vật tư: đọc vùng dữ liệu theo lô; tái sử dụng ảnh chụp của tháng trong cùng yêu cầu. Kiểm tra dòng và nội dung trước sửa/xóa; phân biệt tháng chưa có phiếu với cấu trúc sai. Kiểm tra ngân sách lũy kế và công thức tổng.
- Trực cổng: chỉ trả lại những ngày thuộc tuần hiển thị; lập chỉ mục ngày một lần khi lưu. Từ chối ghi đè nếu lịch gốc đã thay đổi; không cho nhập/lưu khi tải lịch thất bại.
- Nhân sự/Báo cáo: đối chiếu dòng tại thời điểm sửa/xóa với dữ liệu đã tải, tránh ghi nhầm khi dòng dịch chuyển. Người dùng có thể tải lại; không đổi schema.
- KPI: kiểm tra phụ thuộc (DSGV, bảng tổng hợp) trước khi thay log; tái sử dụng bảng đọc trong một lần tính lại có khóa, bảo toàn công thức và thông báo lỗi từng người. Không cho lưu dữ liệu rỗng do tải thất bại hoặc trả về sai kỳ/năm.
- Nhân sự: giữ bộ lọc sau tải lại/lưu; chỉ tải Chart.js nếu mở Thống kê và có dữ liệu biểu đồ; tải lại được nếu CDN lỗi.
- Trông trưa: giữ tra cứu theo tháng, bộ lọc, cảnh báo đỏ mang tính thông tin; bảo vệ đọc/lưu khi dữ liệu chưa được tải đúng.

## Đo lường

Các phép đếm bên dưới là số lời gọi phương thức trên adapter thử nghiệm, **không phải** thời gian chờ thực tế của Google Sheets.

| Kịch bản giả lập | Trước | Sau |
|---|---:|---:|
| 100 mục vật tư, lượt đọc giá trị của tab tháng đang xem | 610 | 1 |
| Mở workbook khi đọc phiếu vật tư | 3 | 1 |
| Tính lại KPI 3 nhân sự, lượt mở workbook | 10 | 1 |
| Tính lại KPI 3 nhân sự, lượt đọc log | 4 | 1 |
| Tính lại KPI 3 nhân sự, lượt đọc DSGV | 3 | 1 |

Chạy các bài kiểm thử: `node tests/calendar.cjs`, `node tests/integration.cjs`, `node tests/phase9-stability.cjs`, `node tests/supplies_phase9.cjs`, `node tests/kpi-phase9.cjs`, `node tests/lunch-safety.cjs`, `python tests/responsive.py`, `git diff --check`.

CI responsive kiểm tra 6 kích thước màn hình với Chromium mô phỏng. Đo tải và luồng nghiệp vụ Apps Script thực tế trên môi trường QA riêng là bước xác nhận riêng; Safari trên thiết bị thật và kiểm tra nội dung file xuất vẫn cần hoàn thành trước phát hành chính thức. Không suy diễn tốc độ thực tế từ số lượt đọc giảm.
