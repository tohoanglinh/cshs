# Thiết lập Đề nghị vật tư

Chức năng này đã được tích hợp. Kiểm tra các hằng số người đề nghị, trưởng phòng và bộ phận trong [DnvtService.gs](DnvtService.gs). Nếu cần sửa, thực hiện qua GitHub theo [quy trình triển khai](DEPLOYMENT.md).

## 1. Yêu cầu bắt buộc đối với sheet `Template_DNVT`

Vì hệ thống **tìm vị trí ô theo nhãn chữ** (không hard-code số dòng/cột — để cô
thoải mái chỉnh sửa mẫu về sau mà không vỡ code), sheet `Template_DNVT` trong
**mỗi file năm học** (CSHS_2627, CSHS_2728...) bắt buộc phải có sẵn, còn nguyên
các nhãn chữ sau (không phân biệt hoa/thường/dấu, nhưng không được đổi tên nhãn):

| Nhãn cần có trong ô | Ý nghĩa |
|---|---|
| `Chi phí ngân sách dự kiến` | Nhập số tiền không âm ở ô bên phải trên tab mẫu. Thao tác sửa ngân sách cập nhật ô này cho cả năm học. |
| `Ngày:` | Ngày lập phiếu (tự điền ngày hiện tại) |
| `Người đề xuất` | Tự điền `DNVT_NGUOI_DE_NGHI` |
| `Trưởng phòng/bộ phận` | Tự điền `DNVT_TRUONG_PHONG` |
| `Phòng/Bộ phận` (không có chữ "Trưởng" phía trước) | Tự điền `DNVT_PHONG_BO_PHAN` |
| `Ngày sử dụng` | Tự điền "Tháng MM/YYYY" |
| `TÊN MẶT HÀNG` | Dòng tiêu đề bảng — **bắt buộc đúng 7 cột liên tiếp theo thứ tự**: TT, Tên mặt hàng, ĐVT, Số lượng, Đơn giá, Thành tiền, Ghi chú |
| `TỔNG` | Dòng tổng cộng, nằm ngay dưới bảng hàng hóa (ô Thành tiền của dòng này sẽ tự động điền công thức SUM) |

Giá trị ghi vào phiếu (Người đề xuất, Ngày, Ngày sử dụng...) sẽ được ghi vào
**ô ngay bên phải nhãn** (tự động bỏ qua vùng ô đã gộp của nhãn nếu có).

Ô "Phòng/Bộ phận" và ô "Trưởng phòng/bộ phận" **phải khác dòng nhau** như
trong ảnh mẫu — hệ thống dựa vào việc nhãn nào bắt đầu bằng chữ gì để phân
biệt 2 ô này, nên không được gộp chung 1 dòng.

Số dòng trống có sẵn giữa dòng tiêu đề bảng và dòng TỔNG **không quan trọng**
(có thể chỉ để 0-3 dòng mẫu) — hệ thống sẽ tự động chèn thêm dòng (kèm sao
chép định dạng/viền của dòng liền trên) khi nhập nhiều mặt hàng hơn số dòng
trống hiện có.

## 2. Cách hoạt động (tóm tắt)
- Cô chọn **Tháng sử dụng** → hệ thống tải danh sách mặt hàng đã lưu của
  đúng tháng đó (nếu sheet "Tháng X.YY" chưa tồn tại thì coi như trống).
- Thêm mặt hàng → vào **danh sách chờ** (chưa ghi Sheet).
- Bấm **💾 Lưu danh sách chờ** → hệ thống tự tạo sheet tháng đó (copy từ
  `Template_DNVT`, điền sẵn Người đề xuất/Trưởng phòng/Phòng-Bộ phận/Ngày sử
  dụng) nếu chưa có, rồi gộp thêm các mặt hàng mới vào, tự đánh lại STT và
  tính lại TỔNG.
- Mỗi mặt hàng **đã lưu** có nút Xóa riêng, xóa ngay trên Sheet (có xác nhận).
- Nút **Excel / PDF** xuất trực tiếp đúng sheet của tháng đang xem (không tạo
  sheet tạm, vì bản thân sheet tháng đã là phiếu hoàn chỉnh).
