# CSHS · Thiết lập hệ thống chăm sóc học sinh

Hệ thống chạy trên Google Apps Script V8 theo giờ Việt Nam. Mỗi năm học dùng một tệp Google Sheets riêng cho sáu chức năng. Nếu dự án đã chạy, chỉ cần chuẩn bị tệp cho năm mới và thêm thuộc tính tương ứng.

- [Triển khai, chạy kiểm thử và khôi phục](DEPLOYMENT.md)
- [Thiết lập phiếu vật tư](HUONG_DAN_TICH_HOP_DNVT.md)
- [Cấu trúc mã nguồn](CODEBASE_MAP.md)

Với môi trường thử nghiệm mới, dùng dự án Apps Script và bảng tính riêng chứa dữ liệu giả. Sao chép toàn bộ tệp `.gs`, `.html` và `appsscript.json` ở thư mục gốc, giữ nguyên tên. Chọn **Deploy → Test deployments → Web app** để lấy URL `/dev`. Không đổi thông tin kết nối của hệ thống đang sử dụng để chạy thử.

Để kiểm thử xuất KPI mà không sao chép mẫu thật, chỉ trong dự án QA đặt
`KPI_EXPORT_TEMPLATE_SOURCE=YEAR_WORKBOOK` trong Script Properties. Tạo ba tab mẫu giả
`KPI_Mau_NV`, `KPI_Mau_NT`, `KPI_Mau_TT` ngay trong bảng tính năm học QA (đúng vị trí
ô/dòng trong `KPI_MAU_XUAT`), và tab `KPI_Final` chỉ chứa nhân sự giả. Khi đã đặt
chế độ này, thiếu mẫu là lỗi và hệ thống không dùng mẫu thật. Không đặt thuộc tính
này cho dự án đang vận hành nếu muốn giữ các mẫu hiện có.

Xuất Excel Trông trưa cũng tôn trọng chế độ QA này: chỉ sao chép các tab
`PCN_lop1`, `PCN_1co2lop` nếu có trong workbook QA, dùng tên ký giả, không
mở file PCN thật. Nút **Xuất Excel** nằm cạnh tháng ở tab **Thống kê**;
cả bảng và file xuất dùng chung hàm tổng hợp từ các bản ghi đã lưu.
Tab **Nhập** chỉ tải danh sách theo khoảng ngày đang chọn. Danh sách tháng
nằm ở **Tra cứu**, tải khi mở tab/chọn tháng chưa có cache và được dùng lại
trong phiên năm học. Bấm **Tải lại** để cập nhật thay đổi từ người dùng khác;
sau khi lưu lịch hoặc sửa ngày nghỉ, cache tự mất hiệu lực và chỉ đọc lại
khi cần Tra cứu. Có thể kết hợp bộ lọc họ tên, bộ phận và lớp trên dữ liệu
đã tải (không gọi lại server). Tìm kiếm không phân biệt dấu hay hoa/thường;
cảnh báo trùng lớp vẫn tính trên cả tháng. Chọn một ngày trong danh sách để
mở lịch đầy đủ của ngày đó ở Nhập.
File XLSX được tạo trong một workbook tạm riêng, tải nội dung trước khi thu
dọn; không tạo/xóa tab tạm trong workbook năm học.

File xuất KPI tạm được đặt tên và đánh dấu theo ID của dự án Apps Script; chỉ
các file do chính dự án đó tạo mới có thể được thu dọn tự động. File tạm cũ
không có dấu nhận diện sẽ không bị xóa tự động.

## 1. Tạo bảng tính

Tạo một tệp cho mỗi năm cần sử dụng. Ví dụ dưới đây minh họa hai năm học.

| Tên file gợi ý     | Mã năm học dùng trong hệ thống |
|---------------------|-------------------------------|
| CSHS_2026-2027      | `2627`                        |
| CSHS_2027-2028      | `2728`                        |

Tên file bạn đặt gì cũng được (chỉ để bạn dễ nhận diện) — hệ thống không đọc
tên file. Cái hệ thống cần là **ID file**, lấy trong URL:

```
https://docs.google.com/spreadsheets/d/AbC123XyzID_NAM_O_DAY/edit
                                        └────────┬────────┘
                                              đây là ID
```

## 2. Trong MỖI file, chuẩn bị các tab với tên chính xác (phân biệt hoa/thường)

### Tab `BaoCao`
Dòng 1 là tiêu đề, dữ liệu bắt đầu từ dòng 2, script tự ghi:

| A | B | C | D | E | F | G | H | I | J |
|---|---|---|---|---|---|---|---|---|---|
| Dấu thời gian | Ngày | Lớp | Quản lý giờ ăn | Quản lý giờ ngủ | Báo cơm & trang trí lớp | Công tác phối hợp | Công tác vệ sinh | Phát triển bản thân | Văn hóa tổ chức |

→ Bạn chỉ cần tạo tab trống, gõ đúng 10 tiêu đề cột ở dòng 1. Script sẽ tự
động ghi dữ liệu từ dòng 2 trở đi.

### Tab `TrucCong`
| A | B | C | D | E | F |
|---|---|---|---|---|---|
| Thứ | Ngày | Cổng 1 - Người 1 | Cổng 1 - Người 2 | Cổng 2 - Người 1 | Cổng 2 - Người 2 |

→ Nếu bạn không tự tạo, script sẽ **tự tạo tab này** (kèm tiêu đề) trong lần
đầu tiên lưu lịch trực — không bắt buộc tạo tay.

### Tab `DSGV` (danh sách giáo viên/nhân sự)
Giữ nguyên các cột bạn đang dùng ở các sheet danh sách nhân sự cũ (copy y
nguyên header + dữ liệu qua). Đây là nguồn dữ liệu dùng chung cho Nhân sự,
Trực cổng, Báo cáo và Trông trưa. Lưu ý bắt buộc:
- Phải có **1 cột tên đúng là "Lớp"** (hoặc "lop") — dùng để hệ thống tự suy
  ra danh sách lớp cho tab Báo cáo, Trực cổng & Trông trưa.
- Cột nào tên chứa "xe" hoặc "đi xe" sẽ tự hiển thị dạng chọn (có đi xe / không).
- Cột nào tên chứa "điện thoại"/"sđt"/"phone" sẽ tự thêm số 0 phía trước nếu thiếu.
- Ngoài ra muốn thêm bớt cột gì cũng được, form nhập sẽ tự sinh theo đúng tiêu đề cột.

### Tab `DsTrongTrua` (danh sách người trông trưa)
Dòng 1 gồm hai tiêu đề **Họ và tên** và **Bộ phận**; mỗi dòng tiếp theo là
một người. Module Trông trưa dùng danh sách này để gợi ý họ tên và tự điền
đúng bộ phận từ cùng dòng, không dùng bộ phận trong `DSGV`. Danh sách lớp
vẫn lấy từ `DSGV`. Nếu không tìm thấy tên, thiếu bộ phận hoặc có tên trùng
với nhiều bộ phận khác nhau, ô Bộ phận để trống để người dùng nhập tay.
Không tự tạo hoặc sửa tab danh sách khi đọc dữ liệu.

### Tab `TrongTrua` (bảng chấm công trông trưa/trông ngủ)
Không bắt buộc tạo tay — script sẽ **tự tạo tab này** (kèm 5 cột tiêu đề:
Dấu thời gian, Ngày, Họ và tên, Bộ phận, Lớp) trong lần đầu tiên lưu dữ liệu
Trông trưa. Mỗi dòng ứng với 1 người trông 1 lớp vào 1 ngày cụ thể. Khi bấm
"Xuất Excel" theo tháng ở màn hình Trông trưa, hệ thống tự tổng hợp dữ liệu
tab này thành bảng chấm công dạng ma trận (người theo hàng, ngày làm việc
trong tháng theo cột) giống mẫu bảng chấm công cũ của trường.

### Tab `DanhMucLoi` (danh mục lỗi vi phạm để hiện dạng thẻ chọn nhanh)
Dòng 1 là tiêu đề (nội dung tùy bạn đặt cho dễ nhìn), dữ liệu từ dòng 2.
**Thứ tự 6 cột A→F cố định theo đúng nhóm sau** (đây là quy ước script đọc
theo vị trí cột, không theo tên tiêu đề):

| A (Giờ ăn) | B (Giờ ngủ) | C (Báo cơm & trang trí) | D (Vệ sinh) | E (Bản thân) | F (Văn hóa) |
|---|---|---|---|---|---|
| Đi trễ giờ ăn | Ngủ trễ | Quên báo cơm | Không dọn bàn | ... | ... |
| Bỏ bữa | Nói chuyện giờ ngủ | ... | ... | ... | ... |

→ Copy nguyên dữ liệu từ sheet `DanhMucLoi` cũ sang, giữ nguyên thứ tự cột.

### Vật tư và KPI

- Sao chép tab `Template_DNVT` từ mẫu đã kiểm tra. Giữ nguyên [nhãn và thứ tự cột](HUONG_DAN_TICH_HOP_DNVT.md). Hệ thống tạo phiếu theo tháng khi lưu.
- Trong `DSGV`, thêm các cột `Họ tên`, `Mã nhân viên` và `Chức vụ`. Dùng mã riêng cho từng người. KPI bỏ qua dòng thiếu mã. Các chức vụ được hỗ trợ gồm `Nhân viên`, `Nhóm trưởng` và `Tổ trưởng`.
- Hệ thống có thể tự tạo tab `NgayNghiTrongTrua` khi tải ngày nghỉ. Ngay cả khi chỉ mở giao diện, hãy dùng bản thử nghiệm nếu cần cách ly dữ liệu thật.

## 3. Khai báo ID file vào Script Properties

Vào Apps Script Editor của project → biểu tượng ⚙️ **Project Settings** (góc
trái) → kéo xuống mục **Script Properties** → **Add script property**, thêm
lần lượt:

| Property   | Value                          |
|------------|---------------------------------|
| `CSHS_2627`| ID file Google Sheet năm 2026-2027 |
| `CSHS_2728`| ID file Google Sheet năm 2027-2028 |

Thêm Script Property `CSHS_2627` cho năm học 2026–2027 hoặc dùng mã tương ứng
cho hai năm liên tiếp. Tải lại ứng dụng để cập nhật danh sách. Năm học bắt đầu
ngày 01/09 và kết thúc ngày 31/08. Ứng dụng ưu tiên năm hiện tại theo giờ Việt Nam,
sau đó là năm tiếp theo hoặc năm gần nhất trong quá khứ. Khi đổi năm, dữ liệu
chưa lưu sẽ bị xóa sau khi xác nhận.

## 4. Cấp quyền và khởi tạo KPI

Theo [cấu hình](appsscript.json), ứng dụng chạy bằng tài khoản triển khai (`USER_DEPLOYING`) với phạm vi truy cập `MYSELF`. Kiểm tra cài đặt thực tế của bản triển khai. Tài khoản này cần quyền chỉnh sửa bảng tính và phải cấp các quyền Google Sheets, Drive và yêu cầu bên ngoài khi ứng dụng yêu cầu. Người thử nghiệm `/dev` cần quyền chỉnh sửa dự án Apps Script.

Sau khi lưu thuộc tính, tải lại trang và kiểm tra năm mặc định. Trong Apps Script, chạy `kpiSetupSheets` một lần cho năm cần khởi tạo. **Khi chạy không có tham số, hàm dùng năm mặc định của máy chủ**, kể cả khi bạn vừa chọn năm khác trên trang web. Với năm khác, gọi hàm với mã cụ thể, ví dụ `kpiSetupSheets("2728")`, từ một hàm thiết lập trong bản sao dự án riêng có quyền truy cập đúng tệp. Kiểm tra bốn tab `KPI_Logs`, `KPI_TH_NV`, `KPI_TH_NT` và `KPI_TH_TT`. Hàm chỉ thêm tiêu đề cho tab trống.

## 5. Chuyển dữ liệu và kiểm tra

1. Sao lưu tệp cũ. Lọc dữ liệu theo ngày từ 01/09 đến hết 31/08 rồi sao chép từng năm sang đúng tệp. Giữ định dạng ngày và các số 0 đầu mã nhân viên.
2. Đối chiếu tiêu đề, số dòng và một số ngày ở đầu và cuối năm. Kiểm tra các lớp trong `DSGV` và mở cả sáu chức năng.
3. Kiểm tra các thẻ trên trang chủ. Số mục đã mở, chưa lưu và có lỗi chỉ phản ánh phiên hiện tại. Về trang chủ giữ bản nháp trong bộ nhớ. Lưu trước khi tải lại, đóng trang hoặc xác nhận đổi năm.
4. Nếu danh sách năm trống, kiểm tra tên thuộc tính, hai năm liên tiếp và giá trị ID. Nếu năm xuất hiện nhưng tải thất bại, kiểm tra quyền mở tệp và tên tab.

Thay đổi Script Properties có hiệu lực khi tải lại trang. Không cần tạo phiên bản `/exec` mới. Xem [quy trình kiểm thử và triển khai](DEPLOYMENT.md) khi thay đổi mã nguồn.
