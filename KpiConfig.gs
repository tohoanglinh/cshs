/* ==========================================================================
   KPI_CONFIG: công thức và danh mục lỗi theo chức vụ
   --------------------------------------------------------------------------
   Điểm nền lấy từ bảng Chuan (đã xác nhận).
   Công thức chung cho mọi nhóm A (A_KPI1..A_KPI6): có lỗi thì trừ điểm lỗi,
   không lỗi nhưng có giải thì cộng điểm giải (tối đa 3), không lỗi và không giải thì cộng 1.
   Tổng điểm có thể vượt 100 (ví dụ 110) là bình thường.
   KPI_CONFIG[chucVu].nhomKPI[] = {
     ma:        mã nhóm, PHẢI khớp tên cột trong sheet KPI_TongHop_<chức vụ>
     ten:       tên hiển thị
     diemNen:   điểm nền của nhóm
     congThuc:  chuỗi expr-eval. Biến có sẵn: diemNen, tongLoi (số dương), tongThuong
     danhMucLoi[] = {
       noiDung, phanLoai: "-" lỗi hoặc "+" thưởng, diemDonVi,
       nhomLoaiTru (tùy chọn): các mục cùng nhóm loại trừ nhau,
       gioiHanSoLuong (tùy chọn): số lần tối đa được ghi nhận
     }
   }
   ========================================================================== */

// Mục thưởng có chữ "giải" (không phân biệt hoa thường, có hoặc không dấu) được cộng KPI_DIEM_GIAI điểm
var KPI_REGEX_GIAI = /gi[aả]i/i;
var KPI_DIEM_GIAI = 3;

// Tổng KPI = KPI_HE_SO_A × tổng điểm nhóm A + KPI_HE_SO_B × tổng điểm nhóm B
var KPI_HE_SO_A = 0.85;
var KPI_HE_SO_B = 0.15;

// Mục giải dùng chung cho mọi nhóm. Có thể ghi nhận nhiều giải, nhưng điểm mỗi nhóm chỉ cộng tối đa 3
var KPI_MUC_GIAI = { noiDung: "Giải", phanLoai: "+", diemDonVi: 3 };

// Công thức dùng chung cho mọi nhóm A
// Có lỗi: trừ điểm lỗi. Không lỗi nhưng có giải: cộng điểm giải, tối đa 3. Không lỗi, không giải: cộng 1
var KPI_CONG_THUC_NHOM_A = "tongLoi > 0 ? max(0, diemNen - tongLoi) : (tongThuong > 0 ? diemNen + min(tongThuong, 3) : diemNen + 1)";

// Công thức nhóm A của Tổ trưởng: giống nhóm A thường, nhưng không lỗi và không giải thì cộng 2
var KPI_CONG_THUC_NHOM_A_TT = "tongLoi > 0 ? max(0, diemNen - tongLoi) : (tongThuong > 0 ? diemNen + min(tongThuong, 3) : diemNen + 2)";

// Danh mục lỗi của từng nhóm A, dùng chung giữa các chức vụ
var KPI_MUC_A1 = [
  // <3c và >3c loại trừ nhau (cùng nhomLoaiTru), mỗi cái tối đa 1 lần
  { noiDung: "<3c", phanLoai: "-", diemDonVi: 2, nhomLoaiTru: "ThoiGian", gioiHanSoLuong: 1 },
  { noiDung: ">3c", phanLoai: "-", diemDonVi: 4, nhomLoaiTru: "ThoiGian", gioiHanSoLuong: 1 }
];
var KPI_MUC_A2 = [
  // Mỗi lỗi ngủ trừ 2 điểm, nhân theo số lượng (1 lỗi -2, 2 lỗi -4, 3 lỗi -6)
  { noiDung: "Ngủ", phanLoai: "-", diemDonVi: 2 }
];
var KPI_MUC_A4 = [
  // Mỗi lỗi trừ 2 điểm, nhân theo số lượng
  { noiDung: "Không trực cổng", phanLoai: "-", diemDonVi: 2 },
  { noiDung: "Trực muộn", phanLoai: "-", diemDonVi: 2 },
  { noiDung: "Quản lý lớp chưa tốt", phanLoai: "-", diemDonVi: 2 }
];
var KPI_MUC_A3 = [
  // Mỗi lỗi trừ 2 điểm, nhân theo số lượng
  { noiDung: "Báo cơm muộn", phanLoai: "-", diemDonVi: 2 },
  { noiDung: "Dép", phanLoai: "-", diemDonVi: 2 }
];

// Nhóm B_KPI5 (chuyên cần): đủ ngày công thì giữ nguyên điểm nền, mỗi mức vi phạm trừ đúng phần quy định
// Mục trong cùng nhomLoaiTru chỉ chọn được một mức. Thiếu ngày công và đi muộn tính độc lập.
var KPI_CONG_THUC_NHOM_B5 = "max(0, diemNen - tongLoi)";
var KPI_MUC_B5 = [
  { noiDung: "Thiếu 0.5 ngày công", phanLoai: "-", diemDonVi: 5, nhomLoaiTru: "NgayCong", gioiHanSoLuong: 1 },
  { noiDung: "Thiếu 1-2 ngày công", phanLoai: "-", diemDonVi: 10, nhomLoaiTru: "NgayCong", gioiHanSoLuong: 1 },
  // Thiếu từ 2.5 ngày công trở lên: không xét KPI tháng, toàn bộ tổng KPI về 0 (khoaTongKPI)
  { noiDung: "Thiếu từ 2.5 ngày công trở lên", phanLoai: "-", diemDonVi: 10, nhomLoaiTru: "NgayCong", gioiHanSoLuong: 1, khoaTongKPI: true },
  { noiDung: "Đi muộn 1-2 lần", phanLoai: "-", diemDonVi: 2, nhomLoaiTru: "DiMuon", gioiHanSoLuong: 1 },
  { noiDung: "Đi muộn 3 lần", phanLoai: "-", diemDonVi: 10, nhomLoaiTru: "DiMuon", gioiHanSoLuong: 1 }
];

// Công thức nhóm B: có lỗi thì trừ điểm lỗi, không có thì giữ điểm nền
var KPI_CONG_THUC_NHOM_B = "max(0, diemNen - tongLoi)";

// Mục lỗi chung cho nhóm chưa định nghĩa lỗi cụ thể, điểm trừ theo đơn vị
function kpiLoiKhac(diem) {
  return { noiDung: "Lỗi khác", phanLoai: "-", diemDonVi: diem };
}

// Ngưỡng xếp loại theo tổng điểm KPI: A > 110, B > 100, C > 80, D >= 60, E < 60
var KPI_NGUONG_LOAI = { A: 110, B: 100, C: 80, D: 60 };
function kpiXepLoai(diem) {
  if (diem > KPI_NGUONG_LOAI.A) return "A";
  if (diem > KPI_NGUONG_LOAI.B) return "B";
  if (diem > KPI_NGUONG_LOAI.C) return "C";
  if (diem >= KPI_NGUONG_LOAI.D) return "D";
  return "E";
}

var KPI_CONFIG = {
  "Nhân viên": {
    heSoA: 0.85, heSoB: 0.15, // tổng KPI = 85% tổng nhóm A + 15% tổng nhóm B
    nhomKPI: [
      { ma: "A_KPI1", ten: "Nhóm A - KPI 1", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A1 },
      { ma: "A_KPI2", ten: "Nhóm A - KPI 2", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A2 },
      { ma: "A_KPI3", ten: "Nhóm A - KPI 3", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A3 },
      { ma: "A_KPI4", ten: "Nhóm A - KPI 4", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A4 },
      { ma: "A_KPI5", ten: "Nhóm A - KPI 5", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: [kpiLoiKhac(3)] },
      // TODO: danh mục lỗi/thưởng của nhóm B. Hiện chưa có mục nào, công thức "diemNen" nghĩa là không trừ lỗi.
      { ma: "B_KPI1", ten: "Nhóm B - KPI 1", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] },
      { ma: "B_KPI2", ten: "Nhóm B - KPI 2", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI3", ten: "Nhóm B - KPI 3", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI4", ten: "Nhóm B - KPI 4", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI5", ten: "Nhóm B - KPI 5", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B5, danhMucLoi: KPI_MUC_B5 },
      { ma: "B_KPI6", ten: "Nhóm B - KPI 6", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI7", ten: "Nhóm B - KPI 7", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI8", ten: "Nhóm B - KPI 8", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] }
    ]
  },
  "Nhóm trưởng": {
    heSoA: 0.85, heSoB: 0.15,
    nhomKPI: [
      // A_KPI1, A_KPI2, A_KPI3 giống nhóm Nhân viên
      { ma: "A_KPI1", ten: "Nhóm A - KPI 1", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A1 },
      { ma: "A_KPI2", ten: "Nhóm A - KPI 2", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A2 },
      { ma: "A_KPI3", ten: "Nhóm A - KPI 3", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A3 },
      { ma: "A_KPI4", ten: "Nhóm A - KPI 4", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A4 },
      { ma: "A_KPI5", ten: "Nhóm A - KPI 5", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI6", ten: "Nhóm A - KPI 6", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: [kpiLoiKhac(2), { noiDung: "Báo cáo nhóm muộn", phanLoai: "-", diemDonVi: 2 }] },
      // TODO: danh mục lỗi/thưởng của nhóm B. Hiện chưa có mục nào, công thức "diemNen" nghĩa là không trừ lỗi.
      { ma: "B_KPI1", ten: "Nhóm B - KPI 1", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] },
      { ma: "B_KPI2", ten: "Nhóm B - KPI 2", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI3", ten: "Nhóm B - KPI 3", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI4", ten: "Nhóm B - KPI 4", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI5", ten: "Nhóm B - KPI 5", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B5, danhMucLoi: KPI_MUC_B5 },
      { ma: "B_KPI6", ten: "Nhóm B - KPI 6", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI7", ten: "Nhóm B - KPI 7", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI8", ten: "Nhóm B - KPI 8", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] }
    ]
  },
  "Tổ trưởng": {
    heSoA: 0.9, heSoB: 0.1, // Tổ trưởng: 90% nhóm A + 10% nhóm B
    nhomKPI: [
      // Mọi nhóm A: mỗi lỗi trừ 2 điểm; không lỗi và không giải thì cộng 2
      { ma: "A_KPI1", ten: "Nhóm A - KPI 1", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI2", ten: "Nhóm A - KPI 2", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI3", ten: "Nhóm A - KPI 3", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI4", ten: "Nhóm A - KPI 4", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI5", ten: "Nhóm A - KPI 5", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI6", ten: "Nhóm A - KPI 6", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      // Các nhóm B giống hệt Nhóm trưởng
      { ma: "B_KPI1", ten: "Nhóm B - KPI 1", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] },
      { ma: "B_KPI2", ten: "Nhóm B - KPI 2", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI3", ten: "Nhóm B - KPI 3", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI4", ten: "Nhóm B - KPI 4", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI5", ten: "Nhóm B - KPI 5", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B5, danhMucLoi: KPI_MUC_B5 },
      { ma: "B_KPI6", ten: "Nhóm B - KPI 6", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI7", ten: "Nhóm B - KPI 7", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "B_KPI8", ten: "Nhóm B - KPI 8", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] }
    ]
  }
};
