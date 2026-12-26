/* ==========================================================================
   KPI CONFIG: Công thức, hệ số, ngưỡng xếp loại và danh mục lỗi theo chức vụ
   --------------------------------------------------------------------------
   KPI_CONFIG[chucVu].nhomKPI[] = {
     ma:        mã nhóm, PHẢI khớp tên cột trong sheet KPI_TH_*
     ten:       tên hiển thị
     diemNen:   điểm nền của nhóm
     congThuc:  chuỗi expr-eval. Biến có sẵn: diemNen, tongLoi, tongThuong
     danhMucLoi[] = {
       noiDung, phanLoai: "-" lỗi hoặc "+" thưởng, diemDonVi,
       nhomLoaiTru (tùy chọn): các mục cùng nhóm loại trừ nhau,
       gioiHanSoLuong (tùy chọn): số lần tối đa được ghi nhận,
       khoaTongKPI (tùy chọn): đưa toàn bộ tổng KPI về 0
     }
   }
   ========================================================================== */

var KPI_REGEX_GIAI = /gi[aả]i/i;
var KPI_DIEM_GIAI = 3;

var KPI_HE_SO_A = 0.85;
var KPI_HE_SO_B = 0.15;

var KPI_CONG_THUC_NHOM_A = "tongLoi > 0 ? max(0, diemNen - tongLoi) : (tongThuong > 0 ? diemNen + min(tongThuong, 3) : diemNen + 1)";
var KPI_CONG_THUC_NHOM_A_TT = "tongLoi > 0 ? max(0, diemNen - tongLoi) : (tongThuong > 0 ? diemNen + min(tongThuong, 3) : diemNen + 2)";
var KPI_CONG_THUC_NHOM_B = "max(0, diemNen - tongLoi)";
var KPI_CONG_THUC_NHOM_B5 = "max(0, diemNen - tongLoi)";

var KPI_MUC_A1 = [
  { noiDung: "<3c", phanLoai: "-", diemDonVi: 2, nhomLoaiTru: "ThoiGian", gioiHanSoLuong: 1 },
  { noiDung: ">3c", phanLoai: "-", diemDonVi: 4, nhomLoaiTru: "ThoiGian", gioiHanSoLuong: 1 }
];
var KPI_MUC_A2 = [
  { noiDung: "Ngủ", phanLoai: "-", diemDonVi: 2 }
];
var KPI_MUC_A3 = [
  { noiDung: "Báo cơm muộn", phanLoai: "-", diemDonVi: 2 },
  { noiDung: "Dép", phanLoai: "-", diemDonVi: 2 }
];
var KPI_MUC_A4 = [
  { noiDung: "Không trực cổng", phanLoai: "-", diemDonVi: 2 },
  { noiDung: "Trực muộn", phanLoai: "-", diemDonVi: 2 },
  { noiDung: "Quản lý lớp chưa tốt", phanLoai: "-", diemDonVi: 2 }
];
var KPI_MUC_B5 = [
  { noiDung: "Thiếu 0.5 ngày công", phanLoai: "-", diemDonVi: 5, nhomLoaiTru: "NgayCong", gioiHanSoLuong: 1 },
  { noiDung: "Thiếu 1-2 ngày công", phanLoai: "-", diemDonVi: 10, nhomLoaiTru: "NgayCong", gioiHanSoLuong: 1 },
  { noiDung: "Thiếu từ 2.5 ngày công trở lên", phanLoai: "-", diemDonVi: 10, nhomLoaiTru: "NgayCong", gioiHanSoLuong: 1, khoaTongKPI: true },
  { noiDung: "Đi muộn 1-2 lần", phanLoai: "-", diemDonVi: 2, nhomLoaiTru: "DiMuon", gioiHanSoLuong: 1 },
  { noiDung: "Đi muộn 3 lần", phanLoai: "-", diemDonVi: 10, nhomLoaiTru: "DiMuon", gioiHanSoLuong: 1 }
];

function kpiLoiKhac(diem) {
  return { noiDung: "Lỗi khác", phanLoai: "-", diemDonVi: diem };
}

var KPI_NHOM_B = [
  { ma: "B_KPI1", ten: "Nhóm B - KPI 1", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] },
  { ma: "B_KPI2", ten: "Nhóm B - KPI 2", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
  { ma: "B_KPI3", ten: "Nhóm B - KPI 3", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
  { ma: "B_KPI4", ten: "Nhóm B - KPI 4", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
  { ma: "B_KPI5", ten: "Nhóm B - KPI 5", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B5, danhMucLoi: KPI_MUC_B5 },
  { ma: "B_KPI6", ten: "Nhóm B - KPI 6", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
  { ma: "B_KPI7", ten: "Nhóm B - KPI 7", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(2)] },
  { ma: "B_KPI8", ten: "Nhóm B - KPI 8", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_B, danhMucLoi: [kpiLoiKhac(4)] }
];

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
    heSoA: KPI_HE_SO_A,
    heSoB: KPI_HE_SO_B,
    nhomKPI: [
      { ma: "A_KPI1", ten: "Nhóm A - KPI 1", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A1 },
      { ma: "A_KPI2", ten: "Nhóm A - KPI 2", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A2 },
      { ma: "A_KPI3", ten: "Nhóm A - KPI 3", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A3 },
      { ma: "A_KPI4", ten: "Nhóm A - KPI 4", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A4 },
      { ma: "A_KPI5", ten: "Nhóm A - KPI 5", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: [kpiLoiKhac(3)] }
    ].concat(KPI_NHOM_B)
  },
  "Nhóm trưởng": {
    heSoA: KPI_HE_SO_A,
    heSoB: KPI_HE_SO_B,
    nhomKPI: [
      { ma: "A_KPI1", ten: "Nhóm A - KPI 1", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A1 },
      { ma: "A_KPI2", ten: "Nhóm A - KPI 2", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A2 },
      { ma: "A_KPI3", ten: "Nhóm A - KPI 3", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A3 },
      { ma: "A_KPI4", ten: "Nhóm A - KPI 4", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: KPI_MUC_A4 },
      { ma: "A_KPI5", ten: "Nhóm A - KPI 5", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI6", ten: "Nhóm A - KPI 6", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A, danhMucLoi: [kpiLoiKhac(2), { noiDung: "Báo cáo nhóm muộn", phanLoai: "-", diemDonVi: 2 }] }
    ].concat(KPI_NHOM_B)
  },
  "Tổ trưởng": {
    heSoA: 0.9,
    heSoB: 0.1,
    nhomKPI: [
      { ma: "A_KPI1", ten: "Nhóm A - KPI 1", diemNen: 10, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI2", ten: "Nhóm A - KPI 2", diemNen: 25, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI3", ten: "Nhóm A - KPI 3", diemNen: 20, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI4", ten: "Nhóm A - KPI 4", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI5", ten: "Nhóm A - KPI 5", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] },
      { ma: "A_KPI6", ten: "Nhóm A - KPI 6", diemNen: 15, congThuc: KPI_CONG_THUC_NHOM_A_TT, danhMucLoi: [kpiLoiKhac(2)] }
    ].concat(KPI_NHOM_B)
  }
};
