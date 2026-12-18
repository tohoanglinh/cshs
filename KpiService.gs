/* ==========================================================================
   MODULE KPI: xử lý phía server (Google Apps Script)
   Danh sách nhân viên đọc từ tab DSGV (chỉ đọc, không ghi).
   Dữ liệu KPI:
     - KPI_Logs: chi tiết từng lỗi/thưởng (dùng chung cho mọi chức vụ)
     - KPI_TH_NV / KPI_TH_NT / KPI_TH_TT: điểm tổng, mỗi chức vụ một sheet
   Chạy setupKpiSheets("2627") MỘT LẦN cho mỗi năm học.
   Mọi hàm đều có tiền tố "kpi" để tránh trùng tên với Code.gs.
   ========================================================================== */

var KPI_TEN_SHEET = { DSGV: "DSGV", LOG: "KPI_Logs" };

// Sheet tổng hợp theo từng chức vụ
var KPI_TONGHOP = {
  "Nhân viên": "KPI_TH_NV",
  "Nhóm trưởng": "KPI_TH_NT",
  "Tổ trưởng": "KPI_TH_TT"
};

var KPI_COT_LOG = ["ID", "KyDanhGia", "MaNV", "HoTen", "ChucVu", "NhomKPI", "PhanLoai", "NoiDung", "SoLuong", "DiemDonVi", "ThanhTienDiem", "GhiChu", "ThoiGianCapNhat"];
var KPI_COT_TH_DAU = ["KyDanhGia", "Lớp", "HoTen", "ChucVu"];
var KPI_COT_TH_CUOI = ["TongDiemKPI", "LyDo", "MaNV"];

var KPI_TZ = Session.getScriptTimeZone();

// 1. Tạo tab log và 3 tab tổng hợp nếu chưa có (an toàn khi chạy lại)
function setupKpiSheets(maNamHoc) {
  var ss = moFileNamHoc(maNamHoc);
  kpiTaoSheet(ss, KPI_TEN_SHEET.LOG, KPI_COT_LOG);
  Object.keys(KPI_TONGHOP).forEach(function (cv) { kpiTaoTongHop(ss, cv); });
  return "Đã kiểm tra/tạo sheet KPI cho năm học " + (maNamHoc || MA_NAM_HOC_MAC_DINH);
}

function kpiTaoSheet(ss, ten, cot) {
  var sh = ss.getSheetByName(ten) || ss.insertSheet(ten);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cot.length).setValues([cot]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

// Header của sheet tổng hợp = 4 cột đầu + các nhóm của chức vụ + 3 cột cuối
function kpiHeaderTongHop(chucVu) {
  var nhom = ((KPI_CONFIG[chucVu] || {}).nhomKPI || []).map(function (g) { return g.ma; });
  return KPI_COT_TH_DAU.concat(nhom, KPI_COT_TH_CUOI);
}

function kpiTaoTongHop(ss, chucVu) {
  var ten = KPI_TONGHOP[chucVu];
  if (!ten) throw new Error("Chưa khai báo sheet tổng hợp cho chức vụ: " + chucVu);
  var sh = ss.getSheetByName(ten) || ss.insertSheet(ten);
  if (sh.getLastRow() === 0) {
    var h = kpiHeaderTongHop(chucVu);
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

// Nếu nhóm mới được thêm vào KPI_CONFIG mà sheet chưa có cột, chèn cột ngay trước TongDiemKPI
function kpiDamBaoCot(sh, ma) {
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  if (h.indexOf(ma) >= 0) return;
  var viTriTong = h.indexOf("TongDiemKPI");
  if (viTriTong < 0) throw new Error("Tab " + sh.getName() + " thiếu cột TongDiemKPI");
  sh.insertColumnBefore(viTriTong + 1);
  sh.getRange(1, viTriTong + 1).setValue(ma).setFontWeight("bold");
}

function kpiLaySheet(maNamHoc, ten) {
  var sh = moFileNamHoc(maNamHoc).getSheetByName(ten);
  if (!sh) throw new Error("Thiếu sheet '" + ten + "'. Hãy chạy setupKpiSheets() trước.");
  return sh;
}

// Chuẩn hóa kỳ đánh giá: nếu Sheets đã lưu thành ngày thì đổi về dạng "Tháng M/YYYY"
function kpiChuanKy(v) {
  if (Object.prototype.toString.call(v) === "[object Date]") {
    return "Tháng " + Number(Utilities.formatDate(v, KPI_TZ, "M")) + "/" + Utilities.formatDate(v, KPI_TZ, "yyyy");
  }
  return String(v).trim();
}

// Tìm vị trí cột trong DSGV theo tiêu đề (không phân biệt hoa/thường, dấu)
function kpiTimCot(headers, ten) {
  var can = boDauTiengVietGS(ten);
  for (var i = 0; i < headers.length; i++) {
    if (boDauTiengVietGS(headers[i]).trim() === can) return i;
  }
  throw new Error("Không tìm thấy cột '" + ten + "' trong tab DSGV.");
}

// Đọc danh sách nhân viên từ DSGV: Họ tên, Mã nhân viên, Chức vụ (chỉ đọc)
function kpiDocDSGV(maNamHoc) {
  var sh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.DSGV);
  var nv = [];
  var last = sh.getLastRow();
  if (last < 2) return nv;
  var all = sh.getRange(1, 1, last, sh.getLastColumn()).getDisplayValues();
  var headers = all[0];
  var cHoTen = kpiTimCot(headers, "Họ tên");
  var cMaNV = kpiTimCot(headers, "Mã nhân viên");
  var cChucVu = kpiTimCot(headers, "Chức vụ");
  all.slice(1).forEach(function (r) {
    var maNV = String(r[cMaNV]).trim();
    if (maNV === "") return;
    nv.push({ maNV: maNV, hoTen: String(r[cHoTen]).trim(), chucVu: String(r[cChucVu]).trim() });
  });
  return nv;
}

// Kỳ đánh giá dạng "Tháng 11/2026". Không dùng "2026-11" vì Sheets sẽ tự đổi thành ngày.
function kpiDanhSachKy(maNamHoc) {
  var ma = (maNamHoc || MA_NAM_HOC_MAC_DINH).toString().trim();
  var namBD = 2000 + parseInt(ma.substring(0, 2), 10);
  var namKT = 2000 + parseInt(ma.substring(2, 4), 10);
  var ds = [];
  for (var i = 0; i < 12; i++) {
    var t = ((8 + i) % 12) + 1; // tháng 9 -> tháng 8
    ds.push("Tháng " + t + "/" + (t >= 9 ? namBD : namKT));
  }
  return ds;
}

// 2. Dữ liệu ban đầu cho trang: danh sách NV từ DSGV, kỳ, cấu hình công thức
function getKpiInitialData(maNamHoc) {
  try {
    return {
      success: true,
      nhanVien: kpiDocDSGV(maNamHoc),
      kyList: kpiDanhSachKy(maNamHoc),
      config: KPI_CONFIG
    };
  } catch (e) {
    return { success: false, message: "Lỗi: " + e.toString() };
  }
}

// 3. Đọc lại các dòng lỗi/thưởng đã lưu của một NV trong một kỳ
function getEmployeeKpiByPeriod(maNV, kyDanhGia, maNamHoc) {
  try {
    var sh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.LOG);
    var items = [];
    var last = sh.getLastRow();
    if (last > 1) {
      sh.getRange(2, 1, last - 1, KPI_COT_LOG.length).getValues().forEach(function (r) {
        if (kpiChuanKy(r[1]) === kyDanhGia && String(r[2]) === String(maNV)) {
          items.push({
            nhomKPI: String(r[5]),
            phanLoai: String(r[6]),
            noiDung: String(r[7]),
            soLuong: Number(r[8]),
            diemDonVi: Number(r[9]),
            ghiChu: String(r[11])
          });
        }
      });
    }
    return { success: true, items: items };
  } catch (e) {
    return { success: false, message: "Lỗi: " + e.toString() };
  }
}

// Điểm đơn vị: mục thưởng có chữ "giải" luôn là KPI_DIEM_GIAI, còn lại lấy theo dữ liệu nhập
function kpiDiemDonVi(it) {
  if (it.phanLoai === "+" && KPI_REGEX_GIAI.test(String(it.noiDung))) return KPI_DIEM_GIAI;
  return Number(it.diemDonVi) || 0;
}

// Tổng hợp lý do từ các dòng đã nhập, ví dụ ">3c, Ngủ x2, Giải tđ"
function kpiTongHopLyDo(items) {
  var dem = {}, thuTu = [];
  (items || []).forEach(function (it) {
    var nd = String(it.noiDung).trim();
    if (!nd) return;
    if (!dem[nd]) { dem[nd] = 0; thuTu.push(nd); }
    dem[nd] += Number(it.soLuong) || 0;
  });
  return thuTu.map(function (nd) { return dem[nd] > 1 ? nd + " x" + dem[nd] : nd; }).join(", ");
}

// Thứ tự cột: cột cố định, A_KPI1..n, B_KPI1..n, TongDiemKPI, LyDo (cột khác giữ nguyên ở giữa)
function kpiKhoaCot(ten, i) {
  var t = String(ten);
  var idx = KPI_COT_TH_DAU.indexOf(t);
  if (idx >= 0) return idx;
  var m = /^A_KPI(\d+)$/.exec(t);
  if (m) return 100 + parseInt(m[1], 10);
  m = /^B_KPI(\d+)$/.exec(t);
  if (m) return 200 + parseInt(m[1], 10);
  if (t === "TongDiemKPI") return 900;
  if (t === "LyDo") return 901;
  if (t === "MaNV") return 902;
  return 500 + i;
}

// Sắp xếp lại cột của một sheet tổng hợp theo thứ tự trên (một lần đọc, một lần ghi)
function kpiSapXepCotTongHop(sh) {
  var lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  if (lastRow < 1 || lastCol < 1) return;
  var all = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var thuTu = all[0].map(function (ten, i) { return { i: i, k: kpiKhoaCot(ten, i) }; })
    .sort(function (a, b) { return a.k - b.k || a.i - b.i; });
  var doi = thuTu.map(function (c) { return c.i; });
  if (doi.every(function (v, j) { return v === j; })) return; // đã đúng thứ tự
  var moi = all.map(function (r) { return doi.map(function (i) { return r[i]; }); });
  sh.getRange(1, 1, moi.length, lastCol).setValues(moi);
}

// Đảm bảo sheet có cột Lớp (chèn sau KyDanhGia nếu thiếu). Không đụng cột MaNV.
function kpiDoiMaNVThanhLop(sh) {
  var lastCol = sh.getLastColumn();
  var h = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  if (h.indexOf("Lớp") >= 0) return;
  sh.insertColumnAfter(h.indexOf("KyDanhGia") + 1);
  sh.getRange(1, h.indexOf("KyDanhGia") + 2).setValue("Lớp").setFontWeight("bold");
}

// Thêm cột vào cuối sheet nếu chưa có (cho các sheet tạo trước khi có cột mới)
function kpiDamBaoCotCuoi(sh, ten) {
  var lastCol = sh.getLastColumn();
  var h = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  if (h.indexOf(ten) >= 0) return;
  sh.getRange(1, lastCol + 1).setValue(ten).setFontWeight("bold");
}

// ===== XUẤT EXCEL THEO MẪU =====
// Mẫu theo chức vụ (file Google Sheet mẫu). Hiện chỉ có mẫu cho Nhân viên.
// Vị trí ô trong từng mẫu: dongA = dòng KPI.1 mục A, dongB = dòng KPI.1 mục B,
// dongLyDo = dòng TỔNG CỘNG mục A (cột Ghi chú), capBac = có ghi cấp bậc đè lên mẫu không
var KPI_MAU_XUAT = {
  "Nhân viên": { fileId: "1lIyaZPxAjl4ovqJaPLFTd_HzJdLO5PHGpjC3zW801Yg", gid: 1568446399, dongA: 20, dongB: 32, dongLyDo: 25, nA: 5, nB: 8, capBac: true, oLop: "F7" },
  "Nhóm trưởng": { fileId: "1c7kBJBjvnk3tGM_LMhhHiXW1Rte2leyTyNW2cWK10SY", gid: 978979252, dongA: 20, dongB: 33, dongLyDo: 26, nA: 6, nB: 8, capBac: false, oLop: "F7" },
  "Tổ trưởng": { fileId: "1gbAi2QW15Z3seAKC0yf4xH46cfTYqRWexox-8txVH_I", gid: 1926847895, dongA: 20, dongB: 33, dongLyDo: 26, nA: 6, nB: 8, capBac: false }
};

// Cột tùy chọn trong DSGV (trả về -1 nếu không có)
function kpiTimCotTuyChon(headers, ten) {
  var can = boDauTiengVietGS(ten);
  for (var i = 0; i < headers.length; i++) {
    if (boDauTiengVietGS(headers[i]).trim() === can) return i;
  }
  return -1;
}

// Thông tin đầy đủ của một nhân viên từ DSGV
function kpiDocNhanVienDayDu(maNamHoc, maNV) {
  var sh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.DSGV);
  var all = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues();
  var h = all[0];
  var cMa = kpiTimCot(h, "Mã nhân viên"), cHoTen = kpiTimCot(h, "Họ tên"), cCV = kpiTimCot(h, "Chức vụ");
  var cPB = kpiTimCotTuyChon(h, "Phòng ban"), cCD = kpiTimCotTuyChon(h, "Chức danh"), cLop = kpiTimCotTuyChon(h, "Lớp");
  for (var i = 1; i < all.length; i++) {
    if (String(all[i][cMa]).trim() === String(maNV)) {
      return {
        maNV: String(maNV),
        hoTen: String(all[i][cHoTen]).trim(),
        chucVu: String(all[i][cCV]).trim(),
        phongBan: cPB >= 0 ? String(all[i][cPB]).trim() : "",
        chucDanh: cCD >= 0 ? String(all[i][cCD]).trim() : "",
        lop: cLop >= 0 ? String(all[i][cLop]).trim() : ""
      };
    }
  }
  return null;
}

// Xuất xlsx cho một nhân viên trong một kỳ. Ghi thẳng vào các ô cố định của mẫu (không dùng token).
function kpiXuatMauNhanVien(maNV, kyDanhGia, maNamHoc) {
  try {
    kpiDonFileTam();
    var nv = kpiDocNhanVienDayDu(maNamHoc, maNV);
    if (!nv) return { success: false, skip: true, message: "không có trong DSGV" };
    var cfg = KPI_MAU_XUAT[nv.chucVu];
    if (!cfg) return { success: false, message: "chưa có mẫu cho " + nv.chucVu };
    var nhomCfg = (KPI_CONFIG[nv.chucVu] || {}).nhomKPI || [];
    var soA = nhomCfg.filter(function (g) { return g.ma.charAt(0) === "A"; }).length;
    var soB = nhomCfg.filter(function (g) { return g.ma.charAt(0) === "B"; }).length;
    if (soA !== cfg.nA || soB !== cfg.nB) {
      return { success: false, message: "cấu hình nhóm (" + soA + " A, " + soB + " B) không khớp mẫu (" + cfg.nA + " A, " + cfg.nB + " B)" };
    }

    // Dòng tổng hợp của nhân viên trong kỳ
    var sh = kpiLaySheet(maNamHoc, KPI_TONGHOP[nv.chucVu]);
    var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2) return { success: false, skip: true, message: "chưa có KPI" };
    var all = sh.getRange(1, 1, lastRow, lastCol).getValues();
    var h = all[0].map(String);
    var dataTH = all.slice(1);
    var idxRow = kpiTimDongTH(dataTH, h, kyDanhGia, maNV, nv.hoTen);
    var row = null;
    if (idxRow >= 0) {
      row = {};
      h.forEach(function (ten, j) { row[ten] = dataTH[idxRow][j]; });
    }
    if (!row) return { success: false, skip: true, message: "chưa có KPI kỳ này" };

    // Sao chép mẫu, điền dữ liệu vào ô cố định, xuất xlsx, rồi xóa bản sao
    var copy = DriveApp.getFileById(cfg.fileId).makeCopy("tmp_KPI_" + nv.maNV + "_" + Date.now());
    try {
      var ss = SpreadsheetApp.openById(copy.getId());
      var tables = ss.getSheets();
      var mau = tables.filter(function (t) { return t.getSheetId() === cfg.gid; })[0] || tables[0];
      tables.forEach(function (t) { if (t.getSheetId() !== mau.getSheetId()) ss.deleteSheet(t); });
      // Kiểm tra vị trí dòng trong mẫu trước khi ghi, để không đè dòng TỔNG CỘNG
      var nhanTongA = String(mau.getRange(cfg.dongA + cfg.nA, 2).getDisplayValue());
      var nhanTongB = String(mau.getRange(cfg.dongB + cfg.nB, 2).getDisplayValue());
      if (nhanTongA.indexOf("TỔNG") < 0 || nhanTongB.indexOf("TỔNG") < 0) {
        throw new Error("vị trí dòng trong mẫu đã thay đổi, cần cập nhật KPI_MAU_XUAT");
      }

      // Thông tin đầu trang
      mau.getRange("D6").setValue(nv.hoTen);
      if (nv.phongBan) mau.getRange("D7").setValue(nv.phongBan);
      if (nv.chucDanh) mau.getRange("I6").setValue(nv.chucDanh);
      if (cfg.capBac) mau.getRange("I7").setValue(nv.chucVu);
      if (cfg.oLop && nv.lop) mau.getRange(cfg.oLop).setValue(nv.lop);
      mau.getRange("I4").setValue(kyDanhGia.replace(/^Tháng\s*/, ""));

      // Điểm nhóm vào cột N (Cá nhân đánh giá) dưới dạng tỷ lệ: 21 -> 0.21.
      // Cột O và P là công thức sẵn của mẫu, tự tính theo cột N.
      // A_KPI1..5 nằm ở N20..N24, B_KPI1..8 nằm ở N32..N39.
      h.forEach(function (ten) {
        var ma = /^A_KPI(\d+)$/.exec(ten);
        var mb = /^B_KPI(\d+)$/.exec(ten);
        var dong = ma ? cfg.dongA + parseInt(ma[1], 10) - 1 : (mb ? cfg.dongB + parseInt(mb[1], 10) - 1 : 0);
        if (dong) mau.getRange(dong, 14).setValue(Number(row[ten]) / 100);
      });

      // Lý do (dòng TỔNG CỘNG mục A, cột Ghi chú)
      mau.getRange(cfg.dongLyDo, 17).setValue(String(row.LyDo || ""));
      SpreadsheetApp.flush();

      // Xuất xlsx trực tiếp từ Google Sheets
      var resp = UrlFetchApp.fetch("https://docs.google.com/spreadsheets/d/" + copy.getId() + "/export?format=xlsx", {
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) throw new Error("xuất xlsx lỗi " + resp.getResponseCode());
      var xlsx = resp.getBlob();

      // Tên file: KPI_<họ tên không dấu cách>_T<tháng>-<năm>.xlsx
      var so = kyDanhGia.match(/\d+/g) || [];
      var tenFile = "KPI_" + nv.hoTen.replace(/\s+/g, "") + "_T" + (so[0] || "") + "-" + (so[1] || "") + ".xlsx";
      return { success: true, fileName: tenFile, base64: Utilities.base64Encode(xlsx.getBytes()) };
    } finally {
      copy.setTrashed(true);
    }
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

// Map họ tên -> lớp, lấy từ DSGV (để lọc khối kể cả dòng cũ chưa có lớp trong sheet)
function kpiMapLopTheoTen(maNamHoc) {
  var map = {};
  var sh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.DSGV);
  var last = sh.getLastRow();
  if (last < 2) return map;
  var all = sh.getRange(1, 1, last, sh.getLastColumn()).getDisplayValues();
  var h = all[0];
  var cMa = kpiTimCot(h, "Mã nhân viên"), cLop = kpiTimCotTuyChon(h, "Lớp");
  if (cLop < 0) return map;
  all.slice(1).forEach(function (r) { map[String(r[cMa]).trim()] = String(r[cLop]).trim(); });
  return map;
}

// Xuất sheet KPI_TH_NV của Nhân viên, chỉ giữ dòng thuộc khối đã chọn trong kỳ đã chọn.
// Khối lấy từ chữ số đầu của lớp (ví dụ 1A1 -> khối 1). Giữ nguyên định dạng sheet.
function kpiXuatKhoiNhanVien(khoi, kyDanhGia, maNamHoc) {
  try {
    kpiDonFileTam();
    var srcSheet = kpiLaySheet(maNamHoc, KPI_TONGHOP["Nhân viên"]);
    var mapLop = kpiMapLopTheoTen(maNamHoc);

    // Sao chép sheet sang file tạm, lọc dòng, rồi xuất xlsx
    var tmp = SpreadsheetApp.create("tmp_KPI_Khoi" + khoi + "_" + Date.now());
    var tmpId = tmp.getId();
    try {
      var copied = srcSheet.copyTo(tmp);
      copied.setName("KPI_TH_NV");
      tmp.getSheets().forEach(function (t) {
        if (t.getSheetId() !== copied.getSheetId()) tmp.deleteSheet(t);
      });

      var last = copied.getLastRow(), lastCol = copied.getLastColumn();
      if (last > 1) {
        var h = copied.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
        var cKy = h.indexOf("KyDanhGia"), cMa = h.indexOf("MaNV"), cLop = h.indexOf("Lớp");
        var data = copied.getRange(2, 1, last - 1, lastCol).getValues();
        var xoa = [];
        data.forEach(function (r, i) {
          var ma = String(r[cMa]).trim();
          var lop = mapLop[ma] || (cLop >= 0 ? String(r[cLop]).trim() : "");
          var khoiDong = (lop.match(/^\d+/) || [""])[0];
          var dung = kpiChuanKy(r[cKy]) === kyDanhGia && khoiDong === String(khoi);
          if (!dung) xoa.push(i + 2);
        });
        // Xóa từ dưới lên, gom các dòng liền nhau thành một lần xóa
        for (var k = xoa.length - 1; k >= 0; ) {
          var end = xoa[k], start = end;
          k--;
          while (k >= 0 && xoa[k] === start - 1) { start = xoa[k]; k--; }
          copied.deleteRows(start, end - start + 1);
        }
      }
      SpreadsheetApp.flush();

      var resp = UrlFetchApp.fetch("https://docs.google.com/spreadsheets/d/" + tmpId + "/export?format=xlsx", {
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) throw new Error("xuất xlsx lỗi " + resp.getResponseCode());

      var so = kyDanhGia.match(/\d+/g) || [];
      var tenFile = "KPI_NhanVien_Khoi" + khoi + "_T" + (so[0] || "") + "-" + (so[1] || "") + ".xlsx";
      return { success: true, fileName: tenFile, base64: Utilities.base64Encode(resp.getBlob().getBytes()) };
    } finally {
      DriveApp.getFileById(tmpId).setTrashed(true);
    }
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

// ===== Đánh giá công thức ở server (GAS không chạy được expr-eval) =====
// Hỗ trợ: số, biến, + - * /, so sánh > < >= <= == !=, toán tử ?:, ngoặc, max, min, abs.
function kpiTokenize(src) {
  var toks = [], i = 0;
  while (i < src.length) {
    var c = src.charAt(i);
    if (/\s/.test(c)) { i++; continue; }
    if (/[0-9.]/.test(c)) {
      var m = /^[0-9]*\.?[0-9]+/.exec(src.slice(i));
      if (!m) throw new Error("Số sai trong công thức tại vị trí " + i);
      toks.push({ t: "n", v: parseFloat(m[0]) }); i += m[0].length; continue;
    }
    if (/[A-Za-z_]/.test(c)) {
      var m2 = /^[A-Za-z_][A-Za-z0-9_]*/.exec(src.slice(i));
      toks.push({ t: "id", v: m2[0] }); i += m2[0].length; continue;
    }
    var hai = src.substr(i, 2);
    if (["<=", ">=", "==", "!="].indexOf(hai) >= 0) { toks.push({ t: "op", v: hai }); i += 2; continue; }
    if ("+-*/()?:,<>".indexOf(c) >= 0) { toks.push({ t: "op", v: c }); i++; continue; }
    throw new Error("Ký tự không hợp lệ trong công thức: " + c);
  }
  return toks;
}

function kpiDanhGiaCongThuc(src, bien) {
  var toks = kpiTokenize(String(src)), p = 0;
  function peek() { return toks[p]; }
  function eat(v) { var t = toks[p]; if (t && t.t === "op" && t.v === v) { p++; return true; } return false; }
  function expr() {
    var c = comparison();
    if (eat("?")) {
      var a = expr();
      if (!eat(":")) throw new Error("Thiếu ':' trong công thức");
      var b = expr();
      return c !== 0 ? a : b;
    }
    return c;
  }
  function comparison() {
    var l = additive(), t = peek();
    if (t && t.t === "op" && ["<", ">", "<=", ">=", "==", "!="].indexOf(t.v) >= 0) {
      p++;
      var r = additive();
      if (t.v === "<") return l < r ? 1 : 0;
      if (t.v === ">") return l > r ? 1 : 0;
      if (t.v === "<=") return l <= r ? 1 : 0;
      if (t.v === ">=") return l >= r ? 1 : 0;
      if (t.v === "==") return l === r ? 1 : 0;
      return l !== r ? 1 : 0;
    }
    return l;
  }
  function additive() {
    var v = multiplicative();
    while (true) {
      if (eat("+")) v += multiplicative();
      else if (eat("-")) v -= multiplicative();
      else return v;
    }
  }
  function multiplicative() {
    var v = unary();
    while (true) {
      if (eat("*")) v *= unary();
      else if (eat("/")) v /= unary();
      else return v;
    }
  }
  function unary() { if (eat("-")) return -unary(); return primary(); }
  function primary() {
    var t = peek();
    if (!t) throw new Error("Công thức thiếu biểu thức");
    if (t.t === "n") { p++; return t.v; }
    if (t.t === "id") {
      p++;
      if (eat("(")) {
        var args = [];
        if (!eat(")")) {
          do { args.push(expr()); } while (eat(","));
          if (!eat(")")) throw new Error("Thiếu ')' trong công thức");
        }
        if (t.v === "max") return Math.max.apply(null, args);
        if (t.v === "min") return Math.min.apply(null, args);
        if (t.v === "abs") return Math.abs(args[0]);
        throw new Error("Hàm không hỗ trợ trong công thức: " + t.v);
      }
      if (!(t.v in bien)) throw new Error("Biến không tồn tại trong công thức: " + t.v);
      return bien[t.v];
    }
    if (eat("(")) {
      var v = expr();
      if (!eat(")")) throw new Error("Thiếu ')' trong công thức");
      return v;
    }
    throw new Error("Công thức sai cú pháp tại: " + t.v);
  }
  var kq = expr();
  if (p !== toks.length) throw new Error("Công thức thừa phần cuối");
  if (typeof kq !== "number" || !isFinite(kq)) throw new Error("Công thức không cho kết quả số");
  return kq;
}

// Tính điểm nhóm và tổng từ các dòng nhập, theo công thức trong KpiConfig. Không dùng điểm gửi từ form.
function kpiTinhDiemServer(chucVu, items) {
  var cfg = (KPI_CONFIG[chucVu] || {}).nhomKPI || [];
  var loiTheo = {}, giaiTong = 0;
  items.forEach(function (it) {
    var tt = (Number(it.soLuong) || 0) * kpiDiemDonVi(it);
    if (it.nhomKPI === "THUONG") { if (it.phanLoai === "+") giaiTong += tt; return; }
    if (it.phanLoai === "-") loiTheo[it.nhomKPI] = (loiTheo[it.nhomKPI] || 0) + tt;
  });
  var diemNhom = {};
  cfg.forEach(function (g) {
    var loi = loiTheo[g.ma] || 0;
    var thuong = g.ma.charAt(0) === "A" ? Math.min(giaiTong, KPI_DIEM_GIAI) : 0;
    var d = kpiDanhGiaCongThuc(g.congThuc, { diemNen: g.diemNen, tongLoi: loi, tongThuong: thuong });
    diemNhom[g.ma] = Math.round(d * 100) / 100;
  });
  var khoa = kpiCoKhoaTongKPI(chucVu, items);
  if (khoa) cfg.forEach(function (g) { diemNhom[g.ma] = 0; });
  var tong = khoa ? 0 : kpiTongCoHeSo(diemNhom, chucVu);
  return { diemNhom: diemNhom, tong: tong, khoa: khoa };
}

// Tự kiểm tra các ca mẫu. Chạy hàm này trong Apps Script editor, xem kết quả ở Nhật ký thực thi.
function kpiSelfTest() {
  var ketQua = [];
  function kiem(ten, dung) { ketQua.push((dung ? "OK   " : "LỖI ") + ten); }
  kiem("111 là A", kpiXepLoai(111) === "A");
  kiem("100 là C", kpiXepLoai(100) === "C");
  kiem("80 là D", kpiXepLoai(80) === "D");
  kiem("59 là E", kpiXepLoai(59) === "E");
  kiem("Nhân viên không lỗi, không giải: A_KPI1 = 26", kpiTinhDiemServer("Nhân viên", []).diemNhom.A_KPI1 === 26);
  kiem("Tổ trưởng không lỗi: A_KPI1 = 12", kpiTinhDiemServer("Tổ trưởng", []).diemNhom.A_KPI1 === 12);
  kiem("Ngủ x2 trừ 4: A_KPI2 = 21", kpiTinhDiemServer("Nhân viên", [{ nhomKPI: "A_KPI2", phanLoai: "-", noiDung: "Ngủ", soLuong: 2, diemDonVi: 2 }]).diemNhom.A_KPI2 === 21);
  kiem("Có giải: cộng 3 (A_KPI1 = 28)", kpiTinhDiemServer("Nhân viên", [{ nhomKPI: "THUONG", phanLoai: "+", noiDung: "Giải tđ", soLuong: 1, diemDonVi: 3 }]).diemNhom.A_KPI1 === 28);
  kiem("Hai giải vẫn chỉ cộng 3", kpiTinhDiemServer("Nhân viên", [{ nhomKPI: "THUONG", phanLoai: "+", noiDung: "Giải", soLuong: 2, diemDonVi: 3 }]).diemNhom.A_KPI1 === 28);
  kiem("Có lỗi thì không thưởng: <3c + giải = 23", kpiTinhDiemServer("Nhân viên", [
    { nhomKPI: "A_KPI1", phanLoai: "-", noiDung: "<3c", soLuong: 1, diemDonVi: 2 },
    { nhomKPI: "THUONG", phanLoai: "+", noiDung: "Giải", soLuong: 1, diemDonVi: 3 }]).diemNhom.A_KPI1 === 23);
  kiem("Công thức sai cú pháp báo lỗi", (function () { try { kpiDanhGiaCongThuc("1 +", {}); return false; } catch (e) { return true; } })());
  Logger.log(ketQua.join("\n"));
  return ketQua;
}

// Thống kê số người theo loại A/B/C/D/E, tổng hợp cả ba chức vụ, theo khoảng kỳ từ tuKy đến denKy
function kpiThongKe(tuKy, denKy, maNamHoc) {
  try {
    var dsKy = kpiDanhSachKy(maNamHoc);
    var a = dsKy.indexOf(tuKy), b = dsKy.indexOf(denKy);
    if (a < 0 || b < 0) return { success: false, message: "Kỳ không hợp lệ" };
    if (a > b) { var t = a; a = b; b = t; }
    var kyChon = dsKy.slice(a, b + 1);

    var theo = {};
    kyChon.forEach(function (k) { theo[k] = { ky: k, A: 0, B: 0, C: 0, D: 0, E: 0, tong: 0 }; });

    Object.keys(KPI_TONGHOP).forEach(function (cv) {
      var sh = kpiLaySheet(maNamHoc, KPI_TONGHOP[cv]);
      var last = sh.getLastRow(), lastCol = sh.getLastColumn();
      if (last < 2) return;
      var h = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
      var cKy = h.indexOf("KyDanhGia"), cTong = h.indexOf("TongDiemKPI");
      if (cKy < 0 || cTong < 0) return;
      sh.getRange(2, 1, last - 1, lastCol).getValues().forEach(function (r) {
        var ky = kpiChuanKy(r[cKy]);
        if (!theo[ky] || r[cTong] === "") return;
        var diem = Number(r[cTong]);
        if (isNaN(diem)) return;
        var loai = kpiXepLoai(diem);
        theo[ky][loai]++;
        theo[ky].tong++;
      });
    });

    var tong = { ky: "Tổng", A: 0, B: 0, C: 0, D: 0, E: 0, tong: 0 };
    var chiTiet = kyChon.map(function (k) {
      var o = theo[k];
      ["A", "B", "C", "D", "E", "tong"].forEach(function (x) { tong[x] += o[x]; });
      return o;
    });
    return { success: true, chiTiet: chiTiet, tong: tong };
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

// Tìm dòng tổng hợp của nhân viên trong kỳ (trả về chỉ số trong data, hoặc -1).
// Khớp theo MaNV. Dòng cũ chưa có MaNV thì khớp theo họ tên để không tạo dòng trùng.
function kpiTimDongTH(data, h, ky, maNV, hoTen) {
  var cKy = h.indexOf("KyDanhGia"), cMa = h.indexOf("MaNV"), cTen = h.indexOf("HoTen");
  var theoTen = -1;
  for (var i = 0; i < data.length; i++) {
    if (kpiChuanKy(data[i][cKy]) !== ky) continue;
    var ma = String(data[i][cMa]).trim();
    if (ma === String(maNV)) return i;
    if (theoTen < 0 && ma === "" && String(data[i][cTen]).trim() === String(hoTen).trim()) theoTen = i;
  }
  return theoTen;
}

// Xóa file tạm (tmp_KPI_*) còn sót từ lần xuất bị ngắt, quá 1 giờ
function kpiDonFileTam() {
  var n = 0;
  try {
    var it = DriveApp.searchFiles('title contains "tmp_KPI_" and trashed = false');
    while (it.hasNext()) {
      var f = it.next();
      if (Date.now() - f.getDateCreated().getTime() > 3600000) { f.setTrashed(true); n++; }
    }
  } catch (e) { /* bỏ qua: việc dọn không được cản trở xuất */ }
  return n;
}

// Tính lại điểm và tổng mọi nhân viên của một kỳ từ KPI_Logs, theo cấu hình hiện tại
function kpiTinhLai(ky, maNamHoc) {
  try {
    var logSh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.LOG);
    var last = logSh.getLastRow();
    var logs = last > 1 ? logSh.getRange(2, 1, last - 1, KPI_COT_LOG.length).getValues() : [];
    var theo = {};
    logs.forEach(function (r) {
      if (kpiChuanKy(r[1]) !== ky) return;
      var ma = String(r[2]);
      if (!theo[ma]) theo[ma] = { hoTen: String(r[3]), chucVu: String(r[4]), items: [] };
      theo[ma].items.push({ nhomKPI: String(r[5]), phanLoai: String(r[6]), noiDung: String(r[7]),
        soLuong: Number(r[8]), diemDonVi: Number(r[9]), ghiChu: String(r[11] || "") });
    });
    var ok = 0, loi = [];
    Object.keys(theo).forEach(function (ma) {
      var nv = theo[ma];
      // Đơn giá theo cấu hình hiện tại (nếu mục vẫn còn trong cấu hình)
      var nhomCfg = (KPI_CONFIG[nv.chucVu] || {}).nhomKPI || [];
      nv.items.forEach(function (it) {
        var g = nhomCfg.filter(function (x) { return x.ma === it.nhomKPI; })[0];
        var mau = g ? g.danhMucLoi.filter(function (d) { return d.noiDung === it.noiDung; })[0] : null;
        if (mau && it.phanLoai === "-") it.diemDonVi = mau.diemDonVi;
      });
      var r = saveKpiData({ maNamHoc: maNamHoc, kyDanhGia: ky, maNV: ma, hoTen: nv.hoTen,
        chucVu: nv.chucVu, items: nv.items, diemNhom: {}, tongDiem: 0 });
      if (r.success) ok++; else loi.push(nv.hoTen + ": " + r.message);
    });
    return { success: true, message: "Đã tính lại " + ok + " người" + (loi.length ? ". Lỗi: " + loi.join("; ") : "") };
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

// ===== BẢNG TỔNG HỢP THEO MẪU KPI_Final (cả ba chức vụ trong một file) =====
// Mẫu là tab KPI_Final trong file năm học: H4 = tháng (kiểu ngày), cột C = họ tên, cột I = điểm KPI.
var KPI_FINAL = { ten: "KPI_Final", oThang: "H4", dongDau: 7, cotTen: 3, cotDiem: 9 };

function kpiChuanTen(s) { return String(s).replace(/\s+/g, " ").trim().toLowerCase(); }

function kpiXuatBangTongHop(kyDanhGia, maNamHoc) {
  try {
    kpiDonFileTam();
    var mauSheet = moFileNamHoc(maNamHoc).getSheetByName(KPI_FINAL.ten);
    if (!mauSheet) return { success: false, message: "Thiếu tab '" + KPI_FINAL.ten + "' trong file năm học" };

    // Điểm của cả ba chức vụ trong kỳ, tra theo họ tên
    var diem = {}, hienThi = {}, trung = {};
    Object.keys(KPI_TONGHOP).forEach(function (cv) {
      var sh = kpiLaySheet(maNamHoc, KPI_TONGHOP[cv]);
      var last = sh.getLastRow(), lastCol = sh.getLastColumn();
      if (last < 2) return;
      var h = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
      var cKy = h.indexOf("KyDanhGia"), cTen = h.indexOf("HoTen"), cTong = h.indexOf("TongDiemKPI");
      if (cKy < 0 || cTen < 0 || cTong < 0) return;
      sh.getRange(2, 1, last - 1, lastCol).getValues().forEach(function (r) {
        if (kpiChuanKy(r[cKy]) !== kyDanhGia || r[cTong] === "" || isNaN(Number(r[cTong]))) return;
        var k = kpiChuanTen(r[cTen]);
        if (diem[k] !== undefined) trung[k] = String(r[cTen]);
        diem[k] = Number(r[cTong]);
        hienThi[k] = String(r[cTen]);
      });
    });

    // Sao chép tab mẫu sang file tạm, điền dữ liệu, xuất xlsx
    var tmp = SpreadsheetApp.create("tmp_KPI_Final_" + Date.now());
    var tmpId = tmp.getId();
    try {
      var copied = mauSheet.copyTo(tmp);
      copied.setName(KPI_FINAL.ten);
      tmp.getSheets().forEach(function (t) { if (t.getSheetId() !== copied.getSheetId()) tmp.deleteSheet(t); });

      // Tháng: ô H4 là kiểu ngày (m/yyyy), ghi ngày mùng 1 của tháng
      var so = kyDanhGia.match(/\d+/g) || [];
      copied.getRange(KPI_FINAL.oThang).setValue(new Date(Number(so[1]), Number(so[0]) - 1, 1));

      // Cột điểm: xóa hết giá trị cũ ở các dòng có tên, chỉ điền người có điểm.
      // Các dòng không có tên (thống kê A/B/C bên dưới danh sách) được giữ nguyên.
      var lastRow = copied.getLastRow();
      var tenCot = copied.getRange(KPI_FINAL.dongDau, KPI_FINAL.cotTen, lastRow - KPI_FINAL.dongDau + 1, 1).getValues();
      var cuoiTen = -1;
      tenCot.forEach(function (r, i) { if (String(r[0]).trim() !== "") cuoiTen = i; });
      var soDong = cuoiTen + 1;
      var daDung = {}, coDiem = 0;
      if (soDong > 0) {
        var moi = [];
        for (var i = 0; i < soDong; i++) {
          var k = kpiChuanTen(tenCot[i][0]);
          if (k !== "" && diem[k] !== undefined) { moi.push([diem[k] / 100]); daDung[k] = true; coDiem++; }
          else moi.push([""]);
        }
        copied.getRange(KPI_FINAL.dongDau, KPI_FINAL.cotDiem, soDong, 1).setValues(moi);
      }
      SpreadsheetApp.flush();

      var resp = UrlFetchApp.fetch("https://docs.google.com/spreadsheets/d/" + tmpId + "/export?format=xlsx", {
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) throw new Error("xuất xlsx lỗi " + resp.getResponseCode());

      var khongThay = Object.keys(diem).filter(function (k) { return !daDung[k]; }).map(function (k) { return hienThi[k]; });
      return {
        success: true,
        fileName: "KPI_TongHop_T" + (so[0] || "") + "-" + (so[1] || "") + ".xlsx",
        base64: Utilities.base64Encode(resp.getBlob().getBytes()),
        coDiem: coDiem,
        khongThayTrongMau: khongThay,
        trungTen: Object.keys(trung).map(function (k) { return trung[k]; })
      };
    } finally {
      DriveApp.getFileById(tmpId).setTrashed(true);
    }
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

// Tổng KPI = 85% tổng nhóm A + 15% tổng nhóm B (nhận diện nhóm theo chữ cái đầu của mã nhóm)
function kpiTongCoHeSo(diemNhom, chucVu) {
  var tongA = 0, tongB = 0;
  Object.keys(diemNhom).forEach(function (ma) {
    if (ma.charAt(0) === "A") tongA += Number(diemNhom[ma]) || 0;
    else if (ma.charAt(0) === "B") tongB += Number(diemNhom[ma]) || 0;
  });
  var cfg = KPI_CONFIG[chucVu] || {};
  var heA = cfg.heSoA != null ? cfg.heSoA : KPI_HE_SO_A;
  var heB = cfg.heSoB != null ? cfg.heSoB : KPI_HE_SO_B;
  return Math.round(tongA * heA + tongB * heB);
}

// Mục có khoaTongKPI (vd: thiếu từ 2.5 ngày công): toàn bộ KPI của nhân viên về 0
function kpiCoKhoaTongKPI(chucVu, items) {
  var cfg = (KPI_CONFIG[chucVu] || {}).nhomKPI || [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    for (var k = 0; k < cfg.length; k++) {
      if (cfg[k].ma !== it.nhomKPI) continue;
      for (var j = 0; j < cfg[k].danhMucLoi.length; j++) {
        var mau = cfg[k].danhMucLoi[j];
        if (mau.khoaTongKPI && mau.noiDung === String(it.noiDung).trim()) return true;
      }
    }
  }
  return false;
}

// Kiểm tra ràng buộc: nhóm loại trừ (nhomLoaiTru) và giới hạn số lần (gioiHanSoLuong)
// Trả về chuỗi lỗi, hoặc "" nếu hợp lệ
function kpiKiemTraRangBuoc(chucVu, items) {
  var cfg = (KPI_CONFIG[chucVu] || {}).nhomKPI || [];
  for (var k = 0; k < cfg.length; k++) {
    var g = cfg[k];
    var daDung = {}, nhomDung = {};
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      if (it.nhomKPI !== g.ma) continue;
      var nd = String(it.noiDung).trim();
      var mau = null;
      for (var j = 0; j < g.danhMucLoi.length; j++) {
        if (g.danhMucLoi[j].noiDung === nd) mau = g.danhMucLoi[j];
      }
      if (!mau) continue;
      daDung[nd] = (daDung[nd] || 0) + (Number(it.soLuong) || 0);
      if (mau.gioiHanSoLuong && daDung[nd] > mau.gioiHanSoLuong) {
        return '"' + nd + '" chỉ được ghi nhận tối đa ' + mau.gioiHanSoLuong + ' lần.';
      }
      if (mau.nhomLoaiTru) {
        if (nhomDung[mau.nhomLoaiTru] && nhomDung[mau.nhomLoaiTru] !== nd) {
          return '"' + nd + '" và "' + nhomDung[mau.nhomLoaiTru] + '" không được chọn cùng lúc.';
        }
        nhomDung[mau.nhomLoaiTru] = nd;
      }
    }
  }
  return "";
}

// 4. Lưu KPI: ghi đè log của (kỳ, NV) và upsert vào tab tổng hợp của chức vụ, trong một khóa script
//    p = { maNamHoc, kyDanhGia, maNV, hoTen, chucVu, items[], diemNhom{}, tongDiem }
function saveKpiData(p) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    var cfg = (KPI_CONFIG[p.chucVu] || {}).nhomKPI || [];
    var hopLe = {};
    cfg.forEach(function (g) { hopLe[g.ma] = true; });
    hopLe["THUONG"] = true; // mục thưởng chung cho cả nhân viên

    var now = Utilities.formatDate(new Date(), KPI_TZ, "yyyy-MM-dd HH:mm:ss");

    // Kiểm tra và chuẩn bị các dòng log
    var dong = [];
    (p.items || []).forEach(function (it) {
      if (!hopLe[it.nhomKPI]) throw new Error("Nhóm KPI không thuộc chức vụ này: " + it.nhomKPI);
      if (it.phanLoai !== "-" && it.phanLoai !== "+") throw new Error("Phân loại phải là - hoặc +");
      var sl = Number(it.soLuong);
      if (!(sl >= 1) || sl % 1 !== 0) throw new Error("Số lượng phải là số nguyên từ 1 trở lên");
      var dv = kpiDiemDonVi(it);
      if (!isFinite(dv) || dv < 0) throw new Error("Điểm đơn vị không hợp lệ hoặc âm");
      dong.push([
        Utilities.getUuid(), p.kyDanhGia, String(p.maNV), p.hoTen, p.chucVu,
        it.nhomKPI, it.phanLoai, it.noiDung, sl, dv, sl * dv, it.ghiChu || "", now
      ]);
    });

    Object.keys(p.diemNhom || {}).forEach(function (ma) {
      if (!hopLe[ma]) throw new Error("Nhóm không thuộc chức vụ: " + ma);
      if (!isFinite(Number(p.diemNhom[ma]))) throw new Error("Điểm nhóm " + ma + " không hợp lệ");
    });
    var loiRangBuoc = kpiKiemTraRangBuoc(p.chucVu, p.items || []);
    if (loiRangBuoc) throw new Error(loiRangBuoc);

    // 1. Xóa log cũ của (kỳ, NV) bằng 1 lần đọc và 1 lần ghi (nhanh hơn xóa từng dòng)
    var shLog = kpiLaySheet(p.maNamHoc, KPI_TEN_SHEET.LOG);
    var lastLog = shLog.getLastRow();
    if (lastLog > 1) {
      var tatCa = shLog.getRange(2, 1, lastLog - 1, KPI_COT_LOG.length).getValues();
      var giuLai = tatCa.filter(function (r) {
        return !(kpiChuanKy(r[1]) === p.kyDanhGia && String(r[2]) === String(p.maNV));
      });
      var soXoa = tatCa.length - giuLai.length;
      if (soXoa > 0) {
        if (giuLai.length) shLog.getRange(2, 1, giuLai.length, KPI_COT_LOG.length).setValues(giuLai);
        shLog.getRange(2 + giuLai.length, 1, soXoa, KPI_COT_LOG.length).clearContent();
      }
    }
    if (dong.length) {
      var dauLog = shLog.getLastRow() + 1;
      shLog.getRange(dauLog, 2, dong.length, 1).setNumberFormat("@"); // cột KyDanhGia là văn bản
      shLog.getRange(dauLog, 1, dong.length, KPI_COT_LOG.length).setValues(dong);
    }

    // 2. Upsert vào tab tổng hợp của chức vụ
    var shTH = kpiLaySheet(p.maNamHoc, KPI_TONGHOP[p.chucVu]);
    var kqSv = kpiTinhDiemServer(p.chucVu, p.items || []);
    Object.keys(kqSv.diemNhom).forEach(function (ma) { kpiDamBaoCot(shTH, ma); });

    kpiDoiMaNVThanhLop(shTH);
    kpiDamBaoCotCuoi(shTH, "LyDo");
    kpiDamBaoCotCuoi(shTH, "MaNV");
    kpiSapXepCotTongHop(shTH);
    var lastCol = shTH.getLastColumn();
    var h = shTH.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    var nvInfo = kpiDocNhanVienDayDu(p.maNamHoc, p.maNV);
    if (!nvInfo) throw new Error("Nhân viên không có trong DSGV: " + p.maNV);
    var lop = nvInfo.lop;
    var gia = {
      KyDanhGia: p.kyDanhGia, "Lớp": lop, HoTen: p.hoTen, ChucVu: p.chucVu, MaNV: String(p.maNV),
      TongDiemKPI: kqSv.tong,
      LyDo: kpiTongHopLyDo(p.items || [])
    };
    Object.keys(kqSv.diemNhom).forEach(function (ma) { gia[ma] = kqSv.diemNhom[ma]; });
    var hang = h.map(function (c) { return gia[c] !== undefined ? gia[c] : ""; });

    var lastTH = shTH.getLastRow();
    var viTri = 0;
    if (lastTH > 1) {
      var ds = shTH.getRange(2, 1, lastTH - 1, lastCol).getValues();
      var idxTH = kpiTimDongTH(ds, h, p.kyDanhGia, p.maNV, p.hoTen);
      if (idxTH >= 0) viTri = idxTH + 2;
    }
    shTH.getRange(viTri || lastTH + 1, 1, 1, 1).setNumberFormat("@"); // cột KyDanhGia là văn bản
    if (viTri) {
      shTH.getRange(viTri, 1, 1, lastCol).setValues([hang]);
    } else {
      shTH.getRange(lastTH + 1, 1, 1, lastCol).setValues([hang]);
    }

    SpreadsheetApp.flush();
    return { success: true, message: "Đã lưu KPI của " + p.hoTen + " (" + p.kyDanhGia + "), tổng " + kqSv.tong };
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  } finally {
    lock.releaseLock();
  }
}
