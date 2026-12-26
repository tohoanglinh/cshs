/* ==========================================================================
   MODULE ĐỀ NGHỊ VẬT TƯ - DNVT (Prefix: dv)
   --------------------------------------------------------------------------
   - Mỗi năm học có 1 sheet mẫu "Template_DNVT" (nguồn chân lý cho ngân sách).
   - Mỗi tháng tạo/dùng 1 sheet "Tháng <m>.<yy>" copy từ Template_DNVT.
   ========================================================================== */

var DNVT_TEN_SHEET_TEMPLATE = "Template_DNVT";
var DNVT_NGUOI_DE_NGHI = "Hoàng Thị Hà";
var DNVT_TRUONG_PHONG  = "Nguyễn Thị Xuân Đào";
var DNVT_PHONG_BO_PHAN = "Chăm sóc học sinh";

function dvFormatTienVND(so) {
  var n = Math.round(Number(so) || 0);
  var am = n < 0;
  var chuoi = Math.abs(n).toString();
  var ketQua = "";
  for (var i = 0; i < chuoi.length; i++) {
    var viTriTuPhai = chuoi.length - i;
    ketQua += chuoi.charAt(i);
    if (viTriTuPhai > 1 && viTriTuPhai % 3 === 1) ketQua += ".";
  }
  return (am ? "-" : "") + ketQua + " đ";
}

function dvParseTienVND(giaTri) {
  if (typeof giaTri === "number") return giaTri;
  var s = (giaTri || "").toString().trim();
  if (!s) return 0;
  var am = s.charAt(0) === "-";
  var n = parseInt(s.replace(/[^0-9]/g, ""), 10);
  if (isNaN(n)) return 0;
  return am ? -n : n;
}

function dvTenSheetThang_(nam, thang) {
  return "Tháng " + thang + "." + String(nam).slice(-2);
}

function dvNamDayDu_(maNamHoc, haiSoCuoiNam) {
  var info = namHocKhoangNam(maNamHoc);
  var target = String(haiSoCuoiNam);
  if (String(info.namBatDau).slice(-2) === target) return info.namBatDau;
  if (String(info.namKetThuc).slice(-2) === target) return info.namKetThuc;
  return 2000 + parseInt(target, 10);
}

function dvTimOTrongVung_(sheet, chuoiTim, hangBatDau, hangKetThuc, kieuKhop) {
  var lastCol = sheet.getLastColumn();
  var soHang = hangKetThuc - hangBatDau + 1;
  if (lastCol < 1 || soHang < 1) return null;

  var values = sheet.getRange(hangBatDau, 1, soHang, lastCol).getValues();
  var target = boDauTiengVietGS(chuoiTim).trim();

  for (var r = 0; r < values.length; r++) {
    for (var c = 0; c < values[r].length; c++) {
      var cell = boDauTiengVietGS(values[r][c]).trim();
      if (!cell) continue;
      var match = (kieuKhop === "chua") ? (cell.indexOf(target) !== -1) : (cell.indexOf(target) === 0);
      if (match) return { row: hangBatDau + r, col: c + 1 };
    }
  }
  return null;
}

function dvTimONhan_(sheet, chuoiTim, kieuKhop) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return null;
  return dvTimOTrongVung_(sheet, chuoiTim, 1, lastRow, kieuKhop);
}

function dvOGiaTriKeBen_(sheet, hang, cotNhan) {
  var oNhan = sheet.getRange(hang, cotNhan);
  var merged = oNhan.getMergedRanges();
  var cotBatDau = (merged && merged.length > 0) ? merged[0].getLastColumn() : cotNhan;
  return sheet.getRange(hang, cotBatDau + 1);
}

function dvDienThongTinCoDinh_(sheet, nam, thang) {
  var vt;
  vt = dvTimONhan_(sheet, "Ngày đề nghị:", "batdau");
  if (vt) dvOGiaTriKeBen_(sheet, vt.row, vt.col)
    .setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy"));

  vt = dvTimONhan_(sheet, "Người đề xuất", "batdau");
  if (vt) dvOGiaTriKeBen_(sheet, vt.row, vt.col).setValue(DNVT_NGUOI_DE_NGHI);

  vt = dvTimONhan_(sheet, "Trưởng phòng", "batdau");
  if (vt) dvOGiaTriKeBen_(sheet, vt.row, vt.col).setValue(DNVT_TRUONG_PHONG);

  vt = dvTimONhan_(sheet, "Phòng/Bộ phận", "batdau");
  if (vt) dvOGiaTriKeBen_(sheet, vt.row, vt.col).setValue(DNVT_PHONG_BO_PHAN);

  vt = dvTimONhan_(sheet, "Ngày sử dụng", "batdau");
  if (vt) {
    var thangPad = (thang < 10 ? "0" : "") + thang;
    dvOGiaTriKeBen_(sheet, vt.row, vt.col).setValue("Tháng " + thangPad + "/" + nam);
  }
}

function dvLayHoacTaoSheet_(maNamHoc, nam, thang) {
  var ss = moFileNamHoc(maNamHoc);
  var tenSheetThang = dvTenSheetThang_(nam, thang);
  var sheet = ss.getSheetByName(tenSheetThang);

  if (!sheet) {
    var template = ss.getSheetByName(DNVT_TEN_SHEET_TEMPLATE);
    if (!template) {
      throw new Error("Không tìm thấy sheet mẫu '" + DNVT_TEN_SHEET_TEMPLATE + "' trong file năm học. Vui lòng tạo sheet mẫu này trước.");
    }
    sheet = template.copyTo(ss);
    sheet.setName(tenSheetThang);
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(template.getIndex() + 1);
    dvDienThongTinCoDinh_(sheet, nam, thang);
  }
  return sheet;
}

function dvLayCauTrucBang_(sheet) {
  var viTriHeader = dvTimONhan_(sheet, "TÊN MẶT HÀNG", "chua");
  if (!viTriHeader) {
    throw new Error("Không tìm thấy tiêu đề cột 'TÊN MẶT HÀNG' trong sheet '" + sheet.getName() + "'. Kiểm tra lại cấu trúc Template_DNVT.");
  }

  var hangHeader = viTriHeader.row;
  var colTenMH = viTriHeader.col;
  var ct = {
    hangHeader: hangHeader,
    colTT: colTenMH - 1,
    colTenMH: colTenMH,
    colDVT: colTenMH + 1,
    colSL: colTenMH + 2,
    colDonGia: colTenMH + 3,
    colThanhTien: colTenMH + 4,
    colGhiChu: colTenMH + 5
  };

  if (sheet.getMaxColumns() < ct.colGhiChu) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), ct.colGhiChu - sheet.getMaxColumns());
  }

  var viTriTong = dvTimOTrongVung_(sheet, "TỔNG", hangHeader + 1, sheet.getLastRow(), "batdau");
  if (!viTriTong) {
    throw new Error("Không tìm thấy dòng 'TỔNG' phía dưới bảng hàng hóa trong sheet '" + sheet.getName() + "'. Kiểm tra lại cấu trúc Template_DNVT.");
  }
  ct.hangTong = viTriTong.row;
  return ct;
}

function dvTimDongMatHang_(maNamHoc, thangSuDung, viTriDong) {
  var parts = (thangSuDung || "").split("-");
  var nam = parseInt(parts[0], 10);
  var thang = parseInt(parts[1], 10);

  var ss = moFileNamHoc(maNamHoc);
  var sheet = ss.getSheetByName(dvTenSheetThang_(nam, thang));
  if (!sheet) return { loi: "Chưa có phiếu đề nghị của tháng này!" };

  var ct = dvLayCauTrucBang_(sheet);
  var danhSachHang = [];
  for (var r = ct.hangHeader + 1; r < ct.hangTong; r++) {
    var ten = sheet.getRange(r, ct.colTenMH).getValue();
    if (ten && ten.toString().trim() !== "") danhSachHang.push(r);
  }

  var hang = danhSachHang[viTriDong];
  if (!hang) return { loi: "Không tìm thấy mặt hàng!" };
  return { sheet: sheet, ct: ct, hang: hang, nam: nam, thang: thang };
}

function dvTinhDaChi_(maNamHoc, namChon, thangChon) {
  var ss = moFileNamHoc(maNamHoc);
  var mocChon = namChon * 12 + thangChon;
  var re = /^Tháng\s+(\d{1,2})\.(\d{2})$/;
  var tong = 0;

  ss.getSheets().forEach(function(sh) {
    var m = re.exec(sh.getName());
    if (!m) return;
    var thangSheet = parseInt(m[1], 10);
    var namSheet = dvNamDayDu_(maNamHoc, m[2]);
    if (namSheet * 12 + thangSheet < namHocKhoangNam(maNamHoc).namBatDau * 12 + 9) return;
    if (namSheet * 12 + thangSheet > mocChon) return;

    try {
      var ct = dvLayCauTrucBang_(sh);
      tong += Number(sh.getRange(ct.hangTong, ct.colThanhTien).getValue()) || 0;
    } catch (e) {}
  });
  return tong;
}

function dvLayNganSach_(maNamHoc, nam, thang) {
  var ss = moFileNamHoc(maNamHoc);
  var sheet = ss.getSheetByName(dvTenSheetThang_(nam, thang));
  var template = ss.getSheetByName(DNVT_TEN_SHEET_TEMPLATE);

  var budget = 0;
  if (template) {
    var vtBudget = dvTimONhan_(template, "Chi phí ngân sách dự kiến", "chua");
    if (vtBudget) {
      budget = dvParseTienVND(dvOGiaTriKeBen_(template, vtBudget.row, vtBudget.col).getValue());
    }
  }

  var daChi = dvTinhDaChi_(maNamHoc, nam, thang);
  var conLai = budget - daChi;

  if (sheet) {
    var vtBudgetThang = dvTimONhan_(sheet, "Chi phí ngân sách dự kiến", "chua");
    if (vtBudgetThang) dvOGiaTriKeBen_(sheet, vtBudgetThang.row, vtBudgetThang.col).setValue(dvFormatTienVND(budget));

    var vtDaChi = dvTimONhan_(sheet, "Số tiền đã chi", "chua");
    if (vtDaChi) dvOGiaTriKeBen_(sheet, vtDaChi.row, vtDaChi.col).setValue(dvFormatTienVND(daChi));

    var vtConLai = dvTimONhan_(sheet, "Ngân sách còn lại", "chua");
    if (vtConLai) dvOGiaTriKeBen_(sheet, vtConLai.row, vtConLai.col).setValue(dvFormatTienVND(conLai));
  }

  return { budget: budget, daChi: daChi, conLai: conLai };
}

function dvCapNhatSttVaTong_(sheet, ct) {
  var tt = 1;
  for (var r = ct.hangHeader + 1; r < ct.hangTong; r++) {
    var ten = sheet.getRange(r, ct.colTenMH).getValue();
    if (ten && ten.toString().trim() !== "") {
      sheet.getRange(r, ct.colTT).setValue(tt++);
    } else {
      sheet.getRange(r, ct.colTT).clearContent();
    }
  }

  var colChuTong = sheet.getRange(1, ct.colThanhTien).getA1Notation().replace(/[0-9]/g, "");
  if (ct.hangTong - 1 >= ct.hangHeader + 1) {
    sheet.getRange(ct.hangTong, ct.colThanhTien)
      .setFormula("=SUM(" + colChuTong + (ct.hangHeader + 1) + ":" + colChuTong + (ct.hangTong - 1) + ")");
  } else {
    sheet.getRange(ct.hangTong, ct.colThanhTien).setValue(0);
  }
}

function dvThemMatHangVaoSheet_(sheet, ct, danhSachMoi) {
  var hangTrong = [];
  for (var r = ct.hangHeader + 1; r < ct.hangTong; r++) {
    var giaTri = sheet.getRange(r, ct.colTenMH).getValue();
    if (!giaTri || giaTri.toString().trim() === "") hangTrong.push(r);
  }

  var soDongTao = danhSachMoi.length - hangTrong.length;
  if (soDongTao > 0) {
    var hangMau = ct.hangTong - 1;
    var soCotMau = ct.colGhiChu - ct.colTT + 1;
    sheet.insertRowsBefore(ct.hangTong, soDongTao);

    var rangeMau = sheet.getRange(hangMau, ct.colTT, 1, soCotMau);
    for (var i = 0; i < soDongTao; i++) {
      var hangMoi = ct.hangTong + i;
      rangeMau.copyTo(sheet.getRange(hangMoi, ct.colTT, 1, soCotMau));
      hangTrong.push(hangMoi);
    }
    ct.hangTong += soDongTao;
  }

  hangTrong.sort(function(a, b) { return a - b; });
  danhSachMoi.forEach(function(item, idx) {
    var hang = hangTrong[idx];
    var soLuong = Number(item.soLuong) || 0;
    var donGia = Number(item.donGia) || 0;
    sheet.getRange(hang, ct.colTenMH).setValue(item.tenMatHang || "");
    sheet.getRange(hang, ct.colDVT).setValue(item.dvt || "");
    sheet.getRange(hang, ct.colSL).setValue(soLuong);
    sheet.getRange(hang, ct.colDonGia).setValue(donGia);
    sheet.getRange(hang, ct.colThanhTien).setValue(soLuong * donGia);
    sheet.getRange(hang, ct.colGhiChu).setValue(item.ghiChu || "");
  });

  dvCapNhatSttVaTong_(sheet, ct);
}

function dvTuDongGianHang_(sheet, ct) {
  var PAD = 6;
  var lastRow = sheet.getLastRow();
  var lastCol = ct.colGhiChu;
  var batDau = ct.hangHeader;
  var soHang = lastRow - batDau + 1;
  if (soHang < 1) return;

  var soHangDL = ct.hangTong - 1 - ct.hangHeader;
  if (soHangDL > 0) {
    sheet.getRange(ct.hangHeader + 1, ct.colTT, soHangDL, lastCol - ct.colTT + 1).setWrap(true);
  }

  var cu = [];
  for (var r = batDau; r <= lastRow; r++) cu.push(sheet.getRowHeight(r));
  sheet.autoResizeRows(batDau, soHang);
  SpreadsheetApp.flush();
  var moi = [];
  for (var r2 = batDau; r2 <= lastRow; r2++) moi.push(sheet.getRowHeight(r2));

  var canThem = {};
  sheet.getRange(batDau, 1, soHang, lastCol).getMergedRanges().forEach(function(m) {
    if (m.getNumRows() !== 1) return;
    var cell = m.getCell(1, 1);
    var text = String(cell.getDisplayValue() || "");
    if (!text) return;

    var fs = cell.getFontSize() || 11;
    var rong = 0;
    for (var c = m.getColumn(); c <= m.getLastColumn(); c++) rong += sheet.getColumnWidth(c);
    rong = Math.max(rong - 8, 20);

    var rongChu = fs * 0.7;
    var caoDong = fs * 1.65;
    var soDong = 0;
    text.split("\n").forEach(function(p) {
      soDong += cell.getWrap() ? Math.max(1, Math.ceil(p.length * rongChu / rong)) : 1;
    });

    var hang = m.getRow();
    canThem[hang] = Math.max(canThem[hang] || 0, soDong * caoDong + 6);
  });

  for (var i = 0; i < soHang; i++) {
    var hang2 = batDau + i;
    sheet.setRowHeight(hang2, Math.ceil(Math.max(cu[i], moi[i] + PAD, canThem[hang2] || 0)));
  }
  SpreadsheetApp.flush();
}

/** Cập nhật ngân sách dự trù cả năm học trong Template_DNVT. */
function dvLuuNganSachDuTru(maNamHoc, giaTriMoi) {
  return cshsWithWriteLock_(function() { try {
    var giaTri = Number(giaTriMoi);
    if (isNaN(giaTri) || giaTri < 0) {
      return { success: false, message: "Giá trị ngân sách không hợp lệ!" };
    }

    var ss = moFileNamHoc(maNamHoc);
    var template = ss.getSheetByName(DNVT_TEN_SHEET_TEMPLATE);
    if (!template) {
      return { success: false, message: "Không tìm thấy sheet mẫu '" + DNVT_TEN_SHEET_TEMPLATE + "'!" };
    }

    var vtBudget = dvTimONhan_(template, "Chi phí ngân sách dự kiến", "chua");
    if (!vtBudget) {
      return { success: false, message: "Không tìm thấy nhãn 'Chi phí ngân sách dự kiến' trong sheet mẫu!" };
    }
    dvOGiaTriKeBen_(template, vtBudget.row, vtBudget.col).setValue(dvFormatTienVND(giaTri));

    return { success: true, message: "Đã cập nhật ngân sách dự trù!", budget: giaTri };
  } catch (err) {
    return { success: false, message: "Lỗi: " + err.toString() };
  } });
}

/** Lưu (gộp thêm) danh sách mặt hàng vào phiếu của tháng. */
function dvLuuDeNghi(data) {
  return cshsWithWriteLock_(function() { try {
    if (!data || !data.thangSuDung) return { success: false, message: "Vui lòng chọn Tháng sử dụng!" };
    if (!data.danhSachMatHang || data.danhSachMatHang.length === 0) {
      return { success: false, message: "Vui lòng thêm ít nhất 1 mặt hàng trước khi lưu!" };
    }

    requireMonth_(data.maNamHoc, data.thangSuDung);
    var parts = data.thangSuDung.split("-");
    var nam = parseInt(parts[0], 10);
    var thang = parseInt(parts[1], 10);
    if (!/^\d{4}-\d{2}$/.test(data.thangSuDung) || !isFinite(nam) || !isFinite(thang) || thang < 1 || thang > 12) {
      return { success: false, message: "Tháng sử dụng không hợp lệ." };
    }
    data.danhSachMatHang.forEach(function(item) {
      var soLuong = Number(item && item.soLuong);
      var donGia = Number(item && item.donGia);
      if (!item || !String(item.tenMatHang || "").trim() || !isFinite(soLuong) || soLuong <= 0 || !isFinite(donGia) || donGia < 0) {
        throw new Error("Mặt hàng, số lượng hoặc đơn giá không hợp lệ.");
      }
    });

    var sheet = dvLayHoacTaoSheet_(data.maNamHoc, nam, thang);
    var ct = dvLayCauTrucBang_(sheet);
    dvThemMatHangVaoSheet_(sheet, ct, data.danhSachMatHang);
    var nganSach = dvLayNganSach_(data.maNamHoc, nam, thang);

    return {
      success: true,
      message: "Đã lưu đề nghị vật tư tháng " + thang + "/" + nam + " thành công!",
      tenSheet: sheet.getName(),
      nganSach: nganSach
    };
  } catch (err) {
    return { success: false, message: "Lỗi: " + err.toString() };
  } });
}

/** Lấy danh sách mặt hàng và ngân sách của 1 tháng ("yyyy-MM"). */
function dvLayTheoThang(maNamHoc, thangSuDung) {
  try {
    requireMonth_(maNamHoc, thangSuDung);
    var parts = (thangSuDung || "").split("-");
    if (parts.length !== 2) return { danhSach: [], tong: 0, daTonTai: false };

    var nam = parseInt(parts[0], 10);
    var thang = parseInt(parts[1], 10);
    var ss = moFileNamHoc(maNamHoc);
    var sheet = ss.getSheetByName(dvTenSheetThang_(nam, thang));

    if (!sheet) {
      return { danhSach: [], tong: 0, daTonTai: false, nganSach: dvLayNganSach_(maNamHoc, nam, thang) };
    }

    var ct = dvLayCauTrucBang_(sheet);
    var danhSach = [];
    for (var r = ct.hangHeader + 1; r < ct.hangTong; r++) {
      var ten = sheet.getRange(r, ct.colTenMH).getValue();
      if (!ten || ten.toString().trim() === "") continue;
      danhSach.push({
        tenMatHang: ten,
        dvt: sheet.getRange(r, ct.colDVT).getValue(),
        soLuong: sheet.getRange(r, ct.colSL).getValue(),
        donGia: sheet.getRange(r, ct.colDonGia).getValue(),
        thanhTien: sheet.getRange(r, ct.colThanhTien).getValue(),
        ghiChu: sheet.getRange(r, ct.colGhiChu).getValue()
      });
    }

    var tongTien = sheet.getRange(ct.hangTong, ct.colThanhTien).getValue();
    return {
      danhSach: danhSach,
      tong: tongTien || 0,
      daTonTai: true,
      nganSach: dvLayNganSach_(maNamHoc, nam, thang)
    };
  } catch (err) {
    return { danhSach: [], tong: 0, daTonTai: false, loi: err.toString() };
  }
}

/** Xóa 1 mặt hàng đã lưu khỏi phiếu tháng. */
function dvXoaMatHang(maNamHoc, thangSuDung, viTriDong) {
  return cshsWithWriteLock_(function() { try {
    requireMonth_(maNamHoc, thangSuDung);
    var tim = dvTimDongMatHang_(maNamHoc, thangSuDung, viTriDong);
    if (tim.loi) return { success: false, message: tim.loi };

    tim.sheet.deleteRow(tim.hang);
    tim.ct.hangTong -= 1;
    dvCapNhatSttVaTong_(tim.sheet, tim.ct);
    var nganSach = dvLayNganSach_(maNamHoc, tim.nam, tim.thang);

    return { success: true, message: "Đã xóa mặt hàng khỏi phiếu!", nganSach: nganSach };
  } catch (err) {
    return { success: false, message: "Lỗi: " + err.toString() };
  } });
}

/** Sửa 1 mặt hàng đã lưu trên phiếu tháng (có đối chiếu tên cũ). */
function dvSuaMatHang(maNamHoc, thangSuDung, viTriDong, duLieuMoi, tenCu) {
  return cshsWithWriteLock_(function() { try {
    requireMonth_(maNamHoc, thangSuDung);
    if (!duLieuMoi || !duLieuMoi.tenMatHang || duLieuMoi.tenMatHang.toString().trim() === "") {
      return { success: false, message: "Tên mặt hàng không được để trống!" };
    }
    var soLuong = Number(duLieuMoi.soLuong) || 0;
    var donGia = Number(duLieuMoi.donGia) || 0;
    if (soLuong <= 0) return { success: false, message: "Số lượng phải lớn hơn 0!" };
    if (donGia < 0) return { success: false, message: "Đơn giá không được âm!" };

    var tim = dvTimDongMatHang_(maNamHoc, thangSuDung, viTriDong);
    if (tim.loi) return { success: false, message: tim.loi };

    var sheet = tim.sheet, ct = tim.ct, hangCanSua = tim.hang;
    if (tenCu !== undefined && tenCu !== null) {
      var tenHienTai = sheet.getRange(hangCanSua, ct.colTenMH).getValue().toString().trim();
      if (tenHienTai !== tenCu.toString().trim()) {
        return {
          success: false,
          message: "Dữ liệu trên phiếu đã thay đổi. Vui lòng đóng cửa sổ này, chọn lại tháng để tải lại rồi sửa lại!"
        };
      }
    }

    sheet.getRange(hangCanSua, ct.colTenMH).setValue(duLieuMoi.tenMatHang.toString().trim());
    sheet.getRange(hangCanSua, ct.colDVT).setValue((duLieuMoi.dvt || "").toString().trim());
    sheet.getRange(hangCanSua, ct.colSL).setValue(soLuong);
    sheet.getRange(hangCanSua, ct.colDonGia).setValue(donGia);
    sheet.getRange(hangCanSua, ct.colThanhTien).setValue(soLuong * donGia);
    sheet.getRange(hangCanSua, ct.colGhiChu).setValue((duLieuMoi.ghiChu || "").toString().trim());

    dvCapNhatSttVaTong_(sheet, ct);
    SpreadsheetApp.flush();
    var nganSach = dvLayNganSach_(maNamHoc, tim.nam, tim.thang);

    return { success: true, message: "Đã cập nhật mặt hàng!", nganSach: nganSach };
  } catch (err) {
    return { success: false, message: "Lỗi: " + err.toString() };
  } });
}

/** Xuất Excel/PDF trực tiếp sheet phiếu DNVT của tháng đang chọn. */
function dvXuatFile(thangSuDung, maNamHoc, dinhDang) {
  try {
    requireMonth_(maNamHoc, thangSuDung);
    var parts = (thangSuDung || "").split("-");
    var nam = parseInt(parts[0], 10);
    var thang = parseInt(parts[1], 10);

    var ss = moFileNamHoc(maNamHoc);
    var tenSheetThang = dvTenSheetThang_(nam, thang);
    var sheet = ss.getSheetByName(tenSheetThang);
    if (!sheet) {
      return { success: false, message: "Chưa có phiếu đề nghị vật tư của tháng " + thang + "/" + nam + "!" };
    }

    var ct = dvLayCauTrucBang_(sheet);
    dvTuDongGianHang_(sheet, ct);

    var ssId = ss.getId();
    var sheetId = sheet.getSheetId();
    var exportUrl = dinhDang === "pdf"
      ? "https://docs.google.com/spreadsheets/d/" + ssId + "/export?format=pdf&gid=" + sheetId +
        "&size=A4&portrait=true&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED" +
        "&r1=0&c1=" + (ct.colTT - 1) + "&r2=" + sheet.getLastRow() + "&c2=" + ct.colGhiChu +
        "&top_margin=0.5&bottom_margin=0.5&left_margin=0.4&right_margin=0.4" +
        "&horizontal_alignment=CENTER&vertical_alignment=TOP"
      : "https://docs.google.com/spreadsheets/d/" + ssId + "/export?format=xlsx&gid=" + sheetId;

    return {
      success: true,
      downloadUrl: exportUrl,
      fileName: tenSheetThang + (dinhDang === "pdf" ? ".pdf" : ".xlsx")
    };
  } catch (err) {
    return { success: false, message: "Lỗi: " + err.toString() };
  }
}

/** Thống kê chi tiêu DNVT 12 tháng của năm học (chỉ đọc). */
function dvThongKe(maNamHoc) {
  try {
    var info = namHocKhoangNam(maNamHoc);
    var ss = moFileNamHoc(info.ma);

    var budget = 0;
    var template = ss.getSheetByName(DNVT_TEN_SHEET_TEMPLATE);
    if (template) {
      var vtBudget = dvTimONhan_(template, "Chi phí ngân sách dự kiến", "chua");
      if (vtBudget) {
        budget = dvParseTienVND(dvOGiaTriKeBen_(template, vtBudget.row, vtBudget.col).getValue());
      }
    }

    var re = /^Tháng\s+(\d{1,2})\.(\d{2})$/;
    var map = {};
    ss.getSheets().forEach(function(sh) {
      var m = re.exec(sh.getName());
      if (!m) return;
      var thang = parseInt(m[1], 10);
      var nam = dvNamDayDu_(info.ma, m[2]);
      var tong = 0, soMatHang = 0;

      try {
        var ct = dvLayCauTrucBang_(sh);
        tong = Number(sh.getRange(ct.hangTong, ct.colThanhTien).getValue()) || 0;
        var soHang = ct.hangTong - ct.hangHeader - 1;
        if (soHang > 0) {
          sh.getRange(ct.hangHeader + 1, ct.colTenMH, soHang, 1).getValues().forEach(function(r) {
            if (r[0] && r[0].toString().trim() !== "") soMatHang++;
          });
        }
      } catch (e) {}

      map[nam * 12 + thang] = { thang: thang, nam: nam, tong: tong, soMatHang: soMatHang, coPhieu: true };
    });

    var dsThang = [];
    namHocDanhSachThang(info.ma).forEach(function(item) {
      var moc = item.nam * 12 + item.thang;
      dsThang.push(map[moc] || { thang: item.thang, nam: item.nam, tong: 0, soMatHang: 0, coPhieu: false });
    });

    dsThang.sort(function(a, b) { return (a.nam * 12 + a.thang) - (b.nam * 12 + b.thang); });

    var luyKe = 0;
    dsThang.forEach(function(t) {
      luyKe += t.tong;
      t.luyKe = luyKe;
    });

    return {
      success: true,
      tenNamHoc: info.namBatDau + " - " + info.namKetThuc,
      budget: budget,
      tongDaChi: luyKe,
      conLai: budget - luyKe,
      thang: dsThang
    };
  } catch (err) {
    return { success: false, message: "Lỗi: " + err.toString() };
  }
}
