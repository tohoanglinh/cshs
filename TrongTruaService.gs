/* ==========================================================================
   MODULE TRÔNG TRƯA (Prefix: tt)
   --------------------------------------------------------------------------
   - Dữ liệu chấm công lưu tại tab "TrongTrua" (tự tạo nếu chưa có).
   - Họ tên và bộ phận đọc từ tab "DsTrongTrua"; danh sách lớp từ "DSGV".
   - Ngày nghỉ lưu tại tab "NgayNghiTrongTrua" (tự tạo nếu chưa có).
   ========================================================================== */

var TT_TEN_SHEET_NGAY_NGHI = "NgayNghiTrongTrua";

function ttLayHoacTaoSheetNgayNghi_(ss) {
  var sheet = ss.getSheetByName(TT_TEN_SHEET_NGAY_NGHI);
  if (!sheet) {
    sheet = ss.insertSheet(TT_TEN_SHEET_NGAY_NGHI);
    sheet.appendRow(["Dấu thời gian", "Ngày", "Lý do"]);
    sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e3f2fd");
  }
  return sheet;
}

function ttLayHoacTaoSheetTrongTrua_(ss) {
  var sheet = ss.getSheetByName("TrongTrua");
  if (!sheet) {
    sheet = ss.insertSheet("TrongTrua");
    sheet.appendRow(["Dấu thời gian", "Ngày", "Họ và tên", "Bộ phận", "Lớp"]);
    sheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#fff3e0");
  }
  return sheet;
}

function ttDocNgayNghi_(ss) {
  var sheet = ss.getSheetByName(TT_TEN_SHEET_NGAY_NGHI);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  var kq = [];
  data.forEach(function(row) {
    var ngay = layNgayDangYYYYMMDD(row[1], ss);
    if (ngay) kq.push({ ngay: ngay, lyDo: (row[2] || "").toString() });
  });
  kq.sort(function(a, b) { return a.ngay < b.ngay ? -1 : (a.ngay > b.ngay ? 1 : 0); });
  return kq;
}

function ttLayMapNgayNghi_(ss) {
  var map = {};
  ttDocNgayNghi_(ss).forEach(function(o) { map[o.ngay] = o.lyDo; });
  return map;
}

/** Lấy danh sách ngày nghỉ trông trưa của năm học. */
function ttLayNgayNghi(maNamHoc) {
  // Quá trình đọc thất bại không đồng nghĩa với lịch nghỉ rỗng.
  return ttDocNgayNghi_(moFileNamHoc(maNamHoc));
}

/** Thêm ngày nghỉ trong khoảng [tuNgayStr, denNgayStr] và xóa lịch đã xếp vào các ngày đó. */
function ttThemNgayNghi(tuNgayStr, denNgayStr, lyDo, maNamHoc) {
  return cshsWithWriteLock_(function() { try {
    requireDate_(maNamHoc, tuNgayStr, denNgayStr);
    if (!parseNgayYYYYMMDD(tuNgayStr) || !parseNgayYYYYMMDD(denNgayStr) || tuNgayStr > denNgayStr) {
      return { success: false, message: "Khoảng ngày nghỉ không hợp lệ." };
    }
    var ss = moFileNamHoc(maNamHoc);
    var sheet = ttLayHoacTaoSheetNgayNghi_(ss);
    var daCo = ttLayMapNgayNghi_(ss);

    function pad2(n) { return (n < 10 ? "0" : "") + n; }
    var d = parseNgayYYYYMMDD(tuNgayStr);
    var dCuoi = parseNgayYYYYMMDD(denNgayStr);

    var ngayMoi = [];
    var soNgayDaCo = 0;
    var dem = 0;
    while (d && dCuoi && d.getTime() <= dCuoi.getTime() && dem < 370) {
      var thu = d.getDay();
      var key = d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
      if (thu >= 1 && thu <= 5) {
        if (Object.prototype.hasOwnProperty.call(daCo, key)) soNgayDaCo++;
        else ngayMoi.push(key);
      }
      d.setDate(d.getDate() + 1);
      dem++;
    }

    if (ngayMoi.length === 0) {
      return {
        success: false,
        message: "Không có ngày làm việc mới nào để thêm (có thể là Thứ 7/CN hoặc đã là ngày nghỉ).",
        dsNgayNghi: ttDocNgayNghi_(ss)
      };
    }

    var rows = ngayMoi.map(function(k) {
      return [new Date(), sheetDate_(k, ss), lyDo || ""];
    });
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 3).setValues(rows);

    var soDongXoa = 0;
    var sheetTT = ss.getSheetByName("TrongTrua");
    if (sheetTT && sheetTT.getLastRow() >= 2) {
      var setMoi = {};
      ngayMoi.forEach(function(k) { setMoi[k] = true; });
      var lastRow = sheetTT.getLastRow();
      var duLieu = sheetTT.getRange(2, 1, lastRow - 1, 5).getValues();
      var giuLai = duLieu.filter(function(row) {
        return !setMoi[layNgayDangYYYYMMDD(row[1], ss)];
      });
      soDongXoa = duLieu.length - giuLai.length;
      if (soDongXoa > 0) {
        sheetTT.getRange(2, 1, lastRow - 1, 5).clearContent();
        if (giuLai.length > 0) sheetTT.getRange(2, 1, giuLai.length, 5).setValues(giuLai);
      }
    }

    var msg = "Đã thêm " + ngayMoi.length + " ngày nghỉ.";
    if (soNgayDaCo > 0) msg += " (" + soNgayDaCo + " ngày đã là ngày nghỉ từ trước.)";
    if (soDongXoa > 0) msg += " Đã xóa " + soDongXoa + " dòng trông trưa đã xếp vào những ngày này.";

    return { success: true, message: msg, soDongXoa: soDongXoa, dsNgayNghi: ttDocNgayNghi_(ss) };
  } catch (err) {
    return { success: false, message: err.toString() };
  } });
}

/** Xóa 1 ngày nghỉ theo chuỗi "yyyy-MM-dd". */
function ttXoaNgayNghi(ngayStr, maNamHoc) {
  return cshsWithWriteLock_(function() { try {
    requireDate_(maNamHoc, ngayStr);
    if (!parseNgayYYYYMMDD(ngayStr)) return { success: false, message: "Ngày nghỉ không hợp lệ." };
    var ss = moFileNamHoc(maNamHoc);
    var sheet = ss.getSheetByName(TT_TEN_SHEET_NGAY_NGHI);
    if (sheet && sheet.getLastRow() >= 2) {
      var lastRow = sheet.getLastRow();
      var data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
      var giuLai = data.filter(function(row) {
        return layNgayDangYYYYMMDD(row[1], ss) !== ngayStr;
      });
      sheet.getRange(2, 1, lastRow - 1, 3).clearContent();
      if (giuLai.length > 0) sheet.getRange(2, 1, giuLai.length, 3).setValues(giuLai);
    }
    return { success: true, dsNgayNghi: ttDocNgayNghi_(ss) };
  } catch (err) {
    return { success: false, message: err.toString() };
  } });
}

/** Lấy danh sách trông trưa từ DsTrongTrua; giữ nguồn danh sách lớp từ DSGV. */
function ttLayDSGV(maNamHoc) {
  var dsLop = [];
  try {
    var ss = moFileNamHoc(maNamHoc);
    dsLop = layDanhSachLop(maNamHoc);
    var sheetGV = ss.getSheetByName("DsTrongTrua");
    if (!sheetGV || sheetGV.getLastRow() < 1 || sheetGV.getLastColumn() < 1) {
      return { dsgv: [], dsLop: dsLop, loi: "Không tìm thấy danh sách DsTrongTrua trong năm học này." };
    }

    var allValues = sheetGV.getRange(1, 1, sheetGV.getLastRow(), sheetGV.getLastColumn()).getDisplayValues();
    var headers = allValues[0].map(function(h) {
      return boDauTiengVietGS(h).trim().replace(/\s+/g, " ");
    });
    var colHoTen = headers.findIndex(function(h) { return h === "ho va ten" || h === "ho ten"; });
    var colBoPhan = headers.indexOf("bo phan");
    if (colHoTen < 0 || colBoPhan < 0) {
      return { dsgv: [], dsLop: dsLop, loi: "Tab DsTrongTrua cần có cột Họ và tên và Bộ phận." };
    }
    var dsgv = [];
    allValues.slice(1).forEach(function(row) {
      var hoTen = String(row[colHoTen] || "").trim().replace(/\s+/g, " ");
      if (hoTen) dsgv.push({ hoTen: hoTen, boPhan: String(row[colBoPhan] || "").trim() });
    });
    return { dsgv: dsgv, dsLop: dsLop };
  } catch (err) {
    return { dsgv: [], dsLop: dsLop, loi: "Không thể tải danh sách DsTrongTrua." };
  }
}

/** Đọc dữ liệu tháng từ bảng tính năm học; các lỗi đọc được truyền cho bên gọi. */
function ttDocTheoThang_(ss, thangStr) {
  var sheet = ss.getSheetByName("TrongTrua");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  var mapNgay = {};

  data.forEach(function(row) {
    var ngayFmt = layNgayDangYYYYMMDD(row[1], ss);
    if (!ngayFmt || ngayFmt.substring(0, 7) !== thangStr || !row[2]) return;
    if (!mapNgay[ngayFmt]) mapNgay[ngayFmt] = [];
    mapNgay[ngayFmt].push({ hoTen: row[2], boPhan: row[3] || "", lop: row[4] || "" });
  });

  return Object.keys(mapNgay).sort().map(function(ngay) {
    var p = ngay.split("-");
    return { ngay: ngay, ngayHienThi: p[2] + "/" + p[1] + "/" + p[0], danhSach: mapNgay[ngay] };
  });
}

/** Lấy danh sách trông trưa của 1 tháng ("yyyy-MM"), gom nhóm theo từng ngày có người. */
function ttLayTheoThang(thangStr, maNamHoc) {
  requireMonth_(maNamHoc, thangStr);
  return ttDocTheoThang_(moFileNamHoc(maNamHoc), thangStr);
}

/** Nguồn tổng hợp duy nhất cho tab Thống kê và file Excel.
 * Giữ cách đếm của Thống kê: mỗi người có bản ghi trong một ngày = 1 buổi,
 * kể cả bản ghi thiếu lớp; nhiều lớp cùng ngày hiển thị chung một ô.
 */
function ttTongHopThongKe_(duLieu) {
  var mapNguoi = Object.create(null);
  (duLieu || []).forEach(function(ngayObj) {
    (ngayObj.danhSach || []).forEach(function(it) {
      var key = String(it.hoTen || "").trim().toLowerCase();
      if (!key) return;
      if (!mapNguoi[key]) mapNguoi[key] = { hoTen: String(it.hoTen), boPhan: it.boPhan || "", o: {} };
      var nguoi = mapNguoi[key];
      if (!nguoi.boPhan && it.boPhan) nguoi.boPhan = it.boPhan;
      if (!nguoi.o[ngayObj.ngay]) nguoi.o[ngayObj.ngay] = [];
      nguoi.o[ngayObj.ngay].push(it.lop || "✔");
    });
  });

  var demNguoiMoiNgay = {};
  var tongLuot = 0;
  var dsNguoi = Object.keys(mapNguoi).map(function(key) {
    var n = mapNguoi[key];
    var ngay = Object.keys(n.o);
    n.soBuoi = ngay.length;
    tongLuot += n.soBuoi;
    ngay.forEach(function(d) { demNguoiMoiNgay[d] = (demNguoiMoiNgay[d] || 0) + 1; });
    return n;
  });
  dsNguoi.sort(function(a, b) {
    return b.soBuoi - a.soBuoi || a.hoTen.localeCompare(b.hoTen, "vi");
  });
  return { duLieu: duLieu || [], dsNguoi: dsNguoi, demNguoiMoiNgay: demNguoiMoiNgay, tongLuot: tongLuot };
}

function ttLayThongKeThang(thangStr, maNamHoc) {
  requireMonth_(maNamHoc, thangStr);
  return ttTongHopThongKe_(ttDocTheoThang_(moFileNamHoc(maNamHoc), thangStr));
}

/** Chuyển những dòng có người trong khoảng thành đúng định dạng màn hình Nhập. */
function ttDongNhapTheoKhoang_(ss, data, tuNgayStr, denNgayStr, giuLai) {
  var result = [];
  var tz;
  var dateContext = { getSpreadsheetTimeZone: function() {
    if (!tz) tz = ss.getSpreadsheetTimeZone();
    return tz;
  }};
  data.forEach(function(row) {
    var ngayFmt = layNgayDangYYYYMMDD(row[1], dateContext);
    if (ngayFmt && ngayFmt >= tuNgayStr && ngayFmt <= denNgayStr) {
      if (row[2]) result.push({ ngay: ngayFmt, hoTen: String(row[2]), boPhan: String(row[3] || ""), lop: String(row[4] || "") });
    } else if (giuLai) {
      giuLai.push(row);
    }
  });
  result.sort(function(a, b) {
    if (a.ngay !== b.ngay) return a.ngay < b.ngay ? -1 : 1;
    return a.hoTen.localeCompare(b.hoTen);
  });
  return result;
}

/** Lấy danh sách phẳng; chỉ trả [] khi thực sự không có dữ liệu. */
function ttLayTheoKhoangNgay(tuNgayStr, denNgayStr, maNamHoc) {
  requireDate_(maNamHoc, tuNgayStr, denNgayStr);
  var ss = moFileNamHoc(maNamHoc);
  var sheet = ss.getSheetByName("TrongTrua");
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return ttDongNhapTheoKhoang_(ss, sheet.getRange(2, 1, lastRow - 1, 5).getValues(), tuNgayStr, denNgayStr);
}

/** So sánh nội dung, không dựa vào thứ tự hay vị trí dòng vật lý trong Sheets. */
function ttKhoaBanNhap_(rows) {
  return JSON.stringify(rows.map(function(row) {
    return JSON.stringify([String(row.ngay || ""), String(row.hoTen || ""),
      String(row.boPhan || ""), String(row.lop || "")]);
  }).sort());
}

/** Lưu (ghi đè) khoảng ngày; kiểm tra bản gốc nếu trình duyệt đã cung cấp. */
function ttLuuTheoKhoangNgay(tuNgayStr, denNgayStr, maNamHoc, danhSach, banGoc) {
  return cshsWithWriteLock_(function() { try {
    requireDate_(maNamHoc, tuNgayStr, denNgayStr);
    if (!parseNgayYYYYMMDD(tuNgayStr) || !parseNgayYYYYMMDD(denNgayStr) || tuNgayStr > denNgayStr) {
      return { success: false, message: "Khoảng ngày trông trưa không hợp lệ." };
    }
    if (!Array.isArray(danhSach)) return { success: false, message: "Danh sách trông trưa không hợp lệ." };
    var ss = moFileNamHoc(maNamHoc);
    danhSach.forEach(function(item) {
      requireDate_(maNamHoc, item.ngay);
      if (item.ngay < tuNgayStr || item.ngay > denNgayStr) throw new Error("Ngày ngoài khoảng đã chọn.");
    });
    var sheet = ss.getSheetByName("TrongTrua");
    var lastRow = sheet ? sheet.getLastRow() : 0;
    var duLieuCu = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 5).getValues() : [];
    // Kiểm tra ngay dưới khóa ghi, trước khi tạo hay sửa bất kỳ ô nào.
    // Tham số cũ vẫn tương thích với các phiên ứng dụng đã mở trước khi cập nhật.
    var dataGiuLai = [];
    var banHienTai = ttDongNhapTheoKhoang_(ss, duLieuCu, tuNgayStr, denNgayStr, dataGiuLai);
    if (banGoc !== undefined) {
      if (!Array.isArray(banGoc) || ttKhoaBanNhap_(banGoc) !== ttKhoaBanNhap_(banHienTai)) {
        return { success: false, conflict: true, message: "Lịch trông trưa đã thay đổi từ khi tải. Bản nháp vẫn được giữ; vui lòng tải lại trước khi lưu." };
      }
    }
    var mapNghi = ttLayMapNgayNghi_(ss);
    var dataMoi = (danhSach || [])
      .filter(function(item) {
        return item && item.hoTen && item.ngay && !Object.prototype.hasOwnProperty.call(mapNghi, item.ngay);
      })
      .map(function(item) {
        var ngayObj = sheetDate_(item.ngay, ss);
        return [new Date(), ngayObj, item.hoTen, item.boPhan || "", item.lop || ""];
      });

    var banDaLuu = ttDongNhapTheoKhoang_(ss, dataMoi, tuNgayStr, denNgayStr);
    var tongDuLieu = dataGiuLai.concat(dataMoi);
    if (!sheet) sheet = ttLayHoacTaoSheetTrongTrua_(ss);
    // Ghi dữ liệu mới trước, chỉ dọn phần đuôi dư để tránh xóa cả bảng
    // trước khi thao tác ghi chính có cơ hội thành công.
    if (tongDuLieu.length > 0) sheet.getRange(2, 1, tongDuLieu.length, 5).setValues(tongDuLieu);
    if (lastRow - 1 > tongDuLieu.length) {
      sheet.getRange(tongDuLieu.length + 2, 1, lastRow - 1 - tongDuLieu.length, 5).clearContent();
    }

    var soBoQua = danhSach.length - dataMoi.length;
    return { success: true, danhSach: banDaLuu,
      message: "Đã lưu danh sách trông trưa thành công!" + (soBoQua > 0 ? " Đã bỏ qua " + soBoQua + " dòng không hợp lệ hoặc thuộc ngày nghỉ." : "") };
  } catch (err) {
    return { success: false, message: "Không thể lưu danh sách trông trưa: " + err.toString() };
  } });
}

/** Cấu hình QA đã có: tuyệt đối không mở file mẫu PCN thật khi dùng mẫu năm học. */
function ttDungMauPcnQA_() {
  var mode = PropertiesService.getScriptProperties().getProperty("KPI_EXPORT_TEMPLATE_SOURCE");
  if (mode && mode !== "YEAR_WORKBOOK") throw new Error("Cấu hình nguồn mẫu xuất không hợp lệ.");
  return mode === "YEAR_WORKBOOK";
}

/** Tạo các dòng Excel từ đúng kết quả tổng hợp đã dùng trong Thống kê. */
function ttDongExcel_(thongKe, danhSachNgayLamViec) {
  return thongKe.dsNguoi.map(function(n, idx) {
    var row = [idx + 1, n.hoTen, n.boPhan];
    danhSachNgayLamViec.forEach(function(nv) {
      row.push((n.o[nv.key] || []).join(", "));
    });
    row.push(n.soBuoi, n.soBuoi);
    return row;
  });
}

/** Xuất Excel bảng chấm công tháng, giữ mẫu và các sheet PCN hiện có.
 * Chỉ tạo file tạm riêng, không ghi/xóa sheet trong bảng tính năm học.
 */
function ttXuatExcel(thangStr, maNamHoc) {
  requireMonth_(maNamHoc, thangStr);
  return cshsWithWriteLock_(function() {
    var ss = moFileNamHoc(maNamHoc);
    var mauQA = ttDungMauPcnQA_();
    var thongKe = ttTongHopThongKe_(ttDocTheoThang_(ss, thangStr));
    var parts = thangStr.split("-");
    var nam = parseInt(parts[0], 10);
    var thang = parseInt(parts[1], 10);
    var soNgayTrongThang = new Date(nam, thang, 0).getDate();
    var tenThuMang = ["CN", "T2", "T3", "T4", "T5", "T6", "T7"];
    var danhSachNgayLamViec = [];
    for (var d = 1; d <= soNgayTrongThang; d++) {
      var thu = new Date(nam, thang - 1, d).getDay();
      if (thu >= 1 && thu <= 5) {
        danhSachNgayLamViec.push({ ngay: d, tenThu: tenThuMang[thu], key: thangStr + "-" + (d < 10 ? "0" : "") + d });
      }
    }

    var tenThangHienThi = "T" + thang + "." + nam;
    var baseFileName = "ChamCong_TrongTrua_" + tenThangHienThi;
    var soCotDuLieu = 3 + danhSachNgayLamViec.length + 2;
    var tempExportSS = SpreadsheetApp.create(baseFileName, Math.max(30, thongKe.dsNguoi.length + 12), Math.max(26, soCotDuLieu));
    var tempId = tempExportSS.getId();
    try {
      var tempSheet = tempExportSS.getSheets()[0].setName("Bảng chấm công");
      tempSheet.getRange(1, 1, 1, soCotDuLieu).merge()
        .setFontWeight("bold").setFontSize(16)
        .setHorizontalAlignment("center").setVerticalAlignment("middle");
      tempSheet.getRange(1, 1).setValue("BẢNG CHẤM CÔNG TRÔNG TRƯA");
      tempSheet.getRange(2, 2).setValue(tenThangHienThi).setFontWeight("bold");

      var header3 = ["TT", "Họ và tên", "Bộ phận"];
      var header4 = ["", "", ""];
      danhSachNgayLamViec.forEach(function(nv) {
        header3.push(nv.tenThu);
        header4.push(nv.ngay);
      });
      header3.push("Tổng", "Số buổi");
      header4.push("", "");
      tempSheet.getRange(3, 1, 1, header3.length).setValues([header3]);
      tempSheet.getRange(4, 1, 1, header4.length).setValues([header4]);

      var rowsOut = ttDongExcel_(thongKe, danhSachNgayLamViec);
      if (rowsOut.length > 0) {
        tempSheet.getRange(5, 1, rowsOut.length, header3.length).setValues(rowsOut);
      }

      var lastRow = tempSheet.getLastRow();
      var tongSoCot = header3.length;
      if (lastRow >= 3) {
        tempSheet.getRange(3, 1, lastRow - 2, tongSoCot)
          .setBorder(true, true, true, true, true, true)
          .setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
        tempSheet.getRange(3, 1, 2, tongSoCot).setFontWeight("bold").setBackground("#fff3e0");
        if (lastRow > 4) tempSheet.getRange(5, 2, lastRow - 4, 1).setHorizontalAlignment("left");
        tempSheet.setColumnWidth(1, 36);
        tempSheet.setColumnWidth(2, 180);
        tempSheet.setColumnWidth(3, 90);
        for (var c = 4; c <= tongSoCot - 2; c++) tempSheet.setColumnWidth(c, 46);
        tempSheet.setColumnWidth(tongSoCot - 1, 55);
        tempSheet.setColumnWidth(tongSoCot, 55);
        tempSheet.setRowHeight(1, 38);
        tempSheet.setRowHeight(2, 24);
        tempSheet.setRowHeight(3, 26);
        tempSheet.setRowHeight(4, 22);
      }

      var mapNghiAll = ttLayMapNgayNghi_(ss);
      var ghiChuNghi = [];
      danhSachNgayLamViec.forEach(function(nv, i) {
        if (Object.prototype.hasOwnProperty.call(mapNghiAll, nv.key)) {
          ghiChuNghi.push(nv.ngay + "/" + thang + (mapNghiAll[nv.key] ? " (" + mapNghiAll[nv.key] + ")" : ""));
          if (lastRow >= 3) tempSheet.getRange(3, 4 + i, lastRow - 2, 1).setBackground("#d9d9d9");
        }
      });
      if (ghiChuNghi.length > 0) {
        tempSheet.getRange(2, 4).setValue("Ngày nghỉ: " + ghiChuNghi.join(", ")).setFontStyle("italic");
      }

      var kyRow = lastRow + 3;
      var cotKy1 = 3;
      var cotKy2 = Math.max(cotKy1 + 3, tongSoCot - 3);
      tempSheet.getRange(kyRow, cotKy1).setValue("BAN GIÁM HIỆU").setFontWeight("bold");
      tempSheet.getRange(kyRow, cotKy2).setValue("TỔ TRƯỞNG CSHS").setFontWeight("bold");
      tempSheet.getRange(kyRow + 4, cotKy1).setValue(mauQA ? "QA Ban Giám hiệu" : "Lê Thanh Tâm").setFontWeight("bold");
      tempSheet.getRange(kyRow + 4, cotKy2).setValue(mauQA ? "QA Tổ trưởng CSHS" : "Nguyễn Thị Xuân Đào").setFontWeight("bold");

      // QA chỉ tìm mẫu PCN giả trong chính workbook đã cấu hình.
      // Hệ thống đang vận hành vẫn dùng nguyên file mẫu PCN hiện tại.
      try {
        var sourceSS = mauQA ? ss : SpreadsheetApp.openById("1Vlm0tRvP1jEXaXcSvYN9bjTKHDuAcCwfoeEZX41wMA0");
        ["PCN_lop1", "PCN_1co2lop"].forEach(function(tenTab) {
          var src = sourceSS.getSheetByName(tenTab);
          if (src) {
            var copied = src.copyTo(tempExportSS);
            copied.setName(src.getName());
            copied.getRange("A7").setValue(tenThangHienThi);
          }
        });
      } catch (e) {
        Logger.log("Lỗi khi mở/copy file nguồn: " + e.toString());
      }

      SpreadsheetApp.flush();
      var xlsx = xuatSpreadsheetXlsx(tempId);
      return {
        success: true,
        base64: Utilities.base64Encode(xlsx.getBytes()),
        fileName: baseFileName + ".xlsx"
      };
    } finally {
      // Chỉ dọn chính file tạm đã tạo, sau khi đã lấy nội dung XLSX.
      DriveApp.getFileById(tempId).setTrashed(true);
    }
  });
}
