/* ==========================================================================
   MODULE BÁO CÁO CSHS (Prefix: bc)
   --------------------------------------------------------------------------
   Đọc/ghi trên tab "BaoCao" và "DanhMucLoi" trong file Google Sheet năm học.
   ========================================================================== */

function bcTaoKhoangNgayLoc_(filter) {
  requireDate_(filter.maNamHoc, filter.tuNgay, filter.denNgay);
  return { tuNgay: parseNgayYYYYMMDD(filter.tuNgay), denNgay: parseNgayYYYYMMDD(filter.denNgay) };
}

/** Lưu báo cáo CSHS mới (10 cột) vào tab BaoCao. */
function bcLuuBaoCao(data) {
  return cshsWithWriteLock_(function() { try {
    if (!data || !data.maNamHoc || !data.lop || !data.ngay) {
      return cshsFailure_("Thiếu năm học, ngày hoặc lớp.");
    }
    requireDate_(data.maNamHoc, data.ngay);
    var ngayKiemTra = parseNgayYYYYMMDD(data.ngay);
    if (!ngayKiemTra || isNaN(ngayKiemTra.getTime())) {
      return cshsFailure_("Ngày báo cáo không hợp lệ.");
    }

    var sheet = laySheetNamHoc(data.maNamHoc, "BaoCao");

    function gopNoiDung(arrChips, ghiChu) {
      var parts = [];
      if (Array.isArray(arrChips) && arrChips.length > 0) parts.push(arrChips.join(", "));
      if (ghiChu && ghiChu.trim() !== "") parts.push(ghiChu.trim());
      return parts.join(" - ");
    }

    var ngayLuu = "";
    if (data.ngay) {
      var dateObj = parseNgayYYYYMMDD(data.ngay);
      ngayLuu = dateObj
        ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "yyyy-MM-dd")
        : data.ngay;
    }

    var rowData = [
      new Date(),
      ngayLuu,
      data.lop || "",
      gopNoiDung(data.viPhamGioAn, data.ghichuGioAn),
      gopNoiDung(data.viPhamGioNgu, data.ghichuGioNgu),
      gopNoiDung(data.viPhamBaoCom, data.ghichuBaoCom),
      data.ghichuPhoiHop || "",
      gopNoiDung(data.viPhamVeSinh, data.ghichuVeSinh),
      gopNoiDung(data.viPhamBanThan, data.ghichuBanThan),
      gopNoiDung(data.viPhamVanHoa, data.ghichuVanHoa)
    ];

    sheet.appendRow(rowData);

    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1, 1, rowData.length).setBorder(
      true, true, true, true, true, true,
      "#000000",
      SpreadsheetApp.BorderStyle.SOLID
    );

    return cshsSuccess_("Gửi báo cáo thành công!");
  } catch (error) {
    return cshsFailure_("Không thể lưu báo cáo: " + error.toString());
  } });
}

/** Tra cứu danh sách báo cáo CSHS theo bộ lọc ngày/lớp (mới nhất trước). */
function bcLayDanhSach(filter) {
  try {
    var sheet = laySheetNamHoc(filter.maNamHoc, "BaoCao");
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    var ss = sheet.getParent();
    var khoang = bcTaoKhoangNgayLoc_(filter);
    var lopFilter = filter.lop ? filter.lop.toString().trim() : "";
    var result = [];
    function escapeHtml_(value) {
      return String(value == null ? "" : value).replace(/[&<>"']/g, function(ch) {
        return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch];
      });
    }

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[1]) continue;

      var ngayBC = parseNgayYYYYMMDD(layNgayDangYYYYMMDD(row[1], ss));
      if (!ngayBC) continue;
      var matchTu = !khoang.tuNgay || ngayBC >= khoang.tuNgay;
      var matchDen = !khoang.denNgay || ngayBC <= khoang.denNgay;

      var lopInSheet = row[2] ? row[2].toString().trim() : "";
      var matchLop = !filter.lop || filter.lop === "Tất cả lớp" || lopInSheet === lopFilter;
      if (!matchTu || !matchDen || !matchLop) continue;

      var chiTietHTML = [];
      var chiTietText = [];
      var muc = [
        ["Quản lý giờ ăn", row[3]],
        ["Quản lý giờ ngủ", row[4]],
        ["Báo cơm & trang trí", row[5]],
        ["Công tác phối hợp", row[6]],
        ["Công tác vệ sinh", row[7]],
        ["Phát triển bản thân", row[8]],
        ["Văn hóa tổ chức", row[9]]
      ];
      muc.forEach(function(item) {
        if (item[1] && item[1].toString().trim() !== "") {
          chiTietHTML.push("<b>" + escapeHtml_(item[0]) + ":</b> " + escapeHtml_(item[1]));
          chiTietText.push("• " + item[0] + ": " + item[1]);
        }
      });

      var ngayFormatted = Utilities.formatDate(ngayBC, Session.getScriptTimeZone(), "dd/MM/yyyy");
      result.push({
        rowIndex: i + 1,
        rowSnapshot: bcRowSnapshot_(row),
        ngay: ngayFormatted,
        lop: row[2],
        noiDung: chiTietHTML.join("<br>") || "Không có vi phạm/ghi chú",
        rawTextZalo: "📌 BÁO CÁO CSHS - LỚP " + row[2] + " (" + ngayFormatted + ")\n" + (chiTietText.join("\n") || "Không có vi phạm.")
      });
    }

    return result.reverse();
  } catch (error) {
    throw new Error("Không thể tải báo cáo: " + error.message);
  }
}

function bcRowSnapshot_(row) {
  return JSON.stringify(Array.from({length: 10}, function(_, i) { return row[i] == null ? '' : row[i]; }));
}

/** Thống kê top 5 lỗi, top 5 lớp nhắc nhở nhiều nhất và ít nhất (gồm lớp 0 lần). */
function bcLayThongKe(filter) {
  try {
    var sheet = laySheetNamHoc(filter && filter.maNamHoc, "BaoCao");
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { topLoi: [], topLop: [], topLopItNhat: [] };

    var loiCount = {};
    var lopCount = {};
    layDanhSachLop(filter && filter.maNamHoc).forEach(function(l) {
      if (l && l !== "Tất cả lớp") lopCount[l] = 0;
    });

    var ss = sheet.getParent();
    var khoang = bcTaoKhoangNgayLoc_(filter);
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[1]) continue;

      var ngayBC = parseNgayYYYYMMDD(layNgayDangYYYYMMDD(row[1], ss));
      if (!ngayBC) continue;
      if ((khoang.tuNgay && ngayBC < khoang.tuNgay) || (khoang.denNgay && ngayBC > khoang.denNgay)) continue;

      var lop = row[2] ? row[2].toString().trim() : "";
      if (lop) lopCount[lop] = (lopCount[lop] || 0) + 1;

      [3, 4, 5, 7, 8, 9].forEach(function(colIdx) {
        var str = row[colIdx];
        if (!str) return;
        str.toString().split("-")[0].split(",").forEach(function(item) {
          var key = item.trim();
          if (key) loiCount[key] = (loiCount[key] || 0) + 1;
        });
      });
    }

    function topDesc(obj) {
      return Object.keys(obj)
        .map(function(k) { return { name: k, count: obj[k] }; })
        .filter(function(item) { return item.count > 0; })
        .sort(function(a, b) { return b.count - a.count; })
        .slice(0, 5);
    }

    function topAsc(obj) {
      return Object.keys(obj)
        .map(function(k) { return { name: k, count: obj[k] }; })
        .sort(function(a, b) { return a.count - b.count; })
        .slice(0, 5);
    }

    return {
      topLoi: topDesc(loiCount),
      topLop: topDesc(lopCount),
      topLopItNhat: topAsc(lopCount)
    };
  } catch (e) {
    return { topLoi: [], topLop: [], topLopItNhat: [], loi: e.message || e.toString() };
  }
}

/** Xóa 1 dòng báo cáo theo rowIndex. */
function bcXoaMot(rowIndex, maNamHoc, rowSnapshot) {
  return cshsWithWriteLock_(function() { try {
    rowIndex = Number(rowIndex);
    if (!isFinite(rowIndex) || rowIndex < 2 || Math.floor(rowIndex) !== rowIndex) {
      return cshsFailure_("Dòng báo cáo không hợp lệ.");
    }
    var sheet = laySheetNamHoc(maNamHoc, "BaoCao");
    if (rowIndex > sheet.getLastRow()) return cshsFailure_("Không tìm thấy báo cáo cần xóa.");
    if (rowSnapshot !== undefined && bcRowSnapshot_(sheet.getRange(rowIndex, 1, 1, 10).getValues()[0]) !== rowSnapshot) {
      return cshsFailure_("Báo cáo đã thay đổi. Vui lòng tải lại danh sách trước khi xóa.");
    }
    sheet.deleteRow(rowIndex);
    return cshsSuccess_("Đã xóa báo cáo thành công!");
  } catch (error) {
    return cshsFailure_("Không thể xóa báo cáo: " + error.toString());
  } });
}

/** Xóa hàng loạt báo cáo khớp bộ lọc hiện tại. */
function bcXoaTheoBoLoc(filter, expected) {
  return cshsWithWriteLock_(function() { try {
    bcTaoKhoangNgayLoc_(filter);
    var sheet = laySheetNamHoc(filter.maNamHoc, "BaoCao");
    var list = bcLayDanhSach(filter);
    if (list.length === 0) return cshsFailure_("Không có báo cáo nào để xóa.");
    if (Array.isArray(expected) && JSON.stringify(list.map(function(r){return r.rowSnapshot;})) !== JSON.stringify(expected)) {
      return cshsFailure_("Danh sách báo cáo đã thay đổi. Vui lòng tải lại trước khi xóa.");
    }
    list.sort(function(a, b) { return b.rowIndex - a.rowIndex; });
    list.forEach(function(item) { sheet.deleteRow(item.rowIndex); });
    return cshsSuccess_("Đã xóa " + list.length + " báo cáo!");
  } catch (error) {
    return cshsFailure_("Không thể xóa báo cáo: " + error.toString());
  } });
}

/** Đọc danh mục lỗi dạng thẻ chọn nhanh từ tab DanhMucLoi. */
function bcLayDanhMucLoi(maNamHoc) {
  try {
    var sheet = laySheetNamHoc(maNamHoc, "DanhMucLoi");
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return {};

    var keyMapping = ["viPhamGioAn", "viPhamGioNgu", "viPhamBaoCom", "viPhamVeSinh", "viPhamBanThan", "viPhamVanHoa"];
    var result = {};
    keyMapping.forEach(function(k) { result[k] = []; });

    for (var col = 0; col < keyMapping.length; col++) {
      var key = keyMapping[col];
      for (var row = 1; row < data.length; row++) {
        var val = data[row][col];
        if (val && val.toString().trim() !== "") result[key].push(val.toString().trim());
      }
    }
    return result;
  } catch (e) {
    return {};
  }
}

/** Xuất báo cáo CSHS ra sheet tạm rồi trả về link tải Excel/PDF. */
function bcXuatFile(filter, dinhDang) {
  return cshsWithWriteLock_(function() {
  bcTaoKhoangNgayLoc_(filter);
  var ss = moFileNamHoc(filter.maNamHoc);
  var sheet = ss.getSheetByName("BaoCao");
  var dataFull = sheet.getDataRange().getValues();
  var dsBaoCao = bcLayDanhSach(filter);

  xoaTatCaSheetTam(filter.maNamHoc);

  var lopTen = (filter && filter.lop) ? filter.lop : "Tất cả lớp";
  var tz = Session.getScriptTimeZone();
  var tuNgayStr = filter.tuNgay ? Utilities.formatDate(parseNgayYYYYMMDD(filter.tuNgay), tz, "d.M.yyyy") : "";
  var denNgayStr = filter.denNgay ? Utilities.formatDate(parseNgayYYYYMMDD(filter.denNgay), tz, "d.M.yyyy") : "";

  var rangeDateStr = "";
  if (tuNgayStr && denNgayStr) rangeDateStr = "_" + tuNgayStr + "-" + denNgayStr;
  else if (tuNgayStr) rangeDateStr = "_" + tuNgayStr;

  var baseFileName = "BaoCao_" + lopTen + rangeDateStr;
  var tempSheetName = baseFileName;
  var tempSheet = ss.insertSheet(tempSheetName);

  tempSheet.getRange("A1:I1").merge()
    .setValue("BÁO CÁO CHĂM SÓC HỌC SINH")
    .setFontWeight("bold")
    .setFontSize(16)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

  var tuNgayTxt = filter.tuNgay ? Utilities.formatDate(parseNgayYYYYMMDD(filter.tuNgay), tz, "dd/MM/yyyy") : "...";
  var denNgayTxt = filter.denNgay ? Utilities.formatDate(parseNgayYYYYMMDD(filter.denNgay), tz, "dd/MM/yyyy") : "...";

  tempSheet.getRange("C2").setValue("Tổ trưởng: Nguyễn Thị Xuân Đào").setFontWeight("bold");
  tempSheet.getRange("D2").setValue("Từ ngày:").setHorizontalAlignment("right");
  tempSheet.getRange("E2").setValue(tuNgayTxt).setHorizontalAlignment("center");
  tempSheet.getRange("F2").setValue("Đến ngày:").setHorizontalAlignment("right");
  tempSheet.getRange("G2").setValue(denNgayTxt).setHorizontalAlignment("center");

  var headers = [
    "Ngày", "Lớp", "Quản lý giờ ăn",
    "Quản lý giờ ngủ", "Báo cơm & trang trí", "Công tác phối hợp",
    "Công tác vệ sinh", "Phát triển bản thân", "Văn hóa tổ chức"
  ];
  tempSheet.getRange(3, 1, 1, 9).setValues([headers]);

  var listReversed = dsBaoCao.slice().reverse();
  for (var k = 0; k < listReversed.length; k++) {
    var rIndex = listReversed[k].rowIndex - 1;
    if (dataFull[rIndex]) {
      var rowContent = dataFull[rIndex].slice(1, 10);
      if (rowContent[0] instanceof Date) {
        rowContent[0] = Utilities.formatDate(rowContent[0], ss.getSpreadsheetTimeZone(), "dd/MM/yyyy");
      }
      tempSheet.appendRow(rowContent);
    }
  }

  var lastRow = tempSheet.getLastRow();
  if (lastRow >= 3) {
    var rangeTable = tempSheet.getRange(3, 1, lastRow - 2, 9);
    var headerRange = tempSheet.getRange(3, 1, 1, 9);
    rangeTable.setBorder(true, true, true, true, true, true);
    rangeTable.setWrap(true);
    rangeTable.setVerticalAlignment("middle");
    headerRange.setFontWeight("bold").setBackground("#e8f5e9").setHorizontalAlignment("center");

    var columnWidths = [100, 60, 240, 240, 240, 240, 240, 240, 240];
    for (var col = 1; col <= 9; col++) {
      tempSheet.setColumnWidth(col, columnWidths[col - 1]);
    }
    if (lastRow > 3) {
      tempSheet.getRange(4, 1, lastRow - 3, 2).setHorizontalAlignment("center");
    }
    tempSheet.setRowHeight(1, 40);
    tempSheet.setRowHeight(2, 25);
    tempSheet.setRowHeight(3, 28);
  }

  SpreadsheetApp.flush();

  var ssId = ss.getId();
  var sheetId = tempSheet.getSheetId();
  var exportUrl = dinhDang === "pdf"
    ? "https://docs.google.com/spreadsheets/d/" + ssId + "/export?format=pdf&gid=" + sheetId + "&size=A4&portrait=false&fitw=true&gridlines=true"
    : "https://docs.google.com/spreadsheets/d/" + ssId + "/export?format=xlsx&gid=" + sheetId;

  return {
    success: true,
    downloadUrl: exportUrl,
    tempSheetName: tempSheetName,
    fileName: baseFileName + (dinhDang === "pdf" ? ".pdf" : ".xlsx"),
    maNamHoc: filter.maNamHoc
  };
  });
}
