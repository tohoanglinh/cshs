/* ==========================================================================
   MODULE NHÂN SỰ (Prefix: ns)
   --------------------------------------------------------------------------
   CRUD động theo tiêu đề cột trên tab "DSGV" trong file Google Sheet năm học.
   ========================================================================== */

/** Lấy toàn bộ tiêu đề cột và danh sách nhân sự từ tab DSGV. */
function nsLayDanhSach(maNamHoc) {
  try {
    var ss = moFileNamHoc(maNamHoc);
    var sheet = ss.getSheetByName("DSGV");
    if (!sheet) {
      return { headers: [], data: [], loi: "Không tìm thấy tab 'DSGV' trong file năm học này." };
    }
    if (sheet.getLastRow() < 1) return { headers: [], data: [] };

    var allValues = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getDisplayValues();
    var headers = allValues[0];
    var data = [];

    for (var i = 1; i < allValues.length; i++) {
      if (allValues[i].join("").trim() !== "") {
        data.push({ rowNum: i + 1, values: allValues[i] });
      }
    }
    return { headers: headers, data: data };
  } catch (err) {
    return { headers: [], data: [], loi: err.toString() };
  }
}

/** Xác định các cột công thức bị khóa (STT, Mã nhân viên, Thâm niên). */
function nsLayCotKhoa_(headers) {
  return headers.map(function(h) {
    var t = boDauTiengVietGS(h);
    return t.includes("stt") || t.includes("ma nhan vien") || t.includes("tham nien");
  });
}

/** Xác minh snapshot của dòng, không phụ thuộc vào chỉ số sau khi người khác sửa/xóa.
 * So sánh tiêu đề và giá trị hiển thị, bỏ STT/thâm niên vốn có thể tự thay đổi.
 */
function nsKiemTraDong_(sheet, rowNum, snapshot) {
  if (rowNum < 2 || rowNum > sheet.getLastRow()) return false;
  if (!snapshot) return true; // tương thích client cũ
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  if (!Array.isArray(snapshot.headers) || !Array.isArray(snapshot.values) ||
      JSON.stringify(headers) !== JSON.stringify(snapshot.headers) ||
      snapshot.values.length !== headers.length) return false;
  var current = sheet.getRange(rowNum, 1, 1, headers.length).getDisplayValues()[0];
  return headers.every(function(h, i) {
    var title = boDauTiengVietGS(h);
    return title.includes("stt") || title.includes("tham nien") || String(current[i]) === String(snapshot.values[i]);
  });
}

/** Thêm mới hoặc cập nhật một nhân sự trên tab DSGV (bảo toàn cột công thức). */
function nsLuu(maNamHoc, rowValues, rowNum, snapshot) {
  return cshsWithWriteLock_(function() { try {
    if (!maNamHoc || !Array.isArray(rowValues) || rowValues.length === 0) {
      return { success: false, message: "Dữ liệu nhân sự không hợp lệ." };
    }
    var ss = moFileNamHoc(maNamHoc);
    var sheet = ss.getSheetByName("DSGV");
    if (!sheet) return { success: false, message: "Không tìm thấy tab DSGV!" };

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var isCotKhoa = nsLayCotKhoa_(headers);

    if (rowValues.length !== headers.length) return cshsFailure_("Cấu trúc danh sách đã thay đổi. Vui lòng tải lại.");
    if (rowNum !== null && rowNum !== undefined && rowNum !== "") {
      rowNum = Number(rowNum);
      if (!Number.isInteger(rowNum) || !nsKiemTraDong_(sheet, rowNum, snapshot)) {
        return cshsFailure_("Nhân sự hoặc cấu trúc bảng đã thay đổi. Vui lòng tải lại danh sách.");
      }
      for (var i = 0; i < rowValues.length; i++) {
        if (!isCotKhoa[i]) {
          sheet.getRange(rowNum, i + 1).setValue(rowValues[i]);
        }
      }
      return { success: true, message: "Cập nhật thành công!" };
    }

    sheet.appendRow(rowValues);
    var newRow = sheet.getLastRow();
    if (newRow > 2) {
      var numCols = rowValues.length;
      var sourceRange = sheet.getRange(newRow - 1, 1, 1, numCols);
      var targetRange = sheet.getRange(newRow, 1, 1, numCols);
      var formulas = sourceRange.getFormulas()[0];
      sourceRange.copyTo(targetRange);

      for (var j = 0; j < numCols; j++) {
        if (formulas[j] === "" && !isCotKhoa[j]) {
          targetRange.getCell(1, j + 1).setValue(rowValues[j]);
        }
      }
    }
    return { success: true, message: "Thêm mới thành công!" };
  } catch (err) {
    return { success: false, message: "Lỗi hệ thống: " + err.toString() };
  } });
}

/** Xóa một dòng nhân sự khỏi tab DSGV. */
function nsXoa(maNamHoc, rowNum, snapshot) {
  return cshsWithWriteLock_(function() { try {
    rowNum = Number(rowNum);
    if (!isFinite(rowNum) || rowNum <= 1 || Math.floor(rowNum) !== rowNum) {
      return { success: false, message: "Dòng nhân sự cần xóa không hợp lệ." };
    }
    var ss = moFileNamHoc(maNamHoc);
    var sheet = ss.getSheetByName("DSGV");
    if (sheet && nsKiemTraDong_(sheet, rowNum, snapshot)) {
      sheet.deleteRow(rowNum);
      return { success: true, message: "Xóa thành công!" };
    }
    return { success: false, message: "Nhân sự hoặc cấu trúc bảng đã thay đổi. Vui lòng tải lại danh sách." };
  } catch (err) {
    return { success: false, message: "Lỗi hệ thống: " + err.toString() };
  } });
}
