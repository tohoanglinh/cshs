/* ==========================================================================
   MODULE TRỰC CỔNG (Prefix: tc)
   --------------------------------------------------------------------------
   Đọc DSGV để gợi ý tên và lưu phân công trực cổng trên tab "TrucCong".
   ========================================================================== */

/** Lấy danh sách giáo viên (từ DSGV) và toàn bộ lịch trực đã lưu. */
function tcLayDuLieu(tuNgayStr, maNamHoc) {
  try {
    var ss = moFileNamHoc(maNamHoc);

    var sheetGV = ss.getSheetByName("DSGV");
    var dsgv = [];
    if (sheetGV && sheetGV.getLastRow() >= 2) {
      var allGV = sheetGV.getRange(1, 1, sheetGV.getLastRow(), sheetGV.getLastColumn()).getDisplayValues();
      var colHoTen = timCotHoTen(allGV[0]);
      dsgv = allGV.slice(1).map(function(row) { return row[colHoTen]; }).filter(String);
    }

    var sheetTruc = ss.getSheetByName("TrucCong");
    var lichTruc = [];
    if (sheetTruc && sheetTruc.getLastRow() >= 2) {
      var data = sheetTruc.getRange(2, 1, sheetTruc.getLastRow() - 1, 6).getValues();
      lichTruc = data.map(function(row) {
        var d = new Date(row[1]);
        var ngayFormatted = isNaN(d.getTime()) ? "" : Utilities.formatDate(d, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd");
        return {
          thu: row[0],
          ngay: ngayFormatted,
          c1_p1: row[2] || "",
          c1_p2: row[3] || "",
          c2_p1: row[4] || "",
          c2_p2: row[5] || ""
        };
      });
    }

    return { dsgv: dsgv, lichTruc: lichTruc };
  } catch (err) {
    return { dsgv: [], lichTruc: [], loi: err.toString() };
  }
}

/** Lưu hoặc cập nhật lịch trực cổng theo từng ngày vào tab TrucCong. */
function tcLuuLich(data, maNamHoc) {
  return cshsWithWriteLock_(function() { try {
    if (!Array.isArray(data) || data.length === 0) return { success: false, message: "Lịch trực không có dữ liệu." };
    data.forEach(function(row) {
      if (!row || !/^\d{4}-\d{2}-\d{2}$/.test(String(row.ngay || ""))) {
        throw new Error("Ngày trực không hợp lệ.");
      }
    });
    var ss = moFileNamHoc(maNamHoc);
    var sheet = ss.getSheetByName("TrucCong");

    if (!sheet) {
      sheet = ss.insertSheet("TrucCong");
      sheet.appendRow(["Thứ", "Ngày", "Cổng 1 - Người 1", "Cổng 1 - Người 2", "Cổng 2 - Người 1", "Cổng 2 - Người 2"]);
      sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#e8eaf6");
    }

    var existingData = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues() : [];
    var tz = Session.getScriptTimeZone();

    data.forEach(function(row) {
      var foundIndex = -1;
      for (var i = 0; i < existingData.length; i++) {
        var sheetNgay = Utilities.formatDate(new Date(existingData[i][1]), tz, "yyyy-MM-dd");
        if (sheetNgay === row.ngay) {
          foundIndex = i + 2;
          break;
        }
      }

      var values = [row.thu, row.ngay, row.c1_p1, row.c1_p2, row.c2_p1, row.c2_p2];
      if (foundIndex !== -1) {
        sheet.getRange(foundIndex, 1, 1, 6).setValues([values]);
      } else {
        sheet.appendRow(values);
      }
    });

    return { success: true, message: "Lưu lịch trực thành công!" };
  } catch (err) {
    return { success: false, message: "Không thể lưu lịch trực: " + err.toString() };
  } });
}
