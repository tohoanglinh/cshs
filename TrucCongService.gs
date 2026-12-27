/* ==========================================================================
   MODULE TRỰC CỔNG (Prefix: tc)
   --------------------------------------------------------------------------
   Đọc DSGV để gợi ý tên và lưu phân công trực cổng trên tab "TrucCong".
   ========================================================================== */

/** Khoảng hiển thị giống giao diện: tối đa 5 ngày, dừng thứ Sáu hoặc cuối năm học. */
function tcKhoangHienThi_(tuNgay, maNamHoc) {
  requireDate_(maNamHoc, tuNgay);
  var d = parseNgayYYYYMMDD(tuNgay);
  var namCuoi = namHocKhoangNam(maNamHoc).namKetThuc + "-08-31";
  var result = [];
  for (var i = 0; i < 5; i++) {
    var iso = d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
    if (iso > namCuoi) break;
    result.push(iso);
    if (d.getDay() === 5) break;
    d.setDate(d.getDate() + 1);
  }
  return result;
}

/** Lấy danh sách giáo viên và chỉ gửi những ngày lịch trực đang hiển thị. */
function tcLayDuLieu(tuNgayStr, maNamHoc) {
  try {
    var ngayCanLay = new Set(tcKhoangHienThi_(tuNgayStr, maNamHoc));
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
      data.forEach(function(row) {
        var ngayFormatted = layNgayDangYYYYMMDD(row[1], ss);
        if (!ngayCanLay.has(ngayFormatted)) return;
        lichTruc.push({
          thu: row[0],
          ngay: ngayFormatted,
          c1_p1: row[2] || "",
          c1_p2: row[3] || "",
          c2_p1: row[4] || "",
          c2_p2: row[5] || ""
        });
      });
    }

    return { dsgv: dsgv, lichTruc: lichTruc };
  } catch (err) {
    return { dsgv: [], lichTruc: [], loi: err.toString() };
  }
}

/** Lưu hoặc cập nhật lịch trực cổng theo từng ngày vào tab TrucCong. */
function tcLuuLich(data, maNamHoc, lichGoc) {
  return cshsWithWriteLock_(function() { try {
    if (!Array.isArray(data) || data.length === 0) return { success: false, message: "Lịch trực không có dữ liệu." };
    data.forEach(function(row) {
      requireDate_(maNamHoc, row.ngay);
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


    // Lập chỉ mục một lần. Giữ hành vi chọn dòng đầu tiên nếu dữ liệu cũ trùng ngày.
    var byDay = Object.create(null);
    existingData.forEach(function(r, i) {
      var date = layNgayDangYYYYMMDD(r[1], ss);
      if (!byDay[date]) byDay[date] = { index: i + 2, fields: r.slice(2, 6).map(function(v) { return String(v || ""); }) };
    });
    // Từ chối ghi đè thay đổi của phiên khác; bản cũ chưa gửi snapshot vẫn tương thích.
    if (Array.isArray(lichGoc)) {
      var oldByDay = Object.create(null);
      lichGoc.forEach(function(r) {
        if (!oldByDay[r.ngay]) oldByDay[r.ngay] = [r.c1_p1, r.c1_p2, r.c2_p1, r.c2_p2].map(function(v) { return String(v || ""); });
      });
      for (var i = 0; i < data.length; i++) {
        var date = data[i].ngay;
        var latest = byDay[date] ? byDay[date].fields : ["", "", "", ""];
        var old = oldByDay[date] || ["", "", "", ""];
        if (latest.some(function(v, j) { return v !== old[j]; })) {
          return cshsFailure_("Lịch trực đã thay đổi ở một phiên khác. Vui lòng tải lại tuần và kiểm tra trước khi lưu.");
        }
      }
    }

    data.forEach(function(row) {
      var foundIndex = byDay[row.ngay] ? byDay[row.ngay].index : -1;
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
