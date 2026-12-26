/* ==========================================================================
   CORE UTILS: Hàm dùng chung phía server (Apps Script)
   --------------------------------------------------------------------------
   - Định tuyến file Google Sheet theo năm học qua Script Properties (`CSHS_<mã>`)
   - Chuẩn hóa chuỗi tiếng Việt, ngày tháng, dò cột động trong DSGV
   - Lấy danh sách lớp và sắp xếp theo Khối -> Chữ cái -> Số
   - Quản lý sheet tạm & xuất file XLSX
   ========================================================================== */

function validYear_(code) {
  return typeof code === "string" && /^\d{4}$/.test(code) &&
    Number(code.slice(2)) === Number(code.slice(0, 2)) + 1;
}

function schoolYears_() {
  var props = PropertiesService.getScriptProperties().getProperties();
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  var years = Object.keys(props).filter(function(key) {
    return key.startsWith("CSHS_") && validYear_(key.slice(5)) && props[key].trim();
  }).sort().map(function(key) {
    var year = namHocKhoangNam(key.slice(5));
    year.start = year.namBatDau + "-09-01";
    year.end = year.namKetThuc + "-08-31";
    year.date = today < year.start ? year.start : today > year.end ? year.end : today;
    return year;
  });
  var selected = years.find(function(y) { return today <= y.end; }) || years[years.length - 1];
  if (selected) selected.selected = true;
  return years;
}

function requireDate_(code, date, end) {
  var y = namHocKhoangNam(code);
  if (end === undefined && arguments.length === 2) end = date;
  if (!parseNgayYYYYMMDD(date) || !parseNgayYYYYMMDD(end) || date > end ||
      date < y.namBatDau + "-09-01" || end > y.namKetThuc + "-08-31")
    throw new Error("Ngày không hợp lệ hoặc nằm ngoài năm học đã chọn.");
}

function sheetDate_(iso, ss) {
  return Utilities.parseDate(iso + " 12:00", ss.getSpreadsheetTimeZone(), "yyyy-MM-dd HH:mm");
}

function requireMonth_(code, month) {
  requireDate_(code, month + "-01");
}

/** Chạy một thao tác ghi trong script lock để tránh ghi đè khi có nhiều người dùng. */
function cshsWithWriteLock_(work) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return work();
  } finally {
    lock.releaseLock();
  }
}

function cshsSuccess_(message, extra) {
  var result = { success: true, message: message || "" };
  if (extra) Object.keys(extra).forEach(function(key) { result[key] = extra[key]; });
  return result;
}

function cshsFailure_(message, extra) {
  var result = { success: false, message: message || "Đã xảy ra lỗi." };
  if (extra) Object.keys(extra).forEach(function(key) { result[key] = extra[key]; });
  return result;
}

/** Mở file Google Sheet của năm học tương ứng từ Script Properties. */
function moFileNamHoc(maNamHoc) {
  var ma = maNamHoc;
  if (!validYear_(ma)) throw new Error("Mã năm học không hợp lệ.");
  var fileId = PropertiesService.getScriptProperties().getProperty("CSHS_" + ma);

  if (!fileId) {
    throw new Error(
      "Chưa cấu hình file cho năm học mã '" + ma + "'. " +
      "Vào Apps Script > Project Settings > Script Properties, thêm key 'CSHS_" + ma + "' " +
      "với giá trị là ID file Google Sheet của năm học đó."
    );
  }
  return SpreadsheetApp.openById(fileId);
}

/** Lấy một tab theo tên trong file năm học; báo lỗi rõ ràng nếu thiếu tab. */
function laySheetNamHoc(maNamHoc, tenTab) {
  var ss = moFileNamHoc(maNamHoc);
  var sheet = ss.getSheetByName(tenTab);
  if (!sheet) {
    throw new Error(
      "Không tìm thấy tab '" + tenTab + "' trong file năm học mã '" +
      maNamHoc + "'. Kiểm tra lại tên tab (phân biệt hoa/thường)."
    );
  }
  return sheet;
}

/** Tách mã năm học 4 số (vd "2627") thành năm bắt đầu và năm kết thúc. */
function namHocKhoangNam(maNamHoc) {
  var ma = maNamHoc;
  if (!validYear_(ma)) throw new Error("Mã năm học không hợp lệ.");
  return {
    ma: ma,
    namBatDau: 2000 + parseInt(ma.substring(0, 2), 10),
    namKetThuc: 2000 + parseInt(ma.substring(2, 4), 10)
  };
}

/** Danh sách 12 tháng của năm học (tháng 9..12 năm đầu, tháng 1..8 năm sau). */
function namHocDanhSachThang(maNamHoc) {
  var info = namHocKhoangNam(maNamHoc);
  var ds = [];
  for (var i = 0; i < 12; i++) {
    var thang = ((8 + i) % 12) + 1;
    var nam = thang >= 9 ? info.namBatDau : info.namKetThuc;
    ds.push({ thang: thang, nam: nam });
  }
  return ds;
}

/** Bỏ dấu tiếng Việt và chuyển chữ thường để so khớp tiêu đề/nhãn. */
function boDauTiengVietGS(str) {
  if (!str) return "";
  return str.toString()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d").replace(/Đ/g, "D")
    .toLowerCase();
}

/** Chuẩn hóa giá trị ngày (Date hoặc text) về chuỗi "yyyy-MM-dd". */
function layNgayDangYYYYMMDD(giaTri, ss) {
  if (!giaTri) return "";
  if (giaTri instanceof Date) {
    return Utilities.formatDate(giaTri, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd");
  }
  return giaTri.toString().trim();
}

/** Chuyển chuỗi "yyyy-MM-dd" thành Date tại 12:00 trưa để tránh lệch múi giờ. */
function parseNgayYYYYMMDD(ngayStr) {
  if (typeof ngayStr !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(ngayStr)) return null;
  var p = ngayStr.split("-").map(Number);
  var d = new Date(p[0], p[1] - 1, p[2], 12);
  return d.getFullYear() === p[0] && d.getMonth() + 1 === p[1] && d.getDate() === p[2] ? d : null;
}

/** Tìm chỉ số cột đầu tiên chứa một trong các từ khóa (0-based). */
function timCotTheoTen(headers, dsTuKhoa, macDinh) {
  for (var i = 0; i < headers.length; i++) {
    var h = (headers[i] || "").toString().trim().toLowerCase();
    for (var j = 0; j < dsTuKhoa.length; j++) {
      if (h.indexOf(dsTuKhoa[j]) !== -1) return i;
    }
  }
  return macDinh;
}

/** Tìm chỉ số cột "Họ tên" trong DSGV (mặc định 0 nếu không tìm thấy). */
function timCotHoTen(headers) {
  return timCotTheoTen(headers, ["họ tên", "họ và tên", "tên"], 0);
}

/** Tìm chỉ số cột "Bộ phận" trong DSGV (trả về -1 nếu không có). */
function timCotBoPhan(headers) {
  return timCotTheoTen(headers, ["bộ phận", "bo phan"], -1);
}

/** Lấy danh sách lớp duy nhất từ tab DSGV (tự tách các lớp nối bằng dấu "+"). */
function layDanhSachLop(maNamHoc) {
  try {
    var sheet = laySheetNamHoc(maNamHoc, "DSGV");
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return [];

    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var lopColIndex = -1;
    for (var i = 0; i < headers.length; i++) {
      var headerText = headers[i].toString().trim().toLowerCase();
      if (headerText === "lớp" || headerText === "lop") {
        lopColIndex = i + 1;
        break;
      }
    }
    if (lopColIndex === -1) return [];

    var data = sheet.getRange(2, lopColIndex, lastRow - 1, 1).getValues();
    var rawLopList = [];
    data.forEach(function(r) {
      var val = r[0] ? r[0].toString().trim() : "";
      if (!val) return;
      val.split("+").forEach(function(sub) {
        var cleanSub = sub.trim();
        if (cleanSub) rawLopList.push(cleanSub);
      });
    });

    var uniqueLop = Array.from(new Set(rawLopList));
    uniqueLop.sort(sapXepTenLop);
    return uniqueLop;
  } catch (error) {
    Logger.log("Lỗi đọc danh sách lớp: " + error.toString());
    return [];
  }
}

/** So sánh tên lớp dạng "<Khối><Chữ><Số>" (vd: 1A9 đứng trước 1A10). */
function sapXepTenLop(a, b) {
  var re = /^(\d+)\s*([A-Za-zÀ-ỹ]*)\s*(\d*)$/;
  var ma = re.exec((a || "").toString().trim());
  var mb = re.exec((b || "").toString().trim());

  if (ma && mb) {
    var khoiA = parseInt(ma[1], 10), khoiB = parseInt(mb[1], 10);
    if (khoiA !== khoiB) return khoiA - khoiB;

    var chuA = ma[2].toUpperCase(), chuB = mb[2].toUpperCase();
    if (chuA !== chuB) return chuA < chuB ? -1 : 1;

    var soA = ma[3] === "" ? 0 : parseInt(ma[3], 10);
    var soB = mb[3] === "" ? 0 : parseInt(mb[3], 10);
    return soA - soB;
  }

  if (ma && !mb) return -1;
  if (!ma && mb) return 1;
  return (a || "").toString().localeCompare((b || "").toString());
}

/** Xóa các sheet tạm cũ còn sót trong file năm học. */
function xoaTatCaSheetTam(maNamHoc) {
  var ss = moFileNamHoc(maNamHoc);
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sName = sheets[i].getName();
    if (
      sName.indexOf("TEMP_") === 0 ||
      sName.indexOf("TempExport") !== -1 ||
      (sName.indexOf("BaoCao_CSHS_") === 0 && sheets.length > 1)
    ) {
      try { ss.deleteSheet(sheets[i]); } catch (e) {}
    }
  }
}

/** Xóa một sheet tạm cụ thể sau khi tải xong file. */
function xoaSheetTam(sheetName, maNamHoc) {
  if (!sheetName) return;
  var ss = moFileNamHoc(maNamHoc);
  var targetSheet = ss.getSheetByName(sheetName);
  if (targetSheet && ss.getSheets().length > 1) {
    try { ss.deleteSheet(targetSheet); } catch (e) {}
  }
}

/** Tải nội dung file Google Spreadsheet thành Blob XLSX qua Drive/Sheets export. */
function xuatSpreadsheetXlsx(spreadsheetId) {
  var resp = UrlFetchApp.fetch("https://docs.google.com/spreadsheets/d/" + spreadsheetId + "/export?format=xlsx", {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    throw new Error("xuất xlsx lỗi " + resp.getResponseCode());
  }
  return resp.getBlob();
}
