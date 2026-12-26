/* ==========================================================================
   KPI EXPORT: Xuất Excel theo mẫu cá nhân, theo khối, và bảng tổng hợp KPI_Final
   ========================================================================== */

var KPI_MAU_XUAT = {
  "Nhân viên": { fileId: "1lIyaZPxAjl4ovqJaPLFTd_HzJdLO5PHGpjC3zW801Yg", gid: 1568446399, dongA: 20, dongB: 32, dongLyDo: 25, nA: 5, nB: 8, capBac: true, oLop: "F7" },
  "Nhóm trưởng": { fileId: "1c7kBJBjvnk3tGM_LMhhHiXW1Rte2leyTyNW2cWK10SY", gid: 978979252, dongA: 20, dongB: 33, dongLyDo: 26, nA: 6, nB: 8, capBac: false, oLop: "F7" },
  "Tổ trưởng": { fileId: "1gbAi2QW15Z3seAKC0yf4xH46cfTYqRWexox-8txVH_I", gid: 1926847895, dongA: 20, dongB: 33, dongLyDo: 26, nA: 6, nB: 8, capBac: false }
};

var KPI_FINAL = { ten: "KPI_Final", oThang: "H4", dongDau: 7, cotTen: 3, cotDiem: 9 };

function kpiDonFileTam() {
  var n = 0;
  try {
    var it = DriveApp.searchFiles('title contains "tmp_KPI_" and trashed = false');
    while (it.hasNext()) {
      var f = it.next();
      if (Date.now() - f.getDateCreated().getTime() > 3600000) {
        f.setTrashed(true);
        n++;
      }
    }
  } catch (e) {}
  return n;
}

function kpiMapLopTheoTen(maNamHoc) {
  var map = {};
  var sh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.DSGV);
  var last = sh.getLastRow();
  if (last < 2) return map;
  var all = sh.getRange(1, 1, last, sh.getLastColumn()).getDisplayValues();
  var h = all[0];
  var cMa = kpiTimCot(h, "Mã nhân viên");
  var cLop = kpiTimCotTuyChon(h, "Lớp");
  if (cLop < 0) return map;
  all.slice(1).forEach(function(r) { map[String(r[cMa]).trim()] = String(r[cLop]).trim(); });
  return map;
}

/** Xuất xlsx mẫu cá nhân cho một nhân viên trong một kỳ. */
function kpiXuatMauNhanVien(maNV, kyDanhGia, maNamHoc) {
  try {
    requirePeriod_(maNamHoc, kyDanhGia);
    kpiDonFileTam();
    var nv = kpiDocNhanVienDayDu(maNamHoc, maNV);
    if (!nv) return { success: false, skip: true, message: "không có trong DSGV" };

    var cfg = KPI_MAU_XUAT[nv.chucVu];
    if (!cfg) return { success: false, message: "chưa có mẫu cho " + nv.chucVu };

    var nhomCfg = (KPI_CONFIG[nv.chucVu] || {}).nhomKPI || [];
    var soA = nhomCfg.filter(function(g) { return g.ma.charAt(0) === "A"; }).length;
    var soB = nhomCfg.filter(function(g) { return g.ma.charAt(0) === "B"; }).length;
    if (soA !== cfg.nA || soB !== cfg.nB) {
      return { success: false, message: "cấu hình nhóm (" + soA + " A, " + soB + " B) không khớp mẫu (" + cfg.nA + " A, " + cfg.nB + " B)" };
    }

    var sh = kpiLaySheet(maNamHoc, KPI_TONGHOP[nv.chucVu]);
    var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2) return { success: false, skip: true, message: "chưa có KPI" };

    var all = sh.getRange(1, 1, lastRow, lastCol).getValues();
    var h = all[0].map(String);
    var dataTH = all.slice(1);
    var idxRow = kpiTimDongTH(dataTH, h, kyDanhGia, maNV, nv.hoTen);
    if (idxRow < 0) return { success: false, skip: true, message: "chưa có KPI kỳ này" };

    var row = {};
    h.forEach(function(ten, j) { row[ten] = dataTH[idxRow][j]; });

    var copy = DriveApp.getFileById(cfg.fileId).makeCopy("tmp_KPI_" + nv.maNV + "_" + Date.now());
    try {
      var ss = SpreadsheetApp.openById(copy.getId());
      var tables = ss.getSheets();
      var mau = tables.filter(function(t) { return t.getSheetId() === cfg.gid; })[0] || tables[0];
      tables.forEach(function(t) { if (t.getSheetId() !== mau.getSheetId()) ss.deleteSheet(t); });

      var nhanTongA = String(mau.getRange(cfg.dongA + cfg.nA, 2).getDisplayValue());
      var nhanTongB = String(mau.getRange(cfg.dongB + cfg.nB, 2).getDisplayValue());
      if (nhanTongA.indexOf("TỔNG") < 0 || nhanTongB.indexOf("TỔNG") < 0) {
        throw new Error("vị trí dòng trong mẫu đã thay đổi, cần cập nhật KPI_MAU_XUAT");
      }

      mau.getRange("D6").setValue(nv.hoTen);
      if (nv.phongBan) mau.getRange("D7").setValue(nv.phongBan);
      if (nv.chucDanh) mau.getRange("I6").setValue(nv.chucDanh);
      if (cfg.capBac) mau.getRange("I7").setValue(nv.chucVu);
      if (cfg.oLop && nv.lop) mau.getRange(cfg.oLop).setValue(nv.lop);
      mau.getRange("I4").setValue(kyDanhGia.replace(/^Tháng\s*/, ""));

      h.forEach(function(ten) {
        var ma = /^A_KPI(\d+)$/.exec(ten);
        var mb = /^B_KPI(\d+)$/.exec(ten);
        var dong = ma ? cfg.dongA + parseInt(ma[1], 10) - 1 : (mb ? cfg.dongB + parseInt(mb[1], 10) - 1 : 0);
        if (dong) mau.getRange(dong, 14).setValue(Number(row[ten]) / 100);
      });

      mau.getRange(cfg.dongLyDo, 17).setValue(String(row.LyDo || ""));
      SpreadsheetApp.flush();

      var xlsx = xuatSpreadsheetXlsx(copy.getId());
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

/** Xuất sheet KPI_TH_NV của Nhân viên lọc theo khối trong kỳ. */
function kpiXuatKhoiNhanVien(khoi, kyDanhGia, maNamHoc) {
  try {
    requirePeriod_(maNamHoc, kyDanhGia);
    kpiDonFileTam();
    var srcSheet = kpiLaySheet(maNamHoc, KPI_TONGHOP["Nhân viên"]);
    var mapLop = kpiMapLopTheoTen(maNamHoc);

    var tmp = SpreadsheetApp.create("tmp_KPI_Khoi" + khoi + "_" + Date.now());
    var tmpId = tmp.getId();
    try {
      var copied = srcSheet.copyTo(tmp);
      copied.setName("KPI_TH_NV");
      tmp.getSheets().forEach(function(t) {
        if (t.getSheetId() !== copied.getSheetId()) tmp.deleteSheet(t);
      });

      var last = copied.getLastRow(), lastCol = copied.getLastColumn();
      if (last > 1) {
        var h = copied.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
        var cKy = h.indexOf("KyDanhGia"), cMa = h.indexOf("MaNV"), cLop = h.indexOf("Lớp");
        var data = copied.getRange(2, 1, last - 1, lastCol).getValues();
        var xoa = [];
        data.forEach(function(r, i) {
          var ma = String(r[cMa]).trim();
          var lop = mapLop[ma] || (cLop >= 0 ? String(r[cLop]).trim() : "");
          var khoiDong = (lop.match(/^\d+/) || [""])[0];
          if (!(kpiChuanKy(r[cKy]) === kyDanhGia && khoiDong === String(khoi))) xoa.push(i + 2);
        });
        for (var k = xoa.length - 1; k >= 0; ) {
          var end = xoa[k], start = end;
          k--;
          while (k >= 0 && xoa[k] === start - 1) { start = xoa[k]; k--; }
          copied.deleteRows(start, end - start + 1);
        }
      }
      SpreadsheetApp.flush();

      var xlsx = xuatSpreadsheetXlsx(tmpId);
      var so = kyDanhGia.match(/\d+/g) || [];
      var tenFile = "KPI_NhanVien_Khoi" + khoi + "_T" + (so[0] || "") + "-" + (so[1] || "") + ".xlsx";
      return { success: true, fileName: tenFile, base64: Utilities.base64Encode(xlsx.getBytes()) };
    } finally {
      DriveApp.getFileById(tmpId).setTrashed(true);
    }
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

/** Xuất bảng tổng hợp KPI_Final cho cả 3 chức vụ theo kỳ. */
function kpiXuatBangTongHop(kyDanhGia, maNamHoc) {
  try {
    requirePeriod_(maNamHoc, kyDanhGia);
    kpiDonFileTam();
    var mauSheet = moFileNamHoc(maNamHoc).getSheetByName(KPI_FINAL.ten);
    if (!mauSheet) return { success: false, message: "Thiếu tab '" + KPI_FINAL.ten + "' trong file năm học" };

    var diem = {}, hienThi = {}, trung = {};
    Object.keys(KPI_TONGHOP).forEach(function(cv) {
      var sh = kpiLaySheet(maNamHoc, KPI_TONGHOP[cv]);
      var last = sh.getLastRow(), lastCol = sh.getLastColumn();
      if (last < 2) return;
      var h = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
      var cKy = h.indexOf("KyDanhGia"), cTen = h.indexOf("HoTen"), cTong = h.indexOf("TongDiemKPI");
      if (cKy < 0 || cTen < 0 || cTong < 0) return;
      sh.getRange(2, 1, last - 1, lastCol).getValues().forEach(function(r) {
        if (kpiChuanKy(r[cKy]) !== kyDanhGia || r[cTong] === "" || isNaN(Number(r[cTong]))) return;
        var k = kpiChuanTen(r[cTen]);
        if (diem[k] !== undefined) trung[k] = String(r[cTen]);
        diem[k] = Number(r[cTong]);
        hienThi[k] = String(r[cTen]);
      });
    });

    var tmp = SpreadsheetApp.create("tmp_KPI_Final_" + Date.now());
    var tmpId = tmp.getId();
    try {
      var copied = mauSheet.copyTo(tmp);
      copied.setName(KPI_FINAL.ten);
      tmp.getSheets().forEach(function(t) { if (t.getSheetId() !== copied.getSheetId()) tmp.deleteSheet(t); });

      var so = kyDanhGia.match(/\d+/g) || [];
      copied.getRange(KPI_FINAL.oThang).setValue(new Date(Number(so[1]), Number(so[0]) - 1, 1));

      var lastRow = copied.getLastRow();
      var tenCot = copied.getRange(KPI_FINAL.dongDau, KPI_FINAL.cotTen, lastRow - KPI_FINAL.dongDau + 1, 1).getValues();
      var cuoiTen = -1;
      tenCot.forEach(function(r, i) { if (String(r[0]).trim() !== "") cuoiTen = i; });
      var soDong = cuoiTen + 1;
      var daDung = {}, coDiem = 0;

      if (soDong > 0) {
        var moi = [];
        for (var i = 0; i < soDong; i++) {
          var k = kpiChuanTen(tenCot[i][0]);
          if (k !== "" && diem[k] !== undefined) {
            moi.push([diem[k] / 100]);
            daDung[k] = true;
            coDiem++;
          } else {
            moi.push([""]);
          }
        }
        copied.getRange(KPI_FINAL.dongDau, KPI_FINAL.cotDiem, soDong, 1).setValues(moi);
      }
      SpreadsheetApp.flush();

      var xlsx = xuatSpreadsheetXlsx(tmpId);
      var khongThay = Object.keys(diem).filter(function(k) { return !daDung[k]; }).map(function(k) { return hienThi[k]; });
      return {
        success: true,
        fileName: "KPI_TongHop_T" + (so[0] || "") + "-" + (so[1] || "") + ".xlsx",
        base64: Utilities.base64Encode(xlsx.getBytes()),
        coDiem: coDiem,
        khongThayTrongMau: khongThay,
        trungTen: Object.keys(trung).map(function(k) { return trung[k]; })
      };
    } finally {
      DriveApp.getFileById(tmpId).setTrashed(true);
    }
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}
