/* ==========================================================================
   MODULE KPI SERVICE (Prefix: kpi)
   --------------------------------------------------------------------------
   - Khởi tạo sheet KPI_Logs & KPI_TH_NV / KPI_TH_NT / KPI_TH_TT
   - Tra cứu nhân viên từ DSGV, đọc/lưu đánh giá theo kỳ, tính lại & thống kê
   ========================================================================== */

var KPI_TEN_SHEET = { DSGV: "DSGV", LOG: "KPI_Logs" };

var KPI_TONGHOP = {
  "Nhân viên": "KPI_TH_NV",
  "Nhóm trưởng": "KPI_TH_NT",
  "Tổ trưởng": "KPI_TH_TT"
};

var KPI_COT_LOG = ["ID", "KyDanhGia", "MaNV", "HoTen", "ChucVu", "NhomKPI", "PhanLoai", "NoiDung", "SoLuong", "DiemDonVi", "ThanhTienDiem", "GhiChu", "ThoiGianCapNhat"];
var KPI_COT_TH_DAU = ["KyDanhGia", "Lớp", "HoTen", "ChucVu"];
var KPI_COT_TH_CUOI = ["TongDiemKPI", "LyDo", "MaNV"];
var KPI_TZ = Session.getScriptTimeZone();

/** Tạo tab KPI_Logs và 3 tab tổng hợp nếu chưa có (chạy 1 lần cho mỗi năm học). */
function kpiSetupSheets(maNamHoc) {
  if (maNamHoc === undefined) maNamHoc = schoolYears_().find(function(y) { return y.selected; }).ma;
  var ss = moFileNamHoc(maNamHoc);
  kpiTaoSheet(ss, KPI_TEN_SHEET.LOG, KPI_COT_LOG);
  Object.keys(KPI_TONGHOP).forEach(function(cv) { kpiTaoTongHop(ss, cv); });
  return "Đã kiểm tra/tạo sheet KPI cho năm học " + maNamHoc;
}

function kpiTaoSheet(ss, ten, cot) {
  var sh = ss.getSheetByName(ten) || ss.insertSheet(ten);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cot.length).setValues([cot]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function kpiHeaderTongHop(chucVu) {
  var nhom = ((KPI_CONFIG[chucVu] || {}).nhomKPI || []).map(function(g) { return g.ma; });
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
  if (!sh) throw new Error("Thiếu sheet '" + ten + "'. Hãy chạy kpiSetupSheets() trước.");
  return sh;
}

function kpiChuanKy(v) {
  if (Object.prototype.toString.call(v) === "[object Date]") {
    return "Tháng " + Number(Utilities.formatDate(v, KPI_TZ, "M")) + "/" + Utilities.formatDate(v, KPI_TZ, "yyyy");
  }
  return String(v).trim();
}

function kpiChuanTen(s) {
  return String(s).replace(/\s+/g, " ").trim().toLowerCase();
}

function kpiTimCotTuyChon(headers, ten) {
  var can = boDauTiengVietGS(ten);
  for (var i = 0; i < headers.length; i++) {
    if (boDauTiengVietGS(headers[i]).trim() === can) return i;
  }
  return -1;
}

function kpiTimCot(headers, ten) {
  var idx = kpiTimCotTuyChon(headers, ten);
  if (idx < 0) throw new Error("Không tìm thấy cột '" + ten + "' trong tab DSGV.");
  return idx;
}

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
  all.slice(1).forEach(function(r) {
    var maNV = String(r[cMaNV]).trim();
    if (maNV === "") return;
    nv.push({ maNV: maNV, hoTen: String(r[cHoTen]).trim(), chucVu: String(r[cChucVu]).trim() });
  });
  return nv;
}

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

function requirePeriod_(year, period) {
  if (!kpiDanhSachKy(year).includes(period)) throw new Error("Kỳ ngoài năm học đã chọn.");
}

function kpiDanhSachKy(maNamHoc) {
  return namHocDanhSachThang(maNamHoc).map(function(m) {
    return "Tháng " + m.thang + "/" + m.nam;
  });
}

/** Dữ liệu khởi tạo cho trang KPI: danh sách nhân viên, kỳ, cấu hình & hệ số. */
function kpiKhoiTaoDuLieu(maNamHoc) {
  try {
    return {
      success: true,
      nhanVien: kpiDocDSGV(maNamHoc),
      kyList: kpiDanhSachKy(maNamHoc),
      config: KPI_CONFIG,
      settings: {
        diemGiai: KPI_DIEM_GIAI,
        heSoA: KPI_HE_SO_A,
        heSoB: KPI_HE_SO_B
      }
    };
  } catch (e) {
    return { success: false, message: "Lỗi: " + e.toString() };
  }
}

/** Đọc lại các dòng lỗi/thưởng đã lưu của 1 nhân viên trong 1 kỳ. */
function kpiLayTheoKy(maNV, kyDanhGia, maNamHoc) {
  try {
    requirePeriod_(maNamHoc, kyDanhGia);
    var sh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.LOG);
    var items = [];
    var last = sh.getLastRow();
    if (last > 1) {
      sh.getRange(2, 1, last - 1, KPI_COT_LOG.length).getValues().forEach(function(r) {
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

function kpiTongHopLyDo(items) {
  var dem = {}, thuTu = [];
  (items || []).forEach(function(it) {
    var nd = String(it.noiDung).trim();
    if (!nd) return;
    if (!dem[nd]) { dem[nd] = 0; thuTu.push(nd); }
    dem[nd] += Number(it.soLuong) || 0;
  });
  return thuTu.map(function(nd) { return dem[nd] > 1 ? nd + " x" + dem[nd] : nd; }).join(", ");
}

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

function kpiSapXepCotTongHop(sh) {
  var lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  if (lastRow < 1 || lastCol < 1) return;
  var all = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var thuTu = all[0].map(function(ten, i) { return { i: i, k: kpiKhoaCot(ten, i) }; })
    .sort(function(a, b) { return a.k - b.k || a.i - b.i; });
  var doi = thuTu.map(function(c) { return c.i; });
  if (doi.every(function(v, j) { return v === j; })) return;
  var moi = all.map(function(r) { return doi.map(function(i) { return r[i]; }); });
  sh.getRange(1, 1, moi.length, lastCol).setValues(moi);
}

function kpiDamBaoCotLop(sh) {
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  if (h.indexOf("Lớp") >= 0) return;
  sh.insertColumnAfter(h.indexOf("KyDanhGia") + 1);
  sh.getRange(1, h.indexOf("KyDanhGia") + 2).setValue("Lớp").setFontWeight("bold");
}

function kpiDamBaoCotCuoi(sh, ten) {
  var lastCol = sh.getLastColumn();
  var h = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  if (h.indexOf(ten) >= 0) return;
  sh.getRange(1, lastCol + 1).setValue(ten).setFontWeight("bold");
}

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

/** Thống kê số người xếp loại A/B/C/D/E theo khoảng kỳ [tuKy, denKy]. */
function kpiThongKe(tuKy, denKy, maNamHoc) {
  try {
    var dsKy = kpiDanhSachKy(maNamHoc);
    var a = dsKy.indexOf(tuKy), b = dsKy.indexOf(denKy);
    if (a < 0 || b < 0) return { success: false, message: "Kỳ không hợp lệ" };
    if (a > b) { var t = a; a = b; b = t; }
    var kyChon = dsKy.slice(a, b + 1);

    var theo = {};
    kyChon.forEach(function(k) { theo[k] = { ky: k, A: 0, B: 0, C: 0, D: 0, E: 0, tong: 0 }; });

    Object.keys(KPI_TONGHOP).forEach(function(cv) {
      var sh = kpiLaySheet(maNamHoc, KPI_TONGHOP[cv]);
      var last = sh.getLastRow(), lastCol = sh.getLastColumn();
      if (last < 2) return;
      var h = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
      var cKy = h.indexOf("KyDanhGia"), cTong = h.indexOf("TongDiemKPI");
      if (cKy < 0 || cTong < 0) return;
      sh.getRange(2, 1, last - 1, lastCol).getValues().forEach(function(r) {
        var ky = kpiChuanKy(r[cKy]);
        if (!theo[ky] || r[cTong] === "") return;
        var diem = Number(r[cTong]);
        if (isNaN(diem)) return;
        theo[ky][kpiXepLoai(diem)]++;
        theo[ky].tong++;
      });
    });

    var tong = { ky: "Tổng", A: 0, B: 0, C: 0, D: 0, E: 0, tong: 0 };
    var chiTiet = kyChon.map(function(k) {
      var o = theo[k];
      ["A", "B", "C", "D", "E", "tong"].forEach(function(x) { tong[x] += o[x]; });
      return o;
    });
    return { success: true, chiTiet: chiTiet, tong: tong };
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

/** Tính lại toàn bộ điểm của 1 kỳ từ KPI_Logs theo cấu hình hiện tại. */
function kpiTinhLai(ky, maNamHoc) {
  try {
    requirePeriod_(maNamHoc, ky);
    var logSh = kpiLaySheet(maNamHoc, KPI_TEN_SHEET.LOG);
    var last = logSh.getLastRow();
    var logs = last > 1 ? logSh.getRange(2, 1, last - 1, KPI_COT_LOG.length).getValues() : [];
    var theo = {};
    logs.forEach(function(r) {
      if (kpiChuanKy(r[1]) !== ky) return;
      var ma = String(r[2]);
      if (!theo[ma]) theo[ma] = { hoTen: String(r[3]), chucVu: String(r[4]), items: [] };
      theo[ma].items.push({
        nhomKPI: String(r[5]), phanLoai: String(r[6]), noiDung: String(r[7]),
        soLuong: Number(r[8]), diemDonVi: Number(r[9]), ghiChu: String(r[11] || "")
      });
    });

    var ok = 0, loi = [];
    Object.keys(theo).forEach(function(ma) {
      var nv = theo[ma];
      var nhomCfg = (KPI_CONFIG[nv.chucVu] || {}).nhomKPI || [];
      nv.items.forEach(function(it) {
        var g = nhomCfg.filter(function(x) { return x.ma === it.nhomKPI; })[0];
        var mau = g ? g.danhMucLoi.filter(function(d) { return d.noiDung === it.noiDung; })[0] : null;
        if (mau && it.phanLoai === "-") it.diemDonVi = mau.diemDonVi;
      });
      var r = kpiLuuDuLieu({
        maNamHoc: maNamHoc, kyDanhGia: ky, maNV: ma, hoTen: nv.hoTen,
        chucVu: nv.chucVu, items: nv.items, diemNhom: {}, tongDiem: 0
      });
      if (r.success) ok++;
      else loi.push(nv.hoTen + ": " + r.message);
    });
    return { success: true, message: "Đã tính lại " + ok + " người" + (loi.length ? ". Lỗi: " + loi.join("; ") : "") };
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  }
}

/** Lưu KPI của 1 nhân viên trong 1 kỳ (ghi đè log và upsert tab tổng hợp). */
function kpiLuuDuLieu(p) {
  var lock = LockService.getScriptLock();
  try {
    requirePeriod_(p.maNamHoc, p.kyDanhGia);
    lock.waitLock(15000);

    var cfg = (KPI_CONFIG[p.chucVu] || {}).nhomKPI || [];
    var hopLe = { THUONG: true };
    cfg.forEach(function(g) { hopLe[g.ma] = true; });

    var now = Utilities.formatDate(new Date(), KPI_TZ, "yyyy-MM-dd HH:mm:ss");
    var dong = [];
    (p.items || []).forEach(function(it) {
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

    Object.keys(p.diemNhom || {}).forEach(function(ma) {
      if (!hopLe[ma]) throw new Error("Nhóm không thuộc chức vụ: " + ma);
      if (!isFinite(Number(p.diemNhom[ma]))) throw new Error("Điểm nhóm " + ma + " không hợp lệ");
    });
    var loiRangBuoc = kpiKiemTraRangBuoc(p.chucVu, p.items || []);
    if (loiRangBuoc) throw new Error(loiRangBuoc);

    var shLog = kpiLaySheet(p.maNamHoc, KPI_TEN_SHEET.LOG);
    var lastLog = shLog.getLastRow();
    if (lastLog > 1) {
      var tatCa = shLog.getRange(2, 1, lastLog - 1, KPI_COT_LOG.length).getValues();
      var giuLai = tatCa.filter(function(r) {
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
      shLog.getRange(dauLog, 2, dong.length, 1).setNumberFormat("@");
      shLog.getRange(dauLog, 1, dong.length, KPI_COT_LOG.length).setValues(dong);
    }

    var shTH = kpiLaySheet(p.maNamHoc, KPI_TONGHOP[p.chucVu]);
    var kqSv = kpiTinhDiemServer(p.chucVu, p.items || []);
    Object.keys(kqSv.diemNhom).forEach(function(ma) { kpiDamBaoCot(shTH, ma); });

    kpiDamBaoCotLop(shTH);
    kpiDamBaoCotCuoi(shTH, "LyDo");
    kpiDamBaoCotCuoi(shTH, "MaNV");
    kpiSapXepCotTongHop(shTH);

    var lastCol = shTH.getLastColumn();
    var h = shTH.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    var nvInfo = kpiDocNhanVienDayDu(p.maNamHoc, p.maNV);
    if (!nvInfo) throw new Error("Nhân viên không có trong DSGV: " + p.maNV);

    var gia = {
      KyDanhGia: p.kyDanhGia,
      "Lớp": nvInfo.lop,
      HoTen: p.hoTen,
      ChucVu: p.chucVu,
      MaNV: String(p.maNV),
      TongDiemKPI: kqSv.tong,
      LyDo: kpiTongHopLyDo(p.items || [])
    };
    Object.keys(kqSv.diemNhom).forEach(function(ma) { gia[ma] = kqSv.diemNhom[ma]; });
    var hang = h.map(function(c) { return gia[c] !== undefined ? gia[c] : ""; });

    var lastTH = shTH.getLastRow();
    var viTri = 0;
    if (lastTH > 1) {
      var ds = shTH.getRange(2, 1, lastTH - 1, lastCol).getValues();
      var idxTH = kpiTimDongTH(ds, h, p.kyDanhGia, p.maNV, p.hoTen);
      if (idxTH >= 0) viTri = idxTH + 2;
    }
    shTH.getRange(viTri || lastTH + 1, 1, 1, 1).setNumberFormat("@");
    shTH.getRange(viTri || lastTH + 1, 1, 1, lastCol).setValues([hang]);

    SpreadsheetApp.flush();
    return { success: true, message: "Đã lưu KPI của " + p.hoTen + " (" + p.kyDanhGia + "), tổng " + kqSv.tong };
  } catch (e) {
    return { success: false, message: e.message || e.toString() };
  } finally {
    lock.releaseLock();
  }
}
