/* ==========================================================================
   KPI FORMULA: Đánh giá công thức, kiểm tra ràng buộc & tính điểm phía server
   ========================================================================== */

function kpiDiemDonVi(it) {
  if (it.phanLoai === "+" && KPI_REGEX_GIAI.test(String(it.noiDung))) return KPI_DIEM_GIAI;
  return Number(it.diemDonVi) || 0;
}

function kpiTokenize(src) {
  var toks = [], i = 0;
  while (i < src.length) {
    var c = src.charAt(i);
    if (/\s/.test(c)) { i++; continue; }
    if (/[0-9.]/.test(c)) {
      var m = /^[0-9]*\.?[0-9]+/.exec(src.slice(i));
      if (!m) throw new Error("Số sai trong công thức tại vị trí " + i);
      toks.push({ t: "n", v: parseFloat(m[0]) });
      i += m[0].length;
      continue;
    }
    if (/[A-Za-z_]/.test(c)) {
      var m2 = /^[A-Za-z_][A-Za-z0-9_]*/.exec(src.slice(i));
      toks.push({ t: "id", v: m2[0] });
      i += m2[0].length;
      continue;
    }
    var hai = src.substr(i, 2);
    if (["<=", ">=", "==", "!="].indexOf(hai) >= 0) {
      toks.push({ t: "op", v: hai });
      i += 2;
      continue;
    }
    if ("+-*/()?:,<>".indexOf(c) >= 0) {
      toks.push({ t: "op", v: c });
      i++;
      continue;
    }
    throw new Error("Ký tự không hợp lệ trong công thức: " + c);
  }
  return toks;
}

function kpiDanhGiaCongThuc(src, bien) {
  var toks = kpiTokenize(String(src)), p = 0;
  function peek() { return toks[p]; }
  function eat(v) {
    var t = toks[p];
    if (t && t.t === "op" && t.v === v) { p++; return true; }
    return false;
  }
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
  function unary() { return eat("-") ? -unary() : primary(); }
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

function kpiTongCoHeSo(diemNhom, chucVu) {
  var tongA = 0, tongB = 0;
  Object.keys(diemNhom).forEach(function(ma) {
    if (ma.charAt(0) === "A") tongA += Number(diemNhom[ma]) || 0;
    else if (ma.charAt(0) === "B") tongB += Number(diemNhom[ma]) || 0;
  });
  var cfg = KPI_CONFIG[chucVu] || {};
  var heA = cfg.heSoA != null ? cfg.heSoA : KPI_HE_SO_A;
  var heB = cfg.heSoB != null ? cfg.heSoB : KPI_HE_SO_B;
  return Math.round(tongA * heA + tongB * heB);
}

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

function kpiTinhDiemServer(chucVu, items) {
  var cfg = (KPI_CONFIG[chucVu] || {}).nhomKPI || [];
  var loiTheo = {}, giaiTong = 0;
  items.forEach(function(it) {
    var tt = (Number(it.soLuong) || 0) * kpiDiemDonVi(it);
    if (it.nhomKPI === "THUONG") { if (it.phanLoai === "+") giaiTong += tt; return; }
    if (it.phanLoai === "-") loiTheo[it.nhomKPI] = (loiTheo[it.nhomKPI] || 0) + tt;
  });
  var diemNhom = {};
  cfg.forEach(function(g) {
    var loi = loiTheo[g.ma] || 0;
    var thuong = g.ma.charAt(0) === "A" ? Math.min(giaiTong, KPI_DIEM_GIAI) : 0;
    var d = kpiDanhGiaCongThuc(g.congThuc, { diemNen: g.diemNen, tongLoi: loi, tongThuong: thuong });
    diemNhom[g.ma] = Math.round(d * 100) / 100;
  });
  var khoa = kpiCoKhoaTongKPI(chucVu, items);
  if (khoa) cfg.forEach(function(g) { diemNhom[g.ma] = 0; });
  var tong = khoa ? 0 : kpiTongCoHeSo(diemNhom, chucVu);
  return { diemNhom: diemNhom, tong: tong, khoa: khoa };
}

/** Tự kiểm tra các ca mẫu trong Apps Script editor. */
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
    { nhomKPI: "THUONG", phanLoai: "+", noiDung: "Giải", soLuong: 1, diemDonVi: 3 }
  ]).diemNhom.A_KPI1 === 23);
  kiem("Công thức sai cú pháp báo lỗi", (function() { try { kpiDanhGiaCongThuc("1 +", {}); return false; } catch (e) { return true; } })());
  Logger.log(ketQua.join("\n"));
  return ketQua;
}
