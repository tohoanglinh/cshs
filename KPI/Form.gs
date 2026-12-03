/**
 * Form nhập điểm KPI (bản 2: điểm tính bằng công thức)
 * ============================================================
 * Dùng chung project với KPI_code.gs (dùng lại CONFIGS, DATA_START_ROW, DATA_MONTH_CELL).
 *
 * Cách hoạt động:
 *  - Tab "Chuan" trong mỗi file DanhSach_...: điểm nền của từng người (số thường, KHÔNG công thức).
 *  - Sheet "QuyTac" (trong KPI_Control): mỗi lỗi trừ bao nhiêu, thuộc tiêu chí nào.
 *  - Tạo tab tháng mới: nhân bản Chuan, rồi ghi CÔNG THỨC vào các ô điểm có cột lý do:
 *        điểm = nền + (thưởng nếu cột lý do trống) + tổng mức trừ của các lỗi ghi trong cột lý do
 *    Thưởng = ô D1 (1%), hoặc ô E1 (3%) nếu cột "Ghi chú" có chữ "văn nghệ".
 *    Tiêu chí đã bị ghi lỗi thì KHÔNG được thưởng.
 *  - Form chỉ ghi chữ (lý do) vào đúng cột lý do của tiêu chí; công thức tự ra điểm.
 *    Gõ tay vào cột lý do cũng ra điểm đúng, miễn gõ đúng chữ trong QuyTac.
 *  - Mục "Khác" có điểm: cộng thêm số điểm đó vào công thức của ô (hủy được).
 *  - NhatKy: mỗi lần Lưu thêm dòng; nút Hủy gỡ chữ lý do (và điểm thêm nếu có).
 */

// ============ CẤU HÌNH ============

const CONTROL_SHEET_ID = '';      // để trống nếu script gắn trong KPI_Control
const FORM_URL = 'https://script.google.com/a/macros/ngoisaohanoi.edu.vn/s/AKfycbxZtxQofwAvShWbGHH7v8m_WvkwSCFT49ELdWGk4QTs/dev';              // dán link /dev (Triển khai > Thử nghiệm triển khai) để menu mở link này; để trống thì dùng link /exec
const HEADER_ROW = 2;             // dòng tiêu đề trong tab tháng (HoTen, Lop, A_KPI1...)
const BASE_TAB = 'Chuan';         // tab mẫu: điểm nền từng người
const RULES_SHEET = 'QuyTac';
const LOG_SHEET = 'NhatKy';
const STATUS_OK = 'Đã áp dụng';
const STATUS_UNDONE = 'Đã hủy';
const TAB_PATTERN = /^(\d{1,2})[.\-](\d{2})$/;   // tab tháng dạng 11.26 hoặc 11-26

const BONUS_NOTE_KEYWORD = 'văn nghệ';   // cột Ghi chú có chữ này => thưởng cấp 2 (ô E1), không có => cấp 1 (ô D1)
const BONUS_CELL_1 = '$D$1';
const BONUS_CELL_2 = '$E$1';

// ============ WEB APP ============

function doGet() {
  return HtmlService.createHtmlOutputFromFile('NhapDiem')
    .setTitle('Nhập điểm KPI')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function showFormLink() {
  const ui = SpreadsheetApp.getUi();
  const url = FORM_URL || ScriptApp.getService().getUrl();
  if (!url) {
    ui.alert('Chưa có link form.\n\nCách 1 (link /dev, luôn chạy code mới nhất): trong Apps Script chọn Triển khai > Thử nghiệm triển khai, ' +
      'copy Web app URL rồi dán vào hằng số FORM_URL ở đầu file Form.gs.\n\n' +
      'Cách 2 (link /exec): Triển khai > Tùy chọn triển khai mới > Ứng dụng web.');
    return;
  }
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:16px;text-align:center;">' +
    '<a href="' + url + '" target="_blank" style="display:inline-block;padding:10px 22px;background:#1f5d50;' +
    'color:#fff;text-decoration:none;border-radius:6px;font-weight:bold;">Mở form nhập điểm</a>' +
    '<p style="font-size:12px;color:#555;word-break:break-all;margin-top:14px;">' + url + '</p></div>'
  ).setWidth(380).setHeight(170);
  ui.showModalDialog(html, 'Form nhập điểm KPI');
}

// ============ CÀI ĐẶT BAN ĐẦU ============

function controlSS_() {
  return CONTROL_SHEET_ID ? SpreadsheetApp.openById(CONTROL_SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function setupForm() {
  const ui = SpreadsheetApp.getUi();
  const ss = controlSS_();
  const made = [];

  let sh = ss.getSheetByName(RULES_SHEET);
  let write = false;
  if (!sh) {
    sh = ss.insertSheet(RULES_SHEET);
    write = true;
  } else if (sh.getLastRow() < 2) {
    write = true;                               // tạo dở lần trước (chỉ có tiêu đề)
  } else {
    const ans = ui.alert('QuyTac đã có dữ liệu',
      'Ghi đè toàn bộ QuyTac bằng bộ mẫu mới (mức trừ suy từ dữ liệu tháng 9-10)?\nDữ liệu hiện tại trong QuyTac sẽ mất.',
      ui.ButtonSet.YES_NO);
    write = ans === ui.Button.YES;
    if (write) sh.clear();
  }

  if (write) {
    const head = ['Nhóm', 'Mã', 'Tên hiển thị', 'Cột KPI', 'Điểm', 'Kiểu', 'Chọn một', 'Ghi chú hiển thị', 'Hiện', 'Ghi chú của bạn'];
    const chk = 'Mức trừ suy từ dữ liệu tháng 9-10, hãy kiểm tra lại';
    const rows = [
      ['ALL', 'c_duoi3',   '<3c',                           'A_KPI1',  -0.02, 'tick', 'c',    '<3c',                           true, chk],
      ['ALL', 'c_tren3',   '>3c',                           'A_KPI1',  -0.04, 'tick', 'c',    '>3c',                           true, chk],
      ['ALL', 'ngu',       'Ngủ (số lần)',                  'A_KPI2',  -0.02, 'so',   '',     'ngủ',                           true, 'Kiểu "so": nhập số lần, ghi thành 1ngủ, 2ngủ... Mỗi lần trừ mức ở cột Điểm'],
      ['ALL', 'dep',       'Dép',                           'A_KPI3',  -0.02, 'tick', '',     'dép',                           true, chk],
      ['ALL', 'bao_com',   'Báo cơm muộn',                  'A_KPI3',  -0.02, 'tick', '',     'báo cơm muộn',                  true, chk],
      ['ALL', 'truc_muon', 'Trực muộn',                     'A_KPI4',  -0.02, 'tick', '',     'trực muộn',                     true, chk],
      ['ALL', 'k_truc',    'Không trực cổng',               'A_KPI4',  -0.02, 'tick', '',     'không trực cổng',               true, chk],
      ['ALL', 'q_truc',    'Quên trực cổng',                'A_KPI4',  -0.02, 'tick', '',     'quên trực cổng',                true, chk],
      ['ALL', 'ql_lop',    'Quản lý lớp chưa tốt',          'A_KPI4',  -0.02, 'tick', '',     'quản lý lớp chưa tốt',          true, chk],
      ['ALL', 've_sinh',   'Vệ sinh',                       'A_KPI5',  -0.02, 'tick', '',     'vệ sinh',                       true, 'Chưa có dữ liệu để suy ra mức trừ, hãy điền đúng'],
      ['ALL', 'nghi_nua',  'Nghỉ 1/2 ngày',                 'B_KPI5',  -0.05, 'tick', 'nghi', 'nghỉ 1/2',                      true, chk],
      ['ALL', 'nghi_1',    'Nghỉ 1 ngày',                   'B_KPI5',  -0.10, 'tick', 'nghi', 'nghỉ 1',                        true, chk],
      ['ALL', 'di_muon',   'Đi muộn',                       'B_KPI5',  -0.02, 'tick', '',     'đi muộn',                       true, chk],
      ['ALL', 'q_the',     'Quên đeo thẻ',                  'B_KPI8',  -0.04, 'tick', '',     'quên đeo thẻ',                  true, chk],
      ['ALL', 'trang_phuc','Trang phục',                    'B_KPI8',  -0.04, 'tick', '',     'trang phục',                    true, chk],
      ['ALL', 'van_nghe',  'Tham gia văn nghệ biểu diễn',   'Ghi chú', 0,     'tick', '',     'Tham gia văn nghệ biểu diễn',   true, 'Ghi vào cột Ghi chú; có chữ "văn nghệ" thì thưởng 3% (ô E1) thay vì 1% (ô D1)'],
      ['ALL', 'giai_td',   'Giải tđ',                       'Ghi chú', 0,     'tick', '',     'giải tđ',                       true, 'Chưa rõ ảnh hưởng điểm, hiện chỉ ghi chú'],
      ['ALL', 'q_hinh',    'Quên báo hình ảnh',             'Ghi chú', 0,     'tick', '',     'quên báo hình ảnh',             true, 'Chưa rõ ảnh hưởng điểm, hiện chỉ ghi chú'],
    ];
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.getRange(2, 1, rows.length, head.length).setValues(rows);
    sh.getRange('E2:E300').setNumberFormat('0.0%');
    sh.getRange('F2:F300').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['tick', 'so'], true).build());
    sh.getRange('I2:I300').insertCheckboxes();
    sh.getRange(2, 9, rows.length, 1).setValue(true);
    sh.setFrozenRows(1);
    sh.setColumnWidth(3, 190);
    sh.setColumnWidth(8, 190);
    sh.setColumnWidth(10, 480);
    made.push(RULES_SHEET);
  }

  if (!ss.getSheetByName(LOG_SHEET)) {
    logSheet_();
    made.push(LOG_SHEET);
  }

  ui.alert(made.length
    ? 'Đã tạo hoặc cập nhật: ' + made.join(', ') + '.\n\nMở QuyTac để kiểm tra mức trừ. Cột "Ghi chú hiển thị" là chữ sẽ ghi vào sheet, ' +
      'và là chữ công thức tìm để tính điểm, nên đừng sửa tùy tiện sau khi đã nhập dữ liệu.'
    : 'QuyTac và NhatKy đã có sẵn, không đổi gì.');
}

function logSheet_() {
  const ss = controlSS_();
  let sh = ss.getSheetByName(LOG_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(LOG_SHEET);
  const head = ['Thời gian nhập', 'Ngày', 'Nhóm', 'Tab tháng', 'Họ tên', 'Lớp', 'Mã', 'Nội dung',
                'Số lượng', 'Cột đích', 'Điểm cộng/trừ', 'Chữ đã ghi', 'Trạng thái', 'ID'];
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  // Tab "11.26" và lớp như "1E5" dễ bị Sheets tự đổi thành số, nên ép các cột này là văn bản
  sh.getRange('C:F').setNumberFormat('@');
  sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange('B:B').setNumberFormat('dd/MM/yyyy');
  sh.getRange('K:K').setNumberFormat('0.0%');
  sh.setFrozenRows(1);
  return sh;
}

// ============ ĐỌC DỮ LIỆU ============

function getContext(cat, tab) {
  cat = cat || Object.keys(CONFIGS)[0];
  const cfg = CONFIGS[cat];
  if (!cfg) throw new Error('Nhóm không hợp lệ: ' + cat);

  const ss = SpreadsheetApp.openById(cfg.dataId);
  const tabs = ss.getSheets().map(s => s.getName()).filter(n => TAB_PATTERN.test(n))
    .sort((a, b) => tabKey_(b) - tabKey_(a));
  if (!tabs.length) throw new Error('Nhóm ' + cat + ' chưa có tab tháng nào (tên dạng 11.26).');

  const useTab = (tab && tabs.indexOf(tab) >= 0) ? tab : tabs[0];
  const t = readTab_(ss, useTab);
  return {
    cats: Object.keys(CONFIGS),
    cat: cat,
    tabs: tabs,
    tab: useTab,
    columns: t.scoreHeaders,
    people: t.people,
    rules: getRules_(cat),
    recent: getRecent_(cat, useTab, 12),
  };
}

function tabKey_(name) {
  const m = name.match(TAB_PATTERN);
  return Number(m[2]) * 100 + Number(m[1]);
}

/**
 * Đọc cấu trúc tab theo tiêu đề dòng 2.
 * Tiêu đề A_KPI1... xuất hiện 2 lần: lần đầu (trước cột KPI) là ô ĐIỂM,
 * lần sau (sau cột KPI) là ô LÝ DO của tiêu chí đó.
 */
function readTab_(ss, tabName) {
  const sh = ss.getSheetByName(tabName);
  if (!sh) throw new Error('Không thấy tab "' + tabName + '".');

  const lastCol = Math.max(sh.getLastColumn(), 3);
  const headers = sh.getRange(HEADER_ROW, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const kpiIdx = headers.indexOf('KPI');
  if (kpiIdx < 0) throw new Error('Tab "' + tabName + '" không có cột "KPI" ở dòng ' + HEADER_ROW + '.');

  const scoreCol = {}, reasonCol = {}, scoreHeaders = [];
  let noteCol = 0;
  headers.forEach((h, i) => {
    if (/^[AB]_KPI\d+$/.test(h)) {
      if (i < kpiIdx) {
        if (!scoreCol[h]) { scoreCol[h] = i + 1; scoreHeaders.push(h); }
      } else if (!reasonCol[h]) {
        reasonCol[h] = i + 1;
      }
    } else if (i > kpiIdx && !noteCol) {
      const k = h.toLowerCase().replace(/\s+/g, '');
      if (k === 'ghichú' || k === 'ghichu') noteCol = i + 1;
    }
  });

  const n = Math.max(sh.getLastRow() - DATA_START_ROW + 1, 0);
  const people = [];
  if (n > 0) {
    const vals = sh.getRange(DATA_START_ROW, 1, n, lastCol).getValues();
    vals.forEach((r, i) => {
      if (r[0] === '' || r[0] === null) return;
      const reasons = {};
      Object.keys(reasonCol).forEach(h => {
        const v = String(r[reasonCol[h] - 1] || '').trim();
        if (v) reasons[h] = v;
      });
      people.push({
        row: DATA_START_ROW + i,
        name: String(r[0]).trim(),
        lop: String(r[1]).trim(),
        reasons: reasons,
        note: noteCol ? String(r[noteCol - 1] || '').trim() : '',
      });
    });
  }
  return { sh: sh, headers: headers, kpiCol: kpiIdx + 1, scoreCol: scoreCol, reasonCol: reasonCol,
           scoreHeaders: scoreHeaders, noteCol: noteCol, people: people };
}

function getRules_(cat) {
  const sh = controlSS_().getSheetByName(RULES_SHEET);
  if (!sh) throw new Error('Chưa có sheet "QuyTac". Vào menu KPI > Cài đặt form để tạo.');
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, 9).getValues();
  const out = [];
  vals.forEach(r => {
    const grp = String(r[0]).trim();
    const id = String(r[1]).trim();
    if (!id || r[8] === false) return;
    if (grp && grp.toUpperCase() !== 'ALL' && grp !== cat) return;
    const label = String(r[2]).trim() || id;
    out.push({
      id: id,
      label: label,
      col: String(r[3]).trim(),
      points: Number(r[4]) || 0,
      kind: String(r[5]).trim() === 'so' ? 'so' : 'tick',
      group: String(r[6]).trim(),
      note: String(r[7]).trim() || label,
    });
  });
  return out;
}

function getRecent_(cat, tab, limit) {
  const sh = controlSS_().getSheetByName(LOG_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const last = sh.getLastRow();
  const from = Math.max(2, last - 299);
  const vals = sh.getRange(from, 1, last - from + 1, 14).getValues();
  const tz = Session.getScriptTimeZone();
  const out = [];
  for (let i = vals.length - 1; i >= 0 && out.length < limit; i--) {
    const r = vals[i];
    if (String(r[2]) !== cat || String(r[3]) !== tab) continue;
    out.push({
      id: String(r[13]),
      when: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'dd/MM') : '',
      name: String(r[4]),
      lop: String(r[5]),
      text: String(r[11]),
      col: String(r[9]),
      delta: Number(r[10]) || 0,
      status: String(r[12]),
    });
  }
  return out;
}

// ============ TIỆN ÍCH CHUỖI / Ô ============

function round_(x) { return Math.round(x * 1e6) / 1e6; }
function fmtQty_(q) { return String(Math.round(q * 100) / 100); }
function regexEscape_(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function fStr_(s) { return '"' + String(s).replace(/"/g, '""') + '"'; }

function colLetter_(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function joinNote_(cur, tokens) {
  const base = String(cur || '').trim();
  const add = tokens.filter(Boolean).join(', ');
  return base ? (add ? base + ', ' + add : base) : add;
}

function removeToken_(cur, token) {
  const s = String(cur || '');
  if (token.indexOf(',') < 0) {
    const parts = s.split(/\s*,\s*/);
    for (let i = parts.length - 1; i >= 0; i--) {
      if (parts[i].trim() === token) { parts.splice(i, 1); return parts.filter(Boolean).join(', '); }
    }
    return s;
  }
  const i = s.lastIndexOf(token);   // token có dấu phẩy (mục Khác): xóa theo vị trí cuối
  if (i < 0) return s;
  return (s.slice(0, i) + s.slice(i + token.length))
    .replace(/\s*,\s*,/g, ',').replace(/^\s*,\s*/, '').replace(/\s*,\s*$/, '').trim();
}

function tokenPresent_(text, rule) {
  const items = String(text || '').split(/\s*,\s*/).map(x => x.trim().toLowerCase());
  const tok = rule.note.toLowerCase();
  if (rule.kind === 'so') {
    const re = new RegExp('^\\d+(?:\\.\\d+)?\\s*' + regexEscape_(tok) + '$');
    return items.some(it => it === tok || re.test(it));
  }
  return items.indexOf(tok) >= 0;
}

/** Cột để ghi chữ lý do: cột lý do của tiêu chí; không có thì dùng cột Ghi chú. 0 nếu không có cả hai. */
function destCol_(t, target) {
  if (target && t.reasonCol[target]) return t.reasonCol[target];
  return t.noteCol || 0;
}

function adjustScore_(cell, delta) {
  const f = cell.getFormula();
  if (f) { cell.setFormula(f + '+(' + round_(delta) + ')'); return; }
  cell.setValue(round_(Number(cell.getValue()) + delta));
}

function unadjustScore_(cell, delta) {
  const f = cell.getFormula();
  if (f) {
    const suf = '+(' + round_(delta) + ')';
    if (f.slice(-suf.length) === suf) { cell.setFormula(f.slice(0, -suf.length)); return; }
    throw new Error('Công thức ô ' + cell.getA1Notation() + ' đã bị sửa tay nên không gỡ được điểm thêm. Hãy sửa tay ô này.');
  }
  cell.setValue(round_(Number(cell.getValue()) - delta));
}

// ============ LƯU ĐIỂM (ghi lý do) ============

function submitEntry(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return submitEntry_(p); } finally { lock.releaseLock(); }
}

function submitEntry_(p) {
  const cfg = CONFIGS[p.cat];
  if (!cfg) throw new Error('Nhóm không hợp lệ.');
  const ss = SpreadsheetApp.openById(cfg.dataId);
  const t = readTab_(ss, p.tab);

  const person = t.people.filter(x => x.row === Number(p.row))[0];
  if (!person || person.name !== p.name || person.lop !== p.lop) {
    throw new Error('Danh sách trong tab đã thay đổi. Hãy tải lại trang rồi chọn lại người.');
  }

  const rules = getRules_(p.cat);
  const byId = {};
  rules.forEach(r => { byId[r.id] = r; });

  const entries = [];
  const groupCount = {};
  (p.items || []).forEach(it => {
    const r = byId[it.id];
    if (!r) throw new Error('Mục "' + it.id + '" không còn trong QuyTac. Hãy tải lại trang.');
    if (r.group) {
      groupCount[r.group] = (groupCount[r.group] || 0) + 1;
      if (groupCount[r.group] > 1) throw new Error('Nhóm "' + r.group + '" chỉ được chọn một mục.');
    }
    const qty = r.kind === 'so' ? Number(it.qty) : 1;
    if (!(qty > 0)) throw new Error('Số lượng của "' + r.label + '" không hợp lệ.');
    entries.push({ id: r.id, label: r.label, qty: qty, target: r.col, delta: round_(r.points * qty),
                   token: r.kind === 'so' ? fmtQty_(qty) + r.note : r.note, rule: r, extra: 0 });
  });

  const o = p.other || {};
  const otherText = String(o.text || '').trim();
  if (otherText) {
    const raw = String(o.points === undefined || o.points === null ? '' : o.points).trim();
    const pts = raw === '' ? 0 : Number(raw) / 100;     // người dùng nhập theo % (vd -2)
    if (isNaN(pts)) throw new Error('Điểm ở mục Khác không phải số.');
    const col = String(o.col || '').trim();
    if (pts && !col) throw new Error('Mục Khác có điểm nhưng chưa chọn cột KPI.');
    entries.push({ id: 'khac', label: otherText, qty: 1, target: col, delta: round_(pts),
                   token: otherText, rule: null, extra: pts && col ? round_(pts) : 0 });
  }
  if (!entries.length) throw new Error('Chưa chọn mục nào.');

  // Kiểm tra trước khi ghi
  const existing = Object.keys(person.reasons).map(k => person.reasons[k]).concat([person.note]);
  entries.forEach(e => {
    e.dc = destCol_(t, e.target);
    if (!e.dc) throw new Error('Tab ' + p.tab + ' không có cột lý do cho "' + (e.target || 'Ghi chú') + '" và cũng không có cột "Ghi chú".');
    if (e.extra) {
      const sc = t.scoreCol[e.target];
      if (!sc) throw new Error('Không thấy cột điểm "' + e.target + '" trong tab ' + p.tab + '.');
      const cell = t.sh.getRange(person.row, sc);
      if (!cell.getFormula() && typeof cell.getValue() !== 'number') {
        throw new Error('Ô ' + cell.getA1Notation() + ' (' + e.target + ') không phải số hay công thức.');
      }
    }
    if (e.rule) {
      rules.forEach(g => {
        const same = g.id === e.rule.id || (e.rule.group && g.group === e.rule.group);
        if (same && existing.some(tx => tokenPresent_(tx, g))) {
          throw new Error('"' + g.note + '" đã được ghi cho ' + person.name + '. Hủy mục cũ ở danh sách bên dưới trước khi ghi lại hay đổi mức.');
        }
      });
    }
  });

  // Ghi chữ lý do (gom theo cột)
  const byCol = {};
  entries.forEach(e => { (byCol[e.dc] = byCol[e.dc] || []).push(e.token); });
  Object.keys(byCol).forEach(dc => {
    const cell = t.sh.getRange(person.row, Number(dc));
    cell.setValue(joinNote_(cell.getValue(), byCol[dc]));
  });
  entries.forEach(e => {
    if (e.extra) adjustScore_(t.sh.getRange(person.row, t.scoreCol[e.target]), e.extra);
  });

  const now = new Date();
  const day = p.date ? Utilities.parseDate(p.date, Session.getScriptTimeZone(), 'yyyy-MM-dd') : now;
  const rows = entries.map(e => [now, day, p.cat, p.tab, person.name, person.lop,
    e.id, e.label, e.qty, e.target, e.delta, e.token, STATUS_OK, Utilities.getUuid()]);
  const log = logSheet_();
  log.getRange(log.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  SpreadsheetApp.flush();

  return buildResult_(ss, p.tab, person.row, entries.map(e => e.target), p.cat);
}

/** Đọc lại điểm sau khi công thức tính xong, trả về cho giao diện. */
function buildResult_(ss, tab, row, targets, cat) {
  const t2 = readTab_(ss, tab);
  const person2 = t2.people.filter(x => x.row === row)[0] || { reasons: {}, note: '' };
  const seen = {};
  const after = [];
  targets.forEach(h => {
    if (h && t2.scoreCol[h] && !seen[h]) {
      seen[h] = true;
      after.push({ col: h, value: Number(t2.sh.getRange(row, t2.scoreCol[h]).getValue()) });
    }
  });
  const kpi = Number(t2.sh.getRange(row, t2.kpiCol).getValue());
  return {
    row: row,
    person: { reasons: person2.reasons, note: person2.note },
    after: after,
    kpi: isNaN(kpi) ? null : kpi,
    recent: getRecent_(cat, tab, 12),
  };
}

// ============ HỦY MỘT DÒNG NHẬT KÝ ============

function undoEntry(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return undoEntry_(id); } finally { lock.releaseLock(); }
}

function undoEntry_(id) {
  const log = logSheet_();
  const last = log.getLastRow();
  if (last < 2) throw new Error('Nhật ký đang trống.');
  const ids = log.getRange(2, 14, last - 1, 1).getValues();
  let rowNo = -1;
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === id) { rowNo = i + 2; break; }
  }
  if (rowNo < 0) throw new Error('Không thấy dòng nhật ký này.');

  const r = log.getRange(rowNo, 1, 1, 14).getValues()[0];
  if (r[12] !== STATUS_OK) throw new Error('Dòng này đã hủy rồi.');

  const cat = String(r[2]);
  const tab = String(r[3]);
  const name = String(r[4]).trim();
  const lop = String(r[5]).trim();
  const ruleId = String(r[6]);
  const target = String(r[9]).trim();
  const delta = Number(r[10]) || 0;
  const token = String(r[11]);

  const ss = SpreadsheetApp.openById(CONFIGS[cat].dataId);
  const t = readTab_(ss, tab);
  const person = t.people.filter(x => x.name === name && x.lop === lop)[0];
  if (!person) throw new Error('Không còn thấy ' + name + ' (' + lop + ') trong tab ' + tab + '.');

  const dc = destCol_(t, target);
  if (!dc) throw new Error('Không tìm thấy cột đã ghi lý do trong tab ' + tab + '.');

  // Điểm thêm chỉ có ở mục Khác
  if (ruleId === 'khac' && delta && target) {
    const sc = t.scoreCol[target];
    if (!sc) throw new Error('Không thấy cột điểm "' + target + '" trong tab ' + tab + '.');
    unadjustScore_(t.sh.getRange(person.row, sc), delta);
  }
  const noteCell = t.sh.getRange(person.row, dc);
  noteCell.setValue(removeToken_(noteCell.getValue(), token));

  log.getRange(rowNo, 13).setValue(STATUS_UNDONE);
  SpreadsheetApp.flush();

  const res = buildResult_(ss, tab, person.row, [target], cat);
  res.undone = true;
  return res;
}

// ============ CÔNG THỨC ĐIỂM ============

function patNoNum_(tok) { return '(?i)(?:^|,)\\s*' + regexEscape_(tok) + '\\s*(?:,|$)'; }
function patNum_(tok) { return '(?i)(?:^|,)\\s*(\\d+(?:\\.\\d+)?)\\s*' + regexEscape_(tok) + '\\s*(?:,|$)'; }

function penaltyTerm_(R, rule) {
  const pts = '(' + round_(rule.points) + ')';
  const plain = 'REGEXMATCH(' + R + ',' + fStr_(patNoNum_(rule.note)) + ')';
  if (rule.kind === 'so') {
    return 'IFERROR(VALUE(REGEXEXTRACT(' + R + ',' + fStr_(patNum_(rule.note)) + ')),IF(' + plain + ',1,0))*' + pts;
  }
  return 'IF(' + plain + ',1,0)*' + pts;
}

/**
 * Công thức cho 1 ô điểm. Trả về null nếu tiêu chí không có cột lý do (giữ số nhập tay).
 *   = ROUND( nền
 *            [+ IF(lý do trống, thưởng, 0)]      (chỉ tiêu chí A_)
 *            + (số lần lỗi) * (mức trừ) ... , 4)
 */
function buildScoreFormula_(row, header, base, rules, t) {
  const rc = t.reasonCol[header];
  if (!rc) return null;
  const R = '$' + colLetter_(rc) + row;
  let f = String(round_(base));
  if (/^A_/.test(header)) {
    const bonus = t.noteCol
      ? 'IF(ISNUMBER(SEARCH(' + fStr_(BONUS_NOTE_KEYWORD) + ',$' + colLetter_(t.noteCol) + row + ')),' + BONUS_CELL_2 + ',' + BONUS_CELL_1 + ')'
      : BONUS_CELL_1;
    f += '+IF(TRIM(' + R + ')="",' + bonus + ',0)';
  }
  rules.forEach(r => {
    if (r.col === header && r.points) f += '+' + penaltyTerm_(R, r);
  });
  return '=ROUND(' + f + ',4)';
}

/**
 * Ghi công thức vào các ô điểm của tab.
 * baseMap = null: lấy điểm nền từ chính các ô số hiện có (tab vừa nhân bản từ Chuan).
 * baseMap = {"tên|lớp": {A_KPI1: 0.25, ...}}: lấy điểm nền từ đó (dùng khi áp lại từ Chuan).
 * Điểm nền = 0 (nghỉ dài) thì giữ số 0, không đặt công thức.
 */
function applyScoreFormulas_(t, rules, baseMap) {
  const headers = t.scoreHeaders.filter(h => t.reasonCol[h]);
  let done = 0;
  const skipped = [];
  t.people.forEach(p => {
    headers.forEach(h => {
      const cell = t.sh.getRange(p.row, t.scoreCol[h]);
      let base;
      if (baseMap) {
        const b = baseMap[p.name + '|' + p.lop];
        base = b ? b[h] : undefined;
      } else {
        base = cell.getValue();
      }
      if (typeof base !== 'number') { skipped.push(p.name + ' (' + p.lop + ') ' + h); return; }
      if (base === 0) { cell.setValue(0); return; }
      cell.setFormula(buildScoreFormula_(p.row, h, base, rules, t));
      done++;
    });
  });
  SpreadsheetApp.flush();
  return { done: done, skipped: skipped };
}

function readBase_(ss) {
  const t = readTab_(ss, BASE_TAB);
  const map = {};
  if (!t.people.length) return map;
  const last = t.people[t.people.length - 1].row;
  const vals = t.sh.getRange(DATA_START_ROW, 1, last - DATA_START_ROW + 1, t.kpiCol).getValues();
  t.people.forEach(p => {
    const r = vals[p.row - DATA_START_ROW];
    const o = {};
    t.scoreHeaders.forEach(h => { o[h] = r[t.scoreCol[h] - 1]; });
    map[p.name + '|' + p.lop] = o;
  });
  return map;
}

// ============ TẠO TAB THÁNG MỚI ============

function createMonthTabs() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Tạo tab tháng mới', 'Tên tab, dạng tháng.năm (vd 12.26):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const name = resp.getResponseText().trim();
  const m = name.match(TAB_PATTERN);
  if (!m) { ui.alert('Tên tab phải dạng tháng.năm, ví dụ 12.26'); return; }
  const monthText = 'thg ' + m[1] + '-' + m[2];   // giống ô B1 hiện tại, vd "thg 11-26"

  // Chọn nhóm cần tạo (để trống = tất cả)
  const keys = Object.keys(CONFIGS);
  const resp2 = ui.prompt('Tạo tab tháng mới ' + name,
    'Tạo cho nhóm nào? Gõ ' + keys.join(', ') + ' (nhiều nhóm thì cách nhau bằng dấu phẩy). Để trống = tất cả.',
    ui.ButtonSet.OK_CANCEL);
  if (resp2.getSelectedButton() !== ui.Button.OK) return;
  const typed = resp2.getResponseText().split(',').map(x => x.trim()).filter(Boolean);
  let cats = keys;
  if (typed.length) {
    cats = [];
    const bad = [];
    typed.forEach(x => {
      const k = keys.filter(y => y.toLowerCase() === x.toLowerCase())[0];
      if (!k) bad.push(x);
      else if (cats.indexOf(k) < 0) cats.push(k);
    });
    if (bad.length) { ui.alert('Không có nhóm: ' + bad.join(', ') + '.\nChỉ dùng: ' + keys.join(', ')); return; }
  }

  const report = [];
  cats.forEach(cat => {
    try {
      const ss = SpreadsheetApp.openById(CONFIGS[cat].dataId);
      if (ss.getSheetByName(name)) { report.push(cat + ': đã có tab ' + name + ', bỏ qua'); return; }
      const base = ss.getSheetByName(BASE_TAB);
      if (!base) { report.push(cat + ': chưa có tab "' + BASE_TAB + '", bỏ qua'); return; }
      const rules = getRules_(cat);

      const copy = base.copyTo(ss).setName(name);
      ss.setActiveSheet(copy);
      ss.moveActiveSheet(ss.getNumSheets());
      copy.getRange(DATA_MONTH_CELL).setValue(monthText);

      const t = readTab_(ss, name);
      const rows = Math.max(copy.getMaxRows() - DATA_START_ROW + 1, 1);
      Object.keys(t.reasonCol).forEach(h => copy.getRange(DATA_START_ROW, t.reasonCol[h], rows, 1).clearContent());
      if (t.noteCol) copy.getRange(DATA_START_ROW, t.noteCol, rows, 1).clearContent();

      const res = applyScoreFormulas_(t, rules, null);
      report.push(cat + ': đã tạo tab ' + name + ' (' + t.people.length + ' người, ' + res.done + ' ô công thức' +
        (res.skipped.length ? ', ' + res.skipped.length + ' ô bỏ qua vì điểm nền không phải số' : '') + ')');
    } catch (e) {
      report.push(cat + ': LỖI ' + e.message);
    }
  });
  ui.alert('Kết quả\n\n' + report.join('\n'));
}

/**
 * Ghi lại công thức điểm cho một tab đã có (vd sau khi sửa QuyTac hoặc D1/E1 không đủ).
 * Điểm nền lấy từ tab Chuan, khớp theo họ tên + lớp. Sẽ ghi đè mọi chỉnh tay ở các ô điểm có cột lý do.
 */
function applyFormulasMenu() {
  const ui = SpreadsheetApp.getUi();
  const keys = Object.keys(CONFIGS);
  const r1 = ui.prompt('Áp lại công thức điểm', 'Nhóm nào? (' + keys.join(', ') + ')', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const cat = keys.filter(k => k.toLowerCase() === r1.getResponseText().trim().toLowerCase())[0];
  if (!cat) { ui.alert('Không có nhóm này. Chỉ dùng: ' + keys.join(', ')); return; }

  const r2 = ui.prompt('Áp lại công thức điểm', 'Tab nào? (vd 12.26)', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  const tab = r2.getResponseText().trim();

  const ss = SpreadsheetApp.openById(CONFIGS[cat].dataId);
  if (!ss.getSheetByName(tab)) { ui.alert('Không thấy tab "' + tab + '" trong nhóm ' + cat + '.'); return; }
  if (!ss.getSheetByName(BASE_TAB)) { ui.alert('Nhóm ' + cat + ' chưa có tab "' + BASE_TAB + '".'); return; }

  const ok = ui.alert('Xác nhận',
    'Sẽ ghi đè các ô điểm (có cột lý do) của tab ' + tab + ' bằng công thức mới, điểm nền lấy từ "' + BASE_TAB + '".\n' +
    'Mọi chỉnh tay và điểm thêm từ mục Khác ở các ô này sẽ mất. Tiếp tục?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  const t = readTab_(ss, tab);
  const res = applyScoreFormulas_(t, getRules_(cat), readBase_(ss));
  ui.alert('Đã ghi ' + res.done + ' ô công thức.' +
    (res.skipped.length ? '\n\nBỏ qua (không có trong Chuan hoặc không phải số):\n' + res.skipped.slice(0, 15).join('\n') : ''));
}
