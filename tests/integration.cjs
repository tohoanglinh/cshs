// Run the actual services over a snapshot of an isolated synthetic workbook.
// No Google credentials, network calls or real school-year IDs are used here.
const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const data = JSON.parse(fs.readFileSync(process.argv[2] || 'tests/synthetic.json', 'utf8'));
const zone = 'Asia/Ho_Chi_Minh';
const sheets = Object.entries(data).map(([name, rows]) => ({
  getName: () => name,
  getParent: () => book,
  getLastRow: () => rows.length,
  getLastColumn: () => Math.max(...rows.map(row => row.length)),
  getMaxColumns: () => 26,
  appendRow(row) {
    assert.equal(name, 'BaoCao');
    rows.push(row);
  },
  getDataRange() { return this.getRange(1, 1, rows.length, this.getLastColumn()); },
  getRange(r, c, h = 1, w = 1) {
    const values = () => Array.from({length:h}, (_, i) =>
      Array.from({length:w}, (_, j) => rows[r+i-1]?.[c+j-1] ?? ''));
    return {
      getValues: values, getValue: () => values()[0][0],
      getDisplayValues: () => values().map(row => row.map(String)),
      getMergedRanges: () => [], setBorder() {}
    };
  }
}));
const book = {
  getSpreadsheetTimeZone: () => zone,
  getSheets: () => sheets,
  getSheetByName: name => sheets.find(s => s.getName() === name)
};
const app = vm.createContext({
  PropertiesService: {getScriptProperties: () => ({
    getProperty: key => key === 'CSHS_2627' ? 'synthetic' : null
  })},
  SpreadsheetApp: {BorderStyle:{SOLID:1}, openById(id) {
    assert.equal(id, 'synthetic');
    return book;
  }},
  Session: {getScriptTimeZone: () => zone},
  LockService: {getScriptLock: () => ({waitLock(){}, releaseLock(){}})},
  Utilities: {formatDate(date, timeZone, pattern) {
    const iso = new Intl.DateTimeFormat('sv-SE', {timeZone}).format(date);
    return pattern === 'dd/MM/yyyy' ? iso.split('-').reverse().join('/') : iso;
  }}
});
for (const file of fs.readdirSync('.').filter(f => f.endsWith('.gs'))) {
  vm.runInContext(fs.readFileSync(file,'utf8'), app, {filename:file});
}
const y = '2627', day = '2026-10-01';
assert.throws(() => app.moFileNamHoc('2728'), /Chưa cấu hình/);
const calls = {
  nsLayDanhSach: app.nsLayDanhSach(y),
  tcLayDuLieu: app.tcLayDuLieu(day,y),
  ttLayDSGV: app.ttLayDSGV(y),
  ttLayTheoKhoangNgay: app.ttLayTheoKhoangNgay(day,day,y),
  dvLayTheoThang: app.dvLayTheoThang(y,'2026-10'),
  kpiKhoiTaoDuLieu: app.kpiKhoiTaoDuLieu(y),
  layDanhSachLop: app.layDanhSachLop(y),
  bcLayDanhMucLoi: app.bcLayDanhMucLoi(y)
};
const person = calls.nsLayDanhSach.data[0].values[0];
assert.equal(person,'QA Alpha');
assert.equal(calls.tcLayDuLieu.lichTruc[0].c1_p1,person);
assert.equal(calls.ttLayDSGV.dsgv[0].hoTen,person);
assert.deepEqual(Array.from(calls.ttLayDSGV.dsLop),Array.from(calls.layDanhSachLop));
if (!process.argv.includes('--readback')) {
  assert.equal(calls.ttLayDSGV.dsgv[0].boPhan,'CSHS','Use DsTrongTrua, not DSGV (QA)');
  assert.ok(calls.ttLayDSGV.dsgv.some(gv => gv.hoTen === 'QA Lunch Only' && gv.boPhan === 'GVBM'));
  assert.ok(calls.ttLayDSGV.dsgv.every(gv => gv.hoTen));
  const original = book.getSheetByName;
  book.getSheetByName = name => name === 'DsTrongTrua' ? undefined : original(name);
  const missing = app.ttLayDSGV(y);
  assert.match(missing.loi,/DsTrongTrua/);
  assert.equal(missing.dsgv.length,0,'Never fall back to the wrong roster');
  assert.deepEqual(Array.from(missing.dsLop),Array.from(calls.layDanhSachLop));
  book.getSheetByName = original;
}
assert.equal(calls.ttLayTheoKhoangNgay[0].hoTen,person);
// Statistics endpoint reads the same synthetic workbook and fails closed for an invalid month.
const ttStats = app.ttLayThongKeThang('2026-10',y);
assert.equal(ttStats.dsNguoi[0].hoTen, person);
assert.equal(ttStats.dsNguoi[0].soBuoi, 1);
assert.throws(()=>app.ttLayThongKeThang('2027-09',y));
const ttGroup = (date, people) => ({
  ngay:'2026-10-'+date, ngayHienThi:date+'/10/2026',
  danhSach:people.map(([hoTen,lop])=>({hoTen,lop,boPhan:'QA'}))
});
calls.ttThongKeMau = app.ttTongHopThongKe_([
  ttGroup('01',[['QA Beta','1A'],['QA Zeta','1 a'],['QA An','2A'],['QA An','2A']]),
  ttGroup('02',[['QA Zeta','3A'],['QA Beta','4A'],['QA An','5A']]),
  ttGroup('05',[['QA Zeta','3A'],['QA C','4A']])
]);
calls.ttThongKeRong = app.ttTongHopThongKe_([]);

assert.equal(calls.dvLayTheoThang.danhSach[0].tenMatHang,'QA Paper');
assert.equal(calls.dvLayTheoThang.nganSach.conLai,98000);
assert.equal(calls.kpiKhoiTaoDuLieu.nhanVien[0].maNV,'QA001');
assert.equal(calls.kpiKhoiTaoDuLieu.kyList.length,12);
const report = {maNamHoc:y, ngay:day, lop:calls.layDanhSachLop[0],
  viPhamGioAn:calls.bcLayDanhMucLoi.viPhamGioAn, ghichuGioAn:'<QA>'};
const before = data.BaoCao.length;
if (process.argv.includes("--readback")) assert.equal(before, 2, "Missing persisted report");
assert.equal(app.bcLuuBaoCao({...report,ngay:'2026-08-31'}).success,false);
assert.equal(data.BaoCao.length,before);
if (before === 1) {
  const saved = app.bcLuuBaoCao(report);
  assert.ok(saved.success, saved.message);
}
assert.equal(data.BaoCao.length,2);
const found = app.bcLayDanhSach({maNamHoc:y,tuNgay:day,denNgay:day,lop:'1A'});
assert.equal(found.length,1);
assert.match(found[0].noiDung,/QA Test - &lt;QA&gt;/);
// Exercise the real export service with a temporary-only adapter. Its only
// allowed workbook read is synthetic; the adapter rejects writes to source.
const output = {};
let lastRow = 0, exported = false, trashed = false;
const tempSheet = {
  setName(name){assert.equal(name,'Bảng chấm công');return this;},
  getLastRow:()=>lastRow,
  setColumnWidth(){}, setRowHeight(){},
  getRange(r,c,h=1,w=1) {
    return new Proxy({}, {get:(_,method) => (...args) => {
      if (method === 'setValue') { output[r+':'+c]=args[0]; lastRow=Math.max(lastRow,r); }
      if (method === 'setValues') {
        assert.equal(args[0].length,h);
        assert.ok(args[0].every(row=>row.length===w));
        output[r+':'+c]=args[0];lastRow=Math.max(lastRow,r+h-1);
      }
      return tempSheet.getRange(r,c,h,w);
    }});
  }
};
app.PropertiesService = {getScriptProperties:()=>({getProperty:key=>
  key==='CSHS_2627'?'synthetic':key==='KPI_EXPORT_TEMPLATE_SOURCE'?'YEAR_WORKBOOK':null})};
const origSheetLookup = book.getSheetByName;
let pcnCopied = [];
book.getSheetByName = name => ['PCN_lop1','PCN_1co2lop'].includes(name) ? {
  getName:()=>name,
  copyTo(target){assert.equal(target,tempBook);pcnCopied.push(name);return {
    setName(n){assert.equal(n,name);},
    getRange(a){assert.equal(a,'A7');return {setValue(v){assert.equal(v,'T10.2026');}};}
  };}
} : origSheetLookup(name);
const tempBook = {getId:()=> 'temp-lunch-qa',getSheets:()=>[tempSheet]};
app.SpreadsheetApp.create = (name,rows,cols)=>{
  assert.equal(name,'ChamCong_TrongTrua_T10.2026');
  assert.ok(rows>=30 && cols>=27);
  return tempBook;
};
app.SpreadsheetApp.flush = ()=>{};
app.xuatSpreadsheetXlsx = id=>{
  assert.equal(id,'temp-lunch-qa');
  assert.equal(trashed,false);
  exported=true;
  return {getBytes:()=>[80,75]};
};
app.Utilities.base64Encode = bytes=>Buffer.from(bytes).toString('base64');
app.DriveApp = {getFileById(id){
  assert.equal(id,'temp-lunch-qa');return {setTrashed(v){
    assert.equal(exported,true);assert.equal(v,true);trashed=true;
  }};
}};
const xlsxResult = app.ttXuatExcel('2026-10',y);
assert.ok(xlsxResult.success && xlsxResult.base64==='UEs=');
assert.deepEqual(pcnCopied,['PCN_lop1','PCN_1co2lop']);
assert.equal(trashed,true);
assert.ok(output['5:1']);
assert.deepEqual(Array.from(output['5:1'],r=>[r[1],r[r.length-1]]),
  Array.from(ttStats.dsNguoi,n=>[n.hoTen,n.soBuoi]));
book.getSheetByName = origSheetLookup;
if (process.argv.includes('--json')) {
  console.log(JSON.stringify({calls,row:data.BaoCao[1]}));
} else console.log('Six services, report round trip and school-year isolation passed');
