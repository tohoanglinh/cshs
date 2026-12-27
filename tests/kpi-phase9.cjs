// KPI Phase 9: synthetic-only regression and Apps Script API call counters.
// Run from repository root with: node tests/kpi-phase9.cjs
const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const clone = rows => rows.map(r => r.slice());
const same = (a,b) => assert.deepEqual(JSON.parse(JSON.stringify(a)), JSON.parse(JSON.stringify(b)));
const year = '2627', ky = 'Tháng 10/2026', older = 'Tháng 9/2026';
const nv = 'Nhân viên', lead = 'Nhóm trưởng';
const counts = {};
const sheets = {};
let opens = 0, acquired = 0, released = 0, uuid = 0, locked = false;
function bump(key) { counts[key] = (counts[key] || 0) + 1; }
function mockSheet(name, rows) {
  const sh = {
    rows:clone(rows),
    getName:()=>name,
    getLastRow() {
      for (let r=this.rows.length-1;r>=0;r--)
        if (this.rows[r].some(v=>v!=='' && v!==undefined && v!==null)) return r+1;
      return 0;
    },
    getLastColumn() {
      return Math.max(0, ...this.rows.map(r=>r.reduce((m,v,i)=>v!=='' && v!==undefined && v!==null ? i+1 : m,0)));
    },
    insertColumnBefore(col) {
      assert.ok(locked); bump(name+':write');
      for(const r of this.rows) { while(r.length<col-1) r.push(''); r.splice(col-1,0,''); }
    },
    insertColumnAfter(col) { this.insertColumnBefore(col+1); },
    getRange(r,c,h=1,w=1) {
      assert.ok(r>0 && c>0 && h>0 && w>0);
      const read = () => Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>this.rows[r+i-1]?.[c+j-1] ?? ''));
      const write = values => {
        assert.ok(locked); bump(name+':write');
        assert.equal(values.length,h);
        for(let i=0;i<h;i++){
          assert.equal(values[i].length,w);
          while(this.rows.length<r+i) this.rows.push([]);
          for(let j=0;j<w;j++) this.rows[r+i-1][c+j-1]=values[i][j];
        }
      };
      const api = {
        getValues:()=>{bump(name+':read:'+r);if(sh.failBody && r>1)throw Error('QA read failed');return read();},
        getDisplayValues:()=>{bump(name+':display');return read().map(row=>row.map(String));},
        setValues:values=>{write(values);return api;},
        setValue:value=>{write([[value]]);return api;},
        clearContent:()=>write(Array.from({length:h},()=>Array(w).fill(''))),
        setFontWeight:()=>api,
        setNumberFormat:()=>api
      };
      return api;
    }
  };
  return sh;
}
const ctx = vm.createContext({
  Session:{getScriptTimeZone:()=> 'Asia/Ho_Chi_Minh'},
  Utilities:{formatDate:()=> '2026-12-27 15:00:00',getUuid:()=> 'qa-'+(++uuid)},
  SpreadsheetApp:{flush(){assert.ok(locked);}},
  LockService:{getScriptLock:()=>({
    waitLock(){assert.equal(locked,false);locked=true;acquired++;},
    releaseLock(){assert.equal(locked,true);locked=false;released++;}
  })}
});
for(const name of ['CoreUtils','KpiConfig','KpiFormula','KpiService']) {
  vm.runInContext(fs.readFileSync(name+'.gs','utf8'),ctx,{filename:name+'.gs'});
}
ctx.moFileNamHoc = y => {
  assert.equal(y,year); opens++; return {getSheetByName:name=>sheets[name]};
};
const logsHeader=Array.from(ctx.KPI_COT_LOG);
const hNV=Array.from(ctx.kpiHeaderTongHop(nv)), hLead=Array.from(ctx.kpiHeaderTongHop(lead));
const item=(role=nv) => {
  const group=ctx.KPI_CONFIG[role].nhomKPI.find(x=>x.danhMucLoi.length>0);
  const def=group.danhMucLoi.find(x=>!x.khoaTongKPI && typeof x.diemDonVi==='number');
  assert.ok(def);
  return {nhomKPI:group.ma,phanLoai:'-',noiDung:def.noiDung,soLuong:1,diemDonVi:def.diemDonVi,ghiChu:'qa'};
};
const a=item(nv), lr=item(lead);
function log(id,period,ma,ten,role,it) {
  return [id,period,ma,ten,role,it.nhomKPI,it.phanLoai,it.noiDung,it.soLuong,it.diemDonVi,it.soLuong*it.diemDonVi,it.ghiChu,'old'];
}
const prior=log('prior',older,'QA-A','Alpha',nv,a);
const previousA=log('old-a',ky,'QA-A','Alpha',nv,{...a,diemDonVi:123});
const previousB=log('old-b',ky,'QA-B','Beta',nv,{...a,diemDonVi:123});
const previousLead=log('old-lead',ky,'QA-LEAD','Leader',lead,{...lr,diemDonVi:123});
const removed=log('removed',ky,'QA-REMOVED','Removed',nv,a);
function summary(h,period,name,ma,role) {
  return h.map(c=>({KyDanhGia:period,HoTen:name,MaNV:ma,ChucVu:role,TongDiemKPI:42}[c]??''));
}
function reset() {
  for(const k of Object.keys(counts))delete counts[k];
  for(const k of Object.keys(sheets))delete sheets[k];
  opens=acquired=released=uuid=0; locked=false;
  sheets.DSGV=mockSheet('DSGV',[
    ['Mã nhân viên','Họ tên','Chức vụ','Lớp'],
    ['QA-A','Alpha',nv,'1A'],['QA-B','Beta',nv,'2B'],['QA-LEAD','Leader',lead,'3C']
  ]);
  sheets.KPI_Logs=mockSheet('KPI_Logs',[logsHeader,prior,previousA,previousB,previousLead]);
  sheets.KPI_TH_NV=mockSheet('KPI_TH_NV',[hNV,summary(hNV,ky,'Alpha','',nv),summary(hNV,ky,'Beta','QA-B',nv)]);
  sheets.KPI_TH_NT=mockSheet('KPI_TH_NT',[hLead]);
}
function req(ma='QA-A',hoTen='Alpha',chucVu=nv,items=[a]) {
  return {maNamHoc:year,kyDanhGia:ky,maNV:ma,hoTen,chucVu,items,diemNhom:{}};
}
function snapshot() { return Object.fromEntries(Object.entries(sheets).map(([k,v])=>[k,clone(v.rows)])); }
function equalSnapshot(before) { same(snapshot(),before); assert.equal(locked,false); }
function assertNoWrites() {
  assert.equal(Object.keys(counts).filter(k=>k.endsWith(':write')).length,0);
}
function values(sheet) {return sheets[sheet].rows.slice(1,sheets[sheet].getLastRow());}
function checkSummary(name,ma,h,role,it) {
  const row=values(name).find(r=>r[h.indexOf('MaNV')]===ma);
  assert.ok(row);
  const expected=ctx.kpiTinhDiemServer(role,it?[it]:[]);
  assert.equal(row[h.indexOf('TongDiemKPI')],expected.tong);
  for(const [k,v] of Object.entries(expected.diemNhom)) assert.equal(row[h.indexOf(k)],v);
}
reset();
let before=snapshot();
assert.equal(ctx.kpiLuuDuLieu(req('QA-MISSING')).success,false);
equalSnapshot(before); assertNoWrites();
reset(); delete sheets.KPI_TH_NV; before=snapshot();
assert.equal(ctx.kpiLuuDuLieu(req()).success,false);
equalSnapshot(before); assertNoWrites();
reset(); sheets.KPI_TH_NV.rows[0][hNV.indexOf('KyDanhGia')]='Wrong';before=snapshot();
assert.equal(ctx.kpiLuuDuLieu(req()).success,false);
equalSnapshot(before);assertNoWrites();
reset(); sheets.KPI_TH_NV.failBody=true;before=snapshot();
assert.equal(ctx.kpiLuuDuLieu(req()).success,false);
equalSnapshot(before);assertNoWrites();
reset(); before=snapshot();
assert.equal(ctx.kpiLuuDuLieu(req('QA-A','Alpha','Invalid')).success,false);
equalSnapshot(before);assertNoWrites();

reset();
assert.equal(ctx.kpiLuuDuLieu(req()).success,true);
assert.equal(opens,1);assert.equal(acquired,1);assert.equal(released,1);
assert.equal(counts['KPI_TH_NV:read:1'],1,'Read summary header just once');
assert.equal(counts['KPI_TH_NV:read:2'],1,'Read summary body just once');
assert.equal(counts['DSGV:display'],1);
same(values('KPI_Logs').slice(0,3),[prior,previousB,previousLead]);
assert.equal(values('KPI_Logs').at(-1)[2],'QA-A');
assert.equal(values('KPI_Logs').at(-1)[9],a.diemDonVi);
assert.equal(values('KPI_TH_NV').length,2,'Legacy blank employee ID row upgraded in place');
checkSummary('KPI_TH_NV','QA-A',hNV,nv,a);
assert.equal(values('KPI_TH_NV')[0][hNV.indexOf('Lớp')],'1A');

reset();
assert.equal(ctx.kpiLuuDuLieu(req('QA-A','Alpha',nv,[])).success,true);
assert.equal(values('KPI_Logs').some(r=>r[1]===ky && r[2]==='QA-A'),false);
same(values('KPI_Logs'),[prior,previousB,previousLead]);
checkSummary('KPI_TH_NV','QA-A',hNV,nv,null);

reset();
let result=ctx.kpiTinhLai(ky,year);
assert.equal(result.success,true,result.message);
assert.match(result.message,/Đã tính lại 3 người/);
assert.equal(locked,false);assert.equal(acquired,1);assert.equal(released,1);
assert.equal(opens,1,'One workbook open for full recalc');
assert.equal(counts['KPI_Logs:read:2'],1,'One initial log scan for full recalc');
assert.equal(counts['DSGV:display'],1,'One roster scan for full recalc');
assert.equal(counts['KPI_TH_NV:read:1'],1,'One header read across same role');
assert.equal(counts['KPI_TH_NV:read:2'],1,'One summary body read across same role');
assert.equal(counts['KPI_TH_NT:read:1'],1);
same(values('KPI_Logs').slice(0,1),[prior]);
assert.deepEqual(values('KPI_Logs').slice(1).map(r=>r[2]),['QA-A','QA-B','QA-LEAD']);
assert.deepEqual(values('KPI_Logs').slice(1).map(r=>r[9]),[a.diemDonVi,a.diemDonVi,lr.diemDonVi]);
checkSummary('KPI_TH_NV','QA-A',hNV,nv,a);
checkSummary('KPI_TH_NV','QA-B',hNV,nv,a);
checkSummary('KPI_TH_NT','QA-LEAD',hLead,lead,lr);
console.log('KPI recalc 3 synthetic staff: workbook opens=1, log scans=1, roster scans=1, NV summary header/body reads=1/1; score results match');

reset();
sheets.KPI_Logs.rows.splice(2,0,removed);
result=ctx.kpiTinhLai(ky,year);
assert.equal(result.success,true);
assert.match(result.message,/Đã tính lại 3 người.*Lỗi: Removed/);
assert.equal(values('KPI_Logs').filter(r=>r[2]==='QA-REMOVED').length,1);
same(values('KPI_Logs').find(r=>r[2]==='QA-REMOVED'),removed);
checkSummary('KPI_TH_NV','QA-A',hNV,nv,a);
checkSummary('KPI_TH_NV','QA-B',hNV,nv,a);

reset();
// Legacy summary missing optional columns and in noncanonical order.
const legacyH=['HoTen','KyDanhGia','ChucVu','TongDiemKPI'];
sheets.KPI_TH_NV=mockSheet('KPI_TH_NV',[legacyH,['Alpha',ky,nv,42],['Prior',older,nv,77]]);
assert.equal(ctx.kpiLuuDuLieu(req()).success,true);
same(sheets.KPI_TH_NV.rows[0],hNV);
checkSummary('KPI_TH_NV','QA-A',hNV,nv,a);
assert.equal(values('KPI_TH_NV')[1][hNV.indexOf('TongDiemKPI')],77);
assert.equal(values('KPI_TH_NV')[1][hNV.indexOf('HoTen')],'Prior');
console.log('KPI preflight blocks log writes on missing dependencies; legacy migration, clear, mixed-role recalc and partial invalid-employee failure pass');
