const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const rows = JSON.parse(fs.readFileSync('tests/synthetic.json', 'utf8'));
const counts = {read:0, write:0};
const sheets = {};
for (const [name, data] of Object.entries(rows)) {
  sheets[name] = {
    getName:()=>name, getParent:()=>book, getLastRow:()=>data.length,
    getLastColumn:()=>Math.max(...data.map(r=>r.length)),
    getDataRange(){return this.getRange(1,1,data.length,this.getLastColumn())},
    getRange(r,c,h=1,w=1){
      const read=()=>{counts.read++;return Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>data[r+i-1]?.[c+j-1]??''));};
      return {getValues:read,getDisplayValues:()=>read().map(row=>row.map(String)),
        setValues(v){counts.write++;v.forEach((row,i)=>row.forEach((v,j)=>data[r+i-1][c+j-1]=v))},
        setValue(v){counts.write++;data[r-1][c-1]=v;}};
    },
    appendRow(r){counts.write++;data.push(r);},
    deleteRow(i){counts.write++;data.splice(i-1,1);}
  };
}
const book={getSheetByName:n=>sheets[n],getSpreadsheetTimeZone:()=> 'Asia/Ho_Chi_Minh'};
const ctx=vm.createContext({
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='CSHS_2627'?'qa':null})},
  SpreadsheetApp:{openById(id){assert.equal(id,'qa');return book}},
  LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
  Session:{getScriptTimeZone:()=> 'Asia/Ho_Chi_Minh'},
  Utilities:{formatDate(d,tz,p){const iso=new Intl.DateTimeFormat('sv-SE',{timeZone:tz}).format(d);return p==='dd/MM/yyyy'?iso.split('-').reverse().join('/'):iso}},
});
for(const f of ['CoreUtils','TrucCongService','NhanSuService','BaoCaoService'])
  vm.runInContext(fs.readFileSync(f+'.gs','utf8'),ctx);
const y='2627';
assert.deepEqual(Array.from(ctx.tcKhoangHienThi_('2026-10-01',y)),['2026-10-01','2026-10-02']);
assert.deepEqual(Array.from(ctx.tcKhoangHienThi_('2027-08-30',y)),['2027-08-30','2027-08-31']);
assert.deepEqual(Array.from(ctx.tcKhoangHienThi_('2026-09-05',y)),['2026-09-05','2026-09-06','2026-09-07','2026-09-08','2026-09-09']);
rows.TrucCong.push(['Thứ 2','2026-10-05','QA Other','','','']);
const gate=ctx.tcLayDuLieu('2026-10-01',y);
assert.equal(gate.lichTruc.length,1);
assert.equal(ctx.tcLayDuLieu('2026-08-31',y).loi.includes('ngoài năm học'),true);
const changed={...gate.lichTruc[0],c1_p1:'QA replacement'};
rows.TrucCong[1][2]='QA other session';
const oldWrite=counts.write;
assert.equal(ctx.tcLuuLich([changed],y,gate.lichTruc).success,false);
assert.equal(counts.write,oldWrite);
assert.equal(rows.TrucCong[1][2],'QA other session');
const fresh=ctx.tcLayDuLieu('2026-10-01',y);
assert.equal(ctx.tcLuuLich([changed],y,fresh.lichTruc).success,true);
assert.equal(rows.TrucCong[1][2],'QA replacement');
const employee=ctx.nsLayDanhSach(y);
const snap={headers:employee.headers,values:employee.data[0].values};
assert.equal(ctx.nsKiemTraDong_(sheets.DSGV,2,snap),true);
const original=rows.DSGV[1][0];
rows.DSGV[1][0]='QA khác';
const beforeStaffWrite=counts.write;
assert.equal(ctx.nsLuu(y,snap.values,2,snap).success,false);
assert.equal(ctx.nsXoa(y,2,snap).success,false);
assert.equal(counts.write,beforeStaffWrite);
rows.DSGV[1][0]=original;
assert.equal(ctx.nsLuu(y,snap.values,2,snap).success,true);
const reportRow=['QA timestamp','2026-10-01','1A','QA A','','','','','',''];
rows.BaoCao.push(reportRow);
const f={maNamHoc:y,tuNgay:'2026-10-01',denNgay:'2026-10-01',lop:'1A'};
const reports=ctx.bcLayDanhSach(f);
assert.equal(reports.length,1);
reportRow[3]='QA changed';
const beforeReportWrite=counts.write;
assert.equal(ctx.bcXoaMot(reports[0].rowIndex,y,reports[0].rowSnapshot).success,false);
assert.equal(ctx.bcXoaTheoBoLoc(f,[reports[0].rowSnapshot]).success,false);
assert.equal(counts.write,beforeReportWrite);
const now=ctx.bcLayDanhSach(f);
assert.equal(ctx.bcXoaMot(now[0].rowIndex,y,now[0].rowSnapshot).success,true);
assert.equal(ctx.bcLayDanhSach(f).length,0);
delete sheets.BaoCao;
assert.throws(()=>ctx.bcLayDanhSach(f),/Không thể tải báo cáo/);
assert.ok(ctx.bcLayThongKe(f).loi);
console.log('Phase 9 Gate week payload, stale gate/staff/report writes rejected, successful fresh operations and read errors passed');

// Browser-controller tests use a synthetic DOM and callback scheduler.
// No network, production or real user records.
const callbacks=[];
let year='2627'; const fakeEls={};
const el=id=>fakeEls[id]||(fakeEls[id]={value:'',innerHTML:'',style:{},disabled:false,textContent:'',replaceChildren(){this.innerHTML=''}});
const client=vm.createContext({
  document:{getElementById:el,querySelectorAll:()=>[],querySelector:()=>null,head:{appendChild(){}},createElement:()=>({remove(){}})},
  uxStates:{},maNamHocHienTai:()=>year,
  exprEval:{Parser:class{}},Swal:{fire(){}},
  google:{script:{run:{withSuccessHandler(ok){return {withFailureHandler(fail){this.fail=fail;return this},kpiLayTheoKy(id,ky,y){callbacks.push({ok,fail:this.fail,id,ky,y})}}}}}},
});
for(const f of ['kpi_JS.html','nhan_su_JS.html'])
  vm.runInContext(fs.readFileSync(f,'utf8').split('<script>')[1].split('</script>')[0],client);
client.kpiVe=()=>{}; client.kpiLoi=()=>{};
el('kpiKy').value='Tháng 10/2026';
client.kpiChon={maNV:'QA001',chucVu:'Nhân viên'};
client.kpiTaiDuLieu();
assert.equal(client.kpiDaTai,false);
assert.equal(client.kpiDangTai,true);
client.kpiChon=null;
client.kpiTaiDuLieu();
callbacks[0].ok({success:true,items:[{nhomKPI:'A',noiDung:'QA'}]});
assert.equal(client.kpiDaTai,false,'obsolete response after deselect is ignored');
client.kpiChon={maNV:'QA001',chucVu:'Nhân viên'};
client.kpiTaiDuLieu();
year='2728';client.uxStates={};
callbacks[1].ok({success:true,items:[]});
assert.equal(client.kpiDaTai,false,'obsolete year response is ignored');
client.kpiTaiDuLieu();
callbacks[2].fail({message:'QA temporary read failure'});
assert.equal(client.kpiDaTai,false,'read failure blocks save');
assert.equal(client.kpiDangTai,false);
client.kpiTaiDuLieu();
callbacks[3].ok({success:true,items:[]});
assert.equal(client.kpiDaTai,true,'verified empty list allows save');

// The personnel tab no longer requests Chart.js during initial HTML load;
// one concurrent on-demand request per browser session, with retry on failure.
assert.ok(!fs.readFileSync('nhan_su.html','utf8').includes('chart.js@4'));
(async()=>{
  let scripts=[];
  client.document.head.appendChild=s=>scripts.push(s);
  const first=client.nsEnsureChart_(), second=client.nsEnsureChart_();
  assert.equal(first,second);assert.equal(scripts.length,1);
  scripts[0].onerror();
  await assert.rejects(first,/Không thể tải biểu đồ/);
  const retry=client.nsEnsureChart_();
  assert.equal(scripts.length,2);
  client.Chart=function(){};scripts[1].onload();
  await retry;await client.nsEnsureChart_();
  assert.equal(scripts.length,2);
  console.log('Phase 9 KPI failed/obsolete read guard and lazy Chart.js retry/deduplicate passed');
})().catch(e=>{console.error(e);process.exitCode=1});
