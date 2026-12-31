const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
let props = {CSHS_2728:'b', CSHS_2627:'a', CSHS_2828:'bad', CSHS_2930:' '};
const ctx = vm.createContext({
  Session: { getScriptTimeZone: () => 'Asia/Ho_Chi_Minh' },
  PropertiesService: { getScriptProperties: () => ({getProperties: () => props}) },
  Utilities: {formatDate: (date, timeZone) =>
    new Intl.DateTimeFormat('sv-SE', {timeZone}).format(date)},
  LockService: {getScriptLock: () => ({waitLock(){}, releaseLock(){}})}
});
for (const f of fs.readdirSync('.')) {
  if (f.endsWith('.gs')) new vm.Script(fs.readFileSync(f,'utf8'), {filename:f});
  if (f.endsWith('_JS.html')) new vm.Script(fs.readFileSync(f,'utf8').split('<script>')[1].split('</script>')[0], {filename:f});
}
const manifest = JSON.parse(fs.readFileSync('appsscript.json'));
assert.deepEqual(manifest.webapp,{executeAs:'USER_DEPLOYING',access:'MYSELF'});
assert.ok(manifest.oauthScopes.includes('https://www.googleapis.com/auth/userinfo.email'));
vm.runInContext(fs.readFileSync('Code.gs','utf8'),ctx);
ctx.Session.getEffectiveUser = () => {throw Error('Never reveal effective user')};
ctx.Session.getActiveUser = () => ({getEmail:()=>' qa.account@example.test '});
assert.equal(ctx.cshsActiveUserEmail_(),'qa.account@example.test');
ctx.Session.getActiveUser = () => ({getEmail:()=>''});
assert.equal(ctx.cshsActiveUserEmail_(),'');
ctx.Session.getActiveUser = () => {throw Error('not authorized')};
assert.equal(ctx.cshsActiveUserEmail_(),'');

for (const f of ['CoreUtils','KpiService','BaoCaoService','TrongTruaService','DnvtService','TrucCongService'])
  vm.runInContext(fs.readFileSync(f+'.gs','utf8'),ctx);
const periods = ctx.kpiDanhSachKy('2627');
assert.equal(periods.length,12);
assert.equal(periods[0],'Tháng 9/2026');
assert.equal(periods[3],'Tháng 12/2026');
assert.equal(periods[4],'Tháng 1/2027');
assert.equal(periods[11],'Tháng 8/2027');
assert.throws(()=>ctx.requirePeriod_('2627','Tháng 9/2027'));
ctx.requireDate_('2627','2026-09-01','2027-08-31');
ctx.requireDate_('2728','2028-02-29');
for (const d of ['2026-08-31','2027-09-01','2027-02-29','2026-09-31','2026-9-1',''])
  assert.throws(()=>ctx.requireDate_('2627',d));
assert.throws(()=>ctx.requireMonth_('2627','2027-09'));
assert.throws(()=>ctx.requireDate_('2627','2027-01-01','2026-12-31'));
assert.throws(()=>ctx.namHocKhoangNam('2628'));
assert.equal(ctx.schoolYears_().length,2);
assert.equal(ctx.schoolYears_().filter(y=>y.selected).length,1);
props = {};
assert.equal(ctx.schoolYears_().length,0);
const ss = {getSpreadsheetTimeZone:()=> 'Asia/Ho_Chi_Minh'};
for (const [hour,expected] of [[16,'2026-08-31'],[17,'2026-09-01']])
  assert.equal(ctx.layNgayDangYYYYMMDD(vm.runInContext("new Date(Date.UTC(2026,7,31,"+hour+"))",ctx),ss),expected);
let opened = false;
ctx.moFileNamHoc = () => {opened = true; throw Error()};
assert.equal(ctx.bcXoaTheoBoLoc({maNamHoc:'2627'}).success,false);
assert.equal(ctx.tcLuuLich([{ngay:'2027-09-01'}],'2627').success,false);
assert.equal(ctx.ttThemNgayNghi('2027-02-29','2027-03-01','','2627').success,false);
assert.equal(ctx.dvXoaMatHang('2627','2026-08',0).success,false);
assert.equal(opened,false);
const select = {value:'2627',selectedOptions:[{dataset:{start:'2026-09-01',end:'2027-08-31',date:'2026-09-01'}}]};
const fields = [{id:'tcTuNgay',type:'date'},{id:'dvThang',type:'month'},{id:'filterTuNgay',type:'date'}];
ctx.document = {
  getElementById: id => id === 'globalSelectNamHoc' ? select : id === 'sidebarModules' ? null : {replaceChildren(){}},
  querySelectorAll: query => query.startsWith('input') ? fields : [],
  addEventListener(){}
};
ctx.uxResetYear = () => {};
ctx.window = {confirm:()=>true};
for (const fn of ['bcResetForm','bcChuyenTab','dvRenderDanhSachCho_','dvChuyenTab','ttChuyenTab','nsChuyenTab','kpiChonTab']) ctx[fn]=()=>{};
for (const f of ['Shared_JS.html','Index_JS.html'])
  vm.runInContext(fs.readFileSync(f,'utf8').split('<script>')[1].split('</script>')[0],ctx);
assert.equal(fields[0].value,'2026-09-01');
assert.equal(fields[1].max,'2027-08');
select.value='2728';
select.selectedOptions[0].dataset={start:'2027-09-01',end:'2028-08-31',date:'2028-02-29'};
select.onchange();
assert.equal(fields[0].value,'2028-02-28');
assert.equal(fields[1].value,'2028-02');
assert.equal(fields[2].value,'2028-02-01');
// Cancel a gate-duty week change: the date picker must describe the
// existing table, while the locally edited assignment stays untouched.
const gateDate = {value:'2026-12-14'};
const gateInput = {value:'QA draft', getAttribute:()=> 'QA original', classList:{toggle(){}}};
ctx.document = {
  getElementById: id => id === 'tcTuNgay' ? gateDate : null,
  querySelectorAll: selector => selector === '.tc-select' ? [gateInput] : [],
  querySelector: selector => selector === '#tcTableBody tr' ? {
    getAttribute: name => name === 'data-ngay' ? '2026-12-21' : null
  } : null
};
vm.runInContext(fs.readFileSync('truc_cong_JS.html','utf8').split('<script>')[1].split('</script>')[0],ctx);
let weekLoads = 0;
ctx.tcTaiDuLieu = () => {weekLoads++};
let confirmWeek = false;
ctx.Swal = {fire:()=>({then: callback => callback({isConfirmed:confirmWeek})})};
ctx.tcKiemTraDoiTuan();
assert.equal(gateDate.value,'2026-12-21','Cancel must restore the displayed week');
assert.equal(gateInput.value,'QA draft');
assert.equal(weekLoads,0);
// Confirming the same change must still load the selected week.
gateDate.value = '2026-12-14';
confirmWeek = true;
ctx.tcKiemTraDoiTuan();
assert.equal(gateDate.value,'2026-12-14');
assert.equal(weekLoads,1);
// Without changes there is no confirmation and the selected week loads.
gateInput.value = 'QA original';
gateDate.value = '2026-12-07';
ctx.Swal.fire = () => {throw new Error('Unexpected confirmation')};
ctx.tcKiemTraDoiTuan();
assert.equal(gateDate.value,'2026-12-07');
assert.equal(weekLoads,2);
// Adjacent calendar weeks respect partial first/last weeks and cross years.
const targetWeek = (value, direction) => ctx.tcTuanLienKe_(direction,{value,min:'2026-09-01',max:'2027-08-31'});
assert.equal(targetWeek('2026-09-01',-1),'');
assert.equal(targetWeek('2026-09-01',1),'2026-09-07');
assert.equal(targetWeek('2026-09-07',-1),'2026-09-01');
assert.equal(targetWeek('2026-12-30',1),'2027-01-04');
assert.equal(targetWeek('2027-01-04',-1),'2026-12-28');
assert.equal(targetWeek('2027-08-30',1),'');
assert.equal(targetWeek('2027-08-30',-1),'2027-08-23');
// Delayed report lookup must never render an old year's row indices using
// the currently selected year; the UI's delete action uses those indices.
const reportEls = {
  filterTuNgay:{value:'2026-12-01'}, filterDenNgay:{value:'2026-12-26'},
  filterLop:{value:'Tất cả lớp'}, listBaoCao:{innerHTML:''},
  paginationBox:{style:{}}, countText:{innerText:''}
};
ctx.document = {getElementById:id=>reportEls[id]};
let qaYear = '2627';
ctx.maNamHocHienTai = () => qaYear;
ctx.uxStates = {};
const reportRequests = [];
ctx.google = {script:{run:{withSuccessHandler(ok){
  const handle = {ok, withFailureHandler(fail){this.fail=fail;return this;},
    bcLayDanhSach(filter){reportRequests.push({ok,fail:this.fail,filter});}};
  return handle;
}}}};
vm.runInContext(fs.readFileSync('bao_cao_JS.html','utf8').split('<script>')[1].split('</script>')[0],ctx);
let renderedReports = 0;
ctx.bcRenderTrang = () => {renderedReports++};
ctx.bcTraCuuData();
assert.equal(reportRequests[0].filter.maNamHoc,'2627');
qaYear = '2728';
ctx.uxStates = {}; // uxResetYear replaces this object
reportEls.filterTuNgay.value = '2027-12-01';
reportEls.filterDenNgay.value = '2027-12-26';
ctx.bcTraCuuData();
reportRequests[0].ok([{rowIndex:10,lop:'QA old'}]);
assert.equal(renderedReports,0,'Old-year lookup must not render');
reportRequests[1].ok([{rowIndex:2,lop:'QA current'}]);
assert.equal(renderedReports,1);
assert.equal(ctx.bcCurrentData[0].lop,'QA current');
ctx.bcTraCuuData();
ctx.bcTraCuuData();
reportRequests[2].ok([{rowIndex:11,lop:'QA old filter'}]);
assert.equal(renderedReports,1,'Superseded lookup must not render');
reportRequests[3].ok([{rowIndex:3,lop:'QA new filter'}]);
assert.equal(renderedReports,2);
assert.equal(ctx.bcCurrentData[0].lop,'QA new filter');
ctx.bcTraCuuData();
assert.equal(ctx.bcCurrentData.length,0,'Old report rows must be cleared during loading');
reportRequests[4].fail('QA offline');
assert.match(reportEls.listBaoCao.innerHTML,/Không thể tải báo cáo/);
assert.equal(renderedReports,2);
console.log('Calendar, write guards, syntax and manifest passed',process.env.TZ);

// KPI exports must never trash another project's files, legacy files or
// unmarked files, even when Drive returns them in a matching search.
vm.runInContext(fs.readFileSync('KpiExport.gs','utf8'),ctx);
ctx.ScriptApp = {getScriptId:()=> 'qa_script'};
const prefix = ctx.kpiTienToFileTam_(), marker = ctx.kpiNhanFileTam_();
const trashed = [];
const items = [
  {name:prefix+'own', desc:marker, age:3600001},
  {name:prefix+'fresh', desc:marker, age:1000},
  {name:'tmp_KPI_other_script_old', desc:'CSHS KPI temporary export: other_script', age:7200000},
  {name:prefix+'unmarked', desc:'', age:7200000},
  {name:'tmp_KPI_legacy', desc:'', age:7200000},
  {name:'not-a-temp-'+prefix+'own',desc:marker,age:7200000}
];
ctx.DriveApp = {searchFiles(query) {
  assert.ok(query.includes(prefix));
  let i=0;
  return {hasNext:()=>i<items.length,next(){
    const x=items[i++];
    return {getName:()=>x.name,getDescription:()=>x.desc,
      getDateCreated:()=>new Date(Date.now()-x.age),setTrashed:v=>{assert.equal(v,true);trashed.push(x.name);}};
  }};
}};
assert.equal(ctx.kpiDonFileTam_(),1);
assert.deepEqual(trashed,[prefix+'own']);
let mode = null;
ctx.PropertiesService = {getScriptProperties:()=>({getProperty:key=>{
  assert.equal(key,'KPI_EXPORT_TEMPLATE_SOURCE');return mode;
}})};
let targetTab=null;
ctx.moFileNamHoc = y=>{assert.equal(y,'2627');return {
  getId:()=> 'synthetic-qa-book', getSheetByName:name=>name===targetTab?{getSheetId:()=>42}:null
}};
assert.equal(ctx.kpiCauHinhMauXuat_('Nhân viên','2627'),ctx.KPI_MAU_XUAT['Nhân viên']);
mode='YEAR_WORKBOOK';
assert.throws(()=>ctx.kpiCauHinhMauXuat_('Nhân viên','2627'),/Thiếu tab mẫu KPI/);
targetTab='KPI_Mau_NV';
const qaCfg=ctx.kpiCauHinhMauXuat_('Nhân viên','2627');
assert.equal(qaCfg.fileId,'synthetic-qa-book');
assert.equal(qaCfg.gid,42);
assert.equal(qaCfg.dongA,ctx.KPI_MAU_XUAT['Nhân viên'].dongA);
assert.notEqual(ctx.KPI_MAU_XUAT['Nhân viên'].fileId,qaCfg.fileId);
mode='unknown';
assert.throws(()=>ctx.kpiCauHinhMauXuat_('Nhân viên','2627'),/Nguồn mẫu KPI không hợp lệ/);
console.log('KPI export project isolation and fail-closed QA template routing passed');

// Lunch conflicts are advisory: distinct names, same day and normalized class.
// The warning uses escaped names and disappears when the conflict is corrected.
// The monthly table counts unique days and sorts by count, then full Vietnamese name.
vm.runInContext(fs.readFileSync('trong_trua_JS.html','utf8').split('<script>')[1].split('</script>')[0],ctx);
const ttEls = {
  ttTkThang:{value:'2026-10'}, ttTkTomTat:{innerHTML:''}, ttTkBang:{innerHTML:''},
  ttTkCanhBao:{hidden:true, innerHTML:'', replaceChildren(){this.innerHTML='';}}
};
ctx.document = {getElementById:id=>ttEls[id]};
const ttDay = (ngay, people) => ({ngay:'2026-10-'+ngay,
  danhSach:people.map(([hoTen,lop])=>({hoTen,lop,boPhan:'QA'}))});
const ttMonthData = [
  ttDay('01',[['QA Beta','1A'],['QA Zeta','1 a'],['QA An','2A'],['  QA AN  ','2a']]),
  ttDay('02',[['QA Zeta','3A'],['QA Beta','4A'],['QA An','5A']]),
  ttDay('05',[['QA Zeta','3A'],['QA C','4A']])
];
const conflicts = ctx.ttPhatHienTrungLop_(ctx.ttDanhSachPhangThang_(ttMonthData));
assert.equal(conflicts.length,1);
assert.equal(conflicts[0].ngay,'2026-10-01');
assert.equal(conflicts[0].lop,'1A');
assert.equal(conflicts[0].nguoi.size,2);
ctx.ttTkDuLieu = ctx.ttTongHopThongKe_(ttMonthData);
ctx.ttRenderThongKe_();
assert.equal(ttEls.ttTkCanhBao.hidden,false);
assert.match(ttEls.ttTkCanhBao.innerHTML,/Warning.*1 trường hợp/);
assert.match(ttEls.ttTkCanhBao.innerHTML,/QA Beta, QA Zeta/);
assert.deepEqual(Array.from(ttEls.ttTkBang.innerHTML.matchAll(/<td class="tt-tk-c2">([^<]+)<\/td>/g),m=>m[1]).slice(0,-1),
  ['QA Zeta','QA An','QA Beta','QA C']);
assert.deepEqual(Array.from(ttEls.ttTkBang.innerHTML.matchAll(/<td class="tt-tk-tong">(\d+)<\/td>/g),m=>m[1]),['3','2','2','1']);
assert.equal((ttEls.ttTkBang.innerHTML.match(/tt-lop-trung/g)||[]).length,2);
ttMonthData[0].danhSach[1].lop = '7A';
ctx.ttTkDuLieu = ctx.ttTongHopThongKe_(ttMonthData);
ctx.ttRenderThongKe_();
assert.equal(ttEls.ttTkCanhBao.hidden,true);
assert.equal(ttEls.ttTkCanhBao.innerHTML,'');
assert.doesNotMatch(ttEls.ttTkBang.innerHTML,/tt-lop-trung/);
console.log('Lunch advisory conflict detection, highlighting and monthly order passed');

// The exact same ordered rows and totals feed Excel, including multiple
// classes on one day and legacy assignments with a missing class.
const excelData = [
  ttDay('01',[['QA Beta','1A'],['QA Zeta','1 a'],['QA An','2A'],['  QA AN  ','2B']]),
  ttDay('02',[['QA Zeta','3A'],['QA Beta',''],['QA An','5A']]),
  ttDay('05',[['QA Zeta','3A'],['QA C','4A']])
];
const excelStats = ctx.ttTongHopThongKe_(excelData);
const excelRows = JSON.parse(JSON.stringify(ctx.ttDongExcel_(excelStats, [
  {key:'2026-10-01'}, {key:'2026-10-02'}, {key:'2026-10-05'}
])));
assert.deepEqual(excelRows,[
  [1,'QA Zeta','QA','1 a','3A','3A',3,3],
  [2,'QA An','QA','2A, 2B','5A','',2,2],
  [3,'QA Beta','QA','1A','✔','',2,2],
  [4,'QA C','QA','','','4A',1,1]
]);
mode='YEAR_WORKBOOK';
assert.equal(ctx.ttDungMauPcnQA_(),true);
mode=null;
assert.equal(ctx.ttDungMauPcnQA_(),false);
mode='wrong';
assert.throws(()=>ctx.ttDungMauPcnQA_(),/Cấu hình nguồn mẫu xuất không hợp lệ/);
console.log('Lunch Excel row ordering, totals, multi-class cells and QA source routing passed');


// Lookup filters are conjunctive on each assignment, ignore Vietnamese
// accents and class-code spacing, and never alter the source/month cache.
const lookupData = [
  {ngay:'2026-10-01',ngayHienThi:'01/10/2026',danhSach:[
    {hoTen:'Đỗ Thị QA',boPhan:'Y tế',lop:'4 A1'},
    {hoTen:'QA Beta',boPhan:'CSHS',lop:'5A'}
  ]},
  {ngay:'2026-10-02',ngayHienThi:'02/10/2026',danhSach:[
    {hoTen:'Đỗ Thị QA',boPhan:'CSHS',lop:'5A'},
    {hoTen:'QA Missing',lop:''}
  ]}
];
const beforeLookup = JSON.stringify(lookupData);
function lookupFilter(hoTen,boPhan,lop) {
  return JSON.parse(JSON.stringify(ctx.ttLocDanhSachThang_(lookupData,{hoTen,boPhan,lop})));
}
assert.equal(lookupFilter('','','').coLoc,false);
assert.equal(lookupFilter(' do  thi ','','').danhSach.length,2);
assert.equal(lookupFilter('','y TE','').danhSach.length,1);
assert.equal(lookupFilter('','',' 4a1 ').danhSach.length,1);
const exactLookup = lookupFilter('DO THI','y te','4 a1');
assert.deepEqual(exactLookup.danhSach,[{
  ngay:'2026-10-01',ngayHienThi:'01/10/2026',
  danhSach:[lookupData[0].danhSach[0]],tongNguoi:2
}]);
assert.equal(lookupFilter('QA Beta','y te','').danhSach.length,0);
assert.equal(lookupFilter('Đỗ Thị','CSHS','4A1').danhSach.length,0);
assert.equal(lookupFilter('QA Missing','','').danhSach.length,1);
assert.equal(lookupFilter('  ','','').coLoc,false);
assert.equal(JSON.stringify(lookupData),beforeLookup);
console.log('Lunch lookup: combined filters, normalization, missing fields and immutable cache passed');
