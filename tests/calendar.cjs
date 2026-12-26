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
JSON.parse(fs.readFileSync('appsscript.json'));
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
  getElementById: id => id === 'globalSelectNamHoc' ? select : {replaceChildren(){}},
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
console.log('Calendar, write guards, syntax and manifest passed',process.env.TZ);
