// Isolated regression: no Apps Script connector or live workbook is used.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const year = '2627', selected = '2026-10-01', other = '2026-10-09';
const plain = x => JSON.parse(JSON.stringify(x));
let locked = false, failRead = false, failHoliday = false, omitLunch = false;
let failWrite = false, operations = [], timezoneCalls = 0;
const date = d => new Date(d + 'T12:00:00+07:00');
let records = [
  ['Dấu thời gian', 'Ngày', 'Họ và tên', 'Bộ phận', 'Lớp'],
  ['QA time', date(selected), 'QA Alpha', 'CSHS', '1A'],
  ['QA time', date(other), 'QA Other', 'QA', '9A']
];
const holidays = [['Dấu thời gian', 'Ngày', 'Lý do']];
function makeSheet(rows, isHoliday) {
  return {
    getLastRow: () => rows.length,
    getRange(r,c,h,w) {
      return {
        getValues() {
          if (isHoliday ? failHoliday : failRead) throw Error('Synthetic read failure');
          operations.push(['read',isHoliday ? 'holiday' : 'lunch']);
          return rows.slice(r-1,r-1+h).map(row => row.slice(c-1,c-1+w));
        },
        setValues(values) {
          assert.equal(locked, true);
          assert.equal(c,1);
          operations.push(['write',r,h]);
          if(failWrite) throw Error('Synthetic write failure');
          for(let i=0;i<h;i++) rows[r-1+i] = values[i].slice();
        },
        clearContent() {
          assert.equal(locked, true);
          assert.equal(c,1);
          assert.equal(r-1+h,rows.length, 'Only the unused tail may be cleared');
          operations.push(['clear',r,h]);
          rows.splice(r-1,h);
        }
      };
    }
  };
}
const book = {
  getSpreadsheetTimeZone() { timezoneCalls++; return 'Asia/Ho_Chi_Minh'; },
  getSheetByName(name) {
    if(name==='TrongTrua') return omitLunch ? null : makeSheet(records,false);
    if(name==='NgayNghiTrongTrua') return makeSheet(holidays,true);
    throw Error('Unexpected sheet '+name);
  },
  insertSheet(){ throw Error('Synthetic test must not create sheets'); }
};
const ctx = vm.createContext({
  Date,
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='CSHS_2627'?'QA ONLY':null})},
  SpreadsheetApp:{openById:id=>{ assert.equal(id,'QA ONLY'); return book; }},
  LockService:{getScriptLock:()=>({
    waitLock(){ assert.equal(locked,false); locked=true; },
    releaseLock(){ assert.equal(locked,true); locked=false; }
  })},
  Utilities:{
    formatDate:(d,tz)=>new Intl.DateTimeFormat('sv-SE',{timeZone:tz}).format(d),
    parseDate: d=>date(d.slice(0,10))
  }
});
for(const f of ['CoreUtils.gs','TrongTruaService.gs'])
  vm.runInContext(fs.readFileSync(f,'utf8'),ctx,{filename:f});

const load = () => plain(ctx.ttLayTheoKhoangNgay(selected, selected, year));
const before = load();
assert.equal(before[0].hoTen,'QA Alpha');
assert.equal(timezoneCalls,1,'All Date rows in the read use one timezone lookup');
assert.deepEqual(plain(ctx.ttLayTheoKhoangNgay('2026-10-02','2026-10-02',year)),[]);
omitLunch=true;
assert.deepEqual(load(),[]);
omitLunch=false;
failRead=true;
assert.throws(load,/Synthetic read failure/);
failRead=false;
holidays.push(['QA',date(other),'QA Holiday']);
failHoliday=true;
assert.throws(()=>ctx.ttLayNgayNghi(year),/Synthetic read failure/);
operations=[];
let result=ctx.ttLuuTheoKhoangNgay(selected,selected,year,before,before);
assert.equal(result.success,false);
assert.equal(operations.filter(o=>o[0]==='write'||o[0]==='clear').length,0);
failHoliday=false;

// Another editor updates the same day. The stale browser draft must not replace it.
records[1][4]='2A';
operations=[];
result=ctx.ttLuuTheoKhoangNgay(selected, selected, year, [], before);
assert.equal(result.conflict,true);
assert.equal(records[1][4],'2A');
assert.equal(operations.filter(o=>o[0]==='write'||o[0]==='clear').length,0);
assert.equal(operations.filter(o=>o[0]==='read'&&o[1]==='lunch').length,1);
const current = load();
const duplicateClass = {ngay:selected,hoTen:'QA Beta',boPhan:'QA',lop:'2A'};
operations=[];
result=ctx.ttLuuTheoKhoangNgay(selected,selected,year,[...current,duplicateClass],current);
assert.equal(result.success,true,'Duplicate class is advisory, never a server blocker');
assert.deepEqual(plain(result.danhSach),[...current,duplicateClass]);
assert.equal(records.find(r=>r[2]==='QA Other')[4],'9A');
assert.equal(operations.filter(o=>o[0]==='read'&&o[1]==='lunch').length,1,'Write reuses the single read');
assert.equal(operations.filter(o=>o[0]==='clear').length,0);
assert.equal(locked,false);

// A failed primary write must not clear the old data first.
const saved=load(), oldState=plain(records);
failWrite=true;
operations=[];
result=ctx.ttLuuTheoKhoangNgay(selected,selected,year,[duplicateClass],saved);
assert.equal(result.success,false);
assert.deepEqual(plain(records),oldState);
assert.equal(operations.some(o=>o[0]==='clear'),false);
failWrite=false;

// Intentional delete of a successfully loaded interval remains supported.
result=ctx.ttLuuTheoKhoangNgay(selected,selected,year,[],saved);
assert.equal(result.success,true);
assert.deepEqual(load(),[]);
assert.equal(records.length,2);
assert.equal(records[1][2],'QA Other');
assert.equal(locked,false);

// A holiday added after loading may not be saved as a work assignment.
holidays.push(['QA',date(selected),'QA new holiday']);
result=ctx.ttLuuTheoKhoangNgay(selected,selected,year,[duplicateClass],[]);
assert.equal(result.success,true);
assert.deepEqual(plain(result.danhSach),[]);
assert.match(result.message,/Đã bỏ qua 1 dòng/);
console.log('Lunch read errors, optimistic snapshot, single read, advisory duplicates, safe write order and actual saved rows passed');
