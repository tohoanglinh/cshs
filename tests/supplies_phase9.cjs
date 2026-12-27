// Phase 9 - synthetic DNVT regression and Sheets-call budget (no real workbook access).
const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const source = process.env.DNVT_SOURCE || fs.readFileSync('DnvtService.gs','utf8');
const core = process.env.DNVT_CORE || fs.readFileSync('CoreUtils.gs','utf8');
const client = process.env.DNVT_CLIENT || fs.readFileSync('dnvt_JS.html','utf8');
const clone = value => JSON.parse(JSON.stringify(value));
const year = '2627';
const headers = ['TT','Tên mặt hàng','ĐVT','Số lượng','Đơn giá','Thành tiền','Ghi chú'];
const blank = () => Array(7).fill('');
const labels = [['Chi phí ngân sách dự kiến','',''],['Số tiền đã chi','',''],['Ngân sách còn lại','','']];
function month(items,total) {
  return [...clone(labels), [...headers], ...clone(items), ['TỔNG','','','','',total,'']];
}
function makeRuntime(sourceCode) {
  const rows = {
    Template_DNVT: [['Chi phí ngân sách dự kiến','','500000']],
    'Tháng 9.26': month([[1,'QA Prev','Tờ',1,2000,2000,'']],2000),
    'Tháng 10.26': month(Array.from({length:100},(_,i)=>[i+1,i===0||i===1?'QA Same':'QA Item '+i,'Tờ',i+1,100,(i+1)*100,'QA '+i]).concat([blank()]),505000),
    'Tháng 11.26': month([[1,'QA Future','Tờ',1,900,900,'']],900)
  };
  const calls = {opens:0, read:{}, single:{}, write:{}, deletes:0, formulas:[], lock:0};
  const inc = (obj,key) => { obj[key] = (obj[key]||0)+1; };
  function sheet(name) {
    const rowData = rows[name];
    function a1Col(col) {
      let text = '';
      while(col>0){ col--; text=String.fromCharCode(65+col%26)+text; col=Math.floor(col/26); }
      return text;
    }
    function getRange(r,c,h=1,w=1) {
      assert.ok(r>=1 && c>=1 && h>=1 && w>=1);
      const get = () => Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>rowData[r+i-1]?.[c+j-1] ?? ''));
      function put(array) {
        assert.equal(array.length,h); assert.ok(array.every(line=>line.length===w));
        inc(calls.write,name);
        array.forEach((line,i)=>line.forEach((value,j)=>{
          if (!rowData[r+i-1]) rowData[r+i-1]=[];
          rowData[r+i-1][c+j-1]=value;
        }));
      }
      return {
        getValues(){inc(calls.read,name);return get();},
        getValue(){inc(calls.single,name);return get()[0][0];},
        setValues:put,setValue(v){put([[v]]);},
        clearContent(){put(Array.from({length:h},()=>Array(w).fill('')));},
        getMergedRanges(){return r>=1&&r<=3&&c===1 ? [{getLastColumn:()=>2}] : [];},
        getA1Notation(){return a1Col(c)+r;},
        setFormula(formula){
          calls.formulas.push(formula);
          const m=/^=SUM\(([A-Z]+)(\d+):[A-Z]+(\d+)\)$/.exec(formula);
          assert.ok(m && m[1]==='F',formula);
          const from=Number(m[2]),to=Number(m[3]);
          put([[rowData.slice(from-1,to).reduce((sum,row)=>sum+Number(row[5]||0),0)]]);
        },
      };
    }
    return {
      getName:()=>name,getLastRow:()=>rowData.length,getLastColumn:()=>Math.max(...rowData.map(r=>r.length)),getMaxColumns:()=>26,
      getRange,deleteRow(i){calls.deletes++;rowData.splice(i-1,1);},
    };
  }
  const book = {getSheetByName:name=>rows[name]?sheet(name):null,getSheets:()=>Object.keys(rows).map(sheet)};
  const ctx = vm.createContext({
    PropertiesService:{getScriptProperties:()=>({getProperty:key=>key==='CSHS_2627'?'QA':null})},
    SpreadsheetApp:{openById:id=>{assert.equal(id,'QA');calls.opens++;return book;},flush(){}},
    Session:{getScriptTimeZone:()=> 'Asia/Ho_Chi_Minh'},
    LockService:{getScriptLock:()=>({waitLock(){calls.lock++;}, releaseLock(){}})},
    Utilities:{},
    Logger:{log(){}}
  });
  vm.runInContext(core,ctx);
  vm.runInContext(sourceCode,ctx);
  return {ctx,rows,calls};
}
const {ctx,rows,calls}=makeRuntime(source);
const callStart = process.hrtime.bigint();
const initial=ctx.dvLayTheoThang(year,'2026-10');
const ms=Number(process.hrtime.bigint()-callStart)/1e6;
assert.equal(initial.daTonTai,true);
assert.equal(initial.danhSach.length,100);
assert.equal(initial.tong,505000);
assert.equal(initial.nganSach.budget,500000);
assert.equal(initial.nganSach.daChi,507000);
assert.equal(initial.nganSach.conLai,-7000);
assert.equal(initial.danhSach[0].tenMatHang,'QA Same');
assert.equal(initial.danhSach[99].thanhTien,10000);
assert.equal(initial.danhSach[0].ghiChu,'QA 0');
assert.equal(rows['Tháng 10.26'][0][2],'500.000 đ');
assert.equal(rows['Tháng 10.26'][1][2],'507.000 đ');
assert.equal(rows['Tháng 10.26'][2][2],'-7.000 đ');
const firstReads=(calls.read['Tháng 10.26']||0)+(calls.single['Tháng 10.26']||0);
assert.equal(calls.opens,1,'One workbook open per monthly load');
assert.equal(firstReads,1,'One monthly values read independent of item count');
assert.equal(calls.read['Tháng 9.26'],1,'One snapshot for earlier month');
assert.equal(calls.read['Tháng 11.26']||0,0,'No future month read for current budget');
console.log('DNVT optimized 100 items: '+firstReads+' current-month values reads, '+calls.opens+' workbook open');
if (process.env.DNVT_BASELINE) {
  const base=makeRuntime(process.env.DNVT_BASELINE);
  const t=process.hrtime.bigint();
  const legacy=base.ctx.dvLayTheoThang(year,'2026-10');
  const baseMs=Number(process.hrtime.bigint()-t)/1e6;
  assert.deepEqual(clone(initial.nganSach),clone(legacy.nganSach));
  assert.deepEqual(clone(initial.danhSach.map(({dauVet,...row})=>row)),clone(legacy.danhSach));
  console.log('DNVT baseline 100 items: '+((base.calls.read['Tháng 10.26']||0)+(base.calls.single['Tháng 10.26']||0))+' current-month values reads, '+base.calls.opens+' workbook opens; simulated adapter elapsed '+baseMs.toFixed(2)+' → '+ms.toFixed(2)+' ms (not live latency)');
}
// A second user changes non-name fields; stale edit/delete must fail before mutations.
const updatedItem={tenMatHang:'QA Changed',dvt:'Tờ',soLuong:5,donGia:100,ghiChu:'edit'};
const oldToken=initial.danhSach[0].dauVet;
const prevWrites=calls.write['Tháng 10.26'];
rows['Tháng 10.26'][4][3]=9;
assert.equal(ctx.dvSuaMatHang(year,'2026-10',0,updatedItem,'QA Same',oldToken).success,false);
assert.equal(ctx.dvXoaMatHang(year,'2026-10',0,oldToken).success,false);
assert.equal(ctx.dvXoaMatHang(year,'2026-10',0).success,false);
assert.equal(calls.write['Tháng 10.26'],prevWrites);
assert.equal(calls.deletes,0);
rows['Tháng 10.26'][4][3]=1;
const current=ctx.dvLayTheoThang(year,'2026-10');
assert.equal(ctx.dvXoaMatHang(year,'2026-10',0,current.danhSach[0].dauVet).success,true);
assert.equal(rows['Tháng 10.26'][4][6],'QA 1','second same-name item stays');
assert.equal(ctx.dvSuaMatHang(year,'2026-10',0,updatedItem,'QA Same',oldToken).success,false);
const second=ctx.dvLayTheoThang(year,'2026-10');
assert.equal(second.danhSach.length,99);
assert.equal(ctx.dvSuaMatHang(year,'2026-10',0,updatedItem,'QA Same',second.danhSach[0].dauVet).success,true);
assert.deepEqual(rows['Tháng 10.26'][4],[1,'QA Changed','Tờ',5,100,500,'edit']);
assert.equal(ctx.dvLuuDeNghi({maNamHoc:year,thangSuDung:'2026-10',danhSachMatHang:[{tenMatHang:'QA New',dvt:'Tờ',soLuong:2,donGia:200,ghiChu:'batch'}]}).success,true);
const final=ctx.dvLayTheoThang(year,'2026-10');
assert.equal(final.danhSach.length,100);
assert.equal(final.danhSach[99].tenMatHang,'QA New');
assert.equal(final.tong,505600);
assert.equal(final.nganSach.daChi,507600);
assert.ok(calls.formulas.every(f=>/^=SUM\(F5:F\d+\)$/.test(f)),'Total formula unchanged');
const stats=ctx.dvThongKe(year);
assert.equal(stats.success,true);
assert.equal(stats.thang[1].soMatHang,100);
assert.equal(stats.thang[1].tong,final.tong);
assert.equal(stats.tongDaChi,508500);
assert.equal(ctx.dvLayTheoThang(year,'2027-08').daTonTai,false);
assert.equal(ctx.dvLayTheoThang(year,'2026-08').daTonTai,false);
assert.match(ctx.dvLayTheoThang(year,'2026-08').loi,/năm học/i);
// Additional parity across the calendar-year boundary, blanks and malformed sheets.
const parity=makeRuntime(source);
parity.rows.Template_DNVT[0][2]='100000';
delete parity.rows['Tháng 10.26'];
delete parity.rows['Tháng 11.26'];
parity.rows['Tháng 9.26']=month([[1,'QA Sep','Tờ',2,500,1000,'']],1000);
parity.rows['Tháng 12.26']=month([[1,'QA Dec A','Tờ',2,3000,6000,'A'],blank(),['','  ','','','','',''],
  [2,'QA Dec B','Hộp',1,1500,1500,'']],7500);
parity.rows['Tháng 1.27']=month([[1,'QA Jan','Gói',3,3000,9000,'']],9000);
const dec=parity.ctx.dvLayTheoThang(year,'2026-12');
assert.equal(dec.tong,7500);
assert.deepEqual(clone(dec.danhSach.map(row=>[row.tenMatHang,row.soLuong,row.donGia,row.thanhTien,row.ghiChu])),
  [['QA Dec A',2,3000,6000,'A'],['QA Dec B',1,1500,1500,'']]);
assert.equal(dec.nganSach.daChi,8500);
assert.equal(dec.nganSach.conLai,91500);
const jan=parity.ctx.dvLayTheoThang(year,'2027-01');
assert.equal(jan.tong,9000);
assert.equal(jan.nganSach.daChi,17500);
assert.equal(jan.nganSach.conLai,82500);
const missing=parity.ctx.dvLayTheoThang(year,'2026-11');
assert.equal(missing.daTonTai,false);
assert.equal(missing.loi,undefined);
assert.equal(missing.danhSach.length,0);
parity.rows['Tháng 11.26']=[...clone(labels),headers,[1,'QA Invalid footer','Tờ',1,1100,1100,'']];
const broken=parity.ctx.dvLayTheoThang(year,'2026-11');
assert.equal(broken.daTonTai,false);
assert.ok(broken.loi && broken.loi.includes('TỔNG'),'Malformed existing sheet surfaces a load error');
const later=parity.ctx.dvLayTheoThang(year,'2026-12');
assert.ok(later.loi && later.loi.includes('Tháng 11.26'),'Malformed PRIOR month must not silently undercount cumulative expense');
assert.equal(parity.ctx.dvThongKe(year).success,false,'Annual statistics fail rather than show understated total');
const untouched=clone(parity.rows['Tháng 12.26']);
const deletePrior=parity.ctx.dvXoaMatHang(year,'2026-12',0,dec.danhSach[0].dauVet);
assert.equal(deletePrior.success,false);
assert.match(deletePrior.message,/Tháng 11.26/);
assert.equal(parity.ctx.dvSuaMatHang(year,'2026-12',0,updatedItem,'QA Dec A',dec.danhSach[0].dauVet).success,false);
assert.equal(parity.ctx.dvLuuDeNghi({maNamHoc:year,thangSuDung:'2026-12',danhSachMatHang:[updatedItem]}).success,false);
assert.deepEqual(parity.rows['Tháng 12.26'],untouched,'Malformed prior month blocks all writes before changing chosen month');
delete parity.rows['Tháng 11.26'];
assert.equal(parity.ctx.dvLayTheoThang(year,'2026-12').nganSach.daChi,8500,'Missing prior month is allowed');
assert.equal(parity.ctx.dvThongKe(year).success,true);
// Client must pass the same full token to both mutators; syntax check.
new vm.Script(client.replace(/<\/?script>/g,''));
assert.ok(client.includes('.dvXoaMatHang(namHoc, thang, idx, item.dauVet)'));
assert.ok(client.includes('item.tenMatHang, item.dauVet'));
console.log('DNVT synthetic conflict guards, edit/delete/add, formula and month/year totals passed');
