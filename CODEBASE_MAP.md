# CSHS Codebase Map

## System architecture

```mermaid
flowchart TD
  U[Teacher / browser] --> I[Index.html]
  I -->|Index_JS| N[Navigation]
  N --> R[Reports CSHS]
  N --> G[Gate Duty]
  N --> P[Personnel]
  N --> L[Lunch Duty]
  N --> D[Supply Requests]
  N --> K[KPI]

  R -->|google.script.run| C[Code.gs]
  G -->|google.script.run| C
  P -->|google.script.run| C
  L -->|google.script.run| C
  D -->|google.script.run| C
  K -->|google.script.run| KS[KpiService.gs]

  C --> CF[moFileNamHoc]
  C --> SHEETS[(Google Sheets per academic year)]
  KS --> CF
  KS --> SHEETS
  CF --> PROP[(Script Properties CSHS_2627 / CSHS_2728)]

  SUBGRAPH[Spreadsheet tabs]
  SHEETS --> B[BaoCao]
  SHEETS --> TC[TrucCong]
  SHEETS --> TT[TrongTrua]
  SHEETS --> DSGV[DSGV]
  SHEETS --> DM[DanhMucLoi]
  SHEETS --> DNVT[DeNghiVatTu]
  SHEETS --> KPI[KPI sheets]
```

## Entry and composition

- [Code.gs](C:\Users\tohoa\Downloads\gitworks\cshs\Code.gs): `doGet()` creates the `Index` template. It also owns all shared spreadsheet access and most server operations.
- [Index.html](C:\Users\tohoa\Downloads\gitworks\cshs\Index.html): root shell and menu. It uses `include()` to compose the header, CSS, and six feature pages.
- [Index_JS.html](C:\Users\tohoa\Downloads\gitworks\cshs\Index_JS.html): page switching and lazy module initialization.
- [KpiConfig.gs](C:\Users\tohoa\Downloads\gitworks\cshs\KpiConfig.gs): KPI formulas, point bases, score categories, and role configurations.
- [KpiService.gs](C:\Users\tohoa\Downloads\gitworks\cshs\KpiService.gs): KPI sheet setup, employee lookup, scoring, recalculation, statistics, exports, and saving.
- [appsscript.json](C:\Users\tohoa\Downloads\gitworks\cshs\appsscript.json): Apps Script runtime and spreadsheet/Drive/external-request permissions.

## Modules

| Module | UI entry | Main client functions | Server functions |
|---|---|---|---|
| CSHS reports | `bao_cao_cshs.html` | `luuBaoCao`, `tracuuData`, `taiThongKe`, `taiFileBaoCao`, `xoaBaoCao` | `luuBaoCao`, `layDanhSachLop`, `layDanhMucLoi`, `layDanhSachBaoCao`, `layThongKe`, `xuatFileBaoCaoChuan` |
| Gate duty | `truc_cong.html` | `taiDuLieuTuSheet`, `suaPhanCong`, `luuPhanCong`, `kiemTraTrungTen` | `layDuLieuTrucCong`, `luuLichTrucCong`, `layDanhSachGVTheoSheet` |
| Personnel | `nhan_su.html` | `taiDanhSachGV`, search/filter, dynamic form, save/delete | `layDanhSachGVTheoSheet`, `luuNhanSuToSheet`, `xoaNhanSuFromSheet` |
| Lunch duty | `trong_trua.html` | date/range selection, attendance editing, absence days, monthly statistics/export | `layDSGVChoTrongTrua`, `layTrongTruaTheoKhoangNgay`, `layTrongTruaTheoThang`, `luuTrongTruaTheoKhoangNgay`, `them/xoaNgayNghiTrongTrua`, `xuatFileTrongTruaChuan` |
| Supply requests | `dnvt.html` | budget, pending items, saved items, edit/delete, statistics, export | `layDeNghiVatTuTheoThang`, `luuNganSachDuTruDNVT`, `luuDeNghiVatTu`, `sua/xoaMatHangDNVT`, `thongKeDNVT`, `xuatFileDNVT` |
| KPI | `KpiPage.html` | `kpiKhoiTao`, employee/period selection, score entry, exports, recalculation, statistics | `getKpiInitialData`, `getEmployeeKpiByPeriod`, `saveKpiData`, `kpiThongKe`, `kpiTinhLai`, `kpiXuat...` |

## Shared server core

### Academic-year routing

`moFileNamHoc(maNamHoc)` -> read `CSHS_<maNamHoc>` from Script Properties -> `SpreadsheetApp.openById`.

`laySheetNamHoc(maNamHoc, tenTab)` -> open the yearly file -> locate a named tab and throw a clear error if missing.

### Reports

`luuBaoCao` writes a 10-column row to `BaoCao`.

`layDanhSachBaoCao` reads, filters, reverses, and formats report cards.

`layThongKe` counts violations and classes; `layDanhSachLop` discovers classes from `DSGV`.

`layDanhMucLoi` maps six fixed categories from `DanhMucLoi`.

`xuatFileBaoCaoChuan` creates a temporary sheet and returns an export/download descriptor.

### Personnel

`layDanhSachGVTheoSheet` reads dynamic `DSGV` headers and data.

`luuNhanSuToSheet` updates a row or appends a new person.

`xoaNhanSuFromSheet` deletes a person row.

### Gate duty

`layDuLieuTrucCong` combines `TrucCong` and `DSGV`.

`luuLichTrucCong` appends or replaces the selected week's records.

### Lunch duty

Date helpers and attendance helpers manage `TrongTrua` and an optional holiday sheet.

Range operations iterate dates, exclude weekends and holidays, and write or update attendance rows.

### Supply requests

Monthly sheets are named `DNVT_<YYYY>_<MM>` and are created on demand.

Budget, spent amount, remaining amount, item CRUD, statistics, and exports are coordinated through `layHoacTaoSheetDNVT` and related helpers.

## KPI function map

```mermaid
flowchart LR
  UI[KpiPage.html] --> I[getKpiInitialData]
  UI --> E[getEmployeeKpiByPeriod]
  UI --> S[saveKpiData]
  UI --> T[kpiThongKe]
  UI --> R[kpiTinhLai]
  UI --> X[kpiXuat...]

  I --> D[kpiDocDSGV]
  I --> P[kpiDanhSachKy]
  I --> SH[kpiLaySheet/setupKpiSheets]

  E --> DNV[kpiDocNhanVienDayDu]
  E --> CFG[KPI_CONFIG]

  S --> CAL[kpiTinhDiemServer]
  S --> RULE[kpiKiemTraRangBuoc]
  S --> WRITE[kpiXuatBangTongHop]

  CAL --> FORM[kpiDanhGiaCongThuc]
  CAL --> CFG
  RULE --> CFG

  T --> ROW[kpiTimDongTH]
  R --> CAL
  X --> TEMPLATE[kpiXuatMauNhanVien]
  X --> GROUP[kpiXuatKhoiNhanVien]
  X --> FINAL[kpiXuatBangTongHop]
```

## Spreadsheet data model

| Tab / prefix | Purpose | Key fields |
|---|---|---|
| `BaoCao` | CSHS violation reports | timestamp, date, class, six report categories |
| `TrucCong` | Gate-duty roster | weekday, date, Gate 1 pair, Gate 2 pair |
| `DSGV` | Personnel and class source | dynamic headers; conventionally includes Name, class, department |
| `DanhMucLoi` | Quick violation choices | six fixed category columns |
| `TrongTrua` | Lunch-duty attendance | timestamp, date, name, department, class |
| holiday / lunch-duty control sheet | configured holidays | date and reason |
| `DNVT_<YYYY>_<MM>` | monthly supply requests | fixed header structure plus item rows |
| `KPI_*` | KPI setup and summaries | employee/period data and per-role KPI columns |

## Runtime flow

1. `doGet()` returns the `Index` template.
2. The browser loads the root page and the shared academic-year selector.
3. `moChucNang(pageId)` switches pages and invokes each module's initialization function.
4. Client modules call server functions through `google.script.run`.
5. Server functions route to the selected year's spreadsheet via Script Properties.
6. Read operations render tables/cards/statistics; write operations append/update/delete sheet rows.
7. Export operations create temporary sheets, convert/download the result, then remove the temporary sheet.

## Important implementation conventions

- Academic year is passed explicitly as `maNamHoc` or a Sheet/period code.
- `2627` and `2728` are the built-in UI years; adding a new year requires a `CSHS_<code>` Script Property and a matching dropdown option.
- UI state is mostly global JavaScript variables inside included HTML fragments.
- Unsaved-change warnings are implemented in Gate Duty, Lunch Duty, and Supply Requests.
- SweetAlert2 is used for confirmations and success/error feedback.
- Spreadsheet tabs are per-year; temporary export sheets are cleaned up after download.
