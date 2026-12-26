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

  R -->|google.script.run| C[Module services]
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
  SHEETS --> DNVT[Template_DNVT and monthly sheets]
  SHEETS --> KPI[KPI sheets]
```

## Entry and composition

- [Code.gs](Code.gs): `doGet()` creates the `Index` template.
- [CoreUtils.gs](CoreUtils.gs) routes spreadsheet access by school year.
- [UX_JS.html](UX_JS.html) tracks session summaries, drafts and primary request status.
- [Index.html](Index.html): root shell and menu. It uses `include()` to compose the header, CSS, and six feature pages.
- [Index_JS.html](Index_JS.html): page switching and lazy module initialization.
- [KpiConfig.gs](KpiConfig.gs): KPI formulas, point bases, score categories, and role configurations.
- [KpiService.gs](KpiService.gs): KPI sheet setup, employee lookup, scoring, recalculation, statistics, exports, and saving.
- [appsscript.json](appsscript.json): Apps Script runtime and spreadsheet/Drive/external-request permissions.

## Modules

The HTML file for each module includes its matching `_CSS.html` and `_JS.html` fragments. Use the service entry points below to trace calls from the browser.

| Module | Page | Service | Main read / write |
| --- | --- | --- | --- |
| Reports | [bao_cao](bao_cao.html) | [BaoCaoService](BaoCaoService.gs) | `bcLayDanhSach` / `bcLuuBaoCao` |
| Gate duty | [truc_cong](truc_cong.html) | [TrucCongService](TrucCongService.gs) | `tcLayDuLieu` / `tcLuuLich` |
| Personnel | [nhan_su](nhan_su.html) | [NhanSuService](NhanSuService.gs) | `nsLayDanhSach` / `nsLuu` |
| Lunch duty | [trong_trua](trong_trua.html) | [TrongTruaService](TrongTruaService.gs) | `ttLayTheoKhoangNgay` / `ttLuuTheoKhoangNgay` |
| Supplies | [dnvt](dnvt.html) | [DnvtService](DnvtService.gs) | `dvLayTheoThang` / `dvLuuDeNghi` |
| KPI | [kpi](kpi.html) | [KpiService](KpiService.gs) | `kpiKhoiTaoDuLieu` / `kpiLuuDuLieu` |

## Shared server core

### Academic-year routing

`moFileNamHoc(maNamHoc)` -> read `CSHS_<maNamHoc>` from Script Properties -> `SpreadsheetApp.openById`.

`laySheetNamHoc(maNamHoc, tenTab)` -> open the yearly file -> locate a named tab and throw a clear error if missing.

See [setup](README.md) for annual initialization with `kpiSetupSheets`, [KpiFormula.gs](KpiFormula.gs) for scoring rules and [KpiExport.gs](KpiExport.gs) for exports.

## Spreadsheet data model

| Tab / prefix | Purpose | Key fields |
|---|---|---|
| `BaoCao` | CSHS violation reports | timestamp, date, class, seven report categories |
| `TrucCong` | Gate-duty roster | weekday, date, Gate 1 pair, Gate 2 pair |
| `DSGV` | Personnel and class source | dynamic headers; conventionally includes Name, class, department |
| `DanhMucLoi` | Quick violation choices | six fixed category columns |
| `TrongTrua` | Lunch-duty attendance | timestamp, date, name, department, class |
| `NgayNghiTrongTrua` | configured holidays | date and reason |
| `Tháng <m>.<yy>` | monthly supply requests | fixed header structure plus item rows |
| `KPI_*` | KPI setup and summaries | employee/period data and per-role KPI columns |

## Runtime flow

1. `doGet()` returns the `Index` template.
2. The browser loads the root page and the shared academic-year selector.
3. `moChucNang(pageId, card)` switches pages and resumes drafts or initializes the selected module.
4. Client modules call server functions through `google.script.run`.
5. Server functions route to the selected year's spreadsheet via Script Properties.
6. Read operations render tables/cards/statistics; write operations append/update/delete sheet rows.
7. Export operations create temporary sheets, convert/download the result, then remove the temporary sheet.

## Important implementation conventions

- Academic year is passed explicitly as `maNamHoc` or a Sheet/period code.
- `schoolYears_()` builds the menu from valid, nonempty `CSHS_<code>` properties. See [setup](README.md).
- Module state lives in the current browser page. Session summaries reset on a confirmed year change or page reload.
- See [deployment and QA](DEPLOYMENT.md) for verification and recovery.
