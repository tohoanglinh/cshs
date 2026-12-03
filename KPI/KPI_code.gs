/**
 * KPI Generator — multi-category (NT / TT / Nvien), ZIP DOWNLOAD version
 * ============================================================
 * Same setup as before:
 * 1. New blank Google Sheet "KPI_Control" (in your KPI folder is fine).
 * 2. Extensions > Apps Script, paste this whole file in as Code.gs.
 * 3. Fill in the 6 IDs below.
 * 4. Save, reload KPI_Control. A "KPI" menu appears.
 * 5. Click KPI > Download NT / TT / Nvien (zip).
 *
 * DIFFERENCE FROM THE DRIVE VERSION:
 * Nothing permanent is created in Google Drive. Each employee file is
 * generated in a temporary folder just long enough to export it to real
 * .xlsx bytes, then the temp folder is deleted. You get a popup with a
 * "Download ZIP" button that saves straight to your computer's
 * Downloads folder — Drive stays exactly as clean as before you ran it.
 */

// ============ CONFIG — edit these to match your files ============

const CONFIGS = {
  NT: {
    templateId: '1c7kBJBjvnk3tGM_LMhhHiXW1Rte2leyTyNW2cWK10SY',
    dataId: '1gDjDkwuYgz50WGy4FwN-8g2mNjLfC7mzvn7k4JvXuSw',
    templateTab: 'Nhóm trưởng', // tab name inside KPI_CSHS_NT — adjust if different
    mapping: { name: 'D6', class: 'F7', month: 'I4' },
    scoreCells: [
      'N20', 'N21', 'N22', 'N23', 'N24', 'N25',   // A_KPI1 đến A_KPI6
      'N33', 'N34', 'N35', 'N36', 'N37', 'N38', 'N39', 'N40',  // B_KPI1 đến B_KPI8
    ],
  },
  TT: {
    templateId: '1gbAi2QW15Z3seAKC0yf4xH46cfTYqRWexox-8txVH_I',
    dataId: '12LzzfHk9luqaQr4Jp4uVSf_ctkeOFmfVcU5EV8gKh2c',
    templateTab: 'Tổ trưởng', // tab name inside KPI_CSHS_TT — adjust if different
    mapping: { name: 'D6', class: 'F7', month: 'I4' },
    scoreCells: [
      'N20', 'N21', 'N22', 'N23', 'N24', 'N25',   // A_KPI1 đến A_KPI6
      'N33', 'N34', 'N35', 'N36', 'N37', 'N38', 'N39', 'N40',  // B_KPI1 đến B_KPI8
    ],
  },
  Nvien: {
    templateId: '1lIyaZPxAjl4ovqJaPLFTd_HzJdLO5PHGpjC3zW801Yg',
    dataId: '1Oqpf-kBSVWe_bnBsAYb3utzI9QFx2Iq3oyiYl7_oapw',
    templateTab: 'Nhân viên',
    mapping: { name: 'D6', class: 'F7', month: 'I4' },
    scoreCells: [
      'N20', 'N21', 'N22', 'N23', 'N24',   // A_KPI1 đến A_KPI5
      'N32', 'N33', 'N34', 'N35', 'N36', 'N37', 'N38', 'N39',  // B_KPI1 đến B_KPI8
    ],
  },
};



const DATA_START_ROW = 3;
const DATA_MONTH_CELL = 'B1';

// ====================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('KPI')
    .addItem('Download NT (zip)', 'downloadNT')
    .addItem('Download TT (zip)', 'downloadTT')
    .addItem('Download Nvien (zip)', 'downloadNvien')
    .addSeparator()
    .addItem('Mở form nhập điểm', 'showFormLink')
    .addItem('Tạo tab tháng mới', 'createMonthTabs')
    .addItem('Áp lại công thức điểm cho một tab', 'applyFormulasMenu')
    .addItem('Cài đặt form (tạo QuyTac, NhatKy)', 'setupForm')
    .addToUi();
}

function downloadNT() { downloadKPI('NT'); }
function downloadTT() { downloadKPI('TT'); }
function downloadNvien() { downloadKPI('Nvien'); }

function downloadKPI(catKey) {
  const ui = SpreadsheetApp.getUi();
  const cfg = CONFIGS[catKey];

  if (cfg.templateId.indexOf('PASTE_') === 0 || cfg.dataId.indexOf('PASTE_') === 0) {
    ui.alert('Please set the templateId/dataId for "' + catKey + '" at the top of the script first.');
    return;
  }

  const tabResponse = ui.prompt(
    'Download ' + catKey + ' KPI files',
    'Which month tab in DanhSach_' + catKey + ' do you want to use? (e.g. 8.26)',
    ui.ButtonSet.OK_CANCEL
  );
  if (tabResponse.getSelectedButton() !== ui.Button.OK) return;
  const sheetName = tabResponse.getResponseText().trim();
  if (!sheetName) { ui.alert('No tab name entered.'); return; }

  const dataSS = SpreadsheetApp.openById(cfg.dataId);
  const dataSheet = dataSS.getSheetByName(sheetName);
  if (!dataSheet) {
    ui.alert('Tab "' + sheetName + '" not found in DanhSach_' + catKey + '.');
    return;
  }

  const monthValue = dataSheet.getRange(DATA_MONTH_CELL).getValue();
  let monthText;
  if (monthValue instanceof Date) {
    monthText = Utilities.formatDate(monthValue, Session.getScriptTimeZone(), 'MM/yyyy');
  } else {
    monthText = String(monthValue);
  }

  const lastRow = dataSheet.getLastRow();
  if (lastRow < DATA_START_ROW) {
    ui.alert('No employee rows found starting at row ' + DATA_START_ROW + '.');
    return;
  }

  const numCols = 2 + cfg.scoreCells.length;
  const range = dataSheet.getRange(DATA_START_ROW, 1, lastRow - DATA_START_ROW + 1, numCols);
  const rows = range.getValues().filter(r => r[0] !== '' && r[0] !== null);

  if (rows.length === 0) {
    ui.alert('No employees found (column A empty) on tab "' + sheetName + '".');
    return;
  }

  const confirm = ui.alert(
    'Download ' + catKey + ' KPI files',
    'Found ' + rows.length + ' people on tab "' + sheetName + '".\n' +
    'This will build a ZIP with ' + rows.length + ' files for you to download.\n' +
    'Nothing will be left behind in Drive. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  // Temporary folder — deleted at the end, win or fail
  const tempFolder = DriveApp.getRootFolder().createFolder('__kpi_temp_' + new Date().getTime());
  const templateFile = DriveApp.getFileById(cfg.templateId);
  const token = ScriptApp.getOAuthToken();

  const blobs = [];
  const log = [];
  let okCount = 0;

  try {
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const name = row[0];
      const lop = row[1];
      const scores = row.slice(2, 2 + cfg.scoreCells.length);
      const safeName = (lop + ' - ' + name).replace(/[\\\/:*?"<>|]/g, '_');

      try {
        const copiedFile = templateFile.makeCopy(safeName, tempFolder);
        const copiedSS = SpreadsheetApp.openById(copiedFile.getId());
        const sheet = copiedSS.getSheetByName(cfg.templateTab) || copiedSS.getSheets()[0];

        sheet.getRange(cfg.mapping.month).setValue(monthText);
        sheet.getRange(cfg.mapping.name).setValue(name);
        sheet.getRange(cfg.mapping.class).setValue(lop);
        for (let c = 0; c < cfg.scoreCells.length; c++) {
          sheet.getRange(cfg.scoreCells[c]).setValue(scores[c]);
        }
        SpreadsheetApp.flush();

        // Export this copy to real .xlsx bytes
        const exportUrl = 'https://docs.google.com/spreadsheets/d/' + copiedFile.getId() + '/export?format=xlsx';
        const resp = UrlFetchApp.fetch(exportUrl, { headers: { Authorization: 'Bearer ' + token } });
        blobs.push(resp.getBlob().setName(safeName + '.xlsx'));

        log.push('OK : ' + safeName);
        okCount++;
      } catch (e) {
        log.push('ERROR : ' + name + ' -> ' + e.message);
      }

      if (i % 5 === 0 || i === rows.length - 1) {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          (i + 1) + '/' + rows.length + ' : ' + name, 'Building ' + catKey + ' KPI files', 3
        );
      }
    }
  } finally {
    // Always clean up the temp copies, even if something failed above
    tempFolder.setTrashed(true);
  }

  if (blobs.length === 0) {
    ui.alert('No files were generated successfully. Nothing to download.\n\n' + log.join('\n'));
    return;
  }

  const zipName = catKey + '_' + sheetName + '.zip';
  const zipBlob = Utilities.zip(blobs, zipName);
  const base64 = Utilities.base64Encode(zipBlob.getBytes());

  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:16px;text-align:center;">' +
    '<p>Created ' + okCount + '/' + rows.length + ' files' +
    (okCount < rows.length ? ' (some errors — see below)' : '') + '.</p>' +
    '<a href="data:application/zip;base64,' + base64 + '" download="' + zipName + '" ' +
    'style="display:inline-block;padding:10px 22px;background:#4285f4;color:#fff;' +
    'text-decoration:none;border-radius:4px;font-weight:bold;">Download ' + zipName + '</a>' +
    (okCount < rows.length
      ? '<pre style="text-align:left;font-size:11px;margin-top:14px;white-space:pre-wrap;">' +
        log.filter(l => l.indexOf('ERROR') === 0).join('\n') + '</pre>'
      : '') +
    '</div>'
  ).setWidth(360).setHeight(okCount < rows.length ? 320 : 160);

  ui.showModalDialog(html, 'Download ' + catKey + ' KPI files');
}
