/**
 * sheets-kpi-dashboard — Google Apps Script template.
 *
 * Purpose: import the CSV exports produced by `sheets-kpi` (one CSV per
 * sheet: data.csv, kpi_by_month.csv, kpi_by_category.csv,
 * kpi_by_region.csv, top_products.csv) into a Google Sheets workbook,
 * and optionally start from a formatted template spreadsheet.
 *
 * Setup (one time):
 *   1. Create a Drive folder (e.g. "Sheets KPI Exports") and upload or
 *      sync the CSV files exported by `sheets-kpi dashboard ... --sheets-dir exports/`
 *      (or by `sheets-kpi demo`) into that folder.
 *   2. Optionally create a template spreadsheet with a formatted
 *      "Dashboard" sheet (KPI cards + charts). Copy its file ID into
 *      TEMPLATE_SPREADSHEET_ID below. Leave it blank to start from the
 *      active spreadsheet instead.
 *   3. In Google Sheets: Extensions > Apps Script, paste this file as
 *      Code.gs, set CONFIG values, then reload the spreadsheet. A
 *      "KPI Dashboard" menu appears from onOpen().
 *   4. Run KPI Dashboard > Import KPI Sheets (importKpiSheets) after
 *      every refresh of the CSV exports, or
 *      KPI Dashboard > Create Dashboard from Template to clone the
 *      template workbook.
 *
 * All network access is DriveApp / SpreadsheetApp only — no external APIs.
 */

var CONFIG = {
  // Folder (by name or ID) holding the exported CSVs. Prefer the ID:
  // DriveApp.getFolderById(EXPORTS_FOLDER_ID) is unambiguous.
  EXPORTS_FOLDER_ID: '',
  EXPORTS_FOLDER_NAME: 'Sheets KPI Exports',
  // Optional template spreadsheet file ID (DriveApp.makeCopy is used to
  // clone it). Leave '' to import into the active spreadsheet.
  TEMPLATE_SPREADSHEET_ID: '',
  // SpreadsheetApp sheet names created/replaced on import.
  SHEETS: {
    'data.csv': 'Data',
    'kpi_by_month.csv': 'KPI_by_Month',
    'kpi_by_category.csv': 'KPI_by_Category',
    'kpi_by_region.csv': 'KPI_by_Region',
    'top_products.csv': 'Top_Products'
  }
};

/** Adds the "KPI Dashboard" menu when the spreadsheet opens. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('KPI Dashboard')
    .addItem('Import KPI Sheets', 'importKpiSheets')
    .addItem('Create Dashboard from Template', 'createDashboardFromTemplate')
    .addToUi();
}

/** Resolves the exports folder via DriveApp (ID first, then name). */
function getExportsFolder_() {
  if (CONFIG.EXPORTS_FOLDER_ID) {
    return DriveApp.getFolderById(CONFIG.EXPORTS_FOLDER_ID);
  }
  var folders = DriveApp.getFoldersByName(CONFIG.EXPORTS_FOLDER_NAME);
  if (!folders.hasNext()) {
    throw new Error('Exports folder not found: ' + CONFIG.EXPORTS_FOLDER_NAME);
  }
  return folders.next();
}

/** Returns the sheet with this name, creating it if needed. */
function getOrCreateSheet_(spreadsheet, name) {
  var sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
  }
  return sheet;
}

/** Writes parsed CSV rows into a sheet with a formatted header. */
function importCsvText_(csvText, sheet) {
  var rows = Utilities.parseCsv(csvText);
  sheet.clearContents();
  if (rows.length === 0) {
    return 0;
  }
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  var header = sheet.getRange(1, 1, 1, rows[0].length);
  header.setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, rows[0].length);
  return rows.length;
}

/**
 * Imports every CSV in the exports folder into the active spreadsheet,
 * one sheet per CSV (see CONFIG.SHEETS). Uses DriveApp to read files
 * and SpreadsheetApp to write them.
 */
function importKpiSheets() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var folder = getExportsFolder_();
  var imported = [];

  var files = folder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    var fileName = file.getName();
    var sheetName = CONFIG.SHEETS[fileName];
    if (!sheetName) {
      continue;
    }
    var csvText = file.getBlob().getDataAsString('UTF-8');
    var sheet = getOrCreateSheet_(spreadsheet, sheetName);
    var rowCount = importCsvText_(csvText, sheet);
    imported.push(sheetName + ' (' + rowCount + ' rows)');
  }

  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Imported: ' + (imported.join(', ') || 'no matching CSV files'),
    'KPI Dashboard',
    5
  );
}

/**
 * Clones the template spreadsheet (DriveApp.makeCopy) into the exports
 * folder, opens the copy with SpreadsheetApp, and imports the KPI CSVs
 * into it. Configure TEMPLATE_SPREADSHEET_ID first.
 */
function createDashboardFromTemplate() {
  if (!CONFIG.TEMPLATE_SPREADSHEET_ID) {
    SpreadsheetApp.getUi().alert(
      'Set CONFIG.TEMPLATE_SPREADSHEET_ID to the template spreadsheet file ID first.'
    );
    return;
  }
  var folder = getExportsFolder_();
  var template = DriveApp.getFileById(CONFIG.TEMPLATE_SPREADSHEET_ID);
  var copy = template.makeCopy('Sales KPI Dashboard — 2026', folder);
  var spreadsheet = SpreadsheetApp.openById(copy.getId());

  var files = folder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    var sheetName = CONFIG.SHEETS[file.getName()];
    if (!sheetName) {
      continue;
    }
    var sheet = getOrCreateSheet_(spreadsheet, sheetName);
    importCsvText_(file.getBlob().getDataAsString('UTF-8'), sheet);
  }
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Dashboard created: ' + copy.getName(),
    'KPI Dashboard',
    5
  );
}
