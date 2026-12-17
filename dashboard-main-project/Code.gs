var INSANOVA_CONFIG = {
  SHEET_NAME: 'Sheet1',
  LOGO_BPJS_ID: 'ISI_ID_LOGO_1',
  LOGO_INSANOVA_ID: 'ISI_ID_LOGO_2'
};

/**
 * Entry point Web App untuk Dashboard Monitoring Implementasi INSANOVA
 */
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Dashboard');
  return template.evaluate()
    .setTitle('Dashboard Portofolio INSANOVA')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Mengambil URL Web App aktif
 */
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

/**
 * Mengambil seluruh data Master Portofolio INSANOVA untuk Dashboard.html
 */
function getInsanovaDashboardData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(INSANOVA_CONFIG.SHEET_NAME) || ss.getSheets()[0];
  var tz = Session.getScriptTimeZone();

  if (!sheet) {
    return {
      generatedAt: Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH.mm.ss'),
      lastDataUpdate: '-',
      items: []
    };
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) {
    return {
      generatedAt: Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH.mm.ss'),
      lastDataUpdate: '-',
      items: []
    };
  }

  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var displayValues = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = values[0].map(function(h) { return String(h || '').trim().toLowerCase(); });

  var colIdx = {
    no: findColIndex_(headers, ['no']),
    tahun: findColIndex_(headers, ['tahun']),
    juara: findColIndex_(headers, ['juara']),
    namaInovasi: findColIndex_(headers, ['nama inovasi']),
    namaKelompok: findColIndex_(headers, ['nama kelompok']),
    namaTim: findColIndex_(headers, ['nama tim']),
    kanwil: findColIndex_(headers, ['kanwil']),
    status: findColIndex_(headers, ['status implementasi', 'status']),
    progres: findColIndex_(headers, ['overall progres', 'progres']),
    keterangan: findColIndex_(headers, ['keterangan']),
    charter: findColIndex_(headers, ['project charter']),
    linkCharter: findColIndex_(headers, ['link charter']),
    materi: findColIndex_(headers, ['materi insanova', 'materi']),
    linkDashboard: findColIndex_(headers, ['link dashboard', 'dashboard']),
    phase: findColIndex_(headers, ['current phase', 'phase']),
    nextAction: findColIndex_(headers, ['next action']),
    pic: findColIndex_(headers, ['pic']),
    dueDate: findColIndex_(headers, ['due date']),
    riskLevel: findColIndex_(headers, ['risk level', 'risk']),
    lastUpdated: findColIndex_(headers, ['last updated'])
  };

  var items = [];
  var latestUpdateStr = '';

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var disp = displayValues[r];

    var namaInovasi = colIdx.namaInovasi > -1 ? String(disp[colIdx.namaInovasi] || '').trim() : '';
    if (!namaInovasi) continue;

    var rawStatus = colIdx.status > -1 ? String(disp[colIdx.status] || '').trim() : '';
    var progresPct = parsePercent_(colIdx.progres > -1 ? row[colIdx.progres] : 0);
    var normStatus = normalizeStatus_(rawStatus, progresPct);

    var rawCharter = colIdx.charter > -1 ? String(disp[colIdx.charter] || '').trim().toLowerCase() : '';
    var charterStatus = normalizeCharterStatus_(rawCharter);

    var linkCharterVal = colIdx.linkCharter > -1 ? String(disp[colIdx.linkCharter] || '').trim() : '';
    var linkMateriVal = colIdx.materi > -1 ? String(disp[colIdx.materi] || '').trim() : '';
    var linkDashboardVal = colIdx.linkDashboard > -1 ? String(disp[colIdx.linkDashboard] || '').trim() : '';
    var lastUpd = colIdx.lastUpdated > -1 ? String(disp[colIdx.lastUpdated] || '').trim() : '';
    if (lastUpd) latestUpdateStr = lastUpd;

    items.push({
      no: colIdx.no > -1 ? String(disp[colIdx.no] || r).trim() : String(r),
      tahun: colIdx.tahun > -1 ? String(disp[colIdx.tahun] || '').trim() : '-',
      juara: colIdx.juara > -1 ? String(disp[colIdx.juara] || '').trim() : '-',
      namaInovasi: namaInovasi,
      namaKelompok: colIdx.namaKelompok > -1 ? String(disp[colIdx.namaKelompok] || '').trim() : '-',
      namaTim: colIdx.namaTim > -1 ? String(disp[colIdx.namaTim] || '').trim() : '-',
      kanwil: colIdx.kanwil > -1 ? String(disp[colIdx.kanwil] || '').trim() : '-',
      status: normStatus,
      progresPct: progresPct,
      keterangan: colIdx.keterangan > -1 ? String(disp[colIdx.keterangan] || '').trim() : '',
      charterStatus: charterStatus,
      charterRaw: rawCharter,
      linkCharter: linkCharterVal,
      materiInsanova: linkMateriVal,
      linkDashboard: linkDashboardVal,
      currentPhase: colIdx.phase > -1 ? String(disp[colIdx.phase] || '').trim() : '-',
      nextAction: colIdx.nextAction > -1 ? String(disp[colIdx.nextAction] || '').trim() : '-',
      pic: colIdx.pic > -1 ? String(disp[colIdx.pic] || '').trim() : '-',
      dueDate: colIdx.dueDate > -1 ? formatDisplayDate_(row[colIdx.dueDate], disp[colIdx.dueDate], tz) : '-',
      riskLevel: normalizeRiskLevel_(colIdx.riskLevel > -1 ? String(disp[colIdx.riskLevel] || '').trim() : 'Medium'),
      lastUpdated: lastUpd
    });
  }

  return {
    generatedAt: Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH.mm.ss'),
    lastDataUpdate: getSpreadsheetLastUpdated_(ss.getId(), tz),
    items: items
  };
}

/**
 * Mengambil file logo Nama Instansi & INSANOVA langsung dari Google Drive
 */
function getBrandLogos() {
  var result = { bpjs: '', insanova: '' };
  try {
    var fileBpjs = DriveApp.getFileById(INSANOVA_CONFIG.LOGO_BPJS_ID);
    var blobBpjs = fileBpjs.getBlob();
    result.bpjs = 'data:' + blobBpjs.getContentType() + ';base64,' + Utilities.base64Encode(blobBpjs.getBytes());
  } catch (e) {
    Logger.log('Gagal memuat logo BPJS: ' + e.message);
  }

  try {
    var fileInsanova = DriveApp.getFileById(INSANOVA_CONFIG.LOGO_INSANOVA_ID);
    var blobInsanova = fileInsanova.getBlob();
    result.insanova = 'data:' + blobInsanova.getContentType() + ';base64,' + Utilities.base64Encode(blobInsanova.getBytes());
  } catch (e) {
    Logger.log('Gagal memuat logo INSANOVA: ' + e.message);
  }

  return result;
}

/* ============================================================================
 * HELPER FUNCTIONS
 * ============================================================================ */

function findColIndex_(headers, candidates) {
  for (var c = 0; c < candidates.length; c++) {
    var cand = candidates[c].toLowerCase();
    for (var i = 0; i < headers.length; i++) {
      if (headers[i] === cand || headers[i].indexOf(cand) === 0) return i;
    }
  }
  return -1;
}

function parsePercent_(val) {
  if (typeof val === 'number') {
    if (val === 0) return 0;
    return val <= 1 ? Math.round(val * 10000) / 100 : Math.round(val * 100) / 100;
  }
  var s = String(val || '0').replace('%', '').replace(',', '.').trim();
  var n = parseFloat(s);
  return isNaN(n) ? 0 : Math.round(n * 100) / 100;
}

function normalizeStatus_(rawStatus, progresPct) {
  var s = String(rawStatus || '').toLowerCase().trim();
  if (s === 'completed' || s === 'selesai' || s === 'done' || progresPct >= 100) return 'Completed';
  if (s === 'blocked' || s === 'terhambat' || s === 'hold') return 'Blocked';
  if (s === 'in progress' || s === 'on-going' || s === 'ongoing' || progresPct > 0) return 'In Progress';
  return 'Not Started';
}

function normalizeCharterStatus_(raw) {
  var s = String(raw || '').toLowerCase().trim();
  if (s === 'ada' || s === 'yes' || s === 'sudah') return 'Ada';
  if (s === 'belum' || s === 'no' || s === 'tidak ada') return 'Belum';
  return 'Tidak Wajib';
}

function normalizeRiskLevel_(raw) {
  var s = String(raw || '').toLowerCase().trim();
  if (s.indexOf('crit') > -1) return 'Critical';
  if (s.indexOf('high') > -1 || s.indexOf('tinggi') > -1) return 'High';
  if (s.indexOf('low') > -1 || s.indexOf('rendah') > -1) return 'Low';
  return 'Medium';
}

function formatDisplayDate_(rawVal, dispVal, tz) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, tz, 'dd MMM yyyy');
  }
  return String(dispVal || '-').trim();
}

function getSpreadsheetLastUpdated_(fileId, tz) {
  var lastUpd = DriveApp.getFileById(fileId).getLastUpdated();
  var bulan = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var d = Utilities.formatDate(lastUpd, tz, 'dd');
  var m = bulan[parseInt(Utilities.formatDate(lastUpd, tz, 'M'), 10) - 1];
  var y = Utilities.formatDate(lastUpd, tz, 'yyyy');
  return d + ' ' + m + ' ' + y;
}