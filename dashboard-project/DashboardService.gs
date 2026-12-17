var DASHBOARD_SHEETS = {
  TIMELINE: 'TIMELINE',
  LOG_HARIAN: 'Log Harian',
  REKAP_PIVOT: 'Rekap Pivot',
  RISK: 'Risk Register',
  ISSUE: 'Issue Log update'
};

/**
 * Mengambil seluruh payload data untuk Dashboard.html
 */
function getDashboardData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = Session.getScriptTimeZone();

  var timelineData = parseTimelineData_(ss.getSheetByName(DASHBOARD_SHEETS.TIMELINE));
  var logHarianData = parseLogHarianData_(ss.getSheetByName(DASHBOARD_SHEETS.LOG_HARIAN), timelineData.items);
  var riskData = parseRiskData_(ss.getSheetByName(DASHBOARD_SHEETS.RISK));
  var issueData = parseIssueData_(ss.getSheetByName(DASHBOARD_SHEETS.ISSUE));

  return {
    generatedAt: Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH:mm') + ' WIB',
    timeline: timelineData,
    logHarian: logHarianData,
    risks: riskData,
    issues: issueData
  };
}

/**
 * 1. Membaca & mem-parsing tab TIMELINE (A1:R27)
 * Mendukung Scorecard, Progres Keseluruhan, Progres per Fase, Durasi, & Filter
 */
function parseTimelineData_(sheet) {
  if (!sheet) return { items: [], faseSummary: [], meta: {} };
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) return { items: [], faseSummary: [], meta: {} };

  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var displayValues = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = values[0].map(function(h) { return String(h || '').trim().toLowerCase(); });

  var colIdx = {
    no: findColIndex_(headers, ['no']),
    fase: findColIndex_(headers, ['fase']),
    aktivitas: findColIndex_(headers, ['fase / aktivitas', 'aktivitas']),
    raci: findColIndex_(headers, ['acuan raci', 'raci']),
    pic: findColIndex_(headers, ['pic']),
    mulai: findColIndex_(headers, ['mulai']),
    selesai: findColIndex_(headers, ['selesai']),
    status: findColIndex_(headers, ['status']),
    tanggal: findColIndex_(headers, ['tanggal']),
    target: findColIndex_(headers, ['target progres']),
    aktual: findColIndex_(headers, ['aktual progres']),
    catatan: findColIndex_(headers, ['keterangan / catatan', 'keterangan', 'catatan']),
    aktualFase: findColIndex_(headers, ['aktual per fase']),
    mulaiProyek: findColIndex_(headers, ['mulai proyek']),
    selesaiProyek: findColIndex_(headers, ['selesai proyek']),
    totalDurasi: findColIndex_(headers, ['total durasi']),
    sudahBerjalan: findColIndex_(headers, ['sudah berjalan']),
    sisaHari: findColIndex_(headers, ['sisa hari'])
  };

  // Meta Durasi Proyek (Baris 2 kolom N:R)
  var meta = {
    mulaiProyek: colIdx.mulaiProyek > -1 ? String(displayValues[1][colIdx.mulaiProyek] || '').trim() : '',
    selesaiProyek: colIdx.selesaiProyek > -1 ? String(displayValues[1][colIdx.selesaiProyek] || '').trim() : '',
    totalDurasi: colIdx.totalDurasi > -1 ? parseNumber_(values[1][colIdx.totalDurasi]) : 0,
    sudahBerjalan: colIdx.sudahBerjalan > -1 ? parseNumber_(values[1][colIdx.sudahBerjalan]) : 0,
    sisaHari: colIdx.sisaHari > -1 ? parseNumber_(values[1][colIdx.sisaHari]) : 0
  };

  var items = [];
  var faseMap = {};
  var faseOrder = [];
  var currentFase = '';

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var disp = displayValues[r];

    var rawNo = colIdx.no > -1 ? String(disp[colIdx.no] || '').trim() : '';
    var rawFase = colIdx.fase > -1 ? String(disp[colIdx.fase] || '').trim() : '';
    var rawAkt = colIdx.aktivitas > -1 ? String(disp[colIdx.aktivitas] || '').trim() : '';

    // Baris header FASE (No kosong, Fase/Aktivitas diawali "FASE")
    if (!rawNo && rawAkt && rawAkt.toUpperCase().indexOf('FASE') === 0) {
      currentFase = rawAkt;
      if (!faseMap[currentFase]) {
        faseMap[currentFase] = {
          fase: currentFase,
          sheetAktualFase: colIdx.aktualFase > -1 ? parsePercent_(row[colIdx.aktualFase]) : null,
          targetList: [],
          aktualList: [],
          count: 0
        };
        faseOrder.push(currentFase);
      }
      continue;
    }

    if (!rawAkt) continue;

    var faseName = rawFase || currentFase || 'Umum';
    if (!faseMap[faseName]) {
      faseMap[faseName] = {
        fase: faseName,
        sheetAktualFase: null,
        targetList: [],
        aktualList: [],
        count: 0
      };
      faseOrder.push(faseName);
    }

    var normalizedNo = rawNo.replace(',', '.');
    var targetPct = parsePercent_(colIdx.target > -1 ? row[colIdx.target] : 0);
    var aktualPct = parsePercent_(colIdx.aktual > -1 ? row[colIdx.aktual] : 0);
    var rawStatus = colIdx.status > -1 ? String(disp[colIdx.status] || '').trim() : '';
    var normStatus = normalizeActivityStatus_(rawStatus, aktualPct, targetPct);

    faseMap[faseName].targetList.push(targetPct);
    faseMap[faseName].aktualList.push(aktualPct);
    faseMap[faseName].count++;

    items.push({
      no: normalizedNo,
      fase: faseName,
      aktivitas: rawAkt,
      labelLengkap: normalizedNo ? (normalizedNo + ' ' + rawAkt) : rawAkt,
      raci: colIdx.raci > -1 ? String(disp[colIdx.raci] || '').trim() : '',
      pic: colIdx.pic > -1 ? String(disp[colIdx.pic] || '').trim() : '',
      mulai: colIdx.mulai > -1 ? String(disp[colIdx.mulai] || '').trim() : '',
      selesai: colIdx.selesai > -1 ? String(disp[colIdx.selesai] || '').trim() : '',
      tanggalUpdate: colIdx.tanggal > -1 ? String(disp[colIdx.tanggal] || '').trim() : '',
      status: normStatus,
      targetPct: targetPct,
      aktualPct: aktualPct,
      catatan: colIdx.catatan > -1 ? sanitizeBulletText_(disp[colIdx.catatan]) : ''
    });
  }

  // Ringkasan per Fase untuk Diagram 2 (Aktual vs Target %)
  var faseSummary = faseOrder.map(function(fName) {
    var fObj = faseMap[fName];
    var avgTarget = avgArray_(fObj.targetList);
    var avgAktual = fObj.sheetAktualFase !== null ? fObj.sheetAktualFase : avgArray_(fObj.aktualList);
    return {
      fase: fName,
      targetPct: avgTarget,
      aktualPct: avgAktual,
      totalAktivitas: fObj.count
    };
  });

  return {
    items: items,
    faseSummary: faseSummary,
    meta: meta
  };
}

/**
 * 2. Membaca tab Log Harian (A1:G525) untuk Diagram 4: Kurva S - Detail Progres Aktivitas (Sub-Task)
 */
function parseLogHarianData_(sheet, timelineItems) {
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) return [];

  // Map Aktivitas -> Fase & PIC dari TIMELINE agar filter Fase/PIC juga berlaku di Kurva S
  var aktMetaMap = {};
  (timelineItems || []).forEach(function(it) {
    aktMetaMap[it.aktivitas.toLowerCase()] = {
      no: it.no,
      fase: it.fase,
      pic: it.pic
    };
  });

  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var displayValues = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = values[0].map(function(h) { return String(h || '').trim().toLowerCase(); });

  var colIdx = {
    no: findColIndex_(headers, ['no. fase', 'no']),
    aktivitas: findColIndex_(headers, ['fase / aktivitas', 'aktivitas']),
    tglMulai: findColIndex_(headers, ['tanggal mulai']),
    tglSelesai: findColIndex_(headers, ['tanggal selesai']),
    tglHarian: findColIndex_(headers, ['tanggal harian']),
    target: findColIndex_(headers, ['target progres']),
    aktual: findColIndex_(headers, ['aktual progres'])
  };

  var tz = Session.getScriptTimeZone();
  var logs = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var disp = displayValues[r];

    var rawAkt = colIdx.aktivitas > -1 ? String(disp[colIdx.aktivitas] || '').trim() : '';
    if (!rawAkt) continue;

    var rawNo = colIdx.no > -1 ? String(disp[colIdx.no] || '').trim().replace(',', '.') : '';
    var rawDateVal = colIdx.tglHarian > -1 ? row[colIdx.tglHarian] : '';
    var dispDate = colIdx.tglHarian > -1 ? String(disp[colIdx.tglHarian] || '').trim() : '';

    var isoDate = '';
    if (rawDateVal instanceof Date && !isNaN(rawDateVal.getTime())) {
      isoDate = Utilities.formatDate(rawDateVal, tz, 'yyyy-MM-dd');
    }

    var metaInfo = aktMetaMap[rawAkt.toLowerCase()] || {};

    logs.push({
      no: rawNo || metaInfo.no || '',
      fase: metaInfo.fase || '',
      pic: metaInfo.pic || '',
      aktivitas: rawAkt,
      labelLengkap: (rawNo || metaInfo.no) ? ((rawNo || metaInfo.no) + ' ' + rawAkt) : rawAkt,
      tanggalLabel: dispDate,
      tanggalIso: isoDate,
      targetPct: parsePercent_(colIdx.target > -1 ? row[colIdx.target] : 0),
      aktualPct: parsePercent_(colIdx.aktual > -1 ? row[colIdx.aktual] : 0)
    });
  }

  return logs;
}

/**
 * 3. Membaca tab Risk Register (A1:L11) untuk Diagram 5: Daftar Risiko Proyek
 */
function parseRiskData_(sheet) {
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) return [];

  var displayValues = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = displayValues[0].map(function(h) { return String(h || '').trim().toLowerCase(); });

  var colIdx = {
    id: findColIndex_(headers, ['id', 'kode']),
    uraian: findColIndex_(headers, ['uraian risiko', 'risiko']),
    penyebab: findColIndex_(headers, ['penyebab']),
    dampak: findColIndex_(headers, ['dampak']),
    mitigasi: findColIndex_(headers, ['mitigasi']),
    score: findColIndex_(headers, ['risk score', 'score']),
    level: findColIndex_(headers, ['level']),
    pic: findColIndex_(headers, ['pic risiko', 'pic']),
    status: findColIndex_(headers, ['status risiko', 'status']),
    response: findColIndex_(headers, ['risk response', 'response'])
  };

  var risks = [];
  for (var r = 1; r < displayValues.length; r++) {
    var disp = displayValues[r];
    var id = colIdx.id > -1 ? String(disp[colIdx.id] || '').trim() : '';
    var uraian = colIdx.uraian > -1 ? String(disp[colIdx.uraian] || '').trim() : '';
    if (!id && !uraian) continue;

    var rawLevel = colIdx.level > -1 ? String(disp[colIdx.level] || '').trim() : '';
    risks.push({
      id: id || ('RISK-' + r),
      uraian: sanitizeBulletText_(uraian),
      penyebab: colIdx.penyebab > -1 ? sanitizeBulletText_(disp[colIdx.penyebab]) : '',
      dampak: colIdx.dampak > -1 ? sanitizeBulletText_(disp[colIdx.dampak]) : '',
      mitigasi: colIdx.mitigasi > -1 ? sanitizeBulletText_(disp[colIdx.mitigasi]) : '',
      score: colIdx.score > -1 ? String(disp[colIdx.score] || '').trim() : '',
      level: normalizeRiskLevel_(rawLevel),
      pic: colIdx.pic > -1 ? String(disp[colIdx.pic] || '').trim() : '',
      status: colIdx.status > -1 ? String(disp[colIdx.status] || '').trim() : '',
      response: colIdx.response > -1 ? String(disp[colIdx.response] || '').trim() : ''
    });
  }
  return risks;
}

/**
 * 4. Membaca tab Issue Log update (A1:P16) untuk Diagram 6: Isu / Hambatan
 */
function parseIssueData_(sheet) {
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) return [];

  var displayValues = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = displayValues[0].map(function(h) { return String(h || '').trim().toLowerCase(); });

  var colIdx = {
    id: findColIndex_(headers, ['id']),
    uraian: findColIndex_(headers, ['uraian isu']),
    tgl: findColIndex_(headers, ['tanggal ditemukan', 'tanggal']),
    dampak: findColIndex_(headers, ['dampak']),
    priority: findColIndex_(headers, ['priority', 'prioritas']),
    owner: findColIndex_(headers, ['owner', 'pic']),
    target: findColIndex_(headers, ['target penyelesaian', 'target']),
    tindakLanjut: findColIndex_(headers, ['tindak lanjut']),
    status: findColIndexExact_(headers, 'status') > -1 ? findColIndexExact_(headers, 'status') : 8,
    eskalasi: findColIndex_(headers, ['kebutuhan eskalasi', 'eskalasi']),
    rincianIsu: findColIndex_(headers, ['rincian isu']),
    rincianDampak: findColIndex_(headers, ['rincian dampak']),
    rincianTindakLanjut: findColIndex_(headers, ['rincian tindak lanjut'])
  };

  var issues = [];
  for (var r = 1; r < displayValues.length; r++) {
    var disp = displayValues[r];
    var id = colIdx.id > -1 ? String(disp[colIdx.id] || '').trim() : '';
    var uraian = colIdx.uraian > -1 ? String(disp[colIdx.uraian] || '').trim() : '';
    if (!id && !uraian) continue;

    var rawStatus = disp[colIdx.status] ? String(disp[colIdx.status]).trim() : 'Open';
    issues.push({
      id: id || ('ISU-' + r),
      uraian: sanitizeBulletText_(uraian),
      tanggal: colIdx.tgl > -1 ? String(disp[colIdx.tgl] || '').trim() : '',
      dampak: colIdx.dampak > -1 ? String(disp[colIdx.dampak] || '').trim() : '',
      priority: colIdx.priority > -1 ? String(disp[colIdx.priority] || '').trim() : '',
      owner: colIdx.owner > -1 ? String(disp[colIdx.owner] || '').trim() : '',
      target: colIdx.target > -1 ? String(disp[colIdx.target] || '').trim() : '',
      tindakLanjut: colIdx.tindakLanjut > -1 ? sanitizeBulletText_(disp[colIdx.tindakLanjut]) : '',
      status: normalizeIssueStatus_(rawStatus),
      eskalasi: colIdx.eskalasi > -1 ? String(disp[colIdx.eskalasi] || '').trim() : '',
      rincianIsu: colIdx.rincianIsu > -1 ? sanitizeBulletText_(disp[colIdx.rincianIsu]) : '',
      rincianDampak: colIdx.rincianDampak > -1 ? sanitizeBulletText_(disp[colIdx.rincianDampak]) : '',
      rincianTindakLanjut: colIdx.rincianTindakLanjut > -1 ? sanitizeBulletText_(disp[colIdx.rincianTindakLanjut]) : ''
    });
  }
  return issues;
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

function findColIndexExact_(headers, exactName) {
  var target = exactName.toLowerCase();
  for (var i = 0; i < headers.length; i++) {
    if (headers[i] === target) return i;
  }
  return -1;
}

function parsePercent_(val) {
  if (typeof val === 'number') {
    return val <= 1 ? Math.round(val * 10000) / 100 : Math.round(val * 100) / 100;
  }
  var s = String(val || '0').replace('%', '').replace(',', '.').trim();
  var n = parseFloat(s);
  return isNaN(n) ? 0 : Math.round(n * 100) / 100;
}

function parseNumber_(val) {
  if (typeof val === 'number') return val;
  var n = parseFloat(String(val || '0').replace(',', '.').trim());
  return isNaN(n) ? 0 : n;
}

function avgArray_(arr) {
  if (!arr || arr.length === 0) return 0;
  var sum = 0;
  for (var i = 0; i < arr.length; i++) sum += arr[i];
  return Math.round((sum / arr.length) * 100) / 100;
}

function normalizeActivityStatus_(rawStatus, aktualPct, targetPct) {
  var act = Number(aktualPct || 0);
  var tgt = Number(targetPct || 0);
  if (act >= 100) return 'Selesai';
  if (act < tgt) return 'Delayed';
  if (act > 0) return 'On-going';
  return 'Belum Mulai';
}


function normalizeRiskLevel_(raw) {
  var s = String(raw || '').toLowerCase().trim();
  if (s.indexOf('crit') > -1) return 'Critical';
  if (s.indexOf('high') > -1 || s.indexOf('tinggi') > -1) return 'High';
  if (s.indexOf('med') > -1 || s.indexOf('sedang') > -1) return 'Medium';
  if (s.indexOf('low') > -1 || s.indexOf('rendah') > -1) return 'Low';
  return raw || 'Medium';
}

function normalizeIssueStatus_(raw) {
  var s = String(raw || '').toLowerCase().trim();
  if (s === 'selesai' || s === 'closed' || s === 'done') return 'Selesai';
  if (s.indexOf('proses') > -1 || s.indexOf('tindak lanjut') > -1 || s.indexOf('progress') > -1 || s.indexOf('on-going') > -1) {
    return 'Proses Tindak Lanjut';
  }
  return 'Open';
}

function sanitizeBulletText_(text) {
  if (text === null || text === undefined) return '';
  var str = String(text)
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/\t+/g, ' ');

  var lines = str.split('\n');
  var cleaned = [];
  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].replace(/^[ \u00A0]+|[ \u00A0]+$/g, '');
    if (!line) continue;
    line = line.replace(/^[•\-\*]\s+/, '• ');
    line = line.replace(/^(\d+)\)\s+/, '$1. ');
    line = line.replace(/^(\d+\.)\s+/, '$1 ');
    cleaned.push(line);
  }
  return cleaned.join('\n');
}

/**
 * Mengambil file logo Nama Instansi & INSANOVA langsung dari Google Drive
 * sebagai Data URI Base64 agar tampil di semua akun tanpa masalah akses.
 */
function getLogos() {
  var result = { bpjs: '', insanova: '' };
  try {
    var fileBpjs = DriveApp.getFileById('ISI_ID_LOGO_1');
    var blobBpjs = fileBpjs.getBlob();
    result.bpjs = 'data:' + blobBpjs.getContentType() + ';base64,' + Utilities.base64Encode(blobBpjs.getBytes());
  } catch (e) {
    Logger.log('Gagal memuat logo BPJS: ' + e.message);
  }

  try {
    var fileInsanova = DriveApp.getFileById('ISI_ID_LOGO_2');
    var blobInsanova = fileInsanova.getBlob();
    result.insanova = 'data:' + blobInsanova.getContentType() + ';base64,' + Utilities.base64Encode(blobInsanova.getBytes());
  } catch (e) {
    Logger.log('Gagal memuat logo INSANOVA: ' + e.message);
  }

  return result;
}
