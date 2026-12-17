const NAMA_SHEET_TIMELINE = 'TIMELINE';
const NAMA_SHEET_REKAP = 'Rekap Input Progres';
const NAMA_SHEET_ISSUE = 'Issue Log update';
const ID_FOLDER_EVIDENCE = 'ISI_ID_FOLDER';
const ID_LOGO_BPJS = 'ISI_ID_LOGO_1';
const ID_LOGO_INSANOVA = 'ISI_ID_LOGO_2';

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? String(e.parameter.page).toLowerCase().trim() : '';

  if (page === 'dashboard') {
    return HtmlService.createHtmlOutputFromFile('Dashboard')
      .setTitle('Dashboard - Monitoring Proyek Proyek Internal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Monitoring Proyek Proyek Internal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getBrandLogos() {
  let bpjs = '';
  let insanova = '';

  try {
    const fileBpjs = DriveApp.getFileById(ID_LOGO_BPJS);
    const blobBpjs = fileBpjs.getBlob();
    const mimeBpjs = blobBpjs.getContentType() || 'image/png';
    bpjs = 'data:' + mimeBpjs + ';base64,' + Utilities.base64Encode(blobBpjs.getBytes());
  } catch (e) {
    bpjs = '';
  }

  try {
    const fileInsa = DriveApp.getFileById(ID_LOGO_INSANOVA);
    const blobInsa = fileInsa.getBlob();
    const mimeInsa = blobInsa.getContentType() || 'image/png';
    insanova = 'data:' + mimeInsa + ';base64,' + Utilities.base64Encode(blobInsa.getBytes());
  } catch (e) {
    insanova = '';
  }

  return { bpjs: bpjs, insanova: insanova };
}

function getInitialData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();

    let sheet = ss.getSheetByName(NAMA_SHEET_TIMELINE);
    if (!sheet) {
      sheet = ss.getSheets().find(s => s.getName().trim().toLowerCase() === 'timeline');
    }
    if (!sheet) {
      return {
        success: false,
        message: 'Sheet "TIMELINE" tidak ditemukan di spreadsheet ini.',
        fases: []
      };
    }

    const range = sheet.getDataRange();
    const data = range.getValues();
    const disp = range.getDisplayValues();

    if (!data || data.length < 2) {
      return {
        success: false,
        message: 'Sheet "TIMELINE" masih kosong.',
        fases: []
      };
    }

    let headerRowIdx = 0;
    let idxNo = 0;
    let idxFase = 1;
    let idxAkt = 2;
    let idxMulai = 5;
    let idxSelesai = 6;

    for (let r = 0; r < Math.min(data.length, 15); r++) {
      const rowNorm = data[r].map(c => String(c || '').replace(/\s+/g, ' ').trim().toLowerCase());
      const fFase = rowNorm.findIndex(c => c === 'fase');
      const fMulai = rowNorm.findIndex(c => c === 'mulai' || c === 'start' || c === 'start date' || c === 'tanggal mulai');
      if (fFase !== -1 && fMulai !== -1) {
        headerRowIdx = r;
        idxFase = fFase;
        idxMulai = fMulai;

        const fNo = rowNorm.findIndex(c => c === 'no' || c === 'wbs');
        if (fNo !== -1) idxNo = fNo;

        const fAkt = rowNorm.findIndex(c =>
          c === 'fase / aktivitas' || c === 'aktivitas' || c === 'sub-task' || c === 'sub task' || c === 'task description'
        );
        if (fAkt !== -1) idxAkt = fAkt;

        const fSelesai = rowNorm.findIndex(c => c === 'selesai' || c === 'finish' || c === 'end' || c === 'end date' || c === 'tanggal selesai');
        if (fSelesai !== -1) idxSelesai = fSelesai;
        break;
      }
    }

    const faseMap = {};
    const faseOrder = [];
    let currentFase = '';

    for (let r = headerRowIdx + 1; r < data.length; r++) {
      const row = data[r];
      const rowDisp = disp[r];

      const rawNo = String(row[idxNo] || '').trim();
      const rawFase = String(row[idxFase] || '').replace(/\s+/g, ' ').trim();
      const rawAkt = String(row[idxAkt] || '').replace(/\s+/g, ' ').trim();
      const startIso = formatTanggalISO_(row[idxMulai], rowDisp[idxMulai], tz);
      const endIso = formatTanggalISO_(row[idxSelesai], rowDisp[idxSelesai], tz);

      if (!rawFase && !rawAkt) continue;

      if (!rawFase && /^fase\s*\d+/i.test(rawAkt)) {
        currentFase = rawAkt;
        if (!faseMap[currentFase]) {
          faseMap[currentFase] = { nama: currentFase, aktivitas: [] };
          faseOrder.push(currentFase);
        }
        continue;
      }

      const namaFase = rawFase || currentFase;
      if (!namaFase || !rawAkt) continue;
      if (namaFase === rawAkt) continue;

      currentFase = namaFase;
      if (!faseMap[namaFase]) {
        faseMap[namaFase] = { nama: namaFase, aktivitas: [] };
        faseOrder.push(namaFase);
      }

      const labelSubTask = (rawNo && !rawAkt.startsWith(rawNo)) ? (rawNo + ' ' + rawAkt) : rawAkt;
      faseMap[namaFase].aktivitas.push({
        nama: labelSubTask,
        start: startIso,
        end: endIso
      });
    }

    const fases = faseOrder.map(namaFase => {
      const item = faseMap[namaFase];
      let minStart = '';
      let maxEnd = '';

      item.aktivitas.forEach(a => {
        if (a.start && (!minStart || a.start < minStart)) minStart = a.start;
        if (a.end && (!maxEnd || a.end > maxEnd)) maxEnd = a.end;
      });

      return {
        nama: item.nama,
        start: minStart,
        end: maxEnd,
        aktivitas: item.aktivitas
      };
    });

    return {
      success: true,
      fases: fases
    };
  } catch (err) {
    return {
      success: false,
      message: 'Error membaca TIMELINE: ' + err.message,
      fases: []
    };
  }
}

function formatTanggalISO_(val, dispVal, tz) {
  const zone = tz || Session.getScriptTimeZone();

  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, zone, 'yyyy-MM-dd');
  }

  if (typeof val === 'number' && val > 30000 && val < 80000) {
    const ms = Math.round((val - 25569) * 86400 * 1000);
    const dSerial = new Date(ms);
    if (!isNaN(dSerial.getTime())) {
      return Utilities.formatDate(dSerial, 'UTC', 'yyyy-MM-dd');
    }
  }

  const kandidat = [String(val || '').trim(), String(dispVal || '').trim()];
  const bulanMap = {
    jan: '01', januari: '01', january: '01',
    feb: '02', februari: '02', february: '02',
    mar: '03', maret: '03', march: '03',
    apr: '04', april: '04',
    mei: '05', may: '05',
    jun: '06', juni: '06', june: '06',
    jul: '07', juli: '07', july: '07',
    agu: '08', agt: '08', agustus: '08', aug: '08', august: '08',
    sep: '09', sept: '09', september: '09',
    okt: '10', oktober: '10', oct: '10', october: '10',
    nov: '11', november: '11',
    des: '12', desember: '12', dec: '12', december: '12'
  };

  for (let i = 0; i < kandidat.length; i++) {
    const str = kandidat[i];
    if (!str) continue;

    const ymd = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (ymd) {
      return ymd[1] + '-' + ymd[2].padStart(2, '0') + '-' + ymd[3].padStart(2, '0');
    }

    const dmy = str.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})$/);
    if (dmy) {
      const thn = dmy[3].length === 2 ? ('20' + dmy[3]) : dmy[3];
      return thn + '-' + dmy[2].padStart(2, '0') + '-' + dmy[1].padStart(2, '0');
    }

    const dMonY = str.match(/^(\d{1,2})[\s\-\/]+([a-zA-Z]+)[\s\-\/,]+(\d{2,4})$/);
    if (dMonY) {
      const bln = bulanMap[dMonY[2].toLowerCase()];
      if (bln) {
        const thn = dMonY[3].length === 2 ? ('20' + dMonY[3]) : dMonY[3];
        return thn + '-' + bln + '-' + dMonY[1].padStart(2, '0');
      }
    }
  }

  return '';
}

function formatTanggalIndoPendek_(val) {
  if (!val) return '-';
  const bulan = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  let d = null;

  if (val instanceof Date && !isNaN(val.getTime())) {
    d = val;
  } else {
    const str = String(val).trim();
    const iso = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (iso) {
      return Number(iso[3]) + ' ' + bulan[Number(iso[2]) - 1] + ' ' + iso[1];
    }
    const dmy = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
    if (dmy) {
      return Number(dmy[1]) + ' ' + bulan[Number(dmy[2]) - 1] + ' ' + dmy[3];
    }
    return str;
  }

  const tz = Session.getScriptTimeZone();
  const tgl = Number(Utilities.formatDate(d, tz, 'd'));
  const blnIdx = Number(Utilities.formatDate(d, tz, 'M')) - 1;
  const thn = Utilities.formatDate(d, tz, 'yyyy');
  return tgl + ' ' + bulan[blnIdx] + ' ' + thn;
}

function formatTimestampLengkap_(dateObj) {
  const bulanLengkap = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];
  const tz = Session.getScriptTimeZone();
  const d = (dateObj instanceof Date && !isNaN(dateObj.getTime())) ? dateObj : new Date();
  const tgl = Utilities.formatDate(d, tz, 'dd');
  const blnIdx = Number(Utilities.formatDate(d, tz, 'M')) - 1;
  const thn = Utilities.formatDate(d, tz, 'yyyy');
  const jam = Utilities.formatDate(d, tz, 'HH:mm:ss');
  return tgl + ' ' + bulanLengkap[blnIdx] + ' ' + thn + ', ' + jam + ' WIB';
}

function getOrCreateRekapSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NAMA_SHEET_REKAP);
  const headers = [
    'Timestamp',
    'Fase',
    'Aktivitas',
    'Tanggal Progres',
    'Target (%)',
    'Aktual (%)',
    'Status',
    'Catatan',
    'Link Evidence',
    'Nama File Evidence'
  ];

  if (!sheet) {
    sheet = ss.insertSheet(NAMA_SHEET_REKAP);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#0d2b52')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function simpanProgres(payload) {
  try {
    if (!payload || !payload.fase || !payload.aktivitas || !payload.tanggal) {
      throw new Error('Fase, Sub-Task/Aktivitas, dan Tanggal wajib diisi.');
    }

    const rawAktual = Number(payload.aktual);
    if (isNaN(rawAktual) || rawAktual < 0 || rawAktual > 100) {
      throw new Error('Aktual Progres (%) harus berupa angka bulat antara 0 sampai 100.');
    }

    const sheet = getOrCreateRekapSheet_();
    const now = new Date();
    const timestampLengkap = formatTimestampLengkap_(now);
    const tglProgresIndo = formatTanggalIndoPendek_(payload.tanggal);

    const targetNum = Math.min(100, Math.max(0, Math.round(parseFloat(payload.target) || 0)));
    const aktualNum = Math.min(100, Math.max(0, Math.round(rawAktual)));

    let status = String(payload.status || '').trim();
    if (!status) {
      if (aktualNum > targetNum) status = 'Ahead';
      else if (aktualNum === targetNum) status = 'On Track';
      else if ((targetNum - aktualNum) <= 10) status = 'At Risk';
      else status = 'Delayed';
    }

    const rowData = [
      "'" + timestampLengkap,
      String(payload.fase).trim(),
      String(payload.aktivitas).trim(),
      "'" + tglProgresIndo,
      targetNum,
      aktualNum,
      status,
      String(payload.catatan || '-').trim(),
      String(payload.evidenceUrl || '').trim(),
      String(payload.evidenceName || '').trim()
    ];

    sheet.appendRow(rowData);

    return {
      success: true,
      message: 'Data berhasil disimpan!',
      timestamp: timestampLengkap
    };
  } catch (err) {
    return {
      success: false,
      message: 'Gagal menyimpan data: ' + err.message
    };
  }
}

function getRekapData() {
  try {
    const sheet = getOrCreateRekapSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    const numCols = Math.max(9, sheet.getLastColumn());
    const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    const hasil = [];

    for (let i = values.length - 1; i >= 0; i--) {
      const r = values[i];

      let ts = r[0];
      if (ts instanceof Date && !isNaN(ts.getTime())) {
        ts = formatTimestampLengkap_(ts);
      } else {
        ts = String(ts || '-').replace(/^'/, '').trim();
      }

      const fase = (r[1] instanceof Date) ? '-' : String(r[1] || '-').trim();
      const aktivitas = (r[2] instanceof Date) ? '-' : String(r[2] || '-').trim();
      const tanggal = formatTanggalIndoPendek_(r[3]);

      let target = Math.round(Number(r[4]));
      if (isNaN(target) || target > 1000) target = 0;

      let aktual = Math.round(Number(r[5]));
      if (isNaN(aktual) || aktual > 1000) aktual = 0;

      const status = String(r[6] || '-').trim();
      const catatan = String(r[7] || '-').trim();
      const evidence = String(r[8] || '').trim();
      const evidenceName = String(r[9] || 'Lihat Dokumen').trim();

      hasil.push({
        timestamp: ts,
        fase: fase,
        aktivitas: aktivitas,
        tanggal: tanggal,
        target: target,
        aktual: aktual,
        status: status,
        catatan: catatan,
        evidence: evidence,
        evidenceName: evidenceName
      });
    }

    return hasil;
  } catch (err) {
    return [];
  }
}

function getEvidenceFolder_() {
  return DriveApp.getFolderById(ID_FOLDER_EVIDENCE);
}

function initUploadChunk(fileName, mimeType) {
  const folder = getEvidenceFolder_();
  const tempFile = folder.createFile(
    'TEMP_' + Date.now() + '_' + fileName,
    '',
    MimeType.PLAIN_TEXT
  );
  return {
    tempId: tempFile.getId(),
    fileName: fileName,
    mimeType: mimeType || 'application/octet-stream'
  };
}

function appendUploadChunk(tempId, base64Chunk) {
  const file = DriveApp.getFileById(tempId);
  const existing = file.getBlob().getDataAsString();
  file.setContent(existing + base64Chunk);
  return { ok: true };
}

function finalizeUploadChunk(tempId, fileName, mimeType) {
  const tempFile = DriveApp.getFileById(tempId);
  const fullBase64 = tempFile.getBlob().getDataAsString();
  const decoded = Utilities.base64Decode(fullBase64);
  const blob = Utilities.newBlob(decoded, mimeType || 'application/octet-stream', fileName);

  const folder = getEvidenceFolder_();
  const finalFile = folder.createFile(blob);
  finalFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  tempFile.setTrashed(true);

  return {
    success: true,
    fileUrl: finalFile.getUrl(),
    fileName: finalFile.getName()
  };
}
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}
