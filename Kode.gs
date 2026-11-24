const SHEET_TERKINI = 'REKAP_TERKINI';
const SHEET_DAILY = 'LOG_DAILY';
const CHUNK_SIZE = 40000;
const PROP_ADMIN_KEY = 'ADMIN_SECRET_KEY';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Dashboard Banpang')
    .addItem('Buka Dashboard (Mode Admin)', 'bukaModalDashboard')
    .addItem('Lihat Link Publik dan Link Admin', 'tampilkanInfoLink')
    .addSeparator()
    .addItem('Reset Kode Rahasia Admin', 'resetKodeAdmin')
    .addToUi();
}

function getOrCreateAdminKey() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty(PROP_ADMIN_KEY);
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    props.setProperty(PROP_ADMIN_KEY, key);
  }
  return key;
}

function cekStatusAdmin(paramKey, forceModalAdmin) {
  if (forceModalAdmin === true) return true;

  const validKey = getOrCreateAdminKey();
  if (paramKey && String(paramKey).trim() === validKey) {
    return true;
  }

  try {
    const activeEmail = Session.getActiveUser().getEmail();
    const ownerEmail = Session.getEffectiveUser().getEmail();
    if (activeEmail && ownerEmail && activeEmail.toLowerCase() === ownerEmail.toLowerCase()) {
      return true;
    }
  } catch (e) {
    // Abaikan untuk pengunjung publik
  }

  return false;
}

function doGet(e) {
  const paramKey = (e && e.parameter && e.parameter.admin) ? e.parameter.admin : '';
  const isAdmin = cekStatusAdmin(paramKey, false);

  const template = HtmlService.createTemplateFromFile('Index');
  template.isAdmin = isAdmin;
  template.adminKey = isAdmin ? getOrCreateAdminKey() : '';

  return template.evaluate()
    .setTitle('Dashboard Rekapitulasi Banpang 2026')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function bukaModalDashboard() {
  const template = HtmlService.createTemplateFromFile('Index');
  template.isAdmin = true;
  template.adminKey = getOrCreateAdminKey();

  const html = template.evaluate()
    .setWidth(1320)
    .setHeight(840);
  SpreadsheetApp.getUi().showModalDialog(html, 'Dashboard Monitoring Penyaluran Banpang (Mode Admin)');
}

function tampilkanInfoLink() {
  const ui = SpreadsheetApp.getUi();
  const baseUrl = ScriptApp.getService().getUrl();
  const key = getOrCreateAdminKey();

  if (!baseUrl) {
    ui.alert(
      'Web App Belum Di-Deploy',
      'Klik Terapkan (Deploy) > Deployment baru > Aplikasi web terlebih dahulu agar link aktif.',
      ui.ButtonSet.OK
    );
    return;
  }

  const publicUrl = baseUrl;
  const adminUrl = `${baseUrl}?admin=${key}`;

  const html = HtmlService.createHtmlOutput(`
    <div style="font-family: Arial, sans-serif; padding: 8px; line-height: 1.5; color: #1e293b;">
      <p style="margin-top:0;"><b>1. Link Publik (Hanya Lihat Saja / View-Only):</b><br>
      <span style="font-size:12px; color:#475569;">Bagikan tautan ini kepada tim atau pimpinan:</span><br>
      <input type="text" value="${publicUrl}" readonly onclick="this.select()" style="width:100%; padding:7px; margin-top:4px; border:1px solid #cbd5e1; border-radius:6px; background:#f8fafc; font-size:12px;" /></p>

      <p><b>2. Link Khusus Admin (Bisa Upload dan Hapus Data):</b><br>
      <span style="font-size:12px; color:#b91c1c;">Simpan tautan ini khusus untuk Anda sendiri:</span><br>
      <input type="text" value="${adminUrl}" readonly onclick="this.select()" style="width:100%; padding:7px; margin-top:4px; border:1px solid #10b981; border-radius:6px; background:#ecfdf5; font-size:12px;" /></p>
    </div>
  `).setWidth(540).setHeight(240);

  ui.showModalDialog(html, 'Daftar Link Akses Dashboard');
}

function resetKodeAdmin() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.alert(
    'Reset Kode Rahasia Admin?',
    'Link Admin lama tidak akan dapat digunakan lagi untuk mengunggah data. Lanjutkan?',
    ui.ButtonSet.YES_NO
  );
  if (res === ui.Button.YES) {
    const newKey = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    PropertiesService.getScriptProperties().setProperty(PROP_ADMIN_KEY, newKey);
    tampilkanInfoLink();
  }
}

function formatTanggalCell(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (s.includes('GMT') || s.includes('Indochina') || s.includes('Standard Time')) {
    const parsed = new Date(s);
    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, 'Asia/Jakarta', 'yyyy-MM-dd');
    }
  }
  return s;
}

function pastikanSheetAda(ss) {
  let sTerkini = ss.getSheetByName(SHEET_TERKINI);
  if (!sTerkini) {
    sTerkini = ss.insertSheet(SHEET_TERKINI);
    sTerkini.getRange(1, 1, 1, 6).setValues([[
      'Kabupaten', 'Tanggal_Data', 'Waktu_Upload', 'Tahun', 'Total_Baris', 'JSON_Chunk_1'
    ]]);
    sTerkini.setFrozenRows(1);
  }

  let sDaily = ss.getSheetByName(SHEET_DAILY);
  if (!sDaily) {
    sDaily = ss.insertSheet(SHEET_DAILY);
    sDaily.getRange(1, 1, 1, 6).setValues([[
      'Tanggal_Data', 'Kabupaten', 'Waktu_Upload', 'Tahun', 'Total_Baris', 'JSON_Chunk_1'
    ]]);
    sDaily.setFrozenRows(1);
  }

  return { sTerkini, sDaily };
}

function pecahJsonKeChunks(obj) {
  const str = JSON.stringify(obj);
  const chunks = [];
  for (let i = 0; i < str.length; i += CHUNK_SIZE) {
    chunks.push(str.slice(i, i + CHUNK_SIZE));
  }
  return chunks;
}

function gabungChunksKeJson(rowValues, startColIndex) {
  let combined = '';
  for (let i = startColIndex; i < rowValues.length; i++) {
    if (rowValues[i]) combined += String(rowValues[i]);
  }
  if (!combined) return null;
  try {
    return JSON.parse(combined);
  } catch (e) {
    return null;
  }
}

// Mengambil seluruh data multi-kabupaten/kota untuk dashboard
function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { sTerkini, sDaily } = pastikanSheetAda(ss);

  const kabupatenMap = {}; // { [namaKab]: { latest: {...}, dailyLogs: [...] } }

  // 1. Baca REKAP_TERKINI (1 baris = 1 Kabupaten/Kota)
  if (sTerkini.getLastRow() >= 2) {
    const headerT = String(sTerkini.getRange(1, 1).getValue() || '').trim();
    const isOldSchema = headerT === 'Tanggal_Data';
    const rowsT = sTerkini.getRange(2, 1, sTerkini.getLastRow() - 1, sTerkini.getLastColumn()).getValues();

    for (let i = 0; i < rowsT.length; i++) {
      const r = rowsT[i];
      const parsedList = gabungChunksKeJson(r, 5);
      if (!parsedList) continue;

      const kab = isOldSchema ? String(r[2] || 'KOTA SEMARANG').trim().toUpperCase() : String(r[0] || '').trim().toUpperCase();
      const tgl = isOldSchema ? formatTanggalCell(r[0]) : formatTanggalCell(r[1]);
      const updatedAt = isOldSchema ? String(r[1] || '') : String(r[2] || '');
      const tahun = String(r[3] || '2026');
      const totalRows = Number(r[4] || 0);

      if (!kab) continue;
      if (!kabupatenMap[kab]) kabupatenMap[kab] = { latest: null, dailyLogs: [] };

      kabupatenMap[kab].latest = {
        tanggal: tgl,
        updatedAt: updatedAt,
        meta: { kabupaten: kab, tahun: tahun, totalRows: totalRows },
        listKecamatan: parsedList
      };
    }
  }

  // 2. Baca LOG_DAILY (1 baris = Tanggal + Kabupaten/Kota)
  if (sDaily.getLastRow() >= 2) {
    const headerD2 = String(sDaily.getRange(1, 2).getValue() || '').trim();
    const isOldSchemaD = headerD2 === 'Waktu_Upload';
    const rowsD = sDaily.getRange(2, 1, sDaily.getLastRow() - 1, sDaily.getLastColumn()).getValues();

    for (let i = 0; i < rowsD.length; i++) {
      const r = rowsD[i];
      const tgl = formatTanggalCell(r[0]);
      if (!tgl) continue;
      const parsedList = gabungChunksKeJson(r, 5);
      if (!parsedList) continue;

      const kab = isOldSchemaD ? String(r[2] || 'KOTA SEMARANG').trim().toUpperCase() : String(r[1] || '').trim().toUpperCase();
      const updatedAt = isOldSchemaD ? String(r[1] || '') : String(r[2] || '');
      const tahun = String(r[3] || '2026');
      const totalRows = Number(r[4] || 0);

      if (!kab) continue;
      if (!kabupatenMap[kab]) kabupatenMap[kab] = { latest: null, dailyLogs: [] };

      kabupatenMap[kab].dailyLogs.push({
        tanggal: tgl,
        updatedAt: updatedAt,
        meta: { kabupaten: kab, tahun: tahun, totalRows: totalRows },
        listKecamatan: parsedList
      });
    }
  }

  const kabupatenList = Object.keys(kabupatenMap).sort((a, b) => a.localeCompare(b));
  kabupatenList.forEach(kab => {
    kabupatenMap[kab].dailyLogs.sort((a, b) => a.tanggal.localeCompare(b.tanggal));
    if (!kabupatenMap[kab].latest && kabupatenMap[kab].dailyLogs.length > 0) {
      const logs = kabupatenMap[kab].dailyLogs;
      kabupatenMap[kab].latest = logs[logs.length - 1];
    }
  });

  return {
    hasData: kabupatenList.length > 0,
    kabupatenList: kabupatenList,
    kabupatenMap: kabupatenMap
  };
}

// Menyimpan 1 atau lebih Kabupaten/Kota dari hasil upload CSV
function simpanSnapshotHarian(payload, adminKey) {
  if (!cekStatusAdmin(adminKey, false)) {
    throw new Error('Akses ditolak: Anda berada dalam mode Lihat Saja (View-Only).');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const { sTerkini, sDaily } = pastikanSheetAda(ss);

    // Migrasi header jika masih memakai skema 1-kabupaten lama
    if (String(sTerkini.getRange(1, 1).getValue() || '').trim() === 'Tanggal_Data') {
      const oldRow = sTerkini.getLastRow() >= 2 ? sTerkini.getRange(2, 1, 1, sTerkini.getLastColumn()).getValues()[0] : null;
      sTerkini.clear();
      sTerkini.getRange(1, 1, 1, 6).setValues([['Kabupaten', 'Tanggal_Data', 'Waktu_Upload', 'Tahun', 'Total_Baris', 'JSON_Chunk_1']]);
      if (oldRow && oldRow[0]) {
        const migrated = [String(oldRow[2] || 'KOTA SEMARANG').toUpperCase(), formatTanggalCell(oldRow[0]), oldRow[1], oldRow[3], oldRow[4], ...oldRow.slice(5)];
        sTerkini.getRange(2, 1, 1, migrated.length).setNumberFormat('@').setValues([migrated]);
      }
    }

    if (String(sDaily.getRange(1, 2).getValue() || '').trim() === 'Waktu_Upload') {
      const oldRowsD = sDaily.getLastRow() >= 2 ? sDaily.getRange(2, 1, sDaily.getLastRow() - 1, sDaily.getLastColumn()).getValues() : [];
      sDaily.clear();
      sDaily.getRange(1, 1, 1, 6).setValues([['Tanggal_Data', 'Kabupaten', 'Waktu_Upload', 'Tahun', 'Total_Baris', 'JSON_Chunk_1']]);
      oldRowsD.forEach((or, idx) => {
        if (!or[0]) return;
        const migD = [formatTanggalCell(or[0]), String(or[2] || 'KOTA SEMARANG').toUpperCase(), or[1], or[3], or[4], ...or.slice(5)];
        sDaily.getRange(idx + 2, 1, 1, migD.length).setNumberFormat('@').setValues([migD]);
      });
    }

    const tanggal = formatTanggalCell(payload.tanggal);
    const waktuUpload = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss') + ' WIB';
    const itemsKabupaten = payload.items || [];

    for (let k = 0; k < itemsKabupaten.length; k++) {
      const item = itemsKabupaten[k];
      const kab = String(item.kabupaten || 'WILAYAH').trim().toUpperCase();
      const tahun = String(item.tahun || '2026');
      const totalRows = Number(item.totalRows || 0);
      const chunks = pecahJsonKeChunks(item.listKecamatan || []);

      const rowTerkini = [kab, tanggal, waktuUpload, tahun, totalRows, ...chunks];
      const rowDaily = [tanggal, kab, waktuUpload, tahun, totalRows, ...chunks];

      const butuhKolom = rowTerkini.length;
      if (sTerkini.getLastColumn() < butuhKolom) {
        for (let c = sTerkini.getLastColumn() + 1; c <= butuhKolom; c++) {
          sTerkini.getRange(1, c).setValue(`JSON_Chunk_${c - 5}`);
        }
      }
      if (sDaily.getLastColumn() < butuhKolom) {
        for (let c = sDaily.getLastColumn() + 1; c <= butuhKolom; c++) {
          sDaily.getRange(1, c).setValue(`JSON_Chunk_${c - 5}`);
        }
      }

      // 1. Upsert REKAP_TERKINI berdasarkan Kabupaten
      let targetRowT = -1;
      if (sTerkini.getLastRow() >= 2) {
        const existingKabs = sTerkini.getRange(2, 1, sTerkini.getLastRow() - 1, 1).getValues();
        for (let i = 0; i < existingKabs.length; i++) {
          if (String(existingKabs[i][0]).trim().toUpperCase() === kab) {
            targetRowT = i + 2;
            break;
          }
        }
      }

      if (targetRowT !== -1) {
        sTerkini.getRange(targetRowT, 1, 1, sTerkini.getLastColumn()).clearContent();
        sTerkini.getRange(targetRowT, 1, 1, rowTerkini.length).setValues([rowTerkini]);
        sTerkini.getRange(targetRowT, 2).setNumberFormat('@').setValue(tanggal);
      } else {
        const nextRowT = Math.max(2, sTerkini.getLastRow() + 1);
        sTerkini.getRange(nextRowT, 1, 1, rowTerkini.length).setValues([rowTerkini]);
        sTerkini.getRange(nextRowT, 2).setNumberFormat('@').setValue(tanggal);
      }

      // 2. Upsert LOG_DAILY berdasarkan (Tanggal_Data + Kabupaten)
      let targetRowD = -1;
      if (sDaily.getLastRow() >= 2) {
        const existingPairs = sDaily.getRange(2, 1, sDaily.getLastRow() - 1, 2).getValues();
        for (let i = 0; i < existingPairs.length; i++) {
          const dCell = formatTanggalCell(existingPairs[i][0]);
          const kCell = String(existingPairs[i][1]).trim().toUpperCase();
          if (dCell === tanggal && kCell === kab) {
            targetRowD = i + 2;
            break;
          }
        }
      }

      if (targetRowD !== -1) {
        sDaily.getRange(targetRowD, 1, 1, sDaily.getLastColumn()).clearContent();
        sDaily.getRange(targetRowD, 1, 1, rowDaily.length).setValues([rowDaily]);
        sDaily.getRange(targetRowD, 1).setNumberFormat('@').setValue(tanggal);
      } else {
        const nextRowD = Math.max(2, sDaily.getLastRow() + 1);
        sDaily.getRange(nextRowD, 1, 1, rowDaily.length).setValues([rowDaily]);
        sDaily.getRange(nextRowD, 1).setNumberFormat('@').setValue(tanggal);
      }
    }

    if (sDaily.getLastRow() >= 3) {
      sDaily.getRange(2, 1, sDaily.getLastRow() - 1, sDaily.getLastColumn())
        .sort([{ column: 1, ascending: true }, { column: 2, ascending: true }]);
    }

    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

// Menghapus satu tanggal untuk Kabupaten/Kota tertentu di LOG_DAILY
function hapusLogDaily(tanggalTarget, kabupatenTarget, adminKey) {
  if (!cekStatusAdmin(adminKey, false)) {
    throw new Error('Akses ditolak: Anda berada dalam mode Lihat Saja (View-Only).');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const { sDaily } = pastikanSheetAda(ss);
    const tglClean = formatTanggalCell(tanggalTarget);
    const kabClean = String(kabupatenTarget || '').trim().toUpperCase();

    if (sDaily.getLastRow() >= 2) {
      const rows = sDaily.getRange(2, 1, sDaily.getLastRow() - 1, 2).getValues();
      for (let i = rows.length - 1; i >= 0; i--) {
        const dCell = formatTanggalCell(rows[i][0]);
        const kCell = String(rows[i][1]).trim().toUpperCase();
        if (dCell === tglClean && (!kabClean || kCell === kabClean)) {
          sDaily.deleteRow(i + 2);
        }
      }
    }
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}
