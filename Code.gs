/**
 * Dashboard Cek Master Bahan Baku (.xlsx View-Only Real-Time)
 * Sumber: https://docs.google.com/spreadsheets/d/1UAQ6Me5fH8KjErPmBmboeEAlfKvZVRT5/edit
 */

const SOURCE_XLSX_ID = '1UAQ6Me5fH8KjErPmBmboeEAlfKvZVRT5';
const CACHE_TTL_SECONDS = 300; // Cache 5 menit agar loading cepat

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Dashboard Master Bahan Baku')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper: Konversi sementara .xlsx ke Google Sheets menggunakan Drive API v3,
 * lalu selalu hapus file sementara di blok finally.
 */
function withTempSpreadsheet(callback) {
  let tempFileId = null;
  try {
    const resource = {
      name: 'TEMP_READ_MASTER_BAHAN_BAKU_' + new Date().getTime(),
      mimeType: MimeType.GOOGLE_SHEETS
    };

    const tempFile = Drive.Files.copy(resource, SOURCE_XLSX_ID);
    tempFileId = tempFile.id;

    const ss = SpreadsheetApp.openById(tempFileId);
    return callback(ss);
  } finally {
    if (tempFileId) {
      try {
        DriveApp.getFileById(tempFileId).setTrashed(true);
      } catch (e) {
        // Abaikan jika sudah terhapus
      }
    }
  }
}

/**
 * Ambil daftar periode (sheet) + metadata waktu sync terakhir.
 */
function getInitialData(forceRefresh) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'MASTER_BB_PERIODS';

  if (!forceRefresh) {
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  }

  const result = withTempSpreadsheet(ss => {
    const periods = ss.getSheets()
      .map(s => s.getName())
      .filter(name => !['Laporan_Cek', 'Riwayat_Item'].includes(name));

    return {
      periods: periods,
      lastSync: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss')
    };
  });

  try {
    cache.put(cacheKey, JSON.stringify(result), CACHE_TTL_SECONDS);
  } catch (e) {}

  return result;
}

/**
 * Ambil data item pada satu periode tertentu.
 */
function getDataByPeriod(periodName, forceRefresh) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'MASTER_BB_DATA_' + encodeURIComponent(periodName).slice(0, 150);

  if (!forceRefresh) {
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  }

  const payload = withTempSpreadsheet(ss => {
    const sheet = ss.getSheetByName(periodName);
    if (!sheet) {
      return {
        period: periodName,
        rows: [],
        categories: [],
        summary: { total: 0, ok: 0, incomplete: 0, duplicateCode: 0 },
        lastSync: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss')
      };
    }

    const data = sheet.getDataRange().getDisplayValues();
    if (data.length < 2) {
      return {
        period: periodName,
        rows: [],
        categories: [],
        summary: { total: 0, ok: 0, incomplete: 0, duplicateCode: 0 },
        lastSync: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss')
      };
    }

    // Hitung duplikasi Code
    const codeCount = {};
    for (let i = 1; i < data.length; i++) {
      const code = String(data[i][0] || '').trim().toUpperCase();
      if (code) codeCount[code] = (codeCount[code] || 0) + 1;
    }

    const rows = [];
    const categorySet = new Set();
    let incompleteCount = 0;
    let duplicateCodeCount = 0;

    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      const code = String(r[0] || '').trim();
      const nama = String(r[1] || '').trim();
      const uom = String(r[2] || '').trim();
      const isi = String(r[3] || '').trim();
      const kategori = String(r[4] || '').trim();
      const harga = String(r[5] || '').trim();
      const satuDusIsi = String(r[6] || '').trim();
      const supplier = String(r[7] || '').trim();
      const pembayaran = String(r[8] || '').trim();
      const contact = String(r[9] || '').trim();
      const waktuPemesanan = String(r[10] || '').trim();
      const pemesananH = String(r[11] || '').trim();

      if (!code && !nama) continue;
      if (kategori) categorySet.add(kategori);

      const issues = [];
      if (!code) issues.push('Code kosong');
      if (code && codeCount[code.toUpperCase()] > 1) {
        issues.push('Code duplikat');
        duplicateCodeCount++;
      }
      if (!uom) issues.push('UOM kosong');
      if (!isi || isi === '-') issues.push('Isi kosong');
      if (uom.toLowerCase() === 'dus' && (!satuDusIsi || satuDusIsi === '-')) {
        issues.push('1 Dus Isi belum diisi');
      }
      const hargaNum = Number(harga.replace(/[^0-9.-]+/g, ''));
      if (!harga || isNaN(hargaNum) || hargaNum <= 0) issues.push('Harga kosong/0');
      if (!supplier) issues.push('Supplier kosong');

      if (issues.length > 0) incompleteCount++;

      rows.push({
        baris: i + 1,
        code,
        nama,
        uom,
        isi,
        kategori,
        harga,
        satuDusIsi,
        supplier,
        pembayaran,
        contact,
        waktuPemesanan,
        pemesananH,
        issues
      });
    }

    return {
      period: periodName,
      rows,
      categories: Array.from(categorySet).sort(),
      summary: {
        total: rows.length,
        ok: rows.length - incompleteCount,
        incomplete: incompleteCount,
        duplicateCode: duplicateCodeCount
      },
      lastSync: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss')
    };
  });

  // Simpan ke cache jika ukuran tidak melebihi batas 100KB Apps Script
  try {
    const jsonStr = JSON.stringify(payload);
    if (jsonStr.length < 95000) {
      cache.put(cacheKey, jsonStr, CACHE_TTL_SECONDS);
    }
  } catch (e) {}

  return payload;
}

/**
 * Cari riwayat satu item berdasarkan Nama atau Code di seluruh tab periode
 */
function searchItemHistory(keyword) {
  const q = String(keyword || '').trim().toLowerCase();
  if (!q) return [];

  return withTempSpreadsheet(ss => {
    const results = [];
    ss.getSheets().forEach(sheet => {
      const name = sheet.getName();
      if (['Laporan_Cek', 'Riwayat_Item'].includes(name)) return;

      const data = sheet.getDataRange().getDisplayValues();
      for (let i = 1; i < data.length; i++) {
        const r = data[i];
        const code = String(r[0] || '').trim();
        const nama = String(r[1] || '').trim();
        if (!code && !nama) continue;

        if (code.toLowerCase().includes(q) || nama.toLowerCase().includes(q)) {
          results.push({
            periode: name,
            baris: i + 1,
            code,
            nama,
            uom: String(r[2] || '').trim(),
            isi: String(r[3] || '').trim(),
            kategori: String(r[4] || '').trim(),
            harga: String(r[5] || '').trim(),
            satuDusIsi: String(r[6] || '').trim(),
            supplier: String(r[7] || '').trim()
          });
        }
      }
    });
    return results;
  });
}