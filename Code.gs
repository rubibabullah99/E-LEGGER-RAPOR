/**
 * E-RAPOR KURIKULUM MERDEKA (WHITE-LABEL EDITION)
 * Arsitektur Google Apps Script + Google Sheets Database Terstruktur & DB_JSON
 *
 * Fitur Utama Backend:
 * 1. Auto-create Google Spreadsheet otomatis jika proyek GAS dibuat standalone (tidak terikat Sheet),
 *    atau langsung memakai Spreadsheet aktif jika dibuat dari menu Ekstensi > Apps Script.
 * 2. Menyimpan state JSON berkecepatan tinggi di tab `DB_JSON` (dengan chunking 45.000 karakter).
 * 3. Otomatis membentuk & menyinkronkan tab-tab tabel Google Sheets yang rapi & mudah dibaca manusia:
 *    - `Identitas_Sekolah`
 *    - `Data_Siswa`
 *    - `Master_TP`
 *    - `Nilai_<Nama Mapel>` (per mata pelajaran aktif)
 *    - `Kokurikuler_Catatan`
 *    - `Leger_Nilai`
 */

const SHEET_DB = 'DB_JSON';
const CHUNK_SIZE = 45000;
const PROP_STANDALONE_SS_ID = 'ERAPOR_SPREADSHEET_ID';

const FIXED_TABS = {
  IDENTITAS: 'Identitas_Sekolah',
  SISWA: 'Data_Siswa',
  MASTER_TP: 'Master_TP',
  KOKUR_8D: 'Kokurikuler_8Dimensi',
  NON_AKADEMIK: 'Ekskul_Absen_Catatan',
  LEGER: 'Leger_Nilai'
};

/**
 * Menyajikan antarmuka web e-Rapor dengan viewport responsif & dukungan embed penuh.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('e-Rapor Kurikulum Merdeka')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=5')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Endpoint JSON RPC bebas CORS (text/plain) agar aplikasi juga bisa diakses dari domain eksternal (mis. Vercel).
 */
function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = String(body.action || '').trim();
    const args = Array.isArray(body.args) ? body.args : [];

    const allowedActions = {
      loadAppData: loadAppData,
      saveAppData: saveAppData,
      resetAppData: resetAppData,
      getSpreadsheetInfo: getSpreadsheetInfo
    };

    if (!Object.prototype.hasOwnProperty.call(allowedActions, action)) {
      throw new Error('Aksi API tidak dikenali: ' + action);
    }

    const result = allowedActions[action].apply(null, args);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    const errMsg = (err && err.message) ? err.message : String(err || 'Server Error');
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: errMsg }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Mendapatkan Spreadsheet aktif (jika container-bound) atau membuat/membuka Spreadsheet otomatis (jika standalone).
 */
function getTargetSpreadsheet_() {
  let ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (_) {}

  if (ss) return ss;

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(PROP_STANDALONE_SS_ID);
  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
      if (ss) return ss;
    } catch (_) {}
  }

  // Jika script dibuat standalone di script.google.com, buatkan Spreadsheet database secara otomatis
  ss = SpreadsheetApp.create('Database e-Rapor Kurikulum Merdeka');
  props.setProperty(PROP_STANDALONE_SS_ID, ss.getId());
  return ss;
}

/**
 * Mengembalikan URL & Nama Google Spreadsheet yang terhubung.
 */
function getSpreadsheetInfo() {
  try {
    const ss = getTargetSpreadsheet_();
    return {
      ok: true,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: ss.getName()
    };
  } catch (err) {
    return {
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    };
  }
}

/**
 * Mendapatkan atau membuat sheet DB_JSON secara otomatis dengan format teks murni ('@').
 */
function getOrCreateDbSheet_(ss) {
  const targetSs = ss || getTargetSpreadsheet_();
  let sh = targetSs.getSheetByName(SHEET_DB);
  if (!sh) {
    sh = targetSs.insertSheet(SHEET_DB);
    sh.getRange('A1:C1').setValues([['PAYLOAD_JSON_CHUNK', 'UPDATED_AT', 'CHUNK_INDEX']]);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

/**
 * Helper membuat/menyiapkan tab tabel terstruktur dan menulis seluruh baris sekaligus.
 */
function writeStructuredTable_(ss, sheetName, headers, rows, plainTextCols) {
  let sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
  } else {
    sh.clearContents();
  }

  const totalCols = headers.length;
  const allRows = [headers].concat(Array.isArray(rows) ? rows : []);

  // Format kolom tertentu sebagai teks murni ('@') agar NIS/NISN/NIP/Tanggal berawalan 0 tidak hilang
  if (Array.isArray(plainTextCols) && plainTextCols.length > 0) {
    plainTextCols.forEach(function(colIdx1Based) {
      if (colIdx1Based >= 1 && colIdx1Based <= totalCols) {
        sh.getRange(1, colIdx1Based, Math.max(allRows.length, 2), 1).setNumberFormat('@');
      }
    });
  }

  sh.getRange(1, 1, allRows.length, totalCols).setValues(allRows);
  sh.setFrozenRows(1);

  // Styling ringan header baris ke-1 agar rapi di Google Sheets
  const hdrRange = sh.getRange(1, 1, 1, totalCols);
  hdrRange.setFontWeight('bold');
  hdrRange.setBackground('#e2e8f0');
  return sh;
}

/**
 * Menghitung Nilai Akhir & Deskripsi per Siswa per Mapel di sisi Server (identik dengan engine Frontend).
 */
function computeStudentMapelServer_(student, mapelObj, tps) {
  const scObj = (student && student.scores && student.scores[mapelObj.id]) || { tpScores: {}, sas: null };
  const materiGroups = {};
  const tpEntries = [];

  (tps || []).forEach(function(tp) {
    const raw = scObj.tpScores ? scObj.tpScores[String(tp.col)] : null;
    if (raw !== null && raw !== undefined && String(raw).trim() !== '' && isFinite(Number(raw))) {
      const num = Math.min(100, Math.max(0, Number(raw)));
      if (!materiGroups[tp.materi]) materiGroups[tp.materi] = [];
      materiGroups[tp.materi].push(num);
      tpEntries.push({ tp: tp.tp, materi: tp.materi, score: num });
    }
  });

  const materiKeys = Object.keys(materiGroups);
  const components = [];
  materiKeys.forEach(function(k) {
    const arr = materiGroups[k];
    if (arr.length > 0) {
      const sum = arr.reduce(function(a, b) { return a + b; }, 0);
      components.push(sum / arr.length);
    }
  });

  if (scObj.sas !== null && scObj.sas !== undefined && String(scObj.sas).trim() !== '' && isFinite(Number(scObj.sas))) {
    components.push(Math.min(100, Math.max(0, Number(scObj.sas))));
  }

  const autoNa = components.length > 0
    ? components.reduce(function(a, b) { return a + b; }, 0) / components.length
    : null;

  let autoDescTinggi = '';
  let autoDescRendah = '';
  if (tpEntries.length > 0) {
    let maxItem = tpEntries[0];
    let minItem = tpEntries[0];
    tpEntries.forEach(function(item) {
      if (item.score > maxItem.score) maxItem = item;
      if (item.score < minItem.score) minItem = item;
    });
    const panggilan = (student.panggilan && String(student.panggilan).trim()) || String(student.nama || 'Siswa').trim().split(' ')[0];
    const cleanMax = String(maxItem.tp || '').trim().replace(/\.+$/, '');
    const cleanMin = String(minItem.tp || '').trim().replace(/\.+$/, '');
    autoDescTinggi = 'Ananda ' + panggilan + ' ' + (mapelObj.prefixTinggi || 'menunjukkan penguasaan dalam') + ' ' + cleanMax + '.';
    if (tpEntries.length > 1) {
      autoDescRendah = 'Ananda ' + panggilan + ' ' + (mapelObj.prefixRendah || 'membutuhkan penguatan dalam') + ' ' + cleanMin + '.';
    }
  }

  const hasManualNa = scObj.manualNa !== null && scObj.manualNa !== undefined && String(scObj.manualNa).trim() !== '' && isFinite(Number(scObj.manualNa));
  const nilaiAkhir = hasManualNa ? Math.min(100, Math.max(0, Number(scObj.manualNa))) : autoNa;

  const hasManualDT = scObj.manualDescTinggi !== null && scObj.manualDescTinggi !== undefined && String(scObj.manualDescTinggi).trim() !== '';
  const hasManualDR = scObj.manualDescRendah !== null && scObj.manualDescRendah !== undefined && String(scObj.manualDescRendah).trim() !== '';

  return {
    nilaiAkhir: nilaiAkhir,
    isManualNa: hasManualNa,
    descTinggi: hasManualDT ? String(scObj.manualDescTinggi).trim() : autoDescTinggi,
    descRendah: hasManualDR ? String(scObj.manualDescRendah).trim() : autoDescRendah
  };
}

/**
 * Menyinkronkan seluruh data aplikasi menjadi tab-tab tabel Google Sheets yang rapi & terstruktur!
 */
function syncReadableSheets_(ss, appObj) {
  if (!appObj || typeof appObj !== 'object') return;
  const sek = appObj.sekolah || {};
  const mapelList = Array.isArray(appObj.mapel) ? appObj.mapel : [];
  const tpMap = (appObj.tp && typeof appObj.tp === 'object') ? appObj.tp : {};
  const students = Array.isArray(appObj.students) ? appObj.students : [];

  // 1. Tab Identitas_Sekolah
  const identitasRows = [
    ['Nama Sekolah', sek.namaSekolah || ''],
    ['NPSN', sek.npsn || ''],
    ['NSS', sek.nss || ''],
    ['Alamat Sekolah', sek.alamat || ''],
    ['Desa / Kelurahan', sek.kelurahan || ''],
    ['Kecamatan', sek.kecamatan || ''],
    ['Kabupaten / Kota', sek.kabKota || ''],
    ['Provinsi', sek.provinsi || ''],
    ['Kepala Sekolah', sek.kepalaSekolah || ''],
    ['NIP / NUPTK Kepala Sekolah', sek.nuptkKepsek || ''],
    ['Wali Kelas', sek.waliKelas || ''],
    ['NIP Wali Kelas', sek.nipWali || ''],
    ['Kelas', sek.kelas || ''],
    ['Fase', sek.fase || ''],
    ['Semester', sek.semester || ''],
    ['Tahun Ajaran', sek.tahunAjaran || ''],
    ['Tempat & Tanggal Rapor', sek.tempatTanggal || ''],
    ['Logo Sekolah Terunggah', sek.logoDataUrl ? 'YA (Tersimpan)' : 'TIDAK'],
    ['Kop Surat Terunggah', sek.kopDataUrl ? 'YA (Tersimpan)' : 'TIDAK'],
    ['Terakhir Disinkronkan', new Date().toLocaleString('id-ID', { timeZone: 'Asia/Jakarta' })]
  ];
  writeStructuredTable_(ss, FIXED_TABS.IDENTITAS, ['Atribut Identitas', 'Nilai'], identitasRows, [1, 2]);

  // 2. Tab Data_Siswa
  const siswaHeaders = [
    'No', 'Nama Lengkap', 'Panggilan', 'NIS', 'NISN', 'L/P',
    'Tempat Lahir', 'Tanggal Lahir', 'Agama', 'Pendidikan Sebelumnya',
    'Nama Ayah', 'Nama Ibu', 'Pekerjaan Ayah', 'Pekerjaan Ibu', 'Alamat Siswa'
  ];
  const siswaRows = students.map(function(st, i) {
    return [
      st.no || (i + 1),
      st.nama || '',
      st.panggilan || '',
      st.nis || '',
      st.nisn || '',
      st.jk || 'L',
      st.tempatLahir || '',
      st.tanggalLahir || '',
      st.agama || 'Islam',
      st.pendidikanSebelumnya || '-',
      st.namaAyah || '-',
      st.namaIbu || '-',
      st.pekerjaanAyah || '-',
      st.pekerjaanIbu || '-',
      st.alamat || '-'
    ];
  });
  writeStructuredTable_(ss, FIXED_TABS.SISWA, siswaHeaders, siswaRows, [4, 5, 8]);

  // 3. Tab Master_TP (Daftar seluruh Mapel, Lingkup Materi & Tujuan Pembelajaran)
  const tpHeaders = ['ID Mapel', 'Mata Pelajaran', 'Urutan TP', 'Kode Kolom', 'Lingkup Materi', 'Tujuan Pembelajaran (TP)', 'Awalan Tertinggi', 'Awalan Terendah'];
  const tpRows = [];
  mapelList.forEach(function(m) {
    const tps = Array.isArray(tpMap[m.id]) ? tpMap[m.id] : [];
    tps.forEach(function(t, idx) {
      tpRows.push([
        m.id,
        m.nama || '',
        'TP ' + (idx + 1),
        String(t.col),
        t.materi || '',
        t.tp || '',
        m.prefixTinggi || '',
        m.prefixRendah || ''
      ]);
    });
  });
  writeStructuredTable_(ss, FIXED_TABS.MASTER_TP, tpHeaders, tpRows, [1, 3, 4]);

  // 4. Hitung seluruh hasil nilai untuk Tab Nilai_<Mapel> & Leger_Nilai
  const legerCalc = students.map(function(st, idx) {
    const mapelResults = {};
    let sum = 0;
    let count = 0;
    mapelList.forEach(function(m) {
      const tps = Array.isArray(tpMap[m.id]) ? tpMap[m.id] : [];
      const res = computeStudentMapelServer_(st, m, tps);
      mapelResults[m.id] = res;
      if (res.nilaiAkhir !== null) {
        sum += res.nilaiAkhir;
        count += 1;
      }
    });
    return {
      student: st,
      index: idx,
      mapelResults: mapelResults,
      jumlah: count > 0 ? Number(sum.toFixed(2)) : '',
      rataRataNum: count > 0 ? (sum / count) : null,
      rank: ''
    };
  });

  // Peringkat kompetisi (1, 2, 2, 4) hanya untuk siswa yang memiliki nilai
  const validAvgs = legerCalc
    .filter(function(r) { return r.rataRataNum !== null; })
    .map(function(r) { return r.rataRataNum; })
    .sort(function(a, b) { return b - a; });

  legerCalc.forEach(function(r) {
    if (r.rataRataNum !== null) {
      r.rank = validAvgs.indexOf(r.rataRataNum) + 1;
    }
  });

  // 5A. Tab Kokurikuler_8Dimensi (7 KAIH, Lintas Disiplin, Cara Lain - NSD.25.10.B)
  const dimKeys = ['keimanan', 'kewargaan', 'penalaran', 'kreativitas', 'kolaborasi', 'kemandirian', 'kesehatan', 'komunikasi'];
  const kokur8Headers = ['No', 'Nama Lengkap', '7KAIH_D1', '7KAIH_D2', '7KAIH_D3', '7KAIH_D4', '7KAIH_D5', '7KAIH_D6', '7KAIH_D7', '7KAIH_D8', 'Lintas_D1..D8', 'CaraLain_D1..D8'];
  const kokur8Rows = students.map(function(st, i) {
    const ks = st.kokurikulerScores || {};
    const k7 = ks.kaih7 || {};
    const lt = ks.lintas || {};
    const cl = ks.caraLain || {};
    const k7Vals = dimKeys.map(function(k) { return (k7[k] !== null && k7[k] !== undefined) ? k7[k] : ''; });
    const ltStr = dimKeys.map(function(k) { return (lt[k] !== null && lt[k] !== undefined) ? lt[k] : '-'; }).join('/');
    const clStr = dimKeys.map(function(k) { return (cl[k] !== null && cl[k] !== undefined) ? cl[k] : '-'; }).join('/');
    return [st.no || (i + 1), st.nama || ''].concat(k7Vals).concat([ltStr, clStr]);
  });
  writeStructuredTable_(ss, FIXED_TABS.KOKUR_8D, kokur8Headers, kokur8Rows, [11, 12]);

  // 5B. Tab Ekskul_Absen_Catatan
  const nonAkadHeaders = ['No', 'Nama Lengkap', 'Predikat Pramuka', 'Sakit', 'Izin', 'Tanpa Keterangan', 'Deskripsi Kokurikuler', 'Catatan Wali Kelas', 'Keputusan Sem 2'];
  const nonAkadRows = students.map(function(st, i) {
    const pred = (Array.isArray(st.ekskul) && st.ekskul[0] && st.ekskul[0].keterangan) ? st.ekskul[0].keterangan : '-';
    return [
      st.no || (i + 1),
      st.nama || '',
      pred,
      Number(st.sakit) || 0,
      Number(st.izin) || 0,
      Number(st.alfa) || 0,
      st.kokurikuler || '',
      st.catatan || '',
      st.keputusanNaik || 'Naik ke kelas II'
    ];
  });
  writeStructuredTable_(ss, FIXED_TABS.NON_AKADEMIK, nonAkadHeaders, nonAkadRows, [3]);

  // 6. Tab Leger_Nilai
  const legerHeaders = ['No', 'Nama Peserta Didik', 'NIS', 'NISN', 'L/P']
    .concat(mapelList.map(function(m) { return m.nama; }))
    .concat(['Jumlah', 'Rata-Rata', 'Peringkat', 'Sakit', 'Izin', 'Tanpa Keterangan']);

  const legerRows = legerCalc.map(function(r, i) {
    const st = r.student;
    const nilaiCols = mapelList.map(function(m) {
      const na = r.mapelResults[m.id] ? r.mapelResults[m.id].nilaiAkhir : null;
      return na !== null ? Number(na.toFixed(2)) : '';
    });
    return [
      st.no || (i + 1),
      st.nama || '',
      st.nis || '',
      st.nisn || '',
      st.jk || ''
    ].concat(nilaiCols).concat([
      r.jumlah,
      r.rataRataNum !== null ? Number(r.rataRataNum.toFixed(2)) : '',
      r.rank,
      Number(st.sakit) || 0,
      Number(st.izin) || 0,
      Number(st.alfa) || 0
    ]);
  });
  writeStructuredTable_(ss, FIXED_TABS.LEGER, legerHeaders, legerRows, [3, 4]);

  // 7. Tab Nilai per Mata Pelajaran Aktif (Nilai_<NamaMapel>)
  const activeNilaiTabNames = {};
  mapelList.forEach(function(m, mIdx) {
    const cleanName = String(m.nama || m.id).replace(/[\\/?*\[\]:]/g, ' ').trim();
    let tabName = ('Nilai_' + cleanName).substring(0, 31);
    if (activeNilaiTabNames[tabName]) {
      tabName = ('Nilai_' + (mIdx + 1) + '_' + cleanName).substring(0, 31);
    }
    activeNilaiTabNames[tabName] = true;

    const tps = Array.isArray(tpMap[m.id]) ? tpMap[m.id] : [];
    const mHeaders = ['No', 'Nama Peserta Didik', 'NISN']
      .concat(tps.map(function(_, i) { return 'TP ' + (i + 1); }))
      .concat(['SAS', 'Nilai Akhir', 'Mode Nilai', 'Deskripsi Capaian Tertinggi', 'Deskripsi Capaian Terendah']);

    const mRows = students.map(function(st, sIdx) {
      const scObj = (st.scores && st.scores[m.id]) || { tpScores: {}, sas: null };
      const res = legerCalc[sIdx].mapelResults[m.id];
      const tpVals = tps.map(function(t) {
        const v = scObj.tpScores ? scObj.tpScores[String(t.col)] : null;
        return (v !== null && v !== undefined && v !== '') ? Number(v) : '';
      });
      const sasVal = (scObj.sas !== null && scObj.sas !== undefined && scObj.sas !== '') ? Number(scObj.sas) : '';
      return [
        st.no || (sIdx + 1),
        st.nama || '',
        st.nisn || ''
      ].concat(tpVals).concat([
        sasVal,
        res.nilaiAkhir !== null ? Number(res.nilaiAkhir.toFixed(2)) : '',
        res.isManualNa ? 'Manual' : 'Otomatis',
        res.descTinggi || '',
        res.descRendah || ''
      ]);
    });

    writeStructuredTable_(ss, tabName, mHeaders, mRows, [3]);
  });

  // Sembunyikan tab teknis DB_JSON (dan hapus Sheet1 kosong bawaan jika ada) agar tampilan Spreadsheet bersih
  try {
    const dbSh = ss.getSheetByName(SHEET_DB);
    if (dbSh && ss.getSheets().length > 1 && !dbSh.isSheetHidden()) {
      dbSh.hideSheet();
    }
    const defaultSheet1 = ss.getSheetByName('Sheet1');
    if (defaultSheet1 && ss.getSheets().length > 1 && defaultSheet1.getLastRow() === 0) {
      ss.deleteSheet(defaultSheet1);
    }
  } catch (_) {}
}

/**
 * Membaca dan menggabungkan seluruh chunk JSON dari kolom A (baris 2 ke bawah).
 */
function readRawJsonFromSheet_(sh) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return '';
  const values = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  const chunks = [];
  for (let i = 0; i < values.length; i++) {
    const part = values[i][0];
    if (part !== null && part !== undefined && String(part) !== '') {
      chunks.push(String(part));
    }
  }
  return chunks.join('');
}

/**
 * Menulis string JSON ke sheet DB_JSON dengan pemecahan chunk 45.000 karakter per sel.
 */
function writeRawJsonToSheet_(sh, jsonString) {
  const payload = String(jsonString || '');
  const chunks = [];
  if (payload.length === 0) {
    chunks.push('');
  } else {
    for (let offset = 0; offset < payload.length; offset += CHUNK_SIZE) {
      chunks.push(payload.substring(offset, offset + CHUNK_SIZE));
    }
  }

  const prevLastRow = sh.getLastRow();
  if (prevLastRow >= 2) {
    sh.getRange(2, 1, prevLastRow - 1, 3).clearContent();
  }

  const nowIso = new Date().toISOString();
  const rows = chunks.map(function(chunk, idx) {
    return [chunk, idx === 0 ? nowIso : '', idx + 1];
  });

  const targetRange = sh.getRange(2, 1, rows.length, 3);
  sh.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  targetRange.setValues(rows);
  return nowIso;
}

/**
 * Memuat data aplikasi dari sheet DB_JSON (sekaligus memastikan tab-tab Google Sheets terstruktur sudah terbentuk).
 */
function loadAppData(defaultPayload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTargetSpreadsheet_();
    const sh = getOrCreateDbSheet_(ss);
    const raw = readRawJsonFromSheet_(sh);

    if (raw && raw.trim() !== '') {
      try {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') {
          // Jika tab terstruktur belum ada (misal baru update dari versi lama), langsung bentuk otomatis!
          if (!ss.getSheetByName(FIXED_TABS.SISWA) || !ss.getSheetByName(FIXED_TABS.LEGER)) {
            syncReadableSheets_(ss, parsed);
            SpreadsheetApp.flush();
          }
          return {
            ok: true,
            source: 'sheets',
            data: parsed,
            spreadsheetUrl: ss.getUrl(),
            spreadsheetName: ss.getName()
          };
        }
      } catch (parseErr) {
        if (!defaultPayload) {
          return { ok: false, error: 'Format JSON pada sheet DB_JSON tidak valid: ' + parseErr.message };
        }
      }
    }

    if (defaultPayload && String(defaultPayload).trim() !== '') {
      const parsedDefault = typeof defaultPayload === 'string'
        ? JSON.parse(defaultPayload)
        : defaultPayload;
      const serialized = JSON.stringify(parsedDefault);
      writeRawJsonToSheet_(sh, serialized);
      syncReadableSheets_(ss, parsedDefault);
      SpreadsheetApp.flush();
      return {
        ok: true,
        source: 'initialized',
        data: parsedDefault,
        spreadsheetUrl: ss.getUrl(),
        spreadsheetName: ss.getName()
      };
    }

    return {
      ok: true,
      source: 'empty',
      data: null,
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: ss.getName()
    };
  } catch (err) {
    return {
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

/**
 * Menyimpan state aplikasi ke DB_JSON DAN memperbarui seluruh tab tabel Google Sheets yang rapi.
 */
function saveAppData(jsonString) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!jsonString || String(jsonString).trim() === '') {
      return { ok: false, error: 'Payload data kosong, penyimpanan dibatalkan.' };
    }
    const parsed = typeof jsonString === 'string' ? JSON.parse(jsonString) : jsonString;
    const normalized = JSON.stringify(parsed);

    const ss = getTargetSpreadsheet_();
    const sh = getOrCreateDbSheet_(ss);
    const timestamp = writeRawJsonToSheet_(sh, normalized);
    syncReadableSheets_(ss, parsed);
    SpreadsheetApp.flush();

    return {
      ok: true,
      timestamp: timestamp,
      chunks: Math.ceil(normalized.length / CHUNK_SIZE),
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: ss.getName()
    };
  } catch (err) {
    return {
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

/**
 * Mengembalikan data di sheet DB_JSON dan seluruh tab Google Sheets ke payload awal (defaultPayload).
 */
function resetAppData(defaultPayload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getTargetSpreadsheet_();
    const sh = getOrCreateDbSheet_(ss);
    if (!defaultPayload || String(defaultPayload).trim() === '') {
      const lastRow = sh.getLastRow();
      if (lastRow >= 2) {
        sh.getRange(2, 1, lastRow - 1, 3).clearContent();
      }
      SpreadsheetApp.flush();
      return {
        ok: true,
        source: 'cleared',
        data: null,
        timestamp: new Date().toISOString(),
        spreadsheetUrl: ss.getUrl()
      };
    }

    const parsedDefault = typeof defaultPayload === 'string'
      ? JSON.parse(defaultPayload)
      : defaultPayload;
    const normalized = JSON.stringify(parsedDefault);
    const timestamp = writeRawJsonToSheet_(sh, normalized);
    syncReadableSheets_(ss, parsedDefault);
    SpreadsheetApp.flush();

    return {
      ok: true,
      source: 'reset',
      data: parsedDefault,
      timestamp: timestamp,
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: ss.getName()
    };
  } catch (err) {
    return {
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}
