// =========================================================================
// KONFIGURASI PANGKALAN DATA, GOOGLE DRIVE & MASTER ADMIN (VERSI 2 - PRO)
// =========================================================================
const SPREADSHEET_ID = '1T5GI_JYv6w1wWSEvkvzrUP7c0wD8bcRg7NrC33C6z6U';
const CALENDAR_ID = 'c_18ffddb61ee586880d8987d2177bbaf299449c3cb5982655816fd4724f71c640@group.calendar.google.com'; // v3.3: SATU-SATUNYA sumber ID kalendar Takwim Rasmi SEBAYU — semua bacaan kalendar (dashboard, ringkas, analitik, uji) guna pemalar ini sahaja; JANGAN baca dari Sheet, panel admin atau parameter
const DRIVE_FOLDER_ID = '1rlBY-1oMe8jJIYmk1GBDaAHFkFoWUXZp';
const ADMIN_USER_DEFAULT = 'admin';
const ADMIN_PASS_DEFAULT = '202020';
const SENARAI_UNIT = ['Pentadbiran', 'Kurikulum', 'HEM', 'Kokurikulum', 'PPKI'];
// --- v3 PANTAS: cache pelayan (ScriptCache) supaya panggilan berulang tidak baca Sheet/Drive semula ---
const VERSI_PORTAL = 'v3.0';
const TTL_DASHBOARD = 300;   // 5 minit
const TTL_KALENDAR = 600;    // 10 minit
const TTL_DRIVE = 120;       // 2 minit
const TTL_ANALITIK = 300;    // 5 minit

function getSS() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ---------- v3: CACHE & BACAAN PANTAS ----------
function cacheBaca(kunci) {
  try { const v = CacheService.getScriptCache().get(kunci); return v ? JSON.parse(v) : null; }
  catch (e) { return null; }
}
function cacheSimpan(kunci, nilai, ttl) {
  try { CacheService.getScriptCache().put(kunci, JSON.stringify(nilai), ttl || TTL_DASHBOARD); } catch (e) {}
}
function cacheBuang(kunci) {
  try { CacheService.getScriptCache().remove(kunci); } catch (e) {}
}
function batalCacheDashboard() {
  cacheBuang('dash_v3'); cacheBuang('ringan_v3'); cacheBuang('analitik_v3'); cacheBuang('kalendar_v3');
}
// Baca SATU sheet dengan SATU panggilan sahaja (getDataRange), bukan getRange berulang kali.
function bacaSheet(nama) {
  const sh = getSS().getSheetByName(nama);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getDataRange().getDisplayValues();
}
function bacaSheetNilai(nama) {
  const sh = getSS().getSheetByName(nama);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getDataRange().getValues();
}

function dapatkanFolderInduk() {
  return DriveApp.getFolderById(DRIVE_FOLDER_ID);
}

// =========================================================================
// PINTU MASUK WEB APP (MENYOKONG APPS SCRIPT & GITHUB PAGES / FETCH API)
// =========================================================================
function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    const hasil = handleApiCall(e.parameter.action, null, e.parameter);
    return ContentService.createTextOutput(JSON.stringify(hasil))
      .setMimeType(ContentService.MimeType.JSON);
  }
  try {
    return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Portal Pengurusan Digital - SMK Sungai Bayor')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      mesej: 'API Portal Pengurusan Digital v2 aktif dan bersedia.'
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    const hasil = handleApiCall(req.action, req.auth || null, req.payload || {});
    return ContentService.createTextOutput(JSON.stringify(hasil))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      mesej: 'Ralat pelayan: ' + err.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function handleApiCall(action, auth, payload) {
  const p = payload || {};
  switch (action) {
    // Dashboard & Kalendar (v3 pantas)
    case 'getDashboardData': return getDashboardData();
    case 'getDashboardRingan': return getDashboardRingan();
    case 'getAnalitik': return getAnalitikData();
    case 'getStatusSistem': return getStatusSistem();
    case 'getKalendarRingkas': return getKalendarAktivitiCached(CALENDAR_ID, 60);
    case 'loginMasterAdmin': return loginMasterAdmin(p.user, p.pass);
    case 'ujiSambunganKalendar': return ujiSambunganKalendar(auth);
    case 'simpanTetapanAdmin': return simpanTetapanAdmin(auth, p);
    case 'uploadGambarKeDrive': return uploadGambarKeDrive(auth, p.base64, p.namaFail, p.mime, p.kunci);
    case 'janaSubfolderUnitAdmin': return janaSubfolderUnitAdmin(auth);

    // Pengurusan Fail Google Drive Canggih (Terbuka di semua folder unit)
    case 'bacaIsiFolderDrive': return bacaIsiFolderDrive(p.folderId, !!p.paksaSegar);
    case 'ciptaSubfolderDrive': return ciptaSubfolderDrive(p.parentId, p.namaBaru);
    case 'ciptaSubfolderDriveAdmin': return ciptaSubfolderDrive(p.parentId, p.namaBaru);
    case 'mulaResumableUpload': return mulaResumableUpload(p.parentId, p.namaFail, p.mime, p.saiz, p.origin);
    case 'sahkanFailUpload': return sahkanFailUpload(p.fileId);
    case 'uploadFailKeFolder': return uploadFailKeFolder(p.parentId, p.base64, p.namaFail, p.mime);
    case 'uploadFailKeFolderAdmin': return uploadFailKeFolder(p.parentId, p.base64, p.namaFail, p.mime);
    case 'tukarNamaItemDrive': return tukarNamaItemDrive(p.itemId, p.jenis, p.namaBaru);
    case 'padamItemDrive': return padamItemDrive(p.itemId, p.jenis);
    case 'pindahItemDrive': return pindahItemDrive(p.itemId, p.jenis, p.targetFolderId);

    // Pengurusan Kandungan Portal (Master Admin)
    case 'tambahPengumumanAdmin': return tambahPengumumanAdmin(auth, p);
    case 'tambahPautanAdmin': return tambahPautanAdmin(auth, p);
    case 'tambahRetenAdmin': return tambahRetenAdmin(auth, p);
    case 'tambahPencapaianAdmin': return tambahPencapaianAdmin(auth, p.tajuk);
    case 'simpanMenuUnitAdmin': return simpanMenuUnitAdmin(auth, p.unitList);
    case 'padamBarisAdmin': return padamBarisAdmin(auth, p.tab, p.row);
    case 'dapatkanSenaraiPelawatAdmin': return dapatkanSenaraiPelawatAdmin(auth);
    case 'simpanPelawat': return simpanPelawat(p);
    default: return { ok: false, mesej: 'Tindakan tidak dikenali: ' + action };
  }
}

// =========================================================================
// JALANKAN SEKALI (Run > setupDatabase) UNTUK BINA TAB & 5 SUBFOLDER DRIVE
// =========================================================================
function setupDatabase() {
  cacheBuang('db_ok_v3'); batalCacheDashboard();
  const ss = getSS();

  let sTetapan = ss.getSheetByName('Tetapan') || ss.insertSheet('Tetapan');
  sTetapan.clear();
  sTetapan.appendRow(['Kunci', 'Nilai', 'Catatan']);
  sTetapan.getRange(2, 1, 16, 3).setValues([
    ['NAMA_SEKOLAH', 'SMK SUNGAI BAYOR', 'Tajuk utama sekolah'],
    ['MOTO_SEKOLAH', 'Ilmu • Disiplin • Kecemerlangan', 'Motto pada banner hero'],
    ['SLOGAN_SIDEBAR', 'Bersama Membina Insan Cemerlang', 'Kata-kata atas sidebar'],
    ['SLOGAN_BAWAH_SIDEBAR', 'Terus Melangkah Jaya', 'Subtajuk bawah sidebar'],
    ['KATA_HIKMAH', 'Usaha hari ini, kejayaan esok', 'Kata hikmah bawah tarikh'],
    ['TAJUK_RETEN', 'Reten Sebayu 2026', 'Tajuk jadual reten sekolah'],
    // v3.3: baris CALENDAR_ID dibuang dari seed — ID kalendar kini hanya di baris ke-5 (pemalar CALENDAR_ID); Sheet tidak lagi dibaca untuk kalendar
    ['MOD_HEADER', 'standard', 'standard = teks+gambar kanan | penuh = banner penuh'],
    ['URL_HEADER_SEKOLAH', 'https://images.unsplash.com/photo-1562774053-701939374585?auto=format&fit=crop&w=1200&q=80', 'Gambar header atas sekolah'],
    ['URL_GAMBAR_HERO', 'https://images.unsplash.com/photo-1562774053-701939374585?auto=format&fit=crop&w=1200&q=80', 'Gambar bangunan pada banner hero'],
    ['URL_LOGO_SEKOLAH', '', 'URL Logo Sekolah'],
    ['URL_JATA', '', 'URL Jata Negeri / KPM'],
    ['TELEFON', '05-8394123', 'Nombor telefon footer'],
    ['EMEL', 'smksb@moe.edu.my', 'Emel rasmi footer'],
    ['LAMAN_WEB', 'www.smksungaibayor.edu.my', 'Laman web footer'],
    ['ADMIN_CRED', ADMIN_USER_DEFAULT + ':' + ADMIN_PASS_DEFAULT, 'Username:Password Master Admin']
  ]);

  let sPengumuman = ss.getSheetByName('Pengumuman') || ss.insertSheet('Pengumuman');
  sPengumuman.clear();
  sPengumuman.appendRow(['Tajuk', 'Tarikh', 'Kategori', 'Status_Baru', 'Pautan']);
  sPengumuman.getRange(2, 1, 4, 5).setValues([
    ['Tujuh teras strategik RPM 2026–2035', '02/12/2026', 'penting', 'YA', '#'],
    ['Notis: Borang Semakan Akhir Tahun 2026', '25/11/2026', 'info', 'YA', '#'],
    ['Keputusan Pencapaian Kokurikulum 2026', '18/11/2026', 'koko', 'TIDAK', '#'],
    ['Jadual Peperiksaan SPM 2026', '10/11/2026', 'akademik', 'TIDAK', '#']
  ]);

  let sPautan = ss.getSheetByName('Pautan_Pantas') || ss.insertSheet('Pautan_Pantas');
  sPautan.clear();
  sPautan.appendRow(['Tajuk', 'Ikon_FA', 'Warna_Tema', 'Pautan']);
  sPautan.getRange(2, 1, 6, 4).setValues([
    ['Data Ponteng 2026', 'fa-clipboard-list', 'blue', 'https://docs.google.com/spreadsheets'],
    ['Rekod PBD PAT 2026', 'fa-chart-column', 'green', 'https://docs.google.com/spreadsheets'],
    ['Jadual SPM 2026', 'fa-chart-line', 'amber', 'https://drive.google.com'],
    ['Ciri Murid Yang Ingin Dicapai', 'fa-5', 'sky', '#'],
    ['Berdaya Tahan', 'fa-brain', 'purple', '#'],
    ['Berkemahiran', 'fa-gem', 'teal', '#']
  ]);

  let sReten = ss.getSheetByName('Reten_Sekolah') || ss.insertSheet('Reten_Sekolah');
  sReten.clear();
  sReten.appendRow(['Tingkatan', 'Kelas', 'LM', 'PM', 'LL', 'PL', 'P', 'Jumlah']);
  sReten.getRange(2, 1, 4, 8).setValues([
    ['T3', '3 KAA', 13, 15, 13, 15, 0, 28],
    ['T3', '3 DEDIKASI', 11, 16, 11, 16, 0, 27],
    ['T3', '3 BAKTI', 14, 13, 14, 13, 0, 27],
    ['T2', '2 KHAS', 9, 17, 9, 17, 0, 26]
  ]);

  let sPencapaian = ss.getSheetByName('Pencapaian') || ss.insertSheet('Pencapaian');
  sPencapaian.clear();
  sPencapaian.appendRow(['Tajuk_Pencapaian']);
  sPencapaian.getRange(2, 1, 3, 1).setValues([
    ['Anugerah Sekolah Cemerlang'],
    ['Pencapaian Kokurikulum'],
    ['Pencapaian Akademik']
  ]);

  let sPelawat = ss.getSheetByName('Daftar_Pelawat') || ss.insertSheet('Daftar_Pelawat');
  sPelawat.clear();
  sPelawat.appendRow(['Masa_Daftar', 'Nama_Pelawat', 'Agensi_Organisasi', 'No_Telefon', 'Tujuan_Lawatan']);

  pastikanSubfolderUnit(true);
  CalendarApp.getDefaultCalendar().getName();
  SpreadsheetApp.flush();
}

function dapatkanAtauCiptaSubfolder(parentFolder, nama) {
  const it = parentFolder.getFoldersByName(nama);
  if (it.hasNext()) return it.next();
  const f = parentFolder.createFolder(nama);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return f;
}

function ekstrakFolderId(teks) {
  const s = String(teks || '').trim();
  if (!s || s === '#' || s === 'https://drive.google.com' || s === 'https://drive.google.com/') return '';
  const m1 = s.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (m1) return m1[1];
  const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m2) return m2[1];
  if (/^[a-zA-Z0-9_-]{15,}$/.test(s)) return s;
  return '';
}

function pastikanSubfolderUnit(paksaReset) {
  const ss = getSS();
  let sMenu = ss.getSheetByName('Menu_Unit') || ss.insertSheet('Menu_Unit');
  const peneranganAsal = {
    'Pentadbiran': 'Fail Pengurusan & Pentadbiran Sekolah',
    'Kurikulum': 'Jadual Waktu, Panitia & Rekod PBD',
    'HEM': 'Kehadiran APDM, Disiplin & Kebajikan Murid',
    'Kokurikulum': 'PAJSK, Unit Beruniform, Kelab & Sukan',
    'PPKI': 'Pengurusan RPI, PAPR & Program Pendidikan Khas'
  };

  const sediaAda = {};
  if (!paksaReset && sMenu.getLastRow() > 1) {
    const numCols = Math.max(4, sMenu.getLastColumn());
    const rows = sMenu.getRange(2, 1, sMenu.getLastRow() - 1, numCols).getDisplayValues();
    rows.forEach(r => {
      if (r[0]) {
        const fid = ekstrakFolderId(r[3]) || ekstrakFolderId(r[1]);
        sediaAda[r[0]] = {
          pautan: r[1] || '',
          penerangan: r[2] || peneranganAsal[r[0]] || '',
          folderId: fid
        };
      }
    });
  }

  let perluTulisSemula = paksaReset || sMenu.getLastRow() <= 1 || sMenu.getLastColumn() < 4;
  const folderInduk = dapatkanFolderInduk();
  const barisBaru = [];

  SENARAI_UNIT.forEach(unit => {
    const info = sediaAda[unit] || {};
    let fid = info.folderId || '';
    let url = info.pautan || '';
    const desc = info.penerangan || peneranganAsal[unit] || '';

    if (!fid) {
      const sub = dapatkanAtauCiptaSubfolder(folderInduk, unit);
      fid = sub.getId();
      url = 'https://drive.google.com/drive/folders/' + fid;
      perluTulisSemula = true;
    } else if (!url.includes('drive.google.com')) {
      url = 'https://drive.google.com/drive/folders/' + fid;
      perluTulisSemula = true;
    }
    barisBaru.push([unit, url, desc, fid]);
  });

  if (perluTulisSemula) {
    sMenu.clear();
    sMenu.appendRow(['Unit', 'Pautan_Google', 'Penerangan', 'Folder_ID']);
    sMenu.getRange(2, 1, barisBaru.length, 4).setValues(barisBaru);
    SpreadsheetApp.flush();
  }
}

function pastikanPangkalanDataWujud() {
  // v3: semak sekali sahaja sejam melalui cache — JANGAN imbas folder Drive setiap kali dashboard dimuat.
  if (cacheBaca('db_ok_v3')) return;
  const ss = getSS();
  if (!ss.getSheetByName('Tetapan')) {
    setupDatabase();
  } else {
    const sMenu = ss.getSheetByName('Menu_Unit');
    if (!sMenu || sMenu.getLastRow() <= 1) pastikanSubfolderUnit(false);
  }
  cacheSimpan('db_ok_v3', { ok: true }, 3600);
}

// =========================================================================
// PENGURUSAN FAIL GOOGLE DRIVE CANGGIH (BACA, CIPTA, UPLOAD, RENAME, PINDAH, PADAM)
// =========================================================================
function bacaIsiFolderDrive(folderInput, paksaSegar) {
  const fidAwal = ekstrakFolderId(folderInput) || DRIVE_FOLDER_ID;
  const kunciCache = 'drive_v37_' + fidAwal; // v3.7: kunci baharu — entri cache lama tiada pratonton subfolder
  if (!paksaSegar) {
    const cached = cacheBaca(kunciCache);
    if (cached) { cached.cacheHit = true; return cached; }
  }
  try {
    const fid = ekstrakFolderId(folderInput) || DRIVE_FOLDER_ID;
    const folder = DriveApp.getFolderById(fid);

    const folders = [];
    const fIt = folder.getFolders();
    while (fIt.hasNext()) {
      const sf = fIt.next();
      if (sf.isTrashed()) continue;
      const upd = sf.getLastUpdated();
      const item = {
        id: sf.getId(),
        nama: sf.getName(),
        url: sf.getUrl(),
        tarikh: Utilities.formatDate(upd, 'Asia/Kuala_Lumpur', 'dd/MM/yyyy HH:mm'),
        updatedTs: upd.getTime(),
        bilanganFail: 0,
        adaLebih: false,
        pratonton: []
      };
      // v3.6: pratonton isi subfolder — 4 fail pertama + bilangan fail (untuk kad folder kaca)
      try {
        const isi = sf.getFiles();
        let bil = 0;
        while (isi.hasNext() && bil < 500) {
          const pf = isi.next();
          if (pf.isTrashed()) continue;
          bil++;
          if (item.pratonton.length < 4) {
            const pm = pf.getMimeType() || '';
            item.pratonton.push({
              nama: pf.getName(),
              thumbnailUrl: 'https://drive.google.com/thumbnail?id=' + pf.getId() + '&sz=w200',
              mime: pm,
              kategori: kategorikanMime(pm, pf.getName())
            });
          }
        }
        item.bilanganFail = bil;
        item.adaLebih = isi.hasNext();
      } catch (e) { /* pratonton gagal — kad tunjuk grid kosong */ }
      folders.push(item);
    }
    folders.sort((a, b) => a.nama.localeCompare(b.nama));

    const files = [];
    const flIt = folder.getFiles();
    while (flIt.hasNext()) {
      const fl = flIt.next();
      if (fl.isTrashed()) continue;
      const flId = fl.getId();
      const mime = fl.getMimeType() || '';
      const saizBytes = fl.getSize() || 0;
      const upd = fl.getLastUpdated();

      files.push({
        id: flId,
        nama: fl.getName(),
        url: fl.getUrl(),
        previewUrl: 'https://drive.google.com/file/d/' + flId + '/preview',
        downloadUrl: 'https://drive.google.com/uc?export=download&id=' + flId,
        thumbnailUrl: 'https://drive.google.com/thumbnail?id=' + flId + '&sz=w480',
        mime: mime,
        kategori: kategorikanMime(mime, fl.getName()),
        saiz: formatSaizFail(saizBytes),
        sizeBytes: saizBytes,
        tarikh: Utilities.formatDate(upd, 'Asia/Kuala_Lumpur', 'dd/MM/yyyy HH:mm'),
        updatedTs: upd.getTime()
      });
    }
    files.sort((a, b) => a.nama.localeCompare(b.nama));

    const pecahan = {};
    let jumlahSaizBytes = 0;
    files.forEach(f => { pecahan[f.kategori] = (pecahan[f.kategori] || 0) + 1; jumlahSaizBytes += (f.sizeBytes || 0); });
    const hasil = {
      ok: true, cacheHit: false,
      folder: { id: folder.getId(), nama: folder.getName(), url: folder.getUrl() },
      folders: folders,
      files: files.slice(0, 300),
      jumlahFailPenuh: files.length,
      pecahan: pecahan,
      jumlahSaizBytes: jumlahSaizBytes,
      jumlahSaiz: formatSaizFail(jumlahSaizBytes)
    };
    cacheSimpan(kunciCache, hasil, TTL_DRIVE);
    return hasil;
  } catch (err) {
    return { ok: false, mesej: 'Gagal membuka folder Google Drive: ' + err.message };
  }
}

function kategorikanMime(mime, nama) {
  const m = String(mime || '').toLowerCase();
  const n = String(nama || '').toLowerCase();
  if (m.includes('image') || /\.(png|jpe?g|gif|webp|bmp|svg)$/.test(n)) return 'imej';
  if (m.includes('pdf') || n.endsWith('.pdf')) return 'pdf';
  if (m.includes('spreadsheet') || m.includes('excel') || m.includes('sheet') || /\.(xlsx?|csv)$/.test(n)) return 'excel';
  if (m.includes('document') || m.includes('word') || /\.(docx?|rtf|txt)$/.test(n)) return 'dokumen';
  if (m.includes('presentation') || m.includes('powerpoint') || /\.(pptx?)$/.test(n)) return 'slaid';
  if (m.includes('video') || /\.(mp4|mov|avi|mkv|webm)$/.test(n)) return 'video';
  if (m.includes('audio') || /\.(mp3|wav|m4a|ogg)$/.test(n)) return 'audio';
  if (m.includes('zip') || m.includes('rar') || m.includes('compressed') || /\.(zip|rar|7z)$/.test(n)) return 'arkib';
  return 'lain';
}

function ciptaSubfolderDrive(parentId, namaBaru) {
  const nama = String(namaBaru || '').trim();
  if (!nama) return { ok: false, mesej: 'Sila masukkan nama folder baharu.' };
  try {
    const induk = DriveApp.getFolderById(ekstrakFolderId(parentId) || DRIVE_FOLDER_ID);
    const sub = induk.createFolder(nama);
    try { sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return {
      ok: true,
      folder: { id: sub.getId(), nama: sub.getName(), url: sub.getUrl() },
      mesej: 'Folder "' + nama + '" berjaya dicipta dalam Google Drive!'
    };
  } catch (err) {
    return { ok: false, mesej: 'Gagal mencipta folder: ' + err.message };
  }
}

function uploadFailKeFolder(parentId, base64Data, namaFail, jenisMime) {
  try {
    if (!base64Data) return { ok: false, mesej: 'Data fail kosong.' };
    const induk = DriveApp.getFolderById(ekstrakFolderId(parentId) || DRIVE_FOLDER_ID);
    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(bytes, jenisMime || 'application/octet-stream', namaFail || ('Fail_' + Date.now()));
    const file = induk.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return {
      ok: true,
      file: { id: file.getId(), nama: file.getName(), url: file.getUrl() },
      mesej: 'Fail "' + file.getName() + '" berjaya dimuat naik!'
    };
  } catch (err) {
    return { ok: false, mesej: 'Gagal memuat naik "' + namaFail + '": ' + err.message };
  }
}


/**
 * MUAT NAIK TANPA HAD SAIZ (Google Drive Resumable Upload API)
 * Membina sesi muat naik terus antara pelayar pengguna dan pelayan Google Drive
 * (tiada had 25MB/50MB Apps Script — menyokong fail ratusan MB hingga berbilang GB).
 */
function mulaResumableUpload(parentId, namaFail, jenisMime, saizFail, origin) {
  try {
    const pid = ekstrakFolderId(parentId) || DRIVE_FOLDER_ID;
    const initUrl = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true';
    const metadata = {
      name: namaFail || ('Fail_' + Date.now()),
      parents: [pid]
    };

    const headers = {
      'Authorization': 'Bearer ' + ScriptApp.getOAuthToken(),
      'Content-Type': 'application/json; charset=UTF-8',
      'X-Upload-Content-Type': jenisMime || 'application/octet-stream'
    };
    if (saizFail !== undefined && saizFail !== null && Number(saizFail) >= 0) {
      headers['X-Upload-Content-Length'] = String(saizFail);
    }
    if (origin) {
      headers['Origin'] = String(origin).trim();
    }

    const res = UrlFetchApp.fetch(initUrl, {
      method: 'post',
      headers: headers,
      payload: JSON.stringify(metadata),
      muteHttpExceptions: true
    });

    const code = res.getResponseCode();
    if (code < 200 || code >= 300) {
      return { ok: false, mesej: 'Gagal memulakan sesi Google Drive (HTTP ' + code + '): ' + res.getContentText() };
    }

    const allHeaders = res.getAllHeaders();
    let uploadUrl = allHeaders['Location'] || allHeaders['location'] || '';
    if (!uploadUrl) {
      Object.keys(allHeaders).forEach(k => {
        if (k.toLowerCase() === 'location') uploadUrl = allHeaders[k];
      });
    }

    if (!uploadUrl) {
      return { ok: false, mesej: 'Pautan sesi muat naik tidak dikembalikan oleh Google Drive.' };
    }

    return { ok: true, uploadUrl: uploadUrl };
  } catch (err) {
    return { ok: false, mesej: 'Ralat sesi Resumable Upload: ' + err.message };
  }
}

/**
 * Sahkan kebenaran perkongsian fail selepas muat naik terus selesai
 */
function sahkanFailUpload(fileId) {
  try {
    if (!fileId) return { ok: false, mesej: 'ID fail kosong.' };
    const file = DriveApp.getFileById(fileId);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return { ok: true, id: file.getId(), nama: file.getName(), url: file.getUrl() };
  } catch (err) {
    return { ok: false, mesej: 'Fail berjaya dimuat naik, tetapi gagal kemas kini kongsi: ' + err.message };
  }
}

/**
 * JALANKAN SEKALI (Run > sahkanKebenaranUpload) jika menaik taraf daripada v2
 * supaya Apps Script mendapat kebenaran UrlFetchApp untuk muat naik tanpa had saiz.
 */
function sahkanKebenaranUpload() {
  dapatkanFolderInduk().getName();
  UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=user', {
    headers: { 'Authorization': 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  return 'Kebenaran muat naik tanpa had saiz (Google Drive Resumable API) telah aktif!';
}

function tukarNamaItemDrive(itemId, jenis, namaBaru) {
  const nama = String(namaBaru || '').trim();
  if (!itemId || !nama) return { ok: false, mesej: 'Nama baharu tidak sah.' };
  try {
    if (jenis === 'folder') {
      DriveApp.getFolderById(itemId).setName(nama);
    } else {
      DriveApp.getFileById(itemId).setName(nama);
    }
    return { ok: true, mesej: 'Nama berjaya ditukar kepada "' + nama + '".' };
  } catch (err) {
    return { ok: false, mesej: 'Gagal menukar nama: ' + err.message };
  }
}

function padamItemDrive(itemId, jenis) {
  if (!itemId) return { ok: false, mesej: 'ID item tidak sah.' };
  try {
    if (jenis === 'folder') {
      DriveApp.getFolderById(itemId).setTrashed(true);
    } else {
      DriveApp.getFileById(itemId).setTrashed(true);
    }
    return { ok: true, mesej: 'Item berjaya dialihkan ke Tong Sampah (Trash) Google Drive.' };
  } catch (err) {
    return { ok: false, mesej: 'Gagal memadam item: ' + err.message };
  }
}

function pindahItemDrive(itemId, jenis, targetFolderId) {
  const destId = ekstrakFolderId(targetFolderId);
  if (!itemId || !destId) return { ok: false, mesej: 'Folder destinasi tidak sah.' };
  if (itemId === destId) return { ok: false, mesej: 'Tidak boleh memindahkan folder ke dalam dirinya sendiri.' };
  try {
    const destFolder = DriveApp.getFolderById(destId);
    if (jenis === 'folder') {
      DriveApp.getFolderById(itemId).moveTo(destFolder);
    } else {
      DriveApp.getFileById(itemId).moveTo(destFolder);
    }
    return { ok: true, mesej: 'Berjaya dipindahkan ke folder "' + destFolder.getName() + '".' };
  } catch (err) {
    return { ok: false, mesej: 'Gagal memindahkan item: ' + err.message };
  }
}

function formatSaizFail(bytes) {
  if (!bytes || bytes === 0) return 'Fail Google';
  const k = 1024;
  const unit = ['B', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + unit[i];
}

// =========================================================================
// PENGESAHAN MASTER ADMIN
// =========================================================================
function semakKredensial(auth) {
  if (!auth || !auth.user || !auth.pass) return false;
  // v3: baca ADMIN_CRED dari cache dahulu — elak baca Sheet penuh setiap semakan.
  let expected = cacheBaca('admin_cred_v3');
  if (!expected) {
    expected = ADMIN_USER_DEFAULT + ':' + ADMIN_PASS_DEFAULT;
    const rows = bacaSheet('Tetapan');
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === 'ADMIN_CRED' && rows[i][1]) { expected = String(rows[i][1]).trim(); break; }
    }
    cacheSimpan('admin_cred_v3', expected, 600);
  }
  return (String(auth.user).trim() + ':' + String(auth.pass).trim()) === expected;
}

function loginMasterAdmin(username, password) {
  pastikanPangkalanDataWujud();
  if (semakKredensial({ user: username, pass: password })) {
    return { ok: true, mesej: 'Log masuk Master Admin berjaya.' };
  }
  return { ok: false, mesej: 'Nama pengguna atau kata laluan salah.' };
}

// =========================================================================
// MUAT DATA DASHBOARD (GOOGLE SHEETS + DRIVE UNIT + GOOGLE CALENDAR)
// =========================================================================
function getDashboardData() {
  const cached = cacheBaca('dash_v3');
  if (cached) { cached.cacheHit = true; cached.masaMs = 0; return cached; }
  const mula = new Date().getTime();
  pastikanPangkalanDataWujud();

  const tetapan = {};
  bacaSheet('Tetapan').slice(1).forEach(r => { if (r[0] && r[0] !== 'ADMIN_CRED') tetapan[r[0]] = r[1]; });

  const pengumuman = [];
  bacaSheet('Pengumuman').slice(1).forEach((r, idx) => {
    if (r[0]) pengumuman.push({ row: idx + 2, tajuk: r[0], tarikh: r[1], kategori: r[2], baru: String(r[3]).toUpperCase() === 'YA', pautan: r[4] || '#' });
  });

  const pautanPantas = [];
  bacaSheet('Pautan_Pantas').slice(1).forEach((r, idx) => {
    if (r[0]) pautanPantas.push({ row: idx + 2, tajuk: r[0], ikon: r[1] || 'fa-link', warna: r[2] || 'blue', pautan: r[3] || '#' });
  });

  const reten = [];
  let jumlahKeseluruhan = 0;
  bacaSheetNilai('Reten_Sekolah').slice(1).forEach((r, idx) => {
    if (r[0] || r[1]) {
      const jum = Number(r[7]) || 0;
      jumlahKeseluruhan += jum;
      reten.push({ row: idx + 2, ting: r[0], kelas: r[1], lm: r[2], pm: r[3], ll: r[4], pl: r[5], p: r[6], jumlah: jum });
    }
  });

  const pencapaian = [];
  bacaSheet('Pencapaian').slice(1).forEach((r, idx) => { if (r[0]) pencapaian.push({ row: idx + 2, tajuk: r[0] }); });

  const menuUnit = {};
  bacaSheet('Menu_Unit').slice(1).forEach(r => {
    if (r[0]) {
      const fid = ekstrakFolderId(r[3]) || ekstrakFolderId(r[1]);
      menuUnit[r[0]] = { pautan: r[1] || (fid ? 'https://drive.google.com/drive/folders/' + fid : '#'), penerangan: r[2] || '', folderId: fid };
    }
  });

  const calId = CALENDAR_ID; // v3.3: hanya baca pemalar baris ke-5 — bukan lagi tetapan['CALENDAR_ID'] dari Sheet
  const aktiviti = getKalendarAktivitiCached(calId, 60);

  const hasil = {
    ok: true, versi: VERSI_PORTAL, cacheHit: false,
    masaMs: new Date().getTime() - mula,
    dikemasKini: Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'HH:mm:ss'),
    tetapan, pengumuman, pautanPantas, reten, jumlahMurid: jumlahKeseluruhan,
    pencapaian, menuUnit, aktiviti
  };
  cacheSimpan('dash_v3', hasil, TTL_DASHBOARD);
  return hasil;
}

// v3: Endpoint RINGAN — untuk paparan pertama (<1 saat): tanpa kalendar & tanpa imbas Drive.
function getDashboardRingan() {
  const cached = cacheBaca('ringan_v3');
  if (cached) { cached.cacheHit = true; return cached; }
  const mula = new Date().getTime();
  pastikanPangkalanDataWujud();
  const tetapan = {};
  bacaSheet('Tetapan').slice(1).forEach(r => { if (r[0] && r[0] !== 'ADMIN_CRED') tetapan[r[0]] = r[1]; });
  const pengumuman = [];
  bacaSheet('Pengumuman').slice(1).forEach((r, idx) => {
    if (r[0]) pengumuman.push({ row: idx + 2, tajuk: r[0], tarikh: r[1], kategori: r[2], baru: String(r[3]).toUpperCase() === 'YA', pautan: r[4] || '#' });
  });
  const reten = [];
  let jumlahKeseluruhan = 0;
  bacaSheetNilai('Reten_Sekolah').slice(1).forEach((r, idx) => {
    if (r[0] || r[1]) { const jum = Number(r[7]) || 0; jumlahKeseluruhan += jum; reten.push({ row: idx + 2, ting: r[0], kelas: r[1], lm: r[2], pm: r[3], ll: r[4], pl: r[5], p: r[6], jumlah: jum }); }
  });
  const menuUnit = {};
  bacaSheet('Menu_Unit').slice(1).forEach(r => {
    if (r[0]) { const fid = ekstrakFolderId(r[3]) || ekstrakFolderId(r[1]); menuUnit[r[0]] = { pautan: r[1] || '#', penerangan: r[2] || '', folderId: fid }; }
  });
  const hasil = { ok: true, versi: VERSI_PORTAL, cacheHit: false, masaMs: new Date().getTime() - mula,
    dikemasKini: Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'HH:mm:ss'),
    tetapan, pengumuman, reten, jumlahMurid: jumlahKeseluruhan, menuUnit,
    pautanPantas: [], pencapaian: [], aktiviti: { senarai: [] } };
  cacheSimpan('ringan_v3', hasil, TTL_DASHBOARD);
  return hasil;
}

// v3: ANALITIK — semua kiraan dibuat di pelayan, telefon hanya lukis carta.
function getAnalitikData() {
  const cached = cacheBaca('analitik_v3');
  if (cached) { cached.cacheHit = true; return cached; }
  const mula = new Date().getTime();
  const dash = getDashboardData();
  const reten = dash.reten || [];
  const byTing = {};
  const byKelas = [];
  let lelaki = 0, perempuan = 0, lainP = 0;
  reten.forEach(r => {
    const t = String(r.ting || '—');
    byTing[t] = byTing[t] || { ting: t, jumlah: 0, kelas: 0, lelaki: 0, perempuan: 0 };
    byTing[t].jumlah += (r.jumlah || 0); byTing[t].kelas += 1;
    byTing[t].lelaki += (Number(r.lm) || 0) + (Number(r.ll) || 0);
    byTing[t].perempuan += (Number(r.pm) || 0) + (Number(r.pl) || 0);
    lelaki += (Number(r.lm) || 0) + (Number(r.ll) || 0);
    perempuan += (Number(r.pm) || 0) + (Number(r.pl) || 0);
    lainP += (Number(r.p) || 0);
    byKelas.push({ kelas: r.kelas, ting: r.ting, jumlah: r.jumlah || 0, lelaki: (Number(r.lm) || 0) + (Number(r.ll) || 0), perempuan: (Number(r.pm) || 0) + (Number(r.pl) || 0) });
  });
  byKelas.sort((a, b) => b.jumlah - a.jumlah);
  const katPengumuman = {};
  (dash.pengumuman || []).forEach(p => { katPengumuman[p.kategori || 'info'] = (katPengumuman[p.kategori || 'info'] || 0) + 1; });
  const acara = (dash.aktiviti && dash.aktiviti.senarai) || [];
  const jumlah = dash.jumlahMurid || 0;
  const tingTertinggi = Object.values(byTing).sort((a, b) => b.jumlah - a.jumlah)[0] || null;
  const kelasTertinggi = byKelas[0] || null;
  const nisbahL = jumlah ? Math.round(lelaki / Math.max(1, lelaki + perempuan) * 100) : 0;
  const insights = [];
  if (tingTertinggi) insights.push('Tingkatan ' + tingTertinggi.ting + ' paling ramai — ' + tingTertinggi.jumlah + ' murid (' + (jumlah ? Math.round(tingTertinggi.jumlah / jumlah * 100) : 0) + '% daripada semua murid) merentas ' + tingTertinggi.kelas + ' kelas.');
  if (kelasTertinggi) insights.push('Kelas paling ramai ialah ' + kelasTertinggi.kelas + ' dengan ' + kelasTertinggi.jumlah + ' murid.');
  insights.push('Nisbah jantina: ' + lelaki + ' lelaki (' + nisbahL + '%) dan ' + perempuan + ' perempuan (' + (100 - nisbahL) + '%).');
  const penting = (dash.pengumuman || []).filter(p => p.kategori === 'penting').length;
  if (penting) insights.push('Ada ' + penting + ' pengumuman kategori Penting yang masih aktif — semak sebelum mesyuarat.');
  if (acara.length) insights.push('Ada ' + acara.length + ' acara dalam 60 hari akan datang. Acara terdekat: ' + acara[0].tajuk + ' pada ' + acara[0].tarikhPenuh + '.');
  else insights.push('Tiada acara dalam 60 hari akan datang dalam Google Calendar — tambah acara baharu supaya takwim sentiasa hidup.');
  if (byKelas.length > 1) {
    const kecil = byKelas[byKelas.length - 1];
    insights.push('Kelas paling kecil ialah ' + kecil.kelas + ' (' + kecil.jumlah + ' murid) — jurang dengan kelas terbesar ialah ' + ((kelasTertinggi ? kelasTertinggi.jumlah : 0) - kecil.jumlah) + ' murid.');
  }
  const hasil = { ok: true, versi: VERSI_PORTAL, cacheHit: false, masaMs: new Date().getTime() - mula,
    dikemasKini: dash.dikemasKini, jumlahMurid: jumlah, bilanganKelas: reten.length,
    lelaki, perempuan, lainP, byTing: Object.values(byTing), byKelas: byKelas,
    katPengumuman, bilanganPengumuman: (dash.pengumuman || []).length,
    bilanganPencapaian: (dash.pencapaian || []).length,
    bilanganAcara60: acara.length, acaraTerdekat: acara.slice(0, 5),
    insights };
  cacheSimpan('analitik_v3', hasil, TTL_ANALITIK);
  return hasil;
}

// v3: STATUS SISTEM — untuk bar status "Live" di portal (latensi, cache, kesihatan).
function getStatusSistem() {
  const mula = new Date().getTime();
  const ss = getSS();
  const kira = n => { const sh = ss.getSheetByName(n); return sh ? Math.max(0, sh.getLastRow() - 1) : 0; };
  return { ok: true, versi: VERSI_PORTAL,
    masaServer: Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'dd/MM/yyyy HH:mm:ss'),
    masaMs: new Date().getTime() - mula,
    cacheDashboard: !!cacheBaca('dash_v3'), cacheAnalitik: !!cacheBaca('analitik_v3'),
    kiraan: { pengumuman: kira('Pengumuman'), reten: kira('Reten_Sekolah'), pautan: kira('Pautan_Pantas'), pencapaian: kira('Pencapaian'), pelawat: kira('Daftar_Pelawat') } };
}

// =========================================================================
// INTEGRASI LANGSUNG GOOGLE CALENDAR (TAKWIM SEKOLAH)
// =========================================================================
function ekstrakCalendarId(input) {
  let s = String(input || 'primary').trim();
  if (!s) return 'primary';
  const m = s.match(/[?&]src=([^&]+)/i);
  if (m) {
    try { s = decodeURIComponent(m[1]); } catch (e) { s = m[1]; }
  }
  return s.trim() || 'primary';
}

function getKalendarAktivitiCached(calendarId, hari) {
  const kunci = 'kalendar_' + String(calendarId || 'primary') + '_' + (hari || 60);
  const cached = cacheBaca(kunci);
  if (cached) { cached.cacheHit = true; return cached; }
  const hasil = getKalendarAktiviti(calendarId, hari);
  cacheSimpan(kunci, hasil, TTL_KALENDAR);
  return hasil;
}

function getKalendarAktiviti(calendarId, hari) {
  const bulanBM = ['Jan', 'Feb', 'Mac', 'Apr', 'Mei', 'Jun', 'Jul', 'Ogos', 'Sep', 'Okt', 'Nov', 'Dis'];
  try {
    const idBersih = ekstrakCalendarId(calendarId);
    // v3.5: LALUAN 1 — Google Calendar API (Advanced Service). Boleh baca kalendar AWAM
    // tanpa perlu kalendar itu dikongsi/dilanggan oleh akaun skrip — ini selesaikan sekatan
    // kongsi Delima (moe-dl.edu.my tidak benarkan kongsi ke luar domain).
    // Perlu aktifkan: editor Apps Script > Services (+) > Google Calendar API > Add.
    if (typeof Calendar !== 'undefined' && Calendar.Events) {
      return getKalendarAktivitiAPI(idBersih, hari, bulanBM);
    }
    // LALUAN 2 (lama) — CalendarApp: hanya berfungsi bila kalendar dikongsi dengan
    // akaun skrip atau dilanggan olehnya. Kekal sebagai sandaran.
    const cal = (idBersih === 'primary')
      ? CalendarApp.getDefaultCalendar()
      : CalendarApp.getCalendarById(idBersih);

    if (!cal) {
      return {
        ralat: 'ID Kalendar tidak ditemui. Pastikan Calendar ID tepat dan kalendar telah dikongsi (Share) kepada akaun Google pembina skrip ini.',
        namaKalendar: '',
        calendarId: idBersih,
        senarai: []
      };
    }

    const mula = new Date();
    mula.setHours(0, 0, 0, 0);
    const tamat = new Date();
    tamat.setDate(mula.getDate() + (hari || 60));

    const events = cal.getEvents(mula, tamat);
    const senarai = events.map(ev => {
      const start = ev.getStartTime();
      const end = ev.getEndTime();
      const masaStr = ev.isAllDayEvent() ? 'Sepanjang Hari' : (formatMasaBM(start) + ' – ' + formatMasaBM(end));
      return {
        hari: start.getDate(),
        bulan: bulanBM[start.getMonth()],
        tarikhPenuh: start.getDate() + ' ' + bulanBM[start.getMonth()] + ' ' + start.getFullYear(),
        tajuk: ev.getTitle(),
        masa: masaStr,
        lokasi: ev.getLocation() || 'Sekolah',
        penerangan: ev.getDescription() || ''
      };
    });

    return { ralat: null, namaKalendar: cal.getName(), calendarId: idBersih, senarai };
  } catch (err) {
    return { ralat: 'Ralat Google Calendar: ' + err.message, namaKalendar: '', calendarId: calendarId, senarai: [] };
  }
}

// v3.5: Baca kalendar AWAM melalui Google Calendar API (Advanced Service).
// Kalendar awam boleh dibaca API ini walaupun akaun skrip tidak dilanggan/dikongsi —
function getKalendarAktivitiAPI(idBersih, hari, bulanBM) {
  try {
    const mula = new Date();
    mula.setHours(0, 0, 0, 0);
    const tamat = new Date();
    tamat.setDate(mula.getDate() + (hari || 60));
    let nama = '';
    try {
      const meta = Calendar.Calendars.get(idBersih);
      nama = (meta && meta.summary) || '';
    } catch (e) { nama = ''; }
    const senarai = [];
    let pageToken = null;
    do {
      const params = {
        timeMin: mula.toISOString(),
        timeMax: tamat.toISOString(),
        singleEvents: true,
        orderBy: 'startTime',
        maxResults: 250
      };
      if (pageToken) params.pageToken = pageToken;
      const resp = Calendar.Events.list(idBersih, params);
      (resp.items || []).forEach(function (ev) {
        const sepanjangHari = !!(ev.start && ev.start.date);
        const start = sepanjangHari ? new Date(ev.start.date + 'T00:00:00+08:00') : new Date(ev.start.dateTime);
        const end = ev.end
          ? (ev.end.date ? new Date(ev.end.date + 'T00:00:00+08:00') : new Date(ev.end.dateTime))
          : start;
        const masaStr = sepanjangHari ? 'Sepanjang Hari' : (formatMasaBM(start) + ' – ' + formatMasaBM(end));
        senarai.push({
          hari: start.getDate(),
          bulan: bulanBM[start.getMonth()],
          tarikhPenuh: start.getDate() + ' ' + bulanBM[start.getMonth()] + ' ' + start.getFullYear(),
          tajuk: ev.summary || '(Tiada tajuk)',
          masa: masaStr,
          lokasi: ev.location || 'Sekolah',
          penerangan: ev.description || ''
        });
      });
      pageToken = resp.nextPageToken || null;
    } while (pageToken);
    if (!nama && senarai.length === 0) {
      return {
        ralat: 'ID Kalendar tidak ditemui melalui Google Calendar API. Pastikan ID di baris ke-5 tepat dan kalendar dijadikan awam (Make available to public).',
        namaKalendar: '',
        calendarId: idBersih,
        senarai: []
      };
    }
    return { ralat: null, namaKalendar: nama, calendarId: idBersih, senarai: senarai };
  } catch (err) {
    return { ralat: 'Ralat Google Calendar API: ' + err.message, namaKalendar: '', calendarId: idBersih, senarai: [] };
  }
}

// v3.3: uji sambungan ke kalendar TETAP (pemalar CALENDAR_ID baris ke-5) — tidak terima ID dari luar
function ujiSambunganKalendar(auth) {
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses Master Admin ditolak.' };
  const res = getKalendarAktiviti(CALENDAR_ID);
  if (res.ralat) return { ok: false, mesej: res.ralat };
  return {
    ok: true,
    calendarId: res.calendarId,
    mesej: 'Berjaya bersambung ke kalendar "' + res.namaKalendar + '". Dijumpai ' + res.senarai.length + ' acara dalam tempoh 120 hari akan datang.'
  };
}

function formatMasaBM(dateObj) {
  const jam = dateObj.getHours();
  const minit = ('0' + dateObj.getMinutes()).slice(-2);
  let tempoh = 'pagi';
  if (jam >= 12 && jam < 14) tempoh = 't/hari';
  else if (jam >= 14 && jam < 19) tempoh = 'petang';
  else if (jam >= 19) tempoh = 'malam';
  const jam12 = (jam % 12) || 12;
  return jam12 + '.' + minit + ' ' + tempoh;
}

// =========================================================================
// FUNGSI KAWALAN MASTER ADMIN (SHEETS & GOOGLE DRIVE)
// =========================================================================
function simpanTetapanAdmin(auth, objTetapan) {
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses Master Admin tidak sah.' };
  batalCacheDashboard(); cacheBuang('admin_cred_v3');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName('Tetapan');
    const lastRow = sheet.getLastRow();
    const data = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 2).getValues() : [];

    Object.keys(objTetapan).forEach(kunci => {
      if (kunci === 'ADMIN_CRED') return;
      const nilai = objTetapan[kunci]; // v3.3: tiada lagi kes khas CALENDAR_ID — ID kalendar hanya di baris ke-5, bukan dalam Tetapan
      let jumpa = false;
      for (let i = 0; i < data.length; i++) {
        if (data[i][0] === kunci) {
          sheet.getRange(i + 2, 2).setValue(nilai);
          jumpa = true;
          break;
        }
      }
      if (!jumpa) sheet.appendRow([kunci, nilai, 'Dikemas kini Master Admin']);
    });
    SpreadsheetApp.flush();
    return { ok: true, mesej: 'Semua tetapan portal berjaya disimpan!' };
  } finally {
    lock.releaseLock();
  }
}

function uploadGambarKeDrive(auth, base64Data, namaFail, jenisMime, kunciTetapan) {
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses Master Admin tidak sah.' };
  try {
    const folderAset = dapatkanAtauCiptaSubfolder(dapatkanFolderInduk(), '_Aset_Portal');
    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(bytes, jenisMime, kunciTetapan + '_' + Date.now() + '_' + namaFail);
    const file = folderAset.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const urlGambar = 'https://lh3.googleusercontent.com/d/' + file.getId();
    const kemasKini = {};
    kemasKini[kunciTetapan] = urlGambar;
    simpanTetapanAdmin(auth, kemasKini);

    return { ok: true, url: urlGambar, mesej: 'Gambar berjaya dimuat naik ke Google Drive dan dikemas kini!' };
  } catch (err) {
    return { ok: false, mesej: 'Gagal muat naik ke Drive: ' + err.message };
  }
}

function janaSubfolderUnitAdmin(auth) {
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses ditolak.' };
  pastikanSubfolderUnit(false);
  return { ok: true, mesej: 'Semua 5 subfolder Google Drive unit (Pentadbiran, Kurikulum, HEM, Kokurikulum, PPKI) telah disahkan dan dipautkan!' };
}

function tambahPengumumanAdmin(auth, item) {
  batalCacheDashboard();
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses ditolak.' };
  const sheet = getSS().getSheetByName('Pengumuman');
  sheet.insertRowBefore(2);
  sheet.getRange(2, 1, 1, 5).setValues([[item.tajuk, item.tarikh, item.kategori, item.baru ? 'YA' : 'TIDAK', item.pautan || '#']]);
  return { ok: true, mesej: 'Pengumuman baharu ditambah.' };
}

function tambahPautanAdmin(auth, item) {
  batalCacheDashboard();
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses ditolak.' };
  const sheet = getSS().getSheetByName('Pautan_Pantas');
  sheet.appendRow([item.tajuk, item.ikon || 'fa-link', item.warna || 'blue', item.pautan || '#']);
  return { ok: true, mesej: 'Pautan pantas berjaya ditambah.' };
}

function tambahRetenAdmin(auth, item) {
  batalCacheDashboard();
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses ditolak.' };
  const sheet = getSS().getSheetByName('Reten_Sekolah');
  sheet.appendRow([
    item.ting, item.kelas,
    Number(item.lm) || 0, Number(item.pm) || 0,
    Number(item.ll) || 0, Number(item.pl) || 0,
    Number(item.p) || 0, Number(item.jumlah) || 0
  ]);
  return { ok: true, mesej: 'Rekod reten kelas berjaya ditambah.' };
}

function tambahPencapaianAdmin(auth, tajuk) {
  batalCacheDashboard();
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses ditolak.' };
  getSS().getSheetByName('Pencapaian').appendRow([tajuk]);
  return { ok: true, mesej: 'Rekod pencapaian berjaya ditambah.' };
}

function simpanMenuUnitAdmin(auth, unitList) {
  batalCacheDashboard();
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses ditolak.' };
  const sheet = getSS().getSheetByName('Menu_Unit');
  sheet.clear();
  sheet.appendRow(['Unit', 'Pautan_Google', 'Penerangan', 'Folder_ID']);
  unitList.forEach(u => {
    const fid = ekstrakFolderId(u.pautan);
    const url = fid ? ('https://drive.google.com/drive/folders/' + fid) : (u.pautan || '#');
    sheet.appendRow([u.unit, url, u.penerangan || '', fid]);
  });
  SpreadsheetApp.flush();
  return { ok: true, mesej: 'Pautan folder Google Drive unit berjaya dikemas kini.' };
}

function padamBarisAdmin(auth, namaTab, noBaris) {
  batalCacheDashboard();
  if (!semakKredensial(auth)) return { ok: false, mesej: 'Akses ditolak.' };
  const tabSah = ['Pengumuman', 'Pautan_Pantas', 'Reten_Sekolah', 'Pencapaian'];
  if (tabSah.indexOf(namaTab) === -1 || Number(noBaris) < 2) return { ok: false, mesej: 'Operasi tidak sah.' };
  getSS().getSheetByName(namaTab).deleteRow(Number(noBaris));
  return { ok: true, mesej: 'Rekod berjaya dipadam.' };
}

function dapatkanSenaraiPelawatAdmin(auth) {
  if (!semakKredensial(auth)) return { ok: false, senarai: [] };
  const sheet = getSS().getSheetByName('Daftar_Pelawat');
  const senarai = [];
  if (sheet && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getDisplayValues().reverse().forEach(r => {
      senarai.push({ masa: r[0], nama: r[1], agensi: r[2], telefon: r[3], tujuan: r[4] });
    });
  }
  return { ok: true, senarai };
}

function simpanPelawat(data) {
  pastikanPangkalanDataWujud();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSS();
    let sheet = ss.getSheetByName('Daftar_Pelawat');
    if (!sheet) {
      sheet = ss.insertSheet('Daftar_Pelawat');
      sheet.appendRow(['Masa_Daftar', 'Nama_Pelawat', 'Agensi_Organisasi', 'No_Telefon', 'Tujuan_Lawatan']);
    }
    const masaKini = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'dd/MM/yyyy HH:mm');
    sheet.appendRow([masaKini, data.nama, data.agensi, data.telefon, data.tujuan]);
    return { ok: true, mesej: 'Pendaftaran pelawat berjaya direkodkan ke Google Sheets!' };
  } finally {
    lock.releaseLock();
  }
}

// =========================================================================
// UJIAN MANUAL GOOGLE CALENDAR (v3.4) — jalankan terus dari editor Apps Script
// Cara guna:
//   1. Buka Apps Script (Extensions > Apps Script) → tampal Code.gs ini.
//   2. Di bar atas editor, pilih fungsi "ujiKalendarManual" → klik Run.
//   3. Kali pertama: Google minta kebenaran akses Calendar — klik Allow
//      (jika ada skrin amaran "Google hasn't verified this app": Advanced →
//      Go to <nama projek> (unsafe) → Allow).
//   4. Lihat keputusan: View > Logs (atau Executions > klik run berkenaan).
// Fungsi ini uji LALUAN SEBENAR portal (getKalendarAktiviti) + laporkan
// akaun yang menjalankan skrip (akaun yang perlu diberi akses kalendar).
// =========================================================================
function ujiKalendarManual() {
  Logger.log('========== UJIAN GOOGLE CALENDAR — PORTAL SMK SUNGAI BAYOR ==========');
  Logger.log('ID kalendar (Code.gs baris ke-5): ' + CALENDAR_ID);
  try {
    var emel = Session.getActiveUser().getEmail();
    Logger.log('Akaun yang menjalankan skrip ini: ' + (emel || '(tidak dapat dibaca)'));
    if (emel) Logger.log('Akaun inilah yang mesti diberi akses "See all event details" pada kalendar Takwim, ATAU kalendar mesti dijadikan awam.');
  } catch (e) {
    Logger.log('Akaun tidak dapat dibaca: ' + e.message);
  }
  // v3.5: maklumkan laluan bacaan yang akan digunakan
  if (typeof Calendar !== 'undefined' && Calendar.Events) {
    Logger.log('Laluan bacaan: Google Calendar API (kalendar awam — TIDAK perlu kongsi dari Delima).');
  } else {
    Logger.log('⚠️ LALUAN API TIDAK AKTIF: Advanced Service "Google Calendar API" belum diaktifkan — ujian ini guna CalendarApp sahaja (perlukan kongsi/langgan). Aktifkan di: editor Apps Script > Services (+) > Google Calendar API > Add, kemudian jalankan ujian ini sekali lagi.');
  }
  // Uji laluan sebenar portal — baca segar, tanpa cache
  var hasil = getKalendarAktiviti(CALENDAR_ID, 60);
  if (hasil.ralat) {
    Logger.log('❌ KALENDAR TIDAK BERFUNGSI: ' + hasil.ralat);
    Logger.log('Tindakan: (1) semak ID di baris ke-5 tepat; (2) dalam Google Calendar, buka Settings kalendar Takwim Rasmi SEBAYU > Share with specific people > tambah emel akaun di atas dengan "See all event details", ATAU tandakan "Make available to public".');
    Logger.log('Nota: suapan awam kalendar ini pernah disahkan hidup (87 acara), jadi jika ujian ini gagal, puncanya hampir pasti perkongsian kalendar dengan akaun ini, bukan ID.');
    return hasil;
  }
  Logger.log('✅ KALENDAR BERFUNGSI — nama kalendar: "' + hasil.namaKalendar + '"');
  Logger.log('Acara dalam 60 hari akan datang: ' + hasil.senarai.length);
  hasil.senarai.slice(0, 10).forEach(function (ev, i) {
    Logger.log('  ' + (i + 1) + '. ' + ev.tarikhPenuh + ' — ' + ev.tajuk + ' (' + ev.masa + ')');
  });
  if (hasil.senarai.length > 10) Logger.log('  ... dan ' + (hasil.senarai.length - 10) + ' acara lagi.');
  // Buang cache lama supaya portal terus tunjuk acara baharu (tanpa tunggu 10 minit)
  try {
    cacheBuang('kalendar_' + CALENDAR_ID + '_60');
    batalCacheDashboard();
    Logger.log('Cache lama dibuang — muat semula portal dan acara patut muncul.');
  } catch (e) {
    Logger.log('Cache tidak dapat dibuang (' + e.message + ') — portal akan kemas kini sendiri dalam 10 minit.');
  }
  Logger.log('Jika ujian ini LULUS tetapi portal masih kosong, masalahnya di Web App: deploy Code.gs ini sebagai New version dan pastikan URL Web App dalam index.html baris ke-5 betul.');
  Logger.log('========== TAMAT UJIAN ==========');
  return hasil;
}
