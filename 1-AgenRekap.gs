/**
 * AGEN REKAP LAPORAN KERJA HARIAN — paket untuk SPPG / dapur MBG mana pun
 * Google Apps Script (gratis, jalan di server Google).
 *
 *  - Jam 22.00: kumpulkan PDF terbaru tiap petugas -> gabung jadi 1 PDF rekap + halaman sampul.
 *  - Yang belum setor: pengingat WA (Fonnte) + email. Yang sudah: ucapan terima kasih.
 *  - 22.30–06.00 tiap 30 menit: patroli ulang, revisi/susulan masuk rekap versi baru.
 *  - Halaman animasi kantor (file "Halaman") membaca denah, identitas, petugas & log dari sheet ini.
 *
 * Semua isi khusus dapur (nama SPPG, petugas, folder, denah) diisi di SHEET, bukan di kode ini.
 * Langkah lengkap: lihat PANDUAN-INSTAL di folder paket.
 */

const TZ = 'Asia/Jakarta';
const JAM_REKAP = 22;          // jam rekap utama
const JAM_SELESAI_PATROLI = 6; // patroli ulang berhenti jam 06.00
const JAM_PENGINGAT_AWAL = 20; // pengingat sebelum batas setor

// ====== SETUP (jalankan sekali) ======
function setup() {
  const ss = SpreadsheetApp.getActive();
  const buat = (nama, isi, lebar) => {
    let sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
    if (sh.getLastRow() === 0 && isi) {
      sh.getRange(1, 1, isi.length, isi[0].length).setValues(isi);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, isi[0].length).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
      (lebar || []).forEach((w, i) => sh.setColumnWidth(i + 1, w));
    }
    return sh;
  };
  buat('Pengaturan', [
    ['Kunci', 'Nilai', 'Keterangan'],
    ['NAMA_SPPG', 'SPPG Nama Kabupaten Kecamatan Desa', 'Nama resmi SPPG (tampil di plakat, sampul rekap, halaman)'],
    ['NAMA_DAPUR', 'Dapur Contoh', 'Nama panggilan dapur, mis. Dapur Kesambi'],
    ['ID_SPPG', 'XXXXXXXX', 'ID SPPG dari BGN'],
    ['REKAP_FOLDER_ID', '', 'Link folder Google Drive tempat menyimpan PDF rekap'],
    ['WEBAPP_URL', '', 'Link web app Agen Rekap (diisi setelah deploy, untuk bot Telegram)'],
    ['KIRIM_TELEGRAM', 'YA', 'YA / TIDAK (token bot disimpan di Properti skrip TELEGRAM_TOKEN)'],
    ['FONNTE_TOKEN', '', 'Token dari fonnte.com. Kosongkan kalau tidak pakai WA'],
    ['KIRIM_WA', 'TIDAK', 'YA / TIDAK (WA lewat gateway tidak resmi berisiko diblokir)'],
    ['KIRIM_EMAIL', 'YA', 'YA / TIDAK'],
    ['HARI_KERJA', '1,2,3,4,5,6', 'Hari rekap (1=Senin ... 7=Minggu)'],
    ['OTOMATIS', 'YA', 'YA = agen mengirim pengingat & rekap otomatis, TIDAK = berhenti'],
    ['SUBJUDUL', '', 'Teks di bawah judul halaman animasi. Kosong = teks bawaan. {L} = lebar, {P} = panjang gedung'],
    ['MULAI_TANGGAL', "'" + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), 'Agen tidak memproses tanggal sebelum ini (yyyy-mm-dd)'],
  ], [160, 320, 420]);
  buat('Config', [
    ['Nama', 'Peran', 'Dokumen', 'Wajib Setor (YA/TIDAK)', 'Link Folder PDF', 'No. WhatsApp', 'Email', 'Terima Rekap (YA/TIDAK)', 'Telegram ID (otomatis)'],
    ['Nama Kepala SPPG', 'Kepala SPPG', '-', 'TIDAK', '', "'08xxxxxxxxxx", '', 'YA'],
    ['Nama Mitra', 'Mitra', '-', 'TIDAK', '', "'08xxxxxxxxxx", '', 'YA'],
    ['Nama Ahli Gizi', 'Ahli Gizi', '- Data perencanaan menu - Data pemakaian bahan baku', 'YA', '(link folder)', "'08xxxxxxxxxx", '', 'TIDAK', ''],
    ['Nama Akuntan', 'Akuntan', '- RAB Menu - LPDH', 'YA', '(link folder)', "'08xxxxxxxxxx", '', 'TIDAK'],
    ['Nama Chef', 'Chef', '- Proses produksi (SOP)', 'YA', '(link folder)', "'08xxxxxxxxxx", '', 'TIDAK'],
  ], [180, 150, 320, 150, 260, 130, 200, 160]);
  const log = buat('Log', [['Waktu', 'Tanggal Rekap', 'Nama', 'Peran', 'Status', 'File', 'File ID', 'Diubah', 'Catatan']]);
  const den = ss.getSheetByName('Denah') || ss.insertSheet('Denah');
  if (den.getLastRow() === 0) {
    den.getRange('A1').setValue('Tempel kode denah (JSON) dari Editor Denah ke sel A2. Kosongkan untuk memakai denah contoh.').setFontWeight('bold');
    den.setColumnWidth(1, 900);
  }
  if (!PropertiesService.getScriptProperties().getProperty('KANTOR_KUNCI')) buatKunci();
  ss.toast('Setup selesai. Lanjut isi sheet Pengaturan, Config, dan Denah (lihat PANDUAN-INSTAL).');
}

function pasangJadwal() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'jalanTiap30Menit').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('jalanTiap30Menit').timeBased().everyMinutes(30).create();
  SpreadsheetApp.getActive().toast('Jadwal terpasang: cek tiap 30 menit (rekap 22.00, patroli s/d 06.00).');
}

// ====== PEMICU ======
async function jalanTiap30Menit() {
  const now = new Date();
  const jam = Number(Utilities.formatDate(now, TZ, 'H'));
  const tgl = tanggalRekap_(now);
  if (String(pengaturan_().OTOMATIS || 'YA').toUpperCase() === 'TIDAK') return; // saklar: agen dimatikan
  const mulai = (pengaturan_().MULAI_TANGGAL || '').trim();
  if (mulai && tgl < mulai) return; // agen belum aktif untuk tanggal sebelum MULAI_TANGGAL
  if (jam === JAM_PENGINGAT_AWAL) { if (hariKerja_(tgl)) pengingatAwal_(tgl); return; }
  const malam = jam >= JAM_REKAP || jam < JAM_SELESAI_PATROLI;
  if (!malam) return;
  if (!hariKerja_(tgl)) return;
  // rekap utama sekali per tanggal (rekap manual sebelumnya tidak menghapus pengingat untuk yang belum setor)
  const pertama = !PropertiesService.getScriptProperties().getProperty('UTAMA_' + tgl) && (jam === JAM_REKAP || !sudahRekap_(tgl));
  if (pertama) tandaiSekali_('UTAMA_' + tgl);
  await prosesRekap_(tgl, { pertama: pertama });
  if (jam === JAM_SELESAI_PATROLI - 1) peringatanAkhir_(tgl);
}

/** 20.00: yang sudah setor langsung diberi ucapan terima kasih, yang belum diingatkan batas 22.00. Sekali per tanggal. */
function pengingatAwal_(tgl) {
  if (!tandaiSekali_('PRA_' + tgl)) return;
  const set = pengaturan_(), sebelumnya = fileTerakhirDiLog_(tgl), pendek = identitas_().pendek;
  bacaConfig_().filter(p => p.wajib).forEach(p => {
    const f = cariPdfTerbaru_(p, tgl);
    if (f) {
      if (!sebelumnya[p.nama]) { catat_(tgl, p, 'ok', f, 'Setor sebelum jam ' + JAM_PENGINGAT_AWAL + '.00'); apresiasi_(p, tgl, set, false); }
    } else {
      kirim_(p, 'Pengingat dokumen ' + tglIndo_(tgl), 'Assalamualaikum ' + p.nama + ',\nPengingat: dokumen *' + (p.dokumen || p.peran) + '* untuk ' + tglIndo_(tgl) +
        ' ditunggu paling lambat *jam ' + JAM_REKAP + '.00* malam ini. Terima kasih 🙏\n— Agen Rekap ' + pendek, set);
    }
  });
}

/** 06.00: peringatan terakhir untuk yang masih belum setor + tembusan ke penerima rekap. Sekali per tanggal. */
function peringatanAkhir_(tgl) {
  if (!tandaiSekali_('AKHIR_' + tgl)) return;
  const set = pengaturan_(), petugas = bacaConfig_(), ada = fileTerakhirDiLog_(tgl), pendek = identitas_().pendek;
  const belum = petugas.filter(p => p.wajib && !ada[p.nama]);
  if (!belum.length) return;
  belum.forEach(p => kirim_(p, 'Peringatan dokumen ' + tglIndo_(tgl), '⚠️ *Peringatan*\n' + p.nama + ', dokumen *' + (p.dokumen || p.peran) + '* untuk ' + tglIndo_(tgl) +
    ' belum kami terima sampai batas akhir jam 0' + JAM_SELESAI_PATROLI + '.00. Mohon segera dikirim dan konfirmasi ke Kepala SPPG.\n— Agen Rekap ' + pendek, set));
  const daftar = belum.map(p => '- ' + p.nama + ' (' + p.peran + ')').join('\n');
  petugas.filter(p => p.terimaRekap).forEach(p => kirim_(p, 'Belum setor ' + tglIndo_(tgl),
    '⚠️ Sampai jam 0' + JAM_SELESAI_PATROLI + '.00, ' + belum.length + ' petugas belum setor dokumen ' + tglIndo_(tgl) + ':\n' + daftar + '\n— Agen Rekap ' + pendek, set));
}

function tandaiSekali_(kunci) {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty(kunci)) return false;
  p.setProperty(kunci, String(new Date().getTime()));
  return true;
}

/** Uji coba manual: rekap untuk hari ini sekarang juga. */
async function tesRekapSekarang() {
  await prosesRekap_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), { pertama: !sudahRekap_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')), paksa: true });
}

// ====== INTI ======
async function prosesRekap_(tgl, opt) {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return;
  try {
    const set = pengaturan_(), petugas = bacaConfig_(), now = new Date();
    const sebelumnya = fileTerakhirDiLog_(tgl); // nama -> {id, updated}
    const hasil = [];
    let berubah = false;

    petugas.filter(p => p.wajib).forEach(p => {
      const f = cariPdfTerbaru_(p, tgl);
      const lama = sebelumnya[p.nama];
      if (f) {
        const baru = !lama || lama.id !== f.id || lama.updated < f.updated;
        if (baru) {
          berubah = true;
          catat_(tgl, p, lama ? 'revisi' : 'ok', f, f.jumlah > 1 ? 'Ada ' + f.jumlah + ' file, dipakai yang terbaru' : '');
          if (!lama) apresiasi_(p, tgl, set, !opt.pertama);
        }
        hasil.push({ p, f });
      } else {
        hasil.push({ p, f: null });
        if (opt.pertama) {
          catat_(tgl, p, 'belum', null, 'Notifikasi dikirim');
          ingatkan_(p, tgl, set);
        }
      }
    });

    if (!berubah && !opt.pertama && !opt.paksa) return; // patroli: tidak ada yang baru
    const versi = versiRekap_(tgl) + 1;
    const pdf = await gabungPdf_(hasil, tgl, versi);
    const folder = DriveApp.getFolderById(idDariLink_(set.REKAP_FOLDER_ID));
    const nama = 'Rekap_' + tgl + '.pdf';
    const ada = folder.getFilesByName(nama);
    let file;
    if (ada.hasNext()) { file = ada.next(); Drive_update_(file, pdf); } else file = folder.createFile(pdf.setName(nama));
    const lengkap = hasil.filter(h => h.f).length;
    catat_(tgl, { nama: 'Agen Rekap', peran: 'Sistem' }, 'rekap', { name: nama, id: file.getId(), updated: new Date() }, 'v' + versi + ' — ' + lengkap + ' dari ' + hasil.length + ' dokumen');
    laporKePimpinan_(opt.hanyaKepala ? petugas.filter(p => p.peran === 'Kepala SPPG').map(p => Object.assign({}, p, { terimaRekap: true })) : petugas, tgl, versi, lengkap, hasil, file, set, opt.pertama);
  } finally { lock.releaseLock(); }
}

/** Cari PDF untuk tanggal rekap di folder petugas. Prioritas: tanggal di nama file; kalau tidak ada, waktu ubah. */
function cariPdfTerbaru_(p, tgl) {
  if (!p.folderId) return null;
  const d = tgl.split('-'); // yyyy, MM, dd
  const pola = [tgl, d[2] + '-' + d[1] + '-' + d[0], d[2] + d[1] + d[0], d[0] + d[1] + d[2], d[2] + '_' + d[1] + '_' + d[0], d[2] + '.' + d[1] + '.' + d[0]];
  const mulai = new Date(tgl + 'T00:00:00+07:00'), akhir = new Date(mulai.getTime() + 30 * 3600 * 1000); // s/d 06.00 besok
  const cocok = [];
  // telusuri folder petugas beserta subfoldernya (mis. "2026-12 Desember", "Tim Kebersihan/...") sampai 4 tingkat
  const telusuri = (folder, dalam) => {
    const it = folder.getFilesByType(MimeType.PDF);
    while (it.hasNext()) {
      const f = it.next(), n = f.getName(), u = f.getLastUpdated();
      if (/^ARSIP/i.test(n)) continue;                       // versi lama yang sudah diganti
      const adaTgl = /\d{4}-\d{2}-\d{2}|\d{2}[-_.]?\d{2}[-_.]?\d{4}/.test(n);
      if (adaTgl ? pola.some(x => n.indexOf(x) >= 0) : (u >= mulai && u < akhir)) cocok.push({ id: f.getId(), name: n, updated: u, file: f });
    }
    if (dalam >= 4) return;
    const sub = folder.getFolders();
    while (sub.hasNext()) telusuri(sub.next(), dalam + 1);
  };
  telusuri(DriveApp.getFolderById(p.folderId), 0);
  if (!cocok.length) return null;
  cocok.sort((a, b) => b.updated - a.updated);
  return Object.assign(cocok[0], { jumlah: cocok.length });
}

// ====== GABUNG PDF (pdf-lib) ======
function muatPdfLib_() {
  if (typeof PDFLib !== 'undefined') return;
  const cache = CacheService.getScriptCache();
  let src = cache.get('pdflib');
  if (!src) { src = UrlFetchApp.fetch('https://unpkg.com/pdf-lib@1.17.1/dist/pdf-lib.min.js').getContentText(); try { cache.put('pdflib', src, 21600); } catch (e) {} }
  // pdf-lib butuh setTimeout
  globalThis.setTimeout = globalThis.setTimeout || function (fn) { fn(); };
  eval(src);
}

async function gabungPdf_(hasil, tgl, versi) {
  muatPdfLib_();
  let out;
  {
    const { PDFDocument, StandardFonts, rgb } = PDFLib;
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica), bold = await doc.embedFont(StandardFonts.HelveticaBold);
    // halaman sampul
    const pg = doc.addPage([595, 842]);
    let y = 780;
    pg.drawText('REKAP DOKUMEN HARIAN', { x: 50, y, size: 20, font: bold }); y -= 26;
    const idt = identitas_();
    pg.drawText(idt.namaSppg + (idt.namaDapur ? ' (' + idt.namaDapur + ')' : ''), { x: 50, y, size: 12, font }); y -= 16;
    if (idt.id) { pg.drawText('ID SPPG: ' + idt.id, { x: 50, y, size: 10, font }); y -= 18; }
    pg.drawText('Tanggal: ' + tglIndo_(tgl) + '    Versi: v' + versi + '    Dibuat: ' + Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'), { x: 50, y, size: 10, font }); y -= 30;
    hasil.forEach((h, i) => {
      const ok = !!h.f;
      pg.drawText((i + 1) + '. ' + h.p.nama + ' (' + h.p.peran + ')', { x: 50, y, size: 11, font: bold });
      pg.drawText(ok ? 'ADA  - ' + h.f.name.slice(0, 55) : 'BELUM SETOR', { x: 300, y, size: 10, font, color: ok ? rgb(0.1, 0.5, 0.25) : rgb(0.8, 0.1, 0.1) });
      y -= 20;
    });
    // lampirkan PDF
    for (const h of hasil) {
      if (!h.f) continue;
      try {
        const src = await PDFDocument.load(new Uint8Array(h.f.file.getBlob().getBytes()), { ignoreEncryption: true });
        const pages = await doc.copyPages(src, src.getPageIndices());
        pages.forEach(p => doc.addPage(p));
      } catch (e) {
        const p = doc.addPage([595, 842]);
        p.drawText('Gagal membuka file ' + h.f.name + ' dari ' + h.p.nama, { x: 50, y: 780, size: 11, font });
      }
    }
    out = await doc.save();
  }
  if (!out) throw new Error('Gagal menggabungkan PDF');
  return Utilities.newBlob(Array.from(out).map(b => (b > 127 ? b - 256 : b)), MimeType.PDF, 'Rekap_' + tgl + '.pdf');
}

function Drive_update_(file, blob) {
  // timpa isi file lama (ID & link tetap sama)
  const url = 'https://www.googleapis.com/upload/drive/v3/files/' + file.getId() + '?uploadType=media';
  UrlFetchApp.fetch(url, { method: 'patch', contentType: MimeType.PDF, payload: blob.getBytes(), headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
}

// ====== NOTIFIKASI ======
function ingatkan_(p, tgl, set) {
  const pesan = 'Assalamualaikum ' + p.nama + ',\nDokumen *' + (p.dokumen || p.peran) + '* untuk ' + tglIndo_(tgl) +
    ' belum masuk sampai jam 22.00. Mohon segera dibuat/dikirim lewat aplikasinya. Revisi tetap diterima sampai 06.00.\n— Agen Rekap ' + identitas_().pendek;
  kirim_(p, 'Pengingat dokumen ' + tglIndo_(tgl), pesan, set);
}

function apresiasi_(p, tgl, set, susulan) {
  const pesan = 'Terima kasih ' + p.nama + ' 🙏\nDokumen *' + (p.dokumen || p.peran) + '* untuk ' + tglIndo_(tgl) +
    (susulan ? ' sudah kami terima (susulan) dan masuk ke rekap.' : ' sudah kami terima tepat waktu. Kerja bagus, terus pertahankan! 👍') +
    '\nKalau ada revisi, kirim ulang saja lewat aplikasinya sampai jam 06.00.\n— Agen Rekap ' + identitas_().pendek;
  kirim_(p, 'Dokumen diterima ' + tglIndo_(tgl), pesan, set);
}

function laporKePimpinan_(petugas, tgl, versi, lengkap, hasil, file, set, pertama) {
  const belum = hasil.filter(h => !h.f).map(h => '- ' + h.p.nama + ' (' + h.p.peran + ')').join('\n');
  const judul = (versi > 1 ? 'Rekap diperbarui v' + versi : 'Rekap harian') + ' ' + tglIndo_(tgl) + ': ' + lengkap + '/' + hasil.length;
  const pesan = judul + '\n' + (belum ? 'Belum setor:\n' + belum + '\n' : 'Semua sudah setor ✅\n') + 'File: ' + file.getUrl();
  petugas.filter(p => p.terimaRekap).forEach(p => kirim_(p, judul, pesan, set, file));
}

function kirim_(p, judul, pesan, set, lampiran) {
  if (set.KIRIM_EMAIL === 'YA' && p.email) {
    try { MailApp.sendEmail({ to: p.email, subject: '[' + identitas_().pendek + '] ' + judul, body: pesan.replace(/\*/g, ''), attachments: lampiran ? [lampiran.getBlob()] : [] }); } catch (e) { console.log('Email gagal ' + p.nama + ': ' + e); }
  }
  if (String(set.KIRIM_TELEGRAM || 'YA').toUpperCase() === 'YA' && p.tg) {
    try { tgKirim_(p.tg, pesan); } catch (e) { console.log('Telegram gagal ' + p.nama + ': ' + e); }
  }
  if (set.KIRIM_WA === 'YA' && set.FONNTE_TOKEN && p.wa) {
    try {
      UrlFetchApp.fetch('https://api.fonnte.com/send', { method: 'post', headers: { Authorization: set.FONNTE_TOKEN },
        payload: { target: p.wa, message: pesan, countryCode: '62' }, muteHttpExceptions: true });
    } catch (e) { console.log('WA gagal ' + p.nama + ': ' + e); }
  }
}

// ====== HALAMAN ANIMASI + API ======
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.format === 'json') {
    const kunci = PropertiesService.getScriptProperties().getProperty('KANTOR_KUNCI');
    const isi = (kunci && p.kunci === kunci) ? dataKantor_(p.tanggal) : { error: 'kunci', identitas: identitas_() };
    return ContentService.createTextOutput(JSON.stringify(isi)).setMimeType(ContentService.MimeType.JSON);
  }
  const html = HtmlService.createHtmlOutputFromFile('Halaman').getContent()
    .replace("'__API_URL__'", JSON.stringify(ScriptApp.getService().getUrl() || ''))
    .replace("'__AWAL__'", JSON.stringify({ identitas: identitas_(), denah: denah_() }).replace(/</g, '\\x3c'));
  const idt = identitas_();
  return HtmlService.createHtmlOutput(html).setTitle(idt.pendek + ' - Rekap Laporan Kerja Harian')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** API untuk Asisten WA: umumkan pesan ke petugas, atau minta ringkasan rekap tanggal tertentu. */
function doPost(e) {
  let d = {};
  try { d = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) {}
  if (d.update_id !== undefined) { try { tgUpdate_(d); } catch (x) { console.error(x); } return ContentService.createTextOutput('ok'); }
  const kunci = PropertiesService.getScriptProperties().getProperty('KANTOR_KUNCI');
  let out;
  if (!kunci || d.kunci !== kunci) out = { ok: false, pesan: 'Kunci Agen Rekap salah.' };
  else if (d.aksi === 'umumkan') out = umumkan_(d.pesan, d.peran || []);
  else if (d.aksi === 'rekap') out = ringkasRekap_(d.tanggal);
  else if (d.aksi === 'otomatis') out = saklarOtomatis_(d.nilai);
  else if (d.aksi === 'rekapSekarang') out = mintaRekap_('halaman');
  else out = { ok: false, pesan: 'Aksi tidak dikenal.' };
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Saklar otomatisasi: nilai 'YA' (nyalakan + pastikan jadwal terpasang), 'TIDAK' (matikan), kosong (lihat status). */
function saklarOtomatis_(nilai) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Pengaturan');
  const kol = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]).trim());
  let baris = kol.indexOf('OTOMATIS') + 1;
  if (!baris) { sh.appendRow(['OTOMATIS', 'YA', 'YA = agen mengirim pengingat & rekap otomatis, TIDAK = berhenti']); baris = sh.getLastRow(); }
  nilai = String(nilai || '').toUpperCase();
  if (nilai === 'YA' || nilai === 'TIDAK') sh.getRange(baris, 2).setValue(nilai);
  if (nilai === 'YA' && !ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'jalanTiap30Menit'))
    ScriptApp.newTrigger('jalanTiap30Menit').timeBased().everyMinutes(30).create();
  const aktif = String(sh.getRange(baris, 2).getValue()).toUpperCase() !== 'TIDAK';
  const jadwal = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'jalanTiap30Menit');
  return { ok: true, aktif: aktif, jadwal: jadwal, teks: (aktif && jadwal ? '🟢 Agen Rekap *AKTIF*: pengingat 20.00, rekap 22.00, peringatan 06.00 berjalan otomatis.' :
    '🔴 Agen Rekap *BERHENTI*: tidak ada pesan otomatis ke petugas.' + (aktif && !jadwal ? ' (Jadwal belum terpasang. Ketik *agen mulai*.)' : '')) };
}
function agenStop() { console.log(saklarOtomatis_('TIDAK').teks); }
function agenMulai() { console.log(saklarOtomatis_('YA').teks); }

function umumkan_(pesan, peran) {
  pesan = String(pesan || '').trim();
  if (!pesan) return { ok: false, pesan: 'Isi pengumuman masih kosong.' };
  const nrm = s => String(s || '').toLowerCase().replace(/\s+/g, ' ').trim();
  const pr = (peran || []).map(nrm).filter(Boolean);
  const tuju = bacaConfig_().filter(p => pr.length ? pr.some(q => nrm(p.peran).indexOf(q) >= 0 || nrm(p.nama).indexOf(q) >= 0) : p.peran !== 'Kepala SPPG');
  if (!tuju.length) return { ok: false, pesan: 'Tidak ada petugas dengan peran/nama: ' + peran.join(', ') };
  const set = Object.assign({}, pengaturan_(), { KIRIM_EMAIL: 'TIDAK' });
  const isi = '📢 *Pengumuman Kepala SPPG*\n\n' + pesan + '\n\n— ' + identitas_().pendek;
  tuju.forEach(p => kirim_(p, 'Pengumuman', isi, set));
  return { ok: true, jumlah: tuju.length, nama: tuju.map(p => p.nama + ' (' + p.peran + ')') };
}

function ringkasRekap_(tgl) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tgl || ''))) return { ok: false, pesan: 'Format tanggal salah.' };
  const ada = fileTerakhirDiLog_(tgl), wajib = bacaConfig_().filter(p => p.wajib);
  const sudah = wajib.filter(p => ada[p.nama]), belum = wajib.filter(p => !ada[p.nama]), versi = versiRekap_(tgl);
  let url = '';
  try { const it = DriveApp.getFolderById(idDariLink_(pengaturan_().REKAP_FOLDER_ID)).getFilesByName('Rekap_' + tgl + '.pdf'); if (it.hasNext()) url = it.next().getUrl(); } catch (x) {}
  const teks = '*Rekap ' + tglIndo_(tgl) + '*\nSudah setor: ' + sudah.length + ' dari ' + wajib.length +
    (belum.length ? '\n\nBelum setor:\n' + belum.map(p => '- ' + p.nama + ' (' + p.peran + ')').join('\n') : '\nSemua sudah setor ✅') +
    (versi ? '\n\nRekap PDF v' + versi + (url ? ':\n' + url : '') : '\n\nRekap PDF belum dibuat untuk tanggal ini.');
  return { ok: true, tanggal: tgl, teks: teks };
}

/** Dipanggil halaman (google.script.run) saat dibuka dari link Apps Script. */
function dataHalaman(kunci, tanggal) {
  const k = PropertiesService.getScriptProperties().getProperty('KANTOR_KUNCI');
  return (k && kunci === k) ? dataKantor_(tanggal || '') : { error: 'kunci', identitas: identitas_() };
}

/** Data untuk halaman: identitas, denah, petugas (tanpa nomor/email), dan kejadian di Log. */
function dataKantor_(tanggal) {
  const tgl = tanggal || tanggalRekap_(new Date());
  const kejadian = SpreadsheetApp.getActive().getSheetByName('Log').getDataRange().getValues().slice(1)
    .filter(r => fmtTgl_(r[1]) === tgl)
    .map(r => ({ waktu: Utilities.formatDate(new Date(r[0]), TZ, 'HH:mm'), nama: String(r[2]), peran: String(r[3]), status: String(r[4]), file: String(r[5]), catatan: String(r[8]) }));
  const petugas = bacaConfig_().map(c => ({ nama: c.nama, peran: c.peran, wajib: c.wajib, dokumen: c.dokumen }));
  return { tanggal: tgl, identitas: identitas_(), denah: denah_(), kejadian: kejadian, petugas: petugas };
}

/** Jalankan untuk membuat / mengganti kunci halaman. Kunci tampil di Log eksekusi. */
function buatKunci() {
  const k = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  PropertiesService.getScriptProperties().setProperty('KANTOR_KUNCI', k);
  console.log('Kunci halaman: ' + k);
}

function identitas_() {
  const o = {};
  const sh = SpreadsheetApp.getActive().getSheetByName('Pengaturan');
  if (sh) sh.getDataRange().getValues().slice(1).forEach(r => o[String(r[0]).trim()] = String(r[1]).trim());
  const nama = o.NAMA_SPPG || 'SPPG', dapur = o.NAMA_DAPUR || '';
  return { namaSppg: nama, namaDapur: dapur, id: o.ID_SPPG || '', subjudul: o.SUBJUDUL || '', pendek: dapur || nama };
}

function denah_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Denah');
  const t = sh ? String(sh.getRange('A2').getValue() || '').trim() : '';
  if (!t) return null;
  try { const d = JSON.parse(t); return (d && d.ukuran_m && d.ruangan) ? d : null; } catch (e) { return null; }
}

// ====== UTIL ======
function pengaturan_() {
  const v = SpreadsheetApp.getActive().getSheetByName('Pengaturan').getDataRange().getValues(), o = {};
  v.slice(1).forEach(r => o[String(r[0]).trim()] = String(r[1]).trim());
  if (!o.REKAP_FOLDER_ID) throw new Error('Isi REKAP_FOLDER_ID di sheet Pengaturan');
  return o;
}
function bacaConfig_() {
  return SpreadsheetApp.getActive().getSheetByName('Config').getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    nama: String(r[0]).trim(), peran: String(r[1]).trim(), dokumen: String(r[2]).trim(),
    wajib: String(r[3]).toUpperCase() === 'YA', folderId: idDariLink_(String(r[4])),
    wa: String(r[5]).replace(/[^0-9]/g, ''), email: String(r[6]).trim(), terimaRekap: String(r[7]).toUpperCase() === 'YA', tg: String(r[8] || '').trim() }));
}
function catat_(tgl, p, status, f, cat) {
  SpreadsheetApp.getActive().getSheetByName('Log').appendRow([new Date(), tgl, p.nama, p.peran, status, f ? f.name : '', f ? f.id : '', f ? f.updated : '', cat || '']);
}
function fileTerakhirDiLog_(tgl) {
  const o = {};
  SpreadsheetApp.getActive().getSheetByName('Log').getDataRange().getValues().slice(1)
    .filter(r => fmtTgl_(r[1]) === tgl && (r[4] === 'ok' || r[4] === 'revisi'))
    .forEach(r => o[r[2]] = { id: r[6], updated: new Date(r[7]) });
  return o;
}
function versiRekap_(tgl) {
  return SpreadsheetApp.getActive().getSheetByName('Log').getDataRange().getValues().slice(1).filter(r => fmtTgl_(r[1]) === tgl && r[4] === 'rekap').length;
}
function sudahRekap_(tgl) { return versiRekap_(tgl) > 0; }
function tanggalRekap_(d) {
  const jam = Number(Utilities.formatDate(d, TZ, 'H'));
  const x = jam < 12 ? new Date(d.getTime() - 24 * 3600 * 1000) : d;
  return Utilities.formatDate(x, TZ, 'yyyy-MM-dd');
}
function hariKerja_(tgl) {
  const hari = (pengaturan_().HARI_KERJA || '1,2,3,4,5,6').split(',').map(Number);
  const dow = Number(Utilities.formatDate(new Date(tgl + 'T12:00:00+07:00'), TZ, 'u'));
  return hari.includes(dow);
}
function idDariLink_(s) { const m = String(s).match(/[-\w]{25,}/); return m ? m[0] : ''; }
function fmtTgl_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v); }
function tglIndo_(tgl) {
  const b = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const d = tgl.split('-'); return Number(d[2]) + ' ' + b[Number(d[1]) - 1] + ' ' + d[0];
}


// ====== BOT TELEGRAM (gratis & resmi) ======
// 1. Buat bot di @BotFather, simpan tokennya di Properti skrip: TELEGRAM_TOKEN
// 2. Isi WEBAPP_URL di Pengaturan, lalu jalankan pasangTelegram()
// 3. Petugas buka bot, tekan "Kirim nomor saya" -> Telegram ID terisi otomatis di Config (dicocokkan dengan No. WhatsApp)
function tg_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  if (!token) return null;
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method,
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload || {}), muteHttpExceptions: true });
  try { return JSON.parse(r.getContentText()); } catch (e) { return null; }
}
function tgHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\*([^*\n]+)\*/g, '<b>$1</b>');
}
function tgKirim_(chatId, teks, extra) {
  const r = tg_('sendMessage', Object.assign({ chat_id: chatId, text: tgHtml_(teks), parse_mode: 'HTML', disable_web_page_preview: true }, extra || {}));
  Utilities.sleep(60);
  return r;
}

// Apps Script membalas webhook dengan redirect 302 sehingga Telegram terus mengirim ulang.
// Karena itu bot mengambil pesan sendiri (polling) tiap 1 menit lewat cekTelegram().
function pasangTelegram() {
  const me = tg_('getMe');
  if (!me || !me.ok) throw new Error('TELEGRAM_TOKEN belum diisi atau salah (Setelan project -> Properti skrip)');
  tg_('deleteWebhook', { drop_pending_updates: false });
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'cekTelegram'))
    ScriptApp.newTrigger('cekTelegram').timeBased().everyMinutes(1).create();
  cekTelegram();
  console.log('Bot @' + me.result.username + ' aktif (cek pesan tiap 1 menit).');
  console.log('Bagikan link ini ke petugas: https://t.me/' + me.result.username);
}

async function cekTelegram() {
  cekTelegramPesan_();
  await jalankanRekapDiminta_();
}

/** Rekap manual (dari Telegram "rekap sekarang" atau tombol di halaman). Dijalankan oleh trigger cekTelegram tiap menit. */
function mintaRekap_(sumber) {
  PropertiesService.getScriptProperties().setProperty('REKAP_MINTA', JSON.stringify({ waktu: Date.now(), sumber: sumber }));
  return { ok: true, waktu: Date.now(), pesan: 'Permintaan rekap diterima. Agen mulai dalam ±1 menit.' };
}
function mintaRekapHalaman(kunci) {
  const k = PropertiesService.getScriptProperties().getProperty('KANTOR_KUNCI');
  return (k && kunci === k) ? mintaRekap_('halaman') : { ok: false, pesan: 'Kunci salah.' };
}
async function jalankanRekapDiminta_() {
  const P = PropertiesService.getScriptProperties(), s = P.getProperty('REKAP_MINTA'); if (!s) return;
  P.deleteProperty('REKAP_MINTA');
  await prosesRekap_(tanggalRekap_(new Date()), { pertama: false, paksa: true, hanyaKepala: true });
}

function cekTelegramPesan_() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  try {
    const P = PropertiesService.getScriptProperties();
    const r = tg_('getUpdates', { offset: Number(P.getProperty('TG_OFFSET') || 0), timeout: 0, allowed_updates: ['message'] });
    if (!r || !r.ok) return;
    r.result.forEach(u => {
      P.setProperty('TG_OFFSET', String(u.update_id + 1));
      try { tgUpdate_(u); } catch (e) { console.error(e); }
    });
  } finally { lock.releaseLock(); }
}

function hp_(s) {
  let n = String(s || '').replace(/[^0-9]/g, '');
  if (n.indexOf('0') === 0) n = '62' + n.slice(1); else if (n.indexOf('8') === 0) n = '62' + n;
  return n;
}

function tgUpdate_(u) {
  const m = u.message;
  if (!m || !m.chat || m.chat.type !== 'private') return;
  const cache = CacheService.getScriptCache();
  if (cache.get('tg' + u.update_id)) return;                 // Telegram bisa mengirim ulang, cegah dobel
  cache.put('tg' + u.update_id, '1', 21600);
  const chat = String(m.chat.id), teks = String(m.text || '').trim(), pendek = identitas_().pendek;
  const sh = SpreadsheetApp.getActive().getSheetByName('Config');
  if (!String(sh.getRange(1, 9).getValue())) sh.getRange(1, 9).setValue('Telegram ID (otomatis)');
  const rows = sh.getDataRange().getValues();

  const sudah = rows.findIndex((r, j) => j > 0 && String(r[8]).replace(/'/g, '') === chat);
  const ketikNo = sudah < 1 && /^\+?[0-9][0-9 .-]{8,15}$/.test(teks);
  if (m.contact || ketikNo) {                                // pendaftaran: tombol "Kirim nomor saya" atau ketik nomor WA
    if (m.contact && String(m.contact.user_id) !== String(m.from.id)) return tgKirim_(chat, 'Mohon kirim nomor Anda sendiri lewat tombol di bawah.');
    const no = hp_(m.contact ? m.contact.phone_number : teks);
    const i = rows.findIndex((r, j) => j > 0 && r[0] && hp_(r[5]) === no);
    if (i > 0 && ketikNo && String(rows[i][8]).replace(/'/g, '')) return tgKirim_(chat, 'Nomor itu sudah terdaftar di akun Telegram lain. Hubungi Kepala SPPG.');
    if (i < 1) return tgKirim_(chat, 'Nomor ' + no + ' belum terdaftar di daftar petugas ' + pendek + '. Hubungi Kepala SPPG.', { reply_markup: { remove_keyboard: true } });
    sh.getRange(i + 1, 9).setValue("'" + chat);
    return tgKirim_(chat, '✅ Terdaftar: *' + rows[i][0] + '* (' + rows[i][1] + ').\nPengingat & ucapan terima kasih laporan harian akan dikirim ke sini.' +
      (rows[i][1] === 'Kepala SPPG' ? '\nKetik *bantuan* untuk daftar perintah.' : ''), { reply_markup: { remove_keyboard: true } });
  }
  const i = rows.findIndex((r, j) => j > 0 && String(r[8]).replace(/'/g, '') === chat);
  if (i < 1) return tgKirim_(chat, 'Assalamualaikum 👋 Ini bot *' + pendek + '*.\nUntuk mendaftar, tekan tombol *📱 Kirim nomor saya* di bawah, atau *ketik nomor WhatsApp Anda* (contoh: 081234567890).',
    { reply_markup: { keyboard: [[{ text: '📱 Kirim nomor saya', request_contact: true }]], resize_keyboard: true, one_time_keyboard: true } });
  const nama = String(rows[i][0]), peran = String(rows[i][1]);
  if (peran === 'Kepala SPPG') return tgKirim_(chat, perintahKepala_(teks));
  if (/^\/?(status|cek)/i.test(teks)) {
    const tgl = tanggalRekap_(new Date()), ada = fileTerakhirDiLog_(tgl)[nama];
    return tgKirim_(chat, ada ? '✅ Laporan ' + tglIndo_(tgl) + ' Anda sudah tercatat. Terima kasih!' : '⏳ Laporan ' + tglIndo_(tgl) + ' Anda belum tercatat. Batas setor jam ' + JAM_REKAP + '.00.');
  }
  return tgKirim_(chat, 'Halo ' + nama + ' 👋\nBot ini mengirim pengingat & ucapan terima kasih laporan harian.\nKetik *status* untuk cek laporan Anda.');
}

function perintahKepala_(teks) {
  const t = teks.toLowerCase().replace(/^\//, '').trim(), P = PropertiesService.getScriptProperties();
  if (/^(start|bantuan|help|menu)$/.test(t) || !t) return '*Perintah Kepala SPPG*\n' +
    '• rekap sekarang (keliling & buat PDF rekap saat ini juga)\n• rekap [hari ini | kemarin | 30/11 | 30 November 2026]\n• umumkan semua: <pesan>\n• umumkan ke Chef, Ahli Gizi: <pesan>\n• agen stop / agen mulai / agen status';
  if (/^agen\s+\S+/.test(t)) {
    const w = t.split(/\s+/)[1];
    return saklarOtomatis_(/^(stop|berhenti|mati|matikan)$/.test(w) ? 'TIDAK' : /^(mulai|nyala|nyalakan|aktifkan)$/.test(w) ? 'YA' : '').teks;
  }
  if (/^rekap\s+(sekarang|now)$/.test(t)) { mintaRekap_('telegram'); return '⏳ Agen Rekap mulai keliling sekarang. Hasil rekap + link PDF dikirim ke sini sekitar 1–2 menit lagi.'; }
  if (/^rekap\b/.test(t)) {
    const tgl = tanggalDari_(t.replace(/^rekap\s*/, ''));
    if (!tgl) return 'Format: *rekap* [hari ini | kemarin | 30/11 | 30 November 2026]';
    const r = ringkasRekap_(tgl); return r.ok ? r.teks : '❌ ' + r.pesan;
  }
  if (/^(kirim|ya kirim|batal)$/.test(t)) {
    const s = P.getProperty('UMUMKAN_TUNDA'); if (!s) return 'Tidak ada pengumuman yang menunggu.';
    P.deleteProperty('UMUMKAN_TUNDA'); const d = JSON.parse(s);
    if (t === 'batal' || Date.now() - d.waktu > 15 * 60 * 1000) return '🚫 Pengumuman dibatalkan, tidak ada yang dikirim.';
    const r = umumkan_(d.pesan, d.peran);
    return r.ok ? '✅ Pengumuman terkirim ke ' + r.jumlah + ' petugas:\n' + r.nama.map(n => '• ' + n).join('\n') : '❌ ' + r.pesan;
  }
  if (/^umumkan\b/.test(t)) {
    const isi = teks.replace(/^\/?umumkan\s*/i, '');
    const u = isi.match(/^ke\s+([^:]+):\s*([\s\S]*)$/i);
    if (/^ke\s/i.test(isi) && !u) return '⚠️ Belum dikirim. Pakai titik dua setelah tujuan, contoh:\n*umumkan ke Anton: tes pengumuman*';
    const peran = u ? u[1].split(/,|\s+dan\s+/i).map(x => x.trim()).filter(Boolean) : [];
    const pesan = (u ? u[2] : isi).replace(/^semua:\s*/i, '').trim();
    if (!pesan) return 'Format: *umumkan semua: <pesan>* atau *umumkan ke Chef, Ahli Gizi: <pesan>*';
    P.setProperty('UMUMKAN_TUNDA', JSON.stringify({ pesan: pesan, peran: peran, waktu: Date.now() }));
    return '📝 *Cek dulu sebelum dikirim*\nTujuan: ' + (peran.length ? peran.join(', ') : '*SEMUA petugas*') + '\nIsi: ' + pesan + '\n\nBalas *kirim* untuk mengirim, atau *batal*. (Berlaku 15 menit)';
  }
  return 'Perintah tidak dikenal. Ketik *bantuan*.';
}

function tanggalDari_(s) {
  s = String(s || '').trim().toLowerCase();
  const now = new Date(), f = d => Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), th = Utilities.formatDate(now, TZ, 'yyyy'), dua = n => ('0' + n).slice(-2);
  if (!s || s === 'hari ini') return f(now);
  if (s === 'kemarin') return f(new Date(now.getTime() - 864e5));
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return m[1] + '-' + dua(m[2]) + '-' + dua(m[3]);
  m = s.match(/^(\d{1,2})[\/.-](\d{1,2})(?:[\/.-](\d{2,4}))?$/);
  if (m) return (m[3] ? (m[3].length === 2 ? '20' + m[3] : m[3]) : th) + '-' + dua(m[2]) + '-' + dua(m[1]);
  const bl = ['jan', 'feb', 'mar', 'apr', 'mei', 'jun', 'jul', 'agu', 'sep', 'okt', 'nov', 'des'];
  m = s.match(/^(\d{1,2})\s+([a-z]+)(?:\s+(\d{4}))?$/);
  if (m) { const i = bl.indexOf(m[2].slice(0, 3)); if (i >= 0) return (m[3] || th) + '-' + dua(i + 1) + '-' + dua(m[1]); }
  return '';
}
