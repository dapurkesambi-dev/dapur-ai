/**
 * ASISTEN WA SPPG (paket) — identitas diisi di sheet Pengaturan (Opsi A: Apps Script + Gemini/DeepSeek + Fonnte)
 *
 * Tahap 1:
 *  - Pihak luar (sekolah, posyandu, supplier) chat ke nomor bot:
 *      • minta template/format surat  -> bot kirim link template dari sheet "Template"
 *      • mau kirim surat/scan PDF      -> bot kirim link halaman unggah (gratis, tanpa paket Fonnte berbayar)
 *      • bertanya hal lain             -> AI menjawab HANYA dari sheet "Pengetahuan";
 *                                          kalau tidak ada jawabannya -> diteruskan ke Kepala SPPG
 *  - Kepala SPPG (nomor di Pengaturan) bisa memerintah bot:
 *      • minta surat libur ke SDN 1 Contoh tanggal 5 Desember
 *      • status            -> daftar permintaan yang belum dikirim
 *      • bantuan           -> daftar perintah
 *  - File yang diunggah: disimpan ke Drive "Arsip/Instansi/Bulan", dicatat, Kepala dikabari (WA + email).
 *  - Tiap pagi: permintaan yang belum dipenuhi diingatkan ulang ke PIC.
 *
 * Kunci rahasia (token Fonnte, API key Gemini/DeepSeek) disimpan di Script Properties, BUKAN di sheet.
 */

const TZ = 'Asia/Jakarta';

// ================= SETUP =================
function setup() {
  const ss = SpreadsheetApp.getActive();
  const buat = (nama, header, contoh) => {
    let sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
    if (sh.getLastRow() === 0) {
      sh.appendRow(header);
      (contoh || []).forEach(r => sh.appendRow(r));
      sh.setFrozenRows(1); sh.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#173a7a').setFontColor('#fff');
      sh.autoResizeColumns(1, header.length);
    }
    return sh;
  };
  buat('Pengaturan', ['Kunci', 'Nilai', 'Keterangan'], [
    ['NAMA_BOT', 'Asisten KA. SPPG Dapur Contoh', 'Nama yang dipakai bot, mis. Syifani - Asisten KA. SPPG Dapur ...'],
    ['NAMA_SPPG', 'SPPG Nama Kabupaten Kecamatan Desa', 'Nama resmi SPPG'],
    ['NAMA_DAPUR', 'Dapur Contoh', 'Nama panggilan dapur'],
    ['AGEN_REKAP_URL', '', 'Link web app Agen Rekap (untuk perintah umumkan & rekap)'],
    ['NOMOR_KEPALA', '', 'Nomor WA Kepala SPPG (yang boleh memberi perintah), mis. 08xxxxxxxxxx'],
    ['EMAIL_KEPALA', '', 'Email untuk salinan notifikasi'],
    ['ARSIP_FOLDER_ID', '', 'Link/ID folder Drive induk "Arsip Surat Masuk"'],
    ['AI_UTAMA', 'gemini', 'gemini / deepseek'],
    ['GEMINI_MODEL', 'gemini-flash-latest', 'Nama model Gemini'],
    ['DEEPSEEK_MODEL', 'deepseek-flash', 'Nama model DeepSeek'],
    ['JAM_PENGINGAT', '9', 'Jam pengingat harian untuk permintaan yang belum dipenuhi'],
  ]);
  buat('Kontak', ['Nama PIC', 'Instansi', 'Jenis (Sekolah/Posyandu/Supplier/Staf/Lainnya)', 'No. WhatsApp', 'Email', 'Catatan'], [
    ['Contoh: Bu Siti', 'SDN 1 Contoh', 'Sekolah', '08xxxxxxxxxx', '', 'hapus baris contoh ini'],
  ]);
  buat('Template', ['Nama Template', 'Kata Kunci (pisahkan koma)', 'Link File (Drive)', 'Keterangan'], [
    ['Surat Pemberitahuan Libur Sekolah', 'libur, surat libur, pemberitahuan libur', '', 'Isi tanggal libur & jumlah PM terdampak'],
  ]);
  buat('Pengetahuan', ['Topik', 'Jawaban Resmi', 'Boleh untuk (Umum/Internal)', 'Diperbarui'], [
    ['Jam operasional SPPG', 'Contoh: Distribusi makanan ke sekolah pukul 07.00–10.00 WIB, Senin–Jumat.', 'Umum', new Date()],
  ]);
  buat('Permintaan', ['ID', 'Dibuat', 'Instansi', 'PIC', 'No. WA', 'Dokumen', 'Keterangan', 'Status', 'Link File', 'Diterima', 'Jml Pengingat']);
  buat('Log', ['Waktu', 'Arah', 'Nomor', 'Nama', 'Pesan', 'Jenis']);
  const p = PropertiesService.getScriptProperties();
  ['FONNTE_TOKEN', 'GEMINI_API_KEY', 'DEEPSEEK_API_KEY'].forEach(k => { if (p.getProperty(k) === null) p.setProperty(k, ''); });
  ss.toast('Setup selesai. Isi sheet Pengaturan, Kontak, Template, Pengetahuan. Kunci rahasia: Project Settings > Script Properties.');
}

function pasangJadwal() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'pengingatHarian').forEach(t => ScriptApp.deleteTrigger(t));
  const jam = Number(cfg_().JAM_PENGINGAT || 9);
  ScriptApp.newTrigger('pengingatHarian').timeBased().everyDays(1).atHour(jam).inTimezone(TZ).create();
  SpreadsheetApp.getActive().toast('Pengingat harian terpasang jam ' + jam + '.00');
}

// ================= WEBHOOK FONNTE =================
function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sender = nomor_(d.sender), pesan = String(d.message || d.text || '').trim(), nama = d.name || '';
    if (!sender || !pesan) return ok_();
    if (d.member || /@g\.us$/.test(String(d.sender))) return ok_();          // abaikan grup
    if (sudahDiproses_(d.inboxid || (sender + pesan + d.timestamp))) return ok_(); // cegah dobel
    log_('masuk', sender, nama, pesan, '');
    const c = cfg_();
    const balas = sender === nomor_(c.NOMOR_KEPALA) ? perintahKepala_(pesan, c) : layaniTamu_(sender, nama, pesan, c);
    if (balas) kirimWA_(sender, balas);
  } catch (err) { console.error(err); }
  return ok_();
}

// ================= PIHAK LUAR =================
function layaniTamu_(sender, nama, pesan, c) {
  const t = pesan.toLowerCase(), kontak = cariKontak_(sender);
  const sapaan = kontak ? kontak.nama : (nama || 'Bapak/Ibu');

  // 1) minta template
  if (/template|format|contoh surat|blanko/.test(t)) {
    const tpl = cariTemplate_(t);
    if (tpl.length) return 'Baik ' + sapaan + ', berikut template yang tersedia:\n\n' + tpl.map(x => '📄 *' + x.nama + '*\n' + x.link + (x.ket ? '\n' + x.ket : '')).join('\n\n') +
      '\n\nSetelah diisi & ditandatangani, kirim scan PDF-nya lewat link ini:\n' + linkUnggah_('', kontak);
    const semua = bacaTemplate_();
    return 'Mohon maaf, template yang dimaksud belum ada. Template yang tersedia:\n' + (semua.map(x => '• ' + x.nama).join('\n') || '-') +
      '\n\nKetik misalnya: *template surat libur*';
  }
  // 2) mau kirim / unggah file
  if (/kirim|unggah|upload|scan|pdf|lampir/.test(t) && /(surat|file|dokumen|pdf|scan)/.test(t)) {
    return 'Silakan unggah file PDF/foto surat lewat link berikut (langsung tersimpan ke arsip SPPG):\n' + linkUnggah_('', kontak);
  }
  // 3) sapaan / bantuan
  if (/^(halo|hai|assalam|selamat|p|tes|menu|bantuan|help)\b/.test(t) && t.length < 40) {
    return 'Halo ' + sapaan + ', saya *' + c.NAMA_BOT + '* 🤖\nSaya bisa membantu:\n• Kirim template surat — ketik *template surat libur*\n• Menerima scan surat — ketik *kirim surat*\n• Menjawab info resmi SPPG — tanyakan langsung\n\nUntuk hal lain, pesan Anda akan saya teruskan ke Kepala SPPG.';
  }
  // 4) tanya-jawab dari basis pengetahuan
  const jawab = jawabAI_(pesan, sapaan, c);
  if (jawab && jawab.indexOf('[TERUSKAN]') < 0) return jawab;
  kirimWA_(nomor_(c.NOMOR_KEPALA), '📩 Pertanyaan perlu dijawab Kepala:\nDari: ' + sapaan + (kontak ? ' (' + kontak.instansi + ')' : '') + ' — ' + sender + '\n"' + pesan + '"');
  return 'Terima kasih ' + sapaan + '. Pertanyaan Anda sudah saya teruskan ke Kepala SPPG dan akan dijawab secepatnya.';
}

// ================= PERINTAH KEPALA =================
function perintahKepala_(pesan, c) {
  const t = pesan.toLowerCase().trim();
  if (/^(bantuan|help|menu)$/.test(t)) {
    return '*Perintah Kepala:*\n• minta <dokumen> ke <instansi> [keterangan]\n   contoh: minta surat libur ke SDN 1 Contoh untuk tgl 5 Desember\n• status — permintaan yang belum dipenuhi\n• template — daftar template\n• kontak — daftar instansi terdaftar\n• umumkan <pesan> — kirim ke semua petugas\n   umumkan ke Chef, Ahli Gizi: <pesan> — hanya peran tertentu\n• rekap [hari ini | kemarin | 30/11 | 30 November 2026] — ringkasan laporan harian\n• agen stop / agen mulai / agen status — saklar pesan otomatis Agen Rekap';
  }
  if (/^status/.test(t)) {
    const r = bacaPermintaan_().filter(x => x.status !== 'Diterima');
    return r.length ? '*Belum dipenuhi (' + r.length + '):*\n' + r.map(x => '• ' + x.id + ' — ' + x.instansi + ': ' + x.dokumen + ' (' + x.pengingat + 'x diingatkan)').join('\n') : 'Semua permintaan sudah dipenuhi ✅';
  }
  if (/^template/.test(t)) return '*Template tersedia:*\n' + (bacaTemplate_().map(x => '• ' + x.nama).join('\n') || '-');
  if (/^kontak/.test(t)) return '*Instansi terdaftar:*\n' + (bacaKontak_().map(x => '• ' + x.instansi + ' — ' + x.nama).join('\n') || '-');

  if (/^(kirim|ya kirim|batal)$/i.test(t) && prop_('UMUMKAN_TUNDA')) {
    const tunda = JSON.parse(prop_('UMUMKAN_TUNDA')); PropertiesService.getScriptProperties().deleteProperty('UMUMKAN_TUNDA');
    if (/batal/i.test(t) || Date.now() - tunda.waktu > 15 * 60 * 1000) return '🚫 Pengumuman dibatalkan, tidak ada yang dikirim.';
    const r = agenRekap_({ aksi: 'umumkan', pesan: tunda.pesan, peran: tunda.peran });
    return r.ok ? '✅ Pengumuman terkirim ke ' + r.jumlah + ' petugas:\n' + r.nama.map(n => '• ' + n).join('\n') : '❌ ' + r.pesan;
  }
  if (/^umumkan\b/i.test(pesan)) {
    const isi = pesan.replace(/^umumkan\s*/i, '');
    const u = isi.match(/^ke\s+([^:]+):\s*([\s\S]*)$/i);
    if (/^ke\s/i.test(isi) && !u) return '⚠️ Belum dikirim. Pakai titik dua setelah tujuan, contoh:\n*umumkan ke Anton: tes pengumuman*';
    const peran = u ? u[1].split(/,|\s+dan\s+/i).map(x => x.trim()).filter(Boolean) : [];
    const teks = (u ? u[2] : isi).trim();
    if (!teks) return 'Format: *umumkan semua: <pesan>* atau *umumkan ke Chef, Ahli Gizi: <pesan>*';
    PropertiesService.getScriptProperties().setProperty('UMUMKAN_TUNDA', JSON.stringify({ pesan: teks.replace(/^semua:\s*/i, ''), peran: peran, waktu: Date.now() }));
    return '📝 *Cek dulu sebelum dikirim*\nTujuan: ' + (peran.length ? peran.join(', ') : '*SEMUA petugas*') + '\nIsi: ' + teks.replace(/^semua:\s*/i, '') +
      '\n\nBalas *kirim* untuk mengirim, atau *batal*. (Berlaku 15 menit)';
  }
  if (/^agen\s+(stop|berhenti|mati|matikan|mulai|nyala|nyalakan|aktifkan|status)\b/i.test(t)) {
    const w = t.split(/\s+/)[1];
    const nilai = /^(stop|berhenti|mati|matikan)$/.test(w) ? 'TIDAK' : /^(mulai|nyala|nyalakan|aktifkan)$/.test(w) ? 'YA' : '';
    const r = agenRekap_({ aksi: 'otomatis', nilai: nilai });
    return r.ok ? r.teks : '❌ ' + r.pesan;
  }
  if (/^rekap\b/i.test(t)) {
    const tgl = tanggalDari_(pesan.replace(/^rekap\s*/i, ''));
    if (!tgl) return 'Format: *rekap* [hari ini | kemarin | 30/11 | 30/11/2026 | 30 November 2026]';
    const r = agenRekap_({ aksi: 'rekap', tanggal: tgl });
    return r.ok ? r.teks : '❌ ' + r.pesan;
  }

  const m = pesan.match(/^minta\s+(.+?)\s+(?:ke|kepada|dari)\s+(.+?)(?:\s+(?:untuk|utk|tgl|tanggal|karena)\s+(.*))?$/i);
  if (m) {
    const dokumen = m[1].trim(), tujuan = m[2].trim(), ket = (m[3] || '').trim();
    const k = cariKontakByInstansi_(tujuan);
    if (!k.length) return 'Instansi "' + tujuan + '" belum ada di sheet Kontak. Ketik *kontak* untuk melihat daftarnya.';
    const tpl = cariTemplate_(dokumen.toLowerCase());
    return k.map(kt => {
      const id = 'REQ-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 90 + 10);
      SpreadsheetApp.getActive().getSheetByName('Permintaan').appendRow([id, new Date(), kt.instansi, kt.nama, "'" + kt.wa, dokumen, ket, 'Diminta', '', '', 0]);
      const isi = 'Assalamualaikum ' + kt.nama + ' (' + kt.instansi + '),\nKepala SPPG ' + (cfg_().NAMA_DAPUR || cfg_().NAMA_SPPG) + ' memohon dikirimkan *' + dokumen + '*' + (ket ? ' (' + ket + ')' : '') + '.\n' +
        (tpl.length ? '\nTemplate: ' + tpl[0].link + '\n' : '\nJika belum memiliki formatnya, balas *template ' + dokumen + '*.\n') +
        '\nSetelah selesai, mohon unggah scan PDF/foto di sini:\n' + linkUnggah_(id, kt) + '\n\nTerima kasih 🙏\n— ' + c.NAMA_BOT;
      kirimWA_(kt.wa, isi);
      return '✅ ' + id + ': permintaan *' + dokumen + '* dikirim ke ' + kt.nama + ' (' + kt.instansi + ').';
    }).join('\n');
  }
  // selain perintah: kepala juga bisa bertanya ke basis pengetahuan
  return jawabAI_(pesan, 'Pak Kepala', c, true) || 'Perintah tidak dikenali. Ketik *bantuan*.';
}

// ================= AI (hanya dari basis pengetahuan) =================
function jawabAI_(pertanyaan, sapaan, c, internal) {
  const kb = SpreadsheetApp.getActive().getSheetByName('Pengetahuan').getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[1] && (internal || String(r[2]).toLowerCase() !== 'internal'))
    .map(r => '- ' + r[0] + ': ' + r[1]).join('\n');
  if (!kb) return '';
  const sistem = 'Kamu adalah ' + c.NAMA_BOT + ', asisten resmi ' + c.NAMA_SPPG + (c.NAMA_DAPUR ? ' (' + c.NAMA_DAPUR + ')' : '') + ', program Makan Bergizi Gratis BGN.\n' +
    'ATURAN: Jawab HANYA berdasarkan BASIS PENGETAHUAN di bawah. Jangan menebak, jangan menambah angka/tanggal/nama yang tidak tertulis. ' +
    'Jika jawabannya tidak ada di basis pengetahuan, balas persis: [TERUSKAN]. Jawab singkat, sopan, bahasa Indonesia, sapa "' + sapaan + '".\n\nBASIS PENGETAHUAN:\n' + kb;
  const urut = (c.AI_UTAMA || 'gemini') === 'deepseek' ? [deepseek_, gemini_] : [gemini_, deepseek_];
  for (const f of urut) { try { const j = f(sistem, pertanyaan, c); if (j) return j.trim(); } catch (e) { console.log('AI gagal: ' + e); } }
  return '[TERUSKAN]';
}
function gemini_(sistem, q, c) {
  const key = prop_('GEMINI_API_KEY'); if (!key) return '';
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + (c.GEMINI_MODEL || 'gemini-flash-latest') + ':generateContent';
  const r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ systemInstruction: { parts: [{ text: sistem }] }, contents: [{ role: 'user', parts: [{ text: q }] }], generationConfig: { temperature: 0.2, maxOutputTokens: 500 } }) });
  if (r.getResponseCode() !== 200) throw new Error('Gemini ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 200));
  const j = JSON.parse(r.getContentText());
  return (((j.candidates || [])[0] || {}).content || { parts: [] }).parts.map(p => p.text || '').join('');
}
function deepseek_(sistem, q, c) {
  const key = prop_('DEEPSEEK_API_KEY'); if (!key) return '';
  const r = UrlFetchApp.fetch('https://api.deepseek.com/chat/completions', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + key },
    payload: JSON.stringify({ model: c.DEEPSEEK_MODEL || 'deepseek-flash', temperature: 0.2, max_tokens: 500, messages: [{ role: 'system', content: sistem }, { role: 'user', content: q }] }) });
  if (r.getResponseCode() !== 200) throw new Error('DeepSeek ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 200));
  return JSON.parse(r.getContentText()).choices[0].message.content;
}

// ================= HALAMAN UNGGAH (gratis, menggantikan kirim file lewat WA) =================
function doGet(e) {
  const id = (e && e.parameter && e.parameter.id) || '';
  const req = id ? bacaPermintaan_().find(x => x.id === id) : null;
  const instansi = bacaKontak_().map(k => k.instansi).filter((v, i, a) => v && a.indexOf(v) === i);
  const t = HtmlService.createTemplate(HTML_UNGGAH);
  t.id = id; t.req = req ? JSON.stringify(req) : 'null'; t.instansi = JSON.stringify(instansi); t.nama = cfg_().NAMA_BOT;
  return t.evaluate().setTitle('Unggah Surat — ' + (cfg_().NAMA_DAPUR || cfg_().NAMA_SPPG)).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function terimaUnggahan(f) {
  const c = cfg_();
  if (!f || !f.data) throw new Error('File kosong');
  if (f.data.length > 14e6) throw new Error('File terlalu besar (maks ±10 MB)');
  const req = f.id ? bacaPermintaan_().find(x => x.id === f.id) : null;
  const instansi = req ? req.instansi : String(f.instansi || 'Lainnya').slice(0, 80);
  const induk = DriveApp.getFolderById(idDariLink_(c.ARSIP_FOLDER_ID));
  const sub = (p, n) => { const it = p.getFoldersByName(n); return it.hasNext() ? it.next() : p.createFolder(n); };
  const folder = sub(sub(induk, instansi), Utilities.formatDate(new Date(), TZ, 'yyyy-MM'));
  const ext = (String(f.nama).match(/\.[a-z0-9]+$/i) || ['.pdf'])[0];
  const nama = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') + '_' + instansi.replace(/[^\w ]+/g, '') + '_' + String(f.jenis || (req && req.dokumen) || 'Surat').replace(/[^\w ]+/g, '') + ext;
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'application/pdf', nama));
  if (req) {
    const sh = SpreadsheetApp.getActive().getSheetByName('Permintaan');
    sh.getRange(req.row, 8, 1, 3).setValues([['Diterima', file.getUrl(), new Date()]]);
  }
  const lapor = '📥 *Surat masuk diarsipkan*\nInstansi: ' + instansi + '\nDokumen: ' + (f.jenis || (req && req.dokumen) || '-') +
    '\nPengirim: ' + (f.pengirim || (req && req.pic) || '-') + (req ? '\nPermintaan: ' + req.id : '') + '\nFile: ' + file.getUrl();
  kirimWA_(nomor_(c.NOMOR_KEPALA), lapor);
  if (c.EMAIL_KEPALA) try { MailApp.sendEmail({ to: c.EMAIL_KEPALA, subject: '[' + (cfg_().NAMA_DAPUR || 'SPPG') + '] Surat masuk: ' + instansi, body: lapor.replace(/\*/g, ''), attachments: [file.getBlob()] }); } catch (e) {}
  if (req && req.wa) kirimWA_(req.wa, 'Terima kasih, ' + req.dokumen + ' dari ' + instansi + ' sudah kami terima dan arsipkan 🙏');
  log_('unggah', req ? req.wa : '', f.pengirim || '', nama, 'file');
  return 'Terima kasih! File sudah tersimpan di arsip ' + (cfg_().NAMA_DAPUR || cfg_().NAMA_SPPG) + '.';
}

// ================= PENGINGAT HARIAN =================
function pengingatHarian() {
  const c = cfg_(), sh = SpreadsheetApp.getActive().getSheetByName('Permintaan');
  bacaPermintaan_().filter(r => r.status !== 'Diterima' && (new Date() - r.dibuat) > 20 * 3600 * 1000 && r.pengingat < 3).forEach(r => {
    kirimWA_(r.wa, 'Pengingat 🙏 ' + r.pic + ' (' + r.instansi + '), kami masih menunggu *' + r.dokumen + '*' + (r.ket ? ' (' + r.ket + ')' : '') + '.\nUnggah di sini: ' + linkUnggah_(r.id));
    sh.getRange(r.row, 11).setValue(r.pengingat + 1);
  });
}

// ================= UTIL =================
function kirimWA_(target, pesan) {
  const token = prop_('FONNTE_TOKEN'); if (!token || !target) return;
  UrlFetchApp.fetch('https://api.fonnte.com/send', { method: 'post', headers: { Authorization: token }, muteHttpExceptions: true, payload: { target: target, message: pesan, countryCode: '62' } });
  log_('keluar', target, '', pesan, '');
}
function cfg_() { const o = {}; SpreadsheetApp.getActive().getSheetByName('Pengaturan').getDataRange().getValues().slice(1).forEach(r => o[String(r[0]).trim()] = String(r[1]).trim()); return o; }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function nomor_(s) { let n = String(s || '').replace(/[^0-9]/g, ''); if (n.indexOf('0') === 0) n = '62' + n.slice(1); return n; }
function idDariLink_(s) { const m = String(s).match(/[-\w]{25,}/); if (!m) throw new Error('Isi ARSIP_FOLDER_ID di Pengaturan'); return m[0]; }
function bacaKontak_() { return SpreadsheetApp.getActive().getSheetByName('Kontak').getDataRange().getValues().slice(1).filter(r => r[1] && r[3] && !/^contoh/i.test(r[0]))
  .map(r => ({ nama: String(r[0]).trim(), instansi: String(r[1]).trim(), jenis: String(r[2]).trim(), wa: nomor_(r[3]), email: String(r[4]).trim() })); }
function cariKontak_(wa) { return bacaKontak_().find(k => k.wa === wa) || null; }
function cariKontakByInstansi_(s) { const q = s.toLowerCase().replace(/\s+/g, ' '); return bacaKontak_().filter(k => k.instansi.toLowerCase().indexOf(q) >= 0 || q.indexOf(k.instansi.toLowerCase()) >= 0); }
function bacaTemplate_() { return SpreadsheetApp.getActive().getSheetByName('Template').getDataRange().getValues().slice(1).filter(r => r[0] && r[2])
  .map(r => ({ nama: String(r[0]), kunci: String(r[1]).toLowerCase().split(',').map(x => x.trim()).filter(Boolean), link: String(r[2]), ket: String(r[3] || '') })); }
function cariTemplate_(t) { return bacaTemplate_().filter(x => x.kunci.some(k => t.indexOf(k) >= 0) || t.indexOf(x.nama.toLowerCase()) >= 0); }
function bacaPermintaan_() { return SpreadsheetApp.getActive().getSheetByName('Permintaan').getDataRange().getValues().map((r, i) => ({ row: i + 1, r })).slice(1).filter(x => x.r[0])
  .map(({ row, r }) => ({ row, id: r[0], dibuat: new Date(r[1]), instansi: r[2], pic: r[3], wa: nomor_(r[4]), dokumen: r[5], ket: r[6], status: r[7], pengingat: Number(r[10] || 0) })); }
function linkUnggah_(id, k) { return ScriptApp.getService().getUrl() + (id ? '?id=' + encodeURIComponent(id) : ''); }
function log_(arah, no, nama, pesan, jenis) { try { SpreadsheetApp.getActive().getSheetByName('Log').appendRow([new Date(), arah, "'" + no, nama, String(pesan).slice(0, 500), jenis]); } catch (e) {} }
function sudahDiproses_(k) { const c = CacheService.getScriptCache(), key = 'm' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(k))); if (c.get(key)) return true; c.put(key, '1', 600); return false; }
function ok_() { return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON); }

// ================= TES (jalankan dari editor tanpa WA) =================
function tesTamu() { console.log(layaniTamu_('6280000000000', 'Penguji', 'minta template surat libur', cfg_())); }
function tesKepala() { console.log(perintahKepala_('bantuan', cfg_())); }
function tesAI() { console.log(jawabAI_('jam berapa makanan diantar?', 'Bapak/Ibu', cfg_())); }

const HTML_UNGGAH = `<!DOCTYPE html><html><head><base target="_top"><style>
body{margin:0;font:16px/1.5 system-ui,sans-serif;background:#eef4fb;color:#12213d}
.w{max-width:520px;margin:0 auto;padding:22px 16px}.c{background:#fff;border-radius:16px;padding:20px;box-shadow:0 6px 24px #0b1d4a18}
h1{font-size:22px;margin:0 0 4px;color:#173a7a}p.s{margin:0 0 16px;color:#5a6782}
label{display:block;font-size:14px;font-weight:600;margin:12px 0 6px}input,select{width:100%;box-sizing:border-box;font:16px system-ui;padding:12px;border:1px solid #c9d5e8;border-radius:10px}
button{margin-top:18px;width:100%;min-height:48px;border:0;border-radius:12px;background:#173a7a;color:#fff;font:600 16px system-ui}button:disabled{opacity:.5}
.info{background:#fff7e0;border-radius:10px;padding:10px 12px;font-size:14px}.ok{background:#e3f6ea;color:#14653a;padding:14px;border-radius:10px;margin-top:14px}.er{background:#fde8e8;color:#9b1c1c;padding:14px;border-radius:10px;margin-top:14px}
</style></head><body><div class="w"><div class="c">
<h1>Unggah Surat / Dokumen</h1><p class="s"><?= nama ?></p>
<div id="req"></div>
<form id="f">
<div id="pilih"><label>Instansi</label><select id="ins"></select>
<label>Jenis dokumen</label><input id="jenis" placeholder="mis. Surat Pemberitahuan Libur"></div>
<label>Nama pengirim</label><input id="pg" placeholder="Nama Bapak/Ibu" required>
<label>File (PDF atau foto, maks 10 MB)</label><input id="file" type="file" accept="application/pdf,image/*" required>
<button id="b">Kirim ke SPPG</button></form><div id="hasil"></div></div></div>
<script>
const REQ=<?!= req ?>,INS=<?!= instansi ?>;
const sel=document.getElementById('ins');INS.concat(['Lainnya']).forEach(x=>{const o=document.createElement('option');o.textContent=x;sel.appendChild(o)});
if(REQ){document.getElementById('pilih').style.display='none';const d=document.getElementById('req');d.className='info';d.textContent='Permintaan '+REQ.id+': '+REQ.dokumen+' dari '+REQ.instansi;document.getElementById('pg').value=REQ.pic||''}
document.getElementById('f').addEventListener('submit',ev=>{ev.preventDefault();const fl=document.getElementById('file').files[0];if(!fl)return;
 const b=document.getElementById('b'),h=document.getElementById('hasil');b.disabled=true;b.textContent='Mengirim…';h.innerHTML='';
 const rd=new FileReader();rd.onload=()=>{google.script.run.withSuccessHandler(m=>{h.className='ok';h.textContent=m;b.textContent='Terkirim ✓'})
  .withFailureHandler(e=>{h.className='er';h.textContent='Gagal: '+e.message;b.disabled=false;b.textContent='Coba lagi'})
  .terimaUnggahan({id:REQ?REQ.id:'',instansi:sel.value,jenis:document.getElementById('jenis').value,pengirim:document.getElementById('pg').value,nama:fl.name,mime:fl.type,data:rd.result.split(',')[1]})};
 rd.readAsDataURL(fl)});
</script></body></html>`;


// ================= SAMBUNGAN KE AGEN REKAP =================
// AGEN_REKAP_URL di sheet Pengaturan, AGEN_REKAP_KUNCI di Properti skrip (sama dengan kunci halaman Agen Rekap).
function agenRekap_(data) {
  const url = cfg_().AGEN_REKAP_URL || prop_('AGEN_REKAP_URL'), kunci = prop_('AGEN_REKAP_KUNCI');
  if (!url || !kunci) return { ok: false, pesan: 'Sambungan ke Agen Rekap belum diatur (AGEN_REKAP_URL di Pengaturan, AGEN_REKAP_KUNCI di Properti skrip).' };
  try {
    const r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(Object.assign({ kunci: kunci }, data)), muteHttpExceptions: true });
    return JSON.parse(r.getContentText());
  } catch (e) { return { ok: false, pesan: 'Agen Rekap tidak bisa dihubungi: ' + e.message }; }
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
