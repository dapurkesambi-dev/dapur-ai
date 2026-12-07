# Paket Kantor AI SPPG — Panduan Instal

Paket ini berisi 3 alat gratis untuk dapur SPPG mana pun. Semua isi khusus dapur diisi di Google Sheet, kodenya tidak perlu diubah:

| File | Fungsi |
|---|---|
| `1-AgenRekap.gs` + `2-Halaman.html` | Agen Rekap laporan harian jam 22.00 (pengingat WA/email, ucapan terima kasih, patroli revisi s/d 06.00) + halaman animasi kantor |
| `3-EditorDenah.html` | Menggambar denah dapur (tembok, pintu, ruangan, posisi petugas) lalu menyalin kodenya ke sheet |
| `4-AsistenWA.gs` | Asisten WhatsApp (Fonnte + AI) untuk menjawab info resmi, meminta surat, dan menerima scan surat |

Yang dibutuhkan: akun Google (Gmail), dan untuk WhatsApp: akun fonnte.com dengan 1 nomor WA khusus.

---

## A. Agen Rekap + Halaman Animasi (±20 menit)

1. Buka sheets.new, beri nama misalnya **Agen Rekap SPPG [nama dapur]**.
2. Menu **Ekstensi → Apps Script**. Hapus isi `Code.gs`, tempel seluruh isi `1-AgenRekap.gs`, lalu simpan.
3. Klik **+ → HTML**, beri nama persis **Halaman** (tanpa .html). Tempel isi `2-Halaman.html`, lalu simpan.
4. Pilih fungsi **setup**, klik **Jalankan**, lalu setujui izin Google. Hasilnya: sheet *Pengaturan, Config, Log, Denah* terbentuk.
5. Isi sheet **Pengaturan**:
   - `NAMA_SPPG`, `NAMA_DAPUR`, `ID_SPPG`: tampil di plakat, judul halaman, sampul rekap, dan pesan WA.
   - `REKAP_FOLDER_ID`: link folder Drive untuk menyimpan PDF rekap.
   - `FONNTE_TOKEN`: tempel sendiri token dari fonnte.com. Jangan dibagikan ke siapa pun.
6. Isi sheet **Config**: satu baris per petugas (jumlahnya bebas). Ganti baris contoh. Isi kolom berikut:
   - **Link Folder PDF**: folder tempat petugas menyimpan laporannya.
   - **Wajib Setor**: YA atau TIDAK.
   - **Terima Rekap**: YA untuk Kepala SPPG atau Mitra.
7. Denah: lihat bagian B. Kalau sheet Denah dibiarkan kosong, halaman memakai denah contoh.
8. Uji coba: jalankan **tesRekapSekarang**, lalu cek PDF di folder rekap.
9. **Deploy → Deployment baru → Aplikasi web**. Atur *Jalankan sebagai: Saya* dan *Akses: Siapa saja*. Salin link web app-nya.
10. Kunci halaman sudah dibuat otomatis saat setup. Untuk melihatnya: **Eksekusi** (ikon jam) → buka log fungsi *setup* → baris "Kunci halaman: …". Untuk mengganti kunci, jalankan **buatKunci**.
11. Buka link web app, masukkan kunci, lalu klik **Simpan kunci**. Data asli dan denah langsung tampil.
12. **Bot Telegram (pengingat ke petugas, gratis & resmi):**
    - Di Telegram buka **@BotFather** → `/newbot` → beri nama, mis. *Agen Rekap Dapur X* → salin token.
    - Di Apps Script: ⚙️ Setelan project → Properti skrip → tambah `TELEGRAM_TOKEN` = token tadi.
    - Jalankan **pasangTelegram**. Bot mengecek pesan tiap 1 menit (balasan bisa tertunda hingga ±1 menit). Log menampilkan link bot.
    - Bagikan link bot ke petugas. Mereka tekan **Start** lalu **📱 Kirim nomor saya**; nomor dicocokkan dengan kolom No. WhatsApp dan Telegram ID terisi otomatis.
    - Kepala SPPG juga mendaftar dengan cara yang sama, lalu bisa mengetik `bantuan`, `rekap kemarin`, `umumkan semua: ...`, `agen stop/mulai/status` di bot.
13. Terakhir, jalankan **pasangJadwal** (atau ketik `agen mulai` di bot).

> WA lewat gateway tidak resmi (Fonnte dsb.) bisa membuat nomor diblokir WhatsApp. Biarkan `KIRIM_WA = TIDAK` kecuali memakai WhatsApp Business API resmi. Mulai saat itu agen berjalan sendiri setiap malam.

> Setiap kali kode diubah: **Deploy → Kelola deployment → ✏️ → Versi: Baru → Deploy**. Link web app tetap sama.

### Opsional: tampil di GitHub Pages
Upload `2-Halaman.html` sebagai `index.html` ke repo GitHub, lalu aktifkan Pages. Saat situs dibuka pertama kali, isi **link web app** dan **kunci**. Keduanya tersimpan di perangkat itu.

## B. Editor Denah (±15 menit)

1. Buka `3-EditorDenah.html` di Chrome (bisa langsung dari HP/laptop, tidak perlu internet).
2. Pilih ukuran lahan, lalu gambar tembok, pintu, dan ruangan. Taruh petugas di ruangannya dan tulis **peran persis seperti kolom Peran di Config** (mis. *Ahli Gizi*, *Chef*, *PJ Keamanan*).
   Tips agar tampilan logis:
   - Beri nama ruangan depan **Lobi**. Agen Rekap berangkat dan pulang ke sana.
   - Beri nama ruangan keamanan **Pos ...**.
   - Taruh pintu masuk kendaraan di **tembok kiri**. Gerbang depan otomatis menyesuaikan.
3. Klik **📋 Salin kode denah**, lalu tempel ke sel **A2** sheet **Denah**.
4. Buka ulang halaman animasi. Denah baru langsung terpakai.

## Mengubah isi halaman animasi (cheat sheet)

| Yang mau diubah | Di mana |
|---|---|
| Nama SPPG, nama dapur, ID SPPG (plakat, judul, teks di bawah logo) | Sheet **Pengaturan**: `NAMA_SPPG`, `NAMA_DAPUR`, `ID_SPPG` |
| Nama & peran petugas di peta dan daftar | Sheet **Config**: kolom Nama & Peran (nama di peta otomatis ikut, maks. 2 kata) |
| Daftar tugas/laporan per petugas (kartu tugas) | Sheet **Config**: kolom Dokumen (pisahkan dengan "- ") |
| Ruangan, tembok, pintu, posisi orang, ukuran gedung | **3-EditorDenah.html** → 📋 Salin kode denah → tempel ke sel **A2** sheet **Denah** |
| Warna, perabot, jalan, taman, sekolah/posyandu, logo | Kode **Halaman.html** di Apps Script (perlu edit kode; setelah itu Deploy → versi baru) |

Catatan: halaman menampilkan **data contoh** ("Dapur Contoh") sampai dibuka lewat link web app Agen Rekap dan **kunci** dimasukkan. Setelah mengubah sheet, cukup muat ulang halaman; setelah mengubah kode, wajib **Deploy → Kelola deployment → Versi baru**.

## C. Asisten WA (±20 menit)

1. Buat Google Sheet baru, misalnya **Asisten WA SPPG [nama dapur]**. Lalu buka **Ekstensi → Apps Script** dan tempel `4-AsistenWA.gs`.
2. Jalankan **setup** dan setujui izin.
3. Isi sheet **Pengaturan**: `NAMA_BOT`, `NAMA_SPPG`, `NAMA_DAPUR`, `NOMOR_KEPALA`, `EMAIL_KEPALA`, dan `ARSIP_FOLDER_ID`.
4. Kunci API (token Fonnte, kunci Gemini/DeepSeek) disimpan di **Setelan proyek → Properti skrip**. Isi sendiri, jangan ditulis di sheet atau chat.
5. Isi sheet **Kontak**, **Pengetahuan** (jam distribusi, hari layanan, prosedur keluhan), dan **Template**.
6. Sambungkan ke Agen Rekap: isi `AGEN_REKAP_URL` (link web app Agen Rekap) di sheet Pengaturan, lalu tambahkan Properti skrip `AGEN_REKAP_KUNCI` dengan kunci halaman Agen Rekap.
7. **Deploy → Aplikasi web** (Saya, Siapa saja). Tempel link-nya di Fonnte → Device → **Webhook**.
8. Jalankan **pasangJadwal**.

### Perintah Kepala SPPG lewat WA
- `umumkan semua: <pesan>` → ke semua petugas di Config Agen Rekap
- `umumkan ke Chef, Ahli Gizi: <pesan>` → hanya ke peran/nama tersebut (wajib pakai titik dua)
- Setiap pengumuman ditampilkan dulu; balas `kirim` untuk mengirim atau `batal`
- `agen stop` / `agen mulai` / `agen status` → saklar pesan otomatis Agen Rekap (juga bisa lewat baris OTOMATIS di sheet Pengaturan)
- `rekap`, `rekap kemarin`, `rekap 30/11`, `rekap 30 November 2026` → ringkasan sudah/belum setor + link PDF

Jadwal otomatis Agen Rekap: **20.00** terima kasih untuk yang sudah setor dan pengingat untuk yang belum, **22.00** rekap dan pengingat batas waktu, **06.00** peringatan terakhir dengan tembusan ke Kepala SPPG/Mitra.

---

## Catatan keamanan
- Halaman animasi tidak menampilkan nomor WA atau email petugas. Tanpa kunci, halaman hanya menampilkan nama dapur.
- Bagikan kunci hanya ke orang yang berhak. Ganti kunci dengan `buatKunci` bila bocor.
- Logo BGN tetap terpasang di halaman. Identitas lain sepenuhnya mengikuti sheet Pengaturan.


## Rekap sekarang (tanpa menunggu jam 22.00)
- **Telegram:** ketik `rekap sekarang` ke bot. Agen keliling, membuat PDF rekap, lalu mengirim ringkasan + link PDF ke Kepala SPPG (±1–2 menit).
- **Halaman animasi:** setelah link web app & kunci diisi, muncul tombol **📨 Rekap sekarang**. Robot berkeliling selama proses; setelah selesai, muncul pesan dan laporan terkirim ke Telegram Kepala SPPG.
- Rekap manual hanya dikirim ke Kepala SPPG dan tidak mengirim pengingat ke petugas. Rekap utama jam 22.00 tetap berjalan normal.
