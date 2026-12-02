AUTOMATION ALC SYSTEM  v1.0.6
=============================
Satu proses otomatis:
  ALC (download 3 file per VIN + rename)
    -> Google Drive "04. Migrate VIN Recap" (upload ke folder periode minggu berjalan)
    -> Spreadsheet ALC_Recap_VIN_2026_updated (ALC Recap > Update Sheet Aktif dari Drive)

------------------------------------------------------------
PERSIAPAN (sekali saja)
------------------------------------------------------------
1. Python 3.9+ sudah terpasang (centang "Add Python to PATH").
2. Ekstrak folder ini ke folder kerja Anda, lalu salin ".env.example" menjadi ".env" dan isi konfigurasi Anda.
3. Double-click  login.bat
   - Browser program terbuka dengan tab Drive, Spreadsheet, dan ALC.
   - Login akun Google yang punya akses folder & sheet.
   - Kembali ke jendela hitam, tekan ENTER. Login tersimpan untuk run berikutnya.
   Jika Google menolak login ("browser ini tidak aman"):
   - pakai  setup_login_google.bat  (Edge biasa), login, lalu TUTUP Edge dengan tombol X
     (jangan dimatikan paksa) dan tunggu ~10 detik.

------------------------------------------------------------
PEMAKAIAN RUTIN
------------------------------------------------------------
UJI DULU (disarankan untuk pertama kali):  cek_dulu_dryrun.bat
   Menjalankan download, mengecek folder periode & sheet, TANPA upload dan TANPA klik "Ya".

JALANKAN PENUH:  run.bat
   1. Isi serial VIN awal & akhir (Enter = pakai default di config.py)
   2. Konfirmasi periode yang ditampilkan (Y)
   3. Ketik password ALC
   4. Biarkan berjalan. Jangan menutup jendela browser program.
      Saat "Update Sheet Aktif dari Drive" berjalan lama, program MENUNGGU sampai selesai.

Perintah lain (di CMD, folder program):
   python automation_alc.py --start 317 --end 335
   python automation_alc.py --only upload        hanya upload hasil download hari ini
   python automation_alc.py --only sheet         hanya update spreadsheet
   python automation_alc.py --date 2026-12-07    paksa periode minggu tanggal tsb
   python automation_alc.py --vin-file failed_vins.txt

------------------------------------------------------------
ATURAN YANG DIPAKAI PROGRAM
------------------------------------------------------------
Periode   : minggu Senin-Jumat dari tanggal hari ini. Sabtu/Minggu ikut minggu yang baru
            selesai (ubah WEEKEND_RULE di config.py jika perlu).
            Nama periode dibaca dari TANGGAL, jadi "30-4 Des 2026", "09-13 Nov 2026",
            "28-02 Okt 2026", "14-18 Sept 2026" semuanya dikenali.
Sheet     : "Data Recap <periode>" yang mencakup minggu tsb. Nama folder Drive baru
            disamakan PERSIS dengan nama sheet. Jika sheet belum ada, program meminta Anda
            menjalankan ALC Recap > Siapkan Sheet Minggu Berikutnya dulu.
Folder    : vin *.xlsx -> Process/<periode>, part *.xlsx -> Part/<periode>,
            history-repair_*.xlsx -> Repair/<periode>. Folder periode dibuat otomatis jika belum ada.
Upload    : hanya VIN yang file vin + part lengkap. Upload ulang VIN yang sudah [LOADED] = normal
            (data diperbarui). Jika ada file bernama sama yang BELUM [LOADED], dipilih "Ganti".
VIN       : prefix dicoba berurutan (AVJ lalu ATJ, lihat VIN_PREFIXES).
Pratinjau : sebelum klik "Ya" dicek (1) nama sheet = sheet target, (2) jumlah file di "Sumber"
            >= jumlah yang di-upload run ini. Jika tidak cocok -> klik "Tidak", sheet tidak diubah.
Dialog    : "Semua file sudah dibaca - klik Update sekali lagi" -> Oke lalu menu diklik lagi,
            berulang sampai muncul "Pratinjau update" -> Ya -> "Update selesai" -> Oke.

------------------------------------------------------------
HASIL & LOG  (folder hasil_download\<tanggal>)
------------------------------------------------------------
  vin 317v1.xlsx, part 317v1.xlsx, history-repair_....xlsx
  ringkasan.txt     ringkasan run (download, upload, hasil sheet, isi pratinjau)
  log_proses.txt    log lengkap
  log_download.csv  status per VIN
  state.json        catatan upload (supaya run ulang tidak upload dobel)
  failed_vins.txt   VIN yang gagal
  _errors\          screenshot setiap langkah yang gagal

Program aman dijalankan ulang (Ctrl+C kapan saja): file & upload yang sudah berhasil dilewati.

------------------------------------------------------------
JIKA ADA MASALAH
------------------------------------------------------------
"Profil browser sedang dipakai"  -> tutup semua jendela Edge dari setup_login_google.bat,
                                    atau akhiri msedge.exe di Task Manager.
"GAGAL: ... Login ... Google"    -> jalankan login.bat lagi.
Langkah Drive/Sheet gagal        -> kirim screenshot di folder _errors + log_proses.txt.
Opsi lebih stabil untuk upload   -> pasang Google Drive for Desktop, lalu di config.py set
                                    DRIVE_MODE = "local" dan isi DRIVE_LOCAL_FOLDERS.
