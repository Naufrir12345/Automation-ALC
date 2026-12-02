# ==================================================================
#  KONFIGURASI  -  Automation ALC System v1.0.2
#  Ubah nilai di file ini saja. Script di folder engine/ tidak perlu disentuh.
# ==================================================================
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def _load_env(path):
    """Muat pasangan KEY=VALUE dari file .env lokal (tanpa dependensi eksternal)."""
    if not os.path.isfile(path):
        return
    with open(path, "r", encoding="utf-8") as fh:
        for raw in fh:
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            key = key.strip()
            val = val.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = val


_load_env(os.path.join(BASE_DIR, ".env"))


def _env_bool(key, default=False):
    val = os.environ.get(key, "").strip().lower()
    if not val:
        return default
    return val in ("1", "true", "yes", "on")


# ------------------------------------------------------------------ ALC
# Isi nilai sensitif di file ".env" (lihat .env.example), jangan hardcode di repo.
ALC_BASE_URL = os.environ.get("ALC_BASE_URL", "")
ALC_EMAIL = os.environ.get("ALC_EMAIL", "")
ALC_PASSWORD = os.environ.get("ALC_PASSWORD", "")  # kosong = diketik manual saat program jalan (disarankan)
IGNORE_HTTPS_ERRORS = _env_bool("IGNORE_HTTPS_ERRORS", False)  # False = verifikasi sertifikat TLS aktif (aman dari MitM)

# Prefix VIN dicoba berurutan. Model year 2027 = AVJ, 2026 = ATJ.
# Program otomatis mencoba prefix berikutnya kalau VIN tidak ditemukan.
VIN_PREFIXES = ["MGYDM2H7AVJ", "MGYDM2H7AVJ"]
SERIAL_START = 317           # default range (bisa diganti saat program bertanya / via --start --end)
SERIAL_END = 335
SERIAL_WIDTH = 6
VIN_LIST_FILE = "vin_list.txt"   # opsional: 1 VIN/serial per baris, dipakai dengan --vin-file

# ------------------------------------------------------------------ File hasil download
OUTPUT_DIR = "hasil_download"     # tiap hari dibuat subfolder tanggal, mis. hasil_download/2026-12-02
VIN_FILE_PATTERN = "vin {code}v1.xlsx"     # {code} = 3 digit terakhir VIN
PART_FILE_PATTERN = "part {code}v1.xlsx"
# File repair memakai nama asli dari website: history-repair_<VIN>_<tgl>.xlsx

# ------------------------------------------------------------------ Periode mingguan
# Sabtu/Minggu ikut periode mana? "previous" = minggu yang baru selesai, "next" = minggu depan
WEEKEND_RULE = "previous"
# Format nama folder baru kalau periode belum ada & sheet-nya juga belum ada.
# False -> "7-11 Des 2026", True -> "07-11 Des 2026". (Kalau sheet sudah ada, nama sheet yang dipakai.)
PERIOD_NAME_PAD = False

# ------------------------------------------------------------------ Google Drive
# "browser" = upload lewat drive.google.com (default)
# "local"   = salin ke folder Google Drive for Desktop (isi DRIVE_LOCAL_FOLDERS)
DRIVE_MODE = "browser"
DRIVE_FOLDER_URL = "https://drive.google.com/drive/folders/{id}"
# Folder "04. Migrate VIN Recap" -> Process / Part / Repair (isi di .env)
DRIVE_CATEGORY_FOLDER_IDS = {
    "Process": os.environ.get("DRIVE_FOLDER_ID_PROCESS", ""),
    "Part": os.environ.get("DRIVE_FOLDER_ID_PART", ""),
    "Repair": os.environ.get("DRIVE_FOLDER_ID_REPAIR", ""),
}
DRIVE_LOCAL_FOLDERS = {      # hanya untuk DRIVE_MODE = "local"
    "Process": r"G:\My Drive\04. Migrate VIN Recap\Process",
    "Part": r"G:\My Drive\04. Migrate VIN Recap\Part",
    "Repair": r"G:\My Drive\04. Migrate VIN Recap\Repair",
}
DRIVE_UPLOAD_BATCH = 50          # file per sekali pilih di dialog upload
DRIVE_UPLOAD_BASE_TIMEOUT = 60   # detik
DRIVE_UPLOAD_PER_FILE_SEC = 4    # tambahan waktu tunggu per file
# Upload hanya VIN yang file vin + part-nya lengkap (repair ikut kalau ada)
UPLOAD_ONLY_COMPLETE_VIN = True

# ------------------------------------------------------------------ Spreadsheet
SPREADSHEET_URL = os.environ.get("SPREADSHEET_URL", "")
SHEET_PREFIX = "Data Recap "
STRICT_PREVIEW_CHECK = True      # tolak ("Tidak") kalau jumlah file di pratinjau < yang di-upload
MAX_UPDATE_ROUNDS = 20           # batas klik "Update Sheet Aktif dari Drive"
SHEET_DIALOG_TIMEOUT = 480       # detik menunggu dialog per klik (skrip Google maks ~6 menit)
TIMEOUT_SHEET_LOAD = 90
TIMEOUT_CUSTOM_MENU = 90         # menunggu menu "ALC Recap" muncul
LOCAL_SYNC_WAIT_SEC = 60         # mode local: tunggu sinkronisasi Drive kalau pratinjau belum lengkap
LOCAL_SYNC_RETRIES = 3

# ------------------------------------------------------------------ Browser
BROWSER_CHANNEL = "msedge"       # Edge yang terpasang di laptop. Alternatif: "chrome" / None
BROWSER_PROFILE_DIR = "browser_profile"   # menyimpan login Google & ALC antar-run

# ------------------------------------------------------------------ Timeout & retry ALC (detik)
TIMEOUT_PAGE = 60
TIMEOUT_SEARCH = 60
TIMEOUT_DOWNLOAD = 120
TAB_SETTLE_SEC = 1.5
TIMEOUT_PART_BUTTON = 20
MAX_RETRY = 2
