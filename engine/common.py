"""Utilitas bersama: logging, helper locator, peluncuran browser, jeda manual, validasi keamanan."""
import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

from playwright.sync_api import TimeoutError as PWTimeout  # noqa: F401

MS = 1000
_LOG_FILE = None
_STATUS_LEN = 0
_SPINNER = "|/-\\"
_RE_TOKEN = re.compile(r"^[A-Za-z0-9_-]+$")
_RE_INVALID_WIN = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def validate_https_url(url, label="URL", allowed_hosts=None):
    """Pastikan URL valid, memakai HTTPS, tanpa kredensial tertanam, dan host sesuai."""
    if not url or not isinstance(url, str):
        raise RuntimeError(f"{label} belum diisi (periksa file .env / config.py).")
    u = url.strip()
    if any(ch.isspace() or ord(ch) < 32 for ch in u):
        raise RuntimeError(f"{label} mengandung karakter tidak valid.")
    p = urlparse(u)
    if p.scheme.lower() != "https" or not p.netloc:
        raise RuntimeError(f"{label} harus memakai protokol https:// yang valid.")
    if p.username or p.password:
        raise RuntimeError(f"{label} tidak boleh menyertakan username/password di dalam URL.")
    host = (p.hostname or "").lower()
    if allowed_hosts and host not in {h.lower() for h in allowed_hosts}:
        raise RuntimeError(f"{label} mengarah ke host tidak dikenal: {host}")
    return u


def same_origin(url_a, url_b):
    """True jika dua URL berada pada scheme + host:port yang sama."""
    pa, pb = urlparse(url_a or ""), urlparse(url_b or "")
    return bool(pa.scheme and pa.netloc and pa.scheme.lower() == pb.scheme.lower()
                and pa.netloc.lower() == pb.netloc.lower())


def sanitize_token(token, label="Token"):
    """Pastikan VIN/serial hanya berisi karakter alfanumerik aman (cegah URL/path/glob injection)."""
    t = (token or "").strip()
    if not t or not _RE_TOKEN.match(t):
        raise ValueError(f"{label} tidak valid (karakter terlarang): {token!r}")
    return t


def safe_filename(name, allowed_exts=(".xlsx",)):
    """Pastikan nama file murni (tanpa path separator, traversal, atau karakter berbahaya)."""
    if not name or not isinstance(name, str):
        raise RuntimeError("Nama file kosong.")
    base = name.strip()
    if "/" in base or "\\" in base or ".." in base or base in (".", "..") or _RE_INVALID_WIN.search(base):
        raise RuntimeError(f"Nama file tidak aman: {name!r}")
    if allowed_exts and not base.lower().endswith(tuple(e.lower() for e in allowed_exts)):
        raise RuntimeError(f"Ekstensi file tidak diizinkan: {base!r}")
    return base


def safe_resolve_under(base_dir, target, label="path"):
    """Resolve path dan pastikan tetap berada di dalam base_dir."""
    base = Path(base_dir).resolve()
    p = Path(target)
    resolved = (base / p).resolve() if not p.is_absolute() else p.resolve()
    if not resolved.is_relative_to(base):
        raise RuntimeError(f"{label} berada di luar folder program yang diizinkan: {target}")
    return resolved


def verify_xlsx_bytes(file_path):
    """Pastikan file Excel benar-benar berformat ZIP/OOXML (.xlsx), bukan HTML/skrip palsu."""
    with open(file_path, "rb") as fh:
        magic = fh.read(4)
    if magic not in (b"PK\x03\x04", b"PK\x05\x06"):
        raise RuntimeError(f"Isi file {Path(file_path).name} bukan arsip .xlsx yang valid.")


def sanitize_csv_cell(value):
    """Cegah CSV/Formula Injection saat file log dibuka di Excel."""
    s = str(value) if value is not None else ""
    if s and s[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + s
    return s


def set_log_file(path):
    global _LOG_FILE
    _LOG_FILE = Path(path) if path is not None else None


def get_log_file():
    return _LOG_FILE


def format_bar(done, total, width=20):
    """Render progress bar ASCII: [##########----------]  50% (10/20)."""
    if total <= 0:
        return f"[{'-' * width}]   0% (0/0)"
    done_clamped = max(0, min(done, total))
    filled = int(round((done_clamped / total) * width))
    pct = int((done_clamped / total) * 100)
    return f"[{'#' * filled}{'-' * (width - filled)}] {pct:3d}% ({done_clamped}/{total})"


def spinner_char(step):
    return _SPINNER[int(step) % len(_SPINNER)]


def clear_status_line():
    """Bersihkan status baris tunggal (\r) sebelum mencetak log permanen."""
    global _STATUS_LEN
    if _STATUS_LEN > 0 and sys.stdout.isatty():
        sys.stdout.write("\r" + (" " * _STATUS_LEN) + "\r")
        sys.stdout.flush()
    _STATUS_LEN = 0


def status_line(msg):
    """Tampilkan status bergerak di tempat (console TTY saja, tidak mengotori log file)."""
    global _STATUS_LEN
    if not sys.stdout.isatty():
        return
    cols = max(40, shutil.get_terminal_size((80, 24)).columns - 1)
    txt = f"[{datetime.now():%H:%M:%S}] {msg}"
    if len(txt) > cols:
        txt = txt[:max(10, cols - 3)] + "..."
    pad = max(0, min(_STATUS_LEN, cols) - len(txt))
    sys.stdout.write("\r" + txt + (" " * pad))
    sys.stdout.flush()
    _STATUS_LEN = len(txt)


def log(msg, level=""):
    clear_status_line()
    line = f"[{datetime.now():%H:%M:%S}] {level}{msg}"
    print(line, flush=True)
    if _LOG_FILE:
        try:
            with open(_LOG_FILE, "a", encoding="utf-8") as fh:
                fh.write(line + "\n")
        except Exception:
            pass


def header(title):
    log("=" * 64)
    log(title)
    log("=" * 64)


def first_present(*locators):
    for loc in locators:
        try:
            if loc.count() > 0:
                return loc.first
        except Exception:
            pass
    return None


def visible(locator):
    return locator.locator("visible=true")


def rx(*words):
    """Regex label tombol multi-bahasa, cocok persis (abaikan spasi/kapital)."""
    return re.compile(r"^\s*(" + "|".join(re.escape(w) for w in words) + r")\s*$", re.I)


def pause_for_user(message, interactive=True):
    """Hentikan sementara supaya user menyelesaikan langkah manual di browser."""
    log("-" * 64)
    log(f"PERLU TINDAKAN ANDA: {message}")
    if not interactive:
        raise RuntimeError(f"Butuh tindakan manual (mode tanpa interaksi): {message}")
    try:
        input(">>> Setelah selesai di browser, tekan ENTER untuk melanjutkan... ")
    except EOFError:
        raise RuntimeError(f"Butuh tindakan manual: {message}")


def ask_yes(question, default=True, interactive=True):
    if not interactive:
        return default
    suffix = " [Y/n] " if default else " [y/N] "
    try:
        ans = input(question + suffix).strip().lower()
    except EOFError:
        return default
    if not ans:
        return default
    return ans in ("y", "ya", "yes")


def safe_screenshot(page, path):
    try:
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        page.screenshot(path=str(path), full_page=False)
    except Exception:
        pass


def _clear_history(profile):
    """Hapus riwayat browsing/download profil (BUKAN cookie/login).
    Temuan uji: riwayat download yang menumpuk di profil yang dipakai ulang membuat
    browser crash saat download berikutnya. Cookie (login Google/ALC) ada di file lain."""
    for sub in ("Default", "Profile 1"):
        for fn in ("History", "History-journal"):
            f = profile / sub / fn
            try:
                if f.exists():
                    f.unlink()
            except Exception:
                pass


CHECK_VISIBILITY_POLYFILL = """
if (typeof Element !== 'undefined' && !Element.prototype.checkVisibility) {
  Element.prototype.checkVisibility = function(opts) {
    if (!this.isConnected) return false;
    const style = window.getComputedStyle(this);
    if (!style || style.display === 'none' || style.visibility === 'hidden' || style.visibility === 'collapse') return false;
    if (opts && opts.checkOpacity && parseFloat(style.opacity) === 0) return false;
    return !!(this.offsetWidth || this.offsetHeight || this.getClientRects().length);
  };
}
"""


def prevent_sleep(active=True):
    """Cegah Windows NUC masuk mode Sleep saat daemon berjalan (tanpa mematikan layar)."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        es_continuous = 0x80000000
        es_system_required = 0x00000001
        flags = (es_continuous | es_system_required) if active else es_continuous
        ctypes.windll.kernel32.SetThreadExecutionState(flags)
    except Exception:
        pass


def disable_console_quick_edit():
    """Matikan QuickEdit Mode di Windows CMD agar klik mouse tidak membekukan program ('Select')."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        k32 = ctypes.windll.kernel32
        handle = k32.GetStdHandle(-10)  # STD_INPUT_HANDLE
        mode = ctypes.c_uint32()
        if k32.GetConsoleMode(handle, ctypes.byref(mode)):
            new_mode = (mode.value & ~0x0040) | 0x0080  # -ENABLE_QUICK_EDIT_MODE +ENABLE_EXTENDED_FLAGS
            k32.SetConsoleMode(handle, new_mode)
    except Exception:
        pass


def launch_browser(p, cfg, headless=False, slowmo=0):
    """Satu browser dengan profil tersimpan (login Google & ALC diingat antar-run)."""
    profile = Path(cfg.BROWSER_PROFILE_DIR)
    if not profile.is_absolute():
        profile = Path(cfg.BASE_DIR) / profile
    profile.mkdir(parents=True, exist_ok=True)
    _clear_history(profile)
    ignore_https = bool(getattr(cfg, "IGNORE_HTTPS_ERRORS", False))
    if ignore_https:
        log("PERINGATAN KEAMANAN: verifikasi sertifikat HTTPS dinonaktifkan (IGNORE_HTTPS_ERRORS=1).", "[!] ")
    kw = dict(
        headless=headless,
        slow_mo=slowmo,
        accept_downloads=True,
        ignore_https_errors=ignore_https,
        viewport={"width": 1440, "height": 900},
        args=["--disable-blink-features=AutomationControlled"],
        # CATATAN: jangan pakai ignore_default_args=["--enable-automation"] -> terbukti membuat
        # download gagal ("Target closed") saat profil dipakai ulang di run kedua (temuan uji iterasi 3).
    )
    try:
        if cfg.BROWSER_CHANNEL:
            ctx = p.chromium.launch_persistent_context(str(profile), channel=cfg.BROWSER_CHANNEL, **kw)
        else:
            ctx = p.chromium.launch_persistent_context(str(profile), **kw)
    except Exception as e:
        msg = str(e)
        low = msg.lower()
        if "processsingleton" in low or "user data directory is already in use" in low or "singletonlock" in low:
            sys.exit("Profil browser sedang dipakai jendela Edge lain (misalnya dari setup_login_google.bat).\n"
                     "Tutup jendela Edge tersebut lalu jalankan ulang.")
        log(f"Gagal membuka {cfg.BROWSER_CHANNEL}: {msg.splitlines()[0]} -> coba Chromium bawaan")
        ctx = p.chromium.launch_persistent_context(str(profile), **kw)
    ctx.add_init_script(CHECK_VISIBILITY_POLYFILL)
    return ctx


class BrowserSession:
    """Pegangan browser yang bisa pulih: kalau tab/browser tertutup atau crash, dibuka ulang otomatis."""

    def __init__(self, p, cfg, headless=False, slowmo=0):
        self.p, self.cfg, self.headless, self.slowmo = p, cfg, headless, slowmo
        self.ctx = None
        self._page = None
        self.restarts = 0
        self.start()

    def start(self):
        ctx = launch_browser(self.p, self.cfg, self.headless, self.slowmo)
        ctx.set_default_timeout(self.cfg.TIMEOUT_PAGE * MS)
        self.ctx = ctx
        self._page = ctx.pages[0] if ctx.pages else ctx.new_page()

    @property
    def page(self):
        if self._page is None or self._page.is_closed():
            try:
                if self.ctx is None:
                    self.start()
                else:
                    self._page = self.ctx.new_page()
            except Exception:
                self.restart()
        assert self._page is not None
        return self._page

    def restart(self):
        self.restarts += 1
        log(f"   Browser tertutup/crash -> membuka ulang browser (ke-{self.restarts})")
        if self.ctx is not None:
            try:
                self.ctx.close()
            except Exception:
                pass
        time.sleep(2)
        self.start()

    def close(self):
        if self.ctx is not None:
            try:
                self.ctx.close()
            except Exception:
                pass


def is_closed_error(e):
    m = str(e).lower()
    return "has been closed" in m or "target closed" in m or "browser has disconnected" in m


_RE_SIGNIN = re.compile(r"^\s*(Sign in|Login|Log in|Masuk)\s*$", re.I)


def google_signed_out(page):
    """True kalau browser BELUM login Google. Folder/sheet yang dibagikan via link tetap bisa dibuka
    tanpa login (mode publik: ada tombol 'Sign in', 'Owner hidden'), tapi tidak bisa upload/menjalankan script."""
    try:
        if "accounts.google.com" in page.url:
            return True
        cand = page.locator('a[href*="accounts.google.com/ServiceLogin"], a[href*="accounts.google.com/signin"], '
                            'a[href*="accounts.google.com/v3/signin"], a[href*="ServiceLogin"]')
        if visible(cand).count() > 0:
            return True
        for role in ("link", "button"):
            if visible(page.get_by_role(role, name=_RE_SIGNIN)).count() > 0:
                return True
    except Exception:
        return False
    return False
