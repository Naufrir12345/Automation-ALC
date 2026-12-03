"""
ALC Mazda - Bulk VIN Traceability Downloader
--------------------------------------------
Per VIN mengunduh 3 file Excel dari menu Analytics & Reports > VIN Traceability:
  1. Download > Export Excel                     -> rename "vin <kode>v1.xlsx"
  2. Tab Part Traceability > Export Excel         -> rename "part <kode>v1.xlsx"
  3. Tab History Repair > Export (Excel, Defect Item) -> nama asli

Fitur:
  - Login otomatis (dan login ulang kalau sesi habis di tengah jalan)
  - Resume: file yang sudah ada dilewati, jadi aman dijalankan ulang
  - Retry per VIN, screenshot saat gagal, log CSV, daftar VIN gagal

Contoh:
  python alc_downloader.py                       # pakai range di config.py
  python alc_downloader.py --start 20 --end 25   # uji coba 6 VIN dulu
  python alc_downloader.py --vin-file failed_vins.txt
  python alc_downloader.py --headless
"""
import argparse
import csv
import getpass
import os
import re
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

try:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
except ImportError:
    sys.exit("Playwright belum terpasang. Jalankan: python -m pip install playwright")

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))
import config as C  # noqa: E402
from engine.common import (validate_https_url, same_origin, sanitize_token, safe_filename,  # noqa: E402
                           safe_resolve_under, verify_xlsx_bytes, sanitize_csv_cell,
                           CHECK_VISIBILITY_POLYFILL, disable_console_quick_edit)

_BASE_RAW = getattr(C, "ALC_BASE_URL", None) or getattr(C, "BASE_URL", "")
_EMAIL = getattr(C, "ALC_EMAIL", None) or getattr(C, "EMAIL", "")
BASE = validate_https_url(_BASE_RAW, "ALC_BASE_URL").rstrip("/") if _BASE_RAW else ""
VIN_PAGE = f"{BASE}/app/analytics/vin-traceability"
LOGIN_PAGE = f"{BASE}/auth/login"
MS = 1000

RE_DOWNLOAD = re.compile(r"^\s*Download\s*$", re.I)
RE_EXPORT = re.compile(r"^\s*Export\s*$", re.I)
RE_LOGIN = re.compile(r"^\s*log\s*in\s*$", re.I)


# ------------------------------------------------------------------ util
def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def code_of(vin):
    return vin[-3:]


def vin_filename(vin):
    return C.VIN_FILE_PATTERN.format(code=code_of(vin), vin=vin)


def part_filename(vin):
    return C.PART_FILE_PATTERN.format(code=code_of(vin), vin=vin)


def repair_exists(out, vin):
    pat = getattr(C, "REPAIR_FILE_PATTERN", None)
    if pat:
        return (out / pat.format(code=code_of(vin), vin=vin)).exists()
    return any(out.glob(f"history-repair_{vin}_*.xlsx"))


def build_vin_list(args):
    vin_file = args.vin_file or (C.VIN_LIST_FILE if (HERE / C.VIN_LIST_FILE).exists()
                                 and args.start is None and args.end is None else None)
    if vin_file:
        p = safe_resolve_under(HERE, vin_file, "--vin-file")
        vins = [sanitize_token(ln, "VIN") for ln in p.read_text(encoding="utf-8").splitlines() if ln.strip()]
        log(f"Daftar VIN dari {p.name}: {len(vins)} VIN")
        return vins
    start = args.start if args.start is not None else C.SERIAL_START
    end = args.end if args.end is not None else C.SERIAL_END
    prefix = getattr(C, "VIN_PREFIX", None) or (C.VIN_PREFIXES[0] if getattr(C, "VIN_PREFIXES", None) else "")
    prefix = sanitize_token(prefix, "VIN_PREFIX")
    vins = [f"{prefix}{n:0{C.SERIAL_WIDTH}d}" for n in range(start, end + 1)]
    log(f"Range VIN {vins[0]} s/d {vins[-1]}: {len(vins)} VIN")
    return vins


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


def settle(page, sec=None):
    try:
        page.wait_for_load_state("networkidle", timeout=5 * MS)
    except PWTimeout:
        pass
    time.sleep(C.TAB_SETTLE_SEC if sec is None else sec)


def close_overlays(page):
    try:
        page.keyboard.press("Escape")
        time.sleep(0.2)
    except Exception:
        pass


# ------------------------------------------------------------------ login
def get_password():
    pwd = getattr(C, "ALC_PASSWORD", None) or getattr(C, "PASSWORD", "") or os.environ.get("ALC_PASSWORD", "")
    if not pwd:
        pwd = getpass.getpass(f"Password ALC untuk {_EMAIL}: ")
    return pwd


def is_login_page(page):
    """Halaman login terdeteksi dari URL ATAU dari adanya kolom password di layar."""
    if "/auth/login" in page.url:
        return True
    try:
        return page.locator('input[type="password"]').first.is_visible()
    except Exception:
        return False


def login(page, password):
    log("Login ke ALC...")
    if not is_login_page(page):
        page.goto(LOGIN_PAGE, wait_until="domcontentloaded")
    if not same_origin(page.url, BASE):
        raise RuntimeError(f"Redirect mencurigakan saat login ALC: {page.url[:120]}")
    if not _EMAIL:
        raise RuntimeError("ALC_EMAIL belum diisi (periksa file .env / config.py).")
    pwd_box = page.locator('input[type="password"]').first
    pwd_box.wait_for(timeout=C.TIMEOUT_PAGE * MS)
    time.sleep(0.5)
    if not same_origin(page.url, BASE):
        raise RuntimeError(f"Origin berubah sebelum input kredensial ALC: {page.url[:120]}")
    email_box = first_present(
        page.get_by_label(re.compile("email", re.I)),
        page.locator('input[type="email"]'),
        page.locator('input[name*="mail" i]'),
        page.get_by_placeholder(re.compile("mail", re.I)),
        page.locator('input:not([type="password"]):not([type="hidden"])'),
    )
    if email_box is None:
        raise RuntimeError("Kolom email ALC tidak ditemukan di halaman login.")
    email_box.fill(_EMAIL)
    pwd_box.fill(password)
    page.get_by_role("button", name=RE_LOGIN).first.click()
    try:
        page.wait_for_url(lambda u: "/auth/login" not in u, timeout=C.TIMEOUT_PAGE * MS)
    except PWTimeout:
        raise RuntimeError("Login gagal - cek email/password atau koneksi jaringan.")
    log("Login berhasil.")


def wait_page_ready(page, target, timeout):
    """Tunggu sampai `target` muncul ATAU halaman login muncul.
    Setelah itu beri jeda singkat, karena website bisa redirect ke login
    beberapa saat setelah halaman awal tampil."""
    pwd = page.locator('input[type="password"]')
    try:
        target.or_(pwd).first.wait_for(timeout=timeout)
    except PWTimeout:
        pass
    time.sleep(1.0)


def ensure_logged_in(page, password):
    """Buka halaman VIN Traceability; login kalau diminta. Dipakai sekali di awal."""
    for _ in range(3):
        page.goto(VIN_PAGE, wait_until="domcontentloaded")
        wait_page_ready(page, page.get_by_placeholder("Input VIN"), C.TIMEOUT_PAGE * MS)
        if is_login_page(page):
            login(page, password)
            continue
        if page.get_by_placeholder("Input VIN").count() > 0:
            return
    raise RuntimeError("Tidak bisa masuk ke halaman VIN Traceability setelah login.")


# ------------------------------------------------------------------ steps
def open_vin(page, vin, password):
    """Buka halaman VIN Traceability dan pastikan data VIN tampil."""
    vin = sanitize_token(vin, "VIN")
    url = f"{VIN_PAGE}?vin={vin}"
    info = page.get_by_text("Vehicle Information", exact=True)
    not_found = page.get_by_text(re.compile(r"^\s*VIN\s+not\s+found\s*$", re.I)).first
    ready_target = info.or_(not_found)
    for _ in range(3):
        page.goto(url, wait_until="domcontentloaded")
        wait_page_ready(page, ready_target, 10 * MS)
        if is_login_page(page):
            login(page, password)
            continue
        if not info.is_visible() and not_found.is_visible():
            raise LookupError("VIN tidak ditemukan (VIN not found)")
        if not info.is_visible():
            # Fallback: isi kolom pencarian VIN lalu klik Search (seperti manual).
            # Hanya kolom berplaceholder "Input VIN" - tidak pernah kolom lain.
            box = page.get_by_placeholder("Input VIN")
            if box.count() == 0:
                raise RuntimeError("Kolom pencarian VIN tidak ditemukan")
            box.first.fill(vin)
            page.get_by_role("button", name="Search", exact=True).first.click()
            wait_page_ready(page, ready_target, C.TIMEOUT_SEARCH * MS)
            if is_login_page(page):
                login(page, password)
                continue
            if not info.is_visible():
                raise LookupError("VIN tidak ditemukan / data tidak muncul")
        settle(page)
        return
    raise RuntimeError("Sesi selalu kembali ke halaman login")


def grab(page, click_fn, out, final_name=None):
    """Klik sesuatu yang memicu download, simpan, lalu rename."""
    with page.expect_download(timeout=C.TIMEOUT_DOWNLOAD * MS) as info:
        click_fn()
    dl = info.value
    err = dl.failure()
    if err:
        raise RuntimeError(f"Download gagal: {err}")
    suggested = safe_filename(dl.suggested_filename, allowed_exts=(".xlsx",))
    name = safe_filename(final_name, allowed_exts=(".xlsx",)) if final_name else suggested
    dest = safe_resolve_under(out, name, "file download")
    tmp = safe_resolve_under(out, name + ".tmp", "file download")
    dl.save_as(str(tmp))
    try:
        verify_xlsx_bytes(tmp)
    except Exception:
        tmp.unlink(missing_ok=True)
        raise
    tmp.replace(dest)
    return name


def dl_vin_process(page, vin, out):
    close_overlays(page)
    page.get_by_role("button", name=RE_DOWNLOAD).first.click()
    item = visible(page.get_by_text("Export Excel", exact=True)).first
    item.wait_for(timeout=10 * MS)
    return grab(page, item.click, out, vin_filename(vin))


def click_tab(page, name):
    close_overlays(page)
    tab = first_present(
        page.get_by_role("tab", name=name, exact=True),
        page.get_by_role("button", name=name, exact=True),
        page.get_by_text(name, exact=True),
    )
    if tab is None:
        raise RuntimeError(f"Tab '{name}' tidak ditemukan")
    tab.click()
    settle(page)


def dl_part(page, vin, out):
    click_tab(page, "Part Traceability")
    # Tunggu tombol muncul (tab ini kadang lambat dimuat server)
    btn = visible(page.get_by_role("button", name="Export Excel", exact=True)
                  .or_(page.get_by_text("Export Excel", exact=True))).first
    try:
        btn.wait_for(timeout=C.TIMEOUT_PART_BUTTON * MS)
    except PWTimeout:
        raise RuntimeError("Tombol Export Excel di tab Part Traceability tidak muncul "
                           f"dalam {C.TIMEOUT_PART_BUTTON} detik")
    return grab(page, btn.click, out, part_filename(vin))


TRIGGER_XPATH = ("[self::select or @role='combobox' or @aria-haspopup='listbox' "
                 "or @aria-haspopup='true' or self::button or self::input]")


def find_trigger(popover, label, index):
    """Cari tombol dropdown berdasarkan label-nya ('Format' / 'Category')."""
    xp = (f"xpath=.//*[normalize-space(text())='{label}' or "
          f"(starts-with(normalize-space(.),'{label}') and string-length(normalize-space(.)) <= {len(label) + 2})]"
          f"/following::*{TRIGGER_XPATH}[1]")
    cand = popover.locator(xp)
    if cand.count() > 0:
        return cand.first
    combos = popover.get_by_role("combobox")      # cadangan: urutan dropdown
    if combos.count() > index:
        return combos.nth(index)
    return None


def trigger_text(el):
    try:
        if el.evaluate("e => e.tagName") == "SELECT":
            return el.evaluate("e => e.options[e.selectedIndex] ? e.options[e.selectedIndex].text : ''")
        if el.evaluate("e => e.tagName") == "INPUT":
            return el.input_value()
        return el.inner_text()
    except Exception:
        return ""


def dump_debug(page, popover, name):
    try:
        out = HERE / C.OUTPUT_DIR / "_errors"
        out.mkdir(parents=True, exist_ok=True)
        (out / f"{name}.html").write_text(popover.evaluate("e => e.outerHTML"), encoding="utf-8")
        page.screenshot(path=str(out / f"{name}.png"))
    except Exception:
        pass


def ensure_select(page, popover, label, index, value):
    """Pastikan dropdown `label` bernilai `value`. Kalau tidak bisa dipastikan -> error,
    supaya tidak pernah download dengan format/kategori yang salah."""
    el = find_trigger(popover, label, index)
    if el is None:
        dump_debug(page, popover, f"dropdown_{label}")
        raise RuntimeError(f"Dropdown '{label}' tidak ditemukan")
    if value.lower() in trigger_text(el).lower():
        return
    if el.evaluate("e => e.tagName") == "SELECT":
        el.select_option(label=value)
    else:
        el.click()
        time.sleep(0.4)
        opt = first_present(
            visible(page.get_by_role("option", name=value, exact=True)),
            visible(page.locator("[role=listbox], [role=menu], [cmdk-list], .ant-select-dropdown, ul")
                    .get_by_text(value, exact=True)),
        )
        if opt is not None:
            opt.last.click()
        else:  # cadangan: ketik lalu Enter (berlaku di banyak jenis dropdown)
            page.keyboard.type(value)
            page.keyboard.press("Enter")
        time.sleep(0.4)
    if value.lower() not in trigger_text(el).lower():
        dump_debug(page, popover, f"dropdown_{label}")
        raise RuntimeError(f"Gagal memilih '{value}' di dropdown '{label}' "
                           f"(terbaca: '{trigger_text(el).strip()}')")


def dl_repair(page, vin, out):
    click_tab(page, "History Repair")
    export_btn = visible(page.get_by_role("button", name=RE_EXPORT)).first
    export_btn.wait_for(timeout=10 * MS)
    export_btn.click()
    # Kontainer popover = div terdalam yang memuat Format, Category, dan tombol Download
    popover = (page.locator("div")
               .filter(has_text="Format")
               .filter(has_text="Category")
               .filter(has=page.get_by_role("button", name=RE_DOWNLOAD))
               .last)
    popover.wait_for(timeout=10 * MS)
    ensure_select(page, popover, "Format", 0, "Excel")
    ensure_select(page, popover, "Category", 1, "Defect Item")
    dl_btn = popover.get_by_role("button", name=RE_DOWNLOAD).last
    pat = getattr(C, "REPAIR_FILE_PATTERN", None)
    final = pat.format(code=code_of(vin), vin=vin) if pat else None
    return grab(page, dl_btn.click, out, final)


# ------------------------------------------------------------------ main
def process_vin(page, vin, out, password):
    need_vin = not (out / vin_filename(vin)).exists()
    need_part = not (out / part_filename(vin)).exists()
    need_rep = not repair_exists(out, vin)
    if not (need_vin or need_part or need_rep):
        return "SKIP", "sudah lengkap"

    open_vin(page, vin, password)
    steps = []
    if need_vin:
        steps.append(("vin", dl_vin_process))
    if need_part:
        steps.append(("part", dl_part))
    if need_rep:
        steps.append(("repair", dl_repair))

    # Tiap langkah berdiri sendiri: gagal di satu file tidak menghentikan file lain.
    got, errs = [], []
    for name, fn in steps:
        try:
            got.append(fn(page, vin, out))
        except Exception as e:
            errs.append(f"{name}: {str(e).splitlines()[0][:150]}")
            try:
                page.screenshot(path=str(out / "_errors" / f"{vin}_{name}.png"), full_page=True)
            except Exception:
                pass
            close_overlays(page)
    if errs:
        # Retry di main() hanya akan mengulang file yang belum ada
        raise RuntimeError(f"berhasil [{' | '.join(got) or '-'}] gagal [{'; '.join(errs)}]")
    return "OK", " | ".join(got)


def main():
    disable_console_quick_edit()
    ap = argparse.ArgumentParser(description="ALC Mazda bulk VIN traceability downloader")
    ap.add_argument("--start", type=int, help="serial awal (override config)")
    ap.add_argument("--end", type=int, help="serial akhir (override config)")
    ap.add_argument("--vin-file", help="file berisi daftar VIN, 1 per baris")
    ap.add_argument("--headless", action="store_true", help="jalankan tanpa jendela browser")
    ap.add_argument("--slowmo", type=int, default=0, help="perlambat tiap aksi (ms), untuk debug")
    args = ap.parse_args()

    vins = build_vin_list(args)
    out = HERE / C.OUTPUT_DIR
    err_dir = out / "_errors"
    out.mkdir(parents=True, exist_ok=True)
    err_dir.mkdir(exist_ok=True)
    log_path = out / "log_download.csv"
    new_log = not log_path.exists()
    password = get_password()

    stats = {"OK": 0, "SKIP": 0, "FAIL": 0}
    failed = []
    t0 = time.time()

    with sync_playwright() as p, open(log_path, "a", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        if new_log:
            writer.writerow(["waktu", "vin", "status", "keterangan"])

        launch = dict(headless=args.headless or getattr(C, "HEADLESS", False), slow_mo=args.slowmo)
        try:
            browser = p.chromium.launch(channel=C.BROWSER_CHANNEL, **launch) if C.BROWSER_CHANNEL \
                else p.chromium.launch(**launch)
        except Exception as e:
            log(f"Gagal membuka {C.BROWSER_CHANNEL}: {e}\nMencoba Chromium bawaan Playwright...")
            browser = p.chromium.launch(**launch)
        ctx = browser.new_context(accept_downloads=True,
                                  ignore_https_errors=bool(getattr(C, "IGNORE_HTTPS_ERRORS", False)),
                                  viewport={"width": 1440, "height": 900})
        ctx.add_init_script(CHECK_VISIBILITY_POLYFILL)
        ctx.set_default_timeout(C.TIMEOUT_PAGE * MS)
        page = ctx.new_page()

        ensure_logged_in(page, password)  # login sekali di awal

        for i, vin in enumerate(vins, 1):
            status, note = "FAIL", ""
            for attempt in range(1, C.MAX_RETRY + 2):
                try:
                    status, note = process_vin(page, vin, out, password)
                    break
                except Exception as e:
                    note = f"{type(e).__name__}: {str(e).splitlines()[0][:200]}"
                    try:
                        page.screenshot(path=str(err_dir / f"{vin}_try{attempt}.png"), full_page=True)
                    except Exception:
                        pass
                    if attempt <= C.MAX_RETRY:
                        log(f"   ! {vin} gagal (percobaan {attempt}): {note} -> ulangi")
                        time.sleep(2)
                    else:
                        status = "FAIL"
                        if "--debug" in sys.argv:
                            traceback.print_exc()
            stats[status] += 1
            if status == "FAIL":
                failed.append(vin)
            writer.writerow([datetime.now().isoformat(timespec="seconds"),
                             sanitize_csv_cell(vin), sanitize_csv_cell(status), sanitize_csv_cell(note)])
            fh.flush()

            elapsed = time.time() - t0
            done = stats["OK"] + stats["FAIL"]
            eta = ""
            if done:
                eta = f" | ETA ~{(elapsed / i) * (len(vins) - i) / 60:.0f} mnt"
            log(f"[{i}/{len(vins)}] {vin} {status} - {note}{eta}")

        browser.close()

    if failed:
        (HERE / "failed_vins.txt").write_text("\n".join(failed) + "\n", encoding="utf-8")
    mins = (time.time() - t0) / 60
    log("=" * 60)
    log(f"Selesai dalam {mins:.1f} menit | OK {stats['OK']} | SKIP {stats['SKIP']} | GAGAL {stats['FAIL']}")
    log(f"File ada di: {out}")
    if failed:
        log("VIN gagal disimpan di failed_vins.txt. Ulangi dengan:")
        log("   python alc_downloader.py --vin-file failed_vins.txt")


if __name__ == "__main__":
    main()
