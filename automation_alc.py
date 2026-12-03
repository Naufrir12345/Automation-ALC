"""
Automation ALC System v1.1.0
============================
Satu proses:  ALC (download 3 file/VIN)  ->  Google Drive (upload ke folder periode)
              ->  Spreadsheet ALC_Recap_VIN (ALC Recap > Update Sheet Aktif dari Drive)

Contoh:
  python automation_alc.py --daemon                # mode NUC 24/7 (Senin-Jumat 07:30 & 16:30 WIB)
  python automation_alc.py --daemon --run-now      # langsung jalan 1x lalu lanjut jadwal 24/7
  python automation_alc.py --once                  # jalankan 1x (range otomatis dari Drive + replace)
  python automation_alc.py --start 317 --end 335   # jalankan 1x untuk range tertentu
  python automation_alc.py --dry-run               # cek periode/folder/sheet tanpa upload & tanpa klik Ya
  python automation_alc.py --only upload           # hanya upload hasil download terbaru hari ini
  python automation_alc.py --only sheet            # hanya update spreadsheet
  python automation_alc.py --resume --run-dir hasil_download/2026-12-02/0730
"""
import argparse
import csv
import getpass
import importlib.util
import json
import os
import sys
import time
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

try:
    from playwright.sync_api import sync_playwright
except ImportError:
    sys.exit("Playwright belum terpasang. Jalankan: python -m pip install playwright")

from engine import period as P  # noqa: E402
from engine.common import (log, header, ask_yes, set_log_file, get_log_file, pause_for_user,  # noqa: E402
                           BrowserSession, google_signed_out, validate_https_url, sanitize_token,
                           safe_resolve_under, format_bar, status_line, clear_status_line, spinner_char,
                           prevent_sleep, disable_console_quick_edit)
from engine.alc_download import AlcDownloader  # noqa: E402
from engine.drive_upload import make_drive, category_of, CATEGORIES  # noqa: E402
from engine.network import NetworkManager, is_network_error  # noqa: E402
from engine.sheet_update import SheetUpdater  # noqa: E402

APP = "Automation ALC System"
VERSION = "1.1.0"
DAY_NAMES_ID = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]


# ---------------------------------------------------------------- config & state
def load_config(path):
    cfg_path = safe_resolve_under(HERE, path, "--config")
    if cfg_path.suffix.lower() != ".py" or not cfg_path.is_file():
        raise RuntimeError(f"File konfigurasi tidak valid: {cfg_path}")
    spec = importlib.util.spec_from_file_location("aas_config", str(cfg_path))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Gagal memuat file konfigurasi: {cfg_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def validate_config(c, steps):
    """Pastikan konfigurasi sensitif sudah diisi di .env dan aman sebelum browser dibuka."""
    if steps.get("download"):
        validate_https_url(getattr(c, "ALC_BASE_URL", ""), "ALC_BASE_URL")
        if not getattr(c, "ALC_EMAIL", "").strip():
            raise RuntimeError("ALC_EMAIL belum diisi. Salin .env.example menjadi .env lalu isi ALC_EMAIL.")
    if steps.get("upload") and getattr(c, "DRIVE_MODE", "browser") == "browser":
        ids = getattr(c, "DRIVE_CATEGORY_FOLDER_IDS", {})
        for cat in CATEGORIES:
            sanitize_token(ids.get(cat, ""), f"DRIVE_FOLDER_ID_{cat.upper()}")
    if steps.get("sheet") or steps.get("upload"):
        validate_https_url(getattr(c, "SPREADSHEET_URL", ""), "SPREADSHEET_URL",
                           allowed_hosts={"docs.google.com"})


class State:
    """Catatan per run (run_dir/state.json) supaya aman dijalankan ulang tanpa upload dobel."""

    def __init__(self, path):
        self.path = Path(path)
        self.data = {"uploads": {}, "sheet_runs": []}
        if self.path.exists():
            try:
                self.data.update(json.loads(self.path.read_text(encoding="utf-8")))
            except Exception:
                pass

    def save(self):
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.data, indent=2, ensure_ascii=False), encoding="utf-8")
        tmp.replace(self.path)

    def uploaded(self, name, folder):
        u = self.data["uploads"].get(name)
        return bool(u and u.get("folder") == folder)

    def mark_uploaded(self, name, cat, folder):
        self.data["uploads"][name] = {"cat": cat, "folder": folder,
                                      "at": datetime.now().isoformat(timespec="seconds"), "loaded": False}

    def pending_counts(self, folder):
        c = Counter(u["cat"] for u in self.data["uploads"].values()
                    if not u.get("loaded") and u.get("folder") == folder)
        return {"process": c.get("Process", 0), "part": c.get("Part", 0), "repair": c.get("Repair", 0)}

    def mark_loaded(self, folder):
        for u in self.data["uploads"].values():
            if u.get("folder") == folder:
                u["loaded"] = True


# ---------------------------------------------------------------- input & jadwal
def parse_args():
    ap = argparse.ArgumentParser(description=f"{APP} v{VERSION}")
    ap.add_argument("--config", default=str(HERE / "config.py"))
    ap.add_argument("--daemon", action="store_true",
                    help="mode NUC 24/7: jalan otomatis sesuai jadwal Senin-Jumat (07:30 & 16:30 WIB)")
    ap.add_argument("--run-now", action="store_true",
                    help="bersama --daemon: jalankan 1 sesi sekarang sebelum menunggu jadwal berikutnya")
    ap.add_argument("--once", action="store_true", help="jalankan 1 sesi lalu selesai")
    ap.add_argument("--start", type=int, help="serial VIN awal, mis. 317")
    ap.add_argument("--end", type=int, help="serial VIN akhir, mis. 335")
    ap.add_argument("--vin-file", help="file daftar VIN/serial, 1 per baris")
    ap.add_argument("--date", help="tanggal acuan periode (YYYY-MM-DD), default hari ini")
    ap.add_argument("--run-dir", help="folder hasil download yang dipakai")
    ap.add_argument("--only", choices=["download", "upload", "sheet"], help="jalankan satu tahap saja")
    ap.add_argument("--skip-download", action="store_true")
    ap.add_argument("--skip-upload", action="store_true")
    ap.add_argument("--skip-sheet", action="store_true")
    ap.add_argument("--replace", dest="replace", action="store_true", default=None,
                    help="selalu download ulang & timpa file lama (default sesuai config.FORCE_REPLACE)")
    ap.add_argument("--resume", dest="replace", action="store_false",
                    help="lewati file/upload yang sudah ada di folder run saat ini")
    ap.add_argument("--dry-run", action="store_true", help="cek tanpa upload & tanpa klik 'Ya'")
    ap.add_argument("--yes", action="store_true", help="tanpa konfirmasi (tetap minta password kalau kosong)")
    ap.add_argument("--slowmo", type=int, default=0)
    ap.add_argument("--login", action="store_true",
                    help="mode setup: buka Drive, Spreadsheet & ALC di browser program untuk login sekali")
    return ap.parse_args()


def get_schedule_tz(tz_name):
    try:
        return ZoneInfo(tz_name)
    except ZoneInfoNotFoundError:
        return timezone(timedelta(hours=7), "WIB")


def parse_schedule_times(times):
    slots = []
    for raw in times:
        parts = str(raw).strip().split(":")
        if len(parts) != 2:
            raise ValueError(f"Format jam jadwal harus HH:MM, ditemukan: {raw!r}")
        hh, mm = int(parts[0]), int(parts[1])
        if not (0 <= hh <= 23 and 0 <= mm <= 59):
            raise ValueError(f"Jam jadwal di luar rentang 00:00-23:59: {raw!r}")
        slots.append((hh, mm, f"{hh:02d}:{mm:02d}"))
    slots.sort()
    return slots


def next_schedule_slot(now_dt, allowed_days, slots, grace_minutes=15, executed_keys=()):
    """Cari jadwal (slot_dt, (date_iso, label), is_due_now) terdekat dari now_dt."""
    allowed = set(int(d) for d in allowed_days)
    grace = timedelta(minutes=max(0, int(grace_minutes)))
    done = set(executed_keys)
    base_day = now_dt.date()
    for offset in range(15):
        day = base_day + timedelta(days=offset)
        if day.weekday() not in allowed:
            continue
        for hh, mm, label in slots:
            slot_dt = datetime(day.year, day.month, day.day, hh, mm, tzinfo=now_dt.tzinfo)
            key = (day.isoformat(), label)
            if key in done:
                continue
            if slot_dt <= now_dt <= slot_dt + grace:
                return slot_dt, key, True
            if slot_dt > now_dt:
                return slot_dt, key, False
    raise RuntimeError("Tidak ada jadwal valid dalam 14 hari ke depan (periksa SCHEDULE_DAYS/SCHEDULE_TIMES).")


def local_high_serial(output_root):
    """Baca serial sukses tertinggi dari log_download.csv lokal sebagai petunjuk ribuan (000xxx/001xxx)."""
    high = 0
    if not output_root.is_dir():
        return 0
    for csv_path in output_root.rglob("log_download.csv"):
        try:
            with open(csv_path, "r", encoding="utf-8", newline="") as fh:
                reader = csv.reader(fh)
                next(reader, None)
                for row in reader:
                    if len(row) >= 3 and row[2] in ("OK", "SKIP") and row[1].isdigit():
                        high = max(high, int(row[1]))
        except Exception:
            pass
    return high


def resolve_run_dir(args, c, ref_day, slot_tag=None, replace_mode=True, now_dt=None):
    """Tentukan folder hasil per sesi agar run pagi/sore terpisah rapi dan tidak saling menimpa log."""
    if args.run_dir:
        return safe_resolve_under(c.BASE_DIR, args.run_dir, "--run-dir")
    day_dir = safe_resolve_under(c.BASE_DIR, Path(c.OUTPUT_DIR) / ref_day.isoformat(), "OUTPUT_DIR")
    if slot_tag:
        return day_dir / slot_tag
    if not replace_mode or args.only in ("upload", "sheet") or args.skip_download:
        if day_dir.is_dir():
            subs = sorted((p for p in day_dir.iterdir() if p.is_dir() and p.name != "_errors"),
                          key=lambda p: p.stat().st_mtime, reverse=True)
            for sub in subs:
                if any(sub.glob("*.xlsx")) or (sub / "state.json").exists():
                    return sub
        return day_dir
    stamp = (now_dt or datetime.now()).strftime("run_%H%M%S")
    return day_dir / stamp


def to_serial(token, width):
    t = token.strip()
    digits = "".join(ch for ch in t[-width:] if ch.isdigit())
    if len(t) >= width and t[-width:].isdigit():
        return t[-width:]
    return digits.zfill(width) if digits else None


def build_serials(args, c, interactive):
    if args.vin_file:
        p = safe_resolve_under(HERE, args.vin_file, "--vin-file")
        if not p.is_file():
            raise RuntimeError(f"File daftar VIN tidak ditemukan: {p}")
        serials = [to_serial(ln, c.SERIAL_WIDTH) for ln in p.read_text(encoding="utf-8").splitlines() if ln.strip()]
        return [sanitize_token(s, "Serial VIN") for s in serials if s]
    start, end = args.start, args.end
    if (start is None or end is None) and interactive and not args.yes:
        try:
            s = input(f"Serial VIN awal  [{c.SERIAL_START}]: ").strip()
            e = input(f"Serial VIN akhir [{c.SERIAL_END}]: ").strip()
        except EOFError:
            s = e = ""
        start = int(s) if s else (start if start is not None else c.SERIAL_START)
        end = int(e) if e else (end if end is not None else c.SERIAL_END)
    start = c.SERIAL_START if start is None else start
    end = c.SERIAL_END if end is None else end
    if end < start:
        start, end = end, start
    return [f"{n:0{c.SERIAL_WIDTH}d}" for n in range(start, end + 1)]


def collect_upload_files(run_dir, serials, c):
    """Pilih file untuk di-upload, dikelompokkan per kategori. Kunci = 3 digit terakhir VIN."""
    groups = {k: [] for k in CATEGORIES}
    by_code = {}
    for p in sorted(run_dir.glob("*.xlsx")):
        cat = category_of(p.name)
        if not cat:
            continue
        if cat == "Repair":
            vin = p.name.split("_")[1] if p.name.count("_") >= 2 else ""
            code = vin[-3:]
        else:
            code = p.name.split()[1][:3]
        prev = by_code.setdefault(code, {}).get(cat)
        if prev is None or p.stat().st_mtime > prev.stat().st_mtime:  # repair: ambil yang terbaru
            by_code[code][cat] = p
    wanted = {s[-3:] for s in serials} if serials else None
    skipped = []
    for code, files in sorted(by_code.items()):
        if wanted is not None and code not in wanted:
            continue
        if c.UPLOAD_ONLY_COMPLETE_VIN and not ("Process" in files and "Part" in files):
            skipped.append(code)
            continue
        for cat, p in files.items():
            groups[cat].append(p)
    return groups, skipped


# ---------------------------------------------------------------- main
def login_mode(c):
    header(f"{APP} v{VERSION} - SETUP LOGIN")
    drive_id = sanitize_token(c.DRIVE_CATEGORY_FOLDER_IDS.get("Process", ""), "DRIVE_FOLDER_ID_PROCESS")
    drive_url = validate_https_url(c.DRIVE_FOLDER_URL.format(id=drive_id), "DRIVE_FOLDER_URL",
                                   allowed_hosts={"drive.google.com"})
    sheet_url = validate_https_url(c.SPREADSHEET_URL, "SPREADSHEET_URL", allowed_hosts={"docs.google.com"})
    alc_login = validate_https_url(c.ALC_BASE_URL, "ALC_BASE_URL").rstrip("/") + "/auth/login"
    log("Browser program akan terbuka dengan 3 tab: Google Drive, Spreadsheet, dan ALC.")
    log("1) Login akun Google yang punya akses folder '04. Migrate VIN Recap' & spreadsheet.")
    log("2) (Opsional) Login ALC. Password ALC tetap diminta program setiap run.")
    log("3) Kembali ke jendela ini lalu tekan ENTER. Login akan tersimpan untuk run berikutnya.")
    with sync_playwright() as p:
        sess = BrowserSession(p, c, headless=False)
        pg = sess.page
        pg.goto(drive_url)
        for url in (sheet_url, alc_login):
            try:
                sess.ctx.new_page().goto(url)
            except Exception:
                pass
        try:
            input(">>> Tekan ENTER setelah selesai login... ")
        except EOFError:
            pass
        try:
            pg.goto(drive_url)
            time.sleep(4)
            ok = not google_signed_out(pg)
        except Exception:
            ok = False
        sess.close()   # tutup normal supaya cookie tersimpan
    log("Selesai. " + ("Login Google terdeteksi dan tersimpan." if ok else
                       "PERHATIAN: Drive masih tampil tanpa login (tombol 'Sign in'). Ulangi login.bat, "
                       "atau pakai setup_login_google.bat jika Google menolak login."))
    return 0 if ok else 1


def resolve_password(c, required, cached_password=None):
    if not required:
        return None
    if cached_password:
        return cached_password
    pwd = c.ALC_PASSWORD or os.environ.get("ALC_PASSWORD", "")
    if not pwd:
        pwd = getpass.getpass(f"Password ALC untuk {c.ALC_EMAIL}: ")
    return pwd


def run_once(args, c, *, interactive, daemon_mode=False, slot_tag=None, cached_password=None, now_dt=None):
    steps = {"download": True, "upload": True, "sheet": True}
    if args.only:
        steps = {k: (k == args.only) for k in steps}
    if args.skip_download:
        steps["download"] = False
    if args.skip_upload:
        steps["upload"] = False
    if args.skip_sheet:
        steps["sheet"] = False

    validate_config(c, steps)

    tz = get_schedule_tz(getattr(c, "SCHEDULE_TIMEZONE", "Asia/Jakarta"))
    cur_now = now_dt or datetime.now(tz)
    ref_day = date.fromisoformat(args.date) if args.date else cur_now.date()
    wk_start, wk_end = P.week_of(ref_day, c.WEEKEND_RULE)
    default_label = P.format_period(wk_start, wk_end, c.PERIOD_NAME_PAD)

    replace_mode = bool(getattr(c, "FORCE_REPLACE", True)) if args.replace is None else bool(args.replace)
    explicit_range = bool(args.vin_file or args.start is not None or args.end is not None)
    auto_mode = (not explicit_range) and bool(getattr(c, "AUTO_VIN_RANGE", True)) and steps["download"]

    run_dir = resolve_run_dir(args, c, ref_day, slot_tag=slot_tag, replace_mode=replace_mode, now_dt=cur_now)
    run_dir.mkdir(parents=True, exist_ok=True)
    err_dir = run_dir / "_errors"
    err_dir.mkdir(exist_ok=True)
    set_log_file(run_dir / "log_proses.txt")
    state = State(run_dir / "state.json")

    header(f"{APP} v{VERSION}{' [DAEMON ' + slot_tag + ']' if daemon_mode and slot_tag else ''}")
    if explicit_range or (steps["download"] and not auto_mode):
        serials = build_serials(args, c, interactive and not daemon_mode)
    else:
        serials = []

    log(f"Tanggal acuan   : {ref_day:%A %d %b %Y}")
    log(f"Periode minggu  : {wk_start:%d %b} - {wk_end:%d %b %Y}  (nama default: {default_label})")
    if auto_mode:
        log(f"VIN             : AUTO (cek Drive minggu ini / terakhir + scan maju), prefix {', '.join(c.VIN_PREFIXES)}")
    elif serials:
        log(f"VIN             : serial {serials[0]} s/d {serials[-1]} ({len(serials)} VIN), prefix {', '.join(c.VIN_PREFIXES)}")
    log(f"Mode file       : {'REPLACE (selalu unduh & timpa, tidak skip)' if replace_mode else 'RESUME (lewati yang sudah ada)'}")
    log(f"Folder hasil    : {run_dir}")
    log(f"Tahap           : " + " -> ".join(k.upper() if v else f"({k} dilewati)" for k, v in steps.items()))
    log(f"Mode Drive      : {c.DRIVE_MODE}{'   [DRY RUN: tanpa upload & tanpa klik Ya]' if args.dry_run else ''}")
    if not daemon_mode and not args.yes and not ask_yes("Lanjutkan?", True, interactive):
        log("Dibatalkan.")
        return 1

    password = resolve_password(c, steps["download"], cached_password=cached_password)

    summary = {"download": None, "upload": {}, "sheet": None, "period": None, "warnings": []}
    uploaded_now = Counter()   # file yang di-upload di run INI (dasar validasi pratinjau)
    t0 = time.time()
    drive_info = None

    net = NetworkManager(c, check_alc=steps["download"], check_google=(steps["upload"] or steps["sheet"] or auto_mode))
    if not net.recover_if_needed("mulai sesi"):
        raise RuntimeError("Koneksi jaringan ke ALC/Google terputus dan failover Wi-Fi belum pulih.")

    with sync_playwright() as p:
        sess = BrowserSession(p, c, headless=getattr(c, "BROWSER_HEADLESS", False), slowmo=args.slowmo)
        page = sess  # semua modul memakai sesi yang bisa pulih otomatis
        try:
            sheet = SheetUpdater(c, page, interactive and not daemon_mode, err_dir, net=net)
            drive = make_drive(c, page, interactive and not daemon_mode, err_dir, net=net) \
                if (steps["upload"] or steps["sheet"] or auto_mode) else None
            target_tab, label = None, default_label

            # ---------- PRA-CEK: login Google, range VIN di Drive, sheet & folder periode
            if steps["upload"] or steps["sheet"] or auto_mode:
                header("PRA-CEK  Google Drive & Spreadsheet")
                if drive is not None and auto_mode:
                    local_hint = local_high_serial(safe_resolve_under(c.BASE_DIR, c.OUTPUT_DIR, "OUTPUT_DIR"))
                    drive_info = drive.inspect_vin_range(wk_start, wk_end, local_hint=local_hint)
                    src = drive_info["source"]
                    if src == "current_week":
                        log(f"Auto-VIN (Drive minggu ini '{drive_info['folder']}'): {drive_info['count']} VIN "
                            f"({drive_info['drive_min']:0{c.SERIAL_WIDTH}d}..{drive_info['drive_max']:0{c.SERIAL_WIDTH}d}) "
                            f"-> mulai {drive_info['start']:0{c.SERIAL_WIDTH}d}, scan maju setelah "
                            f"{drive_info['known_max']:0{c.SERIAL_WIDTH}d}")
                    elif src == "previous_week":
                        log(f"Auto-VIN (minggu baru, acuan '{drive_info['folder']}'): terakhir "
                            f"{drive_info['drive_max']:0{c.SERIAL_WIDTH}d} -> mulai {drive_info['start']:0{c.SERIAL_WIDTH}d}")
                    else:
                        log(f"Auto-VIN (Drive kosong -> fallback config): "
                            f"{drive_info['start']:0{c.SERIAL_WIDTH}d}..{drive_info['known_max']:0{c.SERIAL_WIDTH}d}")
                elif drive is not None and c.DRIVE_MODE == "browser":
                    procs = drive.list_periods("Process")
                    log(f"Drive OK. Periode di Process: {len(procs)} folder")

                if steps["upload"] or steps["sheet"]:
                    sheet.open()
                    target_tab = sheet.resolve_tab(wk_start, wk_end)
                    if not target_tab:
                        log(f"Sheet '{c.SHEET_PREFIX}{default_label}' (atau nama setara) belum ada di spreadsheet.")
                        if steps["sheet"] and interactive and not daemon_mode and not args.yes:
                            pause_for_user("Buat sheet minggu ini lewat menu ALC Recap > 'Siapkan Sheet Minggu Berikutnya' "
                                           "(atau buat manual), di jendela browser program.", True)
                            target_tab = sheet.resolve_tab(wk_start, wk_end)
                    if target_tab:
                        label = target_tab[len(c.SHEET_PREFIX):].strip() if target_tab.startswith(c.SHEET_PREFIX) else target_tab
                        log(f"Sheet periode   : '{target_tab}'  -> nama folder periode: '{label}'")
                    else:
                        summary["warnings"].append(f"Sheet periode {default_label} tidak ada; tahap sheet dilewati")
                        log(f"   ! Sheet periode tidak ditemukan -> folder baru (jika perlu) memakai nama '{label}', tahap sheet dilewati")
                        steps["sheet"] = False
                    summary["period"] = label

            # ---------- 1. DOWNLOAD
            if steps["download"]:
                header("TAHAP 1/3  Download data VIN dari ALC")
                dl = AlcDownloader(c, page, password, run_dir, net=net)
                if auto_mode and drive_info is not None:
                    res, serials = dl.run_auto(
                        drive_info["start"],
                        drive_info["known_max"],
                        stop_after_misses=int(getattr(c, "AUTO_STOP_AFTER_MISSES", 3)),
                        max_probe=int(getattr(c, "AUTO_MAX_PROBE_VINS", 200)),
                        replace=replace_mode,
                    )
                else:
                    res = dl.run(serials, replace=replace_mode)
                cnt = Counter(s for s, _ in res.values())
                summary["download"] = {"ok": cnt.get("OK", 0), "skip": cnt.get("SKIP", 0), "fail": cnt.get("FAIL", 0),
                                       "failed": [k for k, (s, _) in res.items() if s == "FAIL"]}
                if summary["download"]["failed"]:
                    (run_dir / "failed_vins.txt").write_text("\n".join(summary["download"]["failed"]) + "\n",
                                                             encoding="utf-8")
                log(f"Download selesai: OK {cnt.get('OK', 0)} | SKIP {cnt.get('SKIP', 0)} | GAGAL {cnt.get('FAIL', 0)}")

            # ---------- 2. UPLOAD
            if steps["upload"] and drive is not None:
                header(f"TAHAP 2/3  Upload ke Google Drive - periode '{label}'")
                groups, incomplete = collect_upload_files(run_dir, serials, c)
                if incomplete:
                    summary["warnings"].append(f"{len(incomplete)} VIN tidak di-upload (file belum lengkap): {', '.join(incomplete)}")
                    log(f"   ! {len(incomplete)} VIN tidak lengkap, tidak di-upload: {', '.join(incomplete)}")
                for idx_cat, cat in enumerate(CATEGORIES, 1):
                    files = groups[cat]
                    if not files:
                        log(f"{format_bar(idx_cat, len(CATEGORIES), 12)} {cat:8}: tidak ada file")
                        summary["upload"][cat] = {"folder": None, "ok": 0, "skip": 0, "fail": []}
                        continue
                    handle, fname, created = drive.resolve_folder(cat, label, wk_start, wk_end,
                                                                  create=True, dry_run=args.dry_run)
                    if fname and target_tab and fname != label:
                        summary["warnings"].append(f"Nama folder {cat}/'{fname}' beda dengan sheet '{label}'")
                        log(f"   ! Nama folder {cat}/'{fname}' tidak sama persis dengan nama sheet '{label}'")
                    todo = list(files) if replace_mode else [f for f in files if not state.uploaded(f.name, f"{cat}/{fname}")]
                    already = len(files) - len(todo)
                    log(f"{cat:8}: folder '{fname}'{' (BARU)' if created else ''} | {len(todo)} file akan di-upload"
                        f"{f', {already} sudah di-upload sebelumnya' if already else ''}")
                    ok, fail = drive.upload(handle, todo, dry_run=args.dry_run)
                    if not args.dry_run:
                        for n in ok:
                            state.mark_uploaded(n, cat, f"{cat}/{fname}")
                        state.save()
                        uploaded_now[cat.lower()] += len(ok)
                    summary["upload"][cat] = {"folder": fname, "ok": 0 if args.dry_run else len(ok), "skip": already,
                                              "fail": fail, "dry": len(ok) if args.dry_run else 0}
                    if args.dry_run:
                        log(f"{format_bar(idx_cat, len(CATEGORIES), 12)} {cat:8}: DRY RUN - TIDAK di-upload. Rencana: {', '.join(ok) or '-'}")
                    else:
                        log(f"{format_bar(idx_cat, len(CATEGORIES), 12)} {cat:8}: berhasil {len(ok)}{f' | GAGAL {len(fail)}: {fail}' if fail else ''}")

            # ---------- 3. SHEET
            if steps["sheet"] and target_tab:
                header(f"TAHAP 3/3  Update spreadsheet - sheet '{target_tab}'")
                sheet.open()
                sheet.activate(target_tab)
                log(f"Sheet aktif: '{sheet.active_tab() or target_tab}'")
                res = None
                folders = set()
                if args.dry_run:
                    log("DRY RUN: berhenti sebelum klik menu ALC Recap.")
                    summary["sheet"] = {"status": "DRY_RUN"}
                else:
                    folders = {u["folder"] for u in state.data["uploads"].values() if not u.get("loaded")}
                    expected = None
                    if steps["upload"]:
                        expected = {k: uploaded_now.get(k, 0) for k in ("process", "part", "repair")}
                        log(f"File baru dari run ini yang harus terbaca: {expected}"
                            f"{f' (+ tertunda dari run sebelumnya di folder {sorted(folders)})' if folders and not sum(expected.values()) else ''}")
                    if expected is not None and sum(expected.values()) == 0 and not folders:
                        log("Tidak ada file baru yang di-upload di run ini -> update sheet dilewati.")
                        summary["sheet"] = {"status": "SKIP", "done_text": "tidak ada file baru"}
                        res = None
                    else:
                        res = sheet.run_update(target_tab, expected, sync_retry=(c.DRIVE_MODE == "local"))
                if not args.dry_run and res is not None:
                    summary["sheet"] = res
                    state.data["sheet_runs"].append({"at": datetime.now().isoformat(timespec="seconds"),
                                                     "sheet": target_tab, "status": res["status"],
                                                     "text": res.get("done_text", "")})
                    if res["status"] in ("OK", "NOFILE"):
                        for f in folders:
                            state.mark_loaded(f)
                    state.save()
                    log(f"Hasil update sheet: {res['status']} - {res.get('done_text', '')}")
        finally:
            sess.close()

    # ---------- RINGKASAN
    mins = (time.time() - t0) / 60
    header(f"RINGKASAN  ({mins:.1f} menit)")
    lines = [f"{APP} v{VERSION} - {datetime.now():%Y-%m-%d %H:%M}", f"Periode: {summary['period'] or default_label}"]
    if summary["download"]:
        d = summary["download"]
        lines.append(f"Download : OK {d['ok']} | SKIP {d['skip']} | GAGAL {d['fail']}"
                     + (f" -> {', '.join(d['failed'])}" if d["failed"] else ""))
    for cat, u in summary["upload"].items():
        if u.get("dry"):
            lines.append(f"Upload {cat:8}: DRY RUN - {u['dry']} file akan masuk ke '{u['folder']}' (belum di-upload)")
        else:
            lines.append(f"Upload {cat:8}: {u['ok']} file ke '{u['folder']}'" + (f" | GAGAL {len(u['fail'])}" if u["fail"] else ""))
    if summary["sheet"]:
        s = summary["sheet"]
        lines.append(f"Sheet    : {s['status']} {s.get('done_text', '')}".strip())
        pv = s.get("preview")
        if pv:
            lines.append(f"Pratinjau: {pv['process']} process, {pv['part']} part, {pv['repair']} repair | "
                         f"ditimpa {pv['overwrite'] or '-'} | baru {pv['new'] or '-'}")
    for w in summary["warnings"]:
        lines.append(f"PERHATIAN: {w}")
    for ln in lines:
        log(ln)
    (run_dir / "ringkasan.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")

    bad = (summary["download"] and summary["download"]["fail"]) or \
        any(u["fail"] for u in summary["upload"].values()) or \
        (summary["sheet"] and summary["sheet"]["status"] not in ("OK", "NOFILE", "DRY_RUN", "SKIP"))
    if bad:
        log("Ada langkah yang belum beres. Lihat folder _errors dan log_proses.txt.")
    critical_bad = any(u["fail"] for u in summary["upload"].values()) or \
        (steps["sheet"] and summary["sheet"] and summary["sheet"]["status"] not in ("OK", "NOFILE", "DRY_RUN", "SKIP"))
    if daemon_mode and not critical_bad:
        # Upload & Sheet selesai; jika hanya sebagian VIN gagal (mis. VinNotFound), jangan ulang seluruh sesi
        return 0
    return 1 if bad else 0


def _daemon_log(daemon_log_path, msg):
    clear_status_line()
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}"
    print(line, flush=True)
    try:
        daemon_log_path.parent.mkdir(parents=True, exist_ok=True)
        with open(daemon_log_path, "a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except Exception:
        pass


def run_daemon(args, c):
    validate_config(c, {"download": True, "upload": True, "sheet": True})
    tz = get_schedule_tz(getattr(c, "SCHEDULE_TIMEZONE", "Asia/Jakarta"))
    allowed_days = list(getattr(c, "SCHEDULE_DAYS", [0, 1, 2, 3, 4]))
    slots = parse_schedule_times(getattr(c, "SCHEDULE_TIMES", ["07:30", "16:30"]))
    grace = int(getattr(c, "SCHEDULE_GRACE_MINUTES", 15))
    retry_count = max(0, int(getattr(c, "DAEMON_RETRY_ON_FAIL_COUNT", 2)))
    retry_delay = max(10, int(getattr(c, "DAEMON_RETRY_DELAY_SEC", 120)))
    out_root = safe_resolve_under(c.BASE_DIR, c.OUTPUT_DIR, "OUTPUT_DIR")
    daemon_log_path = out_root / "daemon.log"
    net = NetworkManager(c, check_alc=True, check_google=True)

    header(f"{APP} v{VERSION} - MODE NUC 24/7 (DAEMON)")
    days_txt = ", ".join(DAY_NAMES_ID[d] for d in sorted(allowed_days) if 0 <= d <= 6)
    times_txt = ", ".join(label for _, _, label in slots)
    _daemon_log(daemon_log_path, f"Jadwal aktif   : {days_txt} pukul {times_txt} ({getattr(c, 'SCHEDULE_TIMEZONE', 'Asia/Jakarta')})")
    _daemon_log(daemon_log_path, f"Mode file      : {'REPLACE (selalu timpa)' if getattr(c, 'FORCE_REPLACE', True) else 'RESUME'}")
    if net.enabled and net.primary_ssid:
        _daemon_log(daemon_log_path, f"Failover Wi-Fi : AKTIF (utama: {net.primary_ssid}, cadangan: {net.backup_ssid or '-'})")
    _daemon_log(daemon_log_path, "Tekan Ctrl+C kapan saja untuk menghentikan layanan.")

    cached_pwd = resolve_password(c, not args.skip_download and args.only not in ("upload", "sheet"))
    executed = set()

    def execute_slot(slot_tag, now_dt):
        for attempt in range(retry_count + 1):
            tag = slot_tag if attempt == 0 else f"{slot_tag}_retry{attempt}"
            try:
                rc = run_once(args, c, interactive=False, daemon_mode=True,
                              slot_tag=tag, cached_password=cached_pwd, now_dt=now_dt)
                _daemon_log(daemon_log_path, f"Sesi [{tag}] selesai (exit code={rc}).")
                if rc == 0:
                    return
                ok_net, _ = net.check_connectivity()
                if ok_net or attempt >= retry_count:
                    return
                _daemon_log(daemon_log_path, f"Sesi [{tag}] ada kegagalan & jaringan bermasalah -> coba ulang {retry_delay} dtk...")
            except KeyboardInterrupt:
                raise
            except Exception as exc:
                _daemon_log(daemon_log_path, f"Sesi [{tag}] GAGAL: {type(exc).__name__}: {str(exc).splitlines()[0]}")
                try:
                    import traceback
                    log_file = get_log_file()
                    if log_file:
                        with open(log_file, "a", encoding="utf-8") as fh:
                            traceback.print_exc(file=fh)
                except Exception:
                    pass
                if attempt >= retry_count or not (is_network_error(exc) or not net.check_connectivity()[0]):
                    return
                _daemon_log(daemon_log_path, f"Gangguan jaringan/server -> menunggu {retry_delay} dtk lalu coba ulang ({attempt + 1}/{retry_count})...")
            finally:
                set_log_file(None)
            time.sleep(retry_delay)
            net.recover_if_needed(f"daemon retry {slot_tag}")

    if args.run_now:
        now_dt = datetime.now(tz)
        _daemon_log(daemon_log_path, "Menjalankan sesi awal (--run-now)...")
        execute_slot(now_dt.strftime("now_%H%M"), now_dt)

    prevent_sleep(True)
    try:
        while True:
            now_dt = datetime.now(tz)
            slot_dt, slot_key, is_due = next_schedule_slot(now_dt, allowed_days, slots, grace, executed)
            if not is_due:
                wait_sec = max(1, int((slot_dt - now_dt).total_seconds()))
                hrs, rem = divmod(wait_sec, 3600)
                mins = rem // 60
                day_id = DAY_NAMES_ID[slot_dt.weekday()]
                _daemon_log(daemon_log_path,
                            f"Menunggu jadwal berikutnya: {day_id} {slot_dt:%d %b %Y %H:%M} "
                            f"(~{hrs} jam {mins} menit lagi)...")
                tick = 0
                while True:
                    now_dt = datetime.now(tz)
                    remaining = (slot_dt - now_dt).total_seconds()
                    if remaining <= 0:
                        clear_status_line()
                        break
                    r_int = int(remaining)
                    rh, rrem = divmod(r_int, 3600)
                    rm, rs = divmod(rrem, 60)
                    status_line(f"Menunggu {day_id} {slot_key[1]} WIB | sisa {rh:02d}:{rm:02d}:{rs:02d} {spinner_char(tick)}")
                    tick += 1
                    time.sleep(min(5, remaining))
            executed.add(slot_key)
            slot_tag = slot_key[1].replace(":", "")
            _daemon_log(daemon_log_path, f"Memulai jadwal {DAY_NAMES_ID[slot_dt.weekday()]} {slot_key[1]}...")
            execute_slot(slot_tag, datetime.now(tz))
    finally:
        prevent_sleep(False)


def main():
    disable_console_quick_edit()
    args = parse_args()
    c = load_config(args.config)
    if args.login:
        return login_mode(c)
    if args.daemon:
        return run_daemon(args, c)
    interactive = sys.stdin.isatty() or os.environ.get("AAS_FORCE_INTERACTIVE") == "1"
    return run_once(args, c, interactive=interactive)


def run_safely():
    try:
        return main()
    except KeyboardInterrupt:
        log("Dihentikan oleh pengguna (Ctrl+C).")
        return 130
    except Exception as e:
        msg = str(e).splitlines()[0] if str(e) else type(e).__name__
        log("=" * 64)
        log(f"GAGAL: {msg}")
        if "login" in msg.lower() and "google" in msg.lower():
            log("Solusi: jalankan  python automation_alc.py --login  (atau setup_login_google.bat), login, lalu ulangi.")
        log("Detail teknis tersimpan di log_proses.txt pada folder hasil hari ini.")
        try:
            import traceback
            log_file = get_log_file()
            if log_file:
                with open(log_file, "a", encoding="utf-8") as fh:
                    traceback.print_exc(file=fh)
        except Exception:
            pass
        return 2


if __name__ == "__main__":
    sys.exit(run_safely())
