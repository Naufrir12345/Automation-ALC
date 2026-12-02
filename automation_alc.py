"""
Automation ALC System v1.0.2
============================
Satu proses:  ALC (download 3 file/VIN)  ->  Google Drive (upload ke folder periode)
              ->  Spreadsheet ALC_Recap_VIN (ALC Recap > Update Sheet Aktif dari Drive)

Contoh:
  python automation_alc.py                         # alur lengkap, range ditanya
  python automation_alc.py --start 317 --end 335
  python automation_alc.py --dry-run               # cek periode/folder/sheet tanpa upload & tanpa klik Ya
  python automation_alc.py --only upload           # hanya upload hasil download hari ini
  python automation_alc.py --only sheet            # hanya update spreadsheet
  python automation_alc.py --skip-download --run-dir hasil_download/2026-12-02
  python automation_alc.py --date 2026-12-07       # paksa periode minggu tanggal tsb
"""
import argparse
import getpass
import importlib.util
import json
import os
import sys
import time
from collections import Counter
from datetime import date, datetime
from pathlib import Path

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
                           safe_resolve_under)
from engine.alc_download import AlcDownloader  # noqa: E402
from engine.drive_upload import make_drive, category_of, CATEGORIES  # noqa: E402
from engine.sheet_update import SheetUpdater  # noqa: E402

APP = "Automation ALC System"
VERSION = "1.0.6"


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


# ---------------------------------------------------------------- input
def parse_args():
    ap = argparse.ArgumentParser(description=f"{APP} v{VERSION}")
    ap.add_argument("--config", default=str(HERE / "config.py"))
    ap.add_argument("--start", type=int, help="serial VIN awal, mis. 317")
    ap.add_argument("--end", type=int, help="serial VIN akhir, mis. 335")
    ap.add_argument("--vin-file", help="file daftar VIN/serial, 1 per baris")
    ap.add_argument("--date", help="tanggal acuan periode (YYYY-MM-DD), default hari ini")
    ap.add_argument("--run-dir", help="folder hasil download yang dipakai (default hasil_download/<hari ini>)")
    ap.add_argument("--only", choices=["download", "upload", "sheet"], help="jalankan satu tahap saja")
    ap.add_argument("--skip-download", action="store_true")
    ap.add_argument("--skip-upload", action="store_true")
    ap.add_argument("--skip-sheet", action="store_true")
    ap.add_argument("--dry-run", action="store_true", help="cek tanpa upload & tanpa klik 'Ya'")
    ap.add_argument("--yes", action="store_true", help="tanpa konfirmasi (tetap minta password kalau kosong)")
    ap.add_argument("--slowmo", type=int, default=0)
    ap.add_argument("--login", action="store_true",
                    help="mode setup: buka Drive, Spreadsheet & ALC di browser program untuk login sekali")
    return ap.parse_args()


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


def main():
    args = parse_args()
    c = load_config(args.config)
    if args.login:
        return login_mode(c)
    interactive = sys.stdin.isatty() or os.environ.get("AAS_FORCE_INTERACTIVE") == "1"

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

    ref_day = date.fromisoformat(args.date) if args.date else date.today()
    wk_start, wk_end = P.week_of(ref_day, c.WEEKEND_RULE)
    default_label = P.format_period(wk_start, wk_end, c.PERIOD_NAME_PAD)

    raw_run_dir = args.run_dir if args.run_dir else Path(c.OUTPUT_DIR) / ref_day.isoformat()
    run_dir = safe_resolve_under(c.BASE_DIR, raw_run_dir, "--run-dir")
    run_dir.mkdir(parents=True, exist_ok=True)
    err_dir = run_dir / "_errors"
    err_dir.mkdir(exist_ok=True)
    set_log_file(run_dir / "log_proses.txt")
    state = State(run_dir / "state.json")

    header(f"{APP} v{VERSION}")
    serials = build_serials(args, c, interactive) if (steps["download"] or args.start or args.vin_file) else []
    log(f"Tanggal acuan   : {ref_day:%A %d %b %Y}")
    log(f"Periode minggu  : {wk_start:%d %b} - {wk_end:%d %b %Y}  (nama default: {default_label})")
    if serials:
        log(f"VIN             : serial {serials[0]} s/d {serials[-1]} ({len(serials)} VIN), prefix {', '.join(c.VIN_PREFIXES)}")
    log(f"Folder hasil    : {run_dir}")
    log(f"Tahap           : " + " -> ".join(k.upper() if v else f"({k} dilewati)" for k, v in steps.items()))
    log(f"Mode Drive      : {c.DRIVE_MODE}{'   [DRY RUN: tanpa upload & tanpa klik Ya]' if args.dry_run else ''}")
    if not args.yes and not ask_yes("Lanjutkan?", True, interactive):
        log("Dibatalkan.")
        return 1

    password = None
    if steps["download"]:
        password = c.ALC_PASSWORD or os.environ.get("ALC_PASSWORD", "")
        if not password:
            password = getpass.getpass(f"Password ALC untuk {c.ALC_EMAIL}: ")

    summary = {"download": None, "upload": {}, "sheet": None, "period": None, "warnings": []}
    uploaded_now = Counter()   # file yang di-upload di run INI (dasar validasi pratinjau)
    t0 = time.time()

    with sync_playwright() as p:
        sess = BrowserSession(p, c, headless=getattr(c, "BROWSER_HEADLESS", False), slowmo=args.slowmo)
        page = sess  # semua modul memakai sesi yang bisa pulih otomatis
        try:
            sheet = SheetUpdater(c, page, interactive, err_dir)
            drive = make_drive(c, page, interactive, err_dir) if (steps["upload"] or steps["sheet"]) else None
            target_tab, label = None, default_label

            # ---------- PRA-CEK: login Google, sheet & folder periode (sebelum download panjang)
            if steps["upload"] or steps["sheet"]:
                header("PRA-CEK  Google Drive & Spreadsheet")
                if drive is not None and c.DRIVE_MODE == "browser":
                    procs = drive.list_periods("Process")
                    log(f"Drive OK. Periode di Process: {len(procs)} folder")
                sheet.open()
                target_tab = sheet.resolve_tab(wk_start, wk_end)
                if not target_tab:
                    log(f"Sheet '{c.SHEET_PREFIX}{default_label}' (atau nama setara) belum ada di spreadsheet.")
                    if steps["sheet"] and interactive and not args.yes:
                        pause_for_user("Buat sheet minggu ini lewat menu ALC Recap > 'Siapkan Sheet Minggu Berikutnya' "
                                       "(atau buat manual), di jendela browser program.", interactive)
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
                header("TAHAP 1  Download data VIN dari ALC")
                dl = AlcDownloader(c, page, password, run_dir)
                res = dl.run(serials)
                cnt = Counter(s for s, _ in res.values())
                summary["download"] = {"ok": cnt.get("OK", 0), "skip": cnt.get("SKIP", 0), "fail": cnt.get("FAIL", 0),
                                       "failed": [k for k, (s, _) in res.items() if s == "FAIL"]}
                if summary["download"]["failed"]:
                    (run_dir / "failed_vins.txt").write_text("\n".join(summary["download"]["failed"]) + "\n",
                                                             encoding="utf-8")
                log(f"Download selesai: OK {cnt.get('OK', 0)} | SKIP {cnt.get('SKIP', 0)} | GAGAL {cnt.get('FAIL', 0)}")

            # ---------- 2. UPLOAD
            if steps["upload"] and drive is not None:
                header(f"TAHAP 2  Upload ke Google Drive - periode '{label}'")
                groups, incomplete = collect_upload_files(run_dir, serials, c)
                if incomplete:
                    summary["warnings"].append(f"{len(incomplete)} VIN tidak di-upload (file belum lengkap): {', '.join(incomplete)}")
                    log(f"   ! {len(incomplete)} VIN tidak lengkap, tidak di-upload: {', '.join(incomplete)}")
                for cat in CATEGORIES:
                    files = groups[cat]
                    if not files:
                        log(f"{cat:8}: tidak ada file")
                        summary["upload"][cat] = {"folder": None, "ok": 0, "skip": 0, "fail": []}
                        continue
                    handle, fname, created = drive.resolve_folder(cat, label, wk_start, wk_end,
                                                                  create=True, dry_run=args.dry_run)
                    if fname and target_tab and fname != label:
                        summary["warnings"].append(f"Nama folder {cat}/'{fname}' beda dengan sheet '{label}'")
                        log(f"   ! Nama folder {cat}/'{fname}' tidak sama persis dengan nama sheet '{label}'")
                    todo = [f for f in files if not state.uploaded(f.name, f"{cat}/{fname}")]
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
                        log(f"{cat:8}: DRY RUN - TIDAK di-upload. Rencana: {', '.join(ok) or '-'}")
                    else:
                        log(f"{cat:8}: berhasil {len(ok)}{f' | GAGAL {len(fail)}: {fail}' if fail else ''}")

            # ---------- 3. SHEET
            if steps["sheet"] and target_tab:
                header(f"TAHAP 3  Update spreadsheet - sheet '{target_tab}'")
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
                        # Hanya upload run ini yang dijadikan batas minimal. File tertunda dari run lain
                        # tetap ikut terbaca script (aturan >=), dan bisa saja sudah di-load manual.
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
        log("Ada langkah yang belum beres. Lihat folder _errors dan log_proses.txt. Jalankan ulang perintah yang sama:"
            " file/upload yang sudah berhasil otomatis dilewati.")
    return 1 if bad else 0


def run_safely():
    try:
        return main()
    except KeyboardInterrupt:
        log("Dihentikan oleh pengguna (Ctrl+C). Jalankan ulang perintah yang sama untuk melanjutkan.")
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
