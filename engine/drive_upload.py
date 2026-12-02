"""
TAHAP 2 - Upload hasil download ke Google Drive, ke folder periode yang sedang berjalan.

  vin *.xlsx              -> Process/<periode>
  part *.xlsx             -> Part/<periode>
  history-repair_*.xlsx   -> Repair/<periode>

Dua mode (config DRIVE_MODE):
  "browser" : lewat drive.google.com di browser (tidak perlu instal apa pun)
  "local"   : salin ke folder Google Drive for Desktop (paling stabil, kalau terpasang)

Aturan nama: file yang sudah dibaca Apps Script berawalan "[LOADED] ". Upload ulang
nama yang sama itu NORMAL (data VIN diperbarui). Kalau ada file bernama sama yang
BELUM [LOADED], Drive akan menanyakan -> program memilih "Ganti file yang ada"
supaya tidak ada dua file pending untuk VIN yang sama.
"""
import re
import shutil
import time
from pathlib import Path

from playwright.sync_api import TimeoutError as PWTimeout

from engine import period as P
from engine.common import (MS, log, first_present, visible, rx, pause_for_user, safe_screenshot,
                           google_signed_out, validate_https_url, safe_filename, safe_resolve_under,
                           sanitize_token, format_bar, status_line, clear_status_line, spinner_char)
from engine.network import is_network_error

CATEGORIES = ("Process", "Part", "Repair")


_RE_DRIVE_PROC = re.compile(r"^(?:\[loaded\]\s*)?vin\s+(\d{3})v\d+\.xlsx$", re.I)
_RE_DRIVE_REPAIR = re.compile(r"^(?:\[loaded\]\s*)?history-repair_[A-Za-z0-9]*?(\d{6})_\d+\.xlsx$", re.I)


def extract_serials_from_names(proc_names, repair_names=(), default_base=0):
    """Ekstrak dan urutkan serial 6-digit dari daftar nama file Process & Repair di Drive."""
    code_to_serial = {}
    repair_serials = set()
    for n in repair_names:
        m = _RE_DRIVE_REPAIR.match(n.strip())
        if m:
            s = int(m.group(1))
            repair_serials.add(s)
            code_to_serial[s % 1000] = max(code_to_serial.get(s % 1000, -1), s)

    proc_codes = []
    for n in proc_names:
        m = _RE_DRIVE_PROC.match(n.strip())
        if m:
            proc_codes.append(int(m.group(1)))

    if not proc_codes and not repair_serials:
        return []

    hint_high = max(repair_serials) if repair_serials else max(0, int(default_base))
    base = (hint_high // 1000) * 1000
    has_high = any(c >= 800 for c in proc_codes)
    has_low = any(c < 200 for c in proc_codes)

    resolved = set(repair_serials)
    for c in proc_codes:
        if c in code_to_serial:
            resolved.add(code_to_serial[c])
        elif has_high and has_low and c < 200:
            resolved.add(base + 1000 + c)
        else:
            resolved.add(base + c)
    return sorted(resolved)


def _resolve_drive_vin_range(list_periods_fn, read_names_fn, wk_start, wk_end, cfg, local_hint=0):
    """Tentukan range serial VIN otomatis berdasarkan isi folder Google Drive periode ini / terakhir."""
    proc_map = list_periods_fn("Process")
    parsed = []
    for name, handle in proc_map.items():
        rng = P.parse_period(name)
        if rng:
            parsed.append((rng[1], rng[0], name, handle))
    parsed.sort(reverse=True)

    rep_map = list_periods_fn("Repair")
    current_name = P.find_matching(list(proc_map), wk_start, wk_end)
    hint_high = max(int(local_hint or 0), int(getattr(cfg, "SERIAL_START", 0)))

    def read_folder_serials(pname):
        p_handle = proc_map.get(pname)
        p_names = read_names_fn(p_handle) if p_handle is not None else []
        rng = P.parse_period(pname)
        r_name = P.find_matching(list(rep_map), rng[0], rng[1]) if rng else None
        r_handle = rep_map.get(r_name) if r_name else None
        r_names = read_names_fn(r_handle) if r_handle is not None else []
        return extract_serials_from_names(p_names, r_names, default_base=hint_high)

    if current_name:
        cur_serials = read_folder_serials(current_name)
        if cur_serials:
            min_s, max_s = cur_serials[0], cur_serials[-1]
            lookback = max(0, int(getattr(cfg, "AUTO_LOOKBACK_VINS", 0)))
            start = max(min_s, max_s - lookback + 1) if lookback > 0 else min_s
            return {
                "source": "current_week",
                "folder": current_name,
                "drive_min": min_s,
                "drive_max": max_s,
                "start": start,
                "known_max": max_s,
                "count": len(cur_serials),
            }

    for _, _, pname, _ in parsed:
        if pname == current_name:
            continue
        prev_serials = read_folder_serials(pname)
        if prev_serials:
            prev_max = prev_serials[-1]
            overlap = max(0, int(getattr(cfg, "AUTO_NEW_WEEK_OVERLAP", 0)))
            start = max(1, prev_max + 1 - overlap)
            known_max = prev_max if overlap > 0 else start - 1
            return {
                "source": "previous_week",
                "folder": pname,
                "drive_min": prev_serials[0],
                "drive_max": prev_max,
                "start": start,
                "known_max": known_max,
                "count": len(prev_serials),
            }

    return {
        "source": "fallback",
        "folder": None,
        "drive_min": None,
        "drive_max": None,
        "start": int(getattr(cfg, "SERIAL_START", 1)),
        "known_max": int(getattr(cfg, "SERIAL_END", getattr(cfg, "SERIAL_START", 1))),
        "count": 0,
    }


def category_of(filename):
    n = filename.lower()
    if n.startswith("history-repair_") and n.endswith(".xlsx"):
        return "Repair"
    if re.match(r"^part \d{3}v\d+\.xlsx$", n):
        return "Part"
    if re.match(r"^vin \d{3}v\d+\.xlsx$", n):
        return "Process"
    return None


# ====================================================================== LOCAL
class LocalDrive:
    """Google Drive for Desktop: folder Drive tampil sebagai folder biasa (mis. G:\\)."""

    def __init__(self, cfg, interactive=True, **_):
        self.c = cfg
        self.interactive = interactive
        self.roots = {k: Path(v) for k, v in cfg.DRIVE_LOCAL_FOLDERS.items()}
        for k, p in self.roots.items():
            if not p.is_dir():
                raise RuntimeError(f"Folder lokal Drive untuk {k} tidak ditemukan: {p}")

    def list_periods(self, cat):
        return [d.name for d in self.roots[cat].iterdir() if d.is_dir()]

    def resolve_folder(self, cat, label, start, end, create=True, dry_run=False):
        name = P.find_matching(self.list_periods(cat), start, end)
        if name:
            return self.roots[cat] / name, name, False
        if not create:
            return None, None, False
        target = self.roots[cat] / label
        if not dry_run:
            target.mkdir(parents=True, exist_ok=True)
        return target, label, True

    def upload(self, folder, paths, dry_run=False):
        done = []
        for p in paths:
            fname = safe_filename(p.name, allowed_exts=(".xlsx",))
            if not dry_run:
                dest = safe_resolve_under(folder, fname, "upload lokal")
                tmp = safe_resolve_under(folder, fname + ".partial", "upload lokal")
                shutil.copy2(p, tmp)
                tmp.replace(dest)
            done.append(fname)
        return done, []

    def inspect_vin_range(self, wk_start, wk_end, local_hint=0):
        return _resolve_drive_vin_range(
            lambda cat: {d.name: d for d in self.roots[cat].iterdir() if d.is_dir()},
            lambda folder: [f.name for f in folder.iterdir() if f.is_file()],
            wk_start, wk_end, self.c, local_hint=local_hint,
        )


# ====================================================================== BROWSER
class BrowserDrive:
    def __init__(self, cfg, page, interactive=True, err_dir=None, net=None):
        self.c = cfg
        self.sess = page   # BrowserSession (atau Page biasa)
        self.interactive = interactive
        self.err_dir = Path(err_dir) if err_dir else Path(".")
        self.net = net
        self.cat_ids = dict(cfg.DRIVE_CATEGORY_FOLDER_IDS)

    @property
    def page(self):
        return self.sess.page if hasattr(self.sess, "ctx") else self.sess

    # ------------------------------------------------------------ navigasi
    def folder_url(self, fid):
        clean_id = sanitize_token(fid, "Google Drive Folder ID")
        url = self.c.DRIVE_FOLDER_URL.format(id=clean_id)
        return validate_https_url(url, "DRIVE_FOLDER_URL", allowed_hosts={"drive.google.com"})

    def ensure_google_login(self, fid=None):
        page = self.page
        for _ in range(3):
            if not google_signed_out(page):
                return
            safe_screenshot(page, self.err_dir / "drive_belum_login.png")
            pause_for_user("Browser program BELUM login Google (Drive tampil mode publik dengan tombol 'Sign in'). "
                           "Klik 'Sign in' di jendela browser program, login akun yang punya akses folder "
                           "& spreadsheet. Jika Google menolak, tutup program lalu "
                           "pakai setup_login_google.bat.", self.interactive)
            if fid:
                page.goto(self.folder_url(fid), wait_until="domcontentloaded")
                self._wait_list()
        if google_signed_out(page):
            raise RuntimeError("Browser program belum login Google. Jalankan login.bat (atau setup_login_google.bat), "
                               "login, lalu ulangi.")

    def open_folder(self, fid):
        url = self.folder_url(fid)
        for attempt in range(2):
            page = self.page
            try:
                page.goto(url, wait_until="domcontentloaded")
                time.sleep(1)
                if fid not in page.url and "accounts.google.com" not in page.url:
                    page.goto(url, wait_until="domcontentloaded")
                self._wait_list()
                self.ensure_google_login(fid)
                return
            except Exception as e:
                if attempt == 0 and self.net is not None and is_network_error(e):
                    self.net.recover_if_needed("Drive open_folder")
                    continue
                raise

    def _main(self):
        main = self.page.locator('[role="main"]')
        return main.first if main.count() > 0 else self.page.locator("body")

    def _wait_list(self):
        """Tunggu daftar file selesai dimuat (ada item, atau folder memang kosong)."""
        page = self.page
        t_end = time.time() + self.c.TIMEOUT_PAGE
        last = -1
        stable = 0
        while time.time() < t_end:
            n = self._main().locator("[data-id]").count()
            if n == last:
                stable += 1
                if stable >= 3 and (n > 0 or time.time() > t_end - self.c.TIMEOUT_PAGE + 6):
                    break
            else:
                stable = 0
            last = n
            time.sleep(0.7)
        try:
            page.wait_for_load_state("networkidle", timeout=4 * MS)
        except PWTimeout:
            pass

    _FIND_SCROLLER = """(el) => {
        document.querySelectorAll('[data-aas-scroller]').forEach(x => x.removeAttribute('data-aas-scroller'));
        let e = el;
        while (e && e !== document.body) {
            const s = getComputedStyle(e);
            if ((s.overflowY === 'auto' || s.overflowY === 'scroll') && e.scrollHeight > e.clientHeight + 5) {
                e.setAttribute('data-aas-scroller', '1'); return true;
            }
            e = e.parentElement;
        }
        return false;
    }"""
    _SCROLLER = "(document.querySelector('[data-aas-scroller]') || document.scrollingElement)"

    def items(self, scroll=True):
        """Daftar (data_id, [baris teks]) di folder yang terbuka.
        Daftar Drive TERVIRTUALISASI: hanya baris yang terlihat yang ada di halaman, jadi baris
        dikumpulkan sedikit demi sedikit sambil scroll dari atas sampai bawah."""
        page = self.page
        rows = self._main().locator("[data-id]")
        seen = {}

        def collect():
            new = 0
            for i in range(rows.count()):
                r = rows.nth(i)
                try:
                    did = r.get_attribute("data-id", timeout=1000)
                    if not did or did in seen:
                        continue
                    txt = r.inner_text(timeout=1500)
                except Exception:
                    continue
                lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
                if lines:
                    seen[did] = lines
                    new += 1
            return new

        if not scroll or rows.count() == 0:
            collect()
            return list(seen.items())
        try:
            rows.first.evaluate(self._FIND_SCROLLER)
            page.evaluate(f"() => {{ {self._SCROLLER}.scrollTop = 0; }}")
        except Exception:
            pass
        time.sleep(0.6)
        stuck = 0
        for _ in range(400):
            collect()
            try:
                before, after = page.evaluate(
                    f"() => {{ const e = {self._SCROLLER}; const b = e.scrollTop;"
                    f" e.scrollTop = b + Math.max(200, e.clientHeight * 0.7); return [b, e.scrollTop]; }}")
            except Exception:
                page.mouse.wheel(0, 1500)
                before, after = 0, 1
            time.sleep(0.45)
            if after <= before:
                stuck += 1
                time.sleep(1.0)   # beri waktu Drive memuat halaman berikutnya
                if stuck >= 2:
                    collect()
                    break
            else:
                stuck = 0
        return list(seen.items())

    def names(self, scroll=True):
        return [ln for _, lines in self.items(scroll) for ln in lines]

    def count_exact(self, filename, scroll=True):
        return sum(1 for _, lines in self.items(scroll) if filename in lines)

    # ------------------------------------------------------------ folder periode
    def list_periods(self, cat):
        self.open_folder(self.cat_ids[cat])
        res = {}
        for did, lines in self.items():
            for ln in lines:
                if P.parse_period(ln):
                    res[ln] = did
                    break
        return res

    def _find_new_button(self):
        page = self.page
        txt = re.compile(r"^\s*\+?\s*(Baru|New)\s*$", re.I)
        return first_present(
            visible(page.locator('[guidedhelpid="new_menu_button"]')),
            visible(page.get_by_role("button", name=re.compile(r"^\s*\+?\s*(Baru|New)\b", re.I))),
            visible(page.locator('button, [role="button"]').filter(has_text=txt)),
            visible(page.get_by_text(txt)),
        )

    def _click_new(self):
        btn = self._find_new_button()
        if btn is None:
            raise RuntimeError("Tombol 'Baru' di Google Drive tidak ditemukan")
        btn.click()
        time.sleep(0.8)

    def _menu_item(self, words):
        """Item menu 'Baru'. Label aslinya memuat shortcut, mis. 'Upload file  Alt+C lalu U'."""
        pat = re.compile(r"^\s*(" + "|".join(re.escape(w) for w in words) + r")\b", re.I)
        return first_present(
            visible(self.page.get_by_role("menuitem", name=pat)),
            visible(self.page.locator('[role="menuitem"], [role="option"], li').filter(has_text=pat)),
        )

    def _focus_page(self):
        page = self.page
        try:
            page.keyboard.press("Escape")
            # pindahkan fokus ke halaman tanpa mengklik apa pun (aman dari tombol/panel Drive)
            page.evaluate("() => { if (document.activeElement) document.activeElement.blur(); document.body.focus(); }")
        except Exception:
            pass
        time.sleep(0.3)

    def _dump_buttons(self, tag):
        """Simpan nama tombol/menu yang terlihat, untuk diagnosis kalau tampilan Drive berubah."""
        try:
            names = self.page.evaluate("""() => Array.from(document.querySelectorAll('button,[role=button],[role=menuitem]'))
                .filter(e => e.offsetParent).slice(0, 80)
                .map(e => (e.getAttribute('aria-label') || '') + ' | ' + (e.innerText || '').trim().slice(0, 60)
                     + ' | ' + (e.getAttribute('guidedhelpid') || ''))""")
            (self.err_dir / f"{tag}_tombol.txt").write_text("\n".join(names), encoding="utf-8")
        except Exception:
            pass
        safe_screenshot(self.page, self.err_dir / f"{tag}.png")

    def create_folder(self, cat, name):
        page = self.page
        self.open_folder(self.cat_ids[cat])
        try:
            opened = False
            try:
                self._click_new()
                item = self._menu_item(["Folder baru", "New folder", "Folder"])
                if item is not None:
                    item.click()
                    opened = True
            except Exception:
                pass
            if not opened:  # cadangan: shortcut Drive "Alt+C lalu F"
                self._focus_page()
                page.keyboard.press("Alt+C")
                time.sleep(0.5)
                page.keyboard.press("f")
            dlg = visible(page.locator('[role="dialog"]')).last
            dlg.wait_for(timeout=8 * MS)
            box = dlg.locator("input").first
            box.fill(name)
            create = first_present(
                dlg.get_by_role("button", name=rx("Buat", "Create")),
                dlg.get_by_text(rx("Buat", "Create")),
            )
            if create is None:
                box.press("Enter")
            else:
                create.click()
            time.sleep(2)
        except Exception as e:
            safe_screenshot(page, self.err_dir / f"drive_create_{cat}.png")
            log(f"   ! Gagal membuat folder otomatis: {str(e).splitlines()[0]}")
            pause_for_user(f"Buat folder '{name}' di dalam folder Drive '{cat}' secara manual.", self.interactive)
        periods = self.list_periods(cat)
        if name not in periods:
            raise RuntimeError(f"Folder '{name}' tidak muncul di {cat} setelah dibuat")
        return periods[name]

    def resolve_folder(self, cat, label, start, end, create=True, dry_run=False):
        """Return (folder_id, nama_folder, dibuat_baru)."""
        periods = self.list_periods(cat)
        name = P.find_matching(list(periods), start, end)
        if name:
            return periods[name], name, False
        if not create:
            return None, None, False
        if dry_run:
            return None, label, True
        log(f"   Folder periode '{label}' belum ada di {cat} -> membuat folder baru")
        return self.create_folder(cat, label), label, True

    # ------------------------------------------------------------ upload
    def _handle_duplicate_dialog(self):
        """Dialog 'Opsi upload' muncul kalau ada file bernama sama -> pilih 'Ganti'."""
        page = self.page
        dlg = visible(page.locator('[role="dialog"], [role="alertdialog"]')).filter(
            has_text=re.compile(r"(Opsi upload|Upload options|Ganti|Replace)", re.I))
        if dlg.count() == 0:
            return False
        d = dlg.last
        opt = first_present(
            d.get_by_role("radio", name=re.compile(r"(Ganti|Replace)", re.I)),
            d.get_by_text(re.compile(r"(Ganti file|Replace existing)", re.I)),
        )
        if opt is not None:
            opt.click()
        ok = first_present(d.get_by_role("button", name=rx("Upload", "Unggah", "Ok", "Oke")))
        if ok is not None:
            ok.click()
        log("   Drive: file bernama sama yang belum [LOADED] ditemukan -> diganti dengan versi baru")
        time.sleep(1)
        return True

    def _open_file_chooser(self, paths):
        page = self.page
        files = [str(p) for p in paths]
        errors = []
        # Cara 1: tombol Baru -> Upload file
        try:
            self._click_new()
            item = self._menu_item(["Upload file", "File upload", "Unggah file", "Upload berkas"])
            if item is None:
                raise RuntimeError("item menu 'Upload file' tidak ditemukan")
            with page.expect_file_chooser(timeout=10 * MS) as fc:
                item.click()
            fc.value.set_files(files)
            return
        except Exception as e:
            errors.append(f"menu: {str(e).splitlines()[0][:120]}")
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
        # Cara 2: shortcut Drive "Alt+C lalu U" (tertera di menu Baru)
        for attempt in range(2):
            try:
                self._focus_page()
                with page.expect_file_chooser(timeout=8 * MS) as fc:
                    page.keyboard.press("Alt+C")
                    time.sleep(0.6)
                    page.keyboard.press("u")
                fc.value.set_files(files)
                if errors:
                    log("   (dialog upload dibuka lewat shortcut Alt+C lalu U)")
                return
            except Exception as e:
                errors.append(f"shortcut: {str(e).splitlines()[0][:120]}")
        self._dump_buttons("drive_upload_menu")
        raise RuntimeError("Dialog upload Drive tidak bisa dibuka (" + "; ".join(errors) + "). "
                           "Lihat _errors\\drive_upload_menu.png & drive_upload_menu_tombol.txt")

    def upload(self, fid, paths, dry_run=False):
        """Upload ke folder fid. Return (berhasil, gagal).
        Berhasil = nama file terlihat di folder setelah upload benar-benar selesai."""
        if dry_run or not paths:
            return [p.name for p in paths], []
        page = self.page
        self.open_folder(fid)
        pending = list(paths)
        ok_names = []
        max_attempt = 3
        for attempt in range(1, max_attempt + 1):
            bs = self.c.DRIVE_UPLOAD_BATCH
            for i in range(0, len(pending), bs):
                chunk = pending[i:i + bs]
                for t in range(2):
                    self._open_file_chooser(chunk)
                    res = self._wait_uploaded(chunk)
                    if res != "nostart":
                        break
                    log("   ! Upload tidak mulai setelah file dipilih -> buka dialog upload lagi")
                # muat ulang HANYA setelah upload selesai (memuat ulang saat upload berjalan = upload terputus)
                page.reload(wait_until="domcontentloaded")
                time.sleep(1)
                self._wait_list()
            present = set(self.names())
            ok_names += [p.name for p in pending if p.name in present]
            pending = [p for p in pending if p.name not in present]
            if not pending:
                break
            if attempt < max_attempt:
                log(f"   ! {len(pending)} file belum ada di Drive -> upload ulang file itu saja "
                    f"(percobaan {attempt + 1}/{max_attempt}): {', '.join(p.name for p in pending[:5])}"
                    f"{' ...' if len(pending) > 5 else ''}")
        return ok_names, [p.name for p in pending]

    _RE_DONE = re.compile(r"(\d+)\s+(upload|unggahan|item|file)\w*\s+(selesai|complete|berhasil)", re.I)
    _RE_DONE1 = re.compile(r"\b(upload selesai|upload complete|unggahan selesai)\b", re.I)
    _RE_PROG = re.compile(r"(mengupload|uploading|tersisa|remaining|memulai|starting|menyiapkan|preparing|"
                          r"sedang mengunggah|mengunggah)", re.I)

    def _wait_uploaded(self, chunk):
        """Tunggu sampai panel upload Drive menyatakan selesai. Return 'done' | 'quiet' | 'nostart' | 'timeout'."""
        page = self.page
        n = len(chunk)
        timeout = self.c.DRIVE_UPLOAD_BASE_TIMEOUT + self.c.DRIVE_UPLOAD_PER_FILE_SEC * n
        t0 = time.time()
        started, quiet, last_note, tick = False, 0, 0, 0
        while time.time() - t0 < timeout:
            self._handle_duplicate_dialog()
            try:
                body = page.locator("body").inner_text(timeout=3000)
            except Exception:
                body = ""
            done = max([int(m.group(1)) for m in self._RE_DONE.finditer(body)] or [0])
            el = time.time() - t0
            status_line(f"Upload Drive {format_bar(min(done, n), n)} | {el:.0f}/{timeout:.0f} dtk {spinner_char(tick)}")
            tick += 1
            if done >= n or (n == 1 and self._RE_DONE1.search(body)):
                clear_status_line()
                time.sleep(3)
                return "done"
            if self._RE_PROG.search(body):
                started, quiet = True, 0
            else:
                quiet += 1
            if not started and el > 25:
                clear_status_line()
                return "nostart"
            # cadangan bila teks "selesai" berbeda: sudah mulai lalu tidak ada tanda proses selama ~10 dtk
            if started and quiet >= 5:
                clear_status_line()
                time.sleep(2)
                return "quiet"
            if el - last_note >= 30:
                log(f"   ... menunggu upload {n} file selesai ({el:.0f} dtk)")
                last_note = el
            time.sleep(2)
        clear_status_line()
        safe_screenshot(page, self.err_dir / "drive_upload_timeout.png")
        log(f"   ! Batas waktu tunggu upload ({timeout:.0f} dtk) habis, lanjut verifikasi")
        return "timeout"

    def inspect_vin_range(self, wk_start, wk_end, local_hint=0):
        def read_names(fid):
            self.open_folder(fid)
            return self.names(scroll=True)

        return _resolve_drive_vin_range(self.list_periods, read_names, wk_start, wk_end, self.c, local_hint=local_hint)


def make_drive(cfg, page, interactive, err_dir, net=None):
    if cfg.DRIVE_MODE == "local":
        return LocalDrive(cfg, interactive=interactive)
    return BrowserDrive(cfg, page, interactive=interactive, err_dir=err_dir, net=net)
