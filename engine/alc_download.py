"""
TAHAP 1 - Download 3 file per VIN dari ALC (Analytics & Reports > VIN Traceability).
Logika sama dengan ALC Downloader yang sudah terbukti di 296 VIN, ditambah:
  - fallback prefix VIN (mis. AVJ model year 2027 <-> ATJ 2026)
  - hasil per VIN dikembalikan ke orkestrator untuk tahap upload
"""
import csv
import re
import time
from datetime import datetime

from playwright.sync_api import TimeoutError as PWTimeout

from engine.common import (MS, log, first_present, visible, safe_screenshot, is_closed_error,
                           validate_https_url, same_origin, sanitize_token, safe_filename,
                           safe_resolve_under, verify_xlsx_bytes, sanitize_csv_cell,
                           format_bar, status_line, clear_status_line, spinner_char)
from engine.network import is_network_error

RE_DOWNLOAD = re.compile(r"^\s*Download\s*$", re.I)
RE_EXPORT = re.compile(r"^\s*Export\s*$", re.I)
RE_LOGIN = re.compile(r"^\s*log\s*in\s*$", re.I)
TRIGGER_XPATH = ("[self::select or @role='combobox' or @aria-haspopup='listbox' "
                 "or @aria-haspopup='true' or self::button or self::input]")


def code_of(vin):
    return vin[-3:]


class VinNotFound(LookupError):
    pass


class AlcDownloader:
    def __init__(self, cfg, page, password, out_dir, net=None):
        self.c = cfg
        self.sess = page   # BrowserSession (atau Page biasa)
        self.password = password
        self.out = out_dir
        self.net = net
        self.err_dir = out_dir / "_errors"
        self.err_dir.mkdir(parents=True, exist_ok=True)
        base = validate_https_url(cfg.ALC_BASE_URL, "ALC_BASE_URL").rstrip("/")
        self.base_url = base
        self.vin_page = f"{base}/app/analytics/vin-traceability"
        self.login_page = f"{base}/auth/login"
        self.prefixes = [sanitize_token(p, "VIN_PREFIX") for p in cfg.VIN_PREFIXES]

    @property
    def page(self):
        return self.sess.page if hasattr(self.sess, "ctx") else self.sess

    # ------------------------------------------------------------ nama file
    def vin_filename(self, vin):
        return self.c.VIN_FILE_PATTERN.format(code=code_of(vin), vin=vin)

    def part_filename(self, vin):
        return self.c.PART_FILE_PATTERN.format(code=code_of(vin), vin=vin)

    def repair_file(self, serial6):
        hits = sorted(self.out.glob(f"history-repair_*{serial6}_*.xlsx"))
        return hits[-1] if hits else None

    def files_for(self, serial6):
        """File lokal milik satu serial VIN (apa pun prefix-nya)."""
        code = serial6[-3:]
        vin_f = self.out / self.c.VIN_FILE_PATTERN.format(code=code, vin=serial6)
        part_f = self.out / self.c.PART_FILE_PATTERN.format(code=code, vin=serial6)
        return {"vin": vin_f if vin_f.exists() else None,
                "part": part_f if part_f.exists() else None,
                "repair": self.repair_file(serial6)}

    # ------------------------------------------------------------ util
    def settle(self, sec=None):
        try:
            self.page.wait_for_load_state("networkidle", timeout=5 * MS)
        except PWTimeout:
            pass
        time.sleep(self.c.TAB_SETTLE_SEC if sec is None else sec)

    def close_overlays(self):
        try:
            self.page.keyboard.press("Escape")
            time.sleep(0.2)
        except Exception:
            pass

    # ------------------------------------------------------------ login
    def is_login_page(self):
        if "/auth/login" in self.page.url:
            return True
        try:
            return self.page.locator('input[type="password"]').first.is_visible()
        except Exception:
            return False

    def login(self):
        page = self.page
        log("Login ke ALC...")
        if not self.is_login_page():
            page.goto(self.login_page, wait_until="domcontentloaded")
        if not same_origin(page.url, self.base_url):
            raise RuntimeError(f"Redirect mencurigakan saat login ALC: {page.url[:120]}")
        if not self.c.ALC_EMAIL:
            raise RuntimeError("ALC_EMAIL belum diisi (periksa file .env / config.py).")
        pwd_box = page.locator('input[type="password"]').first
        pwd_box.wait_for(timeout=self.c.TIMEOUT_PAGE * MS)
        time.sleep(0.5)
        if not same_origin(page.url, self.base_url):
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
        email_box.fill(self.c.ALC_EMAIL)
        pwd_box.fill(self.password)
        page.get_by_role("button", name=RE_LOGIN).first.click()
        try:
            page.wait_for_url(lambda u: "/auth/login" not in u, timeout=self.c.TIMEOUT_PAGE * MS)
        except PWTimeout:
            raise RuntimeError("Login ALC gagal - cek email/password atau koneksi jaringan.")
        log("Login ALC berhasil.")

    def wait_page_ready(self, target, timeout):
        pwd = self.page.locator('input[type="password"]')
        try:
            target.or_(pwd).first.wait_for(timeout=timeout)
        except PWTimeout:
            pass
        time.sleep(1.0)

    def ensure_logged_in(self):
        page = self.page
        for _ in range(3):
            page.goto(self.vin_page, wait_until="domcontentloaded")
            self.wait_page_ready(page.get_by_placeholder("Input VIN"), self.c.TIMEOUT_PAGE * MS)
            if self.is_login_page():
                self.login()
                continue
            if page.get_by_placeholder("Input VIN").count() > 0:
                return
        raise RuntimeError("Tidak bisa masuk ke halaman VIN Traceability ALC setelah login.")

    def _confirm_not_found(self, info, not_found):
        """Tunggu sebentar hingga request API SPA selesai sebelum memastikan VIN benar-benar tidak ada."""
        if info.is_visible():
            return False
        if not not_found.is_visible():
            return False
        try:
            self.page.wait_for_load_state("networkidle", timeout=4 * MS)
        except PWTimeout:
            pass
        if info.is_visible():
            return False
        try:
            info.wait_for(timeout=2500)
            return False
        except PWTimeout:
            pass
        return not info.is_visible() and not_found.is_visible()

    # ------------------------------------------------------------ buka VIN
    def _open_exact(self, vin):
        vin = sanitize_token(vin, "VIN")
        page = self.page
        url = f"{self.vin_page}?vin={vin}"
        info = page.get_by_text("Vehicle Information", exact=True)
        not_found = page.get_by_text(re.compile(r"^\s*VIN\s+not\s+found\s*$", re.I)).first
        ready_target = info.or_(not_found)
        for _ in range(3):
            page.goto(url, wait_until="domcontentloaded")
            self.wait_page_ready(ready_target, 10 * MS)
            if self.is_login_page():
                self.login()
                continue
            if self._confirm_not_found(info, not_found):
                raise VinNotFound(f"VIN {vin} tidak ditemukan (VIN not found)")
            if not info.is_visible():
                box = page.get_by_placeholder("Input VIN")
                if box.count() == 0:
                    raise RuntimeError("Kolom pencarian VIN tidak ditemukan")
                box.first.fill(vin)
                page.get_by_role("button", name="Search", exact=True).first.click()
                self.wait_page_ready(ready_target, self.c.TIMEOUT_SEARCH * MS)
                if self.is_login_page():
                    self.login()
                    continue
                if self._confirm_not_found(info, not_found):
                    raise VinNotFound(f"VIN {vin} tidak ditemukan (VIN not found)")
                if not info.is_visible():
                    raise VinNotFound(f"VIN {vin} tidak ditemukan / data tidak muncul")
            self.settle()
            return
        raise RuntimeError("Sesi ALC selalu kembali ke halaman login")

    def open_vin(self, serial6):
        """Coba setiap prefix; prefix yang berhasil dipindah ke depan untuk VIN berikutnya."""
        last_err = None
        for pref in list(self.prefixes):
            vin = f"{pref}{serial6}"
            try:
                self._open_exact(vin)
                if self.prefixes[0] != pref:
                    self.prefixes.remove(pref)
                    self.prefixes.insert(0, pref)
                return vin
            except VinNotFound as e:
                last_err = e
        raise VinNotFound(f"Serial {serial6} tidak ditemukan dengan prefix {', '.join(self.c.VIN_PREFIXES)}") \
            from last_err

    # ------------------------------------------------------------ download
    def grab(self, click_fn, final_name=None):
        page = self.page
        with page.expect_download(timeout=self.c.TIMEOUT_DOWNLOAD * MS) as info:
            click_fn()
        dl = info.value
        err = dl.failure()
        if err:
            raise RuntimeError(f"Download gagal: {err}")
        suggested = safe_filename(dl.suggested_filename, allowed_exts=(".xlsx",))
        name = safe_filename(final_name, allowed_exts=(".xlsx",)) if final_name else suggested
        dest = safe_resolve_under(self.out, name, "file download")
        tmp = safe_resolve_under(self.out, name + ".tmp", "file download")
        dl.save_as(str(tmp))
        try:
            verify_xlsx_bytes(tmp)
        except Exception:
            tmp.unlink(missing_ok=True)
            raise
        tmp.replace(dest)
        return name

    def click_tab(self, name):
        page = self.page
        self.close_overlays()
        tab = first_present(
            page.get_by_role("tab", name=name, exact=True),
            page.get_by_role("button", name=name, exact=True),
            page.get_by_text(name, exact=True),
        )
        if tab is None:
            raise RuntimeError(f"Tab '{name}' tidak ditemukan")
        tab.click()
        self.settle()

    def dl_vin_process(self, vin):
        page = self.page
        self.close_overlays()
        page.get_by_role("button", name=RE_DOWNLOAD).first.click()
        item = visible(page.get_by_text("Export Excel", exact=True)).first
        item.wait_for(timeout=10 * MS)
        return self.grab(item.click, self.vin_filename(vin))

    def dl_part(self, vin):
        page = self.page
        self.click_tab("Part Traceability")
        btn = visible(page.get_by_role("button", name="Export Excel", exact=True)
                      .or_(page.get_by_text("Export Excel", exact=True))).first
        try:
            btn.wait_for(timeout=self.c.TIMEOUT_PART_BUTTON * MS)
        except PWTimeout:
            raise RuntimeError("Tombol Export Excel di tab Part Traceability tidak muncul "
                               f"dalam {self.c.TIMEOUT_PART_BUTTON} detik")
        return self.grab(btn.click, self.part_filename(vin))

    def _find_trigger(self, popover, label, index):
        xp = (f"xpath=.//*[normalize-space(text())='{label}' or "
              f"(starts-with(normalize-space(.),'{label}') and string-length(normalize-space(.)) <= {len(label) + 2})]"
              f"/following::*{TRIGGER_XPATH}[1]")
        cand = popover.locator(xp)
        if cand.count() > 0:
            return cand.first
        combos = popover.get_by_role("combobox")
        if combos.count() > index:
            return combos.nth(index)
        return None

    @staticmethod
    def _trigger_text(el):
        try:
            tag = el.evaluate("e => e.tagName")
            if tag == "SELECT":
                return el.evaluate("e => e.options[e.selectedIndex] ? e.options[e.selectedIndex].text : ''")
            if tag == "INPUT":
                return el.input_value()
            return el.inner_text()
        except Exception:
            return ""

    def _dump(self, popover, name):
        try:
            (self.err_dir / f"{name}.html").write_text(popover.evaluate("e => e.outerHTML"), encoding="utf-8")
        except Exception:
            pass
        safe_screenshot(self.page, self.err_dir / f"{name}.png")

    def ensure_select(self, popover, label, index, value):
        page = self.page
        el = self._find_trigger(popover, label, index)
        if el is None:
            self._dump(popover, f"dropdown_{label}")
            raise RuntimeError(f"Dropdown '{label}' tidak ditemukan")
        if value.lower() in self._trigger_text(el).lower():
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
            else:
                page.keyboard.type(value)
                page.keyboard.press("Enter")
            time.sleep(0.4)
        if value.lower() not in self._trigger_text(el).lower():
            self._dump(popover, f"dropdown_{label}")
            raise RuntimeError(f"Gagal memilih '{value}' di dropdown '{label}' "
                               f"(terbaca: '{self._trigger_text(el).strip()}')")

    def dl_repair(self, vin):
        page = self.page
        self.click_tab("History Repair")
        export_btn = visible(page.get_by_role("button", name=RE_EXPORT)).first
        export_btn.wait_for(timeout=10 * MS)
        export_btn.click()
        popover = (page.locator("div")
                   .filter(has_text="Format")
                   .filter(has_text="Category")
                   .filter(has=page.get_by_role("button", name=RE_DOWNLOAD))
                   .last)
        popover.wait_for(timeout=10 * MS)
        self.ensure_select(popover, "Format", 0, "Excel")
        self.ensure_select(popover, "Category", 1, "Defect Item")
        dl_btn = popover.get_by_role("button", name=RE_DOWNLOAD).last
        return self.grab(dl_btn.click)

    # ------------------------------------------------------------ per VIN
    def _clear_repair_files(self, serial6):
        for old in self.out.glob(f"history-repair_*{serial6}_*.xlsx"):
            try:
                old.unlink()
            except Exception:
                pass

    def process_serial(self, serial6, replace=False):
        if replace:
            need = ["vin", "part", "repair"]
        else:
            have = self.files_for(serial6)
            need = [k for k in ("vin", "part", "repair") if have[k] is None]
            if not need:
                return "SKIP", "sudah lengkap"
        vin = self.open_vin(serial6)
        if replace:
            self._clear_repair_files(serial6)
        steps = {"vin": self.dl_vin_process, "part": self.dl_part, "repair": self.dl_repair}
        got, errs = [], []
        for k in need:
            status_line(f"Mengunduh serial {serial6} ({k})...")
            try:
                got.append(steps[k](vin))
            except Exception as e:
                if is_closed_error(e):
                    raise
                errs.append(f"{k}: {str(e).splitlines()[0][:150]}")
                safe_screenshot(self.page, self.err_dir / f"{vin}_{k}.png")
                self.close_overlays()
        if errs:
            raise RuntimeError(f"berhasil [{' | '.join(got) or '-'}] gagal [{'; '.join(errs)}]")
        return "OK", " | ".join(got)

    def _attempt_serial(self, s, replace=False):
        """Jalankan download + retry untuk satu serial. Return (status, note, not_found_bool)."""
        status, note, not_found = "FAIL", "", False
        for attempt in range(1, self.c.MAX_RETRY + 2):
            try:
                status, note = self.process_serial(s, replace=replace)
                return status, note, False
            except Exception as e:
                note = f"{type(e).__name__}: {str(e).splitlines()[0][:220]}"
                if is_closed_error(e) and hasattr(self.sess, "restart"):
                    self.sess.restart()
                    try:
                        self.ensure_logged_in()
                    except Exception as e2:
                        note += f" | login ulang gagal: {str(e2)[:80]}"
                    if attempt <= self.c.MAX_RETRY:
                        continue
                safe_screenshot(self.page, self.err_dir / f"{s}_try{attempt}.png")
                if isinstance(e, VinNotFound):
                    not_found = True
                    break  # semua prefix sudah dicoba, tidak perlu retry
                if self.net is not None and is_network_error(e):
                    self.net.recover_if_needed(f"serial {s}")
                if attempt <= self.c.MAX_RETRY:
                    log(f"   ! {s} gagal (percobaan {attempt}): {note} -> ulangi")
                    time.sleep(2)
        return status, note, not_found

    @staticmethod
    def _write_csv_row(w, fh, s, status, note):
        w.writerow([datetime.now().isoformat(timespec="seconds"),
                    sanitize_csv_cell(s), sanitize_csv_cell(status), sanitize_csv_cell(note)])
        fh.flush()

    def run(self, serials, replace=False):
        """Download semua serial. Return dict serial -> status."""
        log_path = self.out / "log_download.csv"
        new = not log_path.exists()
        results = {}
        t0 = time.time()
        self.ensure_logged_in()
        with open(log_path, "a", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            if new:
                w.writerow(["waktu", "serial", "status", "keterangan"])
            total = len(serials)
            for i, s in enumerate(serials, 1):
                status_line(f"{format_bar(i - 1, total)} Mengunduh serial {s}...")
                status, note, _ = self._attempt_serial(s, replace=replace)
                results[s] = (status, note)
                self._write_csv_row(w, fh, s, status, note)
                eta = (time.time() - t0) / i * (total - i) / 60
                log(f"{format_bar(i, total)} {s} {status} - {note} | ETA ~{eta:.0f} mnt")
        clear_status_line()
        return results

    def run_auto(self, start_serial, known_max, stop_after_misses=3, max_probe=200, replace=True):
        """Download dari start_serial s/d known_max, lalu scan maju sampai N serial berturut-turut tidak ada.
        Return (results_dict, discovered_serials_list)."""
        width = int(self.c.SERIAL_WIDTH)
        log_path = self.out / "log_download.csv"
        new = not log_path.exists()
        results = {}
        discovered = []
        t0 = time.time()
        self.ensure_logged_in()

        with open(log_path, "a", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            if new:
                w.writerow(["waktu", "serial", "status", "keterangan"])

            # Fase 1: range yang sudah diketahui ada di Drive (start_serial .. known_max)
            known_list = [f"{n:0{width}d}" for n in range(start_serial, known_max + 1)] if start_serial <= known_max else []
            known_total = len(known_list)
            for i, s in enumerate(known_list, 1):
                status_line(f"{format_bar(i - 1, known_total)} Mengunduh serial {s}...")
                status, note, _ = self._attempt_serial(s, replace=replace)
                results[s] = (status, note)
                discovered.append(s)
                self._write_csv_row(w, fh, s, status, note)
                eta = (time.time() - t0) / i * (known_total - i) / 60
                log(f"{format_bar(i, known_total)} {s} {status} - {note} | ETA ~{eta:.0f} mnt")

            # Fase 2: probe maju mencari VIN baru setelah known_max
            probe_start = max(start_serial, known_max + 1)
            misses = 0
            pending_misses = []
            last_found = known_list[-1] if known_list else None
            log(f"Auto-scan VIN baru mulai dari serial {probe_start:0{width}d} "
                f"(berhenti setelah {stop_after_misses}x berturut-turut tidak ditemukan)...")
            for offset in range(max_probe):
                s = f"{probe_start + offset:0{width}d}"
                status_line(f"[probe +{offset + 1}] {spinner_char(offset)} Memeriksa serial {s}...")
                status, note, not_found = self._attempt_serial(s, replace=replace)
                if not_found:
                    misses += 1
                    pending_misses.append((s, note))
                    log(f"[probe +{offset + 1}] {s} TIDAK ADA ({misses}/{stop_after_misses})")
                    if misses >= stop_after_misses:
                        for ms, mnote in pending_misses:
                            self._write_csv_row(w, fh, ms, "END", mnote)
                        log(f"Auto-scan selesai: {stop_after_misses} serial berturut-turut tidak ditemukan"
                            + (f" (VIN terakhir ditemukan: {last_found})" if last_found else ""))
                        break
                    continue

                # Jika sebelumnya ada miss yang ternyata hanya celah sebelum VIN valid, catat sebagai FAIL
                for ms, mnote in pending_misses:
                    results[ms] = ("FAIL", mnote)
                    discovered.append(ms)
                    self._write_csv_row(w, fh, ms, "FAIL", mnote)
                pending_misses.clear()
                misses = 0
                last_found = s
                results[s] = (status, note)
                discovered.append(s)
                self._write_csv_row(w, fh, s, status, note)
                log(f"[probe +{offset + 1}] {s} {status} - {note}")
            else:
                for ms, mnote in pending_misses:
                    self._write_csv_row(w, fh, ms, "END", mnote)
                log(f"Auto-scan mencapai batas AUTO_MAX_PROBE_VINS={max_probe}")

        clear_status_line()
        return results, discovered
