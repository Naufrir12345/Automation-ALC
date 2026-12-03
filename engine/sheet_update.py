"""
TAHAP 3 - Update spreadsheet ALC_Recap_VIN lewat menu Apps Script "ALC Recap".

Alur:
  1. Buka spreadsheet, cari sheet "Data Recap <periode>" yang mencakup minggu target, aktifkan.
  2. Klik ALC Recap > Update Sheet Aktif dari Drive.
  3. Tunggu dialog (script bisa jalan sampai ~6 menit; program TIDAK berhenti selama skrip jalan).
       "Semua file sudah dibaca - klik Update sekali lagi"  -> Oke, lalu klik menu lagi
       "Pratinjau update"                                   -> validasi, lalu "Ya"
       "Update selesai"                                     -> Oke, selesai
  Validasi pratinjau sebelum "Ya":
       - Nama sheet di pratinjau = sheet target
       - Jumlah file di "Sumber" >= jumlah file yang baru di-upload program per kategori
     Kalau tidak cocok -> klik "Tidak" (sheet tidak diubah) dan laporkan.
"""
import re
import time
from pathlib import Path

from playwright.sync_api import TimeoutError as PWTimeout

from engine import period as P
from engine.common import (MS, log, first_present, visible, rx, pause_for_user, safe_screenshot,
                           google_signed_out, validate_https_url,
                           status_line, clear_status_line, spinner_char)
from engine.network import is_network_error

RE_RUNNING = re.compile(r"(Menjalankan skrip|Running script)", re.I)


def classify(text):
    t = " ".join(text.lower().split())
    if "pratinjau update" in t or "lanjutkan menulis" in t or "preview update" in t:
        return "PREVIEW"
    if "update selesai" in t or "update complete" in t:
        return "DONE"
    if re.search(r"(otorisasi|authorization required|memerlukan izin|izin diperlukan)", t):
        return "AUTH"
    if re.search(r"(klik update|update (sekali )?lagi|sudah dibaca|belum diubah|dilanjutkan|lanjutkan dengan klik|klik lagi)", t):
        return "MORE"
    if re.search(r"(tidak ada file|belum ada file|no new file|tidak ada data baru|0 file baru)", t):
        return "NOFILE"
    if re.search(r"(error|gagal|kesalahan|exceeded|melebihi|exception)", t):
        return "ERROR"
    return "UNKNOWN"


def parse_preview(text):
    info = {"sheet": None, "process": None, "part": None, "repair": None,
            "overwrite": "", "new": "", "raw": text}
    m = re.search(r"Sheet\s*:\s*(.+)", text)
    if m:
        info["sheet"] = m.group(1).strip()
    m = re.search(r"Sumber\s*:\s*(\d+)\s*file\s*process\s*,\s*(\d+)\s*file\s*part\s*,\s*(\d+)\s*file\s*repair", text, re.I)
    if m:
        info["process"], info["part"], info["repair"] = map(int, m.groups())
    m = re.search(r"DITIMPA[^(\n]*\((\d+)\)\s*:\s*(.*)", text)
    if m:
        info["overwrite"] = f"{m.group(1)}: {m.group(2).strip()}"
    m = re.search(r"BARU[^(\n]*\((\d+)\)\s*:\s*(.*)", text)
    if m:
        info["new"] = f"{m.group(1)}: {m.group(2).strip()}"
    return info


def norm(s):
    return " ".join((s or "").split()).lower()


class SheetUpdater:
    def __init__(self, cfg, page, interactive=True, err_dir=None, net=None):
        self.c = cfg
        self.sess = page   # BrowserSession (atau Page biasa)
        self.interactive = interactive
        self.err_dir = Path(err_dir) if err_dir else Path(".")
        self.net = net
        self.spreadsheet_url = validate_https_url(
            cfg.SPREADSHEET_URL, "SPREADSHEET_URL", allowed_hosts={"docs.google.com"}
        )

    @property
    def page(self):
        return self.sess.page if hasattr(self.sess, "ctx") else self.sess

    # ------------------------------------------------------------ buka & sheet
    def open(self):
        for attempt in range(2):
            try:
                self._open_once()
                return
            except Exception as e:
                if attempt == 0 and self.net is not None and is_network_error(e):
                    self.net.recover_if_needed("Sheet open")
                    continue
                raise

    def _open_once(self):
        page = self.page
        log("Membuka spreadsheet ALC_Recap_VIN... (biasanya 10-60 detik)")
        page.goto(self.spreadsheet_url, wait_until="domcontentloaded")
        names = self.page.locator(".docs-sheet-tab-name")
        t0 = time.time()
        last_note = 0
        logins = 0
        tick = 0
        while time.time() - t0 < self.c.TIMEOUT_SHEET_LOAD:
            if "accounts.google.com" in page.url:
                clear_status_line()
                logins += 1
                if logins > 3:
                    break
                pause_for_user("Login ke akun Google di jendela browser program ini.", self.interactive)
                page.goto(self.spreadsheet_url, wait_until="domcontentloaded")
                t0 = time.time()
                continue
            try:
                if names.count() > 0 and any(n.strip() for n in names.all_inner_texts()):
                    time.sleep(2)
                    if google_signed_out(page):
                        clear_status_line()
                        logins += 1
                        safe_screenshot(page, self.err_dir / "sheet_belum_login.png")
                        if logins > 3:
                            break
                        pause_for_user("Spreadsheet terbuka TANPA login Google (ada tombol 'Login'/'Sign in'); "
                                       "menu ALC Recap tidak akan muncul. Login di jendela browser program.",
                                       self.interactive)
                        page.goto(self.spreadsheet_url, wait_until="domcontentloaded")
                        t0 = time.time()
                        continue
                    clear_status_line()
                    log(f"Spreadsheet termuat ({len(self.tab_names(False))} sheet, "
                        f"{len(self.tab_names(True))} terlihat).")
                    return
                body = page.locator("body").inner_text(timeout=2000)[:3000]
            except Exception:
                body = ""
            if re.search(r"(Anda memerlukan akses|You need access|Minta akses|Request access)", body, re.I):
                clear_status_line()
                safe_screenshot(page, self.err_dir / "sheet_access.png")
                raise RuntimeError("Akun Google di browser program tidak punya akses ke spreadsheet. "
                                   "Jalankan login.bat dan login dengan akun yang benar.")
            el = time.time() - t0
            status_line(f"Memuat spreadsheet {spinner_char(tick)} ({el:.0f}/{self.c.TIMEOUT_SHEET_LOAD} dtk)...")
            tick += 1
            if el - last_note >= 15:
                log(f"   ... menunggu spreadsheet termuat ({el:.0f} dtk)")
                last_note = el
            time.sleep(1)
        clear_status_line()
        if google_signed_out(page):
            raise RuntimeError("Browser program belum login Google (spreadsheet). Jalankan login.bat, login, lalu ulangi.")
        safe_screenshot(page, self.err_dir / "sheet_load.png")
        raise RuntimeError(f"Spreadsheet tidak termuat dalam {self.c.TIMEOUT_SHEET_LOAD} detik "
                           f"(lihat _errors\\sheet_load.png). URL terakhir: {page.url[:120]}")

    def tab_names(self, visible_only=True):
        loc = self.page.locator(".docs-sheet-tab .docs-sheet-tab-name")
        if not visible_only:
            return [n.strip() for n in loc.all_inner_texts() if n.strip()]
        out = []
        for i in range(loc.count()):
            el = loc.nth(i)
            try:
                if el.evaluate("e => !!(e.closest('.docs-sheet-tab') || e).offsetParent || "
                               "(e.closest('.docs-sheet-tab') || e).getClientRects().length > 0"):
                    t = el.inner_text(timeout=1000).strip()
                    if t:
                        out.append(t)
            except Exception:
                pass
        return out

    def resolve_tab(self, start, end):
        vis = self.tab_names(visible_only=True)
        hit = P.find_matching(vis, start, end, strip_prefix=self.c.SHEET_PREFIX)
        if hit:
            return hit
        return P.find_matching(self.tab_names(visible_only=False), start, end, strip_prefix=self.c.SHEET_PREFIX)

    def active_tab(self):
        loc = self.page.locator(".docs-sheet-active-tab .docs-sheet-tab-name")
        try:
            return loc.first.inner_text(timeout=2000).strip() if loc.count() else None
        except Exception:
            return None

    def activate(self, name):
        page = self.page
        for attempt in range(3):
            tab = page.locator(".docs-sheet-tab").filter(
                has=page.locator(".docs-sheet-tab-name", has_text=re.compile(r"^\s*" + re.escape(name) + r"\s*$")))
            try:
                if tab.count() > 0:
                    tab.first.scroll_into_view_if_needed(timeout=3000)
                    tab.first.click(timeout=5000)
                else:
                    raise RuntimeError("tab tidak ada di bar")
            except Exception:
                # Cadangan: menu "Semua Sheet" (ikon daftar di kiri bawah)
                btn = first_present(page.get_by_role("button", name=re.compile(r"^(Semua Sheet|All Sheets)$", re.I)))
                if btn is not None:
                    btn.click()
                    time.sleep(0.6)
                    item = first_present(visible(page.get_by_role("menuitem", name=re.compile(
                        r"^\s*" + re.escape(name) + r"\s*$"))))
                    if item is not None:
                        item.click()
            time.sleep(1.5)
            act = self.active_tab()
            if act is None or norm(act) == norm(name):
                return
        safe_screenshot(page, self.err_dir / "sheet_activate.png")
        raise RuntimeError(f"Gagal mengaktifkan sheet '{name}' (aktif: '{self.active_tab()}')")

    # ------------------------------------------------------------ menu & dialog
    def click_update_menu(self):
        page = self.page
        menu = visible(page.locator("#docs-menubar").get_by_text("ALC Recap", exact=True)
                       .or_(page.get_by_role("menuitem", name=rx("ALC Recap")))).first
        try:
            menu.wait_for(timeout=self.c.TIMEOUT_CUSTOM_MENU * MS)
        except PWTimeout:
            safe_screenshot(page, self.err_dir / "sheet_menu_missing.png")
            raise RuntimeError("Menu 'ALC Recap' tidak muncul (script belum termuat?)")
        item = visible(page.get_by_role("menuitem", name=re.compile(r"^\s*Update Sheet Aktif dari Drive", re.I))).first
        for _ in range(3):
            menu.click()
            try:
                item.wait_for(timeout=5 * MS)
                item.click()
                return
            except PWTimeout:
                page.keyboard.press("Escape")
                time.sleep(1)
        safe_screenshot(page, self.err_dir / "sheet_menu_item.png")
        raise RuntimeError("Item menu 'Update Sheet Aktif dari Drive' tidak ditemukan")

    def find_dialog(self):
        """Cari dialog modal yang terlihat (halaman utama atau iframe). Return (locator, teks) atau (None, None)."""
        sel = '[role="dialog"], [role="alertdialog"], .modal-dialog'
        for fr in self.page.frames:
            try:
                dl = fr.locator(sel).locator("visible=true")
                n = dl.count()
            except Exception:
                continue
            for i in range(n - 1, -1, -1):
                d = dl.nth(i)
                try:
                    if d.get_by_role("button").count() == 0:
                        continue
                    txt = d.inner_text(timeout=2000).strip()
                except Exception:
                    continue
                # Toast "Menjalankan skrip [Batalkan] [Tutup]" BUKAN dialog hasil -> abaikan,
                # jangan sampai tombol Batalkan tersentuh.
                if not txt or (RE_RUNNING.search(txt) and classify(txt) in ("UNKNOWN", "ERROR")):
                    continue
                return d, txt
        return None, None

    def wait_dialog(self, timeout_sec):
        t0 = time.time()
        last_note = 0
        tick = 0
        while time.time() - t0 < timeout_sec:
            d, txt = self.find_dialog()
            if d is not None:
                clear_status_line()
                return d, txt
            el = time.time() - t0
            status_line(f"Menunggu Apps Script {spinner_char(tick)} ({el:.0f}/{timeout_sec:.0f} dtk)...")
            tick += 1
            if el - last_note >= 30:
                running = False
                try:
                    running = self.page.get_by_text(RE_RUNNING).first.is_visible()
                except Exception:
                    pass
                log(f"   ... menunggu skrip ({el:.0f} dtk){' - skrip masih berjalan' if running else ''}")
                last_note = el
            time.sleep(1.5)
        clear_status_line()
        return None, None

    def press(self, dialog, *labels):
        btn = first_present(dialog.get_by_role("button", name=rx(*labels)))
        if btn is None:
            names = {"Ya": "yes", "Yes": "yes", "Tidak": "no", "No": "no", "Oke": "ok", "OK": "ok"}
            for lb in labels:
                if lb in names and dialog.locator(f'button[name="{names[lb]}"]').count():
                    btn = dialog.locator(f'button[name="{names[lb]}"]').first
                    break
        if btn is None:
            raise RuntimeError(f"Tombol {labels} tidak ditemukan di dialog")
        btn.click()
        time.sleep(1.5)

    # ------------------------------------------------------------ alur utama
    def validate_preview(self, info, target_tab, expected):
        problems = []
        if not info["sheet"]:
            problems.append("nama sheet tidak terbaca di pratinjau")
        elif norm(info["sheet"]) != norm(target_tab) and not P.same_period(info["sheet"], target_tab):
            problems.append(f"sheet di pratinjau '{info['sheet']}' bukan sheet target '{target_tab}'")
        if expected and self.c.STRICT_PREVIEW_CHECK:
            if info["process"] is None or info["part"] is None or info["repair"] is None:
                problems.append("baris 'Sumber' tidak terbaca")
            else:
                for k in ("process", "part", "repair"):
                    if info[k] < expected.get(k, 0):
                        problems.append(f"file {k} di pratinjau {info[k]} < yang di-upload {expected.get(k, 0)}")
        return problems

    def run_update(self, target_tab, expected=None, sync_retry=False):
        """expected = {'process': n, 'part': n, 'repair': n} file yang di-upload run ini (atau None)."""
        result = {"status": "FAIL", "preview": None, "done_text": "", "rounds": 0}
        need_click = True
        mismatch_retry = 0
        for rnd in range(1, self.c.MAX_UPDATE_ROUNDS + 1):
            result["rounds"] = rnd
            if need_click:
                act = self.active_tab()
                if act is not None and norm(act) != norm(target_tab):
                    self.activate(target_tab)
                log(f"   Klik ALC Recap > Update Sheet Aktif dari Drive (putaran {rnd})")
                self.click_update_menu()
            d, txt = self.wait_dialog(self.c.SHEET_DIALOG_TIMEOUT)
            if d is None or txt is None:
                safe_screenshot(self.page, self.err_dir / f"sheet_no_dialog_{rnd}.png")
                log("   ! Tidak ada dialog setelah batas waktu -> klik menu lagi")
                need_click = True
                continue
            kind = classify(txt)
            try:
                btn_txt = {b.strip() for b in d.get_by_role("button").all_inner_texts()}
            except Exception:
                btn_txt = set()
            short = " | ".join(ln.strip() for ln in txt.splitlines()
                               if ln.strip() and ln.strip() not in btn_txt)[:300]
            log(f"   Dialog [{kind}]: {short}")

            if kind == "MORE":
                self.press(d, "Oke", "OK")
                need_click = True
                continue

            if kind == "PREVIEW":
                info = parse_preview(txt)
                result["preview"] = info
                problems = self.validate_preview(info, target_tab, expected)
                if problems:
                    self.press(d, "Tidak", "No")
                    if sync_retry and mismatch_retry < self.c.LOCAL_SYNC_RETRIES and \
                            all("pratinjau" in p and "<" in p for p in problems):
                        mismatch_retry += 1
                        log(f"   File di Drive belum lengkap (sinkronisasi?), tunggu {self.c.LOCAL_SYNC_WAIT_SEC} dtk lalu ulangi")
                        time.sleep(self.c.LOCAL_SYNC_WAIT_SEC)
                        need_click = True
                        continue
                    result["status"] = "ABORTED"
                    result["done_text"] = "; ".join(problems)
                    log("   ! Pratinjau tidak lolos validasi -> klik 'Tidak' (sheet TIDAK diubah): " + "; ".join(problems))
                    return result
                log(f"   Pratinjau OK -> klik 'Ya' (sumber: {info['process']} process, {info['part']} part, "
                    f"{info['repair']} repair | ditimpa {info['overwrite'] or '-'} | baru {info['new'] or '-'})")
                self.press(d, "Ya", "Yes")
                need_click = False
                continue

            if kind == "DONE":
                result["status"] = "OK"
                result["done_text"] = short
                self.press(d, "Oke", "OK")
                return result

            if kind == "NOFILE":
                result["status"] = "NOFILE"
                result["done_text"] = short
                self.press(d, "Oke", "OK", "Tutup", "Close")
                return result

            if kind == "AUTH":
                pause_for_user("Script ALC Recap meminta otorisasi. Selesaikan izin di browser.", self.interactive)
                need_click = True
                continue

            # ERROR / UNKNOWN
            safe_screenshot(self.page, self.err_dir / f"sheet_dialog_{kind.lower()}_{rnd}.png")
            try:
                self.press(d, "Oke", "OK", "Tutup", "Close", "Tidak", "No")
            except Exception:
                self.page.keyboard.press("Escape")
            if kind == "ERROR" and re.search(r"(exceeded|melebihi|waktu)", txt, re.I):
                log("   Skrip kena batas waktu -> klik Update lagi")
                need_click = True
                continue
            result["status"] = kind
            result["done_text"] = short
            return result
        result["status"] = "MAX_ROUNDS"
        return result
