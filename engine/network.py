"""
Utilitas jaringan & failover Wi-Fi otomatis untuk Windows 10/11 (NUC 24/7).

Prinsip kerja:
  - Jika koneksi ke ALC & Google Drive sehat -> TIDAK pernah mengganti Wi-Fi.
  - Hanya saat terdeteksi gangguan jaringan / timeout -> cek ulang singkat, lalu
    pindah otomatis antara Wi-Fi utama (WIFI_PRIMARY_SSID) dan cadangan (WIFI_BACKUP_SSID).
  - Kredensial Wi-Fi dibaca dari config/.env lokal (tidak di-commit ke Git).
"""
import os
import re
import socket
import subprocess
import sys
import tempfile
import time
from urllib.parse import urlparse
from xml.sax.saxutils import escape as xml_escape

from engine.common import log, status_line, clear_status_line

_NETWORK_ERR_MARKERS = (
    "net::err_",
    "err_name_not_resolved",
    "err_internet_disconnected",
    "err_connection_",
    "err_timed_out",
    "err_network_changed",
    "err_tunnel_connection_failed",
    "err_empty_response",
    "err_ssl_",
    "timed out",
    "timeout",
    "connection reset",
    "connection aborted",
    "connection refused",
    "failed to establish a new connection",
    "name or service not known",
    "getaddrinfo failed",
    "network is unreachable",
    "econnreset",
    "etimedout",
    "ehostunreach",
)


def is_network_error(exc):
    """True jika exception mengindikasikan gangguan jaringan atau putus koneksi server."""
    if exc is None:
        return False
    if isinstance(exc, (TimeoutError, ConnectionError)):
        return True
    name = type(exc).__name__.lower()
    if "timeout" in name:
        return True
    msg = str(exc).lower()
    return any(m in msg for m in _NETWORK_ERR_MARKERS)


def _validate_ssid(ssid):
    if not ssid or not isinstance(ssid, str):
        raise ValueError("SSID Wi-Fi kosong.")
    if any(ord(ch) < 32 for ch in ssid):
        raise ValueError("SSID mengandung karakter kontrol tidak valid.")
    return ssid


def build_wlan_profile_xml(ssid, password):
    """Bangun XML profil WLAN Windows (WPA2PSK/AES) dengan escaping aman."""
    clean_ssid = _validate_ssid(ssid)
    if password is None or any(ord(ch) < 32 for ch in password):
        raise ValueError("Password Wi-Fi mengandung karakter kontrol tidak valid.")
    ssid_xml = xml_escape(clean_ssid)
    ssid_hex = clean_ssid.encode("utf-8").hex().upper()
    pwd_xml = xml_escape(password)
    return (
        '<?xml version="1.0"?>\n'
        '<WLANProfile xmlns="http://www.microsoft.com/networking/WLAN/profile/v1">\n'
        f"  <name>{ssid_xml}</name>\n"
        "  <SSIDConfig>\n"
        "    <SSID>\n"
        f"      <hex>{ssid_hex}</hex>\n"
        f"      <name>{ssid_xml}</name>\n"
        "    </SSID>\n"
        "  </SSIDConfig>\n"
        "  <connectionType>ESS</connectionType>\n"
        "  <connectionMode>auto</connectionMode>\n"
        "  <MSM>\n"
        "    <security>\n"
        "      <authEncryption>\n"
        "        <authentication>WPA2PSK</authentication>\n"
        "        <encryption>AES</encryption>\n"
        "        <useOneX>false</useOneX>\n"
        "      </authEncryption>\n"
        "      <sharedKey>\n"
        "        <keyType>passPhrase</keyType>\n"
        "        <protected>false</protected>\n"
        f"        <keyMaterial>{pwd_xml}</keyMaterial>\n"
        "      </sharedKey>\n"
        "    </security>\n"
        "  </MSM>\n"
        "</WLANProfile>\n"
    )


def _run_netsh(args, timeout=15):
    return subprocess.run(
        ["netsh"] + list(args),
        shell=False,
        capture_output=True,
        text=True,
        timeout=timeout,
    )


def get_wifi_status():
    """Baca status adapter Wi-Fi Windows via netsh. Return dict {interface, state, ssid, profile}."""
    info = {"interface": "", "state": "", "ssid": "", "profile": ""}
    if sys.platform != "win32":
        return info
    try:
        res = _run_netsh(["wlan", "show", "interfaces"])
        for raw in res.stdout.splitlines():
            if ":" not in raw:
                continue
            k, v = raw.split(":", 1)
            kl, val = k.strip().lower(), v.strip()
            if kl == "name" and not info["interface"]:
                info["interface"] = val
            elif kl == "state" and not info["state"]:
                info["state"] = val.lower()
            elif kl == "ssid" and not info["ssid"]:
                info["ssid"] = val
            elif kl == "profile" and not info["profile"]:
                info["profile"] = val
    except Exception:
        pass
    return info


def list_wifi_profiles():
    """Daftar nama profil Wi-Fi yang sudah tersimpan di Windows."""
    profiles = set()
    if sys.platform != "win32":
        return profiles
    try:
        res = _run_netsh(["wlan", "show", "profiles"])
        for raw in res.stdout.splitlines():
            m = re.match(r"^\s*All User Profile\s*:\s*(.+)$", raw, re.I)
            if not m:
                m = re.match(r"^\s*User Profile\s*:\s*(.+)$", raw, re.I)
            if m:
                profiles.add(m.group(1).strip())
    except Exception:
        pass
    return profiles


class NetworkManager:
    def __init__(self, cfg, check_alc=True, check_google=True):
        self.c = cfg
        self.check_alc = check_alc
        self.check_google = check_google
        self.enabled = bool(getattr(cfg, "WIFI_FAILOVER_ENABLED", False))
        self.primary_ssid = (getattr(cfg, "WIFI_PRIMARY_SSID", "") or "").strip()
        self.primary_pwd = getattr(cfg, "WIFI_PRIMARY_PASSWORD", "") or ""
        self.backup_ssid = (getattr(cfg, "WIFI_BACKUP_SSID", "") or "").strip()
        self.backup_pwd = getattr(cfg, "WIFI_BACKUP_PASSWORD", "") or ""
        self.interface = (getattr(cfg, "WIFI_INTERFACE", "") or "").strip()
        self.connect_timeout = int(getattr(cfg, "WIFI_CONNECT_TIMEOUT", 20))
        self.check_timeout = float(getattr(cfg, "NETWORK_CHECK_TIMEOUT", 6))

    def _targets(self):
        targets = []
        if self.check_alc and getattr(self.c, "ALC_BASE_URL", ""):
            p = urlparse(self.c.ALC_BASE_URL)
            if p.hostname:
                targets.append((p.hostname, p.port or 443, f"ALC ({p.hostname})"))
        if self.check_google:
            targets.append(("drive.google.com", 443, "Google Drive"))
        return targets

    def check_connectivity(self):
        """Return (all_ok, failed_labels)."""
        failed = []
        for host, port, label in self._targets():
            reachable = False
            for _ in range(2):
                try:
                    with socket.create_connection((host, port), timeout=self.check_timeout):
                        reachable = True
                        break
                except OSError:
                    time.sleep(0.5)
            if not reachable:
                failed.append(label)
        return (len(failed) == 0), failed

    def _ensure_profile(self, ssid, password):
        if ssid in list_wifi_profiles():
            return True
        if not password:
            log(f"   ! Profil Wi-Fi '{ssid}' belum ada dan password kosong.", "[NET] ")
            return False
        xml_body = build_wlan_profile_xml(ssid, password)
        fd, tmp_path = tempfile.mkstemp(prefix="wlan_", suffix=".xml")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                fh.write(xml_body)
            res = _run_netsh(["wlan", "add", "profile", f"filename={tmp_path}", "user=current"])
            if res.returncode != 0:
                err = (res.stderr or res.stdout or "").strip()
                log(f"   ! Gagal menambah profil Wi-Fi '{ssid}': {err}", "[NET] ")
                return False
            return True
        finally:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass

    def connect_wifi(self, ssid, password):
        if sys.platform != "win32":
            return False
        _validate_ssid(ssid)
        if not self._ensure_profile(ssid, password):
            return False
        status = get_wifi_status()
        iface = self.interface or status.get("interface", "")
        cmd = ["wlan", "connect", f"name={ssid}", f"ssid={ssid}"]
        if iface:
            cmd.append(f"interface={iface}")
        res = _run_netsh(cmd)
        if res.returncode != 0:
            err = (res.stderr or res.stdout or "").strip()
            log(f"   ! Perintah pindah Wi-Fi ke '{ssid}' gagal: {err}", "[NET] ")
            return False
        deadline = time.time() + self.connect_timeout
        step = 0
        while time.time() < deadline:
            cur = get_wifi_status()
            if cur.get("state") == "connected" and cur.get("ssid") == ssid:
                clear_status_line()
                time.sleep(2)  # beri jeda DHCP/DNS siap
                return True
            status_line(f"[NET] Menyambungkan Wi-Fi ke '{ssid}' ({int(deadline - time.time())}s)...")
            step += 1
            time.sleep(1)
        clear_status_line()
        return False

    def _candidate_networks(self, current_ssid):
        items = []
        if self.primary_ssid:
            items.append((self.primary_ssid, self.primary_pwd))
        if self.backup_ssid and self.backup_ssid != self.primary_ssid:
            items.append((self.backup_ssid, self.backup_pwd))
        if not items:
            return []
        if current_ssid == self.primary_ssid and len(items) > 1:
            return [items[1], items[0]]
        return items

    def recover_if_needed(self, reason=""):
        """Cek jaringan; JIKA sehat tidak pindah Wi-Fi. Jika bermasalah, coba failover."""
        ok, failed = self.check_connectivity()
        if ok:
            return True

        # Cek ulang singkat supaya gangguan sesaat <2 dtk tidak memicu pindah Wi-Fi
        time.sleep(2)
        ok, failed = self.check_connectivity()
        if ok:
            return True

        log(f"Gangguan jaringan terdeteksi ({', '.join(failed)})"
            + (f" [{reason}]" if reason else ""), "[NET] ")

        if not self.enabled or sys.platform != "win32":
            log("Failover Wi-Fi nonaktif / bukan Windows; menunggu 10 dtk lalu cek ulang...", "[NET] ")
            time.sleep(10)
            ok2, _ = self.check_connectivity()
            return ok2

        cur = get_wifi_status()
        cur_ssid = cur.get("ssid", "")
        candidates = self._candidate_networks(cur_ssid)
        if not candidates:
            return False

        best_ssid, best_pwd = cur_ssid, None
        best_fail_count = len(failed)

        for ssid, pwd in candidates:
            if ssid == cur_ssid:
                continue
            log(f"Mencoba pindah Wi-Fi dari '{cur_ssid or 'terputus'}' ke '{ssid}'...", "[NET] ")
            if not self.connect_wifi(ssid, pwd):
                continue
            ok_now, failed_now = self.check_connectivity()
            if ok_now:
                log(f"Koneksi pulih di Wi-Fi '{ssid}'.", "[NET] ")
                return True
            if len(failed_now) < best_fail_count:
                best_fail_count = len(failed_now)
                best_ssid, best_pwd = ssid, pwd
            log(f"Wi-Fi '{ssid}' tersambung tetapi masih gagal menjangkau: {', '.join(failed_now)}", "[NET] ")

        # Jika tidak ada yang pulih penuh, kembali ke jaringan terbaik (prioritaskan primary)
        if best_ssid and best_pwd is not None and get_wifi_status().get("ssid") != best_ssid:
            log(f"Mengembalikan Wi-Fi ke '{best_ssid}'...", "[NET] ")
            self.connect_wifi(best_ssid, best_pwd)
        elif self.primary_ssid and best_fail_count >= len(failed) and cur_ssid != self.primary_ssid:
            log(f"Tidak ada Wi-Fi yang pulih; mengembalikan ke default '{self.primary_ssid}'...", "[NET] ")
            self.connect_wifi(self.primary_ssid, self.primary_pwd)

        ok_final, _ = self.check_connectivity()
        return ok_final
