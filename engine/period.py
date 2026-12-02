"""
Logika periode mingguan (Senin-Jumat) untuk folder Drive & sheet "Data Recap <periode>".

Nama periode di Drive/sheet tidak seragam, contoh nyata:
  "30-4 Des 2026", "09-13 Nov 2026", "28-02 Okt 2026", "14-18 Sept 2026"
Jadi periode dicocokkan berdasarkan TANGGAL hasil parsing, bukan teks persis.
"""
import re
from datetime import date, timedelta

MONTHS_ID = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun",
             7: "Jul", 8: "Agu", 9: "Sept", 10: "Okt", 11: "Nov", 12: "Des"}

_MONTH_KEYS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "may": 5, "jun": 6, "jul": 7,
    "agu": 8, "agt": 8, "ags": 8, "aug": 8, "sep": 9, "okt": 10, "oct": 10,
    "nov": 11, "des": 12, "dec": 12,
}

# "30-4 Des 2026" / "09 - 13 Nov 2026" / "28-02 Okt 2026"
_RE_SHORT = re.compile(r"(\d{1,2})\s*[-–]\s*(\d{1,2})\s+([A-Za-z]+)\.?\s+(\d{4})")
# "28 Sep - 2 Okt 2026" / "29 Des 2026 - 2 Jan 2027"
_RE_LONG = re.compile(r"(\d{1,2})\s+([A-Za-z]+)\.?\s*(\d{4})?\s*[-–]\s*(\d{1,2})\s+([A-Za-z]+)\.?\s+(\d{4})")


def month_num(token):
    return _MONTH_KEYS.get(token.strip().lower()[:3])


def _safe_date(y, m, d):
    try:
        return date(y, m, d)
    except ValueError:
        return None


def parse_period(text):
    """Kembalikan (tanggal_awal, tanggal_akhir) dari teks periode, atau None."""
    if not text:
        return None
    m = _RE_LONG.search(text)
    if m:
        d1, mon1, y1, d2, mon2, y2 = m.groups()
        m1, m2 = month_num(mon1), month_num(mon2)
        if m1 and m2:
            y2 = int(y2)
            y1 = int(y1) if y1 else (y2 - 1 if m1 > m2 else y2)
            start, end = _safe_date(y1, m1, int(d1)), _safe_date(y2, m2, int(d2))
            if start and end and 0 <= (end - start).days <= 7:
                return start, end
    m = _RE_SHORT.search(text)
    if not m:
        return None
    d1, d2, mon, y = int(m.group(1)), int(m.group(2)), month_num(m.group(3)), int(m.group(4))
    if not mon:
        return None
    end = _safe_date(y, mon, d2)
    if not end:
        return None
    if d1 <= d2:
        start = _safe_date(y, mon, d1)
    else:  # melewati pergantian bulan: awal ada di bulan sebelumnya
        pm, py = (12, y - 1) if mon == 1 else (mon - 1, y)
        start = _safe_date(py, pm, d1)
    if not start or not (0 <= (end - start).days <= 7):
        return None
    return start, end


def week_of(day, weekend_rule="previous"):
    """Periode kerja (Senin, Jumat) untuk tanggal `day`.
    Sabtu/Minggu: 'previous' = minggu yang baru selesai, 'next' = minggu depan."""
    wd = day.weekday()  # Senin=0
    if wd >= 5:
        if weekend_rule == "next":
            day = day + timedelta(days=7 - wd)
        else:
            day = day - timedelta(days=wd - 4)
        wd = day.weekday()
    monday = day - timedelta(days=wd)
    return monday, monday + timedelta(days=4)


def format_period(start, end, pad=False):
    f = (lambda d: f"{d:02d}") if pad else str
    return f"{f(start.day)}-{f(end.day)} {MONTHS_ID[end.month]} {end.year}"


def covers(rng, day):
    return rng is not None and rng[0] <= day <= rng[1]


def find_matching(names, target_start, target_end, strip_prefix=""):
    """Dari daftar nama (folder/sheet), cari yang periodenya mencakup minggu target.
    Kembalikan nama terbaik atau None. Prioritas: tanggal awal & akhir persis sama."""
    best, best_score = None, -1
    for n in names:
        core = n[len(strip_prefix):] if strip_prefix and n.startswith(strip_prefix) else n
        if strip_prefix and not n.startswith(strip_prefix):
            continue
        rng = parse_period(core)
        if not rng:
            continue
        overlap = rng[0] <= target_end and target_start <= rng[1]
        if not overlap:
            continue
        score = (2 if rng[0] == target_start else 0) + (2 if rng[1] == target_end else 0) + 1
        if score > best_score:
            best, best_score = n, score
    return best


def same_period(a, b):
    ra, rb = parse_period(a), parse_period(b)
    return ra is not None and ra == rb
