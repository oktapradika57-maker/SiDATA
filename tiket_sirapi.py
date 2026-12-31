"""Tiket dari SiRapi yang belum punya laporan di SiDATA. Tanpa Streamlit supaya mudah diuji.

Fungsi dan aturan di sini disalin dari analisa_tiket.py di sirapi-railway; ubah keduanya bersamaan.
"""
import re
from datetime import date, timedelta

_POLA = re.compile(r"(?<![A-Z])(TSF|BPS|TS|FNA|PMS|PMG)[\s-]?(\d[\d-]*)")
WAJIB = ("BPS", "TS", "FNA")            # tiket yang diaudit dan wajib dilaporkan di SiDATA; PM punya tempat laporan sendiri
LAPOR_MULAI = date(2027, 1, 1)          # request sebelum tanggal ini tidak ditagih laporannya. Harus sama dengan tiket_sirapi.py di sidata
LAPOR_TAB = "Lapor Tiket"               # diisi SiDATA di spreadsheet Palangkaraya, untuk semua NOP
LAPOR_KOLOM = ["Waktu", "Tiket", "Kunci", "Site", "NOP", "Nama", "Status", "Form"]
BELUM_SELESAI = "Update Progress"       # laporan dengan status ini belum menutup tiket

# Spreadsheet SiRapi per NOP, kunci = nama NOP di SiDATA
SPREADSHEET = {
    "Palangkaraya": "1HvgVicTWwO4RMQI6ZR3Mu3IgGicwjcLZl9mDN1auvJU",
    "Pangkalan Bun": "1bc0lDhR5iMtXZsKiKIdEwPY8JTaASeHFtaJSeXkywE4",
    "Tarakan": "1lRj1YdZGQwY5vHg8P4wudK9V1O_lJuEYjdyHkXoB-Wg",
    "Pontianak": "1VmoWPImNFMjnaIQpBXEVYdMiTEzsz3P4tpmzfA0EMDE",
}


def tanggal(v):
    """'21/12/2026' atau '2026-12-21 08:00' -> date; tidak terbaca -> None."""
    s = str(v or "")
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    n = None if m else re.search(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", s)
    try:
        return date(*map(int, m.groups())) if m else date(int(n[3]), int(n[2]), int(n[1])) if n else None
    except ValueError:
        return None


def kunci(nomor):
    return re.sub(r"[^A-Z0-9]", "", str(nomor or "").upper())


def pokok(tiket):
    """'BPS-20261204-00006464 LJT1 [GENSET]' -> 'BPS-20261204-00006464'"""
    t = re.split(r"\s*\[", str(tiket or "").strip().upper(), maxsplit=1)[0]
    return re.sub(r"\s+LJT\d+$", "", t.strip())


def nomor_tiket(teks):
    """Semua nomor di satu isian: [(kunci, tulisan)]. Nama site atau angka lain di sekitar nomor diabaikan."""
    out = {}
    for bagian in re.split(r"[,;\n]+", pokok(teks)):
        bagian = " ".join(bagian.split())
        if not bagian:
            continue
        cocok = [] if "KUT" in bagian else [(m.group(1) + kunci(m.group(2)), m.group(0).strip("- ")) for m in _POLA.finditer(bagian)]
        for k, tulisan in cocok or [(kunci(bagian) or bagian, bagian)]:
            out.setdefault(k, tulisan)
    return list(out.items())


def tiket_per_site(deskripsi):
    """'TIKET PER SITE: A = BPS-1; B = BPS-2' -> {'A': 'BPS-1', 'B': 'BPS-2'}"""
    m = re.search(r"TIKET PER SITE:([^\n]*)", str(deskripsi or ""), re.I)
    return {s.strip(): t.strip() for s, p, t in (x.partition(" = ") for x in m.group(1).split(";")) if p and t.strip()} if m else {}


def kode_site(site):
    """'KKP005_ANJIR' dan 'N_KKP005_ANJIR' -> 'KKP005'"""
    s = str(site or "").strip().upper()
    m = re.search(r"(?<![A-Z])[A-Z]{3}\d{3}(?!\d)", s)
    return m.group(0) if m else re.split(r"[\s_-]", s, maxsplit=1)[0]


def _kode_semua(teks):
    return {kode_site(s) for s in re.split(r"[,;\n]", str(teks or "")) if s.strip()}


def jenis(k):
    """Awalan tiket dari kuncinya. Nomor TIARA 'TSF...' milik tiket FNA."""
    m = re.match(r"TSF|BPS|TS|FNA|PMS|PMG", k)
    return "" if "KUT" in k or not m else {"TSF": "FNA"}.get(m.group(0), m.group(0))


def tim_request(deskripsi):
    m = re.search(r"\[Tim: ([^\]]*)\]", str(deskripsi or ""))
    return {n.strip().upper() for n in m.group(1).split(",") if n.strip()} if m else set()


def kumpulkan(req_rows, pjb_rows, app_rows, awal, akhir, tgl, rupiah):
    """Satu baris per tiket yang diminta dananya pada periode itu. Sub-tiket yang ditolak tidak dihitung.

    `tgl` dan `rupiah` adalah pembaca tanggal dan nominal milik SiRapi.
    """
    keputusan = {}
    for r in app_rows or []:
        r = (list(r) + [""] * 7)[:7]
        if str(r[3]).strip() == "Request Dana" and str(r[5]).strip().upper() in ("APPROVED", "REJECTED"):
            keputusan.setdefault(str(r[2]).strip().upper(), []).append(str(r[5]).strip().upper())
    sudah_pjb = set()
    for r in pjb_rows or []:
        r = (list(r) + [""] * 40)[:40]
        for kolom in (21, 36):
            sudah_pjb.update(t.strip().upper() for t in str(r[kolom]).split(",") if t.strip())
            sudah_pjb.add(str(r[kolom]).strip().upper())

    urutan, hasil = {}, {}
    for i, r in enumerate(req_rows or []):
        r = (list(r) + [""] * 24)[:24]
        sub = str(r[3]).strip().upper()
        if not sub:
            continue
        ke = urutan[sub] = urutan.get(sub, -1) + 1     # baris ke-n dipasangkan dengan keputusan ke-n, sama seperti halaman approval
        d = tgl(r[1]) or tgl(r[0])
        if d is None or not awal <= d <= akhir:
            continue
        ks = keputusan.get(sub, [])
        status = {"APPROVED": "Disetujui", "REJECTED": "Ditolak"}.get(ks[ke] if ke < len(ks) else "", "Menunggu")
        if status == "Ditolak":
            continue
        per_site = tiket_per_site(r[11])
        site_dari = {k: s for s, t in per_site.items() for k, _ in nomor_tiket(t)}
        daftar = dict(nomor_tiket(sub))
        for t in per_site.values():
            for k, tulisan in nomor_tiket(t):
                daftar.setdefault(k, tulisan)
        lunas = sub in sudah_pjb or all(t.strip() in sudah_pjb for t in sub.split(","))
        for k, tulisan in daftar.items():
            h = hasil.setdefault(k, {"kunci": k, "tiket": tulisan, "tanggal": d, "nama": str(r[5]).strip().upper(), "role": str(r[6]).strip().upper(),
                                     "site": "", "kode": set(), "status_request": set(), "pjb": [], "baris": {}, "bersama": 1, "pemohon": set(), "tim": set()})
            h["pemohon"].add(str(r[5]).strip().upper())
            h["tim"] |= tim_request(r[11])
            h["tanggal"] = min(h["tanggal"], d)
            site = site_dari.get(k) or str(r[7]).strip()
            h["site"] = h["site"] or site
            h["kode"] |= _kode_semua(site)
            h["status_request"].add(status)
            h["pjb"].append(lunas)
            h["baris"][i] = rupiah(r[9])
            h["bersama"] = max(h["bersama"], len(daftar))
    for h in hasil.values():
        h["status_request"] = "Menunggu" if "Menunggu" in h["status_request"] else "Disetujui"
        h["pjb"] = "Sudah" if all(h["pjb"]) else ("Sebagian" if any(h["pjb"]) else "Belum")
        h["nominal"] = sum(h["baris"].values())
    return list(hasil.values())


def sudah_lapor(rows):
    """Kunci tiket yang laporannya selesai, dari tab Lapor Tiket. None = tab belum ada atau tidak terbaca."""
    if rows is None:
        return None
    out = set()
    for r in rows[1:]:
        r = (list(r) + [""] * 8)[:8]
        if str(r[6]).strip() != BELUM_SELESAI:
            out.add(kunci(r[2] or r[1]))
    return out - {""}


def belum_lapor(req_rows, app_rows, lapor, hari_ini, tgl, sejak=LAPOR_MULAI):
    """Tiket BPS/TS/FNA yang sudah direquest (tidak ditolak) tetapi belum ada laporannya, dari yang paling lama."""
    if lapor is None:
        return []
    semua = kumpulkan(req_rows, [], app_rows, sejak, hari_ini + timedelta(days=31), tgl, lambda x: 0)
    return sorted((t for t in semua if jenis(t["kunci"]) in WAJIB and t["kunci"] not in lapor), key=lambda t: (t["tanggal"], t["tiket"]))


def cocokkan_site(tiket, site_laporan):
    """(cocok, beda): tiket yang site-nya sama dengan site laporan, dan yang berbeda sehingga belum boleh ditutup."""
    k = kode_site(site_laporan)
    cocok = [t for t in tiket if not t["kode"] or k in t["kode"]]
    return cocok, [t for t in tiket if t not in cocok]


def baris_lapor(tiket, waktu, site, nop, nama, status, form):
    """Isi tab Lapor Tiket, satu baris per tiket."""
    return [[waktu, t["tiket"], t["kunci"], site, nop, nama, status, form] for t in tiket]
