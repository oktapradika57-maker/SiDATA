import datetime
import json
import socket
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

import gspread
import pytest
import requests

from muat_app import PemuatApp

SEKARANG = datetime.datetime(2026, 3, 10, 10, 0, 0)          # WIB
URL_SITEDOWN = "https://sitedown.invalid/api/noc-data"       # .invalid tidak pernah bisa dihubungi
URL_ENOM = "https://enom.invalid"

FUNGSI_DIUJI = ["sihd_td_pull", "sihd_td_pull_guarded", "sihd_td_confirm_clear", "sihd_val_check", "sihd_val_audit",
                "_sihd_default_cfg"]


@pytest.fixture(scope="session")
def pemuat():
    return PemuatApp(FUNGSI_DIUJI)


@pytest.fixture(autouse=True)
def tanpa_jaringan(monkeypatch):
    """Pengaman: koneksi sungguhan apa pun langsung menggagalkan tes."""
    def tolak(*_a, **_k):
        raise AssertionError("Tes mencoba membuka koneksi jaringan sungguhan")
    monkeypatch.setattr(socket.socket, "connect", tolak)
    monkeypatch.setattr(socket, "getaddrinfo", tolak)


class PortalTiruan:
    """Menjawab requests.Session.request dari daftar jawaban per alamat. Jawaban terakhir dipakai berulang."""

    def __init__(self):
        self.jawaban, self.panggilan = {}, []

    def pasang(self, url, *jawaban):
        self.jawaban[url] = list(jawaban)

    def request(self, sesi, method, url, **kw):
        b = urlsplit(url)
        q = urlencode([(k, v) for k, v in parse_qsl(b.query) if k not in ("_", "_t")])
        polos = urlunsplit((b.scheme, b.netloc, b.path, q, ""))
        self.panggilan.append({"method": method, "url": polos, "auth": sesi.auth, "verify": kw.get("verify", True)})
        antrean = self.jawaban.get(polos)
        if antrean is None:
            return respons("tidak ada", 404, "text/plain", polos)
        j = antrean.pop(0) if len(antrean) > 1 else antrean[0]
        if callable(j):
            j = j(sesi, method, kw)
        if isinstance(j, Exception):
            raise j
        j.url = polos
        return j

    def jumlah(self, awalan):
        return sum(1 for p in self.panggilan if p["url"].startswith(awalan))


def respons(isi, status=200, tipe="application/json", url="", **header):
    r = requests.Response()
    r.status_code = status
    r._content = isi if isinstance(isi, bytes) else (isi if isinstance(isi, str) else json.dumps(isi)).encode("utf-8")
    r.headers["Content-Type"] = tipe
    r.headers.update({k.replace("_", "-"): v for k, v in header.items()})
    r.encoding, r.url = "utf-8", url
    return r


@pytest.fixture
def portal(monkeypatch):
    p = PortalTiruan()
    monkeypatch.setattr(requests.Session, "request", lambda sesi, method, url, **kw: p.request(sesi, method, url, **kw))
    return p


class SheetTiruan:
    """Worksheet gspread di memori, sebatas metode yang dipakai App.py."""

    def __init__(self, kolom):
        self.isi = [list(kolom)]
        self.row_count, self.col_count = 1000, len(kolom) + 4
        self.rusak = set()                                    # nama metode yang dibuat gagal

    def _cek(self, nama):
        if nama in self.rusak:
            raise ConnectionError("Google Sheets tiruan sedang gagal")

    def get_all_values(self):
        self._cek("baca")
        return [list(b) for b in self.isi]

    def row_values(self, n):
        self._cek("baca")
        return list(self.isi[n - 1])

    def col_values(self, n):
        self._cek("baca")
        return [b[n - 1] for b in self.isi]

    def append_rows(self, baris, **_kw):
        self._cek("tulis")
        self.isi += [list(b) for b in baris]

    def batch_update(self, batch, **_kw):
        self._cek("tulis")
        for b in batch:
            r, c = gspread.utils.a1_to_rowcol(b["range"])
            self.isi[r - 1][c - 1] = b["values"][0][0]

    def data(self):
        return [dict(zip(self.isi[0], b)) for b in self.isi[1:]]


@pytest.fixture
def app(pemuat, monkeypatch):
    ns = pemuat.buat(SEKARANG)
    ns.sheets = {}

    def buka(nama, kolom):
        ws = ns.sheets.setdefault(nama, SheetTiruan(kolom))
        return ws, list(ws.isi[0])
    buka.clear = lambda: None
    ns._gs_cached_ws_and_head = buka
    ns.td = buka(ns.SIHD_TD_CFG["sheet"], ns.COLS_SIHD_TD)[0]
    ns.log = buka(ns.SIHD_PL_CFG["sheet"], ns.COLS_SIHD_PL)[0]
    # Alamat & login asli di App.py diganti nilai palsu supaya tidak pernah terpakai di tes.
    ns.SIHD_VC_URL_DEFAULT = URL_SITEDOWN
    ns.SIHD_ENOM_URL_DEFAULT, ns.SIHD_ENOM_EP_DEFAULT = URL_ENOM + "/", URL_ENOM + "/data.json"
    ns.SIHD_ENOM_USER_DEFAULT, ns.SIHD_ENOM_PASS_DEFAULT = "pengguna-uji", "sandi-uji"
    monkeypatch.setattr(ns.time, "sleep", lambda _d: None)
    return ns


@pytest.fixture
def cfg(app):
    def buat(**ubah):
        return {**app._sihd_default_cfg(), "overlay": False, "backfill": False, **ubah}
    return buat


@pytest.fixture
def isi_sheet(app):
    """Isi sheet dengan episode DOWN yang sudah tercatat sebelumnya."""
    def isi(*site_ids, **ubah):
        for sid in site_ids:
            d = {"Episode_ID": f"TD-UJI-{sid}-{len(app.td.isi)}", "Site_ID": sid, "Site_Name": f"Site {sid}", "NOP": "Palangkaraya",
                 "Status": "DOWN", "Tanggal_Down": "2026-03-10", "Down_Sejak": "2026-03-10 08:00",
                 "First_Seen": "2026-03-10 08:05:00", "Last_Seen": "2026-03-10 09:55:00", "Sumber": "SiteDown", **ubah}
            app.td.isi.append([d.get(k, "") for k in app.COLS_SIHD_TD])
    return isi


def payload_sitedown(*sites, updated="10-MAR-2026, 10:00:00", **lain):
    """Jawaban portal SiteDown. sites = Site ID (dianggap down 1 jam) atau dict yang menimpa nilai bawaan."""
    daftar = []
    for s in sites:
        s = {"site_id": s} if isinstance(s, str) else s
        daftar.append({"site_name": "Site Contoh", "status": "Down", "durasi": "1h 0m", "departemen": "Palangkaraya",
                       "rca": "-", "alarm_name": "-", **s})
    return {"lastUpdated": updated, "sites": daftar, **lain}


def record_enom(sid, occur="2026-03-10 08:00:00", aging=2 / 24, **ubah):
    return {"Site ID": sid, "Site Name": "Site Contoh", "NOP": "Palangkaraya", "Occure Time": occur, "Aging": aging,
            "RCA": "Power", "Ticket ID": f"INC-{sid}", **ubah}
