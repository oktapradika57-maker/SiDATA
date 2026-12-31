"""Jalankan: python -m pytest tests/test_tiket_sirapi.py"""
import datetime
import os
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import tiket_sirapi as ts  # noqa: E402

A, B, C = "BPS-20270102-00000001", "TS-20270102-00000002", "FNA-20270102-00000003"


def req(tiket, nama="BUDI", site="TRK036", tanggal="02/01/2027"):
    r = [""] * 12
    r[0], r[1], r[3], r[5], r[7] = tanggal, tanggal, tiket, nama, site
    return r


ISI = [["Waktu"], req(A + " [MOBIL]"), req(A + " [UM]"), req(B, site="TRK040"), req(C, nama="CICI"), req("PMS-202701-000000000001"),
       req("KUT-TRK-270102-AAAA"), req("BPS-20261230-00000009", tanggal="30/12/2026")]


def belum(lapor):
    return {t["kunci"] for t in ts.belum_lapor(ISI, [], lapor, datetime.date(2027, 1, 3), ts.tanggal)}


def test_hanya_bps_ts_fna_sejak_2027_yang_ditagih():
    assert belum(ts.sudah_lapor([ts.LAPOR_KOLOM])) == {ts.kunci(x) for x in (A, B, C)} and belum(ts.sudah_lapor(None)) == set()


def test_laporan_menutup_tiket_dan_progress_belum():
    t = [x for x in ts.belum_lapor(ISI, [], set(), datetime.date(2027, 1, 3), ts.tanggal) if x["pemohon"] == {"BUDI"}]
    cocok, beda = ts.cocokkan_site(t, "TRK036_NAMA SITE")
    assert [x["kunci"] for x in cocok] == [ts.kunci(A)] and [x["kunci"] for x in beda] == [ts.kunci(B)]
    tab = lambda s: [ts.LAPOR_KOLOM] + ts.baris_lapor(cocok, "2027-01-03 08:00:00", "TRK036", "Tarakan", "BUDI", s, "SPS")
    assert belum(ts.sudah_lapor(tab("Normal"))) == {ts.kunci(B), ts.kunci(C)}
    assert ts.kunci(A) in belum(ts.sudah_lapor(tab(ts.BELUM_SELESAI)))


class Ws:
    def __init__(self, title, rows): self.title, self.rows = title, rows
    def get_all_values(self): return [list(r) for r in self.rows]
    def row_values(self, n): return list(self.rows[n - 1]) if len(self.rows) >= n else []
    def append_rows(self, rows, **k): self.rows += rows
    def insert_row(self, row, index=1): self.rows.insert(index - 1, row)
    def update(self, range_name=None, values=None, **k): self.rows[:1] = values


class Ss:
    def __init__(self): self.tabs = {}
    def worksheet(self, t):
        if t not in self.tabs: raise KeyError(t)
        return self.tabs[t]
    def add_worksheet(self, title, **k): return self.tabs.setdefault(title, Ws(title, []))
    def values_batch_get(self, ranges):
        return {"valueRanges": [{"values": self.tabs[r.split("'")[1]].rows if r.split("'")[1] in self.tabs else []} for r in ranges]}


@pytest.mark.parametrize("nop, site", [("Tarakan", "TRK036"), ("Pangkalan Bun", "COH004_MISPLITSANDAI")])
def test_form_menampilkan_dan_menutup_tiket(monkeypatch, nop, site):
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    import gspread
    from google.oauth2.service_account import Credentials
    import cloudinary.uploader

    st.cache_data.clear(); st.cache_resource.clear()
    buku = {sid: Ss() for sid in ts.SPREADSHEET.values()}
    utama = buku[ts.SPREADSHEET["Palangkaraya"]]
    utama.tabs["Report Preventive"], utama.tabs["Report PBU"] = Ws("Report Preventive", [["Timestamp"]]), Ws("Report PBU", [["Timestamp"]])
    s = buku[ts.SPREADSHEET[nop]]
    s.tabs["Form Request dana"], s.tabs["Approval BBM"] = Ws("", [["Waktu"], req(A, site=site), req(B, site="TRK040"), req(C, nama="CICI")]), Ws("", [])
    monkeypatch.setattr(gspread, "authorize", lambda *a, **k: type("K", (), {"open_by_key": lambda self, i: buku[i]})())
    monkeypatch.setattr(Credentials, "from_service_account_info", classmethod(lambda c, *a, **k: None))
    monkeypatch.setattr(cloudinary.uploader, "upload", lambda *a, **k: {"secure_url": "https://x/y.jpg"})
    monkeypatch.chdir(ROOT)
    at = AppTest.from_file(os.path.join(ROOT, "App.py"), default_timeout=60)
    at.secrets["gcp_json"] = "{}"
    at.session_state["role"], at.session_state["area_lapangan"] = "Lapangan", nop
    at.session_state["active_menu"] = "📸 Form Pelaporan (Lapangan)"
    at.run()
    assert not at.exception, at.exception
    pilih = next(x for x in at.selectbox if x.label == "Nama Anda")
    assert pilih.options[1:] == ["BUDI (2 tiket)", "CICI (1 tiket)"]
    pilih.select("BUDI").run()
    next(x for x in at.multiselect if x.label.startswith("Tiket yang dikerjakan")).select(ts.kunci(A)).run()
    if nop == "Tarakan":
        assert at.session_state["sps_site"] == site and at.session_state["sps_fme"] == ["BUDI"]
        next(b for b in at.button if "DATA SPS" in b.label).click().run()
        tab = "Report Preventive"
    else:
        assert at.session_state["pb_sid"] == site and at.session_state["pb_tick"] == A
        w = next(x for x in at.multiselect if x.label.startswith("FME NAME"))
        w.select(w.options[0]).run()
        next(b for b in at.button if "SUBMIT SITE VISIT" in b.label).click().run()
        tab = "Report PBU"
    assert not at.exception, at.exception
    assert A in utama.tabs[tab].rows[1][5]
    assert [r[1] for r in utama.tabs[ts.LAPOR_TAB].rows[1:]] == [A]
    at.run()
    assert next(x for x in at.selectbox if x.label == "Nama Anda").options[1:] == ["BUDI (1 tiket)", "CICI (1 tiket)"]
