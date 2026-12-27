"""Bug yang ditemukan di App.py dan BELUM diperbaiki.

Tiap tes menuliskan perilaku yang benar dan ditandai xfail. Setelah bug diperbaiki, tes itu akan dilaporkan
sebagai gagal (XPASS strict): hapus tanda `bug(...)`-nya supaya menjadi tes biasa.
"""
import pytest

from conftest import URL_ENOM, URL_SITEDOWN, payload_sitedown, record_enom, respons

DATA_ENOM = URL_ENOM + "/data.json"


def bug(alasan):
    return pytest.mark.xfail(reason=alasan, raises=AssertionError)


def status(app):
    return {r["Site_ID"]: r["Status"] for r in app.td.data()}


@bug("BUG 1: kolom site_id SiteDown berganti nama dianggap 0 site down, sehingga site ditandai UP")
def test_sitedown_kolom_site_id_berganti_nama(app, portal, cfg, isi_sheet):
    isi_sheet("PLK001", "PLK002")
    isi = payload_sitedown("PLK001", "PLK002")
    for s in isi["sites"]:
        s["kode_site"] = s.pop("site_id")
    portal.pasang(URL_SITEDOWN, respons(isi))
    app.sihd_td_pull(cfg(source="vercel"))
    assert status(app) == {"PLK001": "DOWN", "PLK002": "DOWN"}


@bug("BUG 2: pesan error portal (HTTP 200 + daftar kosong) dianggap 0 site down, sehingga site ditandai UP")
@pytest.mark.parametrize("sumber, url, isi", [("vercel", URL_SITEDOWN, {"error": "upstream timeout", "sites": []}),
                                              ("enom", DATA_ENOM, {"error": "database timeout", "data": []})])
def test_error_dengan_daftar_kosong(app, portal, cfg, isi_sheet, sumber, url, isi):
    isi_sheet("PLK001", "PLK002")
    portal.pasang(url, respons(isi))
    app.sihd_td_pull(cfg(source=sumber))
    assert status(app) == {"PLK001": "DOWN", "PLK002": "DOWN"}


@bug("BUG 3: saat daftar site down ENOM kosong, daftar unit MBP terbaca sebagai site down")
def test_enom_daftar_mbp_bukan_site_down(app, portal, cfg):
    portal.pasang(DATA_ENOM, respons({"site_down": [], "mbp": [{"id_mbp": "MBP-900", "site_id": "PLK001", "status": "Standby"}]}))
    app.sihd_td_pull(cfg(source="enom"))
    assert status(app) == {}


@bug("BUG 4: baris ENOM berstatus UP tetap dicatat DOWN bila ada kolom Alarm Name")
def test_enom_status_up_dengan_kolom_alarm(app, portal, cfg):
    portal.pasang(DATA_ENOM, respons([record_enom("PLK001", **{"Alarm Name": "Mains Fail", "Status": "UP"}),
                                      record_enom("PLK002", **{"Alarm Name": "Mains Fail", "Status": "DOWN"})]))
    app.sihd_td_pull(cfg(source="enom"))
    assert status(app) == {"PLK002": "DOWN"}


@bug("BUG 5: lastUpdated berzona UTC ('Z') dibaca sebagai WIB, jam down mundur 7 jam")
def test_sitedown_jam_iso_utc(app, portal, cfg):
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK001", updated="2026-03-10T03:00:00Z")))   # = 10:00 WIB
    app.sihd_td_pull(cfg())
    assert app.td.data()[0]["Down_Sejak"] == "2026-03-10 09:00"


@bug("BUG 6: satuan durasi yang tak dikenal dibuang diam-diam, durasi menjadi terlalu pendek")
@pytest.mark.parametrize("teks, menit", [("2 days 4h 51m", 3171), ("1.5 jam", 90)])
def test_durasi_terbaca_sebagian(app, teks, menit):
    assert app._sihd_vc_dur_min(teks) in (None, menit)        # tidak terbaca masih lebih aman daripada salah


@bug("BUG 7: nilai site_id SiteDown tidak diperiksa polanya: 'TOTAL' jadi site, 'PLK-001' & 'PLK-002' melebur jadi 'PLK'")
@pytest.mark.parametrize("ids, salah", [(["TOTAL"], "TOTAL"), (["PLK-001", "PLK-002"], "PLK")])
def test_sitedown_site_id_tidak_valid(app, portal, cfg, ids, salah):
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown(*ids)))
    app.sihd_td_pull(cfg())
    assert salah not in status(app)


@bug("BUG 8: pesan 'HTTP 500' dari percobaan pertama menutupi penyebab sebenarnya di percobaan kedua")
def test_enom_pesan_galat_percobaan_terakhir(app, portal, cfg):
    portal.pasang(DATA_ENOM, respons("galat", 500, "text/plain"), respons({"versi": 2}))
    assert "HTTP 500" not in app.sihd_td_pull(cfg(source="enom"))["message"]
