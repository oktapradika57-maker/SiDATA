"""Tarikan site down dari dua portal (SiteDown = utama, ENOM = cadangan) sampai tersimpan di sheet tiruan."""
import copy

import pytest
import requests

from conftest import URL_ENOM, URL_SITEDOWN, payload_sitedown, record_enom, respons

DATA_ENOM = URL_ENOM + "/data.json"
GALAT_JARINGAN = [requests.exceptions.ConnectTimeout("uji"), requests.exceptions.ReadTimeout("uji"),
                  requests.exceptions.ConnectionError("uji")]


def status(app):
    return {r["Site_ID"]: r["Status"] for r in app.td.data()}


# --- Jalur normal ---------------------------------------------------------------------------------------------------

def test_sitedown_normal_tersimpan(app, portal, cfg):
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown(
        {"site_id": "PLK001", "durasi": "2h 30m", "rca": "PLN"}, {"site_id": "PLK002", "status": "Up"},
        {"site_id": "PLK003", "status": "Potential Down"})))
    res = app.sihd_td_pull(cfg())
    assert (res["ok"], res["level"], res["sumber"], res["new"]) == (True, "ok", "SiteDown", 1)
    assert "1 'Potential Down' tidak dihitung" in res["message"]
    [baris] = app.td.data()
    assert (baris["Site_ID"], baris["Status"], baris["Down_Sejak"], baris["RCA_Portal"]) == ("PLK001", "DOWN", "2026-03-10 07:30", "PLN")
    assert portal.jumlah(URL_ENOM) == 0


def test_enom_normal_jam_wita_dikoreksi_ke_wib(app, portal, cfg):
    # Occur 09:00 + aging 2 jam = 11:00 jam portal, padahal data dibuat 10:00 WIB: portal memakai WITA.
    portal.pasang(DATA_ENOM, respons([record_enom("PLK001", "2026-03-10 09:00:00")], Date="Tue, 10 Mar 2026 03:00:00 GMT"))
    res = app.sihd_td_pull(cfg(source="enom"))
    [baris] = app.td.data()
    assert res["ok"] and res["calib"]["offset_h"] == 1
    assert (baris["Down_Sejak"], baris["Zona_Portal"], baris["Sumber"]) == ("2026-03-10 08:00", "WITA", "ENOM")


def test_site_hilang_ditandai_up_dan_remark_hd_tetap(app, portal, cfg, isi_sheet):
    isi_sheet("PLK001", "PLK002", Penyebab_HD="PLN Padam", Kondisi_HD="genset jalan")
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown({"site_id": "PLK001", "durasi": "2h 0m"})))
    res = app.sihd_td_pull(cfg())
    assert status(app) == {"PLK001": "DOWN", "PLK002": "CLEAR"}
    assert res["up_ids"] == ["PLK002"]
    assert {(r["Penyebab_HD"], r["Kondisi_HD"]) for r in app.td.data()} == {("PLN Padam", "genset jalan")}
    assert app.td.data()[1]["Durasi_Menit"] == "120"


def test_site_down_lagi_membuka_episode_lama(app, portal, cfg, isi_sheet):
    isi_sheet("PLK001", Status="CLEAR", Cleared_At="2026-03-10 09:00:00", Penyebab_HD="PLN Padam")
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK001")))
    res = app.sihd_td_pull(cfg())
    [baris] = app.td.data()
    assert (res["reopened"], baris["Status"], baris["Cleared_At"], baris["Penyebab_HD"]) == (1, "DOWN", "", "PLN Padam")


# --- Data kosong ----------------------------------------------------------------------------------------------------

def test_sitedown_semua_up_berarti_nol_site_down(app, portal, cfg, isi_sheet):
    isi_sheet("PLK001")
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown({"site_id": "PLK001", "status": "Up"})))
    res = app.sihd_td_pull(cfg())
    assert (res["ok"], res["n"], res["up"]) == (True, 0, 1)


@pytest.mark.parametrize("sumber, url, isi", [("auto", URL_SITEDOWN, payload_sitedown()), ("enom", DATA_ENOM, []),
                                              ("enom", DATA_ENOM, {"site_down": []})])
def test_kosong_mendadak_ditahan_sampai_dikonfirmasi(app, portal, cfg, isi_sheet, sumber, url, isi):
    isi_sheet("PLK001", "PLK002", "PLK003")
    portal.pasang(url, respons(isi))
    res = app.sihd_td_pull(cfg(source=sumber))
    assert res["level"] == "warn" and "0 site" in res["held"]
    assert set(status(app).values()) == {"DOWN"}

    app.sihd_td_confirm_clear()
    assert set(status(app).values()) == {"CLEAR"}
    assert app.st.session_state["sihd_td_pending"] is None


def test_data_parsial_ditahan(app, portal, cfg, isi_sheet):
    ids = [f"PLK{i:03d}" for i in range(1, 11)]
    isi_sheet(*ids)
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown(*ids[:2])))
    res = app.sihd_td_pull(cfg())
    assert "hanya mengembalikan 2 site" in res["held"]
    assert set(status(app).values()) == {"DOWN"}


def test_enom_jumlah_portal_tidak_cocok_ditahan(app, portal, cfg, isi_sheet):
    isi_sheet("PLK001", "PLK002")
    portal.pasang(DATA_ENOM, respons({"total_down": 5, "site_down": [record_enom("PLK001")]}))
    res = app.sihd_td_pull(cfg(source="enom"))
    assert res["level"] == "warn" and "melaporkan 5 site" in res["held"]
    assert status(app)["PLK002"] == "DOWN"


@pytest.mark.parametrize("isi", ["", "   "])
def test_respons_tanpa_isi_adalah_kegagalan(app, portal, cfg, isi_sheet, isi):
    isi_sheet("PLK001")
    portal.pasang(URL_SITEDOWN, respons(isi))
    portal.pasang(DATA_ENOM, respons(isi))
    sebelum = copy.deepcopy(app.td.isi)
    assert app.sihd_td_pull(cfg())["ok"] is False
    assert app.td.isi == sebelum


# --- Format berubah -------------------------------------------------------------------------------------------------

@pytest.mark.parametrize("isi, pesan", [
    ('{"lastUpdated": "10-MAR-2026", "sites": [{"site_id"', "bukan JSON yang sah"),
    ("<html><body>Sedang pemeliharaan</body></html>", "bukan JSON yang sah"),
    ({"lastUpdated": "10-MAR-2026, 10:00:00", "data": []}, "key 'sites' tidak ditemukan"),
    ({"sites": {"PLK001": {"status": "Down"}}}, "key 'sites' tidak ditemukan"),
    ([{"site_id": "PLK001"}], "key 'sites' tidak ditemukan"),
    ({"sites": [{"site_id": "PLK001", "state": "Down"}]}, "kolom 'status' tidak dikenali"),
])
def test_sitedown_format_berubah_tidak_mengubah_data(app, portal, cfg, isi_sheet, isi, pesan):
    isi_sheet("PLK001", "PLK002")
    sebelum = copy.deepcopy(app.td.isi)
    portal.pasang(URL_SITEDOWN, respons(isi))
    res = app.sihd_td_pull(cfg(source="vercel"))
    assert res["ok"] is False and pesan in res["message"]
    assert app.td.isi == sebelum
    assert app.log.data()[0]["Hasil"] == "GAGAL_TARIK"


@pytest.mark.parametrize("isi", [{"versi": 2, "pesan": "halo"}, '[{"Site ID": "PLK0', "<html><p>Pemeliharaan</p></html>"])
def test_enom_format_berubah_tidak_mengubah_data(app, portal, cfg, isi_sheet, isi):
    isi_sheet("PLK001")
    sebelum = copy.deepcopy(app.td.isi)
    portal.pasang(DATA_ENOM, respons(isi))
    res = app.sihd_td_pull(cfg(source="enom"))
    assert res["ok"] is False and "TIDAK diubah" in res["message"]
    assert app.td.isi == sebelum


def test_enom_tanpa_site_id_yang_dikenali_ditolak(app, portal, cfg, isi_sheet):
    isi_sheet("PLK001")
    portal.pasang(DATA_ENOM, respons([{"Site ID": "", "Aging": 1, "RCA": "Power", "Alarm": "x"}]))
    res = app.sihd_td_pull(cfg(source="enom"))
    assert res["ok"] is False and "Site ID" in res["message"]
    assert status(app) == {"PLK001": "DOWN"}


@pytest.mark.parametrize("isi", [
    {"hasil": {"site_down": [record_enom("PLK001")]}},                                        # dibungkus lebih dalam
    {"PLK001": {"aging": 0.1, "rca": "Power"}, "PLK002": {"aging": 0.1, "rca": "FO"}},        # peta per Site ID
    [["site_id", "aging", "rca"], ["PLK001", 0.1, "Power"]],                                  # baris pertama = judul kolom
])
def test_enom_variasi_struktur_tetap_terbaca(app, portal, cfg, isi):
    portal.pasang(DATA_ENOM, respons(isi))
    assert app.sihd_td_pull(cfg(source="enom"))["ok"]
    assert status(app)["PLK001"] == "DOWN"


# --- Duplikat -------------------------------------------------------------------------------------------------------

def test_sitedown_duplikat_disimpan_sekali(app, portal, cfg):
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK001", "plk001", "PLK001_LAMA", "PLK002")))
    app.sihd_td_pull(cfg())
    assert [r["Site_ID"] for r in app.td.data()] == ["PLK001", "PLK002"]


def test_enom_duplikat_digabung_dengan_jam_paling_awal(app, portal, cfg):
    portal.pasang(DATA_ENOM, respons([
        record_enom("PLK001", "2026-03-10 08:00:00", 2 / 24, **{"Ticket ID": "INC-A"}),
        record_enom("PLK001", "2026-03-10 06:00:00", 4 / 24, **{"Ticket ID": "INC-B"})]))
    app.sihd_td_pull(cfg(source="enom"))
    [baris] = app.td.data()
    assert (baris["Down_Sejak"], baris["Tiket"]) == ("2026-03-10 06:00", "INC-A / INC-B")


def test_tarikan_berulang_tidak_menambah_baris(app, portal, cfg):
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK001")))
    app.sihd_td_pull(cfg())
    res = app.sihd_td_pull(cfg())
    assert res["new"] == 0 and len(app.td.data()) == 1


def test_baris_ganda_di_sheet_dibereskan_remark_dipertahankan(app, portal, cfg, isi_sheet):
    isi_sheet("PLK001")
    isi_sheet("PLK001", Penyebab_HD="PLN Padam")
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK001")))
    app.sihd_td_pull(cfg())
    assert [(r["Status"], r["Penyebab_HD"]) for r in app.td.data()] == [("DUP", ""), ("DOWN", "PLN Padam")]


# --- Portal gagal dibuka --------------------------------------------------------------------------------------------

@pytest.mark.parametrize("galat", GALAT_JARINGAN + [500, 503, 403, 404])
def test_sitedown_gagal_memakai_enom_tanpa_menandai_up(app, portal, cfg, isi_sheet, galat):
    isi_sheet("PLK001", "PLK002")
    portal.pasang(URL_SITEDOWN, respons("galat", galat, "text/plain") if isinstance(galat, int) else galat)
    portal.pasang(DATA_ENOM, respons([record_enom("PLK001"), record_enom("PLK003")]))
    res = app.sihd_td_pull(cfg())
    assert (res["ok"], res["level"], res["sumber"]) == (True, "warn", "ENOM")
    assert "CADANGAN" in res["message"]
    assert status(app) == {"PLK001": "DOWN", "PLK002": "DOWN", "PLK003": "DOWN"}


@pytest.mark.parametrize("galat", GALAT_JARINGAN + [500, 401, 404])
def test_kedua_portal_gagal_data_lama_utuh(app, portal, cfg, isi_sheet, galat):
    isi_sheet("PLK001")
    sebelum = copy.deepcopy(app.td.isi)
    j = respons("galat", galat, "text/plain") if isinstance(galat, int) else galat
    portal.pasang(URL_SITEDOWN, j)
    portal.pasang(DATA_ENOM, j)
    res = app.sihd_td_pull(cfg())
    assert (res["ok"], res["level"]) == (False, "err")
    assert "SiteDown:" in res["message"] and "ENOM:" in res["message"]
    assert app.td.isi == sebelum


@pytest.mark.parametrize("sumber, url, isi", [("vercel", URL_SITEDOWN, payload_sitedown("PLK001")),
                                              ("enom", DATA_ENOM, [record_enom("PLK001")])])
def test_gangguan_sesaat_dicoba_ulang(app, portal, cfg, sumber, url, isi):
    portal.pasang(url, requests.exceptions.ReadTimeout("uji"), respons(isi))
    assert app.sihd_td_pull(cfg(source=sumber))["ok"]
    assert portal.jumlah(url) == 2


def test_enom_ssl_bermasalah_ditarik_tanpa_verifikasi_dan_diberi_tanda(app, portal, cfg):
    portal.pasang(DATA_ENOM, requests.exceptions.SSLError("uji"), respons([record_enom("PLK001")]))
    res = app.sihd_td_pull(cfg(source="enom"))
    assert res["ok"] and "tanpa verifikasi" in res["message"]
    assert [p["verify"] for p in portal.panggilan] == [True, False]


def test_enom_ssl_bermasalah_ditolak_bila_opsi_dimatikan(app, portal, cfg):
    portal.pasang(DATA_ENOM, requests.exceptions.SSLError("uji"))
    res = app.sihd_td_pull(cfg(source="enom", ssl_fallback=False))
    assert res["ok"] is False and "SSL" in res["message"]
    assert all(p["verify"] is True for p in portal.panggilan)


# --- Google Sheets gagal & tarikan bersamaan ------------------------------------------------------------------------

@pytest.mark.parametrize("rusak, pesan", [("baca", "Gagal membaca sheet"), ("tulis", "GAGAL disimpan")])
def test_sheet_gagal_dilaporkan(app, portal, cfg, isi_sheet, rusak, pesan):
    isi_sheet("PLK001")
    sebelum = copy.deepcopy(app.td.isi)
    app.td.rusak.add(rusak)
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK002")))
    res = app.sihd_td_pull(cfg())
    assert res["ok"] is False and pesan in res["message"]
    assert app.td.isi == sebelum


def test_tarikan_bersamaan_dilewati(app, portal, cfg):
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK001")))
    kunci = app._sihd_td_shared()["lock"]
    with kunci:
        assert app.sihd_td_pull_guarded(cfg=cfg()) is None
    assert portal.panggilan == []
    assert app.sihd_td_pull_guarded(cfg=cfg())["ok"]
    assert not kunci.locked()
