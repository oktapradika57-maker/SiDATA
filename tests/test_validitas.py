"""Skor validitas, audit terhadap riwayat SiteDown, dan pemulihan kejadian yang terlewat."""
import datetime

import pytest

from conftest import SEKARANG, URL_SITEDOWN, payload_sitedown, respons


def baca(app):
    return app._sihd_tbl_load(app.SIHD_TD_CFG, force=True)


def butir(hasil):
    return {i["code"]: i["pct"] for i in hasil["items"]}


def riwayat(site, menit_down, menit_akhir=55):
    """trend_history tiap 5 menit mulai 09:00; `site` down sampai sebelum `menit_down`."""
    return [{"ts": f"2026-03-10 09:{m:02d}", "down_sites": [site] if m < menit_down else []} for m in range(0, menit_akhir + 1, 5)]


def test_semua_cocok_skor_100(app, isi_sheet):
    isi_sheet("PLK001", "PLK002")
    h = app.sihd_val_check(baca(app), now=SEKARANG, last_ids={"PLK001", "PLK002"}, last_src="SiteDown", last_ok_age_s=60,
                           portal_at="2026-03-10 09:58")
    assert (h["score"], h["level"], h["n_active"]) == (100.0, "ok", 2)
    assert butir(h)["capture"] is None


def test_beda_dengan_sumber_menurunkan_skor(app, isi_sheet):
    isi_sheet("PLK001", "PLK002")
    h = app.sihd_val_check(baca(app), now=SEKARANG, last_ids={"PLK002", "PLK003"}, last_src="SiteDown")
    assert butir(h)["sync"] == pytest.approx(33.3)
    rincian = h["items"][0]["detail"]
    assert "Hanya di Sheets: PLK001" in rincian and "Hanya di SiteDown: PLK003" in rincian


@pytest.mark.parametrize("umur_s, dibuat, harap", [(450, "", 100.0), (1500, "", 0.0), (60, "2026-03-10 09:00", 0.0),
                                                 (60, "2026-03-10 09:45", 100.0)])
def test_kesegaran(app, umur_s, dibuat, harap):
    h = app.sihd_val_check(baca(app), now=SEKARANG, last_ok_age_s=umur_s, interval_s=300, portal_at=dibuat)
    assert butir(h)["fresh"] == harap


def test_kualitas_baris_buruk_terdeteksi(app, isi_sheet):
    isi_sheet("PLK001")
    isi_sheet("PLK002", Down_Sejak="format aneh")
    isi_sheet("PLK003", Down_Sejak="2026-03-11 10:00", NOP="Belum Terpetakan")
    isi_sheet("PLK004", "PLK004", Penyebab_HD="Menunggu Sinkron (Sebenarnya UP)")
    p = butir(app.sihd_val_check(baca(app), now=SEKARANG))
    assert (p["time"], p["clean"], p["field"]) == (50.0, 50.0, 75.0)


def test_tanpa_data_sama_sekali_tidak_ada_skor(app):
    h = app.sihd_val_check(None, now=SEKARANG)
    assert (h["score"], h["level"]) == (None, "na")


def test_audit_menemukan_kejadian_terlewat(app, isi_sheet):
    isi_sheet("PLK002")
    trend = app.sihd_val_trend_parse(payload_sitedown("PLK001", trend_history=riwayat("PLK001", 40)), now=SEKARANG)
    a = app.sihd_val_audit(trend, baca(app), now=SEKARANG)
    assert (a["ok"], a["total"], a["covered"], a["capture_pct"]) == (True, 1, 0, 0.0)
    [m] = a["missed"]
    assert (m["sid"], m["mins"], m["ongoing"]) == ("PLK001", 40, False)
    assert butir(app.sihd_val_check(baca(app), now=SEKARANG, audit=a))["capture"] == 0.0


def test_audit_kejadian_yang_tercatat_dihitung_tertangkap(app, isi_sheet):
    isi_sheet("PLK001", Status="CLEAR", Cleared_At="2026-03-10 09:40:00")
    trend = app.sihd_val_trend_parse({"trend_history": riwayat("PLK001", 40)}, now=SEKARANG)
    assert app.sihd_val_audit(trend, baca(app), now=SEKARANG)["capture_pct"] == 100.0


@pytest.mark.parametrize("isi", [{}, {"trend_history": []}, {"trend_history": ["rusak", {"ts": "???", "down_sites": ["PLK001"]}]}])
def test_audit_riwayat_kosong_atau_rusak(app, isi_sheet, isi):
    isi_sheet("PLK001")
    a = app.sihd_val_audit(app.sihd_val_trend_parse(isi, now=SEKARANG), baca(app), now=SEKARANG)
    assert a["ok"] is False and a["reason"]


def test_snapshot_ganda_digabung_dan_celah_memutus_kejadian(app):
    def snap(jam, menit, *ids):
        return {"ts": f"2026-03-10 {jam:02d}:{menit:02d}", "down_sites": list(ids)}
    isi = [snap(8, m, "PLK001") for m in (0, 5, 10, 15)] + [snap(8, 15, "PLK002")] + [snap(9, m, "PLK001") for m in (30, 35, 40, 45)]
    trend = app.sihd_val_trend_parse({"trend_history": isi}, now=SEKARANG)
    assert len(trend["snaps"]) == 8
    iv = [i for i in app.sihd_val_intervals(trend) if i["sid"] == "PLK001"]
    assert [(i["start"].strftime("%H:%M"), i["ongoing"]) for i in iv] == [("08:00", False), ("09:30", True)]


def test_kejadian_terlewat_dipulihkan_sekali_saja(app, portal, cfg, isi_sheet):
    isi_sheet("PLK002")
    portal.pasang(URL_SITEDOWN, respons(payload_sitedown("PLK002", trend_history=riwayat("PLK001", 40))))
    app.sihd_td_pull(cfg(backfill=True))
    app._sihd_td_shared()["bf_last"] = 0.0                    # lewati jeda 30 menit
    app.sihd_td_pull(cfg(backfill=True))
    pulih = [r for r in app.td.data() if r["Site_ID"] == "PLK001"]
    assert [(r["Status"], r["Down_Sejak"], r["Durasi_Menit"], r["Sumber"]) for r in pulih] == [
        ("CLEAR", "2026-03-10 09:00", "40", "SiteDown-Riwayat")]


@pytest.mark.parametrize("teks, menit", [("2d 4h 51m", 3171), ("51m", 51), ("2 hari 4 jam 5 menit", 3125), ("04:51", 291), (90, 90),
                                         ("", None), ("-", None), (None, None), (-5, None)])
def test_baca_durasi(app, teks, menit):
    assert app._sihd_vc_dur_min(teks) == menit


@pytest.mark.parametrize("teks", ["10-MAR-2026, 10:24:00", "10 Maret 2026 10:24", "2026-03-10 10:24", 1773113040, 1773113040000])
def test_baca_jam_sitedown(app, teks):
    assert app._sihd_vc_parse_dt(teks) == datetime.datetime(2026, 3, 10, 10, 24)
