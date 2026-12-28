"""Uji tiruan unggah foto: App.py dijalankan utuh, tetapi Cloudinary dan Google Sheets diganti tiruan di memori.

Jalankan dari folder utama repositori:
    pip install -r requirements.txt pytest
    python -m pytest tests -q
"""
import json
import re
import socket
from pathlib import Path

import cloudinary.uploader
import gspread
import pytest
import streamlit as st
from google.oauth2.service_account import Credentials
from streamlit.testing.v1 import AppTest

APP = Path(__file__).resolve().parents[1] / "App.py"
BELUM = "BELUM TERSIMPAN"


class CloudinaryTiruan:
    """Menggagalkan berkas yang isinya memuat salah satu penanda di `rusak`."""

    def __init__(self):
        self.rusak = {}
        self.terkirim = []

    def upload(self, data, **opsi):
        for penanda, err in self.rusak.items():
            if penanda in data:
                raise err
        self.terkirim.append(data)
        return {"secure_url": f"https://res.cloudinary.com/tiruan/upload/{opsi['folder']}/{len(self.terkirim)}"}


class SheetTiruan:
    def __init__(self, judul, isi=None):
        self.title, self.isi, self.tulisan, self.pembaruan = judul, isi or [], [], []

    def get_all_values(self):
        return [list(b) for b in self.isi]

    def row_values(self, n):
        return list(self.isi[n - 1]) if len(self.isi) >= n else []

    def insert_row(self, baris, index=1, **_):
        self.tulisan.append(baris)
        self.isi.insert(index - 1, baris)

    def append_row(self, baris, **_):
        self.tulisan.append(baris)
        self.isi.append(baris)

    def get_all_records(self):
        return [dict(zip(self.isi[0], b + [""] * (len(self.isi[0]) - len(b)))) for b in self.isi[1:]]

    def batch_update(self, data, **_):
        self.pembaruan += data

    def update_cell(self, baris, kolom, nilai):
        self.tulisan.append((baris, kolom, nilai))

    def clear(self):
        self.isi = []

    def update(self, *args, **kwargs):
        nilai = kwargs.get("values") or next(a for a in args if isinstance(a, list))
        self.isi[:len(nilai)] = [list(b) for b in nilai]


class SpreadsheetTiruan:
    def __init__(self):
        kepala = ["Timestamp", "Site Name", "NOP", "Teknisi", "Status", "Data JSON"]
        self.sheet = {n: SheetTiruan(n, [list(kepala)]) for n in ("Report Preventive", "Report PBU", "Project", "SiHD")}

    def worksheet(self, nama):
        return self.sheet.setdefault(nama, SheetTiruan(nama))

    def worksheets(self):
        return list(self.sheet.values())

    def add_worksheet(self, title, **_):
        return self.worksheet(title)

    def values_batch_get(self, rentang, **_):
        return {"valueRanges": [{"values": self.worksheet(r.split("'")[1]).get_all_values()} for r in rentang]}


@pytest.fixture
def awan(monkeypatch):
    """Tidak ada satu pun permintaan yang bisa keluar ke layanan asli."""
    def tolak(*_a, **_k):
        raise OSError("jaringan ditutup selama uji")

    monkeypatch.setattr(socket.socket, "connect", tolak)
    monkeypatch.setattr(socket, "getaddrinfo", tolak)
    st.cache_data.clear()
    st.cache_resource.clear()
    foto, buku = CloudinaryTiruan(), SpreadsheetTiruan()
    monkeypatch.setattr(cloudinary.uploader, "upload", foto.upload)
    monkeypatch.setattr(Credentials, "from_service_account_info", lambda *a, **k: None)
    monkeypatch.setattr(gspread, "authorize", lambda *_: type("Klien", (), {"open_by_key": lambda s, k: buku})())
    yield foto, buku
    st.cache_data.clear()
    st.cache_resource.clear()


def buka(menu, **sesi):
    at = AppTest.from_file(str(APP), default_timeout=120)
    at.secrets["gcp_json"] = "{}"
    # Dibaca bila akun Cloudinary dan daftar tim sudah dipindah ke st.secrets; tanpa itu tidak berpengaruh
    at.secrets["CLOUDINARY_ACCOUNTS"] = [{"cloud_name": "tiruan", "api_key": "x", "api_secret": "x"}]
    at.secrets["TIM_PLK"] = ["TIM UJI SATU", "TIM UJI DUA"]
    for k, v in {"active_menu": menu, **sesi}.items():
        at.session_state[k] = v
    at.run()
    assert not at.exception, at.exception
    return at


def jpg(nama):
    return (nama, b"isi " + nama.encode(), "image/jpeg")


def tekan(at, teks):
    next(b for b in at.button if teks in b.label).click()
    at.run()
    assert not at.exception, at.exception


def pilih_pertama(widget):
    """Isi selectbox/multiselect dengan pilihan nyata pertama dari master data."""
    nilai = next(o for o in widget.options if o)
    widget.set_value([nilai] if widget.type == "multiselect" else nilai)
    return nilai


def pesan(elemen):
    return "\n".join(e.value for e in elemen)


# ------------------------------------------------------------------ Pangkalan Bun
def form_pbu():
    at = buka("📸 Form Pelaporan (Lapangan)", role="Lapangan", area_lapangan="Pangkalan Bun")
    pilih_pertama(at.multiselect(key="pb_te"))
    pilih_pertama(at.selectbox(key="pb_sid"))
    at.text_input(key="kd").set_value("5500 VA")
    at.file_uploader(key="pb_foto_site").set_value([jpg("site1.jpg"), jpg("site2.jpg")])
    at.file_uploader(key="pb_foto_genset").set_value([jpg("genset.jpg")])
    return at


def test_pbu_gagal_tidak_disimpan_lalu_bisa_diulang(awan):
    foto, buku = awan
    foto.rusak = {b"site2.jpg": ConnectionError("timeout")}
    at = form_pbu()
    tekan(at, "SUBMIT SITE VISIT")

    assert "BERHASIL" not in pesan(at.success)
    assert BELUM in pesan(at.error) and "1 dari 3" in pesan(at.error)
    assert "Foto Site" in pesan(at.error) and "site2.jpg" in pesan(at.error)
    assert "site1.jpg" not in pesan(at.error) and "genset.jpg" not in pesan(at.error)
    assert buku.sheet["Report PBU"].tulisan == []
    assert at.text_input(key="kd").value == "5500 VA"
    assert len(at.file_uploader(key="pb_foto_site").value) == 2

    # Sinyal pulih: cukup tekan tombol yang sama
    foto.rusak = {}
    tekan(at, "SUBMIT SITE VISIT")
    assert "BERHASIL" in pesan(at.success) and BELUM not in pesan(at.error)
    (baris,) = buku.sheet["Report PBU"].tulisan
    laporan = json.loads(baris[5])
    assert len(laporan["pb_url_site"]) == 2 and len(laporan["pb_url_genset"]) == 1
    assert laporan["pb_kelistrikan"]["daya"] == "5500 VA"
    assert len(foto.terkirim) == 3, "foto yang sudah berhasil tidak boleh dikirim ulang"


def test_pbu_tanpa_foto_tetap_bisa_disimpan(awan):
    foto, buku = awan
    at = form_pbu()
    at.file_uploader(key="pb_foto_site").set_value(None)
    at.file_uploader(key="pb_foto_genset").set_value(None)
    tekan(at, "SUBMIT SITE VISIT")
    assert "BERHASIL" in pesan(at.success)
    assert len(buku.sheet["Report PBU"].tulisan) == 1 and foto.terkirim == []


def test_foto_rusak_bisa_dihapus_agar_laporan_tersimpan(awan):
    foto, buku = awan
    foto.rusak = {b"site2.jpg": Exception("Invalid image file")}
    at = form_pbu()
    tekan(at, "SUBMIT SITE VISIT")
    assert "bukan format foto" in pesan(at.error)
    at.file_uploader(key="pb_foto_site").set_value([jpg("site1.jpg")])
    tekan(at, "SUBMIT SITE VISIT")
    assert "BERHASIL" in pesan(at.success)
    assert len(json.loads(buku.sheet["Report PBU"].tulisan[0][5])["pb_url_site"]) == 1


# ------------------------------------------------------------------ Palangkaraya
def form_standar(kategori):
    at = buka("📸 Form Pelaporan (Lapangan)", role="Lapangan", area_lapangan="Palangkaraya", proj_unlocked=True)
    next(r for r in at.radio if "Kategori Site" in r.label).set_value(kategori)
    at.run()
    assert not at.exception, at.exception
    return at


def test_sps_foto_dan_datalog(awan):
    foto, buku = awan
    foto.rusak = {b"panel.jpg": ConnectionError("timeout"), b"log.csv": ConnectionError("timeout")}
    at = form_standar("SPS")
    pilih_pertama(next(s for s in at.selectbox if s.label == "Pilih Site ID"))
    pilih_pertama(next(m for m in at.multiselect if "Pelaksana" in m.label))
    at.file_uploader(key="spics").set_value([jpg("view.jpg")])
    at.file_uploader(key="pb_0").set_value(jpg("panel.jpg"))
    at.file_uploader(key="datalog_all").set_value([("log.csv", b"isi log.csv", "text/csv")])
    tekan(at, "SINKRONKAN DATA SPS")
    assert "BERHASIL" not in pesan(at.success)
    assert "Panel #1 Kondisi" in pesan(at.error) and "log.csv" in pesan(at.error)
    assert buku.sheet["Report Preventive"].tulisan == []

    foto.rusak = {}
    tekan(at, "SINKRONKAN DATA SPS")
    assert "BERHASIL" in pesan(at.success)
    laporan = json.loads(buku.sheet["Report Preventive"].tulisan[0][5])
    assert laporan["url_sites"] and laporan["panel_data"][0]["URL_Before"] and laporan["datalog_files"][0]["url"]
    assert len(foto.terkirim) == 3


def test_reguler_foto_wajib(awan):
    foto, buku = awan
    foto.rusak = {b"f_i_s.jpg": ConnectionError("timeout")}
    at = form_standar("Site Reguler")
    pilih_pertama(at.selectbox(key="reg_site"))
    pilih_pertama(at.multiselect(key="reg_fme"))
    next(m for m in at.multiselect if "Pilih Action" in m.label).set_value(["Replace RRU"])
    at.text_area(key="reg_note_action").set_value("selesai")
    for t in at.text_input:
        if t.label.split(" (")[0].endswith("*"):
            t.set_value("1")
    for k in ("f_prob", "f_act"):
        at.file_uploader(key=k).set_value([jpg(k + ".jpg")])
    for k in ("v_rn", "v_sn", "v_tn", "i_r", "i_s", "i_t", "ldc", "bcl", "cap", "mod"):
        at.file_uploader(key="f_" + k).set_value(jpg(f"f_{k}.jpg"))
    tekan(at, "SINKRONKAN DATA REGULER")
    assert "BERHASIL" not in pesan(at.success)
    assert "1 dari 12" in pesan(at.error) and "Foto Load AC S" in pesan(at.error)
    assert buku.sheet["Report Preventive"].tulisan == []

    foto.rusak = {}
    tekan(at, "SINKRONKAN DATA REGULER")
    assert "BERHASIL" in pesan(at.success)
    assert json.loads(buku.sheet["Report Preventive"].tulisan[0][5])["cond_data"]["url_i_s"]


def test_project_baru(awan):
    foto, buku = awan
    foto.rusak = {b"awal.jpg": ConnectionError("timeout")}
    at = form_standar("Project")
    pilih_pertama(at.multiselect(key="proj_fme"))
    next(s for s in at.selectbox if s.label == "Pilih Jenis Project:").set_value("SVA")
    at.run()
    pilih_pertama(at.selectbox(key="sva_site"))
    next(t for t in at.text_input if "Tiket SVA" in t.label).set_value("T-1")
    at.file_uploader(key="sva_1").set_value([jpg("awal.jpg")])
    tekan(at, "SINKRONKAN PROJECT")
    assert "BERHASIL" not in pesan(at.success) and BELUM in pesan(at.error)
    assert buku.sheet["Project"].tulisan == []

    foto.rusak = {}
    tekan(at, "SINKRONKAN PROJECT")
    assert "BERHASIL" in pesan(at.success)
    assert len(json.loads(buku.sheet["Project"].tulisan[0][5])["proj_data"]["url_sva1"]) == 1


# ------------------------------------------------------------------ Menu lain
def test_update_po_tidak_menggandakan_foto(awan):
    foto, buku = awan
    po = {"site_name": "PO: 1", "kategori": "Project", "status": "On Progress",
          "proj_data": {"jenis_project": "PO", "no_po": "1", "mitra": "M", "nilai_po": "1000", "note_akhir": "lama",
                        "url_awal": ["https://lama/1"], "tabel_pekerjaan": []}}
    buku.sheet["Project"].isi.append(["t", "PO: 1", "PLK", "A", "On Progress", json.dumps(po)])
    foto.rusak = {b"b.jpg": ConnectionError("timeout")}
    at = buka("💎 Executive Project Dashboard", role="Admin", proj_dash_unlocked=True)
    unggah = next(u for u in at.file_uploader if "Foto Before" in u.label)
    unggah.set_value([jpg("a.jpg"), jpg("b.jpg")])
    next(t for t in at.text_area if "Remark PO" in t.label).set_value("baru")
    tekan(at, "SIMPAN UPDATE PO")
    assert BELUM in pesan(at.error)
    assert buku.sheet["Project"].tulisan == []
    di_memori = next(r for r in at.session_state["laporan_db"] if r["site_name"] == "PO: 1")
    assert di_memori["proj_data"]["url_awal"] == ["https://lama/1"]
    assert di_memori["proj_data"]["note_akhir"] == "lama"

    foto.rusak = {}
    tekan(at, "SIMPAN UPDATE PO")
    tersimpan = json.loads(next(t[2] for t in buku.sheet["Project"].tulisan if t[1] == 6))["proj_data"]
    assert len(tersimpan["url_awal"]) == 3 and tersimpan["note_akhir"] == "baru"


def cek_gagal_lalu_ulang(at, foto, sheet, tombol, nama_file):
    foto.rusak = {nama_file.encode(): ConnectionError("timeout")}
    tekan(at, tombol)
    assert BELUM in pesan(at.error) and nama_file in pesan(at.error)
    assert "berhasil" not in pesan(at.success).lower()
    assert sheet.tulisan == [], "laporan tidak boleh tertulis"
    foto.rusak = {}
    tekan(at, tombol)
    assert BELUM not in pesan(at.error)
    assert "https://res.cloudinary.com/tiruan" in str(sheet.tulisan[-1])


@pytest.mark.parametrize("modul, uploader, tombol, sheet", [
    ("🎓 2. Sertifikasi (WAH, BA, BE)", "sd_srt_file", "SIMPAN DATA SERTIFIKAT", "SiDAVID_Sertifikat"),
    ("🧩 4. Validasi Data Lainnya (Standby)", "sd_lnn_file", "SIMPAN VALIDASI DATA LAINNYA", "SiDAVID_Validasi_Lain"),
])
def test_sidavid(awan, modul, uploader, tombol, sheet):
    foto, buku = awan
    at = buka("🛡️ SiDAVID (Verifikasi Internal)", role="Admin", sd_nav_radio=modul)
    if uploader == "sd_lnn_file":
        at.text_input(key="sd_lnn_obj").set_value("Mobil 1")
    else:
        at.text_input(key="sd_srt_tim_txt").set_value("Tim Uji")
    at.file_uploader(key=uploader).set_value(("bukti.pdf", b"isi bukti.pdf", "application/pdf"))
    cek_gagal_lalu_ulang(at, foto, buku.worksheet(sheet), tombol, "bukti.pdf")


def test_hard_akses(awan):
    foto, buku = awan
    at = buka("🚧 Form & Peta Hard Akses", role="Admin",
              sha_nav_radio="📝 Form Input Hard Akses (PBU & PLK + Moda Sewa & Foto)")
    at.text_input(key="sha_sid_man").set_value("PBU001")
    at.text_input(key="sha_lok").set_value("Km 18")
    at.text_area(key="sha_ket_in").set_value("banjir")
    at.file_uploader(key="sha_pics_up").set_value([jpg("jalan.jpg")])
    cek_gagal_lalu_ulang(at, foto, buku.worksheet("Site Hard Akses"), "SIMPAN DATA HARD AKSES", "jalan.jpg")


MANAGER = {"username": "uji", "nama": "Uji", "jabatan": "-", "role": "MANAGER"}


PARAMS_RAB = {"f_mat": 0.92, "f_jasa": 0.85, "hpp_pct": 0.85, "fee_3e": 0.0, "fee_kut": 0.0, "biaya_lain": 0.0,
              "com_rate": 0.075, "com_bulan": 3.0, "pph": 0.0285}


def test_sisava_rab(awan):
    foto, buku = awan
    item = {"sec": "B", "jenis": "Material", "desc": "Kabel", "uom": "m", "qty": 1.0, "harga_tsel": 1000, "harga_kut": 900, "hpp": 500}
    form = {"nop": "PALANGKA RAYA", "ticket": "T-1", "area": "KALIMANTAN", "kota": "Palangka Raya", "tanggal": "2026-01-01",
            "due_time": "2026-01-04 17:00", "params": PARAMS_RAB, "catatan": "", "edit_id": None, "old_urls": [], "ver": 0,
            "sites": [{"uid": "abc", "site_id": "PLK001", "site_name": "Site", "pekerjaan": "Ganti kabel", "items": [item]}],
            "evidence": [("harga.jpg", b"isi harga.jpg")]}
    at = buka("💠 SiSAVA", role="Admin", sv_user=MANAGER, sv_nav="➕ Pengajuan RAB", sv_form=form)
    at.checkbox(key="svw_ok").check()
    at.run()
    cek_gagal_lalu_ulang(at, foto, buku.worksheet("SISAVA_RAB"), "Ajukan RAB", "harga.jpg")


def test_sisava_bukti_pekerjaan(awan):
    foto, buku = awan
    buku.worksheet("SISAVA_RAB").isi = [["rab_id", "ticket_no", "status", "dibuat_oleh", "log"],
                                       ["RAB-1", "T-1", "SVA: Terisi (Pekerjaan Berjalan)", "uji", "[]"]]
    at = buka("💠 SiSAVA", role="Admin", sv_user=MANAGER, sv_nav="📤 Upload Pekerjaan")
    at.file_uploader(key="svw_kf_RAB-1").set_value([jpg("sebelum.jpg"), ("ba.pdf", b"isi ba.pdf", "application/pdf")])
    at.run()
    foto.rusak = {b"ba.pdf": ConnectionError("timeout")}
    tekan(at, "Kirim Bukti Pekerjaan")
    assert BELUM in pesan(at.error) and "ba.pdf" in pesan(at.error)
    assert buku.worksheet("SISAVA_RAB").pembaruan == []
    foto.rusak = {}
    tekan(at, "Kirim Bukti Pekerjaan")
    assert str(buku.worksheet("SISAVA_RAB").pembaruan).count("https://res.cloudinary.com/tiruan") == 2


# ------------------------------------------------------------------ Penjaga untuk form baru
def test_semua_form_memeriksa_kegagalan():
    kode = APP.read_text(encoding="utf-8")
    di_luar_batch = re.findall(r"(?<!def )\bupload_(?:image|datalog|multiple_images)\(", kode)
    assert di_luar_batch == [], "form harus mengunggah lewat BatchUnggah"
    potongan = kode.split("= BatchUnggah()")[1:]
    assert len(potongan) == 13
    for p in potongan:
        cek = p.find("unggah.lapor_gagal()")
        tulis = re.search(r"\.insert_row\(|\.update_cell\(|gsheet_append_row\(|gsheet_overwrite_ws\(|store\.(?:add|update)_rab\(|_sv_act\(", p)
        assert 0 <= cek < tulis.start(), p[:300]
