"""Panel tiket SiRapi di form laporan: daftar tiket yang belum dilaporkan per nama, dan penandaan setelah laporan tersimpan."""
import datetime

import pandas as pd
import streamlit as st

import tiket_sirapi as ts

GAGAL = "tp_gagal_tersimpan"
KUNCI_SITE = {False: ("sps_site", "reg_site"), True: ("pb_sid",)}     # True = form Pangkalan Bun
KUNCI_NAMA = {False: ("sps_fme", "reg_fme"), True: ("pb_te",)}


@st.cache_data(ttl=300, max_entries=8, show_spinner=False)
def _request(_buka, nop):
    """(request, approval) dari spreadsheet SiRapi, atau None. Kegagalan ikut di-cache supaya Google tidak dipanggil di setiap klik."""
    try:
        v = _buka(ts.SPREADSHEET[nop]).values_batch_get(["'Form Request dana'!A:L", "'Approval BBM'!A:G"])["valueRanges"]
        return v[0].get("values", []), v[1].get("values", [])
    except Exception:
        return None


@st.cache_data(ttl=120, max_entries=1, show_spinner=False)
def _lapor(_tab):
    try:
        return _tab(ts.LAPOR_TAB, ts.LAPOR_KOLOM).get_all_values()
    except Exception:
        return None


def nama_dari_request(buka, nop):
    """Nama yang pernah request di NOP itu, untuk NOP yang belum punya Master Tim di SiDATA."""
    d = _request(buka, nop)
    return sorted({str(r[5]).strip().upper() for r in d[0][1:] if len(r) > 5 and str(r[5]).strip()}) if d else []


def _simpan(tab, baris):
    """True bila tertulis. Bila gagal, baris disimpan di sesi dan bisa dikirim ulang dari panel."""
    try:
        tab(ts.LAPOR_TAB, ts.LAPOR_KOLOM).append_rows(baris, value_input_option="RAW")
    except Exception:
        st.session_state[GAGAL] = baris
        return False
    st.session_state.pop(GAGAL, None)
    _lapor.clear()
    return True


def _isi_form(nop, kunci_pilih, peta, daftar_site, daftar_nama, nama):
    """Setelah tiket dipilih: isi site, nama, dan nomor tiket pada form."""
    pilih = [peta[k] for k in st.session_state.get(kunci_pilih, []) if k in peta]
    if not pilih:
        return
    kode = next(iter(sorted(pilih[0]["kode"])), "")
    site = next((s for s in daftar_site if ts.kode_site(s) == kode), "") if daftar_site else pilih[0]["site"]
    if site:
        for k in KUNCI_SITE[nop == "Pangkalan Bun"]:
            st.session_state[k] = site
    st.session_state["pb_tick"] = ", ".join(t["tiket"] for t in pilih)
    cocok = [n for n in daftar_nama if n.strip().upper() == nama]
    if cocok:
        for k in KUNCI_NAMA[nop == "Pangkalan Bun"]:
            if not st.session_state.get(k):
                st.session_state[k] = cocok


def tampilkan(buka, tab, nop, daftar_site, daftar_nama):
    """Tampilkan panel dan kembalikan tiket yang dipilih untuk laporan ini. Laporan tanpa tiket tetap bisa dikirim."""
    st.session_state["tp_pilihan"] = []
    if st.session_state.get("tp_nop", nop) != nop:      # pindah area: isian otomatis area lama tidak berlaku
        for k in sum((*KUNCI_SITE.values(), *KUNCI_NAMA.values()), ("pb_tick",)):
            st.session_state.pop(k, None)
    st.session_state["tp_nop"] = nop
    if nop not in ts.SPREADSHEET:
        return
    with st.container(border=True):
        st.markdown("#### 🎫 Tiket SiRapi yang belum dilaporkan")
        if st.session_state.get(GAGAL):
            st.warning("Laporan terakhir sudah tersimpan, tetapi tiketnya belum tertandai selesai.")
            if st.button("Tandai tiketnya sekarang", key="tp_ulang") and _simpan(tab, st.session_state[GAGAL]):
                st.rerun()
        data, lapor = _request(buka, nop), ts.sudah_lapor(_lapor(tab))
        if data is None or lapor is None:
            st.caption(f"Daftar tiket {nop} belum bisa dibaca dari SiRapi. Laporan tetap bisa dikirim seperti biasa.")
            if st.session_state.get("role") == "Admin":
                st.caption(f"Untuk admin: bagikan spreadsheet SiRapi {nop} ke akun layanan SiDATA (alamat client_email pada kunci Google di Secrets).")
            return
        hari_ini = datetime.date.today()
        belum = ts.belum_lapor(data[0], data[1], lapor, hari_ini, ts.tanggal)
        per_nama = {}
        for t in belum:
            for n in t["pemohon"]:
                per_nama.setdefault(n, []).append(t)
        if not per_nama:
            st.caption(f"Tidak ada tiket BPS, TS, atau FNA di {nop} yang menunggu laporan.")
            return
        nama = st.selectbox("Nama Anda", [""] + sorted(per_nama), key=f"tp_nama_{nop}",
                            format_func=lambda n: f"{n} ({len(per_nama.get(n, []))} tiket)" if n else "Pilih nama untuk melihat tiket Anda")
        st.caption("Tiket muncul otomatis dari request dana di SiRapi. Nama yang tidak ada di daftar berarti tidak punya tiket yang menunggu. "
                   "Tiket PM dilaporkan di tempatnya sendiri.")
        if not nama:
            return
        punya = {t["kunci"]: t for t in per_nama[nama]}
        st.dataframe(pd.DataFrame([{"Tiket": t["tiket"], "Site": t["site"], "Tanggal request": t["tanggal"], "Umur (hari)": max(0, (hari_ini - t["tanggal"]).days),
                                    "Request": t["status_request"]} for t in punya.values()]),
                     hide_index=True, use_container_width=True, column_config={"Tanggal request": st.column_config.DateColumn(format="DD/MM/YYYY")})
        kunci_pilih = f"tp_tiket_{nop}_{nama}_{st.session_state.get('tp_ver', 0)}"
        pilih = st.multiselect("Tiket yang dikerjakan pada laporan ini", list(punya), key=kunci_pilih, format_func=lambda k: f"{punya[k]['tiket']} · {punya[k]['site']}",
                               on_change=_isi_form, args=(nop, kunci_pilih, punya, daftar_site, daftar_nama, nama))
        st.session_state["tp_pilihan"] = [punya[k] for k in pilih]
        if pilih and daftar_site and not any(ts.kode_site(s) in punya[pilih[0]]["kode"] for s in daftar_site):
            st.warning(f"Site {punya[pilih[0]]['site']} belum ada di Master Site SiDATA. Minta admin menambahkannya supaya tiket ini bisa ditutup.")


def nomor_terpilih():
    return [t["tiket"] for t in st.session_state.get("tp_pilihan", [])]


def catat(tab, laporan, form):
    """Dipanggil setelah laporan tersimpan: tandai tiket yang dipilih. Tiket dengan site berbeda tidak ditandai."""
    pilih = st.session_state.get("tp_pilihan", [])
    if not pilih:
        return
    cocok, beda = ts.cocokkan_site(pilih, laporan["site_name"])
    if cocok:
        baris = ts.baris_lapor(cocok, laporan["timestamp"], laporan["site_name"], laporan["nop"], laporan["teknisi"], laporan["status"], form)
        nomor = ", ".join(t["tiket"] for t in cocok)
        if not _simpan(tab, baris):
            st.warning(f"Laporan sudah tersimpan, tetapi tiket {nomor} belum tertandai. Tekan **Tandai tiketnya sekarang** di bagian atas form.")
        elif laporan["status"] == ts.BELUM_SELESAI:
            st.info(f"Kemajuan tiket {nomor} tercatat. Tiket masih menunggu laporan akhir.")
        else:
            st.success(f"Tiket {nomor} sudah ditandai selesai dilaporkan.")
    if beda:
        st.warning("Tiket berikut belum ditutup karena site-nya berbeda dengan laporan ini: " + ", ".join(f"{t['tiket']} ({t['site']})" for t in beda) + ".")
    st.session_state["tp_ver"] = st.session_state.get("tp_ver", 0) + 1
