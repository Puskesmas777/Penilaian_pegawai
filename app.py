from io import BytesIO
from datetime import date, datetime
import pandas as pd
import streamlit as st
import gspread
from google.oauth2.service_account import Credentials

st.set_page_config(
    page_title="Sistem Penilaian Harian - BLUD UPTD Puskesmas Wangi-Wangi",
    layout="wide"
)

SPREADSHEET_NAME = "Database_Penilaian_Puskesmas"
PIN_ADMIN = "wangi2026"

INDIKATOR_CONFIG = {
    "Dalam Gedung": {
        "lokasi_label": "Unit / Ruangan / Klaster",
        "indikator": [
            "1. Kedisiplinan Waktu & Apel",
            "2. Kepatuhan Atribut & APD",
            "3. Kualitas & Kecepatan Pelayanan (5S)",
            "4. Ketertiban Administrasi / Rekam Medis",
            "5. Kerja Sama & Inisiatif Tim",
        ],
        "bukti_label": "Catatan / Keterangan Pelayanan Hari Ini",
    },
    "Tugas Lapangan": {
        "lokasi_label": "Lokasi Kegiatan (Desa / Kelurahan / Posyandu)",
        "indikator": [
            "1. Ketepatan Jadwal & Kehadiran di Lokasi",
            "2. Kesiapan Alat, Logistik & Atribut Lapangan",
            "3. Kualitas Pelayanan & Komunikasi Sasaran",
            "4. Capaian Target & Kelengkapan Data/Laporan",
            "5. Koordinasi Lintas Sektor / Kader",
        ],
        "bukti_label": "Link Bukti Foto Geotagging (Google Drive/Photos) & No. Visum SPPD",
    },
}

# ==========================================
# KONEKSI GOOGLE SHEETS
# ==========================================
@st.cache_resource
def get_gspread_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=scopes
    )
    return gspread.authorize(creds)

def get_worksheet(sheet_name: str):
    client = get_gspread_client()
    sh = client.open(SPREADSHEET_NAME)
    return sh.worksheet(sheet_name)

def load_df(sheet_name: str) -> pd.DataFrame:
    ws = get_worksheet(sheet_name)
    records = ws.get_all_records()
    return pd.DataFrame(records)

def kategorikan_skor(total: int) -> str:
    if total >= 18:
        return "Sangat Baik (Teladan)"
    elif total >= 14:
        return "Baik (Memenuhi Standar)"
    elif total >= 10:
        return "Cukup (Perlu Pembinaan Ringan)"
    return "Kurang (Perlu Teguran / Evaluasi)"

def export_excel_rekap(df_log: pd.DataFrame, df_ringkasan: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_ringkasan.to_excel(writer, index=False, sheet_name="Rekap_Per_Pegawai")
        df_log.to_excel(writer, index=False, sheet_name="Log_Harian_Detail")
    return output.getvalue()

st.title("Sistem Penilaian Kinerja Harian Pegawai")
st.caption("BLUD UPTD Puskesmas Wangi-Wangi — Terhubung ke Google Sheets")

menu = st.sidebar.radio(
    "Menu Navigasi:",
    [
        "1. Input Harian Pegawai",
        "2. Admin Kontrol & Koreksi",
        "3. Rekap Bulanan & Ekspor Excel",
        "4. Kelola Data Pegawai (Admin)"
    ]
)

# ==========================================
# MENU 1: INPUT HARIAN PEGAWAI
# ==========================================
if menu == "1. Input Harian Pegawai":
    st.subheader("Form Penilaian Kinerja Harian Pegawai")
    df_peg = load_df("master_pegawai")

    if df_peg.empty:
        st.warning("Data pegawai masih kosong. Silakan tambahkan dulu di menu 4. Kelola Data Pegawai.")
        st.stop()

    df_peg["aktif"] = df_peg["aktif"].astype(str)
    df_peg_aktif = df_peg[df_peg["aktif"] == "1"].sort_values("nama")

    col1, col2, col3 = st.columns(3)
    with col1:
        tgl_input = st.date_input("Tanggal Pelaksanaan", value=date.today())
    with col2:
        nama_pilih = st.selectbox("Nama Pegawai", df_peg_aktif["nama"].tolist())
    with col3:
        jenis_tugas = st.radio("Jenis Tugas Hari Ini", ["Dalam Gedung", "Tugas Lapangan"], horizontal=True)

    info_peg = df_peg_aktif[df_peg_aktif["nama"] == nama_pilih].iloc[0]
    cfg = INDIKATOR_CONFIG[jenis_tugas]

    st.info(f"**NIP/ID:** {info_peg['nip']}  |  **Status:** {info_peg['status_kepegawaian']}  |  **Klaster:** {info_peg['klaster']}")

    lokasi_kegiatan = st.text_input(
        cfg["lokasi_label"],
        value=info_peg["klaster"] if jenis_tugas == "Dalam Gedung" else ""
    )

    st.markdown("**Penilaian Indikator Mandiri (1 = Kurang, 2 = Cukup, 3 = Baik sesuai SOP, 4 = Sangat Baik)**")
    cols_skor = st.columns(5)
    skor_vals = []
    for i, label_ind in enumerate(cfg["indikator"]):
        with cols_skor[i]:
            val = st.selectbox(label_ind, options=[4, 3, 2, 1], index=1, key=f"peg_gs_{i}")
            skor_vals.append(val)

    bukti_catatan = st.text_area(cfg["bukti_label"], height=80)

    if st.button("Kirim Penilaian Harian", type="primary"):
        if not lokasi_kegiatan.strip():
            st.error("Mohon isi Unit/Klaster atau Lokasi Kegiatan terlebih dahulu.")
            st.stop()

        record_id = f"{tgl_input}_{info_peg['nip']}"
        df_log = load_df("log_penilaian")

        if not df_log.empty and record_id in df_log["id"].astype(str).values:
            st.warning(f"{nama_pilih} sudah menginput penilaian pada tanggal {tgl_input}. Hubungi Admin jika perlu koreksi.")
            st.stop()

        total = sum(skor_vals)
        kategori = kategorikan_skor(total)
        waktu_now = datetime.now().strftime("%H:%M:%S")

        row_baru = [
            record_id, str(tgl_input), waktu_now, str(info_peg["nip"]), info_peg["nama"],
            info_peg["status_kepegawaian"], jenis_tugas, lokasi_kegiatan,
            skor_vals[0], skor_vals[1], skor_vals[2], skor_vals[3], skor_vals[4],
            total, kategori, bukti_catatan,
            "Menunggu Verifikasi", total, "-", "-", "-"
        ]

        ws_log = get_worksheet("log_penilaian")
        ws_log.append_row(row_baru)
        st.success(f"Tersimpan di Google Sheets! Total Skor {nama_pilih}: {total} ({kategori}).")

# ==========================================
# MENU 2: ADMIN KONTROL & KOREKSI
# ==========================================
elif menu == "2. Admin Kontrol & Koreksi":
    pin = st.sidebar.text_input("Masukkan PIN Admin", type="password")
    if pin != PIN_ADMIN:
        st.info("Masukkan PIN Admin di sidebar kiri.")
        st.stop()

    st.subheader("Panel Kontrol Harian & Verifikasi Admin")
    tgl_cek = st.date_input("Pilih Tanggal Pemantauan", value=date.today())

    df_peg = load_df("master_pegawai")
    df_log = load_df("log_penilaian")

    if df_peg.empty:
        st.warning("Data master pegawai kosong.")
        st.stop()

    df_peg_aktif = df_peg[df_peg["aktif"].astype(str) == "1"]
    df_log_hari = df_log[df_log["tanggal"].astype(str) == str(tgl_cek)] if not df_log.empty else pd.DataFrame()

    status_rows = []
    for _, peg in df_peg_aktif.iterrows():
        match = df_log_hari[df_log_hari["nip"].astype(str) == str(peg["nip"])] if not df_log_hari.empty else pd.DataFrame()
        if match.empty:
            status_rows.append({
                "Klaster": peg["klaster"],
                "Nama Pegawai": peg["nama"],
                "Status": peg["status_kepegawaian"],
                "Status Penginputan": "BELUM INPUT",
                "Jenis Tugas": "-",
                "Skor Awal": "-",
                "Skor Akhir": "-",
                "Status Verifikasi": "-"
            })
        else:
            m = match.iloc[0]
            status_rows.append({
                "Klaster": peg["klaster"],
                "Nama Pegawai": peg["nama"],
                "Status": peg["status_kepegawaian"],
                "Status Penginputan": f"SUDAH INPUT ({m['waktu_input']})",
                "Jenis Tugas": m["jenis_tugas"],
                "Skor Awal": m["skor_awal_pegawai"],
                "Skor Akhir": m["total_skor"],
                "Status Verifikasi": m["status_verifikasi"]
            })

    df_status = pd.DataFrame(status_rows)
    c1, c2, c3 = st.columns(3)
    c1.metric("Total Pegawai Aktif", len(df_peg_aktif))
    c2.metric("Sudah Menginput", len(df_log_hari))
    c3.metric("Belum Menginput", len(df_peg_aktif) - len(df_log_hari))

    st.dataframe(df_status, use_container_width=True)

    st.divider()
    st.markdown("### Verifikasi & Koreksi Jawaban Pegawai")

    if df_log_hari.empty:
        st.write("Belum ada data penginputan pada tanggal ini.")
    else:
        nama_target = st.selectbox("Pilih Pegawai:", df_log_hari["nama_pegawai"].tolist())
        row_t = df_log_hari[df_log_hari["nama_pegawai"] == nama_target].iloc[0]

        st.write(f"**Jenis Tugas:** {row_t['jenis_tugas']} | **Lokasi/Klaster:** {row_t['lokasi_klaster']}")
        st.write(f"**Bukti / Catatan Pegawai:** {row_t['bukti_catatan']}")

        cfg_k = INDIKATOR_CONFIG[row_t["jenis_tugas"]]
        k_cols = st.columns(5)
        skor_koreksi = []
        for i, label_ind in enumerate(cfg_k["indikator"]):
            with k_cols[i]:
                val_saat_ini = int(row_t[f"s{i+1}"])
                v_new = st.selectbox(
                    label_ind,
                    options=[4, 3, 2, 1],
                    index=[4, 3, 2, 1].index(val_saat_ini),
                    key=f"kor_gs_{row_t['id']}_{i}"
                )
                skor_koreksi.append(v_new)

        nama_verifikator = st.text_input("Nama Admin / Verifikator", value="Admin Klaster 1")
        alasan = st.text_input(
            "Alasan Koreksi (wajib jika skor diubah)",
            value="" if row_t["alasan_koreksi"] == "-" else str(row_t["alasan_koreksi"])
        )

        btn_col1, btn_col2 = st.columns(2)
        with btn_col1:
            if st.button("Setujui Sesuai Input Pegawai", use_container_width=True):
                ws_log = get_worksheet("log_penilaian")
                cell = ws_log.find(str(row_t["id"]))
                ws_log.update(f"Q{cell.row}:U{cell.row}", [[
                    "Terverifikasi (Sesuai)",
                    row_t["skor_awal_pegawai"],
                    "-",
                    nama_verifikator,
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                ]])
                st.success(f"Data {nama_target} terverifikasi.")
                st.rerun()

        with btn_col2:
            if st.button("Simpan Koreksi Nilai Admin", type="primary", use_container_width=True):
                total_baru = sum(skor_koreksi)
                if total_baru != int(row_t["skor_awal_pegawai"]) and not alasan.strip():
                    st.error("Harap isi alasan koreksi karena skor diubah.")
                else:
                    ws_log = get_worksheet("log_penilaian")
                    cell = ws_log.find(str(row_t["id"]))
                    ws_log.update(f"I{cell.row}:U{cell.row}", [[
                        skor_koreksi[0], skor_koreksi[1], skor_koreksi[2], skor_koreksi[3], skor_koreksi[4],
                        total_baru,
                        kategorikan_skor(total_baru),
                        row_t["bukti_catatan"],
                        "Dikoreksi Admin",
                        row_t["skor_awal_pegawai"],
                        alasan.strip() if alasan.strip() else "Penyesuaian verifikasi",
                        nama_verifikator,
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    ]])
                    st.success(f"Skor {nama_target} dikoreksi menjadi {total_baru}.")
                    st.rerun()

# ==========================================
# MENU 3: REKAP BULANAN & EKSPOR EXCEL
# ==========================================
elif menu == "3. Rekap Bulanan & Ekspor Excel":
    st.subheader("Rekapitulasi Kinerja Pegawai & Unduh Laporan Excel")

    col_f1, col_f2 = st.columns(2)
    with col_f1:
        tgl_mulai = st.date_input("Dari Tanggal", value=date.today().replace(day=1))
    with col_f2:
        tgl_akhir = st.date_input("Sampai Tanggal", value=date.today())

    df_log = load_df("log_penilaian")
    if df_log.empty:
        st.info("Belum ada data di Google Sheets.")
    else:
        mask = (df_log["tanggal"].astype(str) >= str(tgl_mulai)) & (df_log["tanggal"].astype(str) <= str(tgl_akhir))
        df_rekap_raw = df_log[mask].copy()

        if df_rekap_raw.empty:
            st.info("Tidak ada data pada rentang tanggal tersebut.")
        else:
            df_rekap_raw["total_skor"] = pd.to_numeric(df_rekap_raw["total_skor"])
            ringkasan = (
                df_rekap_raw.groupby(["nip", "nama_pegawai", "status_kepegawaian"], as_index=False)
                .agg(
                    Total_Hari_Input=("id", "count"),
                    Hari_Dalam_Gedung=("jenis_tugas", lambda x: (x == "Dalam Gedung").sum()),
                    Hari_Tugas_Lapangan=("jenis_tugas", lambda x: (x == "Tugas Lapangan").sum()),
                    Rata_Rata_Skor_Akhir=("total_skor", "mean"),
                    Jumlah_Dikoreksi_Admin=("status_verifikasi", lambda x: (x == "Dikoreksi Admin").sum()),
                )
            )
            ringkasan["Rata_Rata_Skor_Akhir"] = ringkasan["Rata_Rata_Skor_Akhir"].round(2)
            ringkasan["Predikat_Periode"] = ringkasan["Rata_Rata_Skor_Akhir"].apply(lambda r: kategorikan_skor(round(r)))

            st.dataframe(ringkasan, use_container_width=True)

            excel_bytes = export_excel_rekap(df_rekap_raw, ringkasan)
            st.download_button(
                label="Download Rekap Lengkap (.xlsx)",
                data=excel_bytes,
                file_name=f"Rekap_Penilaian_Pegawai_{tgl_mulai}_sd_{tgl_akhir}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )

# ==========================================
# MENU 4: KELOLA DATA PEGAWAI (ADMIN)
# ==========================================
elif menu == "4. Kelola Data Pegawai (Admin)":
    pin = st.sidebar.text_input("Masukkan PIN Admin", type="password")
    if pin != PIN_ADMIN:
        st.info("Masukkan PIN Admin untuk menambah, mengunggah, atau mengedit data pegawai.")
        st.stop()

    st.subheader("Master Data Pegawai BLUD UPTD Puskesmas Wangi-Wangi")

    DAFTAR_KLASTER = [
        "Klaster 1 Manajemen",
        "Klaster 2 Ibu & Anak",
        "Klaster 3 Usia Dewasa & Lansia",
        "Klaster 4 Penanggulangan Penyakit Menular",
        "Lintas Klaster (UGD/Farmasi/Lab)"
    ]
    DAFTAR_STATUS = ["PNS", "PPPK", "Non-ASN", "Dokter Internship"]

    tab_edit, tab_upload, tab_manual = st.tabs([
        "1. Edit / Rotasi Klaster Pegawai",
        "2. Upload Massal (Excel / CSV)",
        "3. Tambah Satuan"
    ])

    # --- TAB 1: EDIT / ROTASI KLASTER PEGAWAI TERSIMPAN ---
    with tab_edit:
        st.markdown("Pilih pegawai yang mengalami perubahan klaster penempatan, status kepegawaian, atau status aktif:")
        df_existing_edit = load_df("master_pegawai")

        if df_existing_edit.empty:
            st.warning("Belum ada data pegawai tersimpan di Google Sheets.")
        else:
            df_existing_edit["nip"] = df_existing_edit["nip"].astype(str).str.strip()
            df_existing_edit["nama"] = df_existing_edit["nama"].astype(str).str.strip()

            opsi_pegawai = [
                f"{row['nama']} (NIP: {row['nip']})"
                for _, row in df_existing_edit.sort_values("nama").iterrows()
            ]
            pilihan_edit = st.selectbox("Pilih Pegawai:", opsi_pegawai)
            nip_terpilih = pilihan_edit.split("(NIP: ")[1].rstrip(")")

            data_peg_edit = df_existing_edit[df_existing_edit["nip"] == nip_terpilih].iloc[0]

            with st.form("form_edit_klaster_pegawai"):
                col_e1, col_e2 = st.columns(2)
                with col_e1:
                    st.text_input("NIP / ID (Tidak dapat diubah)", value=data_peg_edit["nip"], disabled=True)
                    nama_edit = st.text_input("Nama Lengkap & Gelar", value=data_peg_edit["nama"])

                with col_e2:
                    idx_status = (
                        DAFTAR_STATUS.index(data_peg_edit["status_kepegawaian"])
                        if data_peg_edit["status_kepegawaian"] in DAFTAR_STATUS else 0
                    )
                    status_edit = st.selectbox("Status Kepegawaian", DAFTAR_STATUS, index=idx_status)

                    idx_klaster = (
                        DAFTAR_KLASTER.index(data_peg_edit["klaster"])
                        if data_peg_edit["klaster"] in DAFTAR_KLASTER else 0
                    )
                    klaster_edit = st.selectbox("Klaster Penempatan Tugas Baru", DAFTAR_KLASTER, index=idx_klaster)

                aktif_sekarang = str(data_peg_edit["aktif"]) == "1"
                aktif_edit = st.checkbox("Status Pegawai Aktif (Hilangkan centang jika mutasi/pensiun)", value=aktif_sekarang)

                simpan_edit = st.form_submit_button("Simpan Perubahan Data Pegawai", type="primary")
                if simpan_edit:
                    if not nama_edit.strip():
                        st.error("Nama pegawai tidak boleh kosong.")
                    else:
                        ws_peg = get_worksheet("master_pegawai")
                        cell_nip = ws_peg.find(nip_terpilih)
                        if cell_nip:
                            nilai_aktif = 1 if aktif_edit else 0
                            ws_peg.update(
                                f"B{cell_nip.row}:E{cell_nip.row}",
                                [[nama_edit.strip(), status_edit, klaster_edit, nilai_aktif]]
                            )
                            st.success(
                                f"Data **{nama_edit.strip()}** berhasil diperbarui! "
                                f"Penempatan saat ini: **{klaster_edit}**."
                            )
                            st.rerun()
                        else:
                            st.error("Data NIP tidak ditemukan di baris Google Sheets.")

    # --- TAB 2: UPLOAD MASSAL SEKALIGUS ---
    with tab_upload:
        st.markdown("Unggah file **`Template_Upload_Data_Pegawai_Puskesmas.xlsx`** (atau CSV) dengan kolom `nip`, `nama`, `status_kepegawaian`, dan `klaster`.")
        file_pegawai = st.file_uploader("Pilih File Template Pegawai", type=["xlsx", "csv"])

        if file_pegawai is not None:
            try:
                if file_pegawai.name.endswith(".csv"):
                    df_up = pd.read_csv(file_pegawai, dtype={"nip": str})
                else:
                    df_up = pd.read_excel(file_pegawai, sheet_name="Template_Upload_Pegawai", dtype={"nip": str})

                kolom_wajib = {"nip", "nama", "status_kepegawaian", "klaster"}
                if not kolom_wajib.issubset(set(df_up.columns)):
                    st.error("Format kolom tidak sesuai! Pastikan header baris 1 berisi: nip, nama, status_kepegawaian, klaster.")
                else:
                    df_up = df_up.dropna(subset=["nip", "nama"]).copy()
                    df_up["nip"] = df_up["nip"].astype(str).str.strip()
                    df_up["nama"] = df_up["nama"].astype(str).str.strip()
                    df_up["status_kepegawaian"] = df_up["status_kepegawaian"].fillna("Non-ASN").astype(str).str.strip()
                    df_up["klaster"] = df_up["klaster"].fillna("Klaster 1 Manajemen").astype(str).str.strip()

                    st.write(f"**Pratinjau Data Siap Upload ({len(df_up)} Pegawai):**")
                    st.dataframe(df_up, use_container_width=True)

                    if st.button("Proses Upload Semua ke Google Sheets", type="primary"):
                        ws_peg = get_worksheet("master_pegawai")
                        df_existing = load_df("master_pegawai")
                        nip_terdaftar = set(df_existing["nip"].astype(str).str.strip()) if not df_existing.empty else set()

                        baris_baru = []
                        jumlah_dilewati = 0
                        for _, r in df_up.iterrows():
                            if r["nip"] in nip_terdaftar:
                                jumlah_dilewati += 1
                            else:
                                baris_baru.append([r["nip"], r["nama"], r["status_kepegawaian"], r["klaster"], 1])
                                nip_terdaftar.add(r["nip"])

                        if baris_baru:
                            ws_peg.append_rows(baris_baru)
                            st.success(f"Berhasil mengunggah {len(baris_baru)} pegawai baru ke Google Sheets! ({jumlah_dilewati} data dilewati karena NIP sudah terdaftar).")
                            st.rerun()
                        else:
                            st.warning("Semua NIP di file tersebut sudah terdaftar di Google Sheets. Tidak ada data baru yang ditambahkan.")
            except Exception as e:
                st.error(f"Gagal membaca file: {e}")

    # --- TAB 3: INPUT SATUAN ---
    with tab_manual:
        with st.form("form_tambah_pegawai_gs"):
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                nip_baru = st.text_input("NIP / ID Non-ASN")
            with c2:
                nama_baru = st.text_input("Nama Lengkap & Gelar")
            with c3:
                status_baru = st.selectbox("Status", DAFTAR_STATUS)
            with c4:
                klaster_baru = st.selectbox("Klaster / Unit", DAFTAR_KLASTER)
            submitted = st.form_submit_button("Simpan ke Google Sheets")
            if submitted:
                if not nip_baru.strip() or not nama_baru.strip():
                    st.error("NIP/ID dan Nama wajib diisi.")
                else:
                    ws_peg = get_worksheet("master_pegawai")
                    ws_peg.append_row([nip_baru.strip(), nama_baru.strip(), status_baru, klaster_baru, 1])
                    st.success(f"Pegawai {nama_baru} berhasil ditambahkan ke Google Sheets.")
                    st.rerun()

    st.divider()
    st.markdown("### Daftar Pegawai Terdaftar di Google Sheets")
    df_all_peg = load_df("master_pegawai")
    if not df_all_peg.empty:
        st.dataframe(df_all_peg, use_container_width=True)
