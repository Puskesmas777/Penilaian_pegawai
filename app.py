import os
import sqlite3
from io import BytesIO
from datetime import date, datetime
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Sistem Penilaian Harian - BLUD UPTD Puskesmas Wangi-Wangi",
    layout="wide"
)

DB_PATH = "penilaian_puskesmas.db"
UPLOAD_DIR = "bukti_lapangan"
os.makedirs(UPLOAD_DIR, exist_ok=True)

PIN_ADMIN = "wangi2026"  # Ubah PIN sesuai kebutuhan instansi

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
        "bukti_label": "Keterangan Kegiatan / Nomor Visum SPPD",
    },
}

# ==========================================
# INISIALISASI & FUNGSI DATABASE SQLITE
# ==========================================
def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)

def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS master_pegawai (
            nip TEXT PRIMARY KEY,
            nama TEXT NOT NULL,
            status_kepegawaian TEXT NOT NULL,
            klaster TEXT NOT NULL,
            aktif INTEGER DEFAULT 1
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS log_penilaian (
            id TEXT PRIMARY KEY,
            tanggal TEXT NOT NULL,
            waktu_input TEXT NOT NULL,
            nip TEXT NOT NULL,
            nama_pegawai TEXT NOT NULL,
            status_kepegawaian TEXT NOT NULL,
            jenis_tugas TEXT NOT NULL,
            lokasi_klaster TEXT NOT NULL,
            s1 INTEGER NOT NULL,
            s2 INTEGER NOT NULL,
            s3 INTEGER NOT NULL,
            s4 INTEGER NOT NULL,
            s5 INTEGER NOT NULL,
            total_skor INTEGER NOT NULL,
            kategori TEXT NOT NULL,
            bukti_catatan TEXT,
            file_bukti TEXT,
            status_verifikasi TEXT NOT NULL,
            skor_awal_pegawai INTEGER NOT NULL,
            alasan_koreksi TEXT,
            admin_pengoreksi TEXT,
            waktu_koreksi TEXT
        )
    """)

    # Isi data awal contoh jika tabel pegawai masih kosong
    cur.execute("SELECT COUNT(*) FROM master_pegawai")
    if cur.fetchone()[0] == 0:
        sample_pegawai = [
            ("198801012015031001", "Contoh Pegawai 1", "PNS", "Klaster 1 Manajemen", 1),
            ("199205122020122003", "Contoh Pegawai 2", "PPPK", "Klaster 2 Ibu & Anak", 1),
            ("NONASN-001", "Contoh Pegawai 3", "Non-ASN", "Klaster 3 Usia Dewasa & Lansia", 1),
            ("NONASN-002", "Contoh Pegawai 4", "Non-ASN", "Klaster 4 Penanggulangan Penyakit Menular", 1),
        ]
        cur.executemany(
            "INSERT INTO master_pegawai (nip, nama, status_kepegawaian, klaster, aktif) VALUES (?, ?, ?, ?, ?)",
            sample_pegawai
        )

    conn.commit()
    conn.close()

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

init_db()

# ==========================================
# HEADER UTAMA
# ==========================================
st.title("Sistem Penilaian Kinerja Harian Pegawai")
st.caption("BLUD UPTD Puskesmas Wangi-Wangi — Integrasi Dalam Gedung & Tugas Lapangan")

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

    conn = get_conn()
    df_peg = pd.read_sql_query("SELECT * FROM master_pegawai WHERE aktif = 1 ORDER BY nama ASC", conn)
    conn.close()

    if df_peg.empty:
        st.warning("Data pegawai belum tersedia. Silakan tambahkan melalui menu Kelola Data Pegawai.")
        st.stop()

    col1, col2, col3 = st.columns(3)
    with col1:
        tgl_input = st.date_input("Tanggal Pelaksanaan", value=date.today())
    with col2:
        nama_pilih = st.selectbox("Nama Pegawai", df_peg["nama"].tolist())
    with col3:
        jenis_tugas = st.radio("Jenis Tugas Hari Ini", ["Dalam Gedung", "Tugas Lapangan"], horizontal=True)

    info_peg = df_peg[df_peg["nama"] == nama_pilih].iloc[0]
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
            val = st.selectbox(label_ind, options=[4, 3, 2, 1], index=1, key=f"peg_skor_{i}")
            skor_vals.append(val)

    bukti_catatan = st.text_area(cfg["bukti_label"], height=75)

    uploaded_file = None
    if jenis_tugas == "Tugas Lapangan":
        uploaded_file = st.file_uploader(
            "Unggah Foto Bukti Geotagging / Scan Visum SPPD (JPG/PNG/PDF)",
            type=["jpg", "jpeg", "png", "pdf"]
        )

    if st.button("Kirim Penilaian Harian", type="primary"):
        if not lokasi_kegiatan.strip():
            st.error("Mohon isi Unit/Klaster atau Lokasi Kegiatan terlebih dahulu.")
            st.stop()

        record_id = f"{tgl_input}_{info_peg['nip']}"
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT id FROM log_penilaian WHERE id = ?", (record_id,))
        if cur.fetchone():
            conn.close()
            st.warning(f"{nama_pilih} sudah melakukan penginputan pada tanggal {tgl_input}. Jika ada kesalahan, silakan hubungi Admin.")
            st.stop()

        saved_filepath = "-"
        if uploaded_file is not None:
            ext = os.path.splitext(uploaded_file.name)[1]
            safe_name = f"{tgl_input}_{info_peg['nip']}{ext}"
            saved_filepath = os.path.join(UPLOAD_DIR, safe_name)
            with open(saved_filepath, "wb") as f:
                f.write(uploaded_file.getbuffer())

        total = sum(skor_vals)
        kategori = kategorikan_skor(total)
        waktu_now = datetime.now().strftime("%H:%M:%S")

        cur.execute("""
            INSERT INTO log_penilaian (
                id, tanggal, waktu_input, nip, nama_pegawai, status_kepegawaian,
                jenis_tugas, lokasi_klaster, s1, s2, s3, s4, s5,
                total_skor, kategori, bukti_catatan, file_bukti,
                status_verifikasi, skor_awal_pegawai, alasan_koreksi, admin_pengoreksi, waktu_koreksi
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            record_id, str(tgl_input), waktu_now, info_peg["nip"], info_peg["nama"],
            info_peg["status_kepegawaian"], jenis_tugas, lokasi_kegiatan,
            skor_vals[0], skor_vals[1], skor_vals[2], skor_vals[3], skor_vals[4],
            total, kategori, bukti_catatan, saved_filepath,
            "Menunggu Verifikasi", total, "-", "-", "-"
        ))
        conn.commit()
        conn.close()

        st.success(f"Berhasil! Penilaian harian {nama_pilih} telah tersimpan (Total Skor: {total} — {kategori}).")

# ==========================================
# MENU 2: ADMIN KONTROL & KOREKSI
# ==========================================
elif menu == "2. Admin Kontrol & Koreksi":
    pin = st.sidebar.text_input("Masukkan PIN Admin", type="password")
    if pin != PIN_ADMIN:
        st.info("Masukkan PIN Admin di sidebar kiri untuk memantau status penginputan dan mengoreksi penilaian.")
        st.stop()

    st.subheader("Panel Kontrol Harian & Verifikasi Admin")
    tgl_cek = st.date_input("Pilih Tanggal Pemantauan", value=date.today())

    conn = get_conn()
    df_peg = pd.read_sql_query("SELECT * FROM master_pegawai WHERE aktif = 1 ORDER BY klaster, nama", conn)
    df_log_hari = pd.read_sql_query("SELECT * FROM log_penilaian WHERE tanggal = ?", conn, params=(str(tgl_cek),))
    conn.close()

    # Ringkasan Kepatuhan
    status_rows = []
    for _, peg in df_peg.iterrows():
        match = df_log_hari[df_log_hari["nip"] == peg["nip"]]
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
    c1.metric("Total Pegawai Aktif", len(df_peg))
    c2.metric("Sudah Menginput", len(df_log_hari))
    c3.metric("Belum Menginput", len(df_peg) - len(df_log_hari))

    filter_status = st.radio("Filter Tampilan Daftar:", ["Semua Pegawai", "Belum Input Saja", "Sudah Input Saja"], horizontal=True)
    if filter_status == "Belum Input Saja":
        st.dataframe(df_status[df_status["Status Penginputan"] == "BELUM INPUT"], use_container_width=True)
    elif filter_status == "Sudah Input Saja":
        st.dataframe(df_status[df_status["Status Penginputan"] != "BELUM INPUT"], use_container_width=True)
    else:
        st.dataframe(df_status, use_container_width=True)

    st.divider()
    st.markdown("### Verifikasi & Koreksi Jawaban Pegawai")

    if df_log_hari.empty:
        st.write("Belum ada data penginputan pada tanggal ini.")
    else:
        nama_target = st.selectbox("Pilih Pegawai untuk Diverifikasi / Dikoreksi:", df_log_hari["nama_pegawai"].tolist())
        row_t = df_log_hari[df_log_hari["nama_pegawai"] == nama_target].iloc[0]

        col_info1, col_info2 = st.columns(2)
        with col_info1:
            st.write(f"**Jenis Tugas:** {row_t['jenis_tugas']}")
            st.write(f"**Lokasi / Klaster:** {row_t['lokasi_klaster']}")
            st.write(f"**Catatan Pegawai:** {row_t['bukti_catatan']}")
        with col_info2:
            st.write(f"**Skor Awal Pegawai:** {row_t['skor_awal_pegawai']} | **Skor Saat Ini:** {row_t['total_skor']}")
            st.write(f"**Status Verifikasi:** {row_t['status_verifikasi']}")
            if row_t["file_bukti"] != "-" and os.path.exists(row_t["file_bukti"]):
                if row_t["file_bukti"].lower().endswith((".jpg", ".jpeg", ".png")):
                    st.image(row_t["file_bukti"], caption="Bukti Foto Lapangan", width=260)
                else:
                    with open(row_t["file_bukti"], "rb") as f_pdf:
                        st.download_button("Unduh File Bukti (PDF)", f_pdf, file_name=os.path.basename(row_t["file_bukti"]))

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
                    key=f"kor_{row_t['id']}_{i}"
                )
                skor_koreksi.append(v_new)

        nama_verifikator = st.text_input("Nama Admin / Koordinator Verifikator", value="Admin Klaster 1")
        alasan = st.text_input(
            "Alasan Koreksi (wajib diisi apabila admin mengubah skor pegawai)",
            value="" if row_t["alasan_koreksi"] == "-" else row_t["alasan_koreksi"]
        )

        btn_col1, btn_col2 = st.columns(2)
        with btn_col1:
            if st.button("Setujui Sesuai Input Pegawai", use_container_width=True):
                conn = get_conn()
                cur = conn.cursor()
                cur.execute("""
                    UPDATE log_penilaian
                    SET status_verifikasi = ?, admin_pengoreksi = ?, waktu_koreksi = ?
                    WHERE id = ?
                """, ("Terverifikasi (Sesuai)", nama_verifikator, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), row_t["id"]))
                conn.commit()
                conn.close()
                st.success(f"Data {nama_target} telah diverifikasi.")
                st.rerun()

        with btn_col2:
            if st.button("Simpan Koreksi Nilai Admin", type="primary", use_container_width=True):
                total_baru = sum(skor_koreksi)
                if total_baru != int(row_t["skor_awal_pegawai"]) and not alasan.strip():
                    st.error("Harap isi alasan koreksi karena nilai diubah dari input awal pegawai.")
                else:
                    conn = get_conn()
                    cur = conn.cursor()
                    cur.execute("""
                        UPDATE log_penilaian
                        SET s1 = ?, s2 = ?, s3 = ?, s4 = ?, s5 = ?,
                            total_skor = ?, kategori = ?, status_verifikasi = ?,
                            alasan_koreksi = ?, admin_pengoreksi = ?, waktu_koreksi = ?
                        WHERE id = ?
                    """, (
                        skor_koreksi[0], skor_koreksi[1], skor_koreksi[2], skor_koreksi[3], skor_koreksi[4],
                        total_baru, kategorikan_skor(total_baru), "Dikoreksi Admin",
                        alasan.strip() if alasan.strip() else "Penyesuaian verifikasi",
                        nama_verifikator, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        row_t["id"]
                    ))
                    conn.commit()
                    conn.close()
                    st.success(f"Skor {nama_target} berhasil dikoreksi menjadi {total_baru}.")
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

    conn = get_conn()
    df_rekap_raw = pd.read_sql_query(
        "SELECT * FROM log_penilaian WHERE tanggal BETWEEN ? AND ? ORDER BY tanggal DESC, nama_pegawai ASC",
        conn,
        params=(str(tgl_mulai), str(tgl_akhir))
    )
    conn.close()

    if df_rekap_raw.empty:
        st.info("Belum ada data penilaian pada rentang tanggal tersebut.")
    else:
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

        st.markdown("### Ringkasan Per Pegawai")
        st.dataframe(ringkasan, use_container_width=True)

        excel_bytes = export_excel_rekap(df_rekap_raw, ringkasan)
        st.download_button(
            label="Download Rekap Lengkap (.xlsx)",
            data=excel_bytes,
            file_name=f"Rekap_Penilaian_Pegawai_{tgl_mulai}_sd_{tgl_akhir}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

        with st.expander("Lihat Log Harian Detail & Riwayat Koreksi Admin"):
            st.dataframe(df_rekap_raw, use_container_width=True)

# ==========================================
# MENU 4: KELOLA DATA PEGAWAI (ADMIN)
# ==========================================
elif menu == "4. Kelola Data Pegawai (Admin)":
    pin = st.sidebar.text_input("Masukkan PIN Admin", type="password")
    if pin != PIN_ADMIN:
        st.info("Masukkan PIN Admin untuk menambah atau menonaktifkan data pegawai.")
        st.stop()

    st.subheader("Master Data Pegawai BLUD UPTD Puskesmas Wangi-Wangi")

    with st.form("form_tambah_pegawai"):
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            nip_baru = st.text_input("NIP / ID Non-ASN")
        with c2:
            nama_baru = st.text_input("Nama Lengkap & Gelar")
        with c3:
            status_baru = st.selectbox("Status", ["PNS", "PPPK", "Non-ASN", "Dokter Internship"])
        with c4:
            klaster_baru = st.selectbox("Klaster / Unit", [
                "Klaster 1 Manajemen",
                "Klaster 2 Ibu & Anak",
                "Klaster 3 Usia Dewasa & Lansia",
                "Klaster 4 Penanggulangan Penyakit Menular",
                "Lintas Klaster (UGD/Farmasi/Lab)"
            ])
        submitted = st.form_submit_button("Simpan Pegawai Baru")
        if submitted:
            if not nip_baru.strip() or not nama_baru.strip():
                st.error("NIP/ID dan Nama wajib diisi.")
            else:
                conn = get_conn()
                cur = conn.cursor()
                cur.execute("""
                    INSERT OR REPLACE INTO master_pegawai (nip, nama, status_kepegawaian, klaster, aktif)
                    VALUES (?, ?, ?, ?, 1)
                """, (nip_baru.strip(), nama_baru.strip(), status_baru, klaster_baru))
                conn.commit()
                conn.close()
                st.success(f"Pegawai {nama_baru} berhasil disimpan.")
                st.rerun()

    conn = get_conn()
    df_all_peg = pd.read_sql_query("SELECT nip, nama, status_kepegawaian, klaster, aktif FROM master_pegawai ORDER BY klaster, nama", conn)
    conn.close()
    st.dataframe(df_all_peg, use_container_width=True)
