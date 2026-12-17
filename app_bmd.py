import os
import sqlite3
import pandas as pd
import streamlit as st
from datetime import datetime
from rekon_engine import to_excel_bytes, render_modul_rekonsiliasi
from modul_pengamanan import render_modul_pengamanan

st.set_page_config(page_title="SIM-BMD Control & Pre-Audit Pemda", page_icon="🏛️", layout="wide")
DB_PATH = "bmd_pemda.db"

def get_connection():
    return sqlite3.connect(DB_PATH)

def load_query(query):
    conn = get_connection()
    df = pd.read_sql_query(query, conn)
    conn.close()
    return df

# ==============================================================================
# MODE KHUSUS KETIKA QR CODE DIPINDAI DARI KAMERA HP (?id_aset=...)
# ==============================================================================
params = st.query_params
if "id_aset" in params:
    id_target = int(params["id_aset"])
    df_detail = load_query(f"""
        SELECT a.*, u.nama_unit AS opd, k.golongan_kib, k.uraian_barang
        FROM trx_aset_induk a
        JOIN ref_unit_organisasi u ON a.id_unit = u.id_unit
        JOIN ref_kode_barang k ON a.kode_barang = k.kode_barang
        WHERE a.id_aset = {id_target}
    """)
    st.title("📱 Kartu Identitas Digital BMD")
    if df_detail.empty:
        st.error("Data aset tidak ditemukan.")
    else:
        item = df_detail.to_dict(orient="records")[0]
        if item["path_foto"] and os.path.exists(str(item["path_foto"])):
            st.image(item["path_foto"], caption=item["nama_spesifikasi"], use_container_width=True)
        else:
            st.info("📷 Foto fisik aset belum diunggah ke sistem.")
        st.subheader(item["nama_spesifikasi"])
        st.write(f"**OPD Pemegang:** {item['opd']}")
        st.write(f"**Kode Barang / Reg:** {item['kode_barang']}.{item['no_register']} ({item['golongan_kib']})")
        st.write(f"**Tanggal Perolehan:** {item['tgl_perolehan']} ({item['asal_usul']})")
        st.write(f"**Kondisi Fisik:** {item['kondisi']} | **Status:** {item['status_aset']}")
        st.write(f"**Nilai Perolehan:** Rp {item['nilai_perolehan']:,.0f}")
        st.write(f"**Nilai Buku Bersih:** Rp {item['nilai_buku']:,.0f}")
    st.stop()

# ==============================================================================
# TAMPILAN UTAMA APLIKASI PEMDA
# ==============================================================================
st.title("🏛️ Sistem Pengendalian & Pre-Audit BMD Tingkat Pemda")
st.caption("Purwarupa Sistem Informasi Pendamping e-BMD/SIPD berbasis Permendagri 108/2016 & Permendagri 7/2024")

menu = st.sidebar.radio(
    "Navigasi Modul:",
    [
        "📊 1. Dasbor Eksekutif Pemda",
        "🚨 2. Deteksi Dini Red Flag BPK",
        "⚖️ 3. Rekonsiliasi Otomatis SIPD vs e-BMD",
        "➕ 4. Input Aset Baru (Simulasi)",
        "🏷️ 5. QR Visual & Legalitas (Sertifikat/STNK)"
    ]
)

if menu == "📊 1. Dasbor Eksekutif Pemda":
    st.subheader("Konsolidasi Nilai Aset Tetap & Aset Lainnya per OPD")
    df_konsol = load_query("SELECT * FROM vw_konsolidasi_opd")
    df_aset = load_query("""
        SELECT a.id_aset, u.nama_unit AS OPD, k.golongan_kib AS KIB, 
               a.kode_barang, a.nama_spesifikasi AS Spesifikasi, 
               a.tgl_perolehan, a.kondisi, a.status_aset,
               a.nilai_perolehan, a.akumulasi_penyusutan, a.nilai_buku
        FROM trx_aset_induk a
        JOIN ref_unit_organisasi u ON a.id_unit = u.id_unit
        JOIN ref_kode_barang k ON a.kode_barang = k.kode_barang
    """)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Item Aset", f"{int(df_konsol['jumlah_item_aset'].sum())} Unit")
    c2.metric("Total Nilai Perolehan", f"Rp {df_konsol['total_nilai_perolehan'].fillna(0).sum():,.0f}")
    c3.metric("Akumulasi Penyusutan", f"Rp {df_konsol['total_akumulasi_penyusutan'].fillna(0).sum():,.0f}")
    c4.metric("Total Nilai Buku Bersih", f"Rp {df_konsol['total_nilai_buku'].fillna(0).sum():,.0f}")

    st.divider()
    left, right = st.columns(2)
    with left:
        st.markdown("**Grafik Nilai Perolehan Aset per OPD**")
        st.bar_chart(df_konsol.set_index("nama_opd")[["total_nilai_perolehan", "total_nilai_buku"]].fillna(0))
    with right:
        st.markdown("**Tabel Rekapitulasi Konsolidasi OPD**")
        st.dataframe(df_konsol, use_container_width=True)
    st.dataframe(df_aset, use_container_width=True)

elif menu == "🚨 2. Deteksi Dini Red Flag BPK":
    st.subheader("Pemindaian Otomatis Anomali Aset (Pre-Audit Check)")
    df_redflag = load_query("SELECT * FROM vw_red_flag_audit")
    if df_redflag.empty:
        st.success("✅ Tidak ditemukan anomali pada data BMD saat ini.")
    else:
        st.error(f"⚠️ Ditemukan {len(df_redflag)} indikasi anomali yang berpotensi menjadi temuan BPK:")
        st.dataframe(df_redflag, use_container_width=True)
        st.download_button("📥 Unduh Kertas Kerja Anomali (.xlsx)", data=to_excel_bytes({"Red_Flag": df_redflag}), file_name="Kertas_Kerja_RedFlag.xlsx")

elif menu == "⚖️ 3. Rekonsiliasi Otomatis SIPD vs e-BMD":
    render_modul_rekonsiliasi(load_query)

elif menu == "➕ 4. Input Aset Baru (Simulasi)":
    st.subheader("Formulir Pencatatan Perolehan BMD Baru")
    df_opd = load_query("SELECT id_unit, nama_unit FROM ref_unit_organisasi")
    df_kode = load_query("SELECT kode_barang, uraian_barang, batas_kapitalisasi FROM ref_kode_barang")
    with st.form("form_aset_baru"):
        opd_pilihan = st.selectbox("Pilih OPD / Unit Kerja", df_opd["nama_unit"])
        kode_pilihan = st.selectbox("Pilih Kode Barang", df_kode["kode_barang"] + " - " + df_kode["uraian_barang"])
        no_reg = st.text_input("Nomor Register", value="0002")
        spesifikasi = st.text_input("Nama / Spesifikasi Barang", placeholder="Contoh: Laptop Lenovo ThinkPad T14")
        tgl_perolehan = st.date_input("Tanggal Perolehan")
        asal_usul = st.selectbox("Asal-Usul Perolehan", ["Pembelian APBD", "Hibah", "Transfer Masuk"])
        kondisi = st.selectbox("Kondisi Barang", ["B", "RR", "RB"])
        nilai = st.number_input("Nilai Perolehan (Rp)", min_value=0, step=100000, value=15000000)
        no_dok = st.text_input("Nomor SP2D / BAST", placeholder="Contoh: SP2D-0210/LS/2026")
        submitted = st.form_submit_button("Simpan ke Database BMD")
        if submitted:
            id_unit_val = int(df_opd[df_opd["nama_unit"] == opd_pilihan]["id_unit"].iloc[0])
            kode_val = kode_pilihan.split(" - ")[0]
            batas_kap = float(df_kode[df_kode["kode_barang"] == kode_val]["batas_kapitalisasi"].iloc[0])
            status_otomatis = "INTRAKOMPTABEL" if nilai >= batas_kap else "EKSTRAKOMPTABEL"
            conn = get_connection()
            conn.execute("""
                INSERT INTO trx_aset_induk (id_unit, kode_barang, no_register, nama_spesifikasi, tgl_perolehan, asal_usul, kondisi, status_aset, nilai_perolehan, akumulasi_penyusutan, nilai_buku, no_dokumen_perolehan)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?)
            """, (id_unit_val, kode_val, no_reg, spesifikasi, str(tgl_perolehan), asal_usul, kondisi, status_otomatis, nilai, nilai, no_dok))
            conn.commit()
            conn.close()
            st.success(f"✅ Aset '{spesifikasi}' berhasil disimpan! Status: **{status_otomatis}**.")

elif menu == "🏷️ 5. QR Visual & Legalitas (Sertifikat/STNK)":
    render_modul_pengamanan(load_query, get_connection)
