import io
import pandas as pd
import streamlit as st
from datetime import datetime

def to_excel_bytes(df_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in df_dict.items():
            df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return output.getvalue()

def baca_excel_cerdas(xl_file, sheet_name):
    """Otomatis melewati baris kop surat kosong/judul di atas tabel ekspor SIPD/e-BMD."""
    df_raw = xl_file.parse(sheet_name, header=None)
    baris_header = 0
    for idx, row in df_raw.iterrows():
        jumlah_terisi = row.notna().sum()
        if jumlah_terisi >= 3:
            baris_header = idx
            break
    df_clean = xl_file.parse(sheet_name, skiprows=baris_header)
    df_clean = df_clean.dropna(how="all")
    return df_clean, baris_header

def render_modul_rekonsiliasi(load_query_fn):
    st.subheader("⚖️ Mesin Rekonsiliasi Otomatis: Realisasi Belanja Modal (SIPD) vs KIB (e-BMD)")
    st.caption("Dilengkapi pembersih otomatis kop surat file ekspor mentah SIPD & e-BMD.")

    with st.expander("📄 Belum punya file uji coba? Unduh Templat Excel Sampel SIPD & e-BMD"):
        sample_sipd = pd.DataFrame({
            "OPD": ["Dinas Kesehatan", "Dinas Kesehatan", "Dinas Pekerjaan Umum", "BKAD"],
            "No_SP2D": ["SP2D-0101/LS/2026", "SP2D-0105/LS/2026", "SP2D-0202/LS/2026", "SP2D-0301/LS/2026"],
            "Uraian_Belanja": ["Pengadaan Alkes Puskesmas", "Belanja Komputer Administrasi", "Peningkatan Jalan Ruas Kota", "Pengadaan Server Aset"],
            "Nilai_SP2D": [450000000, 35000000, 1200000000, 150000000]
        })
        sample_ebmd = pd.DataFrame({
            "OPD": ["Dinas Kesehatan", "Dinas Kesehatan", "Dinas Pekerjaan Umum", "Dinas Pendidikan"],
            "No_Dokumen_SP2D": ["SP2D-0101/LS/2026", "SP2D-0105/LS/2026", "SP2D-0202/LS/2026", "BAST-HIBAH/05/2026"],
            "Nama_Barang_KIB": ["USG 4 Dimensi", "PC All-in-One (4 Unit)", "Jalan Aspal Hotmix", "Tanah Hibah SD Negeri"],
            "Nilai_Perolehan_KIB": [450000000, 32000000, 1200000000, 300000000]
        })
        c1, c2 = st.columns(2)
        c1.download_button("⬇️ Unduh Contoh_Realisasi_SIPD.xlsx", data=to_excel_bytes({"Realisasi_BM_SIPD": sample_sipd}), file_name="Contoh_Realisasi_SIPD.xlsx")
        c2.download_button("⬇️ Unduh Contoh_Penambahan_eBMD.xlsx", data=to_excel_bytes({"Penambahan_KIB_eBMD": sample_ebmd}), file_name="Contoh_Penambahan_eBMD.xlsx")

    st.divider()
    col_up1, col_up2 = st.columns(2)
    with col_up1:
        file_sipd = st.file_uploader("1️⃣ Unggah Excel Belanja Modal (SIPD)", type=["xlsx", "xls"], key="sipd")
    with col_up2:
        file_ebmd = st.file_uploader("2️⃣ Unggah Excel Penambahan KIB (e-BMD)", type=["xlsx", "xls"], key="ebmd")

    if file_sipd is not None and file_ebmd is not None:
        try:
            xl_sipd = pd.ExcelFile(file_sipd)
            xl_ebmd = pd.ExcelFile(file_ebmd)

            c_sh1, c_sh2 = st.columns(2)
            sheet_sipd = c_sh1.selectbox("Pilih Sheet File SIPD", xl_sipd.sheet_names)
            sheet_ebmd = c_sh2.selectbox("Pilih Sheet File e-BMD", xl_ebmd.sheet_names)

            df_sipd_raw, skip_s = baca_excel_cerdas(xl_sipd, sheet_sipd)
            df_ebmd_raw, skip_e = baca_excel_cerdas(xl_ebmd, sheet_ebmd)
            st.info(f"ℹ️ Pembersih Otomatis: Melewati {skip_s} baris kop pada file SIPD dan {skip_e} baris kop pada file e-BMD.")

            m1, m2 = st.columns(2)
            with m1:
                st.markdown("**Kolom File SIPD**")
                col_key_sipd = st.selectbox("Kunci SIPD (No. SP2D/Kontrak)", df_sipd_raw.columns, index=min(1, len(df_sipd_raw.columns)-1))
                col_opd_sipd = st.selectbox("Kolom OPD (SIPD)", df_sipd_raw.columns, index=0)
                col_ket_sipd = st.selectbox("Kolom Uraian (SIPD)", df_sipd_raw.columns, index=min(2, len(df_sipd_raw.columns)-1))
                col_val_sipd = st.selectbox("Kolom Nilai Rp (SIPD)", df_sipd_raw.columns, index=len(df_sipd_raw.columns)-1)

            with m2:
                st.markdown("**Kolom File e-BMD**")
                col_key_ebmd = st.selectbox("Kunci e-BMD (No. SP2D/Dokumen)", df_ebmd_raw.columns, index=min(1, len(df_ebmd_raw.columns)-1))
                col_opd_ebmd = st.selectbox("Kolom OPD (e-BMD)", df_ebmd_raw.columns, index=0)
                col_ket_ebmd = st.selectbox("Kolom Barang (e-BMD)", df_ebmd_raw.columns, index=min(2, len(df_ebmd_raw.columns)-1))
                col_val_ebmd = st.selectbox("Kolom Nilai Rp (e-BMD)", df_ebmd_raw.columns, index=len(df_ebmd_raw.columns)-1)

            if st.button("🚀 Jalankan Rekonsiliasi Otomatis", type="primary"):
                s_clean = df_sipd_raw.copy()
                s_clean["KEY_JOIN"] = s_clean[col_key_sipd].astype(str).str.strip().str.upper()
                s_clean["VAL_SIPD"] = pd.to_numeric(s_clean[col_val_sipd], errors="coerce").fillna(0)

                e_clean = df_ebmd_raw.copy()
                e_clean["KEY_JOIN"] = e_clean[col_key_ebmd].astype(str).str.strip().str.upper()
                e_clean["VAL_EBMD"] = pd.to_numeric(e_clean[col_val_ebmd], errors="coerce").fillna(0)

                grp_sipd = s_clean.groupby("KEY_JOIN", as_index=False).agg(
                    OPD_SIPD=(col_opd_sipd, "first"),
                    Uraian_SIPD=(col_ket_sipd, lambda x: " | ".join(x.astype(str).unique())),
                    Total_Belanja_Modal_SIPD=("VAL_SIPD", "sum")
                )
                grp_ebmd = e_clean.groupby("KEY_JOIN", as_index=False).agg(
                    OPD_eBMD=(col_opd_ebmd, "first"),
                    Uraian_KIB_eBMD=(col_ket_ebmd, lambda x: " | ".join(x.astype(str).unique())),
                    Jumlah_Item_KIB=("VAL_EBMD", "count"),
                    Total_Kapitalisasi_eBMD=("VAL_EBMD", "sum")
                )

                df_hasil = pd.merge(grp_sipd, grp_ebmd, on="KEY_JOIN", how="outer")
                df_hasil["Total_Belanja_Modal_SIPD"] = df_hasil["Total_Belanja_Modal_SIPD"].fillna(0)
                df_hasil["Total_Kapitalisasi_eBMD"] = df_hasil["Total_Kapitalisasi_eBMD"].fillna(0)
                df_hasil["Jumlah_Item_KIB"] = df_hasil["Jumlah_Item_KIB"].fillna(0).astype(int)
                df_hasil["Selisih_Rp"] = df_hasil["Total_Belanja_Modal_SIPD"] - df_hasil["Total_Kapitalisasi_eBMD"]

                def cek_status(r):
                    if r["Total_Belanja_Modal_SIPD"] > 0 and r["Total_Kapitalisasi_eBMD"] == 0:
                        return "BELUM MASUK KIB (POTENSI TEMUAN)"
                    if r["Total_Belanja_Modal_SIPD"] == 0 and r["Total_Kapitalisasi_eBMD"] > 0:
                        return "NON-SP2D BM (HIBAH / REKLAS)"
                    if abs(r["Selisih_Rp"]) < 1:
                        return "COCOK (MATCH)"
                    return "SELISIH NILAI (CEK EKSTRAKOMPTABEL)"

                df_hasil["Status_Rekonsiliasi"] = df_hasil.apply(cek_status, axis=1)
                df_hasil.rename(columns={"KEY_JOIN": "Nomor_SP2D_atau_Dokumen"}, inplace=True)

                r1, r2, r3 = st.columns(3)
                r1.metric("Total Belanja Modal (SIPD)", f"Rp {df_hasil['Total_Belanja_Modal_SIPD'].sum():,.0f}")
                r2.metric("Total Tercatat di KIB (e-BMD)", f"Rp {df_hasil['Total_Kapitalisasi_eBMD'].sum():,.0f}")
                r3.metric("Selisih Neto", f"Rp {df_hasil['Selisih_Rp'].sum():,.0f}")

                st.dataframe(df_hasil, use_container_width=True)

                df_selisih = df_hasil[df_hasil["Status_Rekonsiliasi"] != "COCOK (MATCH)"]
                st.download_button(
                    label="📥 Unduh Kertas Kerja Rekonsiliasi Lengkap (.xlsx)",
                    data=to_excel_bytes({"Semua_Hasil": df_hasil, "Selisih_Atensi": df_selisih}),
                    file_name=f"Kertas_Kerja_Rekon_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
                )
        except Exception as e:
            st.error(f"Kesalahan membaca Excel: {e}")
