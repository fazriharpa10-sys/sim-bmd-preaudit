import pandas as pd, streamlit as st
from datetime import datetime
from sipd_parser import to_excel_bytes, bersihkan_angka, parse_tanggal_indo, baca_excel_cerdas, ekstrak_paket, buat_excel_kertas_kerja_alor

def render_modul_rekonsiliasi(load_query_fn):
    st.subheader("⚖️ Generator Otomatis Kertas Kerja KIB (KIB A–F) & Rekonsiliasi SIPD")
    t1, t2 = st.tabs(["📑 1. Buat Otomatis Kertas Kerja KIB A–F (Format Buku Besar)", "🔄 2. Rekonsiliasi SIPD vs Kertas Kerja KIB"])

    with t1:
        f_bb = st.file_uploader("📂 Unggah File Excel Buku Besar SIPD", type=["xlsx", "xls"], key="bb")
        if f_bb:
            try:
                xl = pd.ExcelFile(f_bb)
                sh = st.selectbox("Pilih Sheet:", xl.sheet_names)
                df, _ = baca_excel_cerdas(xl, sh)
                cols = list(df.columns)
                idx = lambda keys, d: next((i for i, c in enumerate(cols) if any(k in str(c).upper() for k in keys)), min(d, len(cols)-1))

                # Prioritaskan kolom yang bernama KETERANGAN terlebih dahulu
                idx_ket = idx(["KETERANGAN"], -1)
                if idx_ket == -1:
                    teks_cols = [i for i, c in enumerate(cols) if df[c].dtype == object]
                    idx_ket = max(teks_cols, key=lambda i: df[cols[i]].astype(str).str.len().mean()) if teks_cols else idx(["URAIAN"], 1)

                c1, c2, c3, c4 = st.columns(4)
                c_tgl = c1.selectbox("Kolom Tanggal", cols, index=idx(["TANGGAL", "TGL"], 0))
                c_ur = c2.selectbox("Kolom Uraian Rekening (5.2.xx)", cols, index=idx(["URAIAN"], 1))
                c_skpd = c3.selectbox("Kolom SKPD", cols, index=idx(["SKPD", "OPD"], 4))
                c_ket = c4.selectbox("Kolom Keterangan Transaksi (Nama CV)", cols, index=idx_ket)

                c5, c6 = st.columns(2)
                c_deb = c5.selectbox("Kolom Debit (Nilai SP2D)", cols, index=idx(["DEBIT"], 5))
                c_kred = c6.selectbox("Kolom Kredit (Pengurang)", ["(Tidak Ada)"] + cols, index=idx(["KREDIT"], 6) + 1)

                st.caption(f"🔍 Pratinjau kolom **{c_ket}**: `{str(df[c_ket].dropna().iloc[0])[:130]}...`")

                if st.button("📑 Susun Otomatis Kertas Kerja KIB A–F", type="primary"):
                    p = df[df[c_ket].notna() & df[c_skpd].notna()].copy()
                    p["NETO"] = p[c_deb].apply(bersihkan_angka) - (p[c_kred].apply(bersihkan_angka) if c_kred != "(Tidak Ada)" else 0.0)
                    p["TGL"] = p[c_tgl].astype(str).str.strip()
                    p["TGL_SORT"] = p[c_tgl].apply(parse_tanggal_indo)
                    p["URAIAN_REK"] = p[c_ur].astype(str).str.strip()
                    p["SKPD"] = p[c_skpd].astype(str).str.strip()
                    p["KET_ASLI"] = p[c_ket].astype(str).str.strip()

                    p[["Penyedia_CV", "Paket_Asli", "KUNCI", "Sub_SKPD", "Sumber", "Jenis_Ket", "Progres", "KIB", "Kode_Rek", "Nama_Rek"]] = p.apply(
                        lambda r: ekstrak_paket(r["KET_ASLI"], r["URAIAN_REK"]), axis=1
                    )

                    map_cv = p[p["Penyedia_CV"] != "SWAKELOLA / INTERNAL OPD"].groupby(["SKPD", "KUNCI"])["Penyedia_CV"].first().to_dict()
                    p["Penyedia_CV"] = p.apply(lambda r: map_cv.get((r["SKPD"], r["KUNCI"]), r["Penyedia_CV"]) if r["Penyedia_CV"] == "SWAKELOLA / INTERNAL OPD" else r["Penyedia_CV"], axis=1)
                    p = p.sort_values(by=["TGL_SORT", "SKPD"])

                    m1, m2, m3 = st.columns(3)
                    m1.metric("Total Baris Diproses", f"{len(p)} Baris")
                    m2.metric("Total Nilai SILPA", f"Rp {p[p['Sumber'] == 'SILPA']['NETO'].sum():,.0f}")
                    m3.metric("Total Nilai BM BARU", f"Rp {p[p['Sumber'] == 'BM BARU']['NETO'].sum():,.0f}")

                    st.dataframe(p[["KIB", "TGL", "SKPD", "Sub_SKPD", "Penyedia_CV", "Sumber", "Jenis_Ket", "Progres", "NETO", "KET_ASLI"]], use_container_width=True)
                    excel_kk = buat_excel_kertas_kerja_alor(p)
                    st.download_button(
                        label="📥 Unduh Kertas Kerja Excel 6 Sheet (KIB A – KIB F) (.xlsx)",
                        data=excel_kk,
                        file_name=f"KK_Belanja_Modal_KIB_AF_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
            except Exception as e:
                st.error(f"Gagal memproses file: {e}")

    with t2:
        st.markdown("Bandingkan hasil olahan SIPD dengan **Kertas Kerja KIB Akuntansi / Bidang Aset**.")
        up1 = st.file_uploader("1️⃣ Unggah Excel Rekap SIPD", type=["xlsx", "xls"], key="rk1")
        up2 = st.file_uploader("2️⃣ Unggah Kertas Kerja KIB Excel", type=["xlsx", "xls"], key="rk2")
        if up1 and up2:
            xl1, xl2 = pd.ExcelFile(up1), pd.ExcelFile(up2)
            df1, _ = baca_excel_cerdas(xl1, st.selectbox("Sheet SIPD", xl1.sheet_names))
            df2, _ = baca_excel_cerdas(xl2, st.selectbox("Sheet KIB", xl2.sheet_names))
            ca, cb = st.columns(2)
            k1 = ca.selectbox("Kunci SIPD", df1.columns)
            v1 = ca.selectbox("Nilai Rp SIPD", df1.columns, index=len(df1.columns)-1)
            k2 = cb.selectbox("Kunci KIB", df2.columns)
            v2 = cb.selectbox("Nilai Rp KIB", df2.columns, index=len(df2.columns)-1)
            if st.button("⚖️ Jalankan Rekonsiliasi", type="primary"):
                g1 = df1.assign(K=df1[k1].astype(str).str.strip().str.upper(), V1=df1[v1].apply(bersihkan_angka)).groupby("K", as_index=False)["V1"].sum()
                g2 = df2.assign(K=df2[k2].astype(str).str.strip().str.upper(), V2=df2[v2].apply(bersihkan_angka)).groupby("K", as_index=False)["V2"].sum()
                m = pd.merge(g1, g2, on="K", how="outer").fillna(0)
                m["SELISIH_RP"] = m["V1"] - m["V2"]
                st.dataframe(m, use_container_width=True)
                st.download_button("📥 Unduh Hasil Rekonsiliasi (.xlsx)", data=to_excel_bytes({"Rekon": m}), file_name="Hasil_Rekon_SIPD_KIB.xlsx")
