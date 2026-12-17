import os
import io
import zipfile
import qrcode
import pandas as pd
import streamlit as st
from datetime import date

FOLDER_FOTO = "foto_aset"
os.makedirs(FOLDER_FOTO, exist_ok=True)

def buat_gambar_qr(teks_data):
    qr = qrcode.QRCode(version=1, box_size=8, border=2)
    qr.add_data(teks_data)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()

def render_modul_pengamanan(load_query_fn, get_conn_fn):
    st.subheader("🏷️ Pengamanan Fisik (QR Visual Aset) & Legalitas BMD")

    tab1, tab2, tab3, tab4 = st.tabs([
        "📸 Foto & QR Visual Aset",
        "🖨️ Cetak Massal Stiker QR",
        "🗺️ Sertifikat Tanah (KIB A)",
        "🚗 STNK Kendaraan (KIB B)"
    ])

    df_aset = load_query_fn("""
        SELECT a.id_aset, u.nama_unit AS opd, a.kode_barang, a.no_register,
               a.nama_spesifikasi, a.tgl_perolehan, a.kondisi, a.nilai_perolehan, a.path_foto
        FROM trx_aset_induk a JOIN ref_unit_organisasi u ON a.id_unit = u.id_unit
    """)

    with tab1:
        if df_aset.empty:
            st.warning("Belum ada data aset.")
        else:
            base_url = st.text_input(
                "🌐 Alamat Web Publik Aplikasi (Streamlit Cloud URL):",
                value="https://streamlit.app",
                help="Ganti dengan tautan .streamlit.app milik Anda setelah proses Deploy selesai agar QR Code bisa dipindai lewat paket data HP mana saja."
            ).rstrip("/")

            df_aset["label"] = "[" + df_aset["opd"] + "] " + df_aset["kode_barang"] + "." + df_aset["no_register"] + " - " + df_aset["nama_spesifikasi"]
            pilihan = st.selectbox("Pilih Barang Milik Daerah:", df_aset["label"])
            row = df_aset[df_aset["label"] == pilihan].to_dict(orient="records")[0]

            c_foto, c_qr = st.columns([1.2, 1])
            with c_foto:
                st.markdown("**1️⃣ Unggah Visual / Foto Fisik Aset**")
                foto_up = st.file_uploader("Pilih foto barang (.jpg / .png)", type=["jpg", "jpeg", "png"], key=f"up_{row['id_aset']}")
                if foto_up is not None:
                    ext = os.path.splitext(foto_up.name)[1]
                    nama_file = os.path.join(FOLDER_FOTO, f"aset_{row['id_aset']}{ext}")
                    with open(nama_file, "wb") as f:
                        f.write(foto_up.getbuffer())
                    conn = get_conn_fn()
                    conn.execute("UPDATE trx_aset_induk SET path_foto = ? WHERE id_aset = ?", (nama_file, row["id_aset"]))
                    conn.commit()
                    conn.close()
                    st.success("✅ Foto aset berhasil disimpan! Tekan F5 untuk memperbarui pratinjau.")

                if row["path_foto"] and os.path.exists(str(row["path_foto"])):
                    st.image(row["path_foto"], caption=f"Visual: {row['nama_spesifikasi']}", width=300)
                else:
                    st.info("Belum ada foto fisik terunggah untuk aset ini.")

            with c_qr:
                st.markdown("**2️⃣ QR Code Publik dengan Visual Aset**")
                url_profil = f"{base_url}/?id_aset={row['id_aset']}"
                img_qr = buat_gambar_qr(url_profil)
                st.image(img_qr, caption="Scan dengan kamera HP (jaringan seluler/Wi-Fi)", width=220)
                st.code(url_profil, language="text")
                st.download_button("📥 Unduh Stiker QR (.PNG)", data=img_qr, file_name=f"QR_Visual_Aset_{row['id_aset']}.png", mime="image/png")

    with tab2:
        st.markdown("Pilih beberapa atau seluruh aset untuk membuat **Lembar Grid Stiker QR** siap cetak sekaligus.")
        if not df_aset.empty:
            base_url_massal = st.text_input("🌐 Alamat Web Publik untuk Cetak Massal:", value="https://streamlit.app", key="url_massal").rstrip("/")
            semua_label = df_aset["label"].tolist()
            pilihan_banyak = st.multiselect("Pilih aset yang akan dicetak stikernya:", semua_label, default=semua_label)

            if pilihan_banyak:
                cols = st.columns(3)
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, "w") as zf:
                    for idx, lbl in enumerate(pilihan_banyak):
                        r = df_aset[df_aset["label"] == lbl].to_dict(orient="records")[0]
                        link = f"{base_url_massal}/?id_aset={r['id_aset']}"
                        qr_bytes = buat_gambar_qr(link)
                        zf.writestr(f"Stiker_QR_{r['id_aset']}_{r['no_register']}.png", qr_bytes)
                        with cols[idx % 3]:
                            st.image(qr_bytes, width=150)
                            st.caption(f"**{r['nama_spesifikasi']}**\nReg: {r['kode_barang']}.{r['no_register']}")

                st.download_button(
                    label=f"📦 Unduh Semua ({len(pilihan_banyak)} Stiker QR) dalam 1 File ZIP",
                    data=zip_buf.getvalue(),
                    file_name="Paket_Stiker_QR_BMD.zip",
                    mime="application/zip"
                )

    with tab3:
        df_tanah = load_query_fn("""
            SELECT u.nama_unit AS OPD, a.nama_spesifikasi AS Nama_Tanah, ka.luas_m2 AS Luas_M2,
                   ka.alamat_lokasi AS Lokasi, ka.status_sertifikat AS Status_Sertifikat,
                   COALESCE(ka.no_sertifikat, '-') AS No_Sertifikat, a.nilai_perolehan AS Nilai
            FROM det_kib_a ka JOIN trx_aset_induk a ON ka.id_aset = a.id_aset JOIN ref_unit_organisasi u ON a.id_unit = u.id_unit
        """)
        st.dataframe(df_tanah, use_container_width=True)

    with tab4:
        df_kend = load_query_fn("""
            SELECT u.nama_unit AS OPD, kb.merk_tipe AS Merk_Tipe, kb.no_polisi AS No_Polisi,
                   kb.no_bpkb AS No_BPKB, kb.tgl_jatuh_tempo_stnk AS Jatuh_Tempo_STNK, kb.pemegang_kendaraan AS Pemegang
            FROM det_kib_b kb JOIN trx_aset_induk a ON kb.id_aset = a.id_aset JOIN ref_unit_organisasi u ON a.id_unit = u.id_unit
        """)
        st.dataframe(df_kend, use_container_width=True)
