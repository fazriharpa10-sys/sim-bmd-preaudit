import re, io, pandas as pd
from excel_builder import buat_excel_kertas_kerja_alor

def to_excel_bytes(df_dict):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        for k, df in df_dict.items():
            df.to_excel(w, index=False, sheet_name=k[:31])
    return out.getvalue()

def bersihkan_angka(val):
    if pd.isna(val): return 0.0
    if isinstance(val, (int, float)): return float(val)
    s = str(val).strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "." in s and len(s.split(".")[-1]) == 3:
        s = s.replace(".", "")
    elif "," in s:
        s = s.replace(",", ".") if len(s.split(",")[-1]) <= 2 else s.replace(",", "")
    s = re.sub(r"[^0-9.\-]", "", s)
    return float(s) if s else 0.0

def parse_tanggal_indo(val):
    s = str(val).strip()
    b_map = {"JANUARI":"01","FEBRUARI":"02","MARET":"03","APRIL":"04","MEI":"05","JUNI":"06","JULI":"07","AGUSTUS":"08","SEPTEMBER":"09","OKTOBER":"10","NOVEMBER":"11","DESEMBER":"12"}
    u = s.upper()
    for nb, num in b_map.items():
        if nb in u:
            u = u.replace(nb, num)
            break
    dt = pd.to_datetime(u, dayfirst=True, errors="coerce")
    return dt if pd.notna(dt) else pd.Timestamp.max

def baca_excel_cerdas(xl, sh):
    raw = xl.parse(sh, header=None)
    hdr = 0
    for i, r in raw.iterrows():
        t = " ".join([str(x).upper() for x in r.dropna()])
        if "TANGGAL" in t and ("URAIAN" in t or "KETERANGAN" in t):
            hdr = i
            break
    return xl.parse(sh, skiprows=hdr).dropna(how="all"), hdr

def normalisasi_cv(cv_raw):
    if not cv_raw or "SWAKELOLA" in str(cv_raw).upper():
        return "SWAKELOLA / INTERNAL OPD"
    c = str(cv_raw).upper().strip(" .,-:;")
    c = re.sub(r"\b(CV|PT|UD|FA|KOPERASI|TOKO)\s*\.?\s*", r"\1. ", c)
    return re.sub(r"\s+", " ", c).strip()

def deteksi_kib_dan_rek(teks_uraian, teks_ket):
    rek = str(teks_uraian).upper()
    gabung = f"{rek} {str(teks_ket).upper()}"

    # PRIORITAS 1: Cek Kode Rekening Belanja Modal (5.2.01 s.d. 5.2.06) secara tegas
    if re.search(r"\b5\.2\.01\b", rek):
        return "KIB A", "5.2.01", "Belanja Modal Tanah"
    if re.search(r"\b5\.2\.02\b", rek):
        return "KIB B", "5.2.02", "Belanja Modal Peralatan dan Mesin"
    if re.search(r"\b5\.2\.03\b", rek):
        return "KIB C", "5.2.03", "Belanja Modal Gedung dan Bangunan"
    if re.search(r"\b5\.2\.04\b", rek):
        return "KIB D", "5.2.04", "Belanja Modal Jalan, Irigasi dan Jaringan"
    if re.search(r"\b5\.2\.05\b", rek):
        return "KIB E", "5.2.05", "Belanja Modal Aset Tetap Lainnya"
    if re.search(r"\b5\.2\.06\b", rek):
        return "KIB F", "5.2.06", "Belanja Modal Aset Lainnya / KDP"

    # PRIORITAS 2 (Cadangan jika kode rekening tidak muncul): Cek kata kunci
    if any(k in gabung for k in ["GEDUNG", "RUANG KELAS", "RUANG REHAB", "BANGUNAN", "LAPANGAN BOLA", "PUSKESMAS", "KANTOR", "RUMAH DINAS"]):
        return "KIB C", "5.2.03", "Belanja Modal Gedung dan Bangunan"
    if any(k in gabung for k in ["JALAN", "IRIGASI", "JARINGAN", "AIR BERSIH", "AIR BAKU", "JEMBATAN", "DRAINASE"]):
        return "KIB D", "5.2.04", "Belanja Modal Jalan, Irigasi dan Jaringan"
    if any(k in gabung for k in ["MEBEL", "MEUBEL", "KOMPUTER", "PERSONAL COMPUTER", "ALAT KANTOR", "ALAT BANTU", "KENDARAAN", "ALKES", "PERALATAN", "MESIN", "KIPAS ANGIN"]):
        return "KIB B", "5.2.02", "Belanja Modal Peralatan dan Mesin"
    if any(k in gabung for k in ["TANAH LAPANGAN TERBANG", "PEMBEBASAN LAHAN", "PENGADAAN TANAH", "BELANJA MODAL TANAH"]):
        return "KIB A", "5.2.01", "Belanja Modal Tanah"
    if any(k in gabung for k in ["BUKU", "PERPUSTAKAAN", "KESENIAN", "HEWAN", "TANAMAN"]):
        return "KIB E", "5.2.05", "Belanja Modal Aset Tetap Lainnya"
    return "KIB F", "5.2.06", "Belanja Modal Aset Lainnya / KDP"

def ekstrak_sub_skpd(paket):
    m = re.search(r"((?:UPTD\s+)?(?:SD|SMP|SMA|TK|PAUD|PUSKESMAS|PUSTU|POSKESDES|KANTOR|GEDUNG|RUAS\s+JALAN|LAPANGAN\s+BOLA|BANDAR\s+UDARA)\s+[A-Z0-9\s.\-']+)", paket, re.I)
    return m.group(1).strip(" .,-") if m else paket[:50]

def ekstrak_paket(teks_ket, teks_uraian=""):
    s = re.sub(r"\s+", " ", str(teks_ket).strip())
    gabung = re.sub(r"\s+", " ", f"{s} {str(teks_uraian).strip()}")
    m_cv = re.search(r"(?:kepada|kpd\.?|rekanan|penyedia)\s*:?\s*(.+?)(?:,|\s+atas\b|\s+untuk\b|\s+paket\b|\s+pekerjaan\b|$)", s, re.I)
    if not m_cv:
        m_cv = re.search(r"\b((?:CV|PT|UD|FA|TOKO|KOPERASI)\.?\s*[A-Z0-9\s.\-]{2,60}?)(?:,|\s+atas\b|\s+untuk\b|\s+paket\b|\s+pekerjaan\b|\s+TA\.?|$)", s, re.I)
    cv_clean = normalisasi_cv(m_cv.group(1)) if m_cv else "SWAKELOLA / INTERNAL OPD"
    m_pkt = re.search(r"(?:atas\s+paket\s+pekerjaan|atas\s+pekerjaan|paket\s+pekerjaan|pekerjaan|atas\s+jasa)\s+(.+?)(?:\s+TA\.?\s*20\d{2}|\s+Tahun\s+Anggaran|\s+Tahun\s+20\d{2}|$)", s, re.I)
    pkt = m_pkt.group(1).strip(" .,-") if m_pkt else re.sub(r"^[0-9.]+\s*-\s*", "", s).strip(" .,-")
    kunci_pkt = re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9\s]", " ", pkt.upper())).strip()
    sub_skpd = ekstrak_sub_skpd(pkt)
    sumber = "SILPA" if "SILPA" in gabung.upper() else "BM BARU"
    status_sek = "(SWASTA)" if any(k in gabung.upper() for k in ["GMIT", "KATHOLIK", "KATOLIK", "KRISTEN", "MUHAMMADIYAH", "SWASTA"]) else "(NEGERI)"
    thn_silpa = re.search(r"TAHUN\s+(20\d{2})", gabung, re.I)
    jenis_ket = f"PENY. KDP {thn_silpa.group(1)} {status_sek}" if (sumber == "SILPA" and thn_silpa) else ("PENY. KDP" if sumber == "SILPA" else "PENGADAAN BARU")
    m_pct = re.search(r"\((\d+%)\)", gabung)
    progres = "100%" if ("TERMIN TERAKHIR" in gabung.upper() or "SEKALIGUS" in gabung.upper() or "100%" in gabung) else (m_pct.group(1) if m_pct else "BERJALAN")
    kib, kode_rek, nama_rek = deteksi_kib_dan_rek(teks_uraian, s)
    return pd.Series([cv_clean, pkt, kunci_pkt, sub_skpd, sumber, jenis_ket, progres, kib, kode_rek, nama_rek])
