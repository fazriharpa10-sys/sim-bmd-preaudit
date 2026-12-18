import io
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

def buat_excel_kertas_kerja_alor(df_proc):
    wb = Workbook()
    wb.remove(wb.active)
    f_title = Font("Calibri", 11, bold=True)
    f_hdr = Font("Calibri", 10, bold=True)
    f_cell = Font("Calibri", 9.5)
    f_bold = Font("Calibri", 9.5, bold=True)
    fill_hdr = PatternFill("solid", fgColor="BDD7EE")
    fill_tot = PatternFill("solid", fgColor="FFF2CC")
    thin = Side(style="thin", color="000000")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    daftar_kib = [
        ("KIB A", "5.2.01", "Belanja Modal Tanah"),
        ("KIB B", "5.2.02", "Belanja Modal Peralatan dan Mesin"),
        ("KIB C", "5.2.03", "Belanja Modal Gedung dan Bangunan"),
        ("KIB D", "5.2.04", "Belanja Modal Jalan, Irigasi dan Jaringan"),
        ("KIB E", "5.2.05", "Belanja Modal Aset Tetap Lainnya"),
        ("KIB F", "5.2.06", "Belanja Modal Aset Lainnya / KDP"),
    ]

    for kib_name, kode_rek, nama_rek in daftar_kib:
        ws = wb.create_sheet(title=kib_name)
        sub_df = df_proc[df_proc["KIB"] == kib_name].copy().sort_values(by=["TGL_SORT", "SKPD"])
        for idx_r, judul in enumerate(["PEMERINTAH KAB. ALOR", "BUKU BESAR", "KONSOLIDASI"], start=1):
            ws.merge_cells(f"A{idx_r}:K{idx_r}")
            ws[f"A{idx_r}"] = judul
            ws[f"A{idx_r}"].font = f_title
            ws[f"A{idx_r}"].alignment = Alignment(horizontal="center")

        ws["A5"], ws["B5"] = "KODE REKENING", f": {kode_rek}"
        ws["A6"], ws["B6"] = "NAMA REKENING", f": {nama_rek}"
        ws["A7"], ws["B7"] = "PAGU APBD", (sub_df["NETO"].sum() if not sub_df.empty else 0)
        ws["B7"].number_format = "#,##0.00"

        ws.append([])
        ws.append(["Tanggal", "Uraian", "SKPD", "SUB SKPD/BANGUNAN", "Keterangan", "NILAI SP2D", "", "JUMLAH PAKET", "PELAKSANA / CV", "KET", ""])
        ws.append(["", "", "", "", "", "SILPA", "BM BARU", "(TOTAL NILAI)", "", "JENIS", "PROGRES"])
        for col_let in ("A", "B", "C", "D", "E", "H", "I"):
            ws.merge_cells(f"{col_let}9:{col_let}10")
        ws.merge_cells("F9:G9")
        ws.merge_cells("J9:K9")

        for r in (9, 10):
            for c in range(1, 12):
                cell = ws.cell(row=r, column=c)
                cell.font, cell.fill, cell.border = f_hdr, fill_hdr, bdr
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        curr_row = 11
        if not sub_df.empty:
            sub_df["TGL_AWAL_PAKET"] = sub_df.groupby(["SKPD", "Penyedia_CV", "KUNCI"])["TGL_SORT"].transform("min")
            sub_df = sub_df.sort_values(by=["TGL_AWAL_PAKET", "SKPD", "Penyedia_CV", "KUNCI", "TGL_SORT"])

            for (skpd, cv, kunci), grp in sub_df.groupby(["SKPD", "Penyedia_CV", "KUNCI"], sort=False):
                start_r = curr_row
                for _, item in grp.iterrows():
                    v_s = item["NETO"] if item["Sumber"] == "SILPA" else 0.0
                    v_b = item["NETO"] if item["Sumber"] == "BM BARU" else 0.0
                    vals = (item["TGL"], item["URAIAN_REK"], item["SKPD"], item["Sub_SKPD"], item["KET_ASLI"], v_s if v_s > 0 else None, v_b if v_b > 0 else None)
                    for c_i, val in enumerate(vals, start=1):
                        cell = ws.cell(row=curr_row, column=c_i, value=val)
                        cell.font, cell.border = f_cell, bdr
                        cell.alignment = Alignment(vertical="center", wrap_text=True, horizontal="right" if c_i in (6, 7) else ("center" if c_i == 1 else "left"))
                        if c_i in (6, 7) and val is not None:
                            cell.number_format = "#,##0.00"
                    for c_extra in (8, 9, 10, 11):
                        ws.cell(row=curr_row, column=c_extra).border = bdr
                    curr_row += 1

                end_r = curr_row - 1
                c_jml = ws.cell(row=start_r, column=8, value=f"=SUM(F{start_r}:G{end_r})")
                c_jml.font, c_jml.fill, c_jml.number_format = f_bold, fill_tot, "#,##0.00"
                c_jml.alignment = Alignment(horizontal="right", vertical="center")

                c_cv = ws.cell(row=start_r, column=9, value=cv)
                c_cv.font = f_bold
                c_cv.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

                ws.cell(row=start_r, column=10, value=grp["Jenis_Ket"].iloc[-1]).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws.cell(row=start_r, column=11, value=("100%" if "100%" in grp["Progres"].values else grp["Progres"].iloc[-1])).alignment = Alignment(horizontal="center", vertical="center")

                if end_r > start_r:
                    for col_m in (8, 9, 10, 11):
                        ws.merge_cells(start_row=start_r, start_column=col_m, end_row=end_r, end_column=col_m)

            last_data_r = curr_row - 1
            ws.cell(row=curr_row, column=5, value="TOTAL KESELURUHAN").font = f_bold
            for col_sum, col_let in ((6, "F"), (7, "G"), (8, "H")):
                ct = ws.cell(row=curr_row, column=col_sum, value=f"=SUM({col_let}11:{col_let}{last_data_r})")
                ct.font, ct.number_format = f_bold, "#,##0.00"
            for c in range(1, 12):
                ws.cell(row=curr_row, column=c).border = bdr
                ws.cell(row=curr_row, column=c).fill = fill_hdr

        for col_l, w_val in {"A": 13, "B": 28, "C": 22, "D": 25, "E": 50, "F": 17, "G": 17, "H": 19, "I": 24, "J": 22, "K": 11}.items():
            ws.column_dimensions[col_l].width = w_val

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
