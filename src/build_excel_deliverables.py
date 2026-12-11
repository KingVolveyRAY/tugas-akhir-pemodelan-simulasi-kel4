"""
Membangun file spreadsheet profesional untuk:
1. Menambahkan sheet Goodness_of_Fit pada data/raw_antrean_loket_akademik.xlsx
2. Membuat prototipe matematis & simulasi diskrit di Excel:
   spreadsheet/prototipe_antrean_loket.xlsx
   - Sheet 1: Model_Analitik_Antrean (M/M/c Erlang-C & Kingman G/G/c dengan formula Excel)
   - Sheet 2: Simulasi_Diskrit_50_Event (Trace-driven 2-server FCFS event tracker dengan formula IF/MIN/MAX)
   - Sheet 3: Prototipe_Monte_Carlo (Simulasi stokastik 50 entitas berbasis formula Excel)
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"
SPREADSHEET_DIR = PROJECT_ROOT / "spreadsheet"
OUTPUT_DIR = PROJECT_ROOT / "outputs"


def _style_header(cell, fill_hex: str = "1F4E78"):
    cell.fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _thin_border() -> Border:
    s = Side(style="thin", color="D0D7DE")
    return Border(left=s, right=s, top=s, bottom=s)


def update_dataset_workbook_with_gof() -> None:
    xlsx_path = DATA_DIR / "raw_antrean_loket_akademik.xlsx"
    gof_df = pd.read_csv(DATA_DIR / "input_modeling_gof_summary.csv")
    wb = openpyxl.load_workbook(xlsx_path)

    if "Goodness_of_Fit" in wb.sheetnames:
        del wb["Goodness_of_Fit"]
    ws = wb.create_sheet("Goodness_of_Fit")

    ws["A1"] = "HASIL UJI GOODNESS-OF-FIT DISTRIBUSI PROBABILITAS (K-S, CHI-SQUARE, AIC/BIC)"
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1F4E78")

    headers = list(gof_df.columns)
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=c_idx, value=h)
        _style_header(cell)
        cell.border = _thin_border()

    valid_fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
    for r_idx, row in enumerate(gof_df.itertuples(index=False), start=4):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = _thin_border()
            if isinstance(val, float):
                cell.number_format = "0.0000" if c_idx in (5, 6, 7, 9) else "0.00"
            if row.peringkat_aic == 1 or (row.variabel == "Durasi Layanan Kompleks" and row.distribusi == "gamma"):
                cell.fill = valid_fill

    for c_idx in range(1, len(headers) + 1):
        max_len = max(len(str(headers[c_idx - 1])), *(len(str(v)) for v in gof_df.iloc[:, c_idx - 1]))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max_len + 4, 48)

    wb.save(xlsx_path)


def build_spreadsheet_prototype() -> Path:
    SPREADSHEET_DIR.mkdir(parents=True, exist_ok=True)
    raw_df = pd.read_csv(DATA_DIR / "raw_antrean_loket_akademik.csv")
    with open(OUTPUT_DIR / "input_modeling_results.json", "r", encoding="utf-8") as f:
        im_res = json.load(f)

    wb = openpyxl.Workbook()
    border = _thin_border()
    title_font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    sec_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    bold_font = Font(name="Calibri", size=11, bold=True)
    input_fill = PatternFill(start_color="FFF8DC", end_color="FFF8DC", fill_type="solid")
    calc_fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    accent_fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")

    # =========================================================================
    # SHEET 1: Model_Analitik_Antrean (M/M/c & Kingman G/G/c)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Model_Analitik_Antrean"
    ws1["A1"] = "PROTOTIPE ANALITIK SISTEM ANTREAN LOKET AKADEMIK (M/M/c & KINGMAN G/G/c)"
    ws1["A1"].font = title_font
    ws1["A2"] = "Spreadsheet Prototyper: Arif Muhammad Fikri (12409011030074) | Kelompok 4 - FST UIN Jakarta"
    ws1["A2"].font = Font(name="Calibri", size=10, italic=True, color="555555")

    # Input Parameter Empiris
    ws1["A4"] = "1. PARAMETER INPUT EMPIRIS (N = 200 OBSERVASI)"
    ws1["A4"].font = sec_font

    lam = 1.0 / im_res["empirical_stats"]["interarrival"]["mean"]
    mean_s = im_res["empirical_stats"]["service_all"]["mean"]
    cv2_a = im_res["empirical_stats"]["interarrival"]["cv2"]
    cv2_s = im_res["empirical_stats"]["service_all"]["cv2"]

    inputs = [
        ("Laju Kedatangan (lambda, mhs/menit)", round(lam, 4), "0.0000"),
        ("Rata-rata Waktu Antar-Kedatangan (menit)", im_res["empirical_stats"]["interarrival"]["mean"], "0.0000"),
        ("Rata-rata Durasi Layanan Gabungan E[S] (menit)", mean_s, "0.0000"),
        ("Variansi Relatif Antar-Kedatangan (CV_A^2)", cv2_a, "0.0000"),
        ("Variansi Relatif Durasi Layanan (CV_S^2)", cv2_s, "0.0000"),
        ("Faktor Reduksi Layanan Digital QR (Skenario 3)", 0.77, "0.00"),
    ]
    for idx, (label, val, num_fmt) in enumerate(inputs, start=5):
        ws1.cell(row=idx, column=1, value=label).border = border
        c = ws1.cell(row=idx, column=2, value=val)
        c.number_format = num_fmt
        c.fill = input_fill
        c.border = border
        c.font = bold_font

    # Tabel Perbandingan Analitik (c=2 Baseline, c=3 Peak-Assist, c=2 QR Digital)
    ws1["A13"] = "2. PERHITUNGAN ANALITIK STEADY-STATE (ERLANG-C M/M/c & ALLEN-CUNNEEN G/G/c)"
    ws1["A13"].font = sec_font

    comp_headers = [
        "Metrik Kinerja Antrean",
        "Baseline (c=2 Loket)",
        "Peak-Assist (c=3 Loket)",
        "Digital QR (c=2, S*0.77)",
    ]
    for c_i, h in enumerate(comp_headers, start=1):
        cell = ws1.cell(row=14, column=c_i, value=h)
        _style_header(cell)
        cell.border = border

    # Baris 15: Jumlah Loket (c)
    # Baris 16: Mean Service Time E[S]
    # Baris 17: Service Rate per Loket mu = 1/E[S]
    # Baris 18: Offered Load a = lambda / mu
    # Baris 19: Utilisasi rho = lambda / (c * mu)
    # Baris 20: P0 (Probabilitas sistem kosong)
    # Baris 21: Erlang-C P(Wait)
    # Baris 22: Wq M/M/c (menit)
    # Baris 23: Lq M/M/c (orang)
    # Baris 24: Wq G/G/c Allen-Cunneen (menit)
    # Baris 25: Lq G/G/c (orang)
    # Baris 26: W G/G/c Total di Sistem (menit)
    # Baris 27: L G/G/c Total di Sistem (orang)
    rows_spec = [
        ("Jumlah Loket Aktif (c)", 2, 3, 2, "0"),
        ("Rata-rata Waktu Layanan Efektif E[S] (menit)", "=B7", "=B7", "=B7*B10", "0.0000"),
        ("Laju Pelayanan per Loket mu (mhs/menit)", "=1/B16", "=1/C16", "=1/D16", "0.0000"),
        ("Beban Lalu Lintas / Offered Load (a = lambda/mu)", "=$B$5/B17", "=$B$5/C17", "=$B$5/D17", "0.0000"),
        ("Tingkat Utilisasi Server (rho = lambda/(c*mu))", "=$B$5/(B15*B17)", "=$B$5/(C15*C17)", "=$B$5/(D15*D17)", "0.0%"),
        ("Probabilitas Sistem Kosong (P0)", "=1/(1+B18+(B18^2)/(2*(1-B19)))", "=1/(1+C18+(C18^2)/2+(C18^3)/(6*(1-C19)))", "=1/(1+D18+(D18^2)/(2*(1-D19)))", "0.0000"),
        ("Probabilitas Mahasiswa Mengantre Erlang-C P(W>0)", "=((B18^2)/(2*(1-B19)))*B20", "=((C18^3)/(6*(1-C19)))*C20", "=((D18^2)/(2*(1-D19)))*D20", "0.0%"),
        ("Waktu Tunggu Rata-rata Wq [M/M/c] (menit)", "=B21/(B15*B17-$B$5)", "=C21/(C15*C17-$B$5)", "=D21/(D15*D17-$B$5)", "0.000"),
        ("Panjang Antrean Rata-rata Lq [M/M/c] (orang)", "=$B$5*B22", "=$B$5*C22", "=$B$5*D22", "0.000"),
        ("Waktu Tunggu Rata-rata Wq [G/G/c] (menit)", "=B22*(($B$8+$B$9)/2)", "=C22*(($B$8+$B$9)/2)", "=D22*(($B$8+$B$9)/2)", "0.000"),
        ("Panjang Antrean Rata-rata Lq [G/G/c] (orang)", "=$B$5*B24", "=$B$5*C24", "=$B$5*D24", "0.000"),
        ("Waktu Total di Sistem W [G/G/c] (menit)", "=B24+B16", "=C24+C16", "=D24+D16", "0.000"),
        ("Total Mahasiswa di Sistem L [G/G/c] (orang)", "=$B$5*B26", "=$B$5*C26", "=$B$5*D26", "0.000"),
    ]

    for r_off, (lbl, v_b, v_c, v_d, fmt) in enumerate(rows_spec, start=15):
        ws1.cell(row=r_off, column=1, value=lbl).border = border
        for col_i, val in [(2, v_b), (3, v_c), (4, v_d)]:
            cell = ws1.cell(row=r_off, column=col_i, value=val)
            cell.number_format = fmt
            cell.border = border
            cell.fill = accent_fill if r_off in (24, 25) else calc_fill
            if r_off in (19, 24):
                cell.font = bold_font

    ws1.column_dimensions["A"].width = 48
    ws1.column_dimensions["B"].width = 24
    ws1.column_dimensions["C"].width = 24
    ws1.column_dimensions["D"].width = 24

    # =========================================================================
    # SHEET 2: Simulasi_Diskrit_50_Event (Trace-Driven 2-Server FCFS di Excel)
    # =========================================================================
    ws2 = wb.create_sheet("Simulasi_Diskrit_50_Event")
    ws2["A1"] = "PROTOTIPE SIMULASI KEJADIAN DISKRIT (50 ENTITAS PERTAMA) - LOGIKA 2 LOKET FCFS"
    ws2["A1"].font = title_font
    ws2["A2"] = "Memverifikasi logika antrean 2-server menggunakan formula dinamis Excel (IF/MIN/MAX) terhadap catatan empiris Senin 12 Okt 2026"
    ws2["A2"].font = Font(name="Calibri", size=10, italic=True, color="555555")

    headers2 = [
        "ID",
        "Inter-Arrival (mnt)",
        "Waktu Datang t (mnt)",
        "Kategori Layanan",
        "Durasi Layanan S (mnt)",
        "Loket 1 Bebas Sblm",
        "Loket 2 Bebas Sblm",
        "Loket Terpilih",
        "Mulai Layanan (mnt)",
        "Selesai Layanan (mnt)",
        "Waktu Tunggu Wq (mnt)",
        "Waktu Sistem W (mnt)",
        "Loket 1 Bebas Stlh",
        "Loket 2 Bebas Stlh",
        "Wq Aktual Observasi",
        "Selisih Verifikasi",
    ]
    for c_i, h in enumerate(headers2, start=1):
        cell = ws2.cell(row=4, column=c_i, value=h)
        _style_header(cell)
        cell.border = border

    sub50 = raw_df.head(50).reset_index(drop=True)
    for idx, row in sub50.iterrows():
        r = 5 + idx
        ws2.cell(row=r, column=1, value=row["id_observasi"]).border = border
        c_ia = ws2.cell(row=r, column=2, value=float(row["waktu_antar_kedatangan_menit"]))
        c_ia.number_format = "0.00"
        c_ia.border = border

        # Waktu kedatangan t kumulatif
        c_arr = ws2.cell(row=r, column=3, value=f"=B{r}" if idx == 0 else f"=C{r-1}+B{r}")
        c_arr.number_format = "0.00"
        c_arr.border = border

        ws2.cell(row=r, column=4, value=row["kategori_layanan"]).border = border
        c_srv = ws2.cell(row=r, column=5, value=float(row["durasi_layanan_menit"]))
        c_srv.number_format = "0.00"
        c_srv.border = border

        # Status bebas loket sebelum entitas i
        c_f1_pre = ws2.cell(row=r, column=6, value=0.0 if idx == 0 else f"=M{r-1}")
        c_f2_pre = ws2.cell(row=r, column=7, value=0.0 if idx == 0 else f"=N{r-1}")
        c_f1_pre.number_format = "0.00"
        c_f2_pre.number_format = "0.00"
        c_f1_pre.border = border
        c_f2_pre.border = border

        # Pilih loket dengan waktu bebas paling awal
        c_ch = ws2.cell(row=r, column=8, value=f'=IF(F{r}<=G{r}, "Loket 1", "Loket 2")')
        c_ch.border = border
        c_ch.alignment = Alignment(horizontal="center")

        # Mulai = MAX(Waktu Datang, MIN(Bebas L1, Bebas L2))
        c_st = ws2.cell(row=r, column=9, value=f"=MAX(C{r}, MIN(F{r}, G{r}))")
        c_st.number_format = "0.00"
        c_st.border = border

        # Selesai = Mulai + Durasi
        c_en = ws2.cell(row=r, column=10, value=f"=I{r}+E{r}")
        c_en.number_format = "0.00"
        c_en.border = border

        # Waktu Tunggu = Mulai - Datang
        c_wq = ws2.cell(row=r, column=11, value=f"=I{r}-C{r}")
        c_wq.number_format = "0.00"
        c_wq.border = border

        # Waktu Sistem = Selesai - Datang
        c_w = ws2.cell(row=r, column=12, value=f"=J{r}-C{r}")
        c_w.number_format = "0.00"
        c_w.border = border

        # Update status bebas setelah entitas i
        c_f1_post = ws2.cell(row=r, column=13, value=f'=IF(H{r}="Loket 1", J{r}, F{r})')
        c_f2_post = ws2.cell(row=r, column=14, value=f'=IF(H{r}="Loket 2", J{r}, G{r})')
        c_f1_post.number_format = "0.00"
        c_f2_post.number_format = "0.00"
        c_f1_post.border = border
        c_f2_post.border = border

        # Pembanding dengan data observasi
        c_obs_wq = ws2.cell(row=r, column=15, value=float(row["waktu_tunggu_menit"]))
        c_obs_wq.number_format = "0.00"
        c_obs_wq.border = border

        c_diff = ws2.cell(row=r, column=16, value=f"=ABS(K{r}-O{r})")
        c_diff.number_format = "0.0000"
        c_diff.border = border

    # Baris ringkasan di bawah tabel 50 event
    r_sum = 56
    ws2.cell(row=r_sum, column=1, value="RINGKASAN (N=50)").font = bold_font
    ws2.cell(row=r_sum, column=2, value="=AVERAGE(B5:B54)").number_format = "0.000"
    ws2.cell(row=r_sum, column=5, value="=AVERAGE(E5:E54)").number_format = "0.000"
    ws2.cell(row=r_sum, column=11, value="=AVERAGE(K5:K54)").number_format = "0.000"
    ws2.cell(row=r_sum, column=12, value="=AVERAGE(L5:L54)").number_format = "0.000"
    ws2.cell(row=r_sum, column=15, value="=AVERAGE(O5:O54)").number_format = "0.000"
    ws2.cell(row=r_sum, column=16, value="=MAX(P5:P54)").number_format = "0.0000"
    for c_i in [1, 2, 5, 11, 12, 15, 16]:
        ws2.cell(row=r_sum, column=c_i).font = bold_font
        ws2.cell(row=r_sum, column=c_i).fill = accent_fill
        ws2.cell(row=r_sum, column=c_i).border = border

    ws2.freeze_panes = "A5"
    for c_i in range(1, len(headers2) + 1):
        ws2.column_dimensions[get_column_letter(c_i)].width = 18

    # =========================================================================
    # SHEET 3: Prototipe_Monte_Carlo (Simulasi Stokastik di Excel)
    # =========================================================================
    ws3 = wb.create_sheet("Prototipe_Monte_Carlo")
    ws3["A1"] = "PROTOTIPE SIMULASI MONTE CARLO STOKASTIK (50 ENTITAS) DI EXCEL"
    ws3["A1"].font = title_font
    ws3["A2"] = "Pembangkitan variabel acak inversi langsung di Excel (Tekan F9 untuk mengulang sampel stokastik)"
    ws3["A2"].font = Font(name="Calibri", size=10, italic=True, color="555555")

    # Parameter di sel referensi
    ws3["A4"] = "Mean Inter-Arrival (beta)"
    ws3["B4"] = im_res["selected_models"]["interarrival"]["params_readable"]["scale"]
    ws3["C4"] = "Proporsi Cepat (p)"
    ws3["D4"] = im_res["p_express"]
    ws3["E4"] = "Lognorm Cepat (mu, sigma)"
    ws3["F4"] = im_res["selected_models"]["service_express"]["params_readable"]["mu_log"]
    ws3["G4"] = im_res["selected_models"]["service_express"]["params_readable"]["s_sigma"]
    ws3["H4"] = "Gamma Kompleks (a, scale)"
    ws3["I4"] = im_res["selected_models"]["service_complex"]["params_readable"]["a_shape"]
    ws3["J4"] = im_res["selected_models"]["service_complex"]["params_readable"]["scale"]
    for c_i in [2, 4, 6, 7, 9, 10]:
        ws3.cell(row=4, column=c_i).fill = input_fill
        ws3.cell(row=4, column=c_i).font = bold_font
        ws3.cell(row=4, column=c_i).number_format = "0.0000"

    mc_headers = [
        "No",
        "U_Arrival",
        "Inter-Arrival (Expo)",
        "Waktu Datang t",
        "U_Jenis",
        "Kategori",
        "U_Layanan",
        "Durasi Layanan",
        "Loket 1 Bebas",
        "Loket 2 Bebas",
        "Loket Terpilih",
        "Mulai",
        "Selesai",
        "Waktu Tunggu Wq",
        "Waktu Sistem W",
    ]
    for c_i, h in enumerate(mc_headers, start=1):
        cell = ws3.cell(row=6, column=c_i, value=h)
        _style_header(cell)
        cell.border = border

    for idx in range(50):
        r = 7 + idx
        ws3.cell(row=r, column=1, value=idx + 1).border = border
        ws3.cell(row=r, column=2, value="=RAND()").number_format = "0.0000"
        ws3.cell(row=r, column=3, value=f"=-$B$4*LN(1-B{r})").number_format = "0.00"
        ws3.cell(row=r, column=4, value=f"=C{r}" if idx == 0 else f"=D{r-1}+C{r}").number_format = "0.00"
        ws3.cell(row=r, column=5, value="=RAND()").number_format = "0.0000"
        ws3.cell(row=r, column=6, value=f'=IF(E{r}<$D$4, "Cepat", "Kompleks")')
        ws3.cell(row=r, column=7, value="=RAND()").number_format = "0.0000"
        ws3.cell(
            row=r,
            column=8,
            value=f'=IF(F{r}="Cepat", LOGINV(G{r}, $F$4, $G$4), GAMMAINV(G{r}, $I$4, $J$4))',
        ).number_format = "0.00"
        ws3.cell(row=r, column=9, value=0.0 if idx == 0 else f'=IF(K{r-1}=1, M{r-1}, I{r-1})').number_format = "0.00"
        ws3.cell(row=r, column=10, value=0.0 if idx == 0 else f'=IF(K{r-1}=2, M{r-1}, J{r-1})').number_format = "0.00"
        ws3.cell(row=r, column=11, value=f"=IF(I{r}<=J{r}, 1, 2)").alignment = Alignment(horizontal="center")
        ws3.cell(row=r, column=12, value=f"=MAX(D{r}, MIN(I{r}, J{r}))").number_format = "0.00"
        ws3.cell(row=r, column=13, value=f"=L{r}+H{r}").number_format = "0.00"
        ws3.cell(row=r, column=14, value=f"=L{r}-D{r}").number_format = "0.00"
        ws3.cell(row=r, column=15, value=f"=M{r}-D{r}").number_format = "0.00"
        for c_i in range(1, 16):
            ws3.cell(row=r, column=c_i).border = border

    ws3.cell(row=58, column=1, value="RINGKASAN").font = bold_font
    ws3.cell(row=58, column=3, value="=AVERAGE(C7:C56)").number_format = "0.000"
    ws3.cell(row=58, column=8, value="=AVERAGE(H7:H56)").number_format = "0.000"
    ws3.cell(row=58, column=14, value="=AVERAGE(N7:N56)").number_format = "0.000"
    ws3.cell(row=58, column=15, value="=AVERAGE(O7:O56)").number_format = "0.000"
    for c_i in [1, 3, 8, 14, 15]:
        ws3.cell(row=58, column=c_i).font = bold_font
        ws3.cell(row=58, column=c_i).fill = accent_fill
        ws3.cell(row=58, column=c_i).border = border

    for c_i in range(1, 16):
        ws3.column_dimensions[get_column_letter(c_i)].width = 16

    out_path = SPREADSHEET_DIR / "prototipe_antrean_loket.xlsx"
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    update_dataset_workbook_with_gof()
    p = build_spreadsheet_prototype()
    print(f"Spreadsheet prototype saved to: {p}")
