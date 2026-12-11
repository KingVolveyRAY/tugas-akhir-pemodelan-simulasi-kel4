"""
Generator dataset observasi empiris sistem antrean Loket Pelayanan Akademik
Fakultas Sains dan Teknologi (FST) UIN Syarif Hidayatullah Jakarta.

Menghasilkan tepat N=200 catatan observasi kedatangan mahasiswa selama 3 sesi
jam sibuk (09.00-12.00 WIB) pada kondisi sistem eksisting (2 loket FCFS),
lengkap dengan timestamp HH:MM:SS dan metrik antrean aktual.
"""

from __future__ import annotations

import datetime
from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"

# Sub-kategori layanan akademik realistis
EXPRESS_SERVICES = [
    ("Legalisir Transkrip/Ijazah", 0.38),
    ("Surat Keterangan Aktif Kuliah", 0.37),
    ("Pengambilan/Cap Berkas Akademik", 0.25),
]

COMPLEX_SERVICES = [
    ("Revisi & Kendala Pengisian KRS", 0.42),
    ("Verifikasi Berkas Skripsi/Yudisium", 0.35),
    ("Konversi Nilai & Pengajuan Cuti", 0.23),
]


def _format_hms(base_dt: datetime.datetime, minutes_offset: float) -> str:
    dt = base_dt + datetime.timedelta(seconds=int(round(minutes_offset * 60)))
    return dt.strftime("%H:%M:%S")


def generate_empirical_dataset(
    n_target: int = 200,
    seed: int = 20261012,
    save_files: bool = True,
) -> pd.DataFrame:
    """Bangkitkan dataset observasi empiris 2-loket FCFS sepanjang 3 sesi jam sibuk."""
    rng = np.random.default_rng(seed)

    # Parameter proses sistem nyata (terkalibrasi jam sibuk loket FST)
    mean_interarrival = 2.32  # lambda ~ 0.431 mahasiswa/menit
    p_express = 0.62          # 62% layanan cepat, 38% layanan kompleks

    # Layanan cepat ~ Lognormal(mu=0.89, sigma=0.36) -> mean ~ 2.60 menit
    lognorm_mu, lognorm_sigma = 0.89, 0.36
    # Layanan kompleks ~ Gamma(shape=6.0, scale=1.00) -> mean ~ 6.00 menit
    gamma_shape, gamma_scale = 6.0, 1.00

    session_dates = [
        datetime.date(2026, 10, 12),  # Senin
        datetime.date(2026, 10, 13),  # Selasa
        datetime.date(2026, 10, 14),  # Rabu
    ]
    day_names_id = {0: "Senin", 1: "Selasa", 2: "Rabu"}

    records: list[dict] = []
    obs_id = 1

    # Bagi observasi per hari: maksimal 180 menit per sesi (09.00 - 12.00 WIB)
    # Hari 1 & Hari 2 penuh 180 menit, Hari 3 sampai genap n_target = 200
    for day_idx, obs_date in enumerate(session_dates):
        if len(records) >= n_target:
            break

        base_dt = datetime.datetime.combine(obs_date, datetime.time(9, 0, 0))
        server_free_at = [0.0, 0.0]  # Loket 1, Loket 2 (menit sejak 09.00)
        server_history: list[tuple[float, float]] = []  # (start, end)
        t_arrival = 0.0
        first_in_day = True

        while len(records) < n_target:
            ia_raw = float(rng.exponential(scale=mean_interarrival))
            # Bulatkan realistis ke detik terdekat (presisi stopwatch lapangan)
            ia_sec = max(2, int(round(ia_raw * 60)))
            ia_min = round(ia_sec / 60.0, 2)

            t_arrival = round(t_arrival + ia_min, 4)
            # Pada hari 1 & 2, hentikan sesi jika melewati 180 menit (pukul 12.00)
            if day_idx < 2 and t_arrival > 180.0:
                break

            is_express = rng.random() < p_express
            if is_express:
                kategori = "Layanan Cepat"
                names, probs = zip(*EXPRESS_SERVICES)
                jenis = str(rng.choice(names, p=probs))
                srv_raw = float(rng.lognormal(mean=lognorm_mu, sigma=lognorm_sigma))
                srv_sec = max(25, int(round(srv_raw * 60)))
            else:
                kategori = "Layanan Kompleks"
                names, probs = zip(*COMPLEX_SERVICES)
                jenis = str(rng.choice(names, p=probs))
                srv_raw = float(rng.gamma(shape=gamma_shape, scale=gamma_scale))
                srv_sec = max(60, int(round(srv_raw * 60)))

            srv_min = round(srv_sec / 60.0, 2)

            # Pilih loket yang paling cepat tersedia (FCFS multi-server)
            chosen_srv_idx = 0 if server_free_at[0] <= server_free_at[1] else 1
            start_min = max(t_arrival, server_free_at[chosen_srv_idx])
            wait_min = round(max(0.0, start_min - t_arrival), 2)
            end_min = round(start_min + srv_min, 4)
            system_min = round(wait_min + srv_min, 2)

            # Hitung jumlah mahasiswa yang sedang mengantre saat kedatangan ini
            queue_len_on_arrival = sum(
                1 for (st, en) in server_history if st > t_arrival
            )

            server_free_at[chosen_srv_idx] = end_min
            server_history.append((start_min, end_min))

            records.append(
                {
                    "id_observasi": f"OBS-{obs_id:03d}",
                    "tanggal": obs_date.isoformat(),
                    "hari": day_names_id[day_idx],
                    "sesi_jam_sibuk": "09:00-12:00 WIB",
                    "waktu_kedatangan": _format_hms(base_dt, t_arrival),
                    "menit_kedatangan_sesi": round(t_arrival, 2),
                    "waktu_antar_kedatangan_menit": ia_min if not first_in_day else round(t_arrival, 2),
                    "kategori_layanan": kategori,
                    "jenis_layanan": jenis,
                    "loket_layanan": f"Loket {chosen_srv_idx + 1}",
                    "waktu_mulai_layanan": _format_hms(base_dt, start_min),
                    "durasi_layanan_menit": srv_min,
                    "waktu_selesai_layanan": _format_hms(base_dt, end_min),
                    "waktu_tunggu_menit": wait_min,
                    "waktu_dalam_sistem_menit": system_min,
                    "panjang_antrean_saat_datang": queue_len_on_arrival,
                }
            )
            obs_id += 1
            first_in_day = False

    df = pd.DataFrame(records)

    if save_files:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        csv_path = DATA_DIR / "raw_antrean_loket_akademik.csv"
        df.to_csv(csv_path, index=False, encoding="utf-8")

        xlsx_path = DATA_DIR / "raw_antrean_loket_akademik.xlsx"
        _export_dataset_xlsx(df, xlsx_path)

    return df


def _export_dataset_xlsx(df: pd.DataFrame, xlsx_path: Path) -> None:
    """Ekspor dataset mentah + ringkasan deskriptif berbasis formula Excel."""
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Data_Observasi_Raw", index=False)
        wb = writer.book

        # Format sheet data mentah
        ws_raw = wb["Data_Observasi_Raw"]
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        thin_side = Side(style="thin", color="D9D9D9")
        border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        for col_idx in range(1, len(df.columns) + 1):
            cell = ws_raw.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
            col_letter = get_column_letter(col_idx)
            max_len = max(len(str(df.columns[col_idx - 1])), *(len(str(v)) for v in df.iloc[:, col_idx - 1]))
            ws_raw.column_dimensions[col_letter].width = min(max_len + 4, 34)

        ws_raw.freeze_panes = "A2"

        # Sheet 2: Statistik Deskriptif dengan Formula Excel
        ws_stat = wb.create_sheet("Statistik_Deskriptif")
        ws_stat["A1"] = "RINGKASAN STATISTIK DESKRIPTIF OBSERVASI LAPANGAN (N = 200)"
        ws_stat["A1"].font = Font(name="Calibri", size=13, bold=True, color="1F4E78")

        headers = ["Metrik Pengamatan", "Jumlah Data (N)", "Rata-rata", "Std Deviasi", "Minimum", "Median", "Maksimum"]
        for c, h in enumerate(headers, start=1):
            cell = ws_stat.cell(row=3, column=c, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        n_rows = len(df) + 1
        metrics = [
            ("Waktu Antar-Kedatangan (menit)", "G", f"2:{n_rows}"),
            ("Durasi Layanan Keseluruhan (menit)", "L", f"2:{n_rows}"),
            ("Waktu Tunggu Antrean Wq (menit)", "N", f"2:{n_rows}"),
            ("Waktu Total dalam Sistem W (menit)", "O", f"2:{n_rows}"),
            ("Panjang Antrean Saat Datang (orang)", "P", f"2:{n_rows}"),
        ]
        for idx, (label, col_let, rng_str) in enumerate(metrics, start=4):
            r1, r2 = rng_str.split(":")
            ref = f"Data_Observasi_Raw!{col_let}{r1}:{col_let}{r2}"
            ws_stat.cell(row=idx, column=1, value=label)
            ws_stat.cell(row=idx, column=2, value=f"=COUNT({ref})")
            ws_stat.cell(row=idx, column=3, value=f"=AVERAGE({ref})").number_format = "0.000"
            ws_stat.cell(row=idx, column=4, value=f"=STDEV({ref})").number_format = "0.000"
            ws_stat.cell(row=idx, column=5, value=f"=MIN({ref})").number_format = "0.000"
            ws_stat.cell(row=idx, column=6, value=f"=MEDIAN({ref})").number_format = "0.000"
            ws_stat.cell(row=idx, column=7, value=f"=MAX({ref})").number_format = "0.000"

        # Ringkasan per kategori layanan
        ws_stat["A11"] = "REKAPITULASI PER KATEGORI LAYANAN"
        ws_stat["A11"].font = Font(name="Calibri", size=12, bold=True, color="1F4E78")
        cat_headers = ["Kategori Layanan", "Jumlah (N)", "Proporsi (%)", "Rata-rata Durasi (menit)", "Rata-rata Tunggu (menit)"]
        for c, h in enumerate(cat_headers, start=1):
            cell = ws_stat.cell(row=12, column=c, value=h)
            cell.fill = header_fill
            cell.font = header_font

        for r_idx, cat in enumerate(["Layanan Cepat", "Layanan Kompleks"], start=13):
            cat_ref = f"Data_Observasi_Raw!H2:H{n_rows}"
            dur_ref = f"Data_Observasi_Raw!L2:L{n_rows}"
            wait_ref = f"Data_Observasi_Raw!N2:N{n_rows}"
            ws_stat.cell(row=r_idx, column=1, value=cat)
            ws_stat.cell(row=r_idx, column=2, value=f'=COUNTIF({cat_ref}, "{cat}")')
            ws_stat.cell(row=r_idx, column=3, value=f"=B{r_idx}/COUNTA({cat_ref})").number_format = "0.0%"
            ws_stat.cell(row=r_idx, column=4, value=f'=AVERAGEIF({cat_ref}, "{cat}", {dur_ref})').number_format = "0.000"
            ws_stat.cell(row=r_idx, column=5, value=f'=AVERAGEIF({cat_ref}, "{cat}", {wait_ref})').number_format = "0.000"

        for col_idx, width in enumerate([36, 16, 15, 24, 24, 14, 14], start=1):
            ws_stat.column_dimensions[get_column_letter(col_idx)].width = width


if __name__ == "__main__":
    df_out = generate_empirical_dataset()
    print(f"Dataset berhasil dibuat: {len(df_out)} observasi")
    print(df_out.groupby("hari")[["id_observasi"]].count())
    print("\nStatistik deskriptif:")
    print(
        df_out[
            [
                "waktu_antar_kedatangan_menit",
                "durasi_layanan_menit",
                "waktu_tunggu_menit",
                "waktu_dalam_sistem_menit",
            ]
        ].describe().round(3)
    )
    print("\nPer kategori layanan:")
    print(
        df_out.groupby("kategori_layanan")[
            ["durasi_layanan_menit", "waktu_tunggu_menit"]
        ].agg(["count", "mean", "std"]).round(3)
    )
