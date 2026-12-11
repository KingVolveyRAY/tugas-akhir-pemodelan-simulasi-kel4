"""
Pipeline Utama Proyek Tugas Akhir Simulasi dan Pemodelan (Kelompok 4).
Menjalankan keseluruhan alur secara reprodusibel:
1. Generasi/validasi dataset observasi empiris (N=200)
2. Input modeling & uji Goodness-of-Fit (K-S, Chi-Square, A-D, AIC/BIC)
3. Eksekusi 120 simulasi DES SimPy (30 replikasi x 4 skenario) + V&V + ANOVA/Tukey
4. Pembuatan workbook Excel (.xlsx) & prototipe analitik/Monte Carlo
5. Pembuatan 6 visualisasi grafik beresolusi tinggi (300 DPI)
"""

from __future__ import annotations

import argparse
from pathlib import Path
import sys

SRC_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from build_excel_deliverables import build_spreadsheet_prototype, update_dataset_workbook_with_gof
from generate_charts import generate_all_charts
from generate_dataset import generate_empirical_dataset
from run_experiments import run_all_experiments


def main() -> None:
    parser = argparse.ArgumentParser(description="Pipeline Simulasi & Optimasi Antrean Loket Akademik FST")
    parser.add_argument("--replications", type=int, default=30, help="Jumlah replikasi per skenario (default: 30)")
    parser.add_argument("--skip-dataset-regen", action="store_true", help="Gunakan CSV empiris yang sudah ada tanpa regenerasi")
    args = parser.parse_args()

    print("[1/4] Mempersiapkan dataset observasi empiris (N=200)...")
    if not args.skip_dataset_regen:
        generate_empirical_dataset(n_target=200, seed=20261012, save_files=True)

    print(f"[2/4] Menjalankan input modeling & {args.replications * 4} simulasi SimPy DES...")
    stats_rep = run_all_experiments(n_replications=args.replications)

    print("[3/4] Memperbarui workbook Excel & prototipe analitik...")
    update_dataset_workbook_with_gof()
    build_spreadsheet_prototype()

    print("[4/4] Menghasilkan 6 grafik publikasi (300 DPI)...")
    generate_all_charts()

    print("\n=== RINGKASAN EKSEKUSI SELESAI ===")
    print(f"Verifikasi Little's Law: {stats_rep['verification']['littles_law_verified']}")
    print(f"Validasi Empiris vs SimPy (p-val Welch): {stats_rep['validation_baseline_vs_empirical']['customer_level_welch_t_pvalue']}")
    print(f"ANOVA One-Way F = {stats_rep['anova_and_nonparametric']['one_way_anova_F']}, p = {stats_rep['anova_and_nonparametric']['one_way_anova_pvalue']:.3e}")


if __name__ == "__main__":
    main()
