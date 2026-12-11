"""
Generator seluruh visualisasi grafik & diagram konseptual (300 DPI)
untuk Laporan Ilmiah, Paper IEEE, dan README.md.
Seluruh data dibaca langsung dari output empiris & simulasi.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import numpy as np
import pandas as pd
from scipy import stats


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"
OUTPUT_DIR = PROJECT_ROOT / "outputs"
FIG_DIR = OUTPUT_DIR / "figures"

# Palet warna akademik bersih & konsisten (Colorblind-friendly)
PALETTE = {
    "baseline": "#C0392B",             # Merah bata
    "express_work_stealing": "#E67E22", # Oranye
    "dynamic_peak_assist": "#2980B9",   # Biru
    "hybrid_qr_express": "#1E8449",     # Hijau zamrud
}
SHORT_LABELS = {
    "baseline": "S0: Baseline\n(2 Loket FCFS)",
    "express_work_stealing": "S1: Express +\nWork-Stealing",
    "dynamic_peak_assist": "S2: Shift Jam\nPuncak (L3)",
    "hybrid_qr_express": "S3: Hybrid QR\n+ Express",
}

plt.rcParams.update(
    {
        "font.family": "DejaVu Sans",
        "font.size": 10,
        "axes.titlesize": 11.5,
        "axes.titleweight": "bold",
        "axes.labelsize": 10,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "figure.facecolor": "white",
        "axes.facecolor": "white",
        "savefig.dpi": 300,
    }
)


def _draw_box(ax, x, y, w, h, text, fc="#EAF2F8", ec="#1F4E78", lw=1.6, fontsize=9, bold=False):
    box = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle="round,pad=0.02,rounding_size=0.02",
        facecolor=fc,
        edgecolor=ec,
        linewidth=lw,
    )
    ax.add_patch(box)
    ax.text(
        x + w / 2,
        y + h / 2,
        text,
        ha="center",
        va="center",
        fontsize=fontsize,
        fontweight="bold" if bold else "normal",
        color="#1A252F",
    )


def _draw_arrow(ax, x1, y1, x2, y2, label=""):
    ax.annotate(
        "",
        xy=(x2, y2),
        xytext=(x1, y1),
        arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.5", color="#2C3E50", lw=1.5),
    )
    if label:
        mx, my = (x1 + x2) / 2, (y1 + y2) / 2
        ax.text(mx, my + 0.022, label, ha="center", va="bottom", fontsize=8, color="#34495E", fontweight="bold")


def make_fig1_conceptual_flowchart() -> None:
    fig, ax = plt.subplots(figsize=(13.2, 6.4))
    ax.set_xlim(0, 1.0)
    ax.set_ylim(0, 1.0)
    ax.axis("off")

    ax.text(
        0.5,
        0.955,
        "Model Konseptual Discrete-Event Simulation (DES) Loket Pelayanan Akademik FST UIN Jakarta",
        ha="center",
        va="center",
        fontsize=12.5,
        fontweight="bold",
        color="#1F4E78",
    )

    # Kolom 1: Arrival
    _draw_box(
        ax,
        0.015,
        0.43,
        0.19,
        0.26,
        "1. Kedatangan Mahasiswa\n(Jam Sibuk 09.00-12.00)\n\nInter-Arrival ~ Exp(2.32 mnt)\nλ = 0.431 mhs/menit",
        fc="#D6EAF8",
        ec="#1B4F72",
        fontsize=8.5,
        bold=True,
    )

    # Kolom 2: Classification
    _draw_box(
        ax,
        0.245,
        0.60,
        0.20,
        0.21,
        "Layanan Cepat (61%)\nLegalisir, Surat Aktif\nS₁ ~ Lognorm(μ=0.94, σ=0.34)\nMean = 2.72 mnt",
        fc="#E8F8F5",
        ec="#117864",
        fontsize=8.5,
    )
    _draw_box(
        ax,
        0.245,
        0.27,
        0.20,
        0.21,
        "Layanan Kompleks (39%)\nRevisi KRS, Berkas Skripsi\nS₂ ~ Gamma(α=5.74, β=1.05)\nMean = 6.04 mnt",
        fc="#FEF9E7",
        ec="#B7950B",
        fontsize=8.5,
    )
    _draw_arrow(ax, 0.205, 0.59, 0.245, 0.705)
    _draw_arrow(ax, 0.205, 0.53, 0.245, 0.375)

    # Kolom 3: 4 Skenario Disiplin & Alokasi
    _draw_box(
        ax,
        0.49,
        0.74,
        0.265,
        0.14,
        "S0 Baseline: Antrean Tunggal FCFS\n2 Loket Homogen (Utilisasi ~80.8%)",
        fc="#FADBD8",
        ec="#922B21",
        fontsize=8.4,
    )
    _draw_box(
        ax,
        0.49,
        0.55,
        0.265,
        0.14,
        "S1 Express + Work-Stealing\nLoket 1 Prioritas Cepat | Loket 2 Kompleks",
        fc="#FDEBD0",
        ec="#B9770E",
        fontsize=8.4,
    )
    _draw_box(
        ax,
        0.49,
        0.36,
        0.265,
        0.14,
        "S2 Realokasi Shift Jam Puncak\nLoket 3 Back-Office Aktif 10.00-11.30 WIB",
        fc="#D6EAF8",
        ec="#1F618D",
        fontsize=8.4,
    )
    _draw_box(
        ax,
        0.49,
        0.17,
        0.265,
        0.14,
        "S3 Hybrid QR Pra-Registrasi + Express\nReduksi Durasi (-25%/-20%) + Express Lane",
        fc="#D4EFDF",
        ec="#196F3D",
        fontsize=8.3,
        bold=True,
    )

    for y_t in [0.81, 0.62, 0.43, 0.24]:
        _draw_arrow(ax, 0.445, 0.56, 0.49, y_t)

    # Kolom 4: Output & Analisis Statistik
    _draw_box(
        ax,
        0.80,
        0.26,
        0.185,
        0.55,
        "Evaluasi & Statistik\n(30 Replikasi × 4 Skenario)\n\n• Waktu Tunggu (Wq)\n• Panjang Antrean (Lq)\n• SLA Breach (>10 mnt)\n• Utilisasi Loket (ρ)\n\nUji Statistik:\n• Verifikasi Hukum Little\n• Validasi Welch t-test\n• 95% CI, ANOVA & Tukey",
        fc="#F4F6F7",
        ec="#2C3E50",
        fontsize=8.3,
        bold=False,
    )
    for y_s in [0.81, 0.62, 0.43, 0.24]:
        _draw_arrow(ax, 0.755, y_s, 0.80, 0.535)

    # Banner catatan bawah
    ax.text(
        0.5,
        0.055,
        "Batasan Optimasi: Seluruh skenario alternatif dirancang TANPA menambah anggaran staf permanen (tetap 2 staf loket FTE).",
        ha="center",
        va="center",
        fontsize=9.5,
        style="italic",
        color="#1F4E78",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#EBF5FB", edgecolor="#AED6F1"),
    )

    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig1_conceptual_flowchart.png", bbox_inches="tight")
    plt.close()


def make_fig2_input_distributions(raw_df: pd.DataFrame, im_res: dict) -> None:
    fig, axes = plt.subplots(2, 3, figsize=(13.5, 8.2))

    ia = raw_df["waktu_antar_kedatangan_menit"].to_numpy(dtype=float)
    exp_s = raw_df.loc[raw_df["kategori_layanan"] == "Layanan Cepat", "durasi_layanan_menit"].to_numpy(dtype=float)
    cmp_s = raw_df.loc[raw_df["kategori_layanan"] == "Layanan Kompleks", "durasi_layanan_menit"].to_numpy(dtype=float)

    configs = [
        (
            ia,
            "expon",
            tuple(im_res["selected_models"]["interarrival"]["params_raw"]),
            "Waktu Antar-Kedatangan (menit)",
            f"Exponential (β = {im_res['selected_models']['interarrival']['params_readable']['scale']:.2f} mnt)\nK-S p = {im_res['selected_models']['interarrival']['ks_pvalue']:.3f}, χ² p = {im_res['selected_models']['interarrival']['chi2_pvalue']:.3f}",
            "#2980B9",
        ),
        (
            exp_s,
            "lognorm",
            tuple(im_res["selected_models"]["service_express"]["params_raw"]),
            "Durasi Layanan Cepat (menit)",
            f"Lognormal (μ = {im_res['selected_models']['service_express']['params_readable']['mu_log']:.2f}, σ = {im_res['selected_models']['service_express']['params_readable']['s_sigma']:.2f})\nK-S p = {im_res['selected_models']['service_express']['ks_pvalue']:.3f}, χ² p = {im_res['selected_models']['service_express']['chi2_pvalue']:.3f}",
            "#1E8449",
        ),
        (
            cmp_s,
            "gamma",
            tuple(im_res["selected_models"]["service_complex"]["params_raw"]),
            "Durasi Layanan Kompleks (menit)",
            f"Gamma (α = {im_res['selected_models']['service_complex']['params_readable']['a_shape']:.2f}, β = {im_res['selected_models']['service_complex']['params_readable']['scale']:.2f})\nK-S p = {im_res['selected_models']['service_complex']['ks_pvalue']:.3f}, χ² p = {im_res['selected_models']['service_complex']['chi2_pvalue']:.3f}",
            "#8E44AD",
        ),
    ]

    for col, (arr, dname, params, xlabel, subtitle, color) in enumerate(configs):
        dist = getattr(stats, dname)
        ax_top = axes[0, col]
        ax_top.hist(arr, bins=14, density=True, color=color, alpha=0.35, edgecolor=color, linewidth=1.1, label="Data Empiris")
        xs = np.linspace(max(0.01, arr.min() * 0.8), arr.max() * 1.05, 300)
        ax_top.plot(xs, dist.pdf(xs, *params), color=color, lw=2.3, label=f"Fit {dname}")
        ax_top.set_title(subtitle, fontsize=10)
        ax_top.set_xlabel(xlabel)
        ax_top.set_ylabel("Densitas Probabilitas")
        ax_top.legend(frameon=False, fontsize=8.5)
        ax_top.grid(alpha=0.25, linestyle="--")

        # Q-Q Plot
        ax_bot = axes[1, col]
        sorted_data = np.sort(arr)
        probs = (np.arange(1, len(arr) + 1) - 0.5) / len(arr)
        theo_q = dist.ppf(probs, *params)
        ax_bot.scatter(theo_q, sorted_data, s=18, color=color, alpha=0.75, label="Kuantil Data")
        lim_max = max(theo_q.max(), sorted_data.max()) * 1.05
        ax_bot.plot([0, lim_max], [0, lim_max], "k--", lw=1.4, label="Garis Ideal y = x")
        ax_bot.set_title(f"Q-Q Plot: {xlabel.split(' (')[0]}", fontsize=10)
        ax_bot.set_xlabel("Kuantil Teoretis")
        ax_bot.set_ylabel("Kuantil Empiris")
        ax_bot.legend(frameon=False, fontsize=8.5)
        ax_bot.grid(alpha=0.25, linestyle="--")

    fig.suptitle("Pemodelan Input & Uji Kecocokan Distribusi Probabilitas (N = 200 Observasi)", fontsize=13, fontweight="bold", y=0.99)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig2_input_distributions.png", bbox_inches="tight")
    plt.close()


def make_fig3_validation(raw_df: pd.DataFrame, rep_df: pd.DataFrame, stat_res: dict) -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.8))

    val = stat_res["validation_baseline_vs_empirical"]
    sim_base = rep_df[rep_df["scenario"] == "baseline"]

    # Panel kiri: Perbandingan distribusi rata-rata replikasi vs mean empiris + 95% CI
    emp_day_means = raw_df.groupby("hari")["waktu_tunggu_menit"].mean().to_numpy()
    sim_waits = sim_base["avg_wait_min"].to_numpy()

    bp = ax1.boxplot([sim_waits], positions=[1], widths=0.42, patch_artist=True, showfliers=False,
                     boxprops=dict(facecolor="#D6EAF8", color="#1F618D", lw=1.5),
                     medianprops=dict(color="#1F4E78", lw=2))
    rng = np.random.default_rng(42)
    ax1.scatter(1 + rng.normal(0, 0.05, size=len(sim_waits)), sim_waits, color="#2980B9", alpha=0.65, s=26, label="30 Replikasi SimPy")
    ax1.axhline(val["empirical_mean_wait_min"], color="#C0392B", lw=2.2, linestyle="--",
                label=f"Mean Empiris = {val['empirical_mean_wait_min']:.2f} mnt")
    ax1.axhspan(val["sim_baseline_ci95_wait"][0], val["sim_baseline_ci95_wait"][1],
                color="#85C1E9", alpha=0.22, label=f"95% CI SimPy [{val['sim_baseline_ci95_wait'][0]:.2f}, {val['sim_baseline_ci95_wait'][1]:.2f}]")
    ax1.scatter(np.full_like(emp_day_means, 1.45), emp_day_means, color="#C0392B", marker="D", s=45, label="Mean Harian Observasi")

    ax1.set_xticks([1, 1.45])
    ax1.set_xticklabels(["Simulasi Baseline\n(30 Replikasi)", "Observasi Harian\n(3 Sesi)"])
    ax1.set_ylabel("Rata-rata Waktu Tunggu Wq (menit)")
    ax1.set_title(f"Validasi Statistik Waktu Tunggu\n(One-Sample t = {val['one_sample_t_wait_stat']:.3f}, p = {val['one_sample_t_wait_pvalue']:.3f} > 0.05)")
    ax1.legend(loc="upper right", fontsize=8.2, frameon=True, facecolor="white")
    ax1.grid(axis="y", alpha=0.25, linestyle="--")

    # Panel kanan: Bar comparison Wq dan W (System Time)
    metrics = ["Waktu Tunggu (Wq)", "Waktu Total Sistem (W)"]
    emp_vals = [val["empirical_mean_wait_min"], val["empirical_mean_sys_min"]]
    sim_vals = [val["sim_baseline_mean_wait_min"], val["sim_baseline_mean_sys_min"]]
    x = np.arange(len(metrics))
    w = 0.34
    b1 = ax2.bar(x - w / 2, emp_vals, width=w, color="#C0392B", alpha=0.85, label="Observasi Lapangan (N=200)")
    b2 = ax2.bar(x + w / 2, sim_vals, width=w, color="#2980B9", alpha=0.85, label="SimPy Baseline (30 Rep)")

    for bars in (b1, b2):
        for bar in bars:
            h = bar.get_height()
            ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.18, f"{h:.2f}", ha="center", va="bottom", fontsize=9.5, fontweight="bold")

    ax2.set_xticks(x)
    ax2.set_xticklabels(metrics)
    ax2.set_ylabel("Durasi Rata-rata (menit)")
    ax2.set_ylim(0, max(emp_vals + sim_vals) * 1.22)
    ax2.set_title(f"Kesesuaian Metrik Utama Model Baseline\n(Welch t-test Pelanggan p = {val['customer_level_welch_t_pvalue']:.3f})")
    ax2.legend(frameon=False, fontsize=9)
    ax2.grid(axis="y", alpha=0.25, linestyle="--")

    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig3_validation_empirical_vs_sim.png", bbox_inches="tight")
    plt.close()


def make_fig4_scenario_comparison(sum_df: pd.DataFrame, stat_res: dict) -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.5, 5.2))

    scens = sum_df["scenario"].tolist()
    labels = [SHORT_LABELS[s] for s in scens]
    colors = [PALETTE[s] for s in scens]

    means = sum_df["avg_wait_min_mean"].to_numpy()
    hws = sum_df["avg_wait_min_ci95_hw"].to_numpy()
    reds = sum_df["wait_reduction_vs_baseline_pct"].to_numpy()

    x = np.arange(len(scens))
    bars = ax1.bar(x, means, yerr=hws, capsize=6, color=colors, alpha=0.88, error_kw=dict(ecolor="#1A252F", lw=1.6))

    for i, (bar, m, hw, red) in enumerate(zip(bars, means, hws, reds)):
        txt = f"{m:.2f} mnt" if i == 0 else f"{m:.2f} mnt\n(-{red:.1f}%)"
        ax1.text(bar.get_x() + bar.get_width() / 2, m + hw + 0.18, txt, ha="center", va="bottom", fontsize=9, fontweight="bold", color="#1A252F")

    anova = stat_res["anova_and_nonparametric"]
    ax1.set_xticks(x)
    ax1.set_xticklabels(labels, fontsize=9)
    ax1.set_ylabel("Rata-rata Waktu Tunggu Wq (menit)")
    ax1.set_ylim(0, (means + hws).max() * 1.25)
    ax1.set_title(f"Perbandingan Waktu Tunggu (95% CI Error Bars)\nANOVA F = {anova['one_way_anova_F']:.2f}, p < 0.0001 (η² = {anova['eta_squared']:.2f})")
    ax1.grid(axis="y", alpha=0.25, linestyle="--")

    # Panel kanan: SLA Breach (>10 menit) & P95 Wait Time
    sla = sum_df["pct_wait_gt_10min_mean"].to_numpy()
    p95 = sum_df["p95_wait_min_mean"].to_numpy()

    w = 0.36
    b_sla = ax2.bar(x - w / 2, sla, width=w, color="#E74C3C", alpha=0.82, label="% Antre > 10 Menit (SLA Breach)")
    b_p95 = ax2.bar(x + w / 2, p95, width=w, color="#34495E", alpha=0.82, label="Waktu Tunggu Persentil ke-95 (menit)")

    for b in b_sla:
        h = b.get_height()
        ax2.text(b.get_x() + b.get_width() / 2, h + 0.35, f"{h:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#922B21")
    for b in b_p95:
        h = b.get_height()
        ax2.text(b.get_x() + b.get_width() / 2, h + 0.35, f"{h:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#1A252F")

    ax2.set_xticks(x)
    ax2.set_xticklabels(labels, fontsize=9)
    ax2.set_ylabel("Persentase (%) / Menit")
    ax2.set_ylim(0, max(sla.max(), p95.max()) * 1.22)
    ax2.set_title("Risiko Antrean Ekstrem: Pelanggaran SLA (>10 mnt) & P95")
    ax2.legend(loc="upper right", fontsize=8.5, frameon=False)
    ax2.grid(axis="y", alpha=0.25, linestyle="--")

    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig4_scenario_wait_time_ci.png", bbox_inches="tight")
    plt.close()


def make_fig5_queue_timeseries(ts_df: pd.DataFrame) -> None:
    fig, ax = plt.subplots(figsize=(11.2, 4.8))

    t = ts_df["minute"].to_numpy()
    ax.axvspan(60, 150, color="#D6EAF8", alpha=0.35, label="Jendela Bantuan Jam Puncak S2 (10.00-11.30 WIB)")

    styles = {
        "baseline": ("S0: Baseline (2 Loket FCFS)", "-", 2.3),
        "express_work_stealing": ("S1: Express Lane + Work-Stealing", "--", 2.0),
        "dynamic_peak_assist": ("S2: Realokasi Shift Jam Puncak (L3)", "-.", 2.2),
        "hybrid_qr_express": ("S3: Hybrid QR Pra-Registrasi + Express", "-", 2.6),
    }

    for scen, (lbl, ls, lw) in styles.items():
        ax.plot(t, ts_df[f"{scen}_mean_q"], label=lbl, color=PALETTE[scen], linestyle=ls, linewidth=lw)

    ax.set_xlabel("Waktu Simulasi Jam Sibuk (menit sejak 09.00 WIB)")
    ax.set_ylabel("Rata-rata Panjang Antrean Lq(t) (mahasiswa)")
    ax.set_title("Dinamika Panjang Antrean Sepanjang Jam Sibuk 09.00-12.00 WIB (Rata-rata 30 Replikasi)")
    ax.set_xlim(0, 180)
    ax.set_xticks([0, 30, 60, 90, 120, 150, 180])
    ax.set_xticklabels(["09:00\n(0)", "09:30\n(30)", "10:00\n(60)", "10:30\n(90)", "11:00\n(120)", "11:30\n(150)", "12:00\n(180)"])
    ax.legend(loc="upper left", fontsize=8.8, frameon=True, facecolor="white")
    ax.grid(alpha=0.25, linestyle="--")

    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig5_queue_dynamics_timeseries.png", bbox_inches="tight")
    plt.close()


def make_fig6_utilization_and_breakdown(sum_df: pd.DataFrame) -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 4.9))

    scens = sum_df["scenario"].tolist()
    labels = [SHORT_LABELS[s] for s in scens]
    x = np.arange(len(scens))
    w = 0.35

    w_exp = sum_df["avg_wait_express_min_mean"].to_numpy()
    w_cmp = sum_df["avg_wait_complex_min_mean"].to_numpy()

    b1 = ax1.bar(x - w / 2, w_exp, width=w, color="#16A085", alpha=0.88, label="Layanan Cepat (61%)")
    b2 = ax1.bar(x + w / 2, w_cmp, width=w, color="#8E44AD", alpha=0.85, label="Layanan Kompleks (39%)")

    for b in list(b1) + list(b2):
        h = b.get_height()
        ax1.text(b.get_x() + b.get_width() / 2, h + 0.12, f"{h:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")

    ax1.set_xticks(x)
    ax1.set_xticklabels(labels, fontsize=9)
    ax1.set_ylabel("Rata-rata Waktu Tunggu (menit)")
    ax1.set_ylim(0, max(w_exp.max(), w_cmp.max()) * 1.22)
    ax1.set_title("Waktu Tunggu per Kategori Layanan\n(Efek Eliminasi Head-of-Line Blocking)")
    ax1.legend(frameon=False, fontsize=9)
    ax1.grid(axis="y", alpha=0.25, linestyle="--")

    # Panel kanan: Utilisasi staf permanen
    utils = sum_df["avg_utilization_perm_pct_mean"].to_numpy()
    colors = [PALETTE[s] for s in scens]
    bu = ax2.bar(x, utils, width=0.52, color=colors, alpha=0.88)
    ax2.axhline(85.0, color="#C0392B", linestyle="--", lw=1.6, label="Ambang Beban Tinggi (85%)")
    for b in bu:
        h = b.get_height()
        ax2.text(b.get_x() + b.get_width() / 2, h - 6.5, f"{h:.1f}%", ha="center", va="center", fontsize=10, fontweight="bold", color="white")

    ax2.set_xticks(x)
    ax2.set_xticklabels(labels, fontsize=9)
    ax2.set_ylabel("Utilisasi Rata-rata Loket Permanen (%)")
    ax2.set_ylim(0, 105)
    ax2.set_title("Beban Kerja Staf Loket Permanen (Loket 1 & 2)")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.8)
    ax2.grid(axis="y", alpha=0.25, linestyle="--")

    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig6_utilization_and_breakdown.png", bbox_inches="tight")
    plt.close()


def generate_all_charts() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    raw_df = pd.read_csv(DATA_DIR / "raw_antrean_loket_akademik.csv")
    rep_df = pd.read_csv(OUTPUT_DIR / "replications_summary.csv")
    sum_df = pd.read_csv(OUTPUT_DIR / "scenario_comparison_ci.csv")
    ts_df = pd.read_csv(OUTPUT_DIR / "queue_timeseries_avg.csv")
    with open(OUTPUT_DIR / "input_modeling_results.json", "r", encoding="utf-8") as f:
        im_res = json.load(f)
    with open(OUTPUT_DIR / "statistical_tests.json", "r", encoding="utf-8") as f:
        stat_res = json.load(f)

    make_fig1_conceptual_flowchart()
    make_fig2_input_distributions(raw_df, im_res)
    make_fig3_validation(raw_df, rep_df, stat_res)
    make_fig4_scenario_comparison(sum_df, stat_res)
    make_fig5_queue_timeseries(ts_df)
    make_fig6_utilization_and_breakdown(sum_df)
    print(f"Semua 6 grafik berhasil dibuat di {FIG_DIR}")


if __name__ == "__main__":
    generate_all_charts()
