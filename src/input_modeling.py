"""
Input Modeling & Goodness-of-Fit Analysis untuk data empiris sistem antrean
Loket Pelayanan Akademik FST UIN Syarif Hidayatullah Jakarta.

Melakukan fitting Maximum Likelihood Estimation (MLE) untuk variabel:
1. Waktu Antar-Kedatangan (Inter-Arrival Time)
2. Durasi Layanan Cepat (Express Service Time)
3. Durasi Layanan Kompleks (Complex Service Time)

Uji kecocokan menggunakan Kolmogorov-Smirnov (K-S), Chi-Square (chi^2),
serta kriteria informasi AIC dan BIC.
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"
OUTPUT_DIR = PROJECT_ROOT / "outputs"


def _chi_square_gof(data: np.ndarray, dist: stats.rv_continuous, params: tuple, n_est_params: int) -> tuple[float, float, int]:
    """Hitung uji Chi-Square Goodness-of-Fit dengan bin kuantil berfrekuensi >= 5."""
    n = len(data)
    n_bins = max(5, min(10, int(n // 15)))
    # Gunakan kuantil distribusi teoretis agar probabilitas tiap bin sama (= 1 / n_bins)
    quantiles = np.linspace(0.0, 1.0, n_bins + 1)
    edges = dist.ppf(quantiles, *params)
    edges[0] = -np.inf
    edges[-1] = np.inf
    observed, _ = np.histogram(data, bins=edges)
    expected = np.full(n_bins, n / n_bins, dtype=float)

    # Gabungkan bin jika masih ada yang < 5 (standar konservatif)
    while np.any(expected < 5) and len(expected) > 3:
        observed[-2] += observed[-1]
        expected[-2] += expected[-1]
        observed = observed[:-1]
        expected = expected[:-1]

    chi2_stat = float(np.sum((observed - expected) ** 2 / expected))
    dof = max(1, len(observed) - 1 - n_est_params)
    p_val = float(1.0 - stats.chi2.cdf(chi2_stat, dof))
    return chi2_stat, p_val, dof


def fit_candidate_distributions(data: np.ndarray, candidates: list[str]) -> list[dict]:
    """Fit beberapa kandidat distribusi kontinu dengan loc=0 (kecuali Normal)."""
    results = []
    n = len(data)

    for dist_name in candidates:
        dist = getattr(stats, dist_name)
        if dist_name == "norm":
            params = dist.fit(data)
            n_free = 2
            param_dict = {"loc": round(float(params[0]), 4), "scale": round(float(params[1]), 4)}
        elif dist_name == "expon":
            params = dist.fit(data, floc=0)
            n_free = 1
            param_dict = {"loc": 0.0, "scale": round(float(params[1]), 4), "rate_lambda": round(float(1.0 / params[1]), 4)}
        elif dist_name == "lognorm":
            params = dist.fit(data, floc=0)
            n_free = 2
            param_dict = {
                "s_sigma": round(float(params[0]), 4),
                "loc": 0.0,
                "scale": round(float(params[2]), 4),
                "mu_log": round(float(np.log(params[2])), 4),
            }
        elif dist_name == "gamma":
            params = dist.fit(data, floc=0)
            n_free = 2
            param_dict = {"a_shape": round(float(params[0]), 4), "loc": 0.0, "scale": round(float(params[2]), 4)}
        elif dist_name == "weibull_min":
            params = dist.fit(data, floc=0)
            n_free = 2
            param_dict = {"c_shape": round(float(params[0]), 4), "loc": 0.0, "scale": round(float(params[2]), 4)}
        else:
            params = dist.fit(data)
            n_free = len(params)
            param_dict = {"params": [round(float(p), 4) for p in params]}

        # K-S Test
        ks_stat, ks_p = stats.kstest(data, dist_name, args=params)
        # Chi-Square Test
        chi2_stat, chi2_p, chi2_dof = _chi_square_gof(data, dist, params, n_free)
        # Log-Likelihood, AIC, BIC
        ll = float(np.sum(dist.logpdf(data, *params)))
        aic = float(2 * n_free - 2 * ll)
        bic = float(n_free * np.log(n) - 2 * ll)

        results.append(
            {
                "distribution": dist_name,
                "params_raw": [float(p) for p in params],
                "params_readable": param_dict,
                "ks_stat": round(float(ks_stat), 4),
                "ks_pvalue": round(float(ks_p), 4),
                "chi2_stat": round(float(chi2_stat), 4),
                "chi2_dof": int(chi2_dof),
                "chi2_pvalue": round(float(chi2_p), 4),
                "log_likelihood": round(ll, 2),
                "aic": round(aic, 2),
                "bic": round(bic, 2),
                "fit_valid_alpha_0_05": bool(ks_p > 0.05 and chi2_p > 0.05),
            }
        )

    results.sort(key=lambda r: r["aic"])
    return results


def run_input_modeling(csv_path: Path | None = None) -> dict:
    """Jalankan analisis input modeling lengkap dan simpan ke data/input_modeling_gof_summary.csv."""
    if csv_path is None:
        csv_path = DATA_DIR / "raw_antrean_loket_akademik.csv"
    df = pd.read_csv(csv_path)

    ia = df["waktu_antar_kedatangan_menit"].to_numpy(dtype=float)
    srv_express = df.loc[df["kategori_layanan"] == "Layanan Cepat", "durasi_layanan_menit"].to_numpy(dtype=float)
    srv_complex = df.loc[df["kategori_layanan"] == "Layanan Kompleks", "durasi_layanan_menit"].to_numpy(dtype=float)
    srv_all = df["durasi_layanan_menit"].to_numpy(dtype=float)

    ia_fits = fit_candidate_distributions(ia, ["expon", "gamma", "weibull_min", "lognorm"])
    exp_fits = fit_candidate_distributions(srv_express, ["lognorm", "gamma", "weibull_min", "norm"])
    cmp_fits = fit_candidate_distributions(srv_complex, ["gamma", "weibull_min", "lognorm", "norm"])

    # Pilih distribusi terbaik per variabel (utamakan yang lolos K-S & Chi2 p>=0.10, lalu AIC terendah)
    def pick_best(fits: list[dict], preferred_if_close: str | None = None) -> dict:
        robust = [f for f in fits if f["ks_pvalue"] >= 0.10 and f["chi2_pvalue"] >= 0.10]
        valid = robust if robust else [f for f in fits if f["fit_valid_alpha_0_05"]]
        pool = valid if valid else fits
        if preferred_if_close:
            for f in pool:
                if f["distribution"] == preferred_if_close and abs(f["aic"] - pool[0]["aic"]) < 4.0:
                    return f
        return pool[0]

    best_ia = pick_best(ia_fits, preferred_if_close="expon")
    best_exp = pick_best(exp_fits, preferred_if_close="lognorm")
    best_cmp = pick_best(cmp_fits, preferred_if_close="gamma")

    # Anderson-Darling khusus Exponential untuk Inter-Arrival
    ad_exp = stats.anderson(ia, dist="expon")

    summary_rows = []
    for var_label, fits in [
        ("Waktu Antar-Kedatangan", ia_fits),
        ("Durasi Layanan Cepat", exp_fits),
        ("Durasi Layanan Kompleks", cmp_fits),
    ]:
        for rank, f in enumerate(fits, start=1):
            summary_rows.append(
                {
                    "variabel": var_label,
                    "peringkat_aic": rank,
                    "distribusi": f["distribution"],
                    "parameter": json.dumps(f["params_readable"]),
                    "ks_statistic": f["ks_stat"],
                    "ks_pvalue": f["ks_pvalue"],
                    "chi2_statistic": f["chi2_stat"],
                    "chi2_dof": f["chi2_dof"],
                    "chi2_pvalue": f["chi2_pvalue"],
                    "aic": f["aic"],
                    "bic": f["bic"],
                    "valid_alpha_0_05": f["fit_valid_alpha_0_05"],
                }
            )

    gof_df = pd.DataFrame(summary_rows)
    gof_df.to_csv(DATA_DIR / "input_modeling_gof_summary.csv", index=False, encoding="utf-8")

    # Ringkasan deskriptif & parameter terpilih untuk simulasi
    p_express = float((df["kategori_layanan"] == "Layanan Cepat").mean())
    result = {
        "n_observations": int(len(df)),
        "p_express": round(p_express, 4),
        "p_complex": round(1.0 - p_express, 4),
        "empirical_stats": {
            "interarrival": {"mean": round(float(ia.mean()), 4), "std": round(float(ia.std(ddof=1)), 4), "cv2": round(float((ia.std(ddof=1) / ia.mean()) ** 2), 4)},
            "service_express": {"n": int(len(srv_express)), "mean": round(float(srv_express.mean()), 4), "std": round(float(srv_express.std(ddof=1)), 4)},
            "service_complex": {"n": int(len(srv_complex)), "mean": round(float(srv_complex.mean()), 4), "std": round(float(srv_complex.std(ddof=1)), 4)},
            "service_all": {"mean": round(float(srv_all.mean()), 4), "std": round(float(srv_all.std(ddof=1)), 4), "cv2": round(float((srv_all.std(ddof=1) / srv_all.mean()) ** 2), 4)},
            "wait_time": {
                "mean": round(float(df["waktu_tunggu_menit"].mean()), 4),
                "std": round(float(df["waktu_tunggu_menit"].std(ddof=1)), 4),
                "median": round(float(df["waktu_tunggu_menit"].median()), 4),
                "max": round(float(df["waktu_tunggu_menit"].max()), 4),
                "p95": round(float(np.percentile(df["waktu_tunggu_menit"], 95)), 4),
                "express_mean": round(float(df.loc[df["kategori_layanan"] == "Layanan Cepat", "waktu_tunggu_menit"].mean()), 4),
                "complex_mean": round(float(df.loc[df["kategori_layanan"] == "Layanan Kompleks", "waktu_tunggu_menit"].mean()), 4),
            },
            "system_time": {
                "mean": round(float(df["waktu_dalam_sistem_menit"].mean()), 4),
                "std": round(float(df["waktu_dalam_sistem_menit"].std(ddof=1)), 4),
            },
        },
        "anderson_darling_expon_ia": {
            "statistic": round(float(ad_exp.statistic), 4),
            "critical_5pct": round(float(ad_exp.critical_values[2]), 4),
            "accepted_5pct": bool(ad_exp.statistic < ad_exp.critical_values[2]),
        },
        "selected_models": {
            "interarrival": best_ia,
            "service_express": best_exp,
            "service_complex": best_cmp,
        },
        "all_candidates": {
            "interarrival": ia_fits,
            "service_express": exp_fits,
            "service_complex": cmp_fits,
        },
    }

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with open(OUTPUT_DIR / "input_modeling_results.json", "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)

    return result


if __name__ == "__main__":
    res = run_input_modeling()
    print("=== EMPIRICAL STATS ===")
    print(json.dumps(res["empirical_stats"], indent=2))
    print("\n=== SELECTED DISTRIBUTIONS ===")
    for k, v in res["selected_models"].items():
        print(f"{k}: {v['distribution']} | params={v['params_readable']} | KS p={v['ks_pvalue']} | Chi2 p={v['chi2_pvalue']} | AIC={v['aic']}")
    print("\n=== ANDERSON-DARLING EXPON (INTER-ARRIVAL) ===")
    print(res["anderson_darling_expon_ia"])
