"""
Eksekutor Eksperimen Simulasi (30 Replikasi x 4 Skenario = 120 Run),
Verifikasi & Validasi (V&V), 95% Confidence Interval, dan Uji Hipotesis
(Paired/Welch t-test, One-Way ANOVA, Tukey HSD Post-Hoc).
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats

from input_modeling import run_input_modeling
from simulation_model import (
    CounterQueueDES,
    InputParameters,
    SCENARIO_LABELS,
    ScenarioType,
    generate_crn_arrivals,
    run_single_simulation,
)


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"
OUTPUT_DIR = PROJECT_ROOT / "outputs"

SCENARIOS: list[ScenarioType] = [
    "baseline",
    "express_work_stealing",
    "dynamic_peak_assist",
    "hybrid_qr_express",
]


def _ci95(arr: np.ndarray) -> tuple[float, float, float, float]:
    """Kembalikan (mean, std, half_width_95, ci_low, ci_high) via tuple(mean, std, hw, lo, hi)."""
    n = len(arr)
    mean = float(np.mean(arr))
    std = float(np.std(arr, ddof=1)) if n > 1 else 0.0
    se = std / np.sqrt(n) if n > 0 else 0.0
    t_crit = float(stats.t.ppf(0.975, df=n - 1)) if n > 1 else 0.0
    hw = t_crit * se
    return mean, std, hw, mean - hw, mean + hw


def analytical_queue_reference(lam: float, mean_s: float, cv2_s: float, c: int = 2) -> dict:
    """
    Hitung referensi analitik M/M/c (Erlang-C) dan aproksimasi Kingman G/G/c
    untuk verifikasi konseptual model Baseline.
    """
    mu = 1.0 / mean_s
    rho = lam / (c * mu)
    a = lam / mu  # offered load

    # Erlang-C untuk c server
    sum_terms = sum((a ** k) / np.math.factorial(k) if hasattr(np, "math") else (a ** k) / float(np.prod(range(1, k + 1)) or 1) for k in range(c))
    import math
    sum_terms = sum((a ** k) / math.factorial(k) for k in range(c))
    last_term = ((a ** c) / math.factorial(c)) * (1.0 / (1.0 - rho))
    p0 = 1.0 / (sum_terms + last_term)
    p_wait = last_term * p0

    # M/M/2 metrics
    wq_mmc = p_wait / (c * mu - lam)
    lq_mmc = lam * wq_mmc
    w_mmc = wq_mmc + mean_s
    l_mmc = lam * w_mmc

    # Allen-Cunneen G/G/c approximation (dengan CV_A^2 = 1 untuk Poisson arrivals)
    cv2_a = 1.0
    wq_ggc = wq_mmc * ((cv2_a + cv2_s) / 2.0)
    lq_ggc = lam * wq_ggc
    w_ggc = wq_ggc + mean_s
    l_ggc = lam * w_ggc

    return {
        "lambda_per_min": round(lam, 4),
        "mean_service_min": round(mean_s, 4),
        "rho": round(rho, 4),
        "mmc_erlang_c_pwait": round(p_wait, 4),
        "mmc_Wq_min": round(wq_mmc, 4),
        "mmc_Lq": round(lq_mmc, 4),
        "mmc_W_min": round(w_mmc, 4),
        "mmc_L": round(l_mmc, 4),
        "ggc_allen_cunneen_Wq_min": round(wq_ggc, 4),
        "ggc_allen_cunneen_Lq": round(lq_ggc, 4),
        "ggc_allen_cunneen_W_min": round(w_ggc, 4),
        "ggc_allen_cunneen_L": round(l_ggc, 4),
    }


def run_all_experiments(n_replications: int = 30, base_seed: int = 4000) -> dict:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    im_res = run_input_modeling()

    # Ekstrak parameter terbaik dari Input Modeling
    ia_sel = im_res["selected_models"]["interarrival"]
    exp_sel = im_res["selected_models"]["service_express"]
    cmp_sel = im_res["selected_models"]["service_complex"]

    params = InputParameters(
        interarrival_scale=float(ia_sel["params_readable"]["scale"]),
        p_express=float(im_res["p_express"]),
        express_dist=str(exp_sel["distribution"]),
        express_params=tuple(exp_sel["params_raw"]),
        complex_dist=str(cmp_sel["distribution"]),
        complex_params=tuple(cmp_sel["params_raw"]),
        session_duration=180.0,
    )

    # Jalankan 30 replikasi x 4 skenario
    rep_rows: list[dict] = []
    timeseries_store: dict[str, list[list[tuple[float, int]]]] = {s: [] for s in SCENARIOS}

    for rep in range(1, n_replications + 1):
        seed = base_seed + rep * 100
        for scen in SCENARIOS:
            res = run_single_simulation(
                params=params,
                scenario=scen,
                seed=seed,
                sample_timeseries=True,
                record_trace=(rep == 1 and scen == "baseline"),
            )
            ts = res.pop("timeseries")
            timeseries_store[scen].append(ts)
            if "trace" in res:
                trace_rep1 = res.pop("trace")
                pd.DataFrame(trace_rep1[:25]).to_csv(OUTPUT_DIR / "verification_trace_sample.csv", index=False)

            res["replication"] = rep
            res["seed"] = seed
            rep_rows.append(res)

    rep_df = pd.DataFrame(rep_rows)
    rep_df.to_csv(OUTPUT_DIR / "replications_summary.csv", index=False, encoding="utf-8")

    # Simpan time-series rata-rata antrean per menit (rata-rata lintas 30 replikasi per skenario)
    ts_records = []
    times = [pt[0] for pt in timeseries_store["baseline"][0]]
    for t_idx, t_val in enumerate(times):
        row = {"minute": t_val}
        for scen in SCENARIOS:
            vals = [timeseries_store[scen][r][t_idx][1] for r in range(n_replications)]
            row[f"{scen}_mean_q"] = round(float(np.mean(vals)), 4)
            row[f"{scen}_p90_q"] = round(float(np.percentile(vals, 90)), 4)
        ts_records.append(row)
    pd.DataFrame(ts_records).to_csv(OUTPUT_DIR / "queue_timeseries_avg.csv", index=False)

    # Rekapitulasi 95% CI per skenario
    metrics_to_summarize = [
        "avg_wait_min",
        "avg_wait_express_min",
        "avg_wait_complex_min",
        "p95_wait_min",
        "max_wait_min",
        "avg_system_time_min",
        "avg_queue_len_lq",
        "max_queue_len",
        "pct_wait_gt_10min",
        "avg_utilization_perm_pct",
    ]
    baseline_wq_mean = float(rep_df.loc[rep_df["scenario"] == "baseline", "avg_wait_min"].mean())

    summary_rows = []
    for scen in SCENARIOS:
        sub = rep_df[rep_df["scenario"] == scen]
        row = {
            "scenario": scen,
            "scenario_label": SCENARIO_LABELS[scen],
            "n_replications": n_replications,
            "avg_n_served": round(float(sub["n_served"].mean()), 2),
        }
        for m in metrics_to_summarize:
            mean, std, hw, lo, hi = _ci95(sub[m].to_numpy(dtype=float))
            row[f"{m}_mean"] = round(mean, 4)
            row[f"{m}_std"] = round(std, 4)
            row[f"{m}_ci95_hw"] = round(hw, 4)
            row[f"{m}_ci95_lo"] = round(lo, 4)
            row[f"{m}_ci95_hi"] = round(hi, 4)
        row["wait_reduction_vs_baseline_pct"] = round(
            ((baseline_wq_mean - row["avg_wait_min_mean"]) / baseline_wq_mean) * 100.0, 2
        )
        summary_rows.append(row)

    summary_df = pd.DataFrame(summary_rows)
    summary_df.to_csv(OUTPUT_DIR / "scenario_comparison_ci.csv", index=False, encoding="utf-8")

    # ================= VERIFICATION & VALIDATION =================
    # 1. Little's Law Verification
    max_L_err = float(rep_df["littles_law_L_abs_err"].max())
    max_Lq_err = float(rep_df["littles_law_Lq_abs_err"].max())

    # 2. Analytical M/M/2 & Kingman G/G/2 reference
    lam_emp = 1.0 / float(ia_sel["params_readable"]["scale"])
    mean_s_emp = float(im_res["empirical_stats"]["service_all"]["mean"])
    cv2_s_emp = float(im_res["empirical_stats"]["service_all"]["cv2"])
    analytical_ref = analytical_queue_reference(lam_emp, mean_s_emp, cv2_s_emp, c=2)

    # 3. Validasi terhadap data empiris (Baseline 30 replikasi vs observasi N=200)
    raw_df = pd.read_csv(DATA_DIR / "raw_antrean_loket_akademik.csv")
    emp_waits = raw_df["waktu_tunggu_menit"].to_numpy(dtype=float)
    emp_sys = raw_df["waktu_dalam_sistem_menit"].to_numpy(dtype=float)

    sim_base_waits = rep_df.loc[rep_df["scenario"] == "baseline", "avg_wait_min"].to_numpy(dtype=float)
    sim_base_sys = rep_df.loc[rep_df["scenario"] == "baseline", "avg_system_time_min"].to_numpy(dtype=float)

    # One-sample t-test: membandingkan mean 30 replikasi simulasi vs mean observasi empiris
    t_val_wait, p_val_wait = stats.ttest_1samp(sim_base_waits, popmean=float(emp_waits.mean()))
    t_val_sys, p_val_sys = stats.ttest_1samp(sim_base_sys, popmean=float(emp_sys.mean()))

    # Juga kumpulkan waktu tunggu level pelanggan pada 3 replikasi pertama (~230 pelanggan)
    # untuk Welch two-sample t-test langsung vs 200 observasi pelanggan empiris
    pooled_sim_waits = []
    for r in range(1, 4):
        jobs_r = generate_crn_arrivals(params, seed=base_seed + r * 100)
        sim_r = CounterQueueDES(jobs_r, scenario="baseline", session_duration=180.0)
        sim_r.run()
        pooled_sim_waits.extend([j.start_time - j.arrival_time for j in sim_r.completed_jobs])
    pooled_sim_arr = np.array(pooled_sim_waits, dtype=float)
    welch_val_t, welch_val_p = stats.ttest_ind(emp_waits, pooled_sim_arr, equal_var=False)

    # ================= HYPOTHESIS TESTING ANTAR SKENARIO =================
    groups_wq = [rep_df.loc[rep_df["scenario"] == s, "avg_wait_min"].to_numpy(dtype=float) for s in SCENARIOS]
    f_stat, anova_p = stats.f_oneway(*groups_wq)
    kw_stat, kw_p = stats.kruskal(*groups_wq)
    levene_stat, levene_p = stats.levene(*groups_wq)

    # Effect size Eta-squared untuk ANOVA
    grand_mean = float(np.concatenate(groups_wq).mean())
    ss_between = sum(len(g) * ((float(g.mean()) - grand_mean) ** 2) for g in groups_wq)
    ss_total = sum(float(np.sum((g - grand_mean) ** 2)) for g in groups_wq)
    eta_sq = float(ss_between / ss_total) if ss_total > 0 else 0.0

    # Tukey HSD Post-Hoc
    tukey = stats.tukey_hsd(*groups_wq)
    tukey_pairs = []
    for i in range(len(SCENARIOS)):
        for j in range(i + 1, len(SCENARIOS)):
            ci = tukey.confidence_interval(confidence_level=0.95)
            tukey_pairs.append(
                {
                    "pair": f"{SCENARIOS[i]} vs {SCENARIOS[j]}",
                    "mean_diff_min": round(float(groups_wq[i].mean() - groups_wq[j].mean()), 4),
                    "statistic": round(float(tukey.statistic[i, j]), 4),
                    "pvalue": float(tukey.pvalue[i, j]),
                    "ci95_lo": round(float(ci.low[i, j]), 4),
                    "ci95_hi": round(float(ci.high[i, j]), 4),
                    "significant_alpha_0_05": bool(tukey.pvalue[i, j] < 0.05),
                }
            )

    # Paired & Welch t-test masing-masing skenario vs Baseline
    pairwise_vs_base = []
    base_arr = groups_wq[0]
    for idx in range(1, len(SCENARIOS)):
        scen_name = SCENARIOS[idx]
        alt_arr = groups_wq[idx]
        diff = base_arr - alt_arr
        paired_t, paired_p = stats.ttest_rel(base_arr, alt_arr)
        welch_t, welch_p = stats.ttest_ind(base_arr, alt_arr, equal_var=False)
        cohen_d_paired = float(diff.mean() / diff.std(ddof=1))
        pairwise_vs_base.append(
            {
                "comparison": f"baseline vs {scen_name}",
                "mean_diff_min": round(float(diff.mean()), 4),
                "reduction_pct": round(float((diff.mean() / base_arr.mean()) * 100.0), 2),
                "paired_t_stat": round(float(paired_t), 4),
                "paired_pvalue": float(paired_p),
                "welch_t_stat": round(float(welch_t), 4),
                "welch_pvalue": float(welch_p),
                "cohens_d_paired": round(cohen_d_paired, 4),
            }
        )

    stats_report = {
        "experiment_config": {
            "n_replications": n_replications,
            "session_duration_min": 180.0,
            "total_runs": n_replications * len(SCENARIOS),
            "common_random_numbers": True,
        },
        "verification": {
            "littles_law_max_L_abs_err": max_L_err,
            "littles_law_max_Lq_abs_err": max_Lq_err,
            "littles_law_verified": bool(max_L_err < 1e-6 and max_Lq_err < 1e-6),
            "analytical_steady_state_reference": analytical_ref,
        },
        "validation_baseline_vs_empirical": {
            "empirical_mean_wait_min": round(float(emp_waits.mean()), 4),
            "empirical_std_wait_min": round(float(emp_waits.std(ddof=1)), 4),
            "sim_baseline_mean_wait_min": round(float(sim_base_waits.mean()), 4),
            "sim_baseline_ci95_wait": [round(float(_ci95(sim_base_waits)[3]), 4), round(float(_ci95(sim_base_waits)[4]), 4)],
            "rel_diff_wait_pct": round(float(abs(sim_base_waits.mean() - emp_waits.mean()) / emp_waits.mean() * 100.0), 2),
            "one_sample_t_wait_stat": round(float(t_val_wait), 4),
            "one_sample_t_wait_pvalue": round(float(p_val_wait), 4),
            "empirical_mean_sys_min": round(float(emp_sys.mean()), 4),
            "sim_baseline_mean_sys_min": round(float(sim_base_sys.mean()), 4),
            "one_sample_t_sys_stat": round(float(t_val_sys), 4),
            "one_sample_t_sys_pvalue": round(float(p_val_sys), 4),
            "customer_level_welch_t_stat": round(float(welch_val_t), 4),
            "customer_level_welch_t_pvalue": round(float(welch_val_p), 4),
            "validation_passed_alpha_0_05": bool(p_val_wait > 0.05 and welch_val_p > 0.05),
        },
        "anova_and_nonparametric": {
            "one_way_anova_F": round(float(f_stat), 4),
            "one_way_anova_pvalue": float(anova_p),
            "eta_squared": round(eta_sq, 4),
            "kruskal_wallis_H": round(float(kw_stat), 4),
            "kruskal_wallis_pvalue": float(kw_p),
            "levene_variance_F": round(float(levene_stat), 4),
            "levene_variance_pvalue": round(float(levene_p), 4),
        },
        "tukey_hsd_posthoc": tukey_pairs,
        "pairwise_vs_baseline": pairwise_vs_base,
    }

    with open(OUTPUT_DIR / "statistical_tests.json", "w", encoding="utf-8") as f:
        json.dump(stats_report, f, indent=2, ensure_ascii=False)

    return stats_report


if __name__ == "__main__":
    rep = run_all_experiments()
    print("=== VERIFICATION ===")
    print(json.dumps(rep["verification"], indent=2))
    print("\n=== VALIDATION ===")
    print(json.dumps(rep["validation_baseline_vs_empirical"], indent=2))
    print("\n=== ANOVA & PAIRWISE ===")
    print(json.dumps(rep["anova_and_nonparametric"], indent=2))
    print(json.dumps(rep["pairwise_vs_baseline"], indent=2))
    print("\n=== SCENARIO SUMMARY ===")
    df_sum = pd.read_csv(OUTPUT_DIR / "scenario_comparison_ci.csv")
    print(
        df_sum[
            [
                "scenario",
                "avg_wait_min_mean",
                "avg_wait_min_ci95_lo",
                "avg_wait_min_ci95_hi",
                "avg_wait_express_min_mean",
                "avg_wait_complex_min_mean",
                "avg_queue_len_lq_mean",
                "pct_wait_gt_10min_mean",
                "avg_utilization_perm_pct_mean",
                "wait_reduction_vs_baseline_pct",
            ]
        ].to_string(index=False)
    )
