"""Unit & integration test untuk memverifikasi model DES SimPy dan Input Modeling."""

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))

from input_modeling import run_input_modeling
from simulation_model import InputParameters, run_single_simulation


def _get_params() -> InputParameters:
    im = run_input_modeling(ROOT / "data" / "raw_antrean_loket_akademik.csv")
    return InputParameters(
        interarrival_scale=float(im["selected_models"]["interarrival"]["params_readable"]["scale"]),
        p_express=float(im["p_express"]),
        express_dist=str(im["selected_models"]["service_express"]["distribution"]),
        express_params=tuple(im["selected_models"]["service_express"]["params_raw"]),
        complex_dist=str(im["selected_models"]["service_complex"]["distribution"]),
        complex_params=tuple(im["selected_models"]["service_complex"]["params_raw"]),
        session_duration=180.0,
    )


def test_littles_law_all_scenarios():
    params = _get_params()
    for scen in ["baseline", "express_work_stealing", "dynamic_peak_assist", "hybrid_qr_express"]:
        res = run_single_simulation(params, scenario=scen, seed=4100)
        assert res["n_served"] > 30
        assert res["littles_law_L_abs_err"] < 1e-10
        assert res["littles_law_Lq_abs_err"] < 1e-10


def test_crn_determinism():
    params = _get_params()
    r1 = run_single_simulation(params, scenario="baseline", seed=4200)
    r2 = run_single_simulation(params, scenario="baseline", seed=4200)
    assert r1["avg_wait_min"] == r2["avg_wait_min"]
    assert r1["n_served"] == r2["n_served"]


def test_hybrid_qr_reduces_wait_vs_baseline():
    params = _get_params()
    base = run_single_simulation(params, scenario="baseline", seed=4500)
    hyb = run_single_simulation(params, scenario="hybrid_qr_express", seed=4500)
    assert hyb["avg_wait_min"] < base["avg_wait_min"]
