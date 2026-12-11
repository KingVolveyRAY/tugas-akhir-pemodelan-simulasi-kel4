"""
Core Discrete-Event Simulation (DES) Engine menggunakan SimPy
untuk Sistem Antrean Loket Pelayanan Akademik FST UIN Syarif Hidayatullah Jakarta.

Mendukung 4 konfigurasi skenario (tanpa penambahan staf permanen):
1. baseline             : 2 Loket paralel FCFS (kondisi eksisting)
2. express_work_stealing: 2 Loket dengan jalur prioritas Ekspres (Loket 1) &
                          Kompleks (Loket 2) + mekanisme Work-Stealing saat idle
3. dynamic_peak_assist  : 2 Loket FCFS + 1 Loket Bantuan Internal (staf back-office)
                          aktif sementara hanya pada jam puncak (menit 60 - 150)
4. hybrid_qr_express    : Pra-registrasi QR Kiosk (reduksi waktu input 25% Cepat /
                          20% Kompleks) + jalur Express Work-Stealing (2 Loket)
"""

from __future__ import annotations

from collections import deque
from dataclasses import dataclass
from typing import Literal
import numpy as np
from scipy import stats
import simpy


ScenarioType = Literal[
    "baseline",
    "express_work_stealing",
    "dynamic_peak_assist",
    "hybrid_qr_express",
]

SCENARIO_LABELS = {
    "baseline": "S0: Baseline (2 Loket FCFS)",
    "express_work_stealing": "S1: Express Lane + Work-Stealing",
    "dynamic_peak_assist": "S2: Realokasi Shift Jam Puncak",
    "hybrid_qr_express": "S3: Hybrid QR Pra-Registrasi + Express",
}


@dataclass
class InputParameters:
    """Parameter distribusi hasil Input Modeling (MLE)."""
    interarrival_scale: float
    p_express: float
    express_dist: str
    express_params: tuple[float, ...]
    complex_dist: str
    complex_params: tuple[float, ...]
    session_duration: float = 180.0


@dataclass
class StudentJob:
    student_id: int
    arrival_time: float
    category: str  # "Layanan Cepat" | "Layanan Kompleks"
    base_service_time: float
    service_time: float = 0.0
    start_time: float = 0.0
    finish_time: float = 0.0
    counter_id: int = 0


def _sample_from_fitted(dist_name: str, params: tuple[float, ...], u: float) -> float:
    """Inverse-transform sampling (PPF) agar mendukung Common Random Numbers (CRN)."""
    u_clipped = float(np.clip(u, 1e-9, 1.0 - 1e-9))
    dist = getattr(stats, dist_name)
    val = float(dist.ppf(u_clipped, *params))
    return max(0.25, val)


def generate_crn_arrivals(params: InputParameters, seed: int) -> list[StudentJob]:
    """
    Bangkitkan daftar kedatangan mahasiswa sepanjang jendela sesi [0, session_duration]
    menggunakan Common Random Numbers (CRN) per stream atribut.
    """
    rng_ia = np.random.default_rng(seed + 11)
    rng_cat = np.random.default_rng(seed + 29)
    rng_exp = np.random.default_rng(seed + 47)
    rng_cmp = np.random.default_rng(seed + 71)

    jobs: list[StudentJob] = []
    t = 0.0
    idx = 1
    while True:
        ia = float(rng_ia.exponential(scale=params.interarrival_scale))
        t += ia
        if t > params.session_duration:
            break

        is_express = float(rng_cat.random()) < params.p_express
        if is_express:
            cat = "Layanan Cepat"
            srv = _sample_from_fitted(params.express_dist, params.express_params, float(rng_exp.random()))
        else:
            cat = "Layanan Kompleks"
            srv = _sample_from_fitted(params.complex_dist, params.complex_params, float(rng_cmp.random()))

        jobs.append(
            StudentJob(
                student_id=idx,
                arrival_time=t,
                category=cat,
                base_service_time=srv,
            )
        )
        idx += 1
    return jobs


class CounterQueueDES:
    """Model Discrete-Event Simulation SimPy dengan pelacakan waktu-kontinu akurat."""

    def __init__(
        self,
        jobs: list[StudentJob],
        scenario: ScenarioType,
        session_duration: float = 180.0,
        peak_start: float = 60.0,
        peak_end: float = 150.0,
        qr_express_factor: float = 0.75,
        qr_complex_factor: float = 0.80,
        record_trace: bool = False,
    ) -> None:
        self.env = simpy.Environment()
        self.scenario = scenario
        self.session_duration = session_duration
        self.peak_start = peak_start
        self.peak_end = peak_end
        self.qr_express_factor = qr_express_factor
        self.qr_complex_factor = qr_complex_factor
        self.record_trace = record_trace

        # Salin job agar tidak memutasi objek CRN asli lintas skenario
        self.jobs: list[StudentJob] = []
        for j in jobs:
            factor = 1.0
            if scenario == "hybrid_qr_express":
                factor = qr_express_factor if j.category == "Layanan Cepat" else qr_complex_factor
            self.jobs.append(
                StudentJob(
                    student_id=j.student_id,
                    arrival_time=j.arrival_time,
                    category=j.category,
                    base_service_time=j.base_service_time,
                    service_time=j.base_service_time * factor,
                )
            )

        # Antrean FCFS atau terpisah per kategori
        self.shared_q: deque[StudentJob] = deque()
        self.express_q: deque[StudentJob] = deque()
        self.complex_q: deque[StudentJob] = deque()

        # Pelacakan integral waktu-kontinu (exact area under Q(t) & N(t))
        self._last_event_t: float = 0.0
        self._current_q_len: int = 0
        self._current_in_service: int = 0
        self._area_q: float = 0.0
        self._area_sys: float = 0.0
        self.max_q_len: int = 0

        # Waktu sibuk tiap loket & trace log
        self.busy_time: dict[int, float] = {1: 0.0, 2: 0.0, 3: 0.0}
        self.completed_jobs: list[StudentJob] = []
        self.trace_events: list[dict] = []

        # Event sinkronisasi bangun loket
        self._wakeup_event = self.env.event()

    def _update_areas(self) -> None:
        now = self.env.now
        dt = now - self._last_event_t
        if dt > 0:
            self._area_q += self._current_q_len * dt
            self._area_sys += (self._current_q_len + self._current_in_service) * dt
            self._last_event_t = now
        if self._current_q_len > self.max_q_len:
            self.max_q_len = self._current_q_len

    def _notify_counters(self) -> None:
        if not self._wakeup_event.triggered:
            self._wakeup_event.succeed()
        self._wakeup_event = self.env.event()

    def _pop_next_job(self, counter_id: int) -> StudentJob | None:
        if self.scenario in ("baseline", "dynamic_peak_assist"):
            if self.shared_q:
                return self.shared_q.popleft()
            return None

        # Express Lane + Work-Stealing (S1 dan S3)
        if counter_id == 1:
            if self.express_q:
                return self.express_q.popleft()
            if self.complex_q:
                return self.complex_q.popleft()
            return None
        else:
            if self.complex_q:
                return self.complex_q.popleft()
            if self.express_q:
                return self.express_q.popleft()
            return None

    def _arrival_process(self):
        for job in self.jobs:
            delay = job.arrival_time - self.env.now
            if delay > 0:
                yield self.env.timeout(delay)

            self._update_areas()
            if self.scenario in ("baseline", "dynamic_peak_assist"):
                self.shared_q.append(job)
            else:
                if job.category == "Layanan Cepat":
                    self.express_q.append(job)
                else:
                    self.complex_q.append(job)
            self._current_q_len += 1
            self._update_areas()

            if self.record_trace:
                self.trace_events.append(
                    {
                        "time": round(self.env.now, 4),
                        "event": "ARRIVAL",
                        "student_id": job.student_id,
                        "category": job.category,
                        "queue_len": self._current_q_len,
                    }
                )
            self._notify_counters()

    def _counter_process(self, counter_id: int, active_window: tuple[float, float] | None = None):
        while True:
            if active_window is not None:
                start_w, end_w = active_window
                if self.env.now < start_w:
                    yield self.env.timeout(start_w - self.env.now)
                if self.env.now >= end_w:
                    break

            job = self._pop_next_job(counter_id)
            if job is None:
                # Berhenti jika semua mahasiswa sudah tiba dan antrean kosong
                if self.env.now >= self.session_duration and len(self.completed_jobs) + self._current_in_service >= len(self.jobs):
                    break
                # Tunggu hingga ada kedatangan baru atau batas akhir sesi / window
                wait_ev = self._wakeup_event
                if active_window is not None:
                    rem = active_window[1] - self.env.now
                    if rem <= 0:
                        break
                    res = yield wait_ev | self.env.timeout(rem)
                    if wait_ev not in res:
                        break
                else:
                    yield wait_ev
                continue

            # Mulai melayani job
            self._update_areas()
            self._current_q_len -= 1
            self._current_in_service += 1
            job.start_time = self.env.now
            job.counter_id = counter_id

            if self.record_trace:
                self.trace_events.append(
                    {
                        "time": round(self.env.now, 4),
                        "event": f"START_LOKET_{counter_id}",
                        "student_id": job.student_id,
                        "category": job.category,
                        "queue_len": self._current_q_len,
                    }
                )

            yield self.env.timeout(job.service_time)

            self._update_areas()
            self._current_in_service -= 1
            job.finish_time = self.env.now
            self.busy_time[counter_id] += job.service_time
            self.completed_jobs.append(job)

            if self.record_trace:
                self.trace_events.append(
                    {
                        "time": round(self.env.now, 4),
                        "event": f"DEPART_LOKET_{counter_id}",
                        "student_id": job.student_id,
                        "category": job.category,
                        "queue_len": self._current_q_len,
                    }
                )

    def _queue_sampler_process(self, interval: float = 1.0):
        """Ambil sampel panjang antrean per menit hingga t = session_duration."""
        self.timeseries: list[tuple[float, int]] = []
        t = 0.0
        while t <= self.session_duration:
            if t > self.env.now:
                yield self.env.timeout(t - self.env.now)
            self.timeseries.append((t, self._current_q_len))
            t += interval

    def run(self, sample_timeseries: bool = False) -> dict:
        self.env.process(self._arrival_process())
        self.env.process(self._counter_process(1))
        self.env.process(self._counter_process(2))
        if self.scenario == "dynamic_peak_assist":
            self.env.process(self._counter_process(3, active_window=(self.peak_start, self.peak_end)))
        if sample_timeseries:
            self.env.process(self._queue_sampler_process(1.0))

        self.env.run()
        self._update_areas()

        t_close = max(self.env.now, self.session_duration)
        n_total = len(self.completed_jobs)
        waits = np.array([j.start_time - j.arrival_time for j in self.completed_jobs], dtype=float)
        sys_times = np.array([j.finish_time - j.arrival_time for j in self.completed_jobs], dtype=float)
        waits_exp = np.array(
            [j.start_time - j.arrival_time for j in self.completed_jobs if j.category == "Layanan Cepat"],
            dtype=float,
        )
        waits_cmp = np.array(
            [j.start_time - j.arrival_time for j in self.completed_jobs if j.category == "Layanan Kompleks"],
            dtype=float,
        )

        # Hitung utilisasi tiap loket terhadap waktu operasional efektif
        util_l1 = self.busy_time[1] / t_close
        util_l2 = self.busy_time[2] / t_close
        util_l3 = self.busy_time[3] / (self.peak_end - self.peak_start) if self.scenario == "dynamic_peak_assist" else 0.0

        # Verifikasi Hukum Little (Little's Law): L = lambda_eff * W dan Lq = lambda_eff * Wq
        lambda_eff = n_total / t_close
        avg_l = self._area_sys / t_close
        avg_lq = self._area_q / t_close
        avg_w = float(sys_times.mean()) if n_total else 0.0
        avg_wq = float(waits.mean()) if n_total else 0.0

        result = {
            "scenario": self.scenario,
            "scenario_label": SCENARIO_LABELS[self.scenario],
            "n_served": int(n_total),
            "t_close_min": round(float(t_close), 4),
            "avg_wait_min": float(avg_wq),
            "std_wait_min": float(waits.std(ddof=1)) if n_total > 1 else 0.0,
            "median_wait_min": float(np.median(waits)) if n_total else 0.0,
            "p95_wait_min": float(np.percentile(waits, 95)) if n_total else 0.0,
            "max_wait_min": float(waits.max()) if n_total else 0.0,
            "avg_wait_express_min": float(waits_exp.mean()) if len(waits_exp) else 0.0,
            "avg_wait_complex_min": float(waits_cmp.mean()) if len(waits_cmp) else 0.0,
            "avg_system_time_min": float(avg_w),
            "avg_queue_len_lq": float(avg_lq),
            "avg_system_num_l": float(avg_l),
            "max_queue_len": int(self.max_q_len),
            "pct_wait_gt_10min": float(np.mean(waits > 10.0) * 100.0) if n_total else 0.0,
            "utilization_l1_pct": float(util_l1 * 100.0),
            "utilization_l2_pct": float(util_l2 * 100.0),
            "utilization_l3_peak_pct": float(util_l3 * 100.0),
            "avg_utilization_perm_pct": float(((util_l1 + util_l2) / 2.0) * 100.0),
            "effective_arrival_rate": float(lambda_eff),
            "littles_law_L_abs_err": float(abs(avg_l - lambda_eff * avg_w)),
            "littles_law_Lq_abs_err": float(abs(avg_lq - lambda_eff * avg_wq)),
        }
        if sample_timeseries:
            result["timeseries"] = self.timeseries
        if self.record_trace:
            result["trace"] = self.trace_events
        return result


def run_single_simulation(
    params: InputParameters,
    scenario: ScenarioType,
    seed: int,
    sample_timeseries: bool = False,
    record_trace: bool = False,
) -> dict:
    """Jalankan satu replikasi simulasi dengan seed CRN tertentu."""
    jobs = generate_crn_arrivals(params, seed=seed)
    sim = CounterQueueDES(
        jobs=jobs,
        scenario=scenario,
        session_duration=params.session_duration,
        record_trace=record_trace,
    )
    return sim.run(sample_timeseries=sample_timeseries)
