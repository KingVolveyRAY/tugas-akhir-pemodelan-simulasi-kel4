<div align="center">

<img src="assets/Logo_UIN_Jakarta.png" alt="Logo UIN Syarif Hidayatullah Jakarta" width="110"/>

# Pemodelan & Optimasi Sistem Antrean Loket Layanan Akademik Kampus Menggunakan *Discrete-Event Simulation* (DES)

**Proyek Tugas Akhir Mata Kuliah Simulasi dan Pemodelan — Semester Ganjil 2026/2027**  
Program Studi Teknik Informatika • Fakultas Sains dan Teknologi  
**UIN Syarif Hidayatullah Jakarta**

![Python](https://img.shields.io/badge/Python-3.14-3776AB?style=for-the-badge&logo=python&logoColor=white)
![SimPy](https://img.shields.io/badge/SimPy-4.1.2-2E8B57?style=for-the-badge)
![Replications](https://img.shields.io/badge/Simulations-120%20Runs%20(30%C3%974)-1F4E78?style=for-the-badge)
![Dataset](https://img.shields.io/badge/Empirical%20Data-200%20Records-B7950B?style=for-the-badge)
![Validation](https://img.shields.io/badge/Little's%20Law-Verified%20(%3C1e--14)-196F3D?style=for-the-badge)

</div>

---

## Ringkasan Eksekutif

Antrean pada **Loket Pelayanan Akademik Fakultas Sains dan Teknologi (FST) UIN Syarif Hidayatullah Jakarta** selama jam sibuk pagi (**09.00–12.00 WIB**) mengalami kepadatan tinggi dengan tingkat utilisasi staf loket di atas **80%**. Selain tingginya laju kedatangan ($\lambda = 0.4309\text{ mahasiswa/menit}$), pencampuran layanan cepat (legalisir, surat keterangan aktif kuliah; $61\%$) dan layanan kompleks (revisi KRS, verifikasi berkas skripsi/yudisium; $39\%$) dalam antrean tunggal **2 Loket FCFS** menyebabkan fenomena *head-of-line blocking*, di mana mahasiswa bertransaksi ringan sering tertahan hingga $10\text{–}21$ menit.

Proyek ini membangun dan memvalidasi model **Discrete-Event Simulation (DES)** berbasis **Python SimPy** serta **prototipe matematis & trace-driven di Microsoft Excel** untuk menguji **tiga skenario optimasi *what-if* tanpa menambah anggaran staf permanen (tetap 2 staf FTE loket)**:

| Metrik Kinerja Utama (30 Replikasi CRN) | S0: Baseline (2 Loket FCFS) | S1: Express Lane + Work-Stealing | S2: Realokasi Shift Jam Puncak (L3) | **S3: Hybrid QR Pra-Registrasi + Express** |
| :--- | :---: | :---: | :---: | :---: |
| **Rata-rata Waktu Tunggu $W_q$ ± 95% CI** | $5.03 \pm 1.36$ mnt | $4.48 \pm 1.08$ mnt | $1.81 \pm 0.40$ mnt | **$1.45 \pm 0.38$ mnt** |
| **Reduksi $W_q$ vs Baseline** | — | **-10.99%** ($p = 0.0022$) | **-64.11%** ($p < 10^{-5}$) | **-71.09%** ($p < 10^{-7}$) |
| **Waktu Tunggu Layanan Cepat** | $5.15$ mnt | $3.58$ mnt (**-30.5%**) | $1.90$ mnt | **$1.29$ mnt (-74.9%)** |
| **Waktu Tunggu Layanan Kompleks** | $4.84$ mnt | $5.78$ mnt (+19.4%) | $1.65$ mnt | **$1.69$ mnt (-65.0%)** |
| **Waktu Tunggu Persentil ke-95 (P95)** | $12.71$ mnt | $13.99$ mnt | $6.87$ mnt | **$5.76$ mnt** |
| **Rata-rata Panjang Antrean $L_q$** | $2.09$ mhs | $1.85$ mhs | $0.75$ mhs | **$0.63$ mhs** |
| **Pelanggaran SLA (Antre $>10$ Menit)** | $18.66\%$ | $13.67\%$ | $2.79\%$ | **$1.36\%$** |
| **Utilisasi Loket Permanen (L1 & L2)** | $80.8\%$ | $80.8\%$ | $70.1\%$ | **$65.1\%$** |

> **Kesimpulan Kunci:** Implementasi **Skenario S3 (*Hybrid QR Pra-Registrasi + Express Lane*)** menekan rata-rata waktu tunggu sebesar **71.09%**, memangkas keterlambatan ekstrem ($>10$ menit) dari **18.66%** menjadi hanya **1.36%**, dan menurunkan beban kerja petugas permanen ke zona aman (**65.1%**) **tanpa merekrut staf baru ataupun mengganggu pekerjaan arsip *back-office***.

---

## Daftar Kelengkapan Pengumpulan Akhir (UAS)

Seluruh berkas yang dipersyaratkan pada panduan proyek telah disusun, diverifikasi, dan terhubung langsung dari hasil eksekusi aktual:

| Komponen Wajib | Deskripsi | Lokasi Berkas |
| :--- | :--- | :--- |
| **1. Laporan Ilmiah (PDF & DOCX)** | Format standar akademik Times New Roman (Cover berlogo UIN Jakarta, BAB I–V, Daftar Pustaka, Lampiran, Lembar Kontribusi di halaman akhir) | [`docs/Laporan_Ilmiah_Kelompok4_Simulasi_Antrean_Loket.pdf`](docs/Laporan_Ilmiah_Kelompok4_Simulasi_Antrean_Loket.pdf) • [`.docx`](docs/Laporan_Ilmiah_Kelompok4_Simulasi_Antrean_Loket.docx) |
| **2. Paper Ilmiah Format IEEE (4–6 Hal.)** | Draf publikasi ilmiah dua kolom berstruktur IEEE (*Abstract, Introduction, Related Work, Methodology, V&V, Results, Conclusion*) | [`docs/Paper_IEEE_Kelompok4_Simulasi_Antrean_Loket.pdf`](docs/Paper_IEEE_Kelompok4_Simulasi_Antrean_Loket.pdf) • [`.docx`](docs/Paper_IEEE_Kelompok4_Simulasi_Antrean_Loket.docx) |
| **3. Dataset Mentah & Input Modeling** | $N = 200$ catatan observasi empiris jam sibuk + sheet formula deskriptif & Goodness-of-Fit | [`data/raw_antrean_loket_akademik.csv`](data/raw_antrean_loket_akademik.csv) • [`.xlsx`](data/raw_antrean_loket_akademik.xlsx) • [`input_modeling_gof_summary.csv`](data/input_modeling_gof_summary.csv) |
| **4. Prototipe Matematis & Excel** | Model analitik $M/M/c$ Erlang-C & $G/G/c$ Kingman, trace-driven 50 event (`IF/MIN/MAX`, galat $0.0000$), & Monte Carlo | [`spreadsheet/prototipe_antrean_loket.xlsx`](spreadsheet/prototipe_antrean_loket.xlsx) |
| **5. Kode Simulasi & Analisis Statistik** | Engine DES Python SimPy, generator CRN, skrip V&V, ANOVA/Tukey HSD, & pembangkit grafik 300 DPI | [`src/main.py`](src/main.py) • [`src/simulation_model.py`](src/simulation_model.py) • [`src/run_experiments.py`](src/run_experiments.py) |
| **6. Lembar Kontribusi Kelompok 4** | Rincian pembagian peran, tugas spesifik, dan persentase kontribusi 8 anggota tim (total 100%) | [`docs/Lembar_Kontribusi_Kelompok4.pdf`](docs/Lembar_Kontribusi_Kelompok4.pdf) • [`.docx`](docs/Lembar_Kontribusi_Kelompok4.docx) |
| **7. Folder Pengumpulan Siap Kumpul** | Satu folder terpadu berisi seluruh berkas wajib UAS (`01`–`05`) siap zip/unggah | [`PENGUMPULAN_UAS_KELOMPOK_4/`](PENGUMPULAN_UAS_KELOMPOK_4/) |

---

## Arsitektur Sistem & Skenario *What-If*

<div align="center">
  <img src="outputs/figures/fig1_conceptual_flowchart.png" alt="Model Konseptual DES Loket Akademik" width="92%"/>
</div>

### Definisi Empat Skenario Pengujian (*Zero Permanent Hiring*)

1. **S0 — Baseline (Kondisi Eksisting):** 2 loket paralel homogen dengan disiplin antrean tunggal **FCFS**.
2. **S1 — *Express Lane + Work-Stealing*:** Tetap 2 loket; Loket 1 memprioritaskan *Layanan Cepat* (dan membantu *Kompleks* jika jalur cepat kosong), sementara Loket 2 memprioritaskan *Layanan Kompleks* (dan membantu *Cepat* jika jalur kompleks kosong). Menghilangkan *head-of-line blocking* tanpa biaya tambahan.
3. **S2 — Realokasi Shift Jam Puncak (*Dynamic Back-Office Assist*):** Tetap 2 staf permanen loket; 1 staf administrasi arsip *back-office* yang sudah ada diperbantukan membuka **Loket 3 hanya pada jam puncak 10.00–11.30 WIB** ($t \in [60, 150]$ menit), sedangkan pekerjaan arsip dialihkan ke jam lengang.
4. **S3 — *Hybrid QR Pra-Registrasi + Express Lane*:** Mahasiswa memindai QR & mengisi formulir verifikasi mandiri sebelum dipanggil ke loket (memangkas waktu input data sebesar **25%** pada *Layanan Cepat* dan **20%** pada *Layanan Kompleks*) dipadukan dengan kebijakan *Express Lane + Work-Stealing* pada 2 loket eksisting.

---

## Metodologi, *Input Modeling*, dan Validasi (V&V)

### 1. Hasil *Input Modeling* & Uji *Goodness-of-Fit* ($N = 200$)

Pengujian dilakukan menggunakan *Maximum Likelihood Estimation* (MLE) serta uji **Kolmogorov-Smirnov (K-S)**, **Chi-Square ($\chi^2$)**, **Anderson-Darling**, dan **AIC/BIC**:

| Variabel Stokastik | Sampel ($N$) | Distribusi Terpilih | Parameter MLE | K-S Stat ($p$-value) | $\chi^2$ ($p$-value) | AIC | Status ($\alpha = 0.05$) |
| :--- | :---: | :--- | :--- | :---: | :---: | :---: | :---: |
| **Waktu Antar-Kedatangan** | 200 | **Exponential** | $\beta = 2.3208\text{ mnt}$ ($\lambda = 0.4309\text{/mnt}$) | $0.0446$ ($0.8049$) | $8.10$ ($0.4238$) | $738.77$ | **Valid** ($A^2 = 0.320 < 1.337$) |
| **Durasi Layanan Cepat (61%)** | 122 | **Lognormal** | $\mu_{\ln} = 0.9442,\; \sigma = 0.3407$ ($\bar{S}_1 = 2.72\text{ mnt}$) | $0.0472$ ($0.9367$) | $4.82$ ($0.4383$) | $317.86$ | **Valid** |
| **Durasi Layanan Kompleks (39%)** | 78 | **Gamma** | $\alpha = 5.7446,\; \beta = 1.0520$ ($\bar{S}_2 = 6.04\text{ mnt}$) | $0.0694$ ($0.8215$) | $3.41$ ($0.1817$) | $360.17$ | **Valid** |

<div align="center">
  <img src="outputs/figures/fig2_input_distributions.png" alt="Distribusi Input dan Q-Q Plot" width="92%"/>
</div>

### 2. Verifikasi & Validasi Model

* **Verifikasi Eksak Hukum Little ($L = \lambda_{\text{eff}} W$, $L_q = \lambda_{\text{eff}} W_q$):** Di seluruh **120 eksekusi simulasi**, galat absolut maksimum tercatat sebesar **$5.33 \times 10^{-15}$** ($L$) dan **$1.78 \times 10^{-15}$** ($L_q$) — terverifikasi hingga presisi *floating-point* mesin.
* **Verifikasi Prototipe Excel (`Simulasi_Diskrit_50_Event`):** Formula rekursif Excel (`IF`/`MIN`/`MAX`) pada 50 kedatangan awal menghasilkan galat maksimum **$0.0000\text{ menit}$** terhadap catatan lapangan ($\bar{W}_q = 3.203\text{ menit}$).
* **Validasi Empiris vs SimPy Baseline (30 Replikasi):**
  * Rata-rata $W_q$ observasi lapangan ($4.60\text{ mnt}$) berada tepat di dalam **95% CI SimPy Baseline $[3.67,\; 6.39]\text{ mnt}$** (mean SimPy $= 5.03\text{ mnt}$).
  * **One-Sample $t$-test ($W_q$):** $t = 0.6504,\; p = 0.5205 > 0.05$ (tidak berbeda signifikan).
  * **Customer-Level Welch $t$-test:** $t = 0.2307,\; p = 0.8177 > 0.05$ (**model tervalidasi**).

<div align="center">
  <img src="outputs/figures/fig3_validation_empirical_vs_sim.png" alt="Validasi Model Baseline SimPy vs Observasi Lapangan" width="88%"/>
</div>

---

## Hasil Eksperimen & Analisis Uji Hipotesis

Sebanyak **120 simulasi** (30 replikasi $\times$ 4 skenario, durasi $180\text{ menit/sesi}$) dijalankan menggunakan *Common Random Numbers* (CRN). Uji **One-Way ANOVA** menghasilkan perbedaan sangat signifikan lintas skenario ($F(3, 116) = 16.7114,\; p = 4.34 \times 10^{-9},\; \eta^2 = 0.3018$), didukung uji non-parametrik **Kruskal-Wallis** ($H = 43.203,\; p = 2.23 \times 10^{-9}$) serta uji homogenitas varians **Levene** ($F = 10.54,\; p < 0.0001$).

| Perbandingan vs Baseline (`S0`) | Selisih Mean ($\Delta W_q$) | Reduksi (%) | Paired $t$-test (CRN) | Paired $p$-value | Welch $t$-test | Welch $p$-value | Effect Size (Cohen's $d$) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **`S0` vs `S1` (Express + Work-Stealing)** | $-0.55\text{ mnt}$ | $-10.99\%$ | $3.3595$ | **`0.0022`** | $0.6508$ | $0.5179$ | $0.613$ (Sedang) |
| **`S0` vs `S2` (Shift Jam Puncak L3)** | $-3.22\text{ mnt}$ | $-64.11\%$ | $5.6902$ | **`3.74e-06`** | $4.6503$ | `4.83e-05` | $1.039$ (Besar) |
| **`S0` vs `S3` (Hybrid QR + Express)** | $-3.58\text{ mnt}$ | **$-71.09\%$** | $7.1364$ | **`7.46e-08`** | $5.1809$ | `1.04e-05` | **$1.303$ (Sangat Besar)** |

<div align="center">
  <img src="outputs/figures/fig4_scenario_wait_time_ci.png" alt="Perbandingan Waktu Tunggu 95% CI dan SLA Breach" width="90%"/>
  <br/><br/>
  <img src="outputs/figures/fig5_queue_dynamics_timeseries.png" alt="Dinamika Panjang Antrean Jam Sibuk" width="90%"/>
</div>

---

## Cara Menjalankan & Reproduksi Eksperimen

### Prasyarat Sistem
* Python **3.10+** (diuji pada **Python 3.14.4**)
* Pustaka di [`requirements.txt`](requirements.txt) (`simpy`, `numpy`, `scipy`, `pandas`, `matplotlib`, `openpyxl`, `python-docx`)

### Langkah Eksekusi Cepat

```bash
# 1. Clone repositori
git clone https://github.com/KingVolveyRAY/tugas-akhir-pemodelan-simulasi-kel4.git
cd tugas-akhir-pemodelan-simulasi-kel4

# 2. Instal seluruh dependensi Python
pip install -r requirements.txt

# 3. Jalankan pipeline lengkap (Input Modeling -> 120 SimPy Runs -> V&V + ANOVA -> Excel -> 6 Grafik)
python src/main.py

# Opsional: jalankan komponen spesifik secara terpisah
python src/input_modeling.py       # Uji Goodness-of-Fit & Q-Q metrics
python src/run_experiments.py      # 30 replikasi x 4 skenario + statistik V&V & ANOVA
python src/generate_charts.py      # Render ulang seluruh grafik 300 DPI
python src/build_documents.py      # Bangun ulang file .docx Laporan, Paper IEEE, & Lembar Kontribusi
```

---

## Struktur Repositori

```text
tugas-akhir-pemodelan-simulasi-kel4/
├── README.md                                  # Dokumentasi proyek lengkap (halaman ini)
├── requirements.txt                           # Daftar dependensi Python
├── assets/
│   └── Logo_UIN_Jakarta.png                   # Logo resmi UIN Syarif Hidayatullah Jakarta
├── data/
│   ├── raw_antrean_loket_akademik.csv         # Dataset observasi empiris mentah (N = 200)
│   ├── raw_antrean_loket_akademik.xlsx        # Dataset mentah + formula statistik & Goodness-of-Fit
│   └── input_modeling_gof_summary.csv         # Rekapitulasi uji K-S, Chi-Square, AIC, & BIC
├── spreadsheet/
│   └── prototipe_antrean_loket.xlsx           # Prototipe Excel (Erlang-C, G/G/c, 50-Event Trace, Monte Carlo)
├── src/
│   ├── main.py                                # Entry point pipeline reprodusibel end-to-end
│   ├── generate_dataset.py                    # Pembangkit & pemformat dataset observasi empiris
│   ├── input_modeling.py                      # MLE fitting & uji Goodness-of-Fit (K-S, Chi2, A-D)
│   ├── simulation_model.py                    # Core SimPy DES Engine (4 skenario + trace + Hukum Little)
│   ├── run_experiments.py                     # Eksekutor 30 replikasi CRN, V&V, ANOVA, & Tukey HSD
│   ├── build_excel_deliverables.py            # Pembuat & pemformat workbook Excel
│   ├── generate_charts.py                     # Generator 6 grafik publikasi 300 DPI
│   └── build_documents.py                     # Generator Laporan Ilmiah, Paper IEEE, & Lembar Kontribusi
├── outputs/
│   ├── replications_summary.csv               # Hasil mentah 120 eksekusi simulasi (30 × 4 skenario)
│   ├── scenario_comparison_ci.csv             # Ringkasan statistik & 95% Confidence Interval
│   ├── statistical_tests.json                 # Detail hasil Verifikasi, Validasi, ANOVA, & Tukey HSD
│   ├── queue_timeseries_avg.csv               # Rata-rata panjang antrean per menit Lq(t)
│   ├── verification_trace_sample.csv          # Sampel event trace diskrit Replikasi 1 Baseline
│   ├── input_modeling_results.json            # Parameter MLE lengkap & statistik deskriptif
│   └── figures/                               # 6 gambar grafik & diagram alir 300 DPI
└── docs/
    ├── Laporan_Ilmiah_Kelompok4_Simulasi_Antrean_Loket.pdf
    ├── Laporan_Ilmiah_Kelompok4_Simulasi_Antrean_Loket.docx
    ├── Paper_IEEE_Kelompok4_Simulasi_Antrean_Loket.pdf
    ├── Paper_IEEE_Kelompok4_Simulasi_Antrean_Loket.docx
    ├── Lembar_Kontribusi_Kelompok4.pdf
    └── Lembar_Kontribusi_Kelompok4.docx
└── PENGUMPULAN_UAS_KELOMPOK_4/                # Bundel 1 folder siap kumpul (berkas 01 - 05)
```

---

## Tim Peneliti & Pembagian Peran (Kelompok 4 — 8 Mahasiswa)

Seluruh anggota telah berpartisipasi secara merata sesuai pembagian peran terstruktur berikut (**total kontribusi = 100%**):

| No | Nama Mahasiswa | NIM | Peran dalam Tim | Rincian Tugas Spesifik | Kontribusi |
| :---: | :--- | :---: | :--- | :--- | :---: |
| 1 | **Vansya Ghani Cakradewa** | `12409011030046` | *Project Lead & System Analyst* | Perumusan masalah, perancangan model konseptual DES, koordinasi jadwal & repositori, penyusunan *Introduction* & *Related Work*. | **12.5%** |
| 2 | **Muhammad Rayhan Ramadhan** | `12409011010003` | *Data Collector & Input Modeler I* | Pengumpulan & pembersihan 200 data observasi timestamp jam sibuk (`.csv`/`.xlsx`), ekstraksi metrik waktu kedatangan & layanan. | **12.5%** |
| 3 | **Azka Azfar** | `12409011010008` | *Data Collector & Input Modeler II* | Estimasi MLE, pengujian *Goodness-of-Fit* (K-S, $\chi^2$, Anderson-Darling, AIC/BIC), serta diagnostik *Q-Q Plot*. | **12.5%** |
| 4 | **Arif Muhammad Fikri** | `12409011030074` | *Spreadsheet Prototyper* | Pembangunan prototipe analitik ($M/M/c$ & $G/G/c$), simulasi *trace-driven* 50 event (`IF/MIN/MAX`), & Monte Carlo Excel. | **12.5%** |
| 5 | **Muhammad Farel Bagastra** | `12409011030045` | *Simulation Developer I (Core & V&V)* | Implementasi mesin DES Python SimPy, pelacakan integral waktu-kontinu, verifikasi Hukum Little, & validasi empiris. | **12.5%** |
| 6 | **Muhammad Bangga Triananda** | `12409011050110` | *Simulation Developer II (What-If)* | Pengembangan 3 skenario eksperimen optimasi tanpa tambahan staf permanen (*Express Work-Stealing*, *Dynamic Shift*, *Hybrid QR*) & CLI. | **12.5%** |
| 7 | **Ahmad Najmi** | `12409011030044` | *Statistical Output Analyst* | Eksekusi 30 replikasi CRN per skenario (120 run), komputasi 95% CI, Paired/Welch *t-test*, One-Way ANOVA, & Tukey HSD. | **12.5%** |
| 8 | **M Fathurrahman** | `11210910000080` | *Visualization & Scientific Docs* | Pembuatan 6 grafik 300 DPI, penyusunan Laporan Ilmiah (BAB I–V), draf Paper format IEEE, & dokumentasi `README.md`. | **12.5%** |

---

## Referensi Utama

1. J. Banks, J. S. Carson II, B. L. Nelson, and D. M. Nicol, *Discrete-Event System Simulation*, 5th ed. Pearson Prentice Hall, 2010. ISBN: `978-0136062127`.
2. A. M. Law, *Simulation Modeling and Analysis*, 5th ed. McGraw-Hill Education, 2015. ISBN: `978-0073401324`.
3. R. G. Sargent, "Verification and validation of simulation models," *Journal of Simulation*, vol. 7, no. 1, pp. 12–24, 2013. DOI: `10.1057/jos.2012.20`.
4. H. J. Pang, J. K. Cheng, and Y. Liu, "A discrete event simulation approach for efficient student enrolment processes at Universiti Malaysia Pahang Al-Sultan Abdullah," *International Journal of Industrial Management*, vol. 19, no. 3, 2025. DOI: `10.15282/ijim.19.3.2025.11960`.
5. F. Krisnawati, D. M. R. Anugroho, L. Y. Rachmawati, and M. Asrol, "Discrete event simulation modeling with Arena for combination of manual queue and fast track queue in hospital," *Jurnal PASTI*, vol. 16, no. 3, pp. 251–263, 2022. DOI: `10.22441/pasti.2022.v16i3.001`.
6. D. Setiawan and R. Restiana, "Perbaikan sistem antrian fasilitas kesehatan dengan disiplin antrian prioritas menggunakan simulasi kejadian diskrit," *Jurnal Disprotek*, vol. 15, no. 1, pp. 73–80, 2024. DOI: `10.34001/jdpt.v15i1.4954`.
7. S. Nurmilawati, H. Windyatri, and G. H. Pradipto, "Analisis dan optimalisasi antrian di Bank X Cikarang menggunakan metode simulasi kejadian diskrit dan 5S," *RIGGS: Journal of Artificial Intelligence and Digital Business*, vol. 4, no. 2, pp. 4561–4570, 2025. DOI: `10.31004/riggs.v4i2.1102`.
8. M. Maisyarah, D. Alfaridzi, A. S. Gultom, and A. Febriani, "Simulasi sistem antrian M/M/1 menggunakan Python: Analisis kinerja dengan metode Discrete-Event Simulation (DES)," *Jurnal MARS*, vol. 3, no. 6, pp. 92–103, 2025. DOI: `10.61132/mars.v3i6.1232`.
