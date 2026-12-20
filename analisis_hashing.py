# -*- coding: utf-8 -*-
"""
PROYEK UAS STATISTIK - Topik 5: Hashing (SHA-256 vs BLAKE2b vs MD5)
Kelompok 5 (3C): Faaza Nur Laily Muyasaroh (12550121085), Melvin Chesta Adabi (12550111251),
                 Sastia Sari (12550121257)

Analisis: statistik deskriptif, throughput, estimasi (CI 95%), uji hipotesis berpasangan,
          interpretasi perbandingan, visualisasi, dan pencocokan otomatis dengan hasil Excel.

Urutan bagian kode mengikuti lembar kerja Excel (sheet "Panduan dan Lembar_Kerja"):
  Bagian 2 : statistik deskriptif waktu + CI 95%      -> bagian [2] dan [3] kode
  Bagian 4 : throughput, selisih d, kelas histogram    -> bagian [2] dan [4] kode
  Bagian 5 : uji t berpasangan satu arah (a = 0,05 / 0,10) -> bagian [4] kode
  Bagian 6 : interpretasi perbandingan                 -> bagian [5] kode
  Gambar 1-5 sama dengan sheet "Visualisasi" Excel (Gambar 5 = boxplot dari Python)

Jalankan :  python analisis_hashing.py [path_file]
            - tanpa argumen : membaca "Analisis Hashing Excel.xlsx" di folder yang sama dengan script
            - path_file     : file .xlsx (sheet DataMentah) atau .csv hasil ekspor lembar kerja
Keluaran : folder ./fig (grafik PNG), hasil_python.json, perbandingan_excel_python.csv
"""
import sys, json, os
import numpy as np
import pandas as pd
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

try:                                   # agar karakter khusus tidak error di Command Prompt Windows
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

BASE = os.path.dirname(os.path.abspath(__file__))   # folder tempat script berada
PATH = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, "Topik 5 Hashing Data.xlsx")
OUT = os.path.join(BASE, "fig"); os.makedirs(OUT, exist_ok=True)
UKURAN_MB = 100.0                                   # ukuran berkas (MB), sama dengan sel B45 Excel
ALPHAS = (0.05, 0.10)
SHEET_DATA = "DataMentah"
SHEET_LEMBAR = "Panduan dan Lembar_Kerja"
KELAS_D = np.arange(50, 121, 10)                    # kelas histogram selisih (sama dengan Excel: 50-60 ... 110-120)

# nama algoritma -> nama kolom pada data
m = {"SHA-256": "SHA256_100MB_ms", "BLAKE2b": "BLAKE2b_100MB_ms", "MD5": "MD5_100MB_ms"}

if not os.path.exists(PATH):
    sys.exit(f"File tidak ditemukan: {PATH}\n"
             "Letakkan 'Analisis Hashing Excel.xlsx' di folder yang sama dengan script ini, "
             "atau jalankan: python analisis_hashing.py \"alamat\\file.xlsx\"")


# ------------------------------------------------------------------
# 1. PEMBACAAN & PEMERIKSAAN DATA (pengelolaan data)
# ------------------------------------------------------------------
def baca_tabel_mentah(path):
    """Baca file sebagai tabel mentah tanpa header. Mengembalikan dict {nama: DataFrame}."""
    if path.lower().endswith(".csv"):
        for enc in ("utf-8-sig", "cp1252"):          # CSV dari Excel Windows sering berkode cp1252
            try:
                return {"csv": pd.read_csv(path, header=None, dtype=str, encoding=enc)}
            except UnicodeDecodeError:
                continue
        raise ValueError("Encoding CSV tidak dikenali")
    xl = pd.ExcelFile(path)
    return {s: xl.parse(s, header=None) for s in xl.sheet_names}


def baca_data(path):
    """Ambil kolom Run + 3 kolom waktu. Prioritas: sheet DataMentah; bila tidak ada, cari blok
    data (header 'Run', 'SHA256_100MB_ms', ...) di sheet lain/CSV, mis. tabel Bagian 4 lembar kerja."""
    kolom = ["Run"] + list(m.values())
    if not path.lower().endswith(".csv"):
        xl = pd.ExcelFile(path)
        if SHEET_DATA in xl.sheet_names:
            return pd.read_excel(xl, SHEET_DATA)[kolom], f"sheet '{SHEET_DATA}'"
    for nama, raw in baca_tabel_mentah(path).items():
        for i in range(len(raw)):
            baris = [str(v).strip() for v in raw.iloc[i].tolist()]
            if all(k in baris for k in kolom):
                idx = [baris.index(k) for k in kolom]
                blok = raw.iloc[i + 1:, idx].copy(); blok.columns = kolom
                blok = blok.apply(pd.to_numeric, errors="coerce")
                berhenti = blok["Run"].isna().to_numpy().argmax() if blok["Run"].isna().any() else len(blok)
                blok = blok.iloc[:berhenti].reset_index(drop=True)
                blok["Run"] = blok["Run"].astype(int)
                return blok, f"blok data pada '{nama}' (baris {i + 2} dst.)"
    sys.exit("Data (kolom Run, SHA256_100MB_ms, BLAKE2b_100MB_ms, MD5_100MB_ms) tidak ditemukan.")


df, sumber = baca_data(PATH)
print("Sumber data:", sumber)
print("Dimensi:", df.shape); print(df.dtypes)
print("Data kosong per kolom:\n", df.isna().sum())
print("Duplikasi Run:", df["Run"].duplicated().sum())
n = len(df)
assert n == 30 and not df.isna().any().any(), "Data harus 30 baris tanpa data kosong"

# ------------------------------------------------------------------
# 2. THROUGHPUT & STATISTIK DESKRIPTIF (Bagian 2 dan Bagian 4 Excel)
# ------------------------------------------------------------------
# (a) throughput per pengulangan = 100 MB / (waktu ms / 1000)   -> kolom E-G Bagian 4
thr = pd.DataFrame({k: UKURAN_MB / (df[v] / 1000.0) for k, v in m.items()})
# (b) throughput dari rata-rata waktu = 100 / (mean waktu / 1000) -> baris 78 Bagian 4 / Bagian 5 Excel
thr_dari_mean = {k: UKURAN_MB / (df[v].mean() / 1000.0) for k, v in m.items()}


def deskriptif(x):
    x = pd.Series(x)
    q1, q3 = x.quantile(0.25), x.quantile(0.75)      # metode linear = QUARTILE (inklusif) Excel
    iqr = q3 - q1
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    mod = x.mode()
    return {
        "n": int(x.count()), "min": x.min(), "q1": q1, "median": x.median(), "mean": x.mean(),
        "q3": q3, "max": x.max(), "range": x.max() - x.min(), "iqr": iqr,
        "var": x.var(ddof=1), "sd": x.std(ddof=1), "se": x.sem(),
        "skew": stats.skew(x, bias=False),             # = SKEW() Excel (terkoreksi sampel)
        "kurt_excess": stats.kurtosis(x, bias=False),  # = KURT() Excel
        "pagar_bawah": lo, "pagar_atas": hi,
        "n_outlier": int(((x < lo) | (x > hi)).sum()),
        "modus_ada": bool(x.value_counts().max() > 1),
        "modus": float(mod.iloc[0]) if x.value_counts().max() > 1 else None,
        "cv_persen": x.std(ddof=1) / x.mean() * 100,
    }


waktu = {k: deskriptif(df[v]) for k, v in m.items()}
tput = {k: deskriptif(thr[k]) for k in m}


# ------------------------------------------------------------------
# 3. ESTIMASI: CI 95% rata-rata (distribusi t, df = n-1)  -> Bagian 2 Excel
# ------------------------------------------------------------------
def ci_mean(x, conf=0.95):
    x = pd.Series(x); df_ = len(x) - 1
    tcrit = stats.t.ppf(1 - (1 - conf) / 2, df_)
    me = tcrit * x.sem()
    return x.mean(), x.mean() - me, x.mean() + me, tcrit, me     # (mean, bawah, atas, t, margin)


ci_waktu = {k: ci_mean(df[v]) for k, v in m.items()}
ci_tput = {k: ci_mean(thr[k]) for k in m}

# ------------------------------------------------------------------
# 4. UJI HIPOTESIS BERPASANGAN SATU ARAH (SHA-256 vs BLAKE2b)  -> Bagian 5 Excel
#    d_i = SHA256_i - BLAKE2b_i ;  H0: mu_d <= 0 ; H1: mu_d > 0
# ------------------------------------------------------------------
d = df[m["SHA-256"]] - df[m["BLAKE2b"]]                  # kolom H Bagian 4 Excel
nd, dbar, sd_d = len(d), d.mean(), d.std(ddof=1)
se_d = sd_d / np.sqrt(nd); dfree = nd - 1
t_stat = dbar / se_d
p_one = stats.t.sf(t_stat, dfree)                        # p-value satu arah (ekor kanan)
res_scipy = stats.ttest_rel(df[m["SHA-256"]], df[m["BLAKE2b"]], alternative="greater")
assert abs(res_scipy.statistic - t_stat) < 1e-9 and abs(res_scipy.pvalue - p_one) < 1e-12

# Asumsi: normalitas selisih (Shapiro-Wilk, Jarque-Bera), outlier selisih
sw = stats.shapiro(d); jb = stats.jarque_bera(d)
q1d, q3d = d.quantile([.25, .75]); iqrd = q3d - q1d
out_d = int(((d < q1d - 1.5 * iqrd) | (d > q3d + 1.5 * iqrd)).sum())
skew_d = stats.skew(d, bias=False)
sw_metode = {k: stats.shapiro(df[v]) for k, v in m.items()}      # normalitas tiap metode (info tambahan)

# Keputusan pada dua taraf signifikansi (t dan p-value yang SAMA; hanya batas keputusan berubah)
keputusan = {}
for a in ALPHAS:
    tkrit = stats.t.ppf(1 - a, dfree)
    keputusan[a] = {"t_kritis": tkrit, "tolak_H0": bool(t_stat > tkrit), "p_lt_alpha": bool(p_one < a)}

# CI 95% untuk mu_d (dua sisi) dan batas bawah satu sisi 95%
tc2 = stats.t.ppf(0.975, dfree)
ci_d = (dbar - tc2 * se_d, dbar + tc2 * se_d)
lb_one = dbar - stats.t.ppf(0.95, dfree) * se_d

# Uji robust/sensitivitas
wil = stats.wilcoxon(d, alternative="greater")
welch = stats.ttest_ind(df[m["SHA-256"]], df[m["BLAKE2b"]], equal_var=False, alternative="greater")

# Sensitivitas: uji ulang tanpa pengamatan outlier pada selisih (aturan 1,5 x IQR)
d_tanpa = d[(d >= q1d - 1.5 * iqrd) & (d <= q3d + 1.5 * iqrd)]
t_sens, p_sens = stats.ttest_1samp(d_tanpa, 0, alternative="greater")
run_outlier_d = df.loc[~d.index.isin(d_tanpa.index), "Run"].tolist()

# Ukuran dampak
dz = dbar / sd_d
pct_hemat = dbar / df[m["SHA-256"]].mean() * 100
speedup = df[m["SHA-256"]].mean() / df[m["BLAKE2b"]].mean()

# Frekuensi selisih per kelas (tabel kelas di Bagian 4 Excel: 50-60, 60-70, ..., 110-120)
frek_d, _ = np.histogram(d, bins=KELAS_D)

# Perbandingan pasangan lain (pelengkap; Bonferroni untuk 3 uji)
pasangan = {}
for a_, b_ in [("SHA-256", "MD5"), ("MD5", "BLAKE2b"), ("SHA-256", "BLAKE2b")]:
    r = stats.ttest_rel(df[m[a_]], df[m[b_]], alternative="greater")
    selisih = df[m[a_]] - df[m[b_]]
    pasangan[f"{a_} - {b_}"] = {"mean_selisih": selisih.mean(), "t": r.statistic,
                                "p_satu_arah": r.pvalue, "p_bonferroni": min(1, r.pvalue * 3)}

# Korelasi antar-metode per Run (menilai manfaat pemasangan)
korel = df[list(m.values())].corr().round(4)

# ------------------------------------------------------------------
# 5. INTERPRETASI PERBANDINGAN KETIGA ALGORITMA  -> Bagian 6 Excel
# ------------------------------------------------------------------
mean_w = {k: waktu[k]["mean"] for k in m}
mean_t = {k: tput[k]["mean"] for k in m}
peringkat = pd.Series(mean_w).rank(method="min").astype(int).to_dict()           # 1 = tercepat
selisih_pct_vs_sha = {k: (mean_w[k] - mean_w["SHA-256"]) / mean_w["SHA-256"] * 100 for k in m}
thr_relatif = {k: mean_t[k] / mean_t["SHA-256"] for k in m}
n_d_positif = int((d > 0).sum())                                                  # BLAKE2b lebih cepat pada ... run


def tumpang_tindih(a, b):
    """True bila CI 95% dua algoritma saling tumpang tindih."""
    return not (ci_waktu[a][2] < ci_waktu[b][1] or ci_waktu[b][2] < ci_waktu[a][1])


ci_tidak_tumpang_tindih = not any(tumpang_tindih(a, b) for a, b in
                                  [("SHA-256", "BLAKE2b"), ("SHA-256", "MD5"), ("MD5", "BLAKE2b")])
urutan_waktu = " < ".join(sorted(m, key=lambda k: mean_w[k]))
sd_paling_besar = max(m, key=lambda k: waktu[k]["sd"]); sd_paling_kecil = min(m, key=lambda k: waktu[k]["sd"])

# ------------------------------------------------------------------
# 6. VISUALISASI (Gambar 1-5 = sheet Visualisasi Excel; Gambar 6-7 tambahan)
# ------------------------------------------------------------------
warna = {"SHA-256": "#1E6091", "BLAKE2b": "#2A9D8F", "MD5": "#E76F51"}
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False})
simpan = lambda fig, nama, **kw: (fig.savefig(f"{OUT}/{nama}", dpi=200, **kw), plt.close(fig))

# Gambar 1. Waktu per pengulangan
fig, ax = plt.subplots(figsize=(7, 3.6))
for k, v in m.items(): ax.plot(df["Run"], df[v], marker="o", ms=3, lw=1, color=warna[k], label=k)
ax.set_xlabel("Pengulangan (Run)"); ax.set_ylabel("Waktu (ms)"); ax.legend(frameon=False, ncol=3)
ax.set_title("Gambar 1. Waktu hashing per pengulangan (100 MB)")
fig.tight_layout(); simpan(fig, "gambar1_waktu_per_run.png")

# Gambar 2. Rata-rata waktu +- CI 95%
fig, ax = plt.subplots(figsize=(5.6, 3.8))
mu = [ci_waktu[k][0] for k in m]; me = [ci_waktu[k][4] for k in m]
ax.bar(list(m), mu, yerr=me, capsize=6, color=[warna[k] for k in m], alpha=.85)
for i, v in enumerate(mu): ax.text(i, v + me[i] + 3, f"{v:.1f}", ha="center")
ax.set_xlabel("Algoritma"); ax.set_ylabel("Waktu (ms)"); ax.set_title("Gambar 2. Rata-rata waktu ± CI 95%")
fig.tight_layout(); simpan(fig, "gambar2_waktu_ci.png")

# Gambar 3. Histogram selisih d (kelas sama dengan Excel)
fig, ax = plt.subplots(figsize=(6, 3.8))
ax.bar(range(len(frek_d)), frek_d, color="#6C757D", edgecolor="white", width=.95)
ax.set_xticks(range(len(frek_d)), [f"{a}–{b}" for a, b in zip(KELAS_D[:-1], KELAS_D[1:])])
ax.set_xlabel("Kelas selisih (ms)"); ax.set_ylabel("Frekuensi")
ax.set_title("Gambar 3. Histogram selisih d = SHA-256 − BLAKE2b")
fig.tight_layout(); simpan(fig, "gambar3_histogram_selisih.png")

# Gambar 4. Rata-rata throughput +- CI 95%
fig, ax = plt.subplots(figsize=(5.6, 3.8))
mu = [ci_tput[k][0] for k in m]; me = [ci_tput[k][4] for k in m]
ax.bar(list(m), mu, yerr=me, capsize=6, color=[warna[k] for k in m], alpha=.85)
for i, v in enumerate(mu): ax.text(i, v + me[i] + 12, f"{v:.0f}", ha="center")
ax.set_xlabel("Algoritma"); ax.set_ylabel("Throughput (MB/s)"); ax.set_title("Gambar 4. Rata-rata throughput ± CI 95%")
fig.tight_layout(); simpan(fig, "gambar4_throughput_ci.png")

# Gambar 5. Boxplot waktu (gambar yang dipasang di sheet Visualisasi)
fig, ax = plt.subplots(figsize=(6.2, 4))
data_box = [df[v] for v in m.values()]
try:
    bp = ax.boxplot(data_box, tick_labels=list(m), patch_artist=True, widths=.55, medianprops=dict(color="black"))
except TypeError:                                         # matplotlib < 3.9
    bp = ax.boxplot(data_box, labels=list(m), patch_artist=True, widths=.55, medianprops=dict(color="black"))
for p, k in zip(bp["boxes"], m): p.set_facecolor(warna[k]); p.set_alpha(.75)
for i, v in enumerate(m.values(), 1):
    ax.scatter(np.random.default_rng(1).normal(i, .05, n), df[v], s=12, c="k", alpha=.45, zorder=3)
ax.set_ylabel("Waktu hashing 100 MB (ms)"); ax.set_title("Gambar 5. Boxplot waktu hashing (n = 30 per algoritma)")
fig.tight_layout(); simpan(fig, "gambar5_boxplot_waktu.png")

# Gambar 6 (tambahan). Pemeriksaan asumsi normalitas selisih: histogram + Q-Q plot
fig, axs = plt.subplots(1, 2, figsize=(9, 3.6))
axs[0].hist(d, bins=KELAS_D, color="#6C757D", edgecolor="white"); axs[0].axvline(dbar, color="r", ls="--")
axs[0].set_xlabel("d = SHA-256 − BLAKE2b (ms)"); axs[0].set_ylabel("Frekuensi"); axs[0].set_title("Histogram selisih")
stats.probplot(d, dist="norm", plot=axs[1]); axs[1].set_title("Q-Q plot selisih")
fig.suptitle("Gambar 6. Pemeriksaan asumsi normalitas selisih", y=1.02)
fig.tight_layout(); simpan(fig, "gambar6_asumsi_selisih.png", bbox_inches="tight")

# Gambar 7 (tambahan). Histogram waktu per algoritma
fig, axs = plt.subplots(1, 3, figsize=(9, 3.3), sharey=True)
for ax, (k, v) in zip(axs, m.items()):
    ax.hist(df[v], bins=8, color=warna[k], alpha=.85, edgecolor="white")
    ax.axvline(df[v].mean(), color="k", ls="--", lw=1); ax.set_title(k); ax.set_xlabel("ms")
axs[0].set_ylabel("Frekuensi")
fig.suptitle("Gambar 7. Histogram waktu hashing (garis putus-putus = rata-rata)", y=1.02)
fig.tight_layout(); simpan(fig, "gambar7_histogram_waktu.png", bbox_inches="tight")

# ------------------------------------------------------------------
# 7. CETAK & SIMPAN RINGKASAN
# ------------------------------------------------------------------
pd.set_option("display.float_format", lambda x: f"{x:,.4f}")
print("\n=== DESKRIPTIF WAKTU (ms)  [Bagian 2] ===\n", pd.DataFrame(waktu))
print("\n=== DESKRIPTIF THROUGHPUT PER PENGULANGAN (MB/s)  [Bagian 4] ===\n", pd.DataFrame(tput))
print("\nThroughput dari rata-rata waktu (100 / mean waktu, MB/s)  [Bagian 4 baris 78, Bagian 5]:",
      {k: round(float(v), 1) for k, v in thr_dari_mean.items()})
print("\n=== CI 95% rata-rata waktu (mean, bawah, atas, t, margin) ===")
for k, v in ci_waktu.items(): print(k, [round(float(i), 4) for i in v])
print("\n=== CI 95% rata-rata throughput ===")
for k, v in ci_tput.items(): print(k, [round(float(i), 4) for i in v])
print("\n=== KELAS HISTOGRAM SELISIH d (Bagian 4) ===")
for a_, b_, f in zip(KELAS_D[:-1], KELAS_D[1:], frek_d): print(f"{a_}-{b_}: {f}")
print(f"\n=== UJI t BERPASANGAN (1 arah)  [Bagian 5] ===\n"
      f"d-bar={dbar:.4f}  s_d={sd_d:.4f}  SE={se_d:.4f}  t={t_stat:.4f}  df={dfree}  p={p_one:.3e}")
for a, kk in keputusan.items():
    print(f"alpha={a}: t-kritis={kk['t_kritis']:.4f} -> {'TOLAK H0' if kk['tolak_H0'] else 'GAGAL TOLAK H0'}")
print(f"CI95% mu_d = ({ci_d[0]:.4f}, {ci_d[1]:.4f}); batas bawah satu sisi = {lb_one:.4f}")
print(f"Shapiro d: W={sw.statistic:.4f} p={sw.pvalue:.4f}; Jarque-Bera p={jb.pvalue:.4f}; "
      f"skewness d={skew_d:.4f}; outlier d={out_d}")
print(f"Wilcoxon: W={wil.statistic} p={wil.pvalue:.3e}; Welch: t={welch.statistic:.4f} p={welch.pvalue:.3e}")
print(f"Sensitivitas tanpa outlier (Run {run_outlier_d}): n={len(d_tanpa)} dbar={d_tanpa.mean():.4f} "
      f"t={t_sens:.4f} p={p_sens:.3e}")
print(f"Cohen dz={dz:.4f}; hemat={pct_hemat:.2f}%; speedup={speedup:.4f}x")
print("\n=== INTERPRETASI PERBANDINGAN  [Bagian 6] ===")
print("Urutan waktu (tercepat -> terlambat):", urutan_waktu)
print("Peringkat kecepatan (1 = tercepat):", peringkat)
print("Selisih waktu terhadap SHA-256 (%):", {k: round(float(v), 2) for k, v in selisih_pct_vs_sha.items()})
print("Throughput relatif terhadap SHA-256 (x):", {k: round(float(v), 3) for k, v in thr_relatif.items()})
print(f"SD terbesar: {sd_paling_besar} ({waktu[sd_paling_besar]['sd']:.2f} ms); "
      f"SD terkecil: {sd_paling_kecil} ({waktu[sd_paling_kecil]['sd']:.2f} ms)")
print("CI 95% ketiga algoritma tidak saling tumpang tindih:", ci_tidak_tumpang_tindih)
print(f"BLAKE2b lebih cepat pada {n_d_positif} dari {nd} pengulangan")
for kk, v in pasangan.items():
    print(f"{kk}: selisih={v['mean_selisih']:.3f} ms  t={v['t']:.3f}  p={v['p_satu_arah']:.3e}  p_bonf={v['p_bonferroni']:.3e}")
print("\nKorelasi antar-metode:\n", korel)


def conv(o):
    if isinstance(o, (np.floating, np.integer)): return o.item()
    if isinstance(o, np.bool_): return bool(o)
    raise TypeError(type(o))


hasil = {
  "waktu": waktu, "throughput": tput, "throughput_dari_mean_waktu": thr_dari_mean,
  "ci_waktu": {k: [float(i) for i in v] for k, v in ci_waktu.items()},
  "ci_throughput": {k: [float(i) for i in v] for k, v in ci_tput.items()},
  "kelas_selisih": {f"{a}-{b}": int(f) for a, b, f in zip(KELAS_D[:-1], KELAS_D[1:], frek_d)},
  "uji": {"dbar": dbar, "sd_d": sd_d, "se_d": se_d, "t": t_stat, "df": dfree, "p_satu_arah": p_one,
          "keputusan": {str(a): kk for a, kk in keputusan.items()},
          "ci95_mu_d": list(ci_d), "lb_satu_sisi_95": lb_one,
          "shapiro_d": [sw.statistic, sw.pvalue], "jb_d": [jb.statistic, jb.pvalue], "outlier_d": out_d,
          "shapiro_metode": {k: [r.statistic, r.pvalue] for k, r in sw_metode.items()},
          "wilcoxon": [wil.statistic, wil.pvalue], "welch": [welch.statistic, welch.pvalue],
          "sens": {"run": run_outlier_d, "n": len(d_tanpa), "dbar": d_tanpa.mean(), "sd": d_tanpa.std(ddof=1),
                   "t": t_sens, "p": p_sens},
          "cohen_dz": dz, "pct_hemat": pct_hemat, "speedup": speedup, "skew_d": skew_d},
  "interpretasi": {"urutan_waktu": urutan_waktu, "peringkat": peringkat,
                   "selisih_pct_vs_sha256": selisih_pct_vs_sha, "throughput_relatif": thr_relatif,
                   "ci_tidak_tumpang_tindih": ci_tidak_tumpang_tindih, "n_d_positif": n_d_positif},
  "pasangan": pasangan, "korelasi": korel.values.tolist(),
}
with open(os.path.join(BASE, "hasil_python.json"), "w", encoding="utf-8") as f:
    json.dump(hasil, f, indent=1, default=conv, ensure_ascii=False)

# ------------------------------------------------------------------
# 8. PERBANDINGAN OTOMATIS EXCEL vs PYTHON (Bagian 2 dan Bagian 5 lembar kerja)
# ------------------------------------------------------------------
def angka(v):
    """Ubah isi sel menjadi (nilai, toleransi). Toleransi menyesuaikan jumlah desimal yang tampil (CSV)."""
    if v is None or (isinstance(v, float) and np.isnan(v)) or str(v).strip() in ("", "nan"):
        return None
    if isinstance(v, (int, float, np.number)):
        return float(v), abs(float(v)) * 1e-6 + 1e-9
    s = str(v).strip().replace(",", ".")
    pct = s.endswith("%"); s = s.rstrip("%")
    try:
        x = float(s)
    except ValueError:
        return None
    if "E" in s.upper():                                   # notasi ilmiah (mis. p-value)
        tol = abs(x) * 1e-4
    else:
        des = len(s.split(".")[1]) if "." in s else 0
        tol = 0.5 * 10 ** (-des) * 1.01
    return (x / 100, tol / 100) if pct else (x, tol)


def bandingkan_excel():
    try:
        tabel = baca_tabel_mentah(PATH)
        raw = tabel.get(SHEET_LEMBAR, tabel.get("csv"))
        if raw is None:
            print(f"\n[Perbandingan Excel] Sheet '{SHEET_LEMBAR}' tidak ditemukan; dilewati.")
            return
        kol0 = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[:, 0]]
        awal = lambda p: next((i for i, s in enumerate(kol0) if s.startswith(p)), None)
        b3, b5 = awal("BAGIAN 3"), awal("BAGIAN 5")
        cari = lambda p, rentang, isi=None: next((i for i in rentang if kol0[i].startswith(p)
                                                  and (isi is None or isi in kol0[i])), None)
        urut = ["SHA-256", "BLAKE2b", "MD5"]
        cek = []                                           # (nama, baris, kolom, nilai python)
        if b3:                                             # Bagian 2: kolom B, C, D = SHA-256, BLAKE2b, MD5
            peta2 = [("Jumlah Sampel", "n", None), ("Mean", "mean", None), ("Median", "median", None),
                     ("Standar Deviasi", "sd", None), ("Minimum", "min", None), ("Kuartil 1", "q1", None),
                     ("Kuartil 3", "q3", None), ("Maksimum", "max", None), ("Skewness", "skew", None)]
            for awalan, kunci, _ in peta2:
                i = cari(awalan, range(0, b3))
                for j, k in enumerate(urut):
                    cek.append((f"{awalan} waktu {k}", i, j + 1, waktu[k][kunci]))
            for awalan, isi, idx in [("95% CI", "Batas Bawah", 1), ("95% CI", "Batas Atas", 2)]:
                i = cari(awalan, range(0, b3), isi)
                for j, k in enumerate(urut):
                    cek.append((f"{isi} CI 95% waktu {k}", i, j + 1, ci_waktu[k][idx]))
        if b5:                                             # Bagian 5: nilai di kolom B
            r5 = range(b5, len(kol0))
            peta5 = [("n pasangan", None, nd), ("Rata-rata selisih", None, dbar),
                     ("Simpangan baku selisih", None, sd_d), ("Galat baku", None, se_d),
                     ("Derajat bebas", None, dfree), ("t hitung", None, t_stat),
                     ("p-value satu arah", None, p_one),
                     ("t kritis", "0,05", keputusan[0.05]["t_kritis"]), ("t kritis", "0,10", keputusan[0.10]["t_kritis"]),
                     ("CI 95%", "batas bawah", ci_d[0]), ("CI 95%", "batas atas", ci_d[1]),
                     ("Skewness selisih", None, skew_d), ("Penghematan waktu", None, pct_hemat / 100),
                     ("Throughput SHA-256", None, thr_dari_mean["SHA-256"]),
                     ("Throughput BLAKE2b", None, thr_dari_mean["BLAKE2b"]),
                     ("Throughput MD5", None, thr_dari_mean["MD5"])]
            for awalan, isi, nilai in peta5:
                nama = awalan + (f" ({isi})" if isi else "")
                cek.append((f"Bagian 5: {nama}", cari(awalan, r5, isi), 1, nilai))
        else:
            print("\n[Perbandingan Excel] Bagian 5 tidak ditemukan di lembar kerja; hanya Bagian 2 yang dibandingkan.")

        baris_out = []
        for nama, i, j, nilai_py in cek:
            ex = angka(raw.iloc[i, j]) if i is not None else None
            if ex is None:
                baris_out.append((nama, None, nilai_py, None, "Tidak ada nilai di Excel")); continue
            xv, tol = ex
            sel = abs(xv - nilai_py)
            baris_out.append((nama, xv, float(nilai_py), sel, "Sama" if sel <= tol else "Periksa"))
        hasil_bd = pd.DataFrame(baris_out, columns=["Besaran", "Excel", "Python", "|Selisih|", "Status"])
        hasil_bd.to_csv(os.path.join(BASE, "perbandingan_excel_python.csv"), index=False, encoding="utf-8-sig")
        pd.set_option("display.float_format", lambda x: f"{x:,.6g}")
        pd.set_option("display.width", 200)
        print("\n=== PERBANDINGAN EXCEL vs PYTHON ===\n", hasil_bd.to_string(index=False))
        ada = hasil_bd[hasil_bd["Status"] != "Tidak ada nilai di Excel"]
        print(f"\nSama: {(ada['Status'] == 'Sama').sum()} dari {len(ada)} besaran yang ditemukan di Excel "
              f"(tersimpan di perbandingan_excel_python.csv)")
    except Exception as e:                                 # pencocokan bersifat tambahan, jangan hentikan analisis
        print(f"\n[Perbandingan Excel] Dilewati karena: {type(e).__name__}: {e}")


bandingkan_excel()
print("\nSelesai. Grafik di ./fig, ringkasan di hasil_python.json")
