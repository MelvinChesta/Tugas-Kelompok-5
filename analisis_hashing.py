# -*- coding: utf-8 -*-
"""
PROYEK UAS STATISTIK - Topik 5: Hashing (SHA-256 vs BLAKE2b vs MD5)
Analisis: statistik deskriptif, visualisasi, estimasi (CI 95%), uji hipotesis berpasangan
Jalankan:  python analisis_hashing.py [path_excel]
Keluaran:  folder ./fig (grafik PNG) dan hasil_python.json (ringkasan angka)
"""
import sys, json, os
import numpy as np
import pandas as pd
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

BASE = os.path.dirname(os.path.abspath(__file__))   # folder tempat script berada
PATH = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, "Analisis Hashing Excel.xlsx")
OUT = os.path.join(BASE, "fig"); os.makedirs(OUT, exist_ok=True)
UKURAN_MB = 100.0
ALPHAS = (0.05, 0.10)

if not os.path.exists(PATH):
    sys.exit(f"File Excel tidak ditemukan: {PATH}\n"
             "Letakkan 'Analisis Hashing Excel.xlsx' di folder yang sama dengan script ini, "
             "atau jalankan: python analisis_hashing.py \"alamat\\file.xlsx\"")
# ------------------------------------------------------------------
# 1. PEMBACAAN & PEMERIKSAAN DATA (Anggota: pengelolaan data)
# ------------------------------------------------------------------
df = pd.read_excel(PATH, sheet_name="DataMentah")
print("Dimensi:", df.shape); print(df.dtypes)
print("Data kosong per kolom:\n", df.isna().sum())
print("Duplikasi Run:", df["Run"].duplicated().sum())
m = {"SHA-256": "SHA256_100MB_ms", "BLAKE2b": "BLAKE2b_100MB_ms", "MD5": "MD5_100MB_ms"}
n = len(df)

# Throughput (MB/s) = 100 MB / (waktu ms / 1000), dihitung per pengulangan
thr = pd.DataFrame({k: UKURAN_MB / (df[v] / 1000.0) for k, v in m.items()})

# ------------------------------------------------------------------
# 2. STATISTIK DESKRIPTIF (Anggota: statistik deskriptif)
# ------------------------------------------------------------------
def deskriptif(x):
    x = pd.Series(x)
    q1, q3 = x.quantile(0.25), x.quantile(0.75)      # metode linear = QUARTILE.INC Excel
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
# 3. ESTIMASI: CI 95% rata-rata (distribusi t, df = n-1)
# ------------------------------------------------------------------
def ci_mean(x, conf=0.95):
    x = pd.Series(x); df_ = len(x) - 1
    tcrit = stats.t.ppf(1 - (1 - conf) / 2, df_)
    me = tcrit * x.sem()
    return x.mean(), x.mean() - me, x.mean() + me, tcrit, me

ci_waktu = {k: ci_mean(df[v]) for k, v in m.items()}
ci_tput = {k: ci_mean(thr[k]) for k in m}

# ------------------------------------------------------------------
# 4. UJI HIPOTESIS BERPASANGAN SATU ARAH (SHA-256 vs BLAKE2b)
#    d_i = SHA256_i - BLAKE2b_i ;  H0: mu_d <= 0 ; H1: mu_d > 0
# ------------------------------------------------------------------
d = df[m["SHA-256"]] - df[m["BLAKE2b"]]
nd, dbar, sd_d = len(d), d.mean(), d.std(ddof=1)
se_d = sd_d / np.sqrt(nd); dfree = nd - 1
t_stat = dbar / se_d
p_one = stats.t.sf(t_stat, dfree)                   # p-value satu arah (ekor kanan)
res_scipy = stats.ttest_rel(df[m["SHA-256"]], df[m["BLAKE2b"]], alternative="greater")
assert abs(res_scipy.statistic - t_stat) < 1e-9 and abs(res_scipy.pvalue - p_one) < 1e-12

# Asumsi: normalitas selisih (Shapiro-Wilk, Jarque-Bera), outlier selisih
sw = stats.shapiro(d); jb = stats.jarque_bera(d)
q1d, q3d = d.quantile([.25, .75]); iqrd = q3d - q1d
out_d = int(((d < q1d - 1.5 * iqrd) | (d > q3d + 1.5 * iqrd)).sum())
# Normalitas tiap metode (informasi tambahan)
sw_metode = {k: stats.shapiro(df[v]) for k, v in m.items()}

keputusan = {}
for a in ALPHAS:
    tkrit = stats.t.ppf(1 - a, dfree)
    keputusan[a] = {"t_kritis": tkrit, "tolak_H0": bool(t_stat > tkrit),
                    "p_lt_alpha": bool(p_one < a)}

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

# Perbandingan pasangan lain (pelengkap deskriptif; Bonferroni untuk 3 uji)
pasangan = {}
for a_, b_ in [("SHA-256", "MD5"), ("MD5", "BLAKE2b"), ("SHA-256", "BLAKE2b")]:
    r = stats.ttest_rel(df[m[a_]], df[m[b_]], alternative="greater")
    selisih = df[m[a_]] - df[m[b_]]
    pasangan[f"{a_} - {b_}"] = {"mean_selisih": selisih.mean(), "t": r.statistic,
                                "p_satu_arah": r.pvalue, "p_bonferroni": min(1, r.pvalue * 3)}

# Korelasi antar-metode per Run (menilai manfaat pemasangan)
korel = df[list(m.values())].corr().round(4)

# ------------------------------------------------------------------
# 5. VISUALISASI
# ------------------------------------------------------------------
warna = {"SHA-256": "#1E6091", "BLAKE2b": "#2A9D8F", "MD5": "#E76F51"}
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False})

# (a) Boxplot waktu
fig, ax = plt.subplots(figsize=(6.2, 4))
bp = ax.boxplot([df[v] for v in m.values()], tick_labels=list(m), patch_artist=True, widths=.55,
                medianprops=dict(color="black"))
for p, k in zip(bp["boxes"], m): p.set_facecolor(warna[k]); p.set_alpha(.75)
for i, v in enumerate(m.values(), 1):
    ax.scatter(np.random.default_rng(1).normal(i, .05, n), df[v], s=12, c="k", alpha=.45, zorder=3)
ax.set_ylabel("Waktu hashing 100 MB (ms)"); ax.set_title("Gambar 1. Boxplot waktu hashing (n = 30 per algoritma)")
fig.tight_layout(); fig.savefig(f"{OUT}/boxplot_waktu.png", dpi=200); plt.close(fig)

# (b) Histogram waktu
fig, axs = plt.subplots(1, 3, figsize=(9, 3.3), sharey=True)
for ax, (k, v) in zip(axs, m.items()):
    ax.hist(df[v], bins=8, color=warna[k], alpha=.85, edgecolor="white")
    ax.axvline(df[v].mean(), color="k", ls="--", lw=1); ax.set_title(k); ax.set_xlabel("ms")
axs[0].set_ylabel("Frekuensi")
fig.suptitle("Gambar 2. Histogram waktu hashing (garis putus-putus = rata-rata)", y=1.02)
fig.tight_layout(); fig.savefig(f"{OUT}/histogram_waktu.png", dpi=200, bbox_inches="tight"); plt.close(fig)

# (c) Waktu per pengulangan
fig, ax = plt.subplots(figsize=(7, 3.6))
for k, v in m.items(): ax.plot(df["Run"], df[v], marker="o", ms=3, lw=1, color=warna[k], label=k)
ax.set_xlabel("Pengulangan (Run)"); ax.set_ylabel("Waktu (ms)"); ax.legend(frameon=False, ncol=3)
ax.set_title("Gambar 3. Waktu hashing per pengulangan")
fig.tight_layout(); fig.savefig(f"{OUT}/garis_run.png", dpi=200); plt.close(fig)

# (d) Rata-rata throughput dengan CI 95%
fig, ax = plt.subplots(figsize=(5.6, 3.8))
mu = [ci_tput[k][0] for k in m]; me = [ci_tput[k][4] for k in m]
ax.bar(list(m), mu, yerr=me, capsize=6, color=[warna[k] for k in m], alpha=.85)
for i, v in enumerate(mu): ax.text(i, v + me[i] + 12, f"{v:.0f}", ha="center")
ax.set_ylabel("Throughput (MB/s)"); ax.set_title("Gambar 4. Rata-rata throughput ± CI 95%")
fig.tight_layout(); fig.savefig(f"{OUT}/throughput_ci.png", dpi=200); plt.close(fig)

# (e) Selisih berpasangan: histogram + QQ-plot
fig, axs = plt.subplots(1, 2, figsize=(9, 3.6))
axs[0].hist(d, bins=8, color="#6C757D", edgecolor="white"); axs[0].axvline(dbar, color="r", ls="--")
axs[0].set_xlabel("d = SHA-256 − BLAKE2b (ms)"); axs[0].set_ylabel("Frekuensi"); axs[0].set_title("Histogram selisih")
stats.probplot(d, dist="norm", plot=axs[1]); axs[1].set_title("Q-Q plot selisih")
fig.suptitle("Gambar 5. Pemeriksaan asumsi normalitas selisih", y=1.02)
fig.tight_layout(); fig.savefig(f"{OUT}/asumsi_selisih.png", dpi=200, bbox_inches="tight"); plt.close(fig)

# ------------------------------------------------------------------
# 6. CETAK & SIMPAN RINGKASAN
# ------------------------------------------------------------------
pd.set_option("display.float_format", lambda x: f"{x:,.4f}")
print("\n=== DESKRIPTIF WAKTU (ms) ===\n", pd.DataFrame(waktu))
print("\n=== DESKRIPTIF THROUGHPUT (MB/s) ===\n", pd.DataFrame(tput))
print("\n=== CI 95% rata-rata waktu (mean, bawah, atas, t, ME) ===")
for k, v in ci_waktu.items(): print(k, [round(float(i), 4) for i in v])
print("\n=== CI 95% rata-rata throughput ===")
for k, v in ci_tput.items(): print(k, [round(float(i), 4) for i in v])
print(f"\n=== UJI t BERPASANGAN (1 arah) ===\nd-bar={dbar:.4f}  s_d={sd_d:.4f}  SE={se_d:.4f}  t={t_stat:.4f}  df={dfree}  p={p_one:.3e}")
for a, kk in keputusan.items():
    print(f"alpha={a}: t-kritis={kk['t_kritis']:.4f} -> {'TOLAK H0' if kk['tolak_H0'] else 'GAGAL TOLAK H0'}")
print(f"CI95% mu_d = ({ci_d[0]:.4f}, {ci_d[1]:.4f}); batas bawah satu sisi = {lb_one:.4f}")
print(f"Shapiro d: W={sw.statistic:.4f} p={sw.pvalue:.4f}; Jarque-Bera p={jb.pvalue:.4f}; outlier d={out_d}")
print(f"Wilcoxon: W={wil.statistic} p={wil.pvalue:.3e}; Welch: t={welch.statistic:.4f} p={welch.pvalue:.3e}")
print(f"Sensitivitas tanpa outlier (Run {run_outlier_d}): n={len(d_tanpa)} dbar={d_tanpa.mean():.4f} t={t_sens:.4f} p={p_sens:.3e}")
print(f"Cohen dz={dz:.4f}; hemat={pct_hemat:.2f}%; speedup={speedup:.4f}x")
print("\nKorelasi antar-metode:\n", korel)

def conv(o):
    if isinstance(o, (np.floating, np.integer)): return o.item()
    if isinstance(o, np.bool_): return bool(o)
    raise TypeError(type(o))

hasil = {
  "waktu": waktu, "throughput": tput,
  "ci_waktu": {k: [float(i) for i in v] for k, v in ci_waktu.items()},
  "ci_throughput": {k: [float(i) for i in v] for k, v in ci_tput.items()},
  "uji": {"dbar": dbar, "sd_d": sd_d, "se_d": se_d, "t": t_stat, "df": dfree, "p_satu_arah": p_one,
          "keputusan": {str(a): kk for a, kk in keputusan.items()},
          "ci95_mu_d": list(ci_d), "lb_satu_sisi_95": lb_one,
          "shapiro_d": [sw.statistic, sw.pvalue], "jb_d": [jb.statistic, jb.pvalue], "outlier_d": out_d,
          "shapiro_metode": {k: [r.statistic, r.pvalue] for k, r in sw_metode.items()},
          "wilcoxon": [wil.statistic, wil.pvalue], "welch": [welch.statistic, welch.pvalue],
          "sens": {"run": run_outlier_d, "n": len(d_tanpa), "dbar": d_tanpa.mean(), "sd": d_tanpa.std(ddof=1), "t": t_sens, "p": p_sens},
          "cohen_dz": dz, "pct_hemat": pct_hemat, "speedup": speedup,
          "skew_d": stats.skew(d, bias=False)},
  "pasangan": pasangan, "korelasi": korel.values.tolist(),
}
with open(os.path.join(BASE, "hasil_python.json"), "w") as f: json.dump(hasil, f, indent=1, default=conv)
print("\nSelesai. Grafik di ./fig, ringkasan di hasil_python.json")