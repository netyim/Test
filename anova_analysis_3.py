# -*- coding: utf-8 -*-
"""
================================================================================
  anova_analysis_3.py
  ── ANOVA_project ──
  2개 이상 조건의 정규성·등분산성·ANOVA·Tukey 사후검정·최적조건 선택
================================================================================
폴더 구조:
    ANOVA_project/
    ├── anova_analysis_3.py     ← 이 파일
    ├── data.xlsx  또는  data.csv
    └── report/                 ← 자동 생성
        └── report_3_2026-05-22_1010.html
================================================================================
"""

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 0 ─ 필수 패키지 자동 설치                                            ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
import subprocess, sys, importlib

# Windows 콘솔의 기본 코드페이지(cp949 등)에서는 ✔, ▶ 같은 유니코드 기호를
# 출력할 때 UnicodeEncodeError가 발생하므로, 표준출력/표준에러를 UTF-8로 강제 전환한다.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# 실행파일(.exe)로 패키징된 경우에는 모든 라이브러리가 이미 내장되어 있으므로
# pip 자동 설치 단계를 건너뛴다 (frozen 상태에서 pip 호출 시 실행파일 자신을
# 재귀적으로 실행하려는 오류가 발생할 수 있음).
_FROZEN = getattr(sys, "frozen", False)

if not _FROZEN:
    _REQUIRED = {
        "numpy":       "numpy",
        "pandas":      "pandas",
        "matplotlib":  "matplotlib",
        "scipy":       "scipy",
        "statsmodels": "statsmodels",
        "openpyxl":    "openpyxl",
        "seaborn":     "seaborn",
    }

    print("=" * 62)
    print("  [STEP 0]  필수 패키지 확인 / 자동 설치")
    print("=" * 62)
    for _imp, _pip in _REQUIRED.items():
        try:
            importlib.import_module(_imp)
            print(f"  ✔  {_pip:20s}  이미 설치됨")
        except ImportError:
            print(f"  ▶  {_pip:20s}  설치 중 ...", flush=True)
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", "--quiet", _pip])
            print(f"  ✔  {_pip:20s}  설치 완료")
    print()

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 1 ─ 라이브러리 임포트                                                ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
import warnings, io, base64, webbrowser
warnings.filterwarnings("ignore")

from pathlib   import Path
from datetime  import datetime
from itertools import combinations

import numpy  as np
import pandas as pd
import seaborn as sns

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot    as plt
import matplotlib.gridspec  as gridspec
import matplotlib.ticker    as mticker
import matplotlib.font_manager as fm

from scipy        import stats
from scipy.stats  import anderson, levene, bartlett
from scipy.stats  import f as f_dist, t as t_dist

from statsmodels.stats.multicomp import pairwise_tukeyhsd

import tkinter as tk
from tkinter import ttk, messagebox

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 2 ─ 경로 설정                                                        ║
# ║  ★ 보고서 폴더: report/  파일명: report_3_2026-05-22_1010.html              ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
# 실행파일(.exe)로 더블클릭 실행된 경우 exe가 위치한 폴더를,
# 파이썬 스크립트로 실행된 경우 이 파일이 위치한 폴더를 기준 경로로 사용한다.
BASE_DIR   = Path(sys.executable).parent if _FROZEN else Path(__file__).parent
REPORT_DIR = BASE_DIR / "report"
REPORT_DIR.mkdir(exist_ok=True)

def _find_data_file() -> Path:
    for fname in ("data.xlsx", "data.xls", "data.csv", "data.txt"):
        p = BASE_DIR / fname
        if p.exists():
            return p
    raise FileNotFoundError(
        f"\n[오류] 데이터 파일을 찾을 수 없습니다.\n"
        f"  폴더: {BASE_DIR}\n"
        f"  data.xlsx 또는 data.csv 를 넣고 재실행하세요."
    )

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 3 ─ 한글 폰트 설정 (그래프 한글 깨짐 절대 방지)                      ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def _setup_font() -> str:
    import platform
    system = platform.system()

    if system == "Windows":
        candidates = ["Malgun Gothic", "맑은 고딕",
                      "NanumGothic", "NanumBarunGothic", "Gulim"]
    elif system == "Darwin":
        candidates = ["Apple SD Gothic Neo", "AppleGothic",
                      "NanumGothic", "NanumBarunGothic"]
    else:
        candidates = ["NanumGothic", "NanumBarunGothic",
                      "UnDotum", "Gulim", "DejaVu Sans"]

    available = {f.name for f in fm.fontManager.ttflist}
    chosen    = None
    for name in candidates:
        if name in available:
            chosen = name
            break

    if chosen is None and system not in ("Windows", "Darwin"):
        fm._load_fontmanager(try_read_cache=False)
        available = {f.name for f in fm.fontManager.ttflist}
        for name in candidates:
            if name in available:
                chosen = name
                break

    if chosen is None:
        for f in fm.fontManager.ttflist:
            if any(k in f.name for k in
                   ("Gothic", "고딕", "굴림", "바탕", "Nanum", "dotum")):
                chosen = f.name
                break

    if chosen:
        plt.rcParams["font.family"] = chosen

    plt.rcParams["axes.unicode_minus"] = False
    return chosen or "default"

FONT_NAME = _setup_font()
plt.rcParams.update({
    "figure.facecolor":  "white",
    "axes.facecolor":    "#FAFAFA",
    "axes.spines.top":   False,
    "axes.spines.right": False,
    "grid.alpha":        0.35,
    "grid.linestyle":    "--",
    "figure.dpi":        110,
})

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 4 ─ 데이터 로드                                                      ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def load_data() -> pd.DataFrame:
    fpath = _find_data_file()
    ext   = fpath.suffix.lower()
    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(fpath, engine="openpyxl")
    else:
        df = pd.read_csv(fpath, sep=None, engine="python", encoding="utf-8-sig")

    df = df.select_dtypes(include=[np.number])
    if df.shape[1] < 2:
        raise ValueError("수치형 컬럼이 2개 이상이어야 합니다.")

    print(f"[데이터 로드 완료]  파일: {fpath.name}  |  "
          f"{df.shape[0]}행 × {df.shape[1]}열")
    print(df.to_string(index=False))
    print()
    return df

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 5 ─ 기초 통계량  (소수점 2자리)                                      ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def basic_stats(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for col in df.columns:
        s = df[col].dropna()
        rows.append({
            "조건":     str(col),
            "N":        int(len(s)),
            "평균":     round(float(s.mean()),      2),
            "중앙값":   round(float(s.median()),    2),
            "표준편차": round(float(s.std(ddof=1)), 2),
            "분산":     round(float(s.var(ddof=1)), 2),
            "최솟값":   round(float(s.min()),       2),
            "최댓값":   round(float(s.max()),       2),
            "왜도":     round(float(s.skew()),      2),
            "첨도":     round(float(s.kurtosis()),  2),
        })
    return pd.DataFrame(rows)

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 6 ─ Anderson-Darling 정규성 검정  (AD·p → 소수점 3자리)             ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def _ad_pvalue(A2: float, n: int) -> float:
    A2c = A2 * (1.0 + 0.75 / n + 2.25 / n ** 2)
    if   A2c >= 0.600: p = np.exp( 1.2937 -  5.709 * A2c + 0.0186 * A2c ** 2)
    elif A2c >= 0.340: p = np.exp( 0.9177 -  4.279 * A2c - 1.3800 * A2c ** 2)
    elif A2c >  0.200: p = 1.0 - np.exp(-8.3180 + 42.796 * A2c - 59.938 * A2c ** 2)
    else:              p = 1.0 - np.exp(-13.436 + 101.14 * A2c - 223.73 * A2c ** 2)
    return float(np.clip(p, 1e-6, 1.0))

def run_anderson_darling(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for col in df.columns:
        s = df[col].dropna().values
        n = len(s)
        if n < 3:
            rows.append({"조건": str(col), "N": n,
                         "AD 통계량": np.nan, "P-value": np.nan,
                         "정규성(α=0.05)": "데이터 부족"})
            continue
        result = anderson(s, dist="norm")
        A2     = float(result.statistic)
        pval   = _ad_pvalue(A2, n)
        rows.append({
            "조건":           str(col),
            "N":              n,
            "AD 통계량":      round(A2,   3),
            "P-value":        round(pval, 3),
            "정규성(α=0.05)": "정규분포 만족 ✔" if pval > 0.05 else "정규분포 불만족 ✖",
        })
    return pd.DataFrame(rows)

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 7 ─ 정규성 그래프                                                    ║
# ║  ★ 히스토그램 + 정규확률도: figsize 동일, 40% 폭 2열 배치용                ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def plot_normality_pair(col: str, s: np.ndarray,
                        ad_val: float, pv_val: float,
                        color: str) -> tuple:
    ad_str = f"{ad_val:.3f}" if not np.isnan(ad_val) else "—"
    pv_str = f"{pv_val:.3f}" if not np.isnan(pv_val) else "—"
    ann_kw = dict(boxstyle="round,pad=0.3", facecolor="#FFFDE7",
                  alpha=0.88, edgecolor="#FDD835")

    # ── 히스토그램 ──────────────────────────────────────────
    fig_h, ax_h = plt.subplots(figsize=(4.2, 4.0))
    bins = max(5, int(np.ceil(np.sqrt(len(s)))))
    ax_h.hist(s, bins=bins, color=color, edgecolor="white",
              linewidth=0.8, alpha=0.85, density=True, zorder=3)
    xr = np.linspace(s.min() - s.std(), s.max() + s.std(), 200)
    ax_h.plot(xr, stats.norm.pdf(xr, s.mean(), s.std(ddof=1)),
              "k--", lw=1.6, label="정규분포")
    ax_h.set_title(f"{col} — 히스토그램", fontsize=9, fontweight="bold", pad=4)
    ax_h.set_xlabel("값",  fontsize=8)
    ax_h.set_ylabel("밀도", fontsize=8)
    ax_h.tick_params(axis="both", labelsize=8)
    ax_h.text(0.97, 0.95, f"AD = {ad_str}\nP  = {pv_str}",
              transform=ax_h.transAxes, ha="right", va="top",
              fontsize=8, bbox=ann_kw)
    ax_h.legend(fontsize=7)
    ax_h.grid(True)
    ax_h.xaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    ax_h.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    fig_h.tight_layout(pad=0.6)

    # ── 정규확률도 ──────────────────────────────────────────
    fig_q, ax_q = plt.subplots(figsize=(4.2, 4.0))
    (osm, osr), (slope, intercept, _) = stats.probplot(s, dist="norm")
    ax_q.scatter(osm, osr, s=25, color=color, edgecolors="k",
                 linewidths=0.4, alpha=0.85, zorder=3)
    lx = np.array([osm.min(), osm.max()])
    ax_q.plot(lx, slope * lx + intercept, "r--", lw=1.6)
    ax_q.set_title(f"{col} — 정규확률지", fontsize=9, fontweight="bold", pad=4)
    ax_q.set_xlabel("이론적 분위수", fontsize=8)
    ax_q.set_ylabel("표본 분위수",   fontsize=8)
    ax_q.tick_params(axis="both", labelsize=8)
    ax_q.text(0.03, 0.95, f"AD = {ad_str}\nP  = {pv_str}",
              transform=ax_q.transAxes, ha="left", va="top",
              fontsize=8, bbox=ann_kw)
    ax_q.grid(True)
    ax_q.xaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    ax_q.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    fig_q.tight_layout(pad=0.6)

    return fig_h, fig_q

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 8 ─ 등분산성 검정                                                    ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def run_equal_variance(df: pd.DataFrame) -> dict:
    groups       = [df[c].dropna().values for c in df.columns]
    lev_f, lev_p = levene(*groups, center="median")
    bar_f, bar_p = bartlett(*groups)
    return {
        "levene_F":           round(float(lev_f), 2),
        "levene_p":           round(float(lev_p), 3),
        "bartlett_F":         round(float(bar_f), 2),
        "bartlett_p":         round(float(bar_p), 3),
        "equal_var_levene":   lev_p > 0.05,
        "equal_var_bartlett": bar_p > 0.05,
    }

def ev_summary_df(ev: dict) -> pd.DataFrame:
    return pd.DataFrame([
        {"검정법": "Levene (중앙값 기준)",
         "통계량": ev["levene_F"],   "P-value": ev["levene_p"],
         "등분산(α=0.05)": "등분산 ✔" if ev["equal_var_levene"]   else "이분산 ✖"},
        {"검정법": "Bartlett (정규분포 가정)",
         "통계량": ev["bartlett_F"], "P-value": ev["bartlett_p"],
         "등분산(α=0.05)": "등분산 ✔" if ev["equal_var_bartlett"] else "이분산 ✖"},
    ])

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 9 ─ One-Way ANOVA                                                    ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def run_anova(df: pd.DataFrame) -> dict:
    groups     = [df[c].dropna().values for c in df.columns]
    all_data   = np.concatenate(groups)
    grand_mean = all_data.mean()
    k = len(groups); N = len(all_data)

    ss_between = sum(len(g) * (g.mean() - grand_mean) ** 2 for g in groups)
    ss_within  = sum(np.sum((g - g.mean()) ** 2)          for g in groups)
    ss_total   = ss_between + ss_within
    df_b = k - 1; df_w = N - k; df_t = N - 1
    ms_b = ss_between / df_b if df_b else np.nan
    ms_w = ss_within  / df_w if df_w else np.nan
    F    = ms_b / ms_w       if ms_w  else np.nan
    p    = 1.0 - f_dist.cdf(F, df_b, df_w)

    return {
        "k": k, "N": N,
        "ss_between": ss_between, "ss_within": ss_within, "ss_total": ss_total,
        "df_between": df_b, "df_within": df_w, "df_total": df_t,
        "ms_between": ms_b, "ms_within": ms_w,
        "F": F, "p": p,
        "pooled_std":  np.sqrt(ms_w) if ms_w else np.nan,
        "significant": p < 0.05,
    }

def anova_table_df(an: dict) -> pd.DataFrame:
    return pd.DataFrame([
        {"변동 원인": "처리 (Between)",
         "SS": round(an["ss_between"], 2), "df": an["df_between"],
         "MS": round(an["ms_between"], 2), "F":  round(an["F"], 2),
         "P-value": round(an["p"], 3)},
        {"변동 원인": "오차 (Within)",
         "SS": round(an["ss_within"],  2), "df": an["df_within"],
         "MS": round(an["ms_within"],  2), "F": "", "P-value": ""},
        {"변동 원인": "전체 (Total)",
         "SS": round(an["ss_total"],   2), "df": an["df_total"],
         "MS": "", "F": "", "P-value": ""},
    ])

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 10 ─ 95% 신뢰구간 그래프                                             ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def plot_ci_pooled(df: pd.DataFrame, an: dict) -> plt.Figure:
    groups     = df.columns.tolist()
    pooled_std = an["pooled_std"]
    df_within  = an["df_within"]
    t_crit     = t_dist.ppf(0.975, df_within)
    COLORS     = ["#4472C4","#ED7D31","#A9D18E","#FF6B6B",
                  "#845EC2","#00C9A7","#F9F871"]

    x_pos  = np.arange(len(groups))
    means  = [df[c].dropna().mean()            for c in groups]
    ns     = [df[c].dropna().shape[0]          for c in groups]
    errors = [t_crit * pooled_std / np.sqrt(n) for n in ns]

    fig, ax = plt.subplots(
        figsize=(min(8.0, max(5.5, 1.5 * len(groups) + 2)), 4.5))

    for i, (col, m, err) in enumerate(zip(groups, means, errors)):
        clr = COLORS[i % len(COLORS)]
        ax.errorbar(x_pos[i], m, yerr=err,
                    fmt="o", color=clr, markersize=9,
                    capsize=8, capthick=2.0, elinewidth=2.0,
                    markeredgecolor="k", markeredgewidth=0.7,
                    zorder=4, label=f"{col}  (n={ns[i]})")
        ax.annotate(f"{m:.2f}",
                    xy=(x_pos[i], m),
                    xytext=(9, 7), textcoords="offset points",
                    fontsize=8.5, color=clr, fontweight="bold")

    grand_mean = np.concatenate(
        [df[c].dropna().values for c in groups]).mean()
    ax.axhline(grand_mean, color="gray", ls=":", lw=1.4,
               label=f"전체 평균 {grand_mean:.2f}")
    ax.set_xticks(x_pos)
    ax.set_xticklabels(groups, fontsize=10)
    ax.set_xlabel("조건", fontsize=10)
    ax.set_ylabel("평균", fontsize=10)
    ax.tick_params(axis="y", labelsize=9)
    ax.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    ax.set_title(
        f"합동 표준편차 기준 평균의 95% 신뢰구간\n"
        f"(Pooled Std = {pooled_std:.2f},  "
        f"t_crit(df={df_within}) = {t_crit:.2f})",
        fontsize=10, fontweight="bold")
    ax.legend(fontsize=8.5)
    ax.grid(True, axis="y")
    fig.tight_layout(pad=0.7)
    return fig

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 11 ─ 최적화 목적 팝업                                                ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
class GoalDialog:
    def __init__(self):
        self.goal = None
        self._build()

    def _build(self):
        root = tk.Tk()
        root.title("분석 목적 설정")
        root.configure(bg="#F5F7FA")
        root.resizable(False, False)

        hdr = tk.Frame(root, bg="#1565C0", pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text="ANOVA 사후검정 — 최적 조건 선택 목적",
                 font=("맑은 고딕", 13, "bold"),
                 fg="white", bg="#1565C0").pack()
        tk.Label(hdr,
                 text="평균의 유의차 분석 후 어떤 조건을 최적으로 선정할지\n"
                      "목적을 선택하세요.",
                 font=("맑은 고딕", 9), fg="#BBDEFB", bg="#1565C0").pack(pady=(3, 0))

        body = tk.Frame(root, bg="#F5F7FA", pady=20, padx=26)
        body.pack(fill="both")
        tk.Label(body,
                 text="평균을 최대화하는 조건을 선정하시겠습니까,\n"
                      "아니면 최소화하는 조건을 선정하시겠습니까?",
                 font=("맑은 고딕", 11), bg="#F5F7FA",
                 justify="center").pack(pady=(0, 18))

        bf = tk.Frame(body, bg="#F5F7FA")
        bf.pack()

        def _choose(v): self.goal = v; root.destroy()

        tk.Button(bf, text="  📈  평균 최대화  ",
                  font=("맑은 고딕", 11, "bold"),
                  bg="#1565C0", fg="white", relief="raised",
                  padx=12, pady=8,
                  command=lambda: _choose("maximize")).pack(side="left", padx=12)
        tk.Button(bf, text="  📉  평균 최소화  ",
                  font=("맑은 고딕", 11, "bold"),
                  bg="#C62828", fg="white", relief="raised",
                  padx=12, pady=8,
                  command=lambda: _choose("minimize")).pack(side="left", padx=12)
        tk.Button(bf, text="  ✖  취소  ",
                  font=("맑은 고딕", 10),
                  bg="#78909C", fg="white", relief="raised",
                  padx=12, pady=8,
                  command=lambda: _choose(None)).pack(side="left", padx=12)

        root.update_idletasks()
        w  = root.winfo_reqwidth(); h  = root.winfo_reqheight()
        sw = root.winfo_screenwidth(); sh = root.winfo_screenheight()
        root.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        root.mainloop()

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 12 ─ Tukey HSD 사후검정                                              ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def run_tukey(df: pd.DataFrame) -> tuple:
    groups     = df.columns.tolist()
    data_list  = []
    label_list = []
    for col in groups:
        vals = df[col].dropna().values
        data_list.append(vals)
        label_list.extend([str(col)] * len(vals))

    endog     = np.concatenate(data_list)
    labels    = np.array(label_list)
    tukey_res = pairwise_tukeyhsd(endog=endog, groups=labels, alpha=0.05)

    g_unique  = tukey_res.groupsunique
    meandiffs = tukey_res.meandiffs
    reject    = tukey_res.reject
    confint   = tukey_res.confint
    pvalues   = tukey_res.pvalues
    pair_idx  = list(combinations(range(len(g_unique)), 2))

    rows = []
    for idx, (i, j) in enumerate(pair_idx):
        g1  = str(g_unique[i])
        g2  = str(g_unique[j])
        md  = float(meandiffs[idx])
        lo  = float(confint[idx, 0])
        hi  = float(confint[idx, 1])
        pv  = float(pvalues[idx])
        rej = bool(reject[idx])
        rows.append({
            "비교 (조건1 vs 조건2)": f"{g2} − {g1}",
            "조건1":                 g1,
            "조건2":                 g2,
            "평균차이":              round(md, 2),
            "95% CI 하한":           round(lo, 2),
            "95% CI 상한":           round(hi, 2),
            "수정된 P-value":        round(pv, 3),
            "유의차(α=0.05)":        "★ 유의차 있음" if rej else "유의차 없음",
            "_reject":               rej,
        })
    return pd.DataFrame(rows), tukey_res

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 13 ─ Tukey 신뢰구간 그래프                                           ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def plot_tukey_ci(tukey_df: pd.DataFrame) -> plt.Figure:
    n_pairs = len(tukey_df)
    fig, ax = plt.subplots(
        figsize=(min(9.0, max(6.5, 2.2 * n_pairs)),
                 max(4.0, 0.9 * n_pairs + 2)))

    for i, row in tukey_df.iterrows():
        md  = float(row["평균차이"])
        lo  = float(row["95% CI 하한"])
        hi  = float(row["95% CI 상한"])
        rej = bool(row["_reject"])
        clr = "#C62828" if rej else "#1565C0"

        ax.errorbar(
            md, i,
            xerr=[[md - lo], [hi - md]],
            fmt="o", color=clr,
            markersize=8, capsize=8,
            capthick=2.0, elinewidth=2.0,
            markeredgecolor="k", markeredgewidth=0.7,
            zorder=4)
        ax.text(hi + abs(hi - lo) * 0.03 + 1e-6, i,
                f"  {'★ 유의차' if rej else '동등'}  "
                f"P={row['수정된 P-value']:.3f}",
                va="center", ha="left",
                fontsize=8.5, color=clr, fontweight="bold")

    ax.axvline(0, color="black", ls="--", lw=1.5, zorder=3)
    ax.set_yticks(range(n_pairs))
    ax.set_yticklabels(tukey_df["비교 (조건1 vs 조건2)"].tolist(), fontsize=9)
    ax.set_xlabel("평균 차이 (95% Tukey 동시 신뢰구간)", fontsize=9)
    ax.tick_params(axis="x", labelsize=8)
    ax.xaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    ax.set_title(
        "Tukey HSD — 평균 차이의 95% 동시 신뢰구간\n"
        "(구간에 0이 포함되지 않으면 해당 평균이 서로 유의하게 다릅니다.)",
        fontsize=10, fontweight="bold")
    ax.grid(True, axis="x")
    fig.tight_layout(pad=0.7)
    return fig

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 14 ─ 박스플롯                                                        ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def plot_boxplot(df: pd.DataFrame) -> plt.Figure:
    n_grp  = len(df.columns)
    COLORS = ["#4472C4","#ED7D31","#A9D18E","#FF6B6B",
              "#845EC2","#00C9A7","#F9F871"]
    fig, ax = plt.subplots(
        figsize=(min(8.0, max(5.5, 1.5 * n_grp + 2)), 4.5))

    data_list = [df[c].dropna().values for c in df.columns]
    bp = ax.boxplot(data_list, patch_artist=True, notch=False,
                    widths=0.50,
                    medianprops=dict(color="black", linewidth=2.0),
                    flierprops=dict(marker="o", markersize=4,
                                    alpha=0.6, linestyle="none"))
    for patch, clr in zip(bp["boxes"], COLORS):
        patch.set_facecolor(clr); patch.set_alpha(0.75)

    for i, vals in enumerate(data_list):
        jitter = np.random.normal(0, 0.04, size=len(vals))
        ax.scatter(np.full(len(vals), i + 1) + jitter, vals,
                   color=COLORS[i % len(COLORS)], alpha=0.50,
                   s=22, edgecolors="k", linewidths=0.3, zorder=4)

    ax.set_xticklabels(df.columns.tolist(), fontsize=10)
    ax.set_xlabel("조건", fontsize=10)
    ax.set_ylabel("값",   fontsize=10)
    ax.tick_params(axis="y", labelsize=9)
    ax.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    ax.set_title("조건별 데이터 분포 (Box Plot + 개별 데이터)",
                 fontsize=10, fontweight="bold")
    ax.grid(True, axis="y")
    fig.tight_layout(pad=0.7)
    return fig

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 15 ─ 최적 조건 선정                                                  ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def select_optimal(df: pd.DataFrame,
                   tukey_df: pd.DataFrame,
                   goal: str) -> dict:
    groups    = df.columns.tolist()
    means     = {c: float(df[c].dropna().mean()) for c in groups}
    ascending = (goal == "minimize")
    ranking   = sorted(means.items(),
                       key=lambda x: x[1], reverse=not ascending)

    sig_rows  = tukey_df[tukey_df["_reject"] == True]
    sig_pairs = [(str(r["조건1"]), str(r["조건2"]))
                 for _, r in sig_rows.iterrows()]

    if not sig_pairs:
        return {"optimal": ranking[0][0],
                "reason": "모든 조건 간 유의차 없음 → 동등 수준",
                "all_equal": True, "ranking": ranking, "sig_pairs": []}

    best_cond   = ranking[0][0]
    best_mean   = ranking[0][1]
    goal_lbl    = "최대" if goal == "maximize" else "최소"
    others      = [c for c in groups if c != best_cond]
    best_sig_vs = []
    for other in others:
        for (g1, g2) in sig_pairs:
            if ((g1 == best_cond and g2 == other) or
                    (g2 == best_cond and g1 == other)):
                best_sig_vs.append(other)
                break

    if best_sig_vs:
        reason    = (f"평균 {goal_lbl}화 기준: [{best_cond}] "
                     f"(평균={best_mean:.2f})\n"
                     f"  유의차 확인된 비교: {best_cond} ↔ {best_sig_vs}")
        all_equal = False
    else:
        reason    = (f"평균 {goal_lbl}화 후보: [{best_cond}] "
                     f"(평균={best_mean:.2f})\n"
                     f"  ※ 다른 조건과 유의차 없음 → 동등 수준")
        all_equal = True

    return {"optimal": best_cond, "reason": reason,
            "all_equal": all_equal, "ranking": ranking,
            "sig_pairs": sig_pairs}

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 16 ─ 최적 조건 시각화                                                ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def plot_optimal(df: pd.DataFrame, opt: dict,
                 goal: str, an: dict) -> plt.Figure:
    groups     = df.columns.tolist()
    pooled_std = an["pooled_std"]
    df_within  = an["df_within"]
    t_crit     = t_dist.ppf(0.975, df_within)
    means      = [float(df[c].dropna().mean()) for c in groups]
    ns         = [df[c].dropna().shape[0]      for c in groups]
    errors     = [t_crit * pooled_std / np.sqrt(n) for n in ns]
    COLORS     = ["#4472C4","#ED7D31","#A9D18E","#FF6B6B",
                  "#845EC2","#00C9A7","#F9F871"]
    opt_clr    = "#C62828"

    fig, ax = plt.subplots(
        figsize=(min(8.0, max(5.5, 1.5 * len(groups) + 2)), 4.5))
    x_pos = np.arange(len(groups))

    for i, (col, m, err) in enumerate(zip(groups, means, errors)):
        is_opt = (col == opt["optimal"]) and not opt["all_equal"]
        clr    = opt_clr if is_opt else COLORS[i % len(COLORS)]
        ax.bar(x_pos[i], m, color=clr, edgecolor="k",
               linewidth=0.7, alpha=0.82, zorder=3)
        ax.errorbar(x_pos[i], m, yerr=err,
                    fmt="none", color="black",
                    capsize=6, capthick=1.8, elinewidth=1.6, zorder=4)
        ax.text(x_pos[i], m + err + abs(m) * 0.01,
                f"{m:.2f}", ha="center", va="bottom",
                fontsize=8.5, fontweight="bold",
                color=opt_clr if is_opt else "#212121")
        if is_opt:
            ax.annotate("★ 최적",
                        xy=(x_pos[i], m),
                        xytext=(0, 16), textcoords="offset points",
                        ha="center", fontsize=9,
                        color=opt_clr, fontweight="bold",
                        arrowprops=dict(arrowstyle="->",
                                        color=opt_clr, lw=1.4))

    ax.set_xticks(x_pos)
    ax.set_xticklabels(groups, fontsize=10)
    ax.set_xlabel("조건", fontsize=10)
    ax.set_ylabel("평균", fontsize=10)
    ax.tick_params(axis="y", labelsize=9)
    ax.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.2f"))
    goal_label = "최대화 (망대)" if goal == "maximize" else "최소화 (망소)"
    ax.set_title(
        f"최적 조건 선정 — {goal_label}\n"
        f"(Pooled Std = {pooled_std:.2f},  95% CI 오차막대)",
        fontsize=10, fontweight="bold")
    ax.grid(True, axis="y")
    fig.tight_layout(pad=0.7)
    return fig

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 17 ─ Figure → Base64                                                ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def _fig2b64(fig: plt.Figure, dpi: int = 150) -> str:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi,
                bbox_inches="tight", facecolor="white")
    buf.seek(0)
    b64 = base64.b64encode(buf.read()).decode("utf-8")
    plt.close(fig)
    return b64

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 18 ─ HTML 보고서 CSS                                                 ║
# ║  ★★★ 폰트 크기 수정 ★★★                                                    ║
# ║    h1 (보고서 제목)     : 16pt → 14pt                                       ║
# ║    h2 (섹션 제목)       : 14pt → 12pt                                       ║
# ║    th / td (테이블 내용): 11pt → 10pt                                       ║
# ║    .conclusion (판정박스): 11pt → 10pt                                      ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
_CSS = """
/* ── 공통 리셋 ── */
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

body {
    font-family: 'Malgun Gothic', 'Apple SD Gothic Neo', 'NanumGothic',
                 'AppleGothic', Arial, sans-serif;
    font-size: 10pt;            /* ★ 본문 기본 10pt */
    background: #DCDCDC;
    color: #1A1A2E;
}

/* ── A4 페이지 래퍼 (화면 표시) ── */
.wrap {
    width: 210mm;
    min-height: 297mm;
    margin: 24px auto;
    padding: 14mm 14mm 18mm 14mm;
    background: #FFFFFF;
    box-shadow: 0 3px 14px rgba(0,0,0,0.20);
}

/* ── 보고서 제목: ★ 14pt ── */
h1 {
    font-size: 14pt;            /* ★ 16pt → 14pt */
    color: #0D47A1;
    border-bottom: 2.5px solid #0D47A1;
    padding-bottom: 6px;
    margin-bottom: 6px;
    line-height: 1.3;
}

/* ── 섹션 제목: ★ 12pt ── */
h2 {
    font-size: 12pt;            /* ★ 14pt → 12pt */
    color: #0D47A1;
    border-left: 5px solid #1565C0;
    padding-left: 10px;
    margin-top: 24px;
    margin-bottom: 8px;
    line-height: 1.3;
}

/* ── 소제목: ★ 10pt ── */
h3 {
    font-size: 10pt;            /* ★ 11pt → 10pt */
    color: #263238;
    margin-top: 12px;
    margin-bottom: 5px;
}

.meta {
    color: #546E7A;
    font-size: 9pt;
    margin-bottom: 12px;
    margin-top: 4px;
}

/* ── 카드 (섹션 컨테이너) ── */
.card {
    background: #FFFFFF;
    border-radius: 6px;
    border: 1px solid #E0E0E0;
    padding: 14px 16px;
    margin-bottom: 18px;
}

/* ══════════════════════════════════════════════════
   ★ 테이블: 내용 크기 맞춤 (width:auto), 10pt
   ══════════════════════════════════════════════════ */
.tbl-wrap {
    display: inline-block;
    max-width: 100%;
    overflow-x: auto;
    margin: 5px 0 12px 0;
    vertical-align: top;
}
table {
    border-collapse: collapse;
    font-size: 10pt;            /* ★ 11pt → 10pt */
    width: auto;
    white-space: nowrap;
}
th {
    background: #0D47A1;
    color: #FFFFFF;
    padding: 5px 12px;          /* ★ 폰트 작아진 만큼 패딩 1px 조정 */
    text-align: left;
    font-size: 10pt;            /* ★ 11pt → 10pt */
    border: 1px solid #0A3880;
}
td {
    padding: 4px 12px;          /* ★ 폰트 작아진 만큼 패딩 1px 조정 */
    text-align: left;
    border: 1px solid #CFD8DC;
    font-size: 10pt;            /* ★ 11pt → 10pt */
}
tr:nth-child(even) td { background: #E8F0FE; }
tr:hover td { background: #BBDEFB; transition: .15s; }

/* ══════════════════════════════════════════════════
   ★ 정규성 그래프 2열 배치
   히스토그램(좌) + 정규확률도(우) 한 줄 표시
   각 셀 ≈ 페이지 폭의 40%
   ══════════════════════════════════════════════════ */
.fig-row-2col {
    display: flex;
    flex-direction: row;
    align-items: flex-start;
    gap: 4%;
    margin: 6px 0 14px 0;
    width: 84%;
}
.fig-cell-40 {
    flex: 0 0 48%;
    max-width: 48%;
}
.fig-cell-40 img {
    width: 100%;
    height: auto;
    display: block;
    border: 1px solid #E0E0E0;
    border-radius: 3px;
}
.fig-cell-label {
    font-size: 8.5pt;
    color: #546E7A;
    text-align: center;
    margin-top: 3px;
}

/* ── 단독 그래프: 내용 크기 맞춤 ── */
.fig-single {
    display: inline-block;
    margin: 6px 0 14px 0;
    max-width: 100%;
}
.fig-single img {
    display: block;
    max-width: 100%;
    height: auto;
    border: 1px solid #E0E0E0;
    border-radius: 3px;
}

/* ══════════════════════════════════════════════════
   ★ 판정·결론 박스: 10pt
   ══════════════════════════════════════════════════ */
.conclusion {
    border-radius: 6px;
    padding: 10px 14px;
    margin: 8px 0 12px 0;
    font-size: 10pt;            /* ★ 11pt → 10pt */
    line-height: 1.85;
    white-space: pre-wrap;
    display: inline-block;
    max-width: 100%;
}
.con-ok   { background:#E8F5E9; border-left:5px solid #2E7D32; color:#1B5E20; }
.con-warn { background:#FFF8E1; border-left:5px solid #F9A825; color:#4E342E; }
.con-info { background:#E3F2FD; border-left:5px solid #1565C0; color:#0D47A1; }
.con-best { background:#FCE4EC; border-left:5px solid #C62828; color:#B71C1C; }

.note {
    color: #546E7A;
    font-size: 8.5pt;
    margin-top: 4px;
    font-style: italic;
}

.section-divider {
    border: none;
    border-top: 1px solid #CFD8DC;
    margin: 18px 0;
}

footer {
    text-align: center;
    color: #90A4AE;
    font-size: 8.5pt;
    margin-top: 32px;
    padding-bottom: 18px;
}

/* ══════════════════════════════════════════════════
   ★ 인쇄 전용 – A4 실제 출력 맞춤
   ══════════════════════════════════════════════════ */
@media print {
    @page {
        size: A4 portrait;
        margin: 14mm 14mm 18mm 14mm;
    }
    body {
        background: #FFFFFF !important;
        font-size: 8.5pt;
    }
    .wrap {
        width: 100%       !important;
        min-height: unset !important;
        margin: 0         !important;
        padding: 0        !important;
        box-shadow: none  !important;
        background: #FFFFFF !important;
    }
    h1 { font-size: 12pt !important; }   /* ★ 인쇄 시 14pt → 12pt */
    h2 { font-size: 10pt !important; }   /* ★ 인쇄 시 12pt → 10pt */
    h3 { font-size: 8.5pt !important; }
    th, td {
        font-size: 7.5pt !important;     /* ★ 인쇄 시 10pt → 7.5pt */
        padding: 2px 6px !important;
    }
    .conclusion { font-size: 7.5pt !important; }
    .fig-row-2col, .fig-single,
    .tbl-wrap,    .conclusion  { page-break-inside: avoid; }
    h2 { page-break-before: auto; }
}
"""

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 19 ─ DataFrame → HTML 테이블 변환 (컬럼별 자릿수 규칙)              ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def _df2html(df: pd.DataFrame, hide_cols: list = None) -> str:
    STAT2 = {"평균", "중앙값", "표준편차", "분산", "최솟값", "최댓값",
             "왜도", "첨도", "통계량", "SS", "MS", "F", "평균차이",
             "95% CI 하한", "95% CI 상한"}
    AD3   = {"AD 통계량", "P-value", "p-value", "수정된 P-value"}

    d = df.copy().astype(object)
    if hide_cols:
        d = d.drop(columns=[c for c in hide_cols if c in d.columns])

    for c in d.columns:
        if c in AD3:
            d[c] = d[c].apply(
                lambda v: f"{float(v):.3f}"
                if (pd.notna(v) and v != "" and
                    isinstance(v, (int, float, np.floating)))
                else (v if v != "" else ""))
        elif c in STAT2:
            d[c] = d[c].apply(
                lambda v: f"{float(v):.2f}"
                if (pd.notna(v) and v != "" and
                    isinstance(v, (int, float, np.floating)))
                else (v if v != "" else ""))
        else:
            d[c] = d[c].apply(
                lambda v: f"{float(v):.2f}"
                if (pd.notna(v) and v != "" and
                    isinstance(v, (int, float, np.floating)) and
                    not isinstance(v, bool))
                else (v if pd.notna(v) else ""))

    return d.to_html(index=False, border=0, classes="",
                     justify="left", escape=False)

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 20 ─ HTML 보고서 빌드                                                ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def build_report(
    df, stats_df, ad_df, ev_df, ev, an, an_df,
    tukey_df, opt, goal,
    norm_pairs,
    b64_box, b64_ci, b64_tci, b64_opt,
) -> str:

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def _sec(title: str) -> str:
        return f'<h2>{title}</h2>'

    def _tbl(df_: pd.DataFrame, hide=None) -> str:
        return (f'<div class="tbl-wrap">'
                f'{_df2html(df_, hide_cols=hide)}'
                f'</div>')

    def _img_single(b64: str) -> str:
        return (f'<div class="fig-single">'
                f'<img src="data:image/png;base64,{b64}">'
                f'</div>')

    def _img_2col(b64_l: str, lbl_l: str,
                  b64_r: str, lbl_r: str) -> str:
        return (
            f'<div class="fig-row-2col">'
            f'  <div class="fig-cell-40">'
            f'    <img src="data:image/png;base64,{b64_l}">'
            f'    <p class="fig-cell-label">{lbl_l}</p>'
            f'  </div>'
            f'  <div class="fig-cell-40">'
            f'    <img src="data:image/png;base64,{b64_r}">'
            f'    <p class="fig-cell-label">{lbl_r}</p>'
            f'  </div>'
            f'</div>'
        )

    parts = []

    # ── 섹션 1: 기초 통계량 ──────────────────────────────────
    parts += [
        '<div class="card">',
        _sec("1. 기초 통계량"),
        f"<p>데이터: <b>{df.shape[0]}</b>행 × "
        f"<b>{df.shape[1]}</b>개 조건</p>",
        _tbl(stats_df),
        "</div>",
    ]

    # ── 섹션 2: 정규성 검정 ──────────────────────────────────
    all_norm = ad_df["정규성(α=0.05)"].str.contains("만족").all()
    parts += [
        '<div class="card">',
        _sec("2. 정규성 검정 (Anderson-Darling)"),
        _tbl(ad_df),
        f'<div class="conclusion {"con-ok" if all_norm else "con-warn"}">'
        f'<b>진단:</b> '
        f'{"모든 조건 정규분포 만족 (α=0.05)" if all_norm else "일부 조건 정규분포 불만족 — 해석 주의"}'
        f'</div>',
        "<h3>히스토그램 및 정규확률지 (조건별)</h3>",
        '<p class="note">히스토그램(좌) + 정규확률지(우)를 조건별로 나란히 표시합니다.</p>',
    ]
    for col, (b64_h, b64_q) in zip(df.columns.tolist(), norm_pairs):
        parts.append(f"<h3>{col}</h3>")
        parts.append(_img_2col(b64_h, "히스토그램",
                               b64_q, "정규확률지"))
    parts.append("</div>")

    # ── 섹션 3: 등분산성 검정 ────────────────────────────────
    ev_ok = ev["equal_var_levene"] and ev["equal_var_bartlett"]
    parts += [
        '<div class="card">',
        _sec("3. 등분산성 검정"),
        _tbl(ev_df),
        f'<div class="conclusion {"con-ok" if ev_ok else "con-warn"}">'
        f'<b>진단:</b> '
        f'{"두 검정 모두 등분산 확인" if ev_ok else "등분산 가정 불만족 가능 — Levene 결과 우선 참고"}'
        f'</div>',
        "</div>",
    ]

    # ── 섹션 4: ANOVA ─────────────────────────────────────────
    an_sig = an["significant"]
    parts += [
        '<div class="card">',
        _sec("4. One-Way ANOVA"),
        _tbl(an_df),
        f'<div class="conclusion {"con-warn" if an_sig else "con-ok"}">'
        f'<b>ANOVA 진단:</b>  '
        f'F({an["df_between"]}, {an["df_within"]}) = {an["F"]:.2f},  '
        f'P = {an["p"]:.3f}\n'
        f'{"★ 유의차 있음 (P < 0.05) — 적어도 한 쌍의 평균이 다릅니다." if an_sig else "유의차 없음 (P ≥ 0.05) — 모든 조건의 평균이 동등합니다."}'
        f'</div>',
        "<h3>합동 표준편차 기준 95% 신뢰구간</h3>",
        _img_single(b64_ci),
        "<h3>조건별 데이터 분포 (Box Plot)</h3>",
        _img_single(b64_box),
        "</div>",
    ]

    # ── 섹션 5: Tukey HSD ────────────────────────────────────
    if an_sig:
        goal_lbl = "최대화 (망대)" if goal == "maximize" else "최소화 (망소)"
        parts += [
            '<div class="card">',
            _sec(f"5. Tukey HSD 사후검정 — 목적: {goal_lbl}"),
            '<p class="note">수정된 P-value: Tukey 동시 검정 기준</p>',
            _tbl(tukey_df, hide=["_reject", "조건1", "조건2"]),
            _img_single(b64_tci),
            '<p class="note">구간에 0이 포함되지 않으면 '
            '해당 평균이 서로 유의하게 다릅니다.</p>',
        ]

        if opt["all_equal"]:
            opt_cls = "con-warn"
            opt_msg = (f"<b>결론:</b> {opt['reason']}\n"
                       f"모든 조건이 동등한 수준입니다.")
        else:
            ranking_str = " > ".join(
                [f"{c}({m:.2f})" for c, m in opt["ranking"]])
            opt_msg = (
                f"<b>최적 조건: [{opt['optimal']}]</b>\n"
                f"평균 순위: {ranking_str}\n"
                f"{opt['reason']}"
            )
            opt_cls = "con-best"

        parts += [
            f'<div class="conclusion {opt_cls}">{opt_msg}</div>',
            "<h3>최적 조건 시각화 (합동 표준편차 기준 95% CI)</h3>",
            _img_single(b64_opt),
        ]

        rank_df = pd.DataFrame(opt["ranking"], columns=["조건", "평균"])
        rank_df.insert(0, "순위", range(1, len(rank_df) + 1))
        parts += [
            "<h3>조건 평균 순위표</h3>",
            _tbl(rank_df),
            "</div>",
        ]
    else:
        parts += [
            '<div class="card">',
            _sec("5. Tukey HSD 사후검정"),
            '<div class="conclusion con-info">'
            "<b>안내:</b> ANOVA 유의차 없음 → 사후검정 불필요\n"
            "모든 조건은 통계적으로 동등한 수준입니다.</div>",
            "</div>",
        ]

    body = "\n".join(parts)

    return (
        "<!DOCTYPE html>\n<html lang='ko'>\n<head>\n"
        "<meta charset='UTF-8'>\n"
        "<meta name='viewport' content='width=device-width,initial-scale=1'>\n"
        "<title>ANOVA 분석 보고서 — report_3</title>\n"
        f"<style>{_CSS}</style>\n"
        "</head>\n<body>\n"
        "<div class='wrap'>\n"
        "<h1>ANOVA 분석 보고서 — report_3</h1>\n"
        f"<p class='meta'>생성일시: {now}</p>\n"
        + body +
        "\n<footer>Generated by anova_analysis_3.py</footer>\n"
        "</div>\n</body>\n</html>"
    )

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║  BLOCK 21 ─ MAIN                                                            ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def main():
    SEP = "═" * 64
    print(SEP)
    print("  anova_analysis_3.py  —  ANOVA + Tukey 사후검정 분석 시스템")
    print(SEP)

    COLORS = ["#4472C4","#ED7D31","#A9D18E","#FF6B6B",
              "#845EC2","#00C9A7","#F9F871"]

    # ── 데이터 로드 ──
    df       = load_data()
    stats_df = basic_stats(df)
    print("[기초 통계량]\n", stats_df.to_string(index=False), "\n")

    # ── 정규성 검정 ──
    ad_df = run_anderson_darling(df)
    print("[정규성 검정 (Anderson-Darling)]\n",
          ad_df.to_string(index=False), "\n")

    # ★ 컬럼별 (히스토그램, Q-Q Plot) 쌍 생성
    norm_pairs = []
    for gi, col in enumerate(df.columns):
        s      = df[col].dropna().values
        ad_row = ad_df[ad_df["조건"] == str(col)]
        ad_val = float(ad_row["AD 통계량"].values[0]) \
                 if not ad_row.empty else np.nan
        pv_val = float(ad_row["P-value"].values[0]) \
                 if not ad_row.empty else np.nan
        clr    = COLORS[gi % len(COLORS)]
        fig_h, fig_q = plot_normality_pair(col, s, ad_val, pv_val, clr)
        norm_pairs.append((_fig2b64(fig_h), _fig2b64(fig_q)))

    # ── 등분산성 ──
    ev    = run_equal_variance(df)
    ev_df = ev_summary_df(ev)
    print("[등분산성 검정]\n", ev_df.to_string(index=False), "\n")

    # ── 박스플롯 ──
    b64_box = _fig2b64(plot_boxplot(df))

    # ── ANOVA ──
    an    = run_anova(df)
    an_df = anova_table_df(an)
    print("[ANOVA 결과]\n", an_df.to_string(index=False))
    print(f"  F={an['F']:.2f}  P={an['p']:.3f}  "
          f"{'★ 유의차 있음' if an['significant'] else '유의차 없음'}\n")
    b64_ci = _fig2b64(plot_ci_pooled(df, an))

    if an["significant"]:
        dlg  = GoalDialog()
        goal = dlg.goal if dlg.goal else "maximize"
        print(f"  [목적] {goal}\n")

        tukey_df, _ = run_tukey(df)
        print("[Tukey HSD 사후검정]\n",
              tukey_df.drop(columns=["_reject","조건1","조건2"],
                            errors="ignore").to_string(index=False), "\n")

        b64_tci = _fig2b64(plot_tukey_ci(tukey_df))
        opt     = select_optimal(df, tukey_df, goal)
        b64_opt = _fig2b64(plot_optimal(df, opt, goal, an))
        print(f"  [최적 조건]: {opt['optimal']}")
        print(f"  [근거]: {opt['reason']}\n")
    else:
        goal     = "maximize"
        tukey_df = pd.DataFrame()
        opt      = {"optimal": "—", "reason": "ANOVA 유의차 없음",
                    "all_equal": True, "ranking": [], "sig_pairs": []}
        b64_tci  = b64_opt = ""

    # ── HTML 보고서 생성 ──
    html = build_report(
        df=df, stats_df=stats_df, ad_df=ad_df,
        ev_df=ev_df, ev=ev, an=an, an_df=an_df,
        tukey_df=tukey_df, opt=opt, goal=goal,
        norm_pairs=norm_pairs,
        b64_box=b64_box, b64_ci=b64_ci,
        b64_tci=b64_tci, b64_opt=b64_opt,
    )

    # ★ 파일명: report_3_2026-05-22_1010.html
    now_dt   = datetime.now()
    ts_file  = now_dt.strftime("%Y-%m-%d_%H%M")
    rpt_path = REPORT_DIR / f"report_3_{ts_file}.html"
    rpt_path.write_text(html, encoding="utf-8")

    print(f"[보고서 저장 완료]  {rpt_path}")

    # ★ 저장 즉시 브라우저 자동 팝업
    webbrowser.open(rpt_path.as_uri())
    print("  🌐 브라우저에서 보고서를 열었습니다.")

    print(SEP)
    print("[프로그램 정상 종료]")


if __name__ == "__main__":
    try:
        main()
    except FileNotFoundError as _exc:
        print(f"\n{_exc}")
        input("\nEnter 키를 누르면 창을 닫습니다...")
        sys.exit(1)
    except Exception:
        import traceback
        traceback.print_exc()
        input("\n[오류] 예상하지 못한 오류가 발생했습니다. 위 내용을 확인하십시오.\n"
              "Enter 키를 누르면 창을 닫습니다...")
        sys.exit(1)
    else:
        input("\n프로그램이 정상적으로 종료되었습니다. Enter 키를 누르면 창을 닫습니다...")
