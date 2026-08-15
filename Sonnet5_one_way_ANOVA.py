# -*- coding: utf-8 -*-
"""
Sonnet5_one_way_ANOVA.py
Wide-format 엑셀 데이터를 이용한 One-way ANOVA 분석 및 HTML 보고서 자동 생성 도구

[사전 설치가 필요한 라이브러리]
    python -m pip install --upgrade pip
    python -m pip install pandas numpy scipy statsmodels matplotlib seaborn pingouin openpyxl

[사용법]
    1. 본 스크립트와 같은 폴더에 분석할 엑셀 파일(기본값: data.xlsx)을 위치시킵니다.
       엑셀은 wide format이어야 하며, 비교할 각 조건이 하나의 열(컬럼)로 구성되어야 합니다.
    2. 아래 "사용자 설정값" 구역에서 파일명, 시트명, 반응변수명, 최적화 방향 등을 지정합니다.
    3. 다음 명령으로 실행합니다.
           python Sonnet5_one_way_ANOVA.py
       실행이 끝나면 report 폴더에 HTML 보고서가 생성되고 기본 웹브라우저로 자동으로 열립니다.
"""

from __future__ import annotations

import base64
import io
import sys
import traceback
import warnings
from datetime import datetime
from pathlib import Path
from typing import Optional

# ------------------------------------------------------------------
# 사용자 설정값 (필요에 맞게 이 구역만 수정하면 됩니다)
# ------------------------------------------------------------------
입력_파일명 = "data.xlsx"        # 코드와 같은 폴더에 있는 엑셀 파일명 (상대경로만 사용)
시트명 = None                     # None이면 첫 번째 시트를 자동으로 사용
반응변수명 = "측정값"              # 보고서에 표시할 반응변수(측정값)의 이름
최적화_방향 = "최대화"             # "최대화" / "최소화" / "목표값근접" 중 하나
목표값: Optional[float] = None    # 최적화_방향이 "목표값근접"일 때만 사용 (예: 100.0)
유의수준 = 0.05                   # ANOVA 및 사후검정에 사용할 유의수준
최소_표본수 = 2                   # 조건별 최소 표본수. 미만이면 경고 후 해당 조건을 분석에서 제외

BASE_DIR = Path(__file__).resolve().parent
입력_파일_경로 = BASE_DIR / 입력_파일명
보고서_폴더 = BASE_DIR / "report"
보고서_파일_경로 = 보고서_폴더 / "one_way_anova_report.html"

warnings.filterwarnings("ignore")

try:
    import numpy as np
    import pandas as pd

    from scipy import stats

    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import matplotlib.font_manager as fm
    import seaborn as sns

    import statsmodels.api as sm
    import statsmodels.formula.api as smf
    from statsmodels.stats.anova import anova_lm
    from statsmodels.stats.multicomp import pairwise_tukeyhsd
    from statsmodels.stats.oneway import anova_oneway

    import pingouin as pg

    import openpyxl  # noqa: F401  (pandas의 엑셀 엔진으로 사용됨)

except ImportError as 예외:
    print(
        "\n[패키지 오류] 필수 라이브러리를 불러오지 못했습니다: "
        f"{getattr(예외, 'name', str(예외))}\n"
        "다음 명령으로 필요한 라이브러리를 설치한 뒤 다시 실행하십시오.\n"
        "    python -m pip install pandas numpy scipy statsmodels "
        "matplotlib seaborn pingouin openpyxl"
    )
    sys.exit(1)


class 분석오류(Exception):
    """사용자에게 안내 메시지로 표시할 분석 관련 예외."""


# ====================================================================
# 1. 한글 폰트 설정
# ====================================================================
def 한글_폰트_설정() -> None:
    """그래프에서 한글이 깨지지 않도록 시스템에서 사용 가능한 한글 폰트를 탐색하여 적용한다."""
    선호_폰트_목록 = ["Malgun Gothic", "맑은 고딕", "NanumGothic", "AppleGothic", "NanumBarunGothic"]
    설치된_폰트_이름 = {f.name for f in fm.fontManager.ttflist}

    for 폰트이름 in 선호_폰트_목록:
        if 폰트이름 in 설치된_폰트_이름:
            matplotlib.rcParams["font.family"] = 폰트이름
            break
    else:
        print("[안내] 한글 폰트를 찾지 못했습니다. 그래프의 한글이 깨져 보일 수 있습니다.")

    matplotlib.rcParams["axes.unicode_minus"] = False


# ====================================================================
# 2. 데이터 불러오기 및 전처리
# ====================================================================
def 데이터_불러오기(파일경로: Path, 시트: Optional[str]) -> pd.DataFrame:
    """엑셀 파일에서 wide-format 데이터를 읽어온다."""
    if not 파일경로.exists():
        raise 분석오류(
            f"입력 파일을 찾을 수 없습니다: {파일경로.name}\n"
            "스크립트와 같은 폴더에 엑셀 파일을 위치시킨 뒤 다시 실행하십시오."
        )

    try:
        원본 = pd.read_excel(파일경로, sheet_name=시트 or 0, engine="openpyxl")
    except Exception as 예외:
        raise 분석오류(f"엑셀 파일을 읽는 중 오류가 발생했습니다: {예외}") from 예외

    if 원본.empty:
        raise 분석오류("엑셀 시트에 데이터가 없습니다.")

    원본.columns = [str(열).strip() for 열 in 원본.columns]
    원본 = 원본.loc[:, [열 for 열 in 원본.columns if 열 and not 열.startswith("Unnamed")]]

    if 원본.shape[1] < 1:
        raise 분석오류("분석할 조건(열)이 없습니다.")

    if 원본.shape[1] < 2:
        raise 분석오류(
            f"조건(열)이 '{원본.columns[0]}' 1개뿐입니다. "
            "One-way ANOVA는 조건이 2개 이상이어야 수행할 수 있습니다."
        )

    return 원본


def wide를_long으로_변환(
    wide_df: pd.DataFrame,
    최소표본수: int,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """
    wide-format 데이터를 조건(조건)과 측정값(값) 두 열을 가진 long-format으로 변환한다.

    결측값(NaN)은 자동으로 제외되며, 조건별 표본수를 별도로 집계한다.
    표본수가 최소표본수 미만인 조건은 경고와 함께 분석에서 제외한다.
    """
    long_전체 = wide_df.melt(var_name="조건", value_name="값")
    long_전체["값"] = pd.to_numeric(long_전체["값"], errors="coerce")

    표본수_요약 = (
        long_전체.groupby("조건", sort=False)["값"]
        .agg(원본표본수="size", 유효표본수=lambda s: s.notna().sum(), 결측수=lambda s: s.isna().sum())
        .reset_index()
    )

    제외된_조건: list[str] = []
    유효_조건_목록: list[str] = []

    for _, 행 in 표본수_요약.iterrows():
        if 행["유효표본수"] < 최소표본수:
            제외된_조건.append(str(행["조건"]))
            print(
                f"[경고] 조건 '{행['조건']}'의 유효 표본수가 {int(행['유효표본수'])}개로 "
                f"최소 기준({최소표본수}개) 미만이므로 분석에서 제외합니다."
            )
        else:
            유효_조건_목록.append(str(행["조건"]))

    if len(유효_조건_목록) < 2:
        raise 분석오류(
            "유효 표본수가 충분한 조건이 2개 미만이므로 One-way ANOVA를 수행할 수 없습니다."
        )

    long_data = (
        long_전체[long_전체["조건"].isin(유효_조건_목록) & long_전체["값"].notna()]
        .reset_index(drop=True)
    )

    return long_data, 표본수_요약, 제외된_조건


# ====================================================================
# 3. 기술통계
# ====================================================================
def 기술통계_계산(long_data: pd.DataFrame, 알파: float) -> pd.DataFrame:
    """조건별 평균, 표준편차, 표준오차, 최소/최대값, 95% 신뢰구간을 계산한다."""
    결과행: list[dict] = []

    for 조건, 그룹 in long_data.groupby("조건", sort=False):
        값들 = 그룹["값"].to_numpy(dtype=float)
        n = len(값들)
        평균 = float(np.mean(값들))
        표준편차 = float(np.std(값들, ddof=1)) if n >= 2 else np.nan
        표준오차 = 표준편차 / np.sqrt(n) if n >= 2 else np.nan

        if n >= 2 and np.isfinite(표준오차):
            임계값 = stats.t.ppf(1 - 알파 / 2, n - 1)
            신뢰구간_하한 = 평균 - 임계값 * 표준오차
            신뢰구간_상한 = 평균 + 임계값 * 표준오차
        else:
            신뢰구간_하한 = np.nan
            신뢰구간_상한 = np.nan

        결과행.append(
            {
                "조건": 조건,
                "표본수": n,
                "평균": 평균,
                "표준편차": 표준편차,
                "표준오차": 표준오차,
                "최소값": float(np.min(값들)),
                "최대값": float(np.max(값들)),
                "95% CI 하한": 신뢰구간_하한,
                "95% CI 상한": 신뢰구간_상한,
            }
        )

    return pd.DataFrame(결과행)


# ====================================================================
# 4. 사전 가정 검토 (정규성, 등분산성)
# ====================================================================
def 정규성_검정(long_data: pd.DataFrame) -> pd.DataFrame:
    """
    조건별 Shapiro-Wilk 검정을 수행한다.
    표본수가 50 이상으로 큰 조건에는 Anderson-Darling 검정을 보조로 함께 제공한다.
    """
    결과행: list[dict] = []

    for 조건, 그룹 in long_data.groupby("조건", sort=False):
        값들 = 그룹["값"].to_numpy(dtype=float)
        n = len(값들)

        if n < 3 or np.ptp(값들) == 0:
            결과행.append(
                {
                    "조건": 조건, "표본수": n, "검정방법": "Shapiro-Wilk",
                    "통계량": np.nan, "p값": np.nan,
                    "판정": "계산 불가(표본수 부족 또는 값 동일)",
                }
            )
            continue

        w통계량, shapiro_p = stats.shapiro(값들)
        결과행.append(
            {
                "조건": 조건, "표본수": n, "검정방법": "Shapiro-Wilk",
                "통계량": float(w통계량), "p값": float(shapiro_p),
                "판정": "정규성 위배 가능성 있음" if shapiro_p < 0.05 else "정규성 가정 위배 근거 없음",
            }
        )

        if n >= 50:
            ad결과 = stats.anderson(값들, dist="norm")
            임계값_5퍼센트 = float(ad결과.critical_values[2])  # 유의수준 5% 지점
            ad_위배여부 = ad결과.statistic > 임계값_5퍼센트
            결과행.append(
                {
                    "조건": 조건, "표본수": n, "검정방법": "Anderson-Darling(보조, 5% 기준)",
                    "통계량": float(ad결과.statistic), "p값": np.nan,
                    "판정": "정규성 위배 가능성 있음" if ad_위배여부 else "정규성 가정 위배 근거 없음",
                }
            )

    return pd.DataFrame(결과행)


def 등분산성_검정(long_data: pd.DataFrame) -> pd.DataFrame:
    """Levene 검정과 Bartlett 검정을 수행한다. 등분산 여부 판단은 Levene 검정을 기준으로 한다."""
    그룹리스트 = [g["값"].to_numpy(dtype=float) for _, g in long_data.groupby("조건", sort=False)]

    levene_통계량, levene_p = stats.levene(*그룹리스트, center="median")

    if all(len(g) >= 2 and np.var(g, ddof=1) > 0 for g in 그룹리스트):
        bartlett_통계량, bartlett_p = stats.bartlett(*그룹리스트)
    else:
        bartlett_통계량, bartlett_p = np.nan, np.nan

    return pd.DataFrame(
        [
            {
                "검정": "Levene", "통계량": float(levene_통계량), "p값": float(levene_p),
                "판정": "등분산 가정 위배(이분산)" if levene_p < 0.05 else "등분산 가정 충족",
            },
            {
                "검정": "Bartlett(참고)", "통계량": bartlett_통계량, "p값": bartlett_p,
                "판정": (
                    "등분산 가정 위배(이분산)" if np.isfinite(bartlett_p) and bartlett_p < 0.05
                    else "등분산 가정 충족" if np.isfinite(bartlett_p) else "계산 불가"
                ),
            },
        ]
    )


# ====================================================================
# 5. ANOVA 본 분석 (표준 ANOVA / Welch's ANOVA)
# ====================================================================
def anova_수행(
    long_data: pd.DataFrame,
    등분산_충족: bool,
) -> tuple[pd.DataFrame, str, float, np.ndarray, pd.DataFrame]:
    """
    등분산 가정 충족 여부에 따라 표준 One-way ANOVA 또는 Welch's ANOVA를 수행한다.

    효과크기 계산에 필요한 제곱합(SS)은 등분산 가정과 무관하게 항상 표준 ANOVA 방식으로 계산한다.
    """
    모형데이터 = long_data.rename(columns={"값": "response", "조건": "group"})
    모형 = smf.ols("response ~ C(group)", data=모형데이터).fit()
    표준_anova_표 = anova_lm(모형, typ=2)

    조건간_SS = float(표준_anova_표.loc["C(group)", "sum_sq"])
    잔차_SS = float(표준_anova_표.loc["Residual", "sum_sq"])
    조건간_자유도 = float(표준_anova_표.loc["C(group)", "df"])
    잔차_자유도 = float(표준_anova_표.loc["Residual", "df"])
    조건간_MS = 조건간_SS / 조건간_자유도
    잔차_MS = 잔차_SS / 잔차_자유도

    if 등분산_충족:
        F값 = float(표준_anova_표.loc["C(group)", "F"])
        p값 = float(표준_anova_표.loc["C(group)", "PR(>F)"])
        사용된_방법 = "표준 One-way ANOVA (등분산 가정 충족)"

        anova_결과표 = pd.DataFrame(
            [
                {"변동요인": "조건 간", "제곱합": 조건간_SS, "자유도": 조건간_자유도,
                 "평균제곱": 조건간_MS, "F값": F값, "p값": p값},
                {"변동요인": "조건 내(오차)", "제곱합": 잔차_SS, "자유도": 잔차_자유도,
                 "평균제곱": 잔차_MS, "F값": np.nan, "p값": np.nan},
                {"변동요인": "전체", "제곱합": 조건간_SS + 잔차_SS, "자유도": 조건간_자유도 + 잔차_자유도,
                 "평균제곱": np.nan, "F값": np.nan, "p값": np.nan},
            ]
        )
    else:
        welch결과 = pg.welch_anova(data=long_data, dv="값", between="조건")
        F값 = float(welch결과.loc[0, "F"])
        p값 = float(welch결과.loc[0, "p-unc"])
        welch_자유도1 = float(welch결과.loc[0, "ddof1"])
        welch_자유도2 = float(welch결과.loc[0, "ddof2"])
        사용된_방법 = "Welch's ANOVA (등분산 가정 위배로 인해 자동 적용)"

        anova_결과표 = pd.DataFrame(
            [
                {"변동요인": "조건 간", "제곱합": 조건간_SS, "자유도": welch_자유도1,
                 "평균제곱": np.nan, "F값": F값, "p값": p값},
                {"변동요인": "조건 내(오차, Welch 보정)", "제곱합": np.nan, "자유도": welch_자유도2,
                 "평균제곱": np.nan, "F값": np.nan, "p값": np.nan},
                {"변동요인": "전체(참고용 SS)", "제곱합": 조건간_SS + 잔차_SS, "자유도": 조건간_자유도 + 잔차_자유도,
                 "평균제곱": np.nan, "F값": np.nan, "p값": np.nan},
            ]
        )

    잔차값 = 모형.resid.to_numpy(dtype=float)

    효과크기_표 = 효과크기_계산(조건간_SS, 잔차_SS, 조건간_자유도, 잔차_MS)

    return anova_결과표, 사용된_방법, p값, 잔차값, 효과크기_표


def 효과크기_계산(조건간_SS: float, 잔차_SS: float, 조건간_자유도: float, 잔차_MS: float) -> pd.DataFrame:
    """Eta-squared와 Omega-squared 효과크기를 계산한다."""
    전체_SS = 조건간_SS + 잔차_SS

    eta_squared = 조건간_SS / 전체_SS if 전체_SS > 0 else np.nan
    omega_squared = (
        (조건간_SS - 조건간_자유도 * 잔차_MS) / (전체_SS + 잔차_MS)
        if (전체_SS + 잔차_MS) > 0 else np.nan
    )

    def 해석(값: float) -> str:
        if not np.isfinite(값):
            return "계산 불가"
        if 값 < 0.01:
            return "매우 작음"
        if 값 < 0.06:
            return "작음"
        if 값 < 0.14:
            return "중간"
        return "큼"

    return pd.DataFrame(
        [
            {"효과크기": "Eta squared (η²)", "값": eta_squared, "해석": 해석(eta_squared)},
            {"효과크기": "Omega squared (ω²)", "값": omega_squared, "해석": 해석(omega_squared)},
        ]
    )


# ====================================================================
# 6. 사후검정 (Tukey HSD / Games-Howell)
# ====================================================================
def tukey_사후검정(long_data: pd.DataFrame, 알파: float) -> pd.DataFrame:
    """등분산 가정이 충족된 경우 Tukey HSD 사후검정을 수행한다."""
    결과 = pairwise_tukeyhsd(
        endog=long_data["값"].to_numpy(dtype=float),
        groups=long_data["조건"].astype(str).to_numpy(),
        alpha=알파,
    )
    표머리 = list(결과._results_table.data[0])
    표내용 = 결과._results_table.data[1:]
    원본표 = pd.DataFrame(표내용, columns=표머리)

    return pd.DataFrame(
        {
            "검정방법": "Tukey HSD",
            "조건1": 원본표["group1"],
            "조건2": 원본표["group2"],
            "평균차이(조건2-조건1)": 원본표["meandiff"].astype(float),
            "95% CI 하한": 원본표["lower"].astype(float),
            "95% CI 상한": 원본표["upper"].astype(float),
            "보정 p값": 원본표["p-adj"].astype(float),
            "유의여부": 원본표["reject"].astype(bool),
        }
    )


def games_howell_사후검정(long_data: pd.DataFrame, 알파: float) -> pd.DataFrame:
    """등분산 가정이 위배된 경우 Games-Howell 사후검정을 수행한다 (신뢰구간 포함)."""
    pg결과 = pg.pairwise_gameshowell(data=long_data, dv="값", between="조건")

    조건수 = long_data["조건"].nunique()
    결과행: list[dict] = []

    for _, 행 in pg결과.iterrows():
        se = float(행["se"])
        자유도 = float(행["df"])
        평균차이 = float(행["diff"])

        q_임계값 = float(stats.studentized_range.ppf(1 - 알파, 조건수, 자유도))
        오차범위 = q_임계값 / np.sqrt(2) * se

        결과행.append(
            {
                "검정방법": "Games-Howell",
                "조건1": 행["A"],
                "조건2": 행["B"],
                "평균차이(조건2-조건1)": 평균차이,
                "95% CI 하한": 평균차이 - 오차범위,
                "95% CI 상한": 평균차이 + 오차범위,
                "보정 p값": float(행["pval"]),
                "유의여부": bool(행["pval"] < 알파),
            }
        )

    return pd.DataFrame(결과행)


def 사후검정_수행(long_data: pd.DataFrame, 알파: float, 등분산_충족: bool) -> pd.DataFrame:
    """등분산 가정 여부에 따라 적절한 사후검정을 선택하여 수행한다."""
    if 등분산_충족:
        return tukey_사후검정(long_data, 알파)
    return games_howell_사후검정(long_data, 알파)


# ====================================================================
# 7. 최적조건 선정
# ====================================================================
def 최적조건_선정(
    기술통계: pd.DataFrame,
    anova_유의함: bool,
    사후검정표: pd.DataFrame,
    방향: str,
    목표: Optional[float],
) -> dict:
    """
    최적화 방향(최대화/최소화/목표값근접)에 따라 조건별 평균을 기준으로 순위를 매기고,
    ANOVA 유의성 여부에 따라 최적조건(그룹)을 선정한다.
    """
    순위표 = 기술통계.copy()

    if 방향 == "최대화":
        순위표["우수도점수"] = 순위표["평균"]
        오름차순 = False
    elif 방향 == "최소화":
        순위표["우수도점수"] = 순위표["평균"]
        오름차순 = True
    elif 방향 == "목표값근접":
        if 목표 is None:
            raise 분석오류("최적화_방향이 '목표값근접'인 경우 목표값을 지정해야 합니다.")
        순위표["우수도점수"] = (순위표["평균"] - 목표).abs()
        오름차순 = True
    else:
        raise 분석오류("최적화_방향은 '최대화', '최소화', '목표값근접' 중 하나여야 합니다.")

    순위표 = 순위표.sort_values("우수도점수", ascending=오름차순).reset_index(drop=True)
    최고조건 = str(순위표.loc[0, "조건"])

    if not anova_유의함:
        근거설명 = (
            "조건 간 통계적으로 유의한 차이가 확인되지 않았습니다(p ≥ 유의수준). "
            f"따라서 통계적 최적조건을 특정할 수 없으며, 평균값이 가장 우수한 조건인 "
            f"'{최고조건}'을(를) 참고용으로 제시합니다."
        )
        return {
            "순위표": 순위표,
            "최고조건": 최고조건,
            "동등조건_목록": [최고조건],
            "근거설명": 근거설명,
            "anova_유의함": False,
        }

    동등조건_목록 = [최고조건]

    if not 사후검정표.empty:
        for _, 행 in 사후검정표.iterrows():
            조건1, 조건2 = str(행["조건1"]), str(행["조건2"])
            if 최고조건 not in (조건1, 조건2):
                continue
            상대조건 = 조건2 if 조건1 == 최고조건 else 조건1
            if not bool(행["유의여부"]):
                동등조건_목록.append(상대조건)

    동등조건_목록 = sorted(set(동등조건_목록), key=lambda 이름: list(순위표["조건"]).index(이름))

    근거설명 = (
        f"조건 간 통계적으로 유의한 차이가 확인되었습니다(p < 유의수준). "
        f"목표 방향('{방향}') 기준으로 가장 우수한 조건은 '{최고조건}'이며, "
        + (
            f"사후검정 결과 이와 통계적으로 유의한 차이가 없는(동등하게 우수한) 조건은 "
            f"{', '.join([c for c in 동등조건_목록 if c != 최고조건])} 입니다."
            if len(동등조건_목록) > 1
            else "사후검정 결과 이 조건과 통계적으로 동등한 다른 조건은 없습니다."
        )
    )

    return {
        "순위표": 순위표,
        "최고조건": 최고조건,
        "동등조건_목록": 동등조건_목록,
        "근거설명": 근거설명,
        "anova_유의함": True,
    }


# ====================================================================
# 8. 시각화
# ====================================================================
def _그림을_base64로_변환(figure) -> str:
    """matplotlib figure를 PNG base64 문자열로 변환한다 (HTML에 바로 삽입하기 위함)."""
    버퍼 = io.BytesIO()
    figure.savefig(버퍼, format="png", bbox_inches="tight", dpi=140)
    plt.close(figure)
    버퍼.seek(0)
    return base64.b64encode(버퍼.read()).decode("utf-8")


def 박스플롯_생성(long_data: pd.DataFrame, 반응변수명: str) -> str:
    """조건별 박스플롯(이상치 포함)을 생성한다."""
    figure, 축 = plt.subplots(figsize=(7, 5))
    sns.boxplot(data=long_data, x="조건", y="값", ax=축, showfliers=True)
    sns.stripplot(data=long_data, x="조건", y="값", ax=축, color="black", size=3, alpha=0.4)
    축.set_xlabel("조건")
    축.set_ylabel(반응변수명)
    축.set_title(f"조건별 {반응변수명} 분포 (박스플롯)")
    return _그림을_base64로_변환(figure)


def 평균비교_막대그래프_생성(
    기술통계: pd.DataFrame,
    반응변수명: str,
    최적조건_목록: list[str],
) -> str:
    """조건별 평균 비교 막대그래프(95% 신뢰구간 오차막대)를 생성하고 최적조건을 강조 표시한다."""
    figure, 축 = plt.subplots(figsize=(7, 5))

    오차범위 = (기술통계["95% CI 상한"] - 기술통계["95% CI 하한"]) / 2
    색상목록 = ["#ff7f0e" if 조건 in 최적조건_목록 else "#4c72b0" for 조건 in 기술통계["조건"]]

    축.bar(
        기술통계["조건"], 기술통계["평균"],
        yerr=오차범위, capsize=5, color=색상목록, edgecolor="black",
    )
    축.set_xlabel("조건")
    축.set_ylabel(f"{반응변수명} 평균 (오차막대: 95% CI)")
    축.set_title("조건별 평균 비교 (주황색: 최적조건)")
    return _그림을_base64로_변환(figure)


def 잔차_QQ플롯_생성(잔차값: np.ndarray) -> str:
    """ANOVA 잔차에 대한 Q-Q plot을 생성하여 정규성 가정을 시각적으로 확인한다."""
    figure, 축 = plt.subplots(figsize=(6, 6))
    stats.probplot(잔차값, dist="norm", plot=축)
    축.set_title("잔차 Q-Q Plot (정규성 확인)")
    return _그림을_base64로_변환(figure)


# ====================================================================
# 9. HTML 보고서 생성
# ====================================================================
def _표를_html로(df: pd.DataFrame, 소수점: int = 4) -> str:
    """DataFrame을 보고서에 넣기 좋은 HTML 표로 변환한다."""
    if df.empty:
        return "<p>해당 사항 없음</p>"
    return df.to_html(index=False, float_format=lambda v: f"{v:.{소수점}f}", na_rep="-", classes="data-table")


def html_보고서_생성(
    입력파일명: str,
    조건목록: list[str],
    표본수_요약: pd.DataFrame,
    제외된_조건: list[str],
    기술통계: pd.DataFrame,
    정규성표: pd.DataFrame,
    등분산성표: pd.DataFrame,
    사용된_방법: str,
    anova_표: pd.DataFrame,
    anova_유의함: bool,
    p값: float,
    유의수준: float,
    사후검정표: pd.DataFrame,
    효과크기표: pd.DataFrame,
    박스플롯_base64: str,
    막대그래프_base64: str,
    qq플롯_base64: str,
    최적조건결과: dict,
    반응변수명: str,
) -> str:
    """분석 결과 전체를 하나의 HTML 문자열로 조합한다."""
    생성시각 = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    유의성_문구 = (
        f"<span class='sig'>통계적으로 유의한 차이가 있습니다 (p = {p값:.4f} &lt; α = {유의수준}).</span>"
        if anova_유의함 else
        f"<span class='nonsig'>통계적으로 유의한 차이가 확인되지 않았습니다 (p = {p값:.4f} ≥ α = {유의수준}).</span>"
    )

    제외_안내 = (
        f"<p class='warn'>다음 조건은 표본수 부족으로 분석에서 제외되었습니다: {', '.join(제외된_조건)}</p>"
        if 제외된_조건 else ""
    )

    사후검정_구역 = (
        f"<h2>5. 사후검정 결과</h2>{_표를_html로(사후검정표)}"
        if anova_유의함 and not 사후검정표.empty
        else "<h2>5. 사후검정 결과</h2><p>ANOVA 결과가 유의하지 않아 사후검정을 수행하지 않았습니다.</p>"
    )

    동등조건_문구 = ", ".join(
        [c for c in 최적조건결과["동등조건_목록"] if c != 최적조건결과["최고조건"]]
    ) or "없음"

    최적조건_행 = 기술통계[기술통계["조건"] == 최적조건결과["최고조건"]].iloc[0]

    html = f"""
<html lang="ko">
<head>
<meta charset="utf-8">
<title>One-way ANOVA 분석 보고서</title>
<style>
  body {{ font-family: "Malgun Gothic", "맑은 고딕", sans-serif; margin: 40px; color: #222; line-height: 1.6; }}
  h1 {{ border-bottom: 3px solid #333; padding-bottom: 8px; }}
  h2 {{ margin-top: 36px; border-left: 6px solid #4c72b0; padding-left: 10px; }}
  table.data-table {{ border-collapse: collapse; width: 100%; margin: 12px 0; }}
  table.data-table th, table.data-table td {{ border: 1px solid #ccc; padding: 6px 10px; text-align: center; }}
  table.data-table th {{ background-color: #4c72b0; color: white; }}
  table.data-table tr:nth-child(even) {{ background-color: #f5f7fb; }}
  .sig {{ color: #c0392b; font-weight: bold; }}
  .nonsig {{ color: #555; font-weight: bold; }}
  .warn {{ color: #b8860b; background: #fff8e1; padding: 8px; border-radius: 4px; }}
  .summary-box {{ background: #eef4ff; border: 1px solid #4c72b0; border-radius: 6px; padding: 16px 20px; margin: 16px 0; }}
  img {{ max-width: 100%; border: 1px solid #ddd; margin: 10px 0; }}
  .footer {{ margin-top: 50px; color: #888; font-size: 0.85em; }}
</style>
</head>
<body>

<h1>One-way ANOVA 분석 보고서</h1>
<p>생성 시각: {생성시각}</p>

<h2>1. 데이터 개요</h2>
<p>입력 파일: <b>{입력파일명}</b></p>
<p>분석 대상 반응변수: <b>{반응변수명}</b></p>
<p>조건 목록: {', '.join(조건목록)}</p>
{제외_안내}
{_표를_html로(표본수_요약, 0)}

<h2>2. 조건별 기술통계</h2>
{_표를_html로(기술통계)}

<h2>3. 사전 가정 검토</h2>
<h3>3-1. 정규성 검정 (Shapiro-Wilk, 대표본은 Anderson-Darling 보조 제공)</h3>
{_표를_html로(정규성표)}
<h3>3-2. 등분산성 검정 (Levene 기준 판단, Bartlett 참고)</h3>
{_표를_html로(등분산성표)}
<p><b>선택된 분석 방법:</b> {사용된_방법}</p>

<h2>4. ANOVA 결과</h2>
{_표를_html로(anova_표)}
<p>{유의성_문구}</p>

{사후검정_구역}

<h2>6. 효과크기</h2>
{_표를_html로(효과크기표)}
<p>Eta-squared(η²)는 전체 변동 중 조건 간 차이로 설명되는 비율을, Omega-squared(ω²)는 표본 편향을 보정한 효과크기를 나타냅니다.</p>

<h2>7. 그래프</h2>
<h3>7-1. 조건별 박스플롯</h3>
<img src="data:image/png;base64,{박스플롯_base64}" alt="박스플롯">
<h3>7-2. 조건별 평균 비교 막대그래프</h3>
<img src="data:image/png;base64,{막대그래프_base64}" alt="평균 비교 막대그래프">
<h3>7-3. 잔차 Q-Q Plot</h3>
<img src="data:image/png;base64,{qq플롯_base64}" alt="Q-Q Plot">

<h2>8. 최적조건 선정 결과</h2>
<div class="summary-box">
<p>{최적조건결과['근거설명']}</p>
<p><b>추천 조건:</b> {최적조건결과['최고조건']}
   (평균 {최적조건_행['평균']:.4f}, 표준편차 {최적조건_행['표준편차']:.4f}, 표본수 {int(최적조건_행['표본수'])},
    95% CI [{최적조건_행['95% CI 하한']:.4f}, {최적조건_행['95% CI 상한']:.4f}])</p>
<p><b>통계적으로 동등하게 우수한 조건:</b> {동등조건_문구}</p>
</div>

<div class="footer">
<p>본 보고서는 Sonnet5_one_way_ANOVA.py 스크립트에 의해 자동 생성되었습니다.</p>
</div>

</body>
</html>
"""
    return html


# ====================================================================
# 10. 메인 실행 흐름
# ====================================================================
def 메인() -> None:
    """전체 분석 파이프라인을 순서대로 실행한다."""
    try:
        한글_폰트_설정()

        print(f"[진행] 데이터 불러오는 중: {입력_파일_경로.name}")
        wide_df = 데이터_불러오기(입력_파일_경로, 시트명)
        조건목록 = list(wide_df.columns)
        print(f"[진행] 인식된 조건: {조건목록}")

        long_data, 표본수_요약, 제외된_조건 = wide를_long으로_변환(wide_df, 최소_표본수)
        유효_조건목록 = [c for c in 조건목록 if c not in 제외된_조건]

        print("[진행] 기술통계 계산 중")
        기술통계 = 기술통계_계산(long_data, 유의수준)

        print("[진행] 정규성 및 등분산성 검정 수행 중")
        정규성표 = 정규성_검정(long_data)
        등분산성표 = 등분산성_검정(long_data)
        levene_p = float(등분산성표.loc[등분산성표["검정"] == "Levene", "p값"].iloc[0])
        등분산_충족 = levene_p >= 유의수준

        print(f"[진행] ANOVA 수행 중 ({'표준' if 등분산_충족 else 'Welch'})")
        anova_표, 사용된_방법, p값, 잔차값, 효과크기표 = anova_수행(long_data, 등분산_충족)
        anova_유의함 = p값 < 유의수준

        print("[진행] 사후검정 수행 중" if anova_유의함 else "[진행] ANOVA 결과 비유의, 사후검정 생략")
        사후검정표 = 사후검정_수행(long_data, 유의수준, 등분산_충족) if anova_유의함 else pd.DataFrame()

        print("[진행] 최적조건 선정 중")
        최적조건결과 = 최적조건_선정(기술통계, anova_유의함, 사후검정표, 최적화_방향, 목표값)

        print("[진행] 그래프 생성 중")
        박스플롯_base64 = 박스플롯_생성(long_data, 반응변수명)
        막대그래프_base64 = 평균비교_막대그래프_생성(기술통계, 반응변수명, 최적조건결과["동등조건_목록"])
        qq플롯_base64 = 잔차_QQ플롯_생성(잔차값)

        print("[진행] HTML 보고서 작성 중")
        보고서_폴더.mkdir(parents=True, exist_ok=True)
        html_내용 = html_보고서_생성(
            입력파일명=입력_파일명,
            조건목록=유효_조건목록,
            표본수_요약=표본수_요약,
            제외된_조건=제외된_조건,
            기술통계=기술통계,
            정규성표=정규성표,
            등분산성표=등분산성표,
            사용된_방법=사용된_방법,
            anova_표=anova_표,
            anova_유의함=anova_유의함,
            p값=p값,
            유의수준=유의수준,
            사후검정표=사후검정표,
            효과크기표=효과크기표,
            박스플롯_base64=박스플롯_base64,
            막대그래프_base64=막대그래프_base64,
            qq플롯_base64=qq플롯_base64,
            최적조건결과=최적조건결과,
            반응변수명=반응변수명,
        )
        보고서_파일_경로.write_text(html_내용, encoding="utf-8")

        print(f"[완료] 보고서가 생성되었습니다: {보고서_파일_경로}")

        import webbrowser
        webbrowser.open(보고서_파일_경로.resolve().as_uri())

    except 분석오류 as 예외:
        print(f"\n[분석 중단] {예외}")
    except Exception:
        print("\n[예상하지 못한 오류가 발생했습니다]")
        traceback.print_exc()


if __name__ == "__main__":
    메인()
