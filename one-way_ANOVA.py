# -*- coding: utf-8 -*-
"""
one_way_anova.py
Wide-format Excel One-way ANOVA 및 최적조건 선정 프로그램

설치:
python -m pip install --upgrade pip
python -m pip install "pandas>=2.3.3" numpy scipy statsmodels matplotlib seaborn openpyxl patsy
"""

from __future__ import annotations

import base64
import html
import io
import itertools
import logging
import math
import platform
import sys
import traceback
import warnings
import webbrowser

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Optional

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = "data.xlsx"
DATA_FILE = BASE_DIR / INPUT_FILE
REPORT_DIR = BASE_DIR / "report"
LOG_FILE = REPORT_DIR / "one_way_anova.log"

PROGRAM_NAME = "Wide-format One-way ANOVA 분석도구"
PROGRAM_VERSION = "1.0.0"

# 다음 값을 지정하면 GUI 없이 실행할 수 있다.
SHEET_NAME: Optional[str] = None
SELECTED_COLUMNS: list[str] = []
EXCLUDED_COLUMNS: list[str] = []

ALPHA = 0.05
OPTIMIZATION_TYPE = "maximize"  # maximize, minimize, target
TARGET_VALUE: Optional[float] = None

# mean, median, target_deviation, desirability
OPTIMAL_CRITERION = "mean"

DESIRABILITY_LOWER: Optional[float] = None
DESIRABILITY_UPPER: Optional[float] = None
DESIRABILITY_WEIGHT = 1.0

RUN_POSTHOC = True
RUN_NONPARAMETRIC = True
RUN_BOOTSTRAP = True
AUTO_OPEN_REPORT = True

# bonferroni, holm, fdr_bh
MULTIPLE_CORRECTION = "holm"

BOOTSTRAP_ITERATIONS = 5000
RANDOM_SEED = 20260731
MAX_FACET_CONDITIONS = 12

try:
    import numpy as np
    import pandas as pd
    import scipy

    from scipy import stats
    from scipy.stats import studentized_range

    import matplotlib
    import matplotlib.pyplot as plt
    import seaborn as sns

    import statsmodels
    import statsmodels.api as sm
    import statsmodels.formula.api as smf

    from statsmodels.stats.anova import anova_lm
    from statsmodels.stats.multicomp import pairwise_tukeyhsd
    from statsmodels.stats.multitest import multipletests
    from statsmodels.stats.oneway import anova_oneway

    import openpyxl

except ImportError as exc:
    print(
        "\n[패키지 오류]\n"
        f"필수 패키지를 불러올 수 없습니다: "
        f"{getattr(exc, 'name', str(exc))}\n\n"
        "다음 명령을 실행하십시오.\n"
        'python -m pip install "pandas>=2.3.3" numpy scipy '
        "statsmodels matplotlib seaborn openpyxl patsy"
    )
    raise SystemExit(1) from exc


class AnalysisError(Exception):
    """사용자에게 표시할 분석 오류."""


@dataclass
class Config:
    """프로그램 분석 설정."""

    sheet: str
    columns: list[str]
    excluded: list[str]
    alpha: float
    optimization: str
    target: Optional[float]
    criterion: str
    lower: Optional[float]
    upper: Optional[float]
    weight: float
    posthoc: bool
    nonparametric: bool
    bootstrap: bool
    auto_open: bool
    correction: str = "holm"


@dataclass
class DataResult:
    """정제된 데이터와 품질 점검 결과."""

    wide: pd.DataFrame
    long: pd.DataFrame
    groups: dict[str, np.ndarray]
    audit: pd.DataFrame
    exclusions: list[str]
    invalid_cells: pd.DataFrame
    original_rows: int
    original_columns: int


@dataclass
class TestResult:
    """통계검정 결과 묶음."""

    model: Any
    anova: pd.DataFrame
    effect_sizes: pd.DataFrame
    normality: pd.DataFrame
    homogeneity: pd.DataFrame
    welch: pd.DataFrame
    kruskal: pd.DataFrame
    posthoc: pd.DataFrame
    nonparametric_posthoc: pd.DataFrame
    influence: pd.DataFrame
    outliers: pd.DataFrame
    residual_shapiro_p: float
    brown_p: float
    primary_p: float
    primary_method: str


@dataclass
class OptimumResult:
    """최적조건 선정 결과."""

    ranking: pd.DataFrame
    numerical_optimum: str
    candidate_set: list[str]
    significantly_different: list[str]
    not_significantly_different: list[str]
    recommended: str
    reason: str
    auto_bounds: bool


def setup_logging() -> None:
    """보고서 폴더와 UTF-8 로그를 설정한다."""
    REPORT_DIR.mkdir(parents=True, exist_ok=True)

    logging.basicConfig(
        filename=LOG_FILE,
        level=logging.INFO,
        encoding="utf-8",
        force=True,
        format="%(asctime)s [%(levelname)s] %(message)s",
    )
    logging.info("=" * 70)
    logging.info("%s %s 시작", PROGRAM_NAME, PROGRAM_VERSION)


def step(message: str) -> None:
    """진행 상황을 콘솔과 로그에 출력한다."""
    print(f"[진행] {message}")
    logging.info(message)


def finite_float(value: Any) -> float:
    """값을 유한한 실수로 변환한다."""
    try:
        number = float(value)
        return number if np.isfinite(number) else np.nan
    except (TypeError, ValueError):
        return np.nan


def p_text(value: Any) -> str:
    """p값을 보고서용 문자열로 변환한다."""
    p = finite_float(value)

    if np.isnan(p):
        return "계산 불가"
    if p < 0.001:
        return "p < 0.001"
    return f"p = {p:.4f}"


def significance_mark(value: Any) -> str:
    """p값의 유의성 표시를 반환한다."""
    p = finite_float(value)

    if np.isnan(p):
        return ""
    if p < 0.001:
        return "***"
    if p < 0.01:
        return "**"
    if p < 0.05:
        return "*"
    return "ns"


def correction_name(value: str) -> str:
    """다중검정 보정 이름을 반환한다."""
    return {
        "bonferroni": "Bonferroni",
        "holm": "Holm",
        "fdr_bh": "Benjamini–Hochberg FDR",
    }.get(value, value)


def read_sheet_names(path: Path) -> list[str]:
    """엑셀 통합문서의 시트 목록을 읽는다."""
    if not path.exists():
        raise AnalysisError(
            f"입력 파일을 찾을 수 없습니다: {path.name}\n"
            "one_way_anova.py와 같은 폴더에 data.xlsx를 배치하십시오."
        )

    try:
        workbook = openpyxl.load_workbook(
            path,
            read_only=True,
            data_only=True,
        )
        names = list(workbook.sheetnames)
        workbook.close()

    except Exception as exc:
        raise AnalysisError(
            f"엑셀 파일을 열 수 없습니다: {exc}"
        ) from exc

    if not names:
        raise AnalysisError("엑셀 파일에 분석 가능한 시트가 없습니다.")

    return names


def raw_headers(path: Path, sheet: str) -> list[str]:
    """pandas가 열 이름을 변경하기 전에 원본 헤더를 검사한다."""
    try:
        workbook = openpyxl.load_workbook(
            path,
            read_only=True,
            data_only=True,
        )

        if sheet not in workbook.sheetnames:
            workbook.close()
            raise AnalysisError(
                f"선택한 시트가 없습니다: {sheet}"
            )

        worksheet = workbook[sheet]
        first_row = next(
            worksheet.iter_rows(
                min_row=1,
                max_row=1,
                values_only=True,
            )
        )
        workbook.close()

    except AnalysisError:
        raise
    except StopIteration as exc:
        raise AnalysisError(
            "엑셀 첫 번째 행에 조건명이 없습니다."
        ) from exc
    except Exception as exc:
        raise AnalysisError(
            f"엑셀 조건명 검사에 실패했습니다: {exc}"
        ) from exc

    headers = [
        "" if value is None else str(value).strip()
        for value in first_row
    ]
    headers = [header for header in headers if header]

    duplicates = sorted({
        header
        for header in headers
        if headers.count(header) > 1
    })

    if duplicates:
        raise AnalysisError(
            "중복된 조건명이 있습니다: "
            + ", ".join(duplicates)
        )

    if not headers:
        raise AnalysisError("유효한 조건명이 없습니다.")

    return headers


def read_preview(path: Path, sheet: str) -> pd.DataFrame:
    """GUI 선택에 사용할 시트 미리보기를 읽는다."""
    raw_headers(path, sheet)

    try:
        return pd.read_excel(
            path,
            sheet_name=sheet,
            engine="openpyxl",
        )
    except Exception as exc:
        raise AnalysisError(
            f"시트를 읽는 중 오류가 발생했습니다: {exc}"
        ) from exc


def select_settings_gui(
    path: Path,
    sheets: list[str],
) -> Optional[Config]:
    """tkinter GUI에서 분석 설정을 입력받는다."""
    try:
        import tkinter as tk
        from tkinter import messagebox, ttk
    except Exception as exc:
        logging.warning("tkinter import 실패: %s", exc)
        return None

    result: dict[str, Any] = {}
    root: Any = None

    try:
        root = tk.Tk()
        root.title("One-way ANOVA 분석 설정")

        # 화면 크기를 고려하여 팝업창 높이를 제한한다.
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()

        window_width = min(820, max(720, screen_width - 80))
        window_height = min(620, max(480, screen_height - 120))

        root.geometry(
            f"{window_width}x{window_height}"
        )
        root.minsize(720, 480)

        # 전체 GUI 외곽 프레임
        outer = ttk.Frame(root)
        outer.pack(fill="both", expand=True)

        # 분석 실행/취소 버튼을 창 하단에 고정한다.
        # 실제 버튼은 submit, cancel 함수 정의 후 이 프레임에 생성한다.
        buttons = ttk.Frame(
            outer,
            padding=(14, 8, 14, 12),
        )
        buttons.pack(
            side="bottom",
            fill="x",
        )

        ttk.Separator(
            outer,
            orient="horizontal",
        ).pack(
            side="bottom",
            fill="x",
        )

        # 버튼 영역을 제외한 스크롤 가능 영역
        scroll_area = ttk.Frame(outer)
        scroll_area.pack(
            side="top",
            fill="both",
            expand=True,
        )

        canvas = tk.Canvas(
            scroll_area,
            highlightthickness=0,
            borderwidth=0,
        )
        page_scrollbar = ttk.Scrollbar(
            scroll_area,
            orient="vertical",
            command=canvas.yview,
        )

        canvas.configure(
            yscrollcommand=page_scrollbar.set
        )

        page_scrollbar.pack(
            side="right",
            fill="y",
        )
        canvas.pack(
            side="left",
            fill="both",
            expand=True,
        )

        # 기존 설정 위젯들이 들어갈 실제 프레임
        main = ttk.Frame(
            canvas,
            padding=14,
        )

        main_window = canvas.create_window(
            (0, 0),
            window=main,
            anchor="nw",
        )

        def update_scroll_region(
            _event: Any = None,
        ) -> None:
            """내용 크기가 변경되면 스크롤 범위를 갱신한다."""
            canvas.configure(
                scrollregion=canvas.bbox("all")
            )

        def resize_main_frame(event: Any) -> None:
            """스크롤 내부 프레임 너비를 Canvas 너비에 맞춘다."""
            canvas.itemconfigure(
                main_window,
                width=event.width,
            )

        main.bind(
            "<Configure>",
            update_scroll_region,
        )
        canvas.bind(
            "<Configure>",
            resize_main_frame,
        )

        def scroll_page(event: Any) -> Optional[str]:
            """마우스 휠로 전체 설정 화면을 스크롤한다."""
            try:
                widget = root.winfo_containing(
                    event.x_root,
                    event.y_root,
                )

                # 조건 열 Listbox 위에서는 Listbox 자체가 스크롤되도록 한다.
                if (
                    widget is not None
                    and widget.winfo_class() == "Listbox"
                ):
                    return None

                # Linux 마우스 휠
                if getattr(event, "num", None) == 4:
                    canvas.yview_scroll(
                        -3,
                        "units",
                    )
                elif getattr(event, "num", None) == 5:
                    canvas.yview_scroll(
                        3,
                        "units",
                    )

                # Windows 및 macOS 마우스 휠
                else:
                    delta = getattr(
                        event,
                        "delta",
                        0,
                    )

                    if delta == 0:
                        return None

                    direction = (
                        -1
                        if delta > 0
                        else 1
                    )

                    canvas.yview_scroll(
                        direction * 3,
                        "units",
                    )

                return "break"

            except Exception:
                return None

        # Windows 및 macOS
        root.bind_all(
            "<MouseWheel>",
            scroll_page,
        )

        # Linux
        root.bind_all(
            "<Button-4>",
            scroll_page,
        )
        root.bind_all(
            "<Button-5>",
            scroll_page,
        )

        ttk.Label(
            main,
            text="One-way ANOVA 분석 설정",
            font=("", 16, "bold"),
        ).pack(anchor="w", pady=(0, 10))

        sheet_var = tk.StringVar(value=sheets[0])

        ttk.Label(main, text="분석 시트").pack(anchor="w")
        sheet_box = ttk.Combobox(
            main,
            textvariable=sheet_var,
            values=sheets,
            state="readonly",
        )
        sheet_box.pack(fill="x", pady=(2, 8))

        ttk.Label(
            main,
            text="분석 조건 열 — Ctrl 또는 Shift로 여러 열 선택",
        ).pack(anchor="w")

        list_frame = ttk.Frame(main)
        list_frame.pack(fill="both", expand=True, pady=(2, 8))

        column_list = tk.Listbox(
            list_frame,
            selectmode=tk.MULTIPLE,
            exportselection=False,
            height=8,
        )
        scrollbar = ttk.Scrollbar(
            list_frame,
            orient="vertical",
            command=column_list.yview,
        )
        column_list.configure(
            yscrollcommand=scrollbar.set
        )
        column_list.pack(
            side="left",
            fill="both",
            expand=True,
        )
        scrollbar.pack(side="right", fill="y")

        def refresh_columns(*_: Any) -> None:
            """선택한 시트의 열 목록을 갱신한다."""
            try:
                preview = read_preview(
                    path,
                    sheet_var.get(),
                )
                column_list.delete(0, tk.END)

                for column in preview.columns:
                    column_list.insert(
                        tk.END,
                        str(column).strip(),
                    )

                if len(preview.columns):
                    column_list.select_set(0, tk.END)

            except Exception as exc:
                messagebox.showerror(
                    "시트 오류",
                    str(exc),
                )

        sheet_box.bind(
            "<<ComboboxSelected>>",
            refresh_columns,
        )
        refresh_columns()

        settings = ttk.Frame(main)
        settings.pack(fill="x", pady=4)

        alpha_var = tk.StringVar(value=str(ALPHA))
        optimization_var = tk.StringVar(
            value=OPTIMIZATION_TYPE
        )
        criterion_var = tk.StringVar(
            value=OPTIMAL_CRITERION
        )
        target_var = tk.StringVar(
            value=(
                ""
                if TARGET_VALUE is None
                else str(TARGET_VALUE)
            )
        )
        lower_var = tk.StringVar(
            value=(
                ""
                if DESIRABILITY_LOWER is None
                else str(DESIRABILITY_LOWER)
            )
        )
        upper_var = tk.StringVar(
            value=(
                ""
                if DESIRABILITY_UPPER is None
                else str(DESIRABILITY_UPPER)
            )
        )
        weight_var = tk.StringVar(
            value=str(DESIRABILITY_WEIGHT)
        )
        correction_var = tk.StringVar(
            value=MULTIPLE_CORRECTION
        )

        option_rows = [
            ("유의수준", alpha_var, None),
            (
                "최적화 특성",
                optimization_var,
                ["maximize", "minimize", "target"],
            ),
            (
                "최적조건 선정 방식",
                criterion_var,
                [
                    "mean",
                    "median",
                    "target_deviation",
                    "desirability",
                ],
            ),
            ("목표값", target_var, None),
            ("허용 하한", lower_var, None),
            ("허용 상한", upper_var, None),
            ("Desirability 가중 지수", weight_var, None),
            (
                "다중검정 보정",
                correction_var,
                ["bonferroni", "holm", "fdr_bh"],
            ),
        ]

        for row, (label, variable, choices) in enumerate(
            option_rows
        ):
            ttk.Label(
                settings,
                text=label,
            ).grid(
                row=row,
                column=0,
                sticky="w",
                padx=(0, 8),
                pady=3,
            )

            if choices is None:
                widget = ttk.Entry(
                    settings,
                    textvariable=variable,
                    width=30,
                )
            else:
                widget = ttk.Combobox(
                    settings,
                    textvariable=variable,
                    values=choices,
                    state="readonly",
                    width=28,
                )

            widget.grid(
                row=row,
                column=1,
                sticky="w",
                pady=3,
            )

        posthoc_var = tk.BooleanVar(
            value=RUN_POSTHOC
        )
        nonparametric_var = tk.BooleanVar(
            value=RUN_NONPARAMETRIC
        )
        bootstrap_var = tk.BooleanVar(
            value=RUN_BOOTSTRAP
        )
        open_var = tk.BooleanVar(
            value=AUTO_OPEN_REPORT
        )

        for label, variable in [
            ("사후검정 실행", posthoc_var),
            ("비모수 참고 분석 실행", nonparametric_var),
            ("Bootstrap 신뢰구간 실행", bootstrap_var),
            ("완료 후 HTML 보고서 자동 열기", open_var),
        ]:
            ttk.Checkbutton(
                main,
                text=label,
                variable=variable,
            ).pack(anchor="w")

        ttk.Label(
            main,
            text=(
                "maximize=망대, minimize=망소, target=망목\n"
                "허용 하한·상한을 비워 두면 관측 범위를 참고하여 자동 설정합니다."
            ),
            foreground="#555555",
        ).pack(anchor="w", pady=6)

        # buttons 프레임은 팝업창 하단에 고정되어 있다.

        def optional_float(text: str) -> Optional[float]:
            """빈 문자열은 None, 그 외에는 float로 변환한다."""
            return (
                None
                if not text.strip()
                else float(text)
            )

        def submit() -> None:
            """GUI 설정을 검증하고 저장한다."""
            try:
                columns = [
                    column_list.get(index)
                    for index in column_list.curselection()
                ]
                alpha = float(alpha_var.get())
                target = optional_float(target_var.get())
                lower = optional_float(lower_var.get())
                upper = optional_float(upper_var.get())
                weight = float(weight_var.get())
                optimization = optimization_var.get()
                criterion = criterion_var.get()

                if len(columns) < 2:
                    raise ValueError(
                        "조건 열을 2개 이상 선택하십시오."
                    )
                if not 0 < alpha < 1:
                    raise ValueError(
                        "유의수준은 0과 1 사이여야 합니다."
                    )
                if weight <= 0:
                    raise ValueError(
                        "가중 지수는 0보다 커야 합니다."
                    )
                if optimization == "target" and target is None:
                    raise ValueError(
                        "망목특성에는 목표값이 필요합니다."
                    )
                if (
                    lower is not None
                    and upper is not None
                    and lower >= upper
                ):
                    raise ValueError(
                        "허용 하한은 허용 상한보다 작아야 합니다."
                    )

                result["config"] = Config(
                    sheet=sheet_var.get(),
                    columns=columns,
                    excluded=[],
                    alpha=alpha,
                    optimization=optimization,
                    target=target,
                    criterion=criterion,
                    lower=lower,
                    upper=upper,
                    weight=weight,
                    posthoc=posthoc_var.get(),
                    nonparametric=nonparametric_var.get(),
                    bootstrap=bootstrap_var.get(),
                    auto_open=open_var.get(),
                    correction=correction_var.get(),
                )
                root.destroy()

            except Exception as exc:
                messagebox.showerror(
                    "설정 오류",
                    str(exc),
                )

        def cancel() -> None:
            """분석을 취소한다."""
            result["cancelled"] = True
            root.destroy()

        ttk.Button(
            buttons,
            text="분석 실행",
            command=submit,
        ).pack(side="right", padx=4)

        ttk.Button(
            buttons,
            text="취소",
            command=cancel,
        ).pack(side="right", padx=4)

        root.protocol(
            "WM_DELETE_WINDOW",
            cancel,
        )
        root.mainloop()

        if result.get("cancelled"):
            raise AnalysisError(
                "사용자가 분석을 취소했습니다."
            )

        return result.get("config")

    except AnalysisError:
        raise
    except Exception as exc:
        logging.warning(
            "GUI 실행 실패, 콘솔로 전환: %s",
            exc,
        )

        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass

        return None


def select_settings_console(
    path: Path,
    sheets: list[str],
) -> Config:
    """GUI를 사용할 수 없을 때 콘솔에서 설정을 입력받는다."""
    try:
        print("\n[시트 목록]")
        for index, sheet in enumerate(sheets, 1):
            print(f"{index}. {sheet}")

        sheet_index = int(
            input("시트 번호(기본 1): ").strip() or "1"
        ) - 1
        sheet = sheets[sheet_index]

        preview = read_preview(path, sheet)
        columns = [
            str(column).strip()
            for column in preview.columns
        ]

        print("\n[조건 열]")
        for index, column in enumerate(columns, 1):
            print(f"{index}. {column}")

        column_text = input(
            "사용할 열 번호(쉼표 구분, Enter=전체): "
        ).strip()

        selected = (
            columns
            if not column_text
            else [
                columns[int(value.strip()) - 1]
                for value in column_text.split(",")
            ]
        )

        alpha = float(
            input(f"유의수준(기본 {ALPHA}): ").strip()
            or ALPHA
        )
        optimization = (
            input(
                "최적화 특성(maximize/minimize/target): "
            ).strip().lower()
            or OPTIMIZATION_TYPE
        )
        criterion = (
            input(
                "선정 방식(mean/median/target_deviation/desirability): "
            ).strip().lower()
            or OPTIMAL_CRITERION
        )

        target_text = input(
            "목표값(망목특성일 때 필수): "
        ).strip()
        lower_text = input(
            "허용 하한(자동이면 Enter): "
        ).strip()
        upper_text = input(
            "허용 상한(자동이면 Enter): "
        ).strip()
        weight_text = input(
            f"가중 지수(기본 {DESIRABILITY_WEIGHT}): "
        ).strip()

        target = (
            float(target_text)
            if target_text
            else None
        )
        lower = (
            float(lower_text)
            if lower_text
            else None
        )
        upper = (
            float(upper_text)
            if upper_text
            else None
        )
        weight = (
            float(weight_text)
            if weight_text
            else DESIRABILITY_WEIGHT
        )

        if len(selected) < 2:
            raise AnalysisError(
                "조건 열을 2개 이상 선택하십시오."
            )
        if not 0 < alpha < 1:
            raise AnalysisError(
                "유의수준은 0과 1 사이여야 합니다."
            )
        if optimization == "target" and target is None:
            raise AnalysisError(
                "망목특성에는 목표값이 필요합니다."
            )

        return Config(
            sheet=sheet,
            columns=selected,
            excluded=[],
            alpha=alpha,
            optimization=optimization,
            target=target,
            criterion=criterion,
            lower=lower,
            upper=upper,
            weight=weight,
            posthoc=RUN_POSTHOC,
            nonparametric=RUN_NONPARAMETRIC,
            bootstrap=RUN_BOOTSTRAP,
            auto_open=AUTO_OPEN_REPORT,
            correction=MULTIPLE_CORRECTION,
        )

    except AnalysisError:
        raise
    except EOFError as exc:
        raise AnalysisError(
            "GUI와 콘솔 입력을 모두 사용할 수 없습니다. "
            "코드 상단 설정값을 직접 지정하십시오."
        ) from exc
    except (ValueError, IndexError) as exc:
        raise AnalysisError(
            "콘솔 설정값 또는 선택 번호가 올바르지 않습니다."
        ) from exc


def get_config(path: Path) -> Config:
    """상단 설정 또는 GUI/콘솔에서 분석 설정을 가져온다."""
    sheets = read_sheet_names(path)

    if SHEET_NAME is not None and SELECTED_COLUMNS:
        config = Config(
            sheet=SHEET_NAME,
            columns=list(SELECTED_COLUMNS),
            excluded=list(EXCLUDED_COLUMNS),
            alpha=ALPHA,
            optimization=OPTIMIZATION_TYPE,
            target=TARGET_VALUE,
            criterion=OPTIMAL_CRITERION,
            lower=DESIRABILITY_LOWER,
            upper=DESIRABILITY_UPPER,
            weight=DESIRABILITY_WEIGHT,
            posthoc=RUN_POSTHOC,
            nonparametric=RUN_NONPARAMETRIC,
            bootstrap=RUN_BOOTSTRAP,
            auto_open=AUTO_OPEN_REPORT,
            correction=MULTIPLE_CORRECTION,
        )
    else:
        config = select_settings_gui(path, sheets)

        if config is None:
            config = select_settings_console(
                path,
                sheets,
            )

    if config.sheet not in sheets:
        raise AnalysisError(
            f"선택한 시트가 없습니다: {config.sheet}"
        )

    if config.optimization not in {
        "maximize",
        "minimize",
        "target",
    }:
        raise AnalysisError(
            "최적화 특성은 maximize, minimize 또는 target이어야 합니다."
        )

    if config.criterion not in {
        "mean",
        "median",
        "target_deviation",
        "desirability",
    }:
        raise AnalysisError(
            "지원하지 않는 최적조건 선정 방식입니다."
        )

    if config.optimization == "target" and config.target is None:
        raise AnalysisError(
            "망목특성에는 목표값이 필요합니다."
        )

    if config.correction not in {
        "bonferroni",
        "holm",
        "fdr_bh",
    }:
        raise AnalysisError(
            "지원하지 않는 다중검정 보정 방식입니다."
        )

    if not 0 < config.alpha < 1:
        raise AnalysisError(
            "유의수준은 0과 1 사이여야 합니다."
        )

    if config.weight <= 0:
        raise AnalysisError(
            "Desirability 가중 지수는 0보다 커야 합니다."
        )

    return config


def validate_wide_data(
    path: Path,
    config: Config,
) -> DataResult:
    """
    Wide-format 데이터를 조건별로 독립 정제한다.

    한 조건 열의 결측값은 같은 Excel 행의 다른 조건값에
    영향을 주지 않는다.
    """
    raw_headers(path, config.sheet)

    try:
        raw = pd.read_excel(
            path,
            sheet_name=config.sheet,
            engine="openpyxl",
        )
    except Exception as exc:
        raise AnalysisError(
            f"엑셀 데이터 읽기에 실패했습니다: {exc}"
        ) from exc

    if raw.empty:
        raise AnalysisError(
            "선택한 시트에 분석할 데이터가 없습니다."
        )

    raw.columns = [
        str(column).strip()
        for column in raw.columns
    ]

    missing_columns = [
        column
        for column in config.columns
        if column not in raw.columns
    ]

    if missing_columns:
        raise AnalysisError(
            "선택한 조건 열을 찾을 수 없습니다: "
            + ", ".join(missing_columns)
        )

    selected = [
        column
        for column in config.columns
        if column not in config.excluded
    ]

    if not selected:
        raise AnalysisError(
            "분석할 조건 열이 없습니다."
        )

    audit_rows: list[dict[str, Any]] = []
    invalid_rows: list[dict[str, Any]] = []
    exclusions: list[str] = []
    groups: dict[str, np.ndarray] = {}
    cleaned_columns: dict[str, pd.Series] = {}
    long_rows: list[dict[str, Any]] = []

    for condition in selected:
        original = raw[condition]

        blank_mask = (
            original.isna()
            | original.map(
                lambda value: (
                    isinstance(value, str)
                    and not value.strip()
                )
            )
        )

        converted = pd.to_numeric(
            original.where(~blank_mask),
            errors="coerce",
        )

        nonnumeric_mask = (
            ~blank_mask
            & converted.isna()
        )
        infinite_mask = (
            converted.notna()
            & ~np.isfinite(converted)
        )
        valid_mask = (
            converted.notna()
            & np.isfinite(converted)
        )

        values = converted.loc[
            valid_mask
        ].astype(float)

        for row_index in raw.index[
            nonnumeric_mask | infinite_mask
        ]:
            invalid_rows.append(
                {
                    "조건": condition,
                    "원본 Excel 행": int(row_index) + 2,
                    "원본 값": str(
                        original.loc[row_index]
                    ),
                    "제외 이유": (
                        "무한대"
                        if infinite_mask.loc[row_index]
                        else "비수치"
                    ),
                }
            )

        audit_rows.append(
            {
                "조건": condition,
                "원본 행 수": len(original),
                "유효 숫자 수": len(values),
                "결측/공백 수": int(blank_mask.sum()),
                "비수치 수": int(nonnumeric_mask.sum()),
                "무한대 수": int(infinite_mask.sum()),
                "총 제외 수": int((~valid_mask).sum()),
                "최솟값": (
                    float(values.min())
                    if len(values)
                    else np.nan
                ),
                "최댓값": (
                    float(values.max())
                    if len(values)
                    else np.nan
                ),
                "분산 0 여부": bool(
                    len(values) >= 2
                    and np.var(values, ddof=1) == 0
                ),
            }
        )

        if len(values) < 2:
            exclusions.append(
                f"'{condition}': 유효 숫자 데이터가 "
                f"{len(values)}개로 2개 미만"
            )
            continue

        groups[condition] = values.to_numpy(
            dtype=float
        )
        cleaned_columns[condition] = (
            values.reset_index(drop=True)
        )

        for original_index, value in values.items():
            long_rows.append(
                {
                    "조건": condition,
                    "값": float(value),
                    "원본 Excel 행": int(original_index) + 2,
                }
            )

    if len(groups) < 2:
        raise AnalysisError(
            "유효한 숫자 데이터가 2개 이상인 조건이 "
            "2개 미만이므로 분석할 수 없습니다."
        )

    all_values = np.concatenate(
        list(groups.values())
    )

    if np.ptp(all_values) == 0:
        raise AnalysisError(
            "모든 조건의 유효값이 동일하여 분산분석을 수행할 수 없습니다."
        )

    long_data = pd.DataFrame(
        long_rows
    ).reset_index(drop=True)

    residual_df = len(long_data) - len(groups)

    if residual_df < 1:
        raise AnalysisError(
            "잔차 자유도가 부족하여 One-way ANOVA를 수행할 수 없습니다."
        )

    return DataResult(
        wide=pd.DataFrame(cleaned_columns),
        long=long_data,
        groups=groups,
        audit=pd.DataFrame(audit_rows),
        exclusions=exclusions,
        invalid_cells=pd.DataFrame(invalid_rows),
        original_rows=len(raw),
        original_columns=len(raw.columns),
    )


def convert_wide_to_long(
    data: DataResult,
) -> pd.DataFrame:
    """검증된 long-format 데이터의 복사본을 반환한다."""
    return data.long.copy()


# ============================================================
# 1/4 끝
# 다음 2/4 코드를 이 줄 바로 아래에 이어 붙인다.
# ============================================================
# ============================================================
# 기술통계와 Bootstrap
# ============================================================

def bootstrap_interval(
    values: np.ndarray,
    statistic: Callable[[np.ndarray], float],
    iterations: int,
    seed: int,
) -> tuple[float, float]:
    """고정 난수 시드의 percentile Bootstrap 95% 신뢰구간을 계산한다."""
    rng = np.random.default_rng(seed)
    estimates = np.empty(iterations, dtype=float)
    sample_size = len(values)

    for index in range(iterations):
        sample = rng.choice(
            values,
            size=sample_size,
            replace=True,
        )
        estimates[index] = float(statistic(sample))

    lower, upper = np.percentile(
        estimates,
        [2.5, 97.5],
    )
    return float(lower), float(upper)


def calculate_descriptive_statistics(
    data: DataResult,
    config: Config,
) -> pd.DataFrame:
    """조건별 기술통계와 선택적 Bootstrap 신뢰구간을 계산한다."""
    rows: list[dict[str, Any]] = []

    for position, (condition, values) in enumerate(
        data.groups.items()
    ):
        sample_size = len(values)
        mean = float(np.mean(values))
        standard_deviation = float(
            np.std(values, ddof=1)
        )
        variance = standard_deviation ** 2
        standard_error = (
            standard_deviation
            / math.sqrt(sample_size)
        )

        critical = float(
            stats.t.ppf(
                1 - config.alpha / 2,
                sample_size - 1,
            )
        )

        first_quartile, third_quartile = np.percentile(
            values,
            [25, 75],
        )

        row: dict[str, Any] = {
            "조건": condition,
            "표본 수": sample_size,
            "평균": mean,
            "표준편차": standard_deviation,
            "분산": variance,
            "표준오차": standard_error,
            "변동계수(%)": (
                abs(standard_deviation / mean) * 100
                if abs(mean) > 1e-12
                else np.nan
            ),
            "중앙값": float(np.median(values)),
            "최솟값": float(np.min(values)),
            "최댓값": float(np.max(values)),
            "범위": float(np.ptp(values)),
            "25% 분위수": float(first_quartile),
            "75% 분위수": float(third_quartile),
            "사분위범위": float(
                third_quartile - first_quartile
            ),
            "평균 95% CI 하한": (
                mean - critical * standard_error
            ),
            "평균 95% CI 상한": (
                mean + critical * standard_error
            ),
        }

        if config.bootstrap:
            if config.criterion == "median":
                statistic_function = np.median
            elif (
                config.optimization == "target"
                and config.criterion == "target_deviation"
            ):
                target = float(config.target)

                def statistic_function(
                    sample: np.ndarray,
                    target_value: float = target,
                ) -> float:
                    return abs(
                        float(np.mean(sample)) - target_value
                    )
            else:
                statistic_function = np.mean

            bootstrap_lower, bootstrap_upper = (
                bootstrap_interval(
                    values=values,
                    statistic=statistic_function,
                    iterations=BOOTSTRAP_ITERATIONS,
                    seed=RANDOM_SEED + position,
                )
            )
            row["Bootstrap 95% CI 하한"] = (
                bootstrap_lower
            )
            row["Bootstrap 95% CI 상한"] = (
                bootstrap_upper
            )

        rows.append(row)

    return pd.DataFrame(rows)


# ============================================================
# 일반 One-way ANOVA와 효과크기
# ============================================================

def run_one_way_anova(
    data: DataResult,
) -> tuple[Any, pd.DataFrame, pd.DataFrame]:
    """
    OLS 기반 독립표본 One-way ANOVA를 수행한다.

    Eta squared:
        SS_between / SS_total

    Omega squared:
        (SS_between - df_between * MS_within) /
        (SS_total + MS_within)

    Epsilon squared:
        1 - (df_within * MS_within) / SS_total
    """
    model_data = data.long.rename(
        columns={
            "값": "response_value",
            "조건": "condition_name",
        }
    )

    try:
        model = smf.ols(
            "response_value ~ C(condition_name)",
            data=model_data,
        ).fit()

        raw_table = anova_lm(
            model,
            typ=2,
        )

    except Exception as exc:
        raise AnalysisError(
            f"일반 One-way ANOVA 계산에 실패했습니다: {exc}"
        ) from exc

    condition_row = "C(condition_name)"

    between_ss = float(
        raw_table.loc[condition_row, "sum_sq"]
    )
    within_ss = float(
        raw_table.loc["Residual", "sum_sq"]
    )
    between_df = float(
        raw_table.loc[condition_row, "df"]
    )
    within_df = float(
        raw_table.loc["Residual", "df"]
    )
    f_statistic = float(
        raw_table.loc[condition_row, "F"]
    )
    p_value = float(
        raw_table.loc[condition_row, "PR(>F)"]
    )

    if within_df < 1:
        raise AnalysisError(
            "잔차 자유도가 부족하여 ANOVA를 수행할 수 없습니다."
        )

    between_ms = between_ss / between_df
    within_ms = within_ss / within_df
    total_ss = between_ss + within_ss
    total_df = between_df + within_df

    anova_table = pd.DataFrame(
        [
            {
                "변동 요인": "조건 간",
                "제곱합": between_ss,
                "자유도": between_df,
                "평균제곱": between_ms,
                "F 통계량": f_statistic,
                "p값": p_value,
                "유의성": significance_mark(p_value),
            },
            {
                "변동 요인": "조건 내(오차)",
                "제곱합": within_ss,
                "자유도": within_df,
                "평균제곱": within_ms,
                "F 통계량": np.nan,
                "p값": np.nan,
                "유의성": "",
            },
            {
                "변동 요인": "전체",
                "제곱합": total_ss,
                "자유도": total_df,
                "평균제곱": np.nan,
                "F 통계량": np.nan,
                "p값": np.nan,
                "유의성": "",
            },
        ]
    )

    eta_squared = (
        between_ss / total_ss
        if total_ss > 0
        else np.nan
    )

    omega_squared = (
        (between_ss - between_df * within_ms)
        / (total_ss + within_ms)
        if total_ss + within_ms > 0
        else np.nan
    )

    epsilon_squared = (
        1 - (within_df * within_ms) / total_ss
        if total_ss > 0
        else np.nan
    )

    effect_sizes = pd.DataFrame(
        [
            {
                "효과크기": "Eta squared",
                "값": eta_squared,
                "계산식": "SS_between / SS_total",
            },
            {
                "효과크기": "Omega squared",
                "값": omega_squared,
                "계산식": (
                    "(SS_between - df_between × MS_within) / "
                    "(SS_total + MS_within)"
                ),
            },
            {
                "효과크기": "Epsilon squared",
                "값": epsilon_squared,
                "계산식": (
                    "1 - (df_within × MS_within) / SS_total"
                ),
            },
        ]
    )

    return model, anova_table, effect_sizes


# ============================================================
# 정규성 및 등분산성 검정
# ============================================================

def test_normality(
    data: DataResult,
    model: Any,
    alpha: float,
) -> tuple[pd.DataFrame, float]:
    """조건별 및 ANOVA 잔차의 Shapiro–Wilk 검정을 수행한다."""
    rows: list[dict[str, Any]] = []

    for condition, values in data.groups.items():
        if len(values) < 3 or np.ptp(values) == 0:
            rows.append(
                {
                    "대상": condition,
                    "표본 수": len(values),
                    "Shapiro W": np.nan,
                    "p값": np.nan,
                    "판정": "계산 불가",
                    "비고": "표본 수 또는 값의 변동 부족",
                }
            )
            continue

        sample = values
        note = ""

        if len(sample) > 5000:
            rng = np.random.default_rng(RANDOM_SEED)
            sample = rng.choice(
                sample,
                size=5000,
                replace=False,
            )
            note = "고정 시드로 5,000개 표본 추출"

        try:
            statistic, p_value = stats.shapiro(sample)

            rows.append(
                {
                    "대상": condition,
                    "표본 수": len(values),
                    "Shapiro W": float(statistic),
                    "p값": float(p_value),
                    "판정": (
                        "정규성 위반 가능"
                        if p_value < alpha
                        else "정규성 위반 증거 없음"
                    ),
                    "비고": note,
                }
            )

        except Exception as exc:
            rows.append(
                {
                    "대상": condition,
                    "표본 수": len(values),
                    "Shapiro W": np.nan,
                    "p값": np.nan,
                    "판정": "계산 실패",
                    "비고": str(exc),
                }
            )

    residuals = np.asarray(
        model.resid,
        dtype=float,
    )
    residual_sample = residuals
    residual_note = ""

    if len(residual_sample) > 5000:
        rng = np.random.default_rng(
            RANDOM_SEED + 1
        )
        residual_sample = rng.choice(
            residual_sample,
            size=5000,
            replace=False,
        )
        residual_note = "고정 시드로 5,000개 표본 추출"

    if (
        len(residual_sample) >= 3
        and np.ptp(residual_sample) > 0
    ):
        try:
            residual_statistic, residual_p = (
                stats.shapiro(residual_sample)
            )
        except Exception:
            residual_statistic = np.nan
            residual_p = np.nan
    else:
        residual_statistic = np.nan
        residual_p = np.nan

    rows.append(
        {
            "대상": "ANOVA 잔차",
            "표본 수": len(residuals),
            "Shapiro W": residual_statistic,
            "p값": residual_p,
            "판정": (
                "정규성 위반 가능"
                if np.isfinite(residual_p)
                and residual_p < alpha
                else "정규성 위반 증거 없음"
                if np.isfinite(residual_p)
                else "계산 불가"
            ),
            "비고": residual_note,
        }
    )

    return pd.DataFrame(rows), float(residual_p)


def test_homogeneity(
    data: DataResult,
    alpha: float,
) -> tuple[pd.DataFrame, float]:
    """Levene, Brown–Forsythe 및 Bartlett 검정을 수행한다."""
    groups = list(data.groups.values())

    try:
        levene_result = stats.levene(
            *groups,
            center="mean",
        )
    except Exception as exc:
        raise AnalysisError(
            f"Levene 검정에 실패했습니다: {exc}"
        ) from exc

    try:
        brown_result = stats.levene(
            *groups,
            center="median",
        )
    except Exception as exc:
        raise AnalysisError(
            f"Brown–Forsythe 검정에 실패했습니다: {exc}"
        ) from exc

    if all(
        len(group) >= 2
        and np.var(group, ddof=1) > 0
        for group in groups
    ):
        try:
            bartlett_result = stats.bartlett(
                *groups
            )
            bartlett_statistic = float(
                bartlett_result.statistic
            )
            bartlett_p = float(
                bartlett_result.pvalue
            )
        except Exception:
            bartlett_statistic = np.nan
            bartlett_p = np.nan
    else:
        bartlett_statistic = np.nan
        bartlett_p = np.nan

    table = pd.DataFrame(
        [
            {
                "검정": "Levene(평균 중심)",
                "통계량": float(levene_result.statistic),
                "p값": float(levene_result.pvalue),
                "판정": (
                    "등분산성 위반 가능"
                    if levene_result.pvalue < alpha
                    else "등분산성 위반 증거 없음"
                ),
            },
            {
                "검정": "Brown–Forsythe(중앙값 중심)",
                "통계량": float(brown_result.statistic),
                "p값": float(brown_result.pvalue),
                "판정": (
                    "등분산성 위반 가능"
                    if brown_result.pvalue < alpha
                    else "등분산성 위반 증거 없음"
                ),
            },
            {
                "검정": "Bartlett(참고)",
                "통계량": bartlett_statistic,
                "p값": bartlett_p,
                "판정": (
                    "등분산성 위반 가능"
                    if np.isfinite(bartlett_p)
                    and bartlett_p < alpha
                    else "등분산성 위반 증거 없음"
                    if np.isfinite(bartlett_p)
                    else "계산 불가"
                ),
            },
        ]
    )

    return table, float(brown_result.pvalue)


# ============================================================
# Welch ANOVA 및 Kruskal–Wallis
# ============================================================

def run_welch_anova(
    data: DataResult,
) -> pd.DataFrame:
    """등분산을 가정하지 않는 Welch ANOVA를 수행한다."""
    try:
        result = anova_oneway(
            list(data.groups.values()),
            use_var="unequal",
            welch_correction=True,
        )

        return pd.DataFrame(
            [
                {
                    "검정": "Welch ANOVA",
                    "통계량": float(result.statistic),
                    "자유도 1": float(result.df_num),
                    "자유도 2": float(result.df_denom),
                    "p값": float(result.pvalue),
                    "유의성": significance_mark(
                        result.pvalue
                    ),
                }
            ]
        )

    except Exception as exc:
        logging.exception("Welch ANOVA 실패")
        return pd.DataFrame(
            [
                {
                    "검정": "Welch ANOVA",
                    "통계량": np.nan,
                    "자유도 1": np.nan,
                    "자유도 2": np.nan,
                    "p값": np.nan,
                    "유의성": "",
                    "오류": str(exc),
                }
            ]
        )


def run_kruskal_wallis(
    data: DataResult,
    enabled: bool,
) -> pd.DataFrame:
    """Kruskal–Wallis 비모수 참고 분석을 수행한다."""
    if not enabled:
        return pd.DataFrame()

    try:
        result = stats.kruskal(
            *data.groups.values()
        )

        return pd.DataFrame(
            [
                {
                    "검정": "Kruskal–Wallis",
                    "통계량": float(result.statistic),
                    "자유도": len(data.groups) - 1,
                    "p값": float(result.pvalue),
                    "유의성": significance_mark(
                        result.pvalue
                    ),
                }
            ]
        )

    except Exception as exc:
        logging.exception(
            "Kruskal–Wallis 검정 실패"
        )
        return pd.DataFrame(
            [
                {
                    "검정": "Kruskal–Wallis",
                    "통계량": np.nan,
                    "자유도": np.nan,
                    "p값": np.nan,
                    "유의성": "",
                    "오류": str(exc),
                }
            ]
        )


# ============================================================
# 쌍별 효과크기
# ============================================================

def calculate_pairwise_effect_sizes(
    first: np.ndarray,
    second: np.ndarray,
) -> tuple[float, float]:
    """
    조건 2 - 조건 1 방향의 Cohen's d와 Hedges' g를 계산한다.

    Cohen's d는 두 집단의 합동 표준편차를 사용한다.
    Hedges' g는 소표본 편향 보정을 적용한다.
    """
    first_n = len(first)
    second_n = len(second)
    degrees = first_n + second_n - 2

    if degrees <= 0:
        return np.nan, np.nan

    pooled_variance = (
        (first_n - 1)
        * np.var(first, ddof=1)
        + (second_n - 1)
        * np.var(second, ddof=1)
    ) / degrees

    if pooled_variance <= 0:
        return np.nan, np.nan

    cohen_d = (
        np.mean(second) - np.mean(first)
    ) / math.sqrt(pooled_variance)

    correction = (
        1 - 3 / (4 * degrees - 1)
        if degrees > 1
        else np.nan
    )
    hedges_g = cohen_d * correction

    return float(cohen_d), float(hedges_g)


# ============================================================
# Tukey HSD 및 Games–Howell
# ============================================================

def run_tukey_hsd(
    data: DataResult,
    alpha: float,
) -> pd.DataFrame:
    """Tukey HSD 사후검정을 수행한다."""
    try:
        result = pairwise_tukeyhsd(
            endog=data.long["값"].to_numpy(
                dtype=float
            ),
            groups=data.long["조건"].astype(
                str
            ).to_numpy(),
            alpha=alpha,
        )

        header = list(
            result._results_table.data[0]
        )
        body = result._results_table.data[1:]
        raw = pd.DataFrame(
            body,
            columns=header,
        )

        rows: list[dict[str, Any]] = []

        for _, record in raw.iterrows():
            first_name = str(record["group1"])
            second_name = str(record["group2"])

            first = data.groups[first_name]
            second = data.groups[second_name]

            cohen_d, hedges_g = (
                calculate_pairwise_effect_sizes(
                    first,
                    second,
                )
            )

            mean_difference = float(
                record["meandiff"]
            )

            rows.append(
                {
                    "검정": "Tukey HSD",
                    "조건 1": first_name,
                    "조건 2": second_name,
                    "조건 1 평균": float(
                        np.mean(first)
                    ),
                    "조건 2 평균": float(
                        np.mean(second)
                    ),
                    "평균 차이(조건2-조건1)": (
                        mean_difference
                    ),
                    "표준오차": np.nan,
                    "신뢰구간 하한": float(
                        record["lower"]
                    ),
                    "신뢰구간 상한": float(
                        record["upper"]
                    ),
                    "검정통계량": np.nan,
                    "원래 p값": np.nan,
                    "보정 p값": float(
                        record["p-adj"]
                    ),
                    "유의 여부": bool(
                        record["reject"]
                    ),
                    "Cohen's d": cohen_d,
                    "Hedges' g": hedges_g,
                    "효과 방향": (
                        f"{second_name} 높음"
                        if mean_difference > 0
                        else f"{first_name} 높음"
                    ),
                }
            )

        return pd.DataFrame(rows)

    except Exception as exc:
        raise AnalysisError(
            f"Tukey HSD 계산에 실패했습니다: {exc}"
        ) from exc


def run_games_howell(
    data: DataResult,
    alpha: float,
) -> pd.DataFrame:
    """
    Games–Howell 사후검정을 수행한다.

    q = |mean2 - mean1| /
        sqrt(0.5 × (s1²/n1 + s2²/n2))

    자유도는 Welch–Satterthwaite 근사를 사용한다.
    """
    group_count = len(data.groups)
    rows: list[dict[str, Any]] = []

    for first_name, second_name in itertools.combinations(
        data.groups.keys(),
        2,
    ):
        first = data.groups[first_name]
        second = data.groups[second_name]

        first_n = len(first)
        second_n = len(second)
        first_variance = np.var(
            first,
            ddof=1,
        )
        second_variance = np.var(
            second,
            ddof=1,
        )

        first_component = (
            first_variance / first_n
        )
        second_component = (
            second_variance / second_n
        )
        variance_sum = (
            first_component + second_component
        )

        df_denominator = (
            first_component ** 2
            / (first_n - 1)
            + second_component ** 2
            / (second_n - 1)
        )

        if variance_sum <= 0 or df_denominator <= 0:
            continue

        degrees = (
            variance_sum ** 2
            / df_denominator
        )

        first_mean = float(np.mean(first))
        second_mean = float(np.mean(second))
        mean_difference = (
            second_mean - first_mean
        )

        standard_error = math.sqrt(
            variance_sum
        )
        range_standard_error = math.sqrt(
            variance_sum / 2
        )

        q_statistic = (
            abs(mean_difference)
            / range_standard_error
        )

        adjusted_p = float(
            studentized_range.sf(
                q_statistic,
                group_count,
                degrees,
            )
        )

        q_critical = float(
            studentized_range.ppf(
                1 - alpha,
                group_count,
                degrees,
            )
        )
        margin = (
            q_critical
            * range_standard_error
        )

        cohen_d, hedges_g = (
            calculate_pairwise_effect_sizes(
                first,
                second,
            )
        )

        rows.append(
            {
                "검정": "Games–Howell",
                "조건 1": first_name,
                "조건 2": second_name,
                "조건 1 평균": first_mean,
                "조건 2 평균": second_mean,
                "평균 차이(조건2-조건1)": (
                    mean_difference
                ),
                "표준오차": standard_error,
                "자유도": degrees,
                "신뢰구간 하한": (
                    mean_difference - margin
                ),
                "신뢰구간 상한": (
                    mean_difference + margin
                ),
                "검정통계량": q_statistic,
                "원래 p값": np.nan,
                "보정 p값": adjusted_p,
                "유의 여부": (
                    adjusted_p < alpha
                ),
                "Cohen's d": cohen_d,
                "Hedges' g": hedges_g,
                "효과 방향": (
                    f"{second_name} 높음"
                    if mean_difference > 0
                    else f"{first_name} 높음"
                ),
            }
        )

    return pd.DataFrame(rows)


def run_posthoc_tests(
    data: DataResult,
    config: Config,
    anova_p: float,
    welch_p: float,
    brown_p: float,
) -> pd.DataFrame:
    """전체 검정이 유의한 경우 적절한 사후검정을 실행한다."""
    if not config.posthoc:
        return pd.DataFrame()

    heteroscedastic = (
        np.isfinite(brown_p)
        and brown_p < config.alpha
    )

    primary_p = (
        welch_p
        if heteroscedastic
        and np.isfinite(welch_p)
        else anova_p
    )

    if (
        not np.isfinite(primary_p)
        or primary_p >= config.alpha
    ):
        return pd.DataFrame()

    try:
        if heteroscedastic:
            return run_games_howell(
                data,
                config.alpha,
            )

        return run_tukey_hsd(
            data,
            config.alpha,
        )

    except Exception as exc:
        logging.exception("사후검정 실패")
        raise AnalysisError(
            f"사후검정에 실패했습니다: {exc}"
        ) from exc


# ============================================================
# 비모수 쌍별 비교
# ============================================================

def run_nonparametric_posthoc(
    data: DataResult,
    config: Config,
    kruskal_table: pd.DataFrame,
) -> pd.DataFrame:
    """
    Kruskal–Wallis 검정이 유의한 경우 쌍별 Mann–Whitney U 검정과
    다중검정 보정을 수행한다.
    """
    if (
        not config.nonparametric
        or kruskal_table.empty
        or "p값" not in kruskal_table.columns
    ):
        return pd.DataFrame()

    kruskal_p = finite_float(
        kruskal_table.iloc[0]["p값"]
    )

    if (
        not np.isfinite(kruskal_p)
        or kruskal_p >= config.alpha
    ):
        return pd.DataFrame()

    rows: list[dict[str, Any]] = []

    for first_name, second_name in itertools.combinations(
        data.groups.keys(),
        2,
    ):
        first = data.groups[first_name]
        second = data.groups[second_name]

        try:
            result = stats.mannwhitneyu(
                first,
                second,
                alternative="two-sided",
                method="auto",
            )

            rows.append(
                {
                    "조건 1": first_name,
                    "조건 2": second_name,
                    "조건 1 중앙값": float(
                        np.median(first)
                    ),
                    "조건 2 중앙값": float(
                        np.median(second)
                    ),
                    "U 통계량": float(
                        result.statistic
                    ),
                    "원래 p값": float(
                        result.pvalue
                    ),
                }
            )

        except Exception as exc:
            logging.warning(
                "Mann–Whitney 검정 실패(%s, %s): %s",
                first_name,
                second_name,
                exc,
            )

    table = pd.DataFrame(rows)

    if table.empty:
        return table

    reject, adjusted_p, _, _ = multipletests(
        table["원래 p값"].to_numpy(),
        alpha=config.alpha,
        method=config.correction,
    )

    table["보정 방식"] = correction_name(
        config.correction
    )
    table["보정 p값"] = adjusted_p
    table["유의 여부"] = reject

    return table


# ============================================================
# 이상치 및 영향점
# ============================================================

def detect_outliers(
    data: DataResult,
    model: Any,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """IQR·Z점수 이상치 및 OLS 영향점 진단표를 생성한다."""
    outlier_rows: list[dict[str, Any]] = []

    for condition, values in data.groups.items():
        first_quartile, third_quartile = (
            np.percentile(values, [25, 75])
        )
        iqr = (
            third_quartile - first_quartile
        )
        lower_fence = (
            first_quartile - 1.5 * iqr
        )
        upper_fence = (
            third_quartile + 1.5 * iqr
        )

        mean = float(np.mean(values))
        standard_deviation = float(
            np.std(values, ddof=1)
        )

        condition_rows = data.long.loc[
            data.long["조건"] == condition
        ].reset_index(drop=True)

        for position, value in enumerate(values):
            excel_row = int(
                condition_rows.iloc[position][
                    "원본 Excel 행"
                ]
            )

            iqr_flag = bool(
                value < lower_fence
                or value > upper_fence
            )
            z_score = (
                (value - mean) / standard_deviation
                if standard_deviation > 0
                else np.nan
            )
            z_flag = bool(
                np.isfinite(z_score)
                and abs(z_score) > 3
            )

            if iqr_flag or z_flag:
                outlier_rows.append(
                    {
                        "조건": condition,
                        "원본 Excel 행": excel_row,
                        "값": float(value),
                        "Z 점수": z_score,
                        "IQR 이상치": iqr_flag,
                        "|Z| > 3": z_flag,
                    }
                )

    try:
        influence = model.get_influence()
        summary = influence.summary_frame()

        sample_size = int(model.nobs)
        parameter_count = int(
            model.df_model + 1
        )

        influence_table = data.long.copy()
        influence_table["적합값"] = np.asarray(
            model.fittedvalues,
            dtype=float,
        )
        influence_table["표준화 잔차"] = summary[
            "standard_resid"
        ].to_numpy(dtype=float)
        influence_table[
            "외적 스튜던트화 잔차"
        ] = summary[
            "student_resid"
        ].to_numpy(dtype=float)
        influence_table["Leverage"] = summary[
            "hat_diag"
        ].to_numpy(dtype=float)
        influence_table["Cook's distance"] = summary[
            "cooks_d"
        ].to_numpy(dtype=float)

        influence_table[
            "|스튜던트화 잔차| > 2"
        ] = (
            influence_table[
                "외적 스튜던트화 잔차"
            ].abs() > 2
        )
        influence_table[
            "Leverage > 2p/n"
        ] = (
            influence_table["Leverage"]
            > 2 * parameter_count / sample_size
        )
        influence_table[
            "Cook > 4/n"
        ] = (
            influence_table["Cook's distance"]
            > 4 / sample_size
        )

        influence_table["검토 필요"] = (
            influence_table[
                "|스튜던트화 잔차| > 2"
            ]
            | influence_table[
                "Leverage > 2p/n"
            ]
            | influence_table[
                "Cook > 4/n"
            ]
        )

    except Exception as exc:
        raise AnalysisError(
            f"영향점 진단에 실패했습니다: {exc}"
        ) from exc

    return (
        pd.DataFrame(outlier_rows),
        influence_table,
    )


# ============================================================
# Desirability와 최적조건
# ============================================================

def calculate_desirability(
    value: float,
    config: Config,
    lower: float,
    upper: float,
) -> float:
    """망대·망소·망목 desirability 점수를 계산한다."""
    if upper <= lower:
        return np.nan

    weight = config.weight

    if config.optimization == "maximize":
        if value <= lower:
            return 0.0
        if value >= upper:
            return 1.0

        return float(
            (
                (value - lower)
                / (upper - lower)
            ) ** weight
        )

    if config.optimization == "minimize":
        if value <= lower:
            return 1.0
        if value >= upper:
            return 0.0

        return float(
            (
                (upper - value)
                / (upper - lower)
            ) ** weight
        )

    target = float(config.target)

    if not lower < target < upper:
        return np.nan

    if value <= lower or value >= upper:
        return 0.0
    if value == target:
        return 1.0
    if value < target:
        return float(
            (
                (value - lower)
                / (target - lower)
            ) ** weight
        )

    return float(
        (
            (upper - value)
            / (upper - target)
        ) ** weight
    )


def select_numerical_optimum(
    descriptive: pd.DataFrame,
    data: DataResult,
    config: Config,
) -> tuple[pd.DataFrame, str, bool]:
    """설정된 기준에 따라 수치상 최적조건과 순위표를 생성한다."""
    ranking = descriptive[
        [
            "조건",
            "표본 수",
            "평균",
            "표준편차",
            "변동계수(%)",
            "중앙값",
        ]
    ].copy()

    global_minimum = float(
        min(
            np.min(values)
            for values in data.groups.values()
        )
    )
    global_maximum = float(
        max(
            np.max(values)
            for values in data.groups.values()
        )
    )

    lower = (
        config.lower
        if config.lower is not None
        else global_minimum
    )
    upper = (
        config.upper
        if config.upper is not None
        else global_maximum
    )
    auto_bounds = bool(
        config.lower is None
        or config.upper is None
    )

    if lower >= upper:
        span = max(
            abs(global_maximum - global_minimum),
            1.0,
        )
        lower = global_minimum - span * 0.01
        upper = global_maximum + span * 0.01
        auto_bounds = True

    if config.optimization == "target":
        target = float(config.target)

        if not lower < target < upper:
            span = max(
                abs(target - global_minimum),
                abs(global_maximum - target),
                1e-9,
            )

            if config.lower is None:
                lower = target - span
            if config.upper is None:
                upper = target + span

        ranking["목표값"] = target
        ranking["평균-목표값"] = (
            ranking["평균"] - target
        )
        ranking["목표 절대오차"] = (
            ranking["평균-목표값"].abs()
        )
        ranking["목표 상대오차율(%)"] = (
            ranking["목표 절대오차"]
            / abs(target)
            * 100
            if abs(target) > 1e-12
            else np.nan
        )
        ranking["목표 RMSE"] = ranking[
            "조건"
        ].map(
            lambda condition: math.sqrt(
                np.mean(
                    (
                        data.groups[condition]
                        - target
                    ) ** 2
                )
            )
        )
    else:
        ranking["목표값"] = np.nan
        ranking["평균-목표값"] = np.nan
        ranking["목표 절대오차"] = np.nan
        ranking["목표 상대오차율(%)"] = np.nan
        ranking["목표 RMSE"] = np.nan

    desirability_base = (
        ranking["중앙값"]
        if config.criterion == "median"
        else ranking["평균"]
    )

    ranking["Desirability"] = [
        calculate_desirability(
            float(value),
            config,
            float(lower),
            float(upper),
        )
        for value in desirability_base
    ]

    if config.criterion == "desirability":
        ranking["최적화 점수"] = (
            ranking["Desirability"]
        )
        ranking = ranking.sort_values(
            "최적화 점수",
            ascending=False,
        )

    elif (
        config.optimization == "target"
        or config.criterion == "target_deviation"
    ):
        if config.target is None:
            raise AnalysisError(
                "목표편차 기준에는 목표값이 필요합니다."
            )

        ranking["최적화 점수"] = (
            -ranking["목표 절대오차"]
        )
        ranking = ranking.sort_values(
            "목표 절대오차",
            ascending=True,
        )

    elif config.criterion == "median":
        ranking["최적화 점수"] = (
            ranking["중앙값"]
        )
        ranking = ranking.sort_values(
            "중앙값",
            ascending=(
                config.optimization == "minimize"
            ),
        )

    else:
        ranking["최적화 점수"] = (
            ranking["평균"]
        )
        ranking = ranking.sort_values(
            "평균",
            ascending=(
                config.optimization == "minimize"
            ),
        )

    ranking = ranking.reset_index(drop=True)
    ranking.insert(
        0,
        "순위",
        np.arange(1, len(ranking) + 1),
    )

    numerical_optimum = str(
        ranking.iloc[0]["조건"]
    )

    return (
        ranking,
        numerical_optimum,
        auto_bounds,
    )


def identify_statistical_optimal_set(
    ranking: pd.DataFrame,
    numerical_optimum: str,
    posthoc: pd.DataFrame,
    primary_p: float,
    config: Config,
    auto_bounds: bool,
) -> OptimumResult:
    """
    수치상 최적조건과 유의한 차이가 확인되지 않은 조건들을
    통계적 최적 후보군으로 분류한다.

    비유의는 통계적 동등성의 증명이 아니므로 후보군이라는
    용어를 사용한다.
    """
    candidates = [numerical_optimum]
    not_different: list[str] = []
    significantly_different: list[str] = []

    all_conditions = [
        str(condition)
        for condition in ranking["조건"]
    ]

    if (
        not np.isfinite(primary_p)
        or primary_p >= config.alpha
        or posthoc.empty
    ):
        candidates = all_conditions
        not_different = [
            condition
            for condition in all_conditions
            if condition != numerical_optimum
        ]
    else:
        for condition in all_conditions:
            if condition == numerical_optimum:
                continue

            matching = posthoc.loc[
                (
                    (
                        posthoc["조건 1"]
                        == numerical_optimum
                    )
                    & (
                        posthoc["조건 2"]
                        == condition
                    )
                )
                | (
                    (
                        posthoc["조건 2"]
                        == numerical_optimum
                    )
                    & (
                        posthoc["조건 1"]
                        == condition
                    )
                )
            ]

            if matching.empty:
                candidates.append(condition)
                not_different.append(condition)
                continue

            significant = bool(
                matching.iloc[0]["유의 여부"]
            )

            if significant:
                significantly_different.append(
                    condition
                )
            else:
                candidates.append(condition)
                not_different.append(condition)

    candidate_rows = ranking.loc[
        ranking["조건"].isin(candidates)
    ].copy()

    # 수치상 순위를 가장 우선하고, 동순위 또는 매우 유사한 경우
    # 표준편차가 작고 표본 수가 큰 조건을 보조 기준으로 사용한다.
    candidate_rows["_표준편차"] = (
        candidate_rows["표준편차"]
        .fillna(np.inf)
    )

    candidate_rows = candidate_rows.sort_values(
        by=[
            "순위",
            "_표준편차",
            "표본 수",
        ],
        ascending=[
            True,
            True,
            False,
        ],
    )

    recommended = str(
        candidate_rows.iloc[0]["조건"]
    )

    reason = (
        f"'{numerical_optimum}'이 설정된 최적화 기준에서 "
        "수치상 1위입니다. 이 조건과 사후검정에서 통계적으로 "
        "유의한 차이가 확인되지 않은 조건을 함께 통계적 최적 "
        "후보군으로 분류했습니다."
    )

    output_ranking = ranking.copy()
    output_ranking["수치상 최적"] = (
        output_ranking["조건"]
        == numerical_optimum
    )
    output_ranking[
        "통계적 최적 후보군"
    ] = output_ranking["조건"].isin(
        candidates
    )

    return OptimumResult(
        ranking=output_ranking,
        numerical_optimum=numerical_optimum,
        candidate_set=candidates,
        significantly_different=(
            significantly_different
        ),
        not_significantly_different=(
            not_different
        ),
        recommended=recommended,
        reason=reason,
        auto_bounds=auto_bounds,
    )


# ============================================================
# 2/4 끝
# 다음 3/4 코드를 이 줄 바로 아래에 이어 붙인다.
# ============================================================
# ============================================================
# 한글 폰트와 그래프 공통 기능
# ============================================================

def configure_korean_font() -> str:
    """운영체제에서 사용할 수 있는 한글 폰트를 자동 설정한다."""
    from matplotlib import font_manager

    available_fonts = {
        font.name
        for font in font_manager.fontManager.ttflist
    }

    preferred_fonts = [
        "Malgun Gothic",
        "Apple SD Gothic Neo",
        "Noto Sans KR",
        "Noto Sans CJK KR",
        "NanumGothic",
        "Nanum Gothic",
        "Arial Unicode MS",
    ]

    selected_font = "DejaVu Sans"

    for font_name in preferred_fonts:
        if font_name in available_fonts:
            selected_font = font_name
            break

    matplotlib.rcParams["font.family"] = selected_font
    matplotlib.rcParams["axes.unicode_minus"] = False
    matplotlib.rcParams["figure.dpi"] = 120
    matplotlib.rcParams["savefig.dpi"] = 160

    sns.set_theme(
        style="whitegrid",
        palette="colorblind",
        font=selected_font,
    )

    logging.info(
        "Matplotlib 선택 폰트: %s",
        selected_font,
    )

    return selected_font


def figure_to_base64(
    figure: plt.Figure,
) -> str:
    """Matplotlib figure를 Base64 PNG 문자열로 변환한다."""
    buffer = io.BytesIO()

    try:
        figure.savefig(
            buffer,
            format="png",
            dpi=160,
            bbox_inches="tight",
            facecolor="white",
        )
        buffer.seek(0)

        return base64.b64encode(
            buffer.read()
        ).decode("ascii")

    finally:
        buffer.close()
        plt.close(figure)


def add_plot_safely(
    plots: dict[str, str],
    errors: list[str],
    title: str,
    plot_function: Callable[[], plt.Figure],
) -> None:
    """개별 그래프 오류가 전체 분석을 중단하지 않도록 처리한다."""
    try:
        figure = plot_function()
        plots[title] = figure_to_base64(
            figure
        )

    except Exception as exc:
        logging.exception(
            "그래프 생성 실패: %s",
            title,
        )
        errors.append(
            f"그래프 '{title}' 생성 실패: {exc}"
        )

        try:
            plt.close("all")
        except Exception:
            pass


def wrap_condition_label(
    value: Any,
    width: int = 12,
) -> str:
    """긴 조건명을 그래프에서 줄바꿈한다."""
    text = str(value)

    if len(text) <= width:
        return text

    return "\n".join(
        text[index:index + width]
        for index in range(0, len(text), width)
    )


# ============================================================
# 개별 그래프
# ============================================================

def plot_sample_counts(
    descriptive: pd.DataFrame,
) -> plt.Figure:
    """조건별 유효 표본 수 그래프를 생성한다."""
    order = descriptive.sort_values(
        "표본 수",
        ascending=False,
    )

    figure, axis = plt.subplots(
        figsize=(
            max(8, len(order) * 0.7),
            4.8,
        )
    )

    sns.barplot(
        data=order,
        x="조건",
        y="표본 수",
        hue="조건",
        legend=False,
        ax=axis,
    )

    axis.set_title("조건별 유효 표본 수")
    axis.set_xlabel("조건")
    axis.set_ylabel("표본 수")
    axis.set_xticklabels(
        [
            wrap_condition_label(label.get_text())
            for label in axis.get_xticklabels()
        ],
        rotation=35,
        ha="right",
    )

    figure.tight_layout()
    return figure


def plot_mean_confidence_intervals(
    descriptive: pd.DataFrame,
) -> plt.Figure:
    """조건별 평균 및 t 기반 95% 신뢰구간 그래프를 생성한다."""
    order = descriptive.sort_values(
        "평균",
        ascending=True,
    ).reset_index(drop=True)

    positions = np.arange(len(order))

    lower_error = (
        order["평균"]
        - order["평균 95% CI 하한"]
    )
    upper_error = (
        order["평균 95% CI 상한"]
        - order["평균"]
    )

    figure, axis = plt.subplots(
        figsize=(
            max(8, len(order) * 0.7),
            5.0,
        )
    )

    axis.errorbar(
        positions,
        order["평균"],
        yerr=np.vstack(
            [
                lower_error,
                upper_error,
            ]
        ),
        fmt="o",
        capsize=5,
        markersize=7,
        color="#4472C4",
        ecolor="#555555",
        linewidth=1.5,
    )

    axis.set_xticks(
        positions,
        [
            wrap_condition_label(value)
            for value in order["조건"]
        ],
        rotation=35,
        ha="right",
    )
    axis.set_title(
        "조건별 평균과 95% 신뢰구간"
    )
    axis.set_xlabel("조건")
    axis.set_ylabel("측정값")

    figure.tight_layout()
    return figure


def plot_box(
    data: DataResult,
) -> plt.Figure:
    """조건별 상자그림을 생성한다."""
    figure, axis = plt.subplots(
        figsize=(
            max(8, len(data.groups) * 0.7),
            5.2,
        )
    )

    sns.boxplot(
        data=data.long,
        x="조건",
        y="값",
        hue="조건",
        legend=False,
        palette="colorblind",
        ax=axis,
    )

    axis.set_title("조건별 상자그림")
    axis.set_xlabel("조건")
    axis.set_ylabel("측정값")
    axis.set_xticklabels(
        [
            wrap_condition_label(label.get_text())
            for label in axis.get_xticklabels()
        ],
        rotation=35,
        ha="right",
    )

    figure.tight_layout()
    return figure


def plot_violin(
    data: DataResult,
) -> plt.Figure:
    """조건별 바이올린 플롯을 생성한다."""
    figure, axis = plt.subplots(
        figsize=(
            max(8, len(data.groups) * 0.7),
            5.2,
        )
    )

    sns.violinplot(
        data=data.long,
        x="조건",
        y="값",
        hue="조건",
        legend=False,
        inner="quartile",
        cut=0,
        palette="colorblind",
        ax=axis,
    )

    axis.set_title("조건별 바이올린 플롯")
    axis.set_xlabel("조건")
    axis.set_ylabel("측정값")
    axis.set_xticklabels(
        [
            wrap_condition_label(label.get_text())
            for label in axis.get_xticklabels()
        ],
        rotation=35,
        ha="right",
    )

    figure.tight_layout()
    return figure


def plot_strip(
    data: DataResult,
) -> plt.Figure:
    """조건별 개별 관측값 Strip plot을 생성한다."""
    figure, axis = plt.subplots(
        figsize=(
            max(8, len(data.groups) * 0.7),
            5.2,
        )
    )

    sns.stripplot(
        data=data.long,
        x="조건",
        y="값",
        hue="조건",
        legend=False,
        jitter=0.2,
        alpha=0.65,
        size=4,
        palette="colorblind",
        ax=axis,
    )

    axis.set_title("조건별 개별 관측값")
    axis.set_xlabel("조건")
    axis.set_ylabel("측정값")
    axis.set_xticklabels(
        [
            wrap_condition_label(label.get_text())
            for label in axis.get_xticklabels()
        ],
        rotation=35,
        ha="right",
    )

    figure.tight_layout()
    return figure


def plot_box_and_strip(
    data: DataResult,
) -> plt.Figure:
    """조건별 상자그림과 개별 관측값을 함께 표시한다."""
    figure, axis = plt.subplots(
        figsize=(
            max(8, len(data.groups) * 0.7),
            5.3,
        )
    )

    sns.boxplot(
        data=data.long,
        x="조건",
        y="값",
        color="#B4C7E7",
        showfliers=False,
        ax=axis,
    )

    sns.stripplot(
        data=data.long,
        x="조건",
        y="값",
        color="#333333",
        alpha=0.55,
        jitter=0.18,
        size=3,
        ax=axis,
    )

    axis.set_title(
        "조건별 상자그림 및 개별 관측값"
    )
    axis.set_xlabel("조건")
    axis.set_ylabel("측정값")
    axis.set_xticklabels(
        [
            wrap_condition_label(label.get_text())
            for label in axis.get_xticklabels()
        ],
        rotation=35,
        ha="right",
    )

    figure.tight_layout()
    return figure


def plot_mean_ranking(
    descriptive: pd.DataFrame,
) -> plt.Figure:
    """조건별 평균 순위 그래프를 생성한다."""
    order = descriptive.sort_values(
        "평균",
        ascending=True,
    )

    figure, axis = plt.subplots(
        figsize=(
            8,
            max(4.5, len(order) * 0.45),
        )
    )

    axis.barh(
        [
            wrap_condition_label(value)
            for value in order["조건"]
        ],
        order["평균"],
        color=sns.color_palette(
            "colorblind",
            n_colors=len(order),
        ),
    )

    axis.set_title("조건별 평균 순위")
    axis.set_xlabel("평균")
    axis.set_ylabel("조건")

    figure.tight_layout()
    return figure


def plot_optimization_ranking(
    optimum: OptimumResult,
) -> plt.Figure:
    """조건별 최적화 점수 순위 그래프를 생성한다."""
    order = optimum.ranking.sort_values(
        "최적화 점수",
        ascending=True,
    )

    colors = [
        "#70AD47"
        if condition == optimum.numerical_optimum
        else "#5B9BD5"
        for condition in order["조건"]
    ]

    figure, axis = plt.subplots(
        figsize=(
            8,
            max(4.5, len(order) * 0.45),
        )
    )

    axis.barh(
        [
            wrap_condition_label(value)
            for value in order["조건"]
        ],
        order["최적화 점수"],
        color=colors,
    )

    axis.set_title(
        "조건별 최적화 점수 순위"
    )
    axis.set_xlabel("최적화 점수")
    axis.set_ylabel("조건")

    figure.tight_layout()
    return figure


def plot_overall_histogram(
    data: DataResult,
) -> plt.Figure:
    """전체 조건의 분포를 겹쳐 표시한다."""
    figure, axis = plt.subplots(
        figsize=(8, 5)
    )

    sns.histplot(
        data=data.long,
        x="값",
        hue="조건",
        element="step",
        stat="density",
        common_norm=False,
        kde=False,
        ax=axis,
    )

    axis.set_title(
        "전체 데이터 및 조건별 분포"
    )
    axis.set_xlabel("측정값")
    axis.set_ylabel("밀도")

    figure.tight_layout()
    return figure


def plot_condition_histograms(
    data: DataResult,
) -> plt.Figure:
    """조건별 히스토그램을 하나의 figure에 생성한다."""
    names = list(data.groups.keys())[
        :MAX_FACET_CONDITIONS
    ]

    column_count = min(3, len(names))
    row_count = math.ceil(
        len(names) / column_count
    )

    figure, axes = plt.subplots(
        row_count,
        column_count,
        figsize=(
            column_count * 4.0,
            row_count * 3.2,
        ),
        squeeze=False,
    )

    flattened_axes = axes.ravel()

    for axis, condition in zip(
        flattened_axes,
        names,
    ):
        sns.histplot(
            data.groups[condition],
            kde=True,
            color="#4472C4",
            ax=axis,
        )
        axis.set_title(
            wrap_condition_label(
                condition,
                width=18,
            )
        )
        axis.set_xlabel("측정값")
        axis.set_ylabel("빈도")

    for axis in flattened_axes[len(names):]:
        axis.axis("off")

    figure.suptitle(
        "조건별 히스토그램",
        y=1.01,
    )
    figure.tight_layout()
    return figure


def plot_condition_qq(
    data: DataResult,
) -> plt.Figure:
    """조건별 정규 Q-Q plot을 하나의 figure에 생성한다."""
    names = list(data.groups.keys())[
        :MAX_FACET_CONDITIONS
    ]

    column_count = min(3, len(names))
    row_count = math.ceil(
        len(names) / column_count
    )

    figure, axes = plt.subplots(
        row_count,
        column_count,
        figsize=(
            column_count * 4.0,
            row_count * 3.4,
        ),
        squeeze=False,
    )

    flattened_axes = axes.ravel()

    for axis, condition in zip(
        flattened_axes,
        names,
    ):
        stats.probplot(
            data.groups[condition],
            dist="norm",
            plot=axis,
        )
        axis.set_title(
            wrap_condition_label(
                condition,
                width=18,
            )
        )

    for axis in flattened_axes[len(names):]:
        axis.axis("off")

    figure.suptitle(
        "조건별 정규 Q-Q plot",
        y=1.01,
    )
    figure.tight_layout()
    return figure


def plot_residual_qq(
    model: Any,
) -> plt.Figure:
    """ANOVA 잔차 Q-Q plot을 생성한다."""
    residuals = np.asarray(
        model.resid,
        dtype=float,
    )

    figure, axis = plt.subplots(
        figsize=(6.2, 5.2)
    )

    stats.probplot(
        residuals,
        dist="norm",
        plot=axis,
    )

    axis.set_title("ANOVA 잔차 Q-Q plot")
    figure.tight_layout()
    return figure


def plot_residual_histogram(
    model: Any,
) -> plt.Figure:
    """ANOVA 잔차 히스토그램을 생성한다."""
    residuals = np.asarray(
        model.resid,
        dtype=float,
    )

    figure, axis = plt.subplots(
        figsize=(7, 4.8)
    )

    sns.histplot(
        residuals,
        kde=True,
        color="#ED7D31",
        ax=axis,
    )

    axis.axvline(
        0,
        color="#333333",
        linestyle="--",
    )
    axis.set_title("ANOVA 잔차 히스토그램")
    axis.set_xlabel("잔차")
    axis.set_ylabel("빈도")

    figure.tight_layout()
    return figure


def plot_residual_vs_fitted(
    model: Any,
) -> plt.Figure:
    """잔차 대 적합값 그래프를 생성한다."""
    residuals = np.asarray(
        model.resid,
        dtype=float,
    )
    fitted = np.asarray(
        model.fittedvalues,
        dtype=float,
    )

    figure, axis = plt.subplots(
        figsize=(7, 4.8)
    )

    axis.scatter(
        fitted,
        residuals,
        alpha=0.65,
        color="#4472C4",
        edgecolor="white",
        linewidth=0.4,
    )
    axis.axhline(
        0,
        color="#C00000",
        linestyle="--",
    )
    axis.set_title("잔차 대 적합값")
    axis.set_xlabel("적합값")
    axis.set_ylabel("잔차")

    figure.tight_layout()
    return figure


def plot_cooks_distance(
    influence: pd.DataFrame,
) -> plt.Figure:
    """Cook's distance 그래프를 생성한다."""
    values = influence[
        "Cook's distance"
    ].to_numpy(dtype=float)

    sample_size = len(values)
    positions = np.arange(
        1,
        sample_size + 1,
    )

    figure, axis = plt.subplots(
        figsize=(8.5, 4.8)
    )

    markerline, stemlines, baseline = axis.stem(
        positions,
        values,
        basefmt=" ",
    )
    plt.setp(
        markerline,
        markersize=3,
        color="#4472C4",
    )
    plt.setp(
        stemlines,
        linewidth=0.8,
        color="#4472C4",
    )

    axis.axhline(
        4 / sample_size,
        color="#C00000",
        linestyle="--",
        label=f"참고 기준 4/n={4/sample_size:.4g}",
    )

    axis.set_title("Cook's distance")
    axis.set_xlabel("Long-format 관측 순서")
    axis.set_ylabel("Cook's distance")
    axis.legend()

    figure.tight_layout()
    return figure


def optimum_difference_records(
    optimum: OptimumResult,
    posthoc: pd.DataFrame,
) -> pd.DataFrame:
    """
    수치상 최적조건 기준의 평균 차이가 양수가 되도록
    사후검정 결과 방향을 변환한다.
    """
    candidate = optimum.numerical_optimum
    rows: list[dict[str, Any]] = []

    if posthoc.empty:
        return pd.DataFrame()

    comparisons = posthoc.loc[
        (posthoc["조건 1"] == candidate)
        | (posthoc["조건 2"] == candidate)
    ]

    for _, record in comparisons.iterrows():
        first_name = str(record["조건 1"])
        second_name = str(record["조건 2"])
        difference = finite_float(
            record["평균 차이(조건2-조건1)"]
        )
        lower = finite_float(
            record["신뢰구간 하한"]
        )
        upper = finite_float(
            record["신뢰구간 상한"]
        )

        if first_name == candidate:
            other = second_name

            # 원래 값은 other - candidate이므로 부호를 바꾼다.
            candidate_difference = -difference
            candidate_lower = -upper
            candidate_upper = -lower
        else:
            other = first_name

            # 원래 값은 candidate - other이다.
            candidate_difference = difference
            candidate_lower = lower
            candidate_upper = upper

        rows.append(
            {
                "비교조건": other,
                "최적후보 평균 - 비교조건 평균": (
                    candidate_difference
                ),
                "신뢰구간 하한": candidate_lower,
                "신뢰구간 상한": candidate_upper,
                "보정 p값": finite_float(
                    record["보정 p값"]
                ),
                "유의 여부": bool(
                    record["유의 여부"]
                ),
            }
        )

    return pd.DataFrame(rows)


def plot_optimum_differences(
    optimum: OptimumResult,
    posthoc: pd.DataFrame,
) -> plt.Figure:
    """수치상 최적조건과 다른 조건의 평균 차이 그래프를 생성한다."""
    table = optimum_difference_records(
        optimum,
        posthoc,
    )

    figure, axis = plt.subplots(
        figsize=(
            8,
            max(4.2, len(table) * 0.55),
        )
    )

    if table.empty:
        axis.text(
            0.5,
            0.5,
            "전체 검정이 비유의하거나 사후검정 결과가 없어\n"
            "평균 차이 신뢰구간을 표시하지 않았습니다.",
            ha="center",
            va="center",
        )
        axis.axis("off")
        return figure

    positions = np.arange(len(table))
    differences = table[
        "최적후보 평균 - 비교조건 평균"
    ].to_numpy(dtype=float)
    lower = table[
        "신뢰구간 하한"
    ].to_numpy(dtype=float)
    upper = table[
        "신뢰구간 상한"
    ].to_numpy(dtype=float)

    horizontal_error = np.vstack(
        [
            differences - lower,
            upper - differences,
        ]
    )

    axis.errorbar(
        differences,
        positions,
        xerr=horizontal_error,
        fmt="o",
        capsize=5,
        color="#4472C4",
        ecolor="#555555",
    )
    axis.axvline(
        0,
        color="#C00000",
        linestyle="--",
    )
    axis.set_yticks(
        positions,
        [
            wrap_condition_label(value)
            for value in table["비교조건"]
        ],
    )
    axis.set_title(
        f"'{optimum.numerical_optimum}'과 다른 조건의 평균 차이"
    )
    axis.set_xlabel(
        "수치상 최적조건 평균 - 비교조건 평균"
    )
    axis.set_ylabel("비교조건")

    figure.tight_layout()
    return figure


def create_plots(
    data: DataResult,
    descriptive: pd.DataFrame,
    tests: TestResult,
    optimum: OptimumResult,
    errors: list[str],
) -> dict[str, str]:
    """요구된 그래프를 생성하고 Base64 문자열로 반환한다."""
    configure_korean_font()
    plots: dict[str, str] = {}

    plot_jobs: list[
        tuple[
            str,
            Callable[[], plt.Figure],
        ]
    ] = [
        (
            "조건별 표본 수",
            lambda: plot_sample_counts(
                descriptive
            ),
        ),
        (
            "조건별 평균과 95% 신뢰구간",
            lambda: plot_mean_confidence_intervals(
                descriptive
            ),
        ),
        (
            "조건별 상자그림",
            lambda: plot_box(data),
        ),
        (
            "조건별 바이올린 플롯",
            lambda: plot_violin(data),
        ),
        (
            "조건별 개별 데이터 Strip plot",
            lambda: plot_strip(data),
        ),
        (
            "상자그림과 개별 관측값",
            lambda: plot_box_and_strip(data),
        ),
        (
            "조건별 평균 순위",
            lambda: plot_mean_ranking(
                descriptive
            ),
        ),
        (
            "조건별 최적화 점수 순위",
            lambda: plot_optimization_ranking(
                optimum
            ),
        ),
        (
            "수치상 최적후보와 다른 조건의 평균 차이",
            lambda: plot_optimum_differences(
                optimum,
                tests.posthoc,
            ),
        ),
        (
            "전체 데이터 히스토그램",
            lambda: plot_overall_histogram(
                data
            ),
        ),
        (
            "조건별 히스토그램",
            lambda: plot_condition_histograms(
                data
            ),
        ),
        (
            "조건별 Q-Q plot",
            lambda: plot_condition_qq(data),
        ),
        (
            "ANOVA 잔차 Q-Q plot",
            lambda: plot_residual_qq(
                tests.model
            ),
        ),
        (
            "잔차 대 적합값",
            lambda: plot_residual_vs_fitted(
                tests.model
            ),
        ),
        (
            "잔차 히스토그램",
            lambda: plot_residual_histogram(
                tests.model
            ),
        ),
        (
            "Cook's distance",
            lambda: plot_cooks_distance(
                tests.influence
            ),
        ),
    ]

    for title, job in plot_jobs:
        add_plot_safely(
            plots,
            errors,
            title,
            job,
        )

    if len(data.groups) > MAX_FACET_CONDITIONS:
        errors.append(
            f"조건별 히스토그램과 Q-Q plot은 가독성을 위해 "
            f"처음 {MAX_FACET_CONDITIONS}개 조건만 표시했습니다."
        )

    return plots


# ============================================================
# HTML 변환 유틸리티
# ============================================================

def dataframe_to_html(
    frame: Optional[pd.DataFrame],
    max_rows: int = 2000,
) -> str:
    """DataFrame을 가로 스크롤 가능한 HTML 표로 변환한다."""
    if frame is None or frame.empty:
        return (
            '<p class="note">'
            "표시할 결과가 없습니다."
            "</p>"
        )

    display = frame.head(max_rows).copy()

    for column in display.columns:
        if pd.api.types.is_float_dtype(
            display[column]
        ):
            display[column] = display[
                column
            ].map(
                lambda value: (
                    ""
                    if pd.isna(value)
                    else f"{value:,.6g}"
                )
            )

    table_html = display.to_html(
        index=False,
        escape=True,
        classes="data-table",
        border=0,
        na_rep="계산 불가",
    )

    truncation_note = ""

    if len(frame) > max_rows:
        truncation_note = (
            f'<p class="warning">'
            f"전체 {len(frame):,}행 중 "
            f"처음 {max_rows:,}행만 표시했습니다."
            "</p>"
        )

    return (
        '<div class="table-wrapper">'
        f"{table_html}"
        "</div>"
        f"{truncation_note}"
    )


def string_list_to_html(
    values: list[str],
    css_class: str = "",
) -> str:
    """문자열 목록을 HTML 목록으로 변환한다."""
    if not values:
        return (
            '<p class="note">'
            "해당 내용이 없습니다."
            "</p>"
        )

    class_attribute = (
        f' class="{html.escape(css_class)}"'
        if css_class
        else ""
    )

    items = "".join(
        f"<li>{html.escape(str(value))}</li>"
        for value in values
    )

    return (
        f"<ul{class_attribute}>"
        f"{items}"
        "</ul>"
    )


def plot_to_html(
    title: str,
    encoded_image: str,
) -> str:
    """Base64 그래프를 HTML figure 요소로 변환한다."""
    return (
        "<figure>"
        f"<figcaption>{html.escape(title)}</figcaption>"
        f'<img src="data:image/png;base64,{encoded_image}" '
        f'alt="{html.escape(title)}">'
        "</figure>"
    )


# ============================================================
# 자동 결과 해석
# ============================================================

def effect_size_interpretation(
    value: float,
) -> str:
    """Eta squared의 일반적인 참고 해석을 반환한다."""
    if not np.isfinite(value):
        return "해석 불가"
    if value < 0.01:
        return "매우 작음"
    if value < 0.06:
        return "작음"
    if value < 0.14:
        return "중간"
    return "큼"


def interpret_results(
    config: Config,
    data: DataResult,
    descriptive: pd.DataFrame,
    tests: TestResult,
    optimum: OptimumResult,
) -> list[str]:
    """전체 분석 결과를 한글 문장으로 요약한다."""
    interpretations: list[str] = []

    anova_row = tests.anova.iloc[0]
    residual_row = tests.anova.iloc[1]

    anova_p = finite_float(
        anova_row["p값"]
    )
    eta_squared = finite_float(
        tests.effect_sizes.loc[
            tests.effect_sizes["효과크기"]
            == "Eta squared",
            "값",
        ].iloc[0]
    )

    if anova_p < config.alpha:
        interpretations.append(
            "일반 One-way ANOVA에서 조건 간 평균 차이는 "
            "통계적으로 유의하였다"
            f"(F({anova_row['자유도']:.0f}, "
            f"{residual_row['자유도']:.0f}) = "
            f"{anova_row['F 통계량']:.4g}, "
            f"{p_text(anova_p)}, "
            f"η² = {eta_squared:.4g}; "
            f"참고적 효과크기: "
            f"{effect_size_interpretation(eta_squared)})."
        )
    else:
        interpretations.append(
            "일반 One-way ANOVA에서 조건 간 통계적으로 "
            "유의한 평균 차이가 확인되지 않았다"
            f"(F({anova_row['자유도']:.0f}, "
            f"{residual_row['자유도']:.0f}) = "
            f"{anova_row['F 통계량']:.4g}, "
            f"{p_text(anova_p)})."
        )

    if tests.primary_method == "Welch ANOVA":
        interpretations.append(
            "Brown–Forsythe 검정에서 등분산성 위반 가능성이 "
            "확인되어 Welch ANOVA 결과를 우선 참고했다"
            f"({p_text(tests.primary_p)})."
        )
    else:
        interpretations.append(
            "Brown–Forsythe 검정에서 등분산성 위반을 "
            "뒷받침하는 통계적 증거가 확인되지 않아 일반 "
            "One-way ANOVA를 기본 결과로 사용했다."
        )

    if (
        np.isfinite(tests.residual_shapiro_p)
        and tests.residual_shapiro_p
        < config.alpha
    ):
        interpretations.append(
            "ANOVA 잔차의 Shapiro–Wilk 검정에서 정규성 "
            "위반 가능성이 확인되었다"
            f"({p_text(tests.residual_shapiro_p)}). "
            "조건별 Q-Q plot, 이상치 및 비모수 참고 결과를 "
            "함께 검토해야 한다."
        )
    elif np.isfinite(
        tests.residual_shapiro_p
    ):
        interpretations.append(
            "ANOVA 잔차의 Shapiro–Wilk 검정에서는 정규성 "
            "위반을 뒷받침하는 통계적 증거가 확인되지 않았다"
            f"({p_text(tests.residual_shapiro_p)})."
        )

    interpretations.append(
        f"설정된 최적화 기준에서 "
        f"'{optimum.numerical_optimum}'이 수치상 최적조건으로 "
        "선정되었다."
    )

    interpretations.append(
        "통계적 최적 후보군은 "
        + ", ".join(
            optimum.candidate_set
        )
        + "이다."
    )

    if optimum.not_significantly_different:
        interpretations.append(
            f"'{optimum.numerical_optimum}'과 통계적으로 유의한 "
            "차이가 확인되지 않은 조건은 "
            + ", ".join(
                optimum.not_significantly_different
            )
            + "이다."
        )

    if optimum.significantly_different:
        interpretations.append(
            f"'{optimum.numerical_optimum}'과 사후검정에서 "
            "통계적으로 유의한 차이가 확인된 조건은 "
            + ", ".join(
                optimum.significantly_different
            )
            + "이다."
        )

    interpretations.append(
        f"보고서의 권장조건은 '{optimum.recommended}'이다. "
        "이 권장은 설정된 통계 기준만을 사용하며 비용, 안전성, "
        "생산성 및 공정 편의성은 반영하지 않는다."
    )

    reviewed_count = int(
        tests.influence[
            "검토 필요"
        ].sum()
    )
    interpretations.append(
        f"잔차, leverage 또는 Cook's distance 참고 기준을 "
        f"초과한 관측치는 {reviewed_count}개이다. 이 관측치는 "
        "자동 삭제하지 않았으며 원자료와 측정 과정을 확인해야 한다."
    )

    interpretations.append(
        "통계적으로 유의한 차이가 확인되지 않았다는 것은 "
        "조건 간 동등성이 입증되었다는 의미가 아니다. "
        "동등성 또는 비열등성 판단에는 별도의 검정 설계가 필요하다."
    )

    interpretations.append(
        "통계적 유의성과 실무적 중요성은 동일하지 않으므로 "
        "효과크기, 신뢰구간, 변동성 및 확인실험을 함께 고려해야 한다."
    )

    return interpretations


def build_limitations(
    config: Config,
    data: DataResult,
    tests: TestResult,
    optimum: OptimumResult,
) -> list[str]:
    """분석 제한사항을 생성한다."""
    limitations = [
        (
            "본 분석은 각 조건의 관측값이 서로 독립이라는 전제를 "
            "사용한다. 같은 Excel 행의 값이 동일 시료 또는 동일 "
            "대상에 대한 반복측정이라면 일반 One-way ANOVA가 아닌 "
            "반복측정 ANOVA 또는 혼합효과모형이 필요하다."
        ),
        (
            "독립성은 입력된 수치만으로 완전히 검정할 수 없으며 "
            "실험 설계와 데이터 수집 과정을 확인해야 한다."
        ),
        (
            "p값은 효과의 크기나 실무적 중요성을 직접 나타내지 않는다."
        ),
        (
            "비유의 결과는 동등성의 증거가 아니며, 통계적 최적 "
            "후보군은 동등조건 집합을 의미하지 않는다."
        ),
        (
            "Kruskal–Wallis 검정은 평균 차이와 완전히 같은 가설을 "
            "검정하지 않으며 조건별 분포 형태가 다르면 해석에 "
            "주의해야 한다."
        ),
        (
            "Bartlett 검정은 비정규성에 민감하므로 Levene 및 "
            "Brown–Forsythe 결과를 우선 참고해야 한다."
        ),
        (
            "이상치 참고 기준 초과는 자동 삭제 근거가 아니라 "
            "데이터 입력, 측정 과정 및 실제 특이 관측을 확인하기 "
            "위한 신호이다."
        ),
        (
            "통계적 최적조건 선정에는 비용, 안전성, 생산성, "
            "공정 편의성 및 기술적 허용범위가 자동 반영되지 않는다."
        ),
        (
            "최종 조건을 확정하기 전에 독립적인 확인실험을 수행하는 "
            "것이 바람직하다."
        ),
    ]

    if tests.primary_method == "Welch ANOVA":
        limitations.append(
            "등분산성 위반 가능성이 있어 일반 ANOVA보다 Welch "
            "ANOVA와 Games–Howell 결과를 우선 검토해야 한다."
        )

    if (
        np.isfinite(tests.residual_shapiro_p)
        and tests.residual_shapiro_p
        < config.alpha
    ):
        limitations.append(
            "잔차 정규성 위반 가능성이 확인되어 일반 ANOVA "
            "결과를 진단 그래프와 비모수 참고 분석 없이 단독으로 "
            "해석하지 않아야 한다."
        )

    if data.exclusions:
        limitations.append(
            "유효 숫자 데이터가 2개 미만인 일부 조건이 분석에서 "
            "제외되었다."
        )

    if optimum.auto_bounds:
        limitations.append(
            "Desirability 허용범위의 일부 또는 전체가 관측 데이터 "
            "범위를 참고하여 자동 설정되었다. 실무적 규격한계가 "
            "있다면 코드 또는 GUI에서 직접 입력해야 한다."
        )

    return limitations


# ============================================================
# 3/4 끝
# 다음 4/4 코드를 이 줄 바로 아래에 이어 붙인다.
# ============================================================
# ============================================================
# HTML 보고서 생성
# ============================================================

def package_versions() -> pd.DataFrame:
    """재현성 정보에 사용할 패키지 버전을 반환한다."""
    return pd.DataFrame(
        [
            {
                "패키지/환경": "Python",
                "버전": sys.version.split()[0],
            },
            {
                "패키지/환경": "운영체제",
                "버전": platform.platform(),
            },
            {
                "패키지/환경": "pandas",
                "버전": pd.__version__,
            },
            {
                "패키지/환경": "NumPy",
                "버전": np.__version__,
            },
            {
                "패키지/환경": "SciPy",
                "버전": scipy.__version__,
            },
            {
                "패키지/환경": "statsmodels",
                "버전": statsmodels.__version__,
            },
            {
                "패키지/환경": "Matplotlib",
                "버전": matplotlib.__version__,
            },
            {
                "패키지/환경": "seaborn",
                "버전": sns.__version__,
            },
            {
                "패키지/환경": "openpyxl",
                "버전": openpyxl.__version__,
            },
        ]
    )


def optimization_display_name(
    optimization: str,
) -> str:
    """최적화 특성을 한글로 표시한다."""
    return {
        "maximize": "망대특성 — 값이 클수록 좋음",
        "minimize": "망소특성 — 값이 작을수록 좋음",
        "target": "망목특성 — 목표값에 가까울수록 좋음",
    }.get(optimization, optimization)


def criterion_display_name(
    criterion: str,
) -> str:
    """최적조건 선정 기준을 한글로 표시한다."""
    return {
        "mean": "평균 기준",
        "median": "중앙값 기준",
        "target_deviation": "목표값 절대편차 기준",
        "desirability": "Desirability 점수 기준",
    }.get(criterion, criterion)


def generate_html_report(
    config: Config,
    data: DataResult,
    descriptive: pd.DataFrame,
    tests: TestResult,
    optimum: OptimumResult,
    plots: dict[str, str],
    interpretations: list[str],
    limitations: list[str],
    errors: list[str],
) -> Path:
    """분석 결과와 Base64 그래프를 포함한 단일 HTML 보고서를 생성한다."""
    generated_at = datetime.now().astimezone()
    timestamp = generated_at.strftime(
        "%Y-%m-%d_%H%M%S"
    )

    report_path = REPORT_DIR / (
        f"one_way_anova_report_{timestamp}.html"
    )

    sample_sizes = [
        len(values)
        for values in data.groups.values()
    ]
    equal_sample_sizes = (
        len(set(sample_sizes)) == 1
    )

    quality_summary = pd.DataFrame(
        [
            {
                "항목": "원본 행 수",
                "값": data.original_rows,
            },
            {
                "항목": "원본 열 수",
                "값": data.original_columns,
            },
            {
                "항목": "사용 조건 수",
                "값": len(data.groups),
            },
            {
                "항목": "전체 유효 관측 수",
                "값": len(data.long),
            },
            {
                "항목": "조건별 표본 수 동일 여부",
                "값": (
                    "예"
                    if equal_sample_sizes
                    else "아니요"
                ),
            },
            {
                "항목": "분석 제외 조건 수",
                "값": len(data.exclusions),
            },
            {
                "항목": "비수치·무한대 제외 셀 수",
                "값": len(data.invalid_cells),
            },
        ]
    )

    settings_table = pd.DataFrame(
        [
            {
                "설정 항목": "입력 파일",
                "설정값": DATA_FILE.name,
            },
            {
                "설정 항목": "분석 시트",
                "설정값": config.sheet,
            },
            {
                "설정 항목": "유의수준",
                "설정값": config.alpha,
            },
            {
                "설정 항목": "분석 조건",
                "설정값": ", ".join(data.groups.keys()),
            },
            {
                "설정 항목": "최적화 특성",
                "설정값": optimization_display_name(
                    config.optimization
                ),
            },
            {
                "설정 항목": "선정 방식",
                "설정값": criterion_display_name(
                    config.criterion
                ),
            },
            {
                "설정 항목": "목표값",
                "설정값": (
                    config.target
                    if config.target is not None
                    else "해당 없음"
                ),
            },
            {
                "설정 항목": "입력 허용 하한",
                "설정값": (
                    config.lower
                    if config.lower is not None
                    else "자동"
                ),
            },
            {
                "설정 항목": "입력 허용 상한",
                "설정값": (
                    config.upper
                    if config.upper is not None
                    else "자동"
                ),
            },
            {
                "설정 항목": "Desirability 가중 지수",
                "설정값": config.weight,
            },
            {
                "설정 항목": "사후검정",
                "설정값": (
                    "실행"
                    if config.posthoc
                    else "실행하지 않음"
                ),
            },
            {
                "설정 항목": "비모수 참고 분석",
                "설정값": (
                    "실행"
                    if config.nonparametric
                    else "실행하지 않음"
                ),
            },
            {
                "설정 항목": "Bootstrap",
                "설정값": (
                    f"{BOOTSTRAP_ITERATIONS:,}회"
                    if config.bootstrap
                    else "실행하지 않음"
                ),
            },
            {
                "설정 항목": "다중검정 보정",
                "설정값": correction_name(
                    config.correction
                ),
            },
        ]
    )

    optimum_summary = pd.DataFrame(
        [
            {
                "항목": "수치상 최적조건",
                "결과": optimum.numerical_optimum,
            },
            {
                "항목": "통계적 최적 후보군",
                "결과": ", ".join(
                    optimum.candidate_set
                ),
            },
            {
                "항목": "권장조건",
                "결과": optimum.recommended,
            },
            {
                "항목": "최적후보와 비유의 조건",
                "결과": (
                    ", ".join(
                        optimum.not_significantly_different
                    )
                    or "없음"
                ),
            },
            {
                "항목": "최적후보와 유의하게 다른 조건",
                "결과": (
                    ", ".join(
                        optimum.significantly_different
                    )
                    or "없음"
                ),
            },
        ]
    )

    influence_review = pd.DataFrame()

    if (
        not tests.influence.empty
        and "검토 필요" in tests.influence.columns
    ):
        influence_review = tests.influence.loc[
            tests.influence[
                "검토 필요"
            ].fillna(False)
        ].copy()

    difference_table = (
        optimum_difference_records(
            optimum,
            tests.posthoc,
        )
    )

    plot_section = "".join(
        plot_to_html(
            title,
            encoded_image,
        )
        for title, encoded_image in plots.items()
    )

    if not plot_section:
        plot_section = (
            '<p class="warning">'
            "생성된 그래프가 없습니다."
            "</p>"
        )

    css = """
    @page {
        size: A4;
        margin: 15mm;
    }

    :root {
        --navy: #17365d;
        --blue: #2f5597;
        --light-blue: #eaf2f8;
        --green: #548235;
        --light-green: #e2f0d9;
        --yellow: #fff3cd;
        --red: #a71d2a;
        --light-red: #f8d7da;
        --border: #b9c7d3;
    }

    * {
        box-sizing: border-box;
    }

    body {
        margin: 0;
        color: #222;
        background: #eef1f5;
        font-family:
            "Malgun Gothic",
            "Apple SD Gothic Neo",
            "Noto Sans KR",
            Arial,
            sans-serif;
        font-size: 10.5pt;
        line-height: 1.65;
    }

    main {
        width: min(100%, 210mm);
        margin: 18px auto;
        padding: 15mm;
        background: white;
        box-shadow: 0 2px 12px rgba(0, 0, 0, 0.12);
    }

    h1 {
        margin-top: 0;
        color: var(--navy);
        font-size: 23pt;
        border-bottom: 3px solid var(--blue);
        padding-bottom: 10px;
    }

    h2 {
        margin-top: 30px;
        color: var(--navy);
        font-size: 16pt;
        border-bottom: 1px solid var(--border);
        padding-bottom: 5px;
        break-after: avoid;
    }

    h3 {
        margin-top: 20px;
        color: var(--blue);
        font-size: 12.5pt;
        break-after: avoid;
    }

    p, li {
        orphans: 3;
        widows: 3;
    }

    code {
        background: #f4f4f4;
        padding: 2px 5px;
        border-radius: 3px;
        overflow-wrap: anywhere;
    }

    .metadata {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 7px 18px;
        padding: 12px;
        background: var(--light-blue);
        border: 1px solid var(--border);
    }

    .metadata div {
        overflow-wrap: anywhere;
    }

    .optimum-box {
        padding: 14px;
        margin: 12px 0;
        background: var(--light-green);
        border: 2px solid var(--green);
        border-radius: 5px;
    }

    .optimum-box strong {
        color: #375623;
    }

    .note,
    .warning,
    .danger {
        padding: 10px 12px;
        margin: 10px 0;
        border-radius: 4px;
    }

    .note {
        background: var(--light-blue);
        border-left: 5px solid var(--blue);
    }

    .warning {
        background: var(--yellow);
        border-left: 5px solid #d39e00;
    }

    .danger {
        background: var(--light-red);
        border-left: 5px solid var(--red);
    }

    .table-wrapper {
        width: 100%;
        overflow-x: auto;
        margin: 10px 0 18px;
    }

    table.data-table {
        width: 100%;
        min-width: 680px;
        border-collapse: collapse;
        font-size: 9pt;
    }

    table.data-table th {
        padding: 7px 8px;
        color: white;
        background: var(--blue);
        border: 1px solid white;
        text-align: center;
        white-space: nowrap;
    }

    table.data-table td {
        padding: 6px 8px;
        border: 1px solid var(--border);
        vertical-align: top;
        white-space: nowrap;
    }

    table.data-table tbody tr:nth-child(even) {
        background: #f4f7fa;
    }

    .plot-grid {
        display: grid;
        grid-template-columns:
            repeat(2, minmax(0, 1fr));
        gap: 16px;
    }

    figure {
        margin: 0;
        padding: 9px;
        border: 1px solid var(--border);
        background: white;
        break-inside: avoid;
    }

    figcaption {
        margin-bottom: 8px;
        color: var(--navy);
        font-weight: bold;
        text-align: center;
    }

    img {
        display: block;
        max-width: 100%;
        height: auto;
        margin: auto;
    }

    .footer {
        margin-top: 35px;
        padding-top: 10px;
        color: #666;
        border-top: 1px solid var(--border);
        font-size: 8.5pt;
    }

    @media (max-width: 850px) {
        main {
            width: 100%;
            margin: 0;
            padding: 18px;
            box-shadow: none;
        }

        .metadata,
        .plot-grid {
            grid-template-columns: 1fr;
        }
    }

    @media print {
        body {
            background: white;
            font-size: 9.5pt;
        }

        main {
            width: auto;
            margin: 0;
            padding: 0;
            box-shadow: none;
        }

        h2,
        h3,
        figure {
            break-inside: avoid;
        }

        .table-wrapper {
            overflow: visible;
        }

        table.data-table {
            min-width: 0;
            font-size: 7.5pt;
        }

        table.data-table th,
        table.data-table td {
            padding: 4px;
            white-space: normal;
            overflow-wrap: anywhere;
        }

        .plot-grid {
            display: block;
        }

        figure {
            margin-bottom: 12px;
        }

        figure img {
            max-height: 225mm;
            object-fit: contain;
        }
    }
    """

    report_html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>One-way ANOVA 및 최적조건 분석 보고서</title>
<style>{css}</style>
</head>
<body>
<main>
    <h1>One-way ANOVA 및 최적조건 분석 보고서</h1>

    <div class="metadata">
        <div><strong>분석 일시:</strong>
            {html.escape(generated_at.strftime("%Y-%m-%d %H:%M:%S %Z"))}
        </div>
        <div><strong>입력 파일:</strong>
            {html.escape(DATA_FILE.name)}
        </div>
        <div><strong>사용 시트:</strong>
            {html.escape(config.sheet)}
        </div>
        <div><strong>분석 조건 수:</strong>
            {len(data.groups)}
        </div>
        <div><strong>전체 유효 관측 수:</strong>
            {len(data.long):,}
        </div>
        <div><strong>유의수준:</strong>
            {config.alpha:.4g}
        </div>
        <div><strong>최적화 특성:</strong>
            {html.escape(optimization_display_name(config.optimization))}
        </div>
        <div><strong>목표값:</strong>
            {html.escape(str(config.target if config.target is not None else "해당 없음"))}
        </div>
        <div><strong>프로그램 버전:</strong>
            {html.escape(PROGRAM_VERSION)}
        </div>
        <div><strong>Python 버전:</strong>
            {html.escape(sys.version.split()[0])}
        </div>
    </div>

    <h2>① 보고서 개요</h2>
    <p>
        이 보고서는 각 Excel 열을 서로 독립적인 비교조건으로 처리하여
        일반 One-way ANOVA, 가정 검정, Welch ANOVA, 비모수 참고 분석,
        조건별 사후검정 및 최적조건 선정을 수행한 결과입니다.
    </p>

    <p class="warning">
        본 분석은 각 조건의 관측값이 서로 독립이라는 전제를 사용합니다.
        같은 Excel 행의 값이 동일 시료나 동일 대상에 대한 반복측정이라면
        일반 One-way ANOVA가 아닌 반복측정 ANOVA 또는 혼합효과모형을
        사용해야 합니다.
    </p>

    <h2>② 입력 데이터 및 품질 점검</h2>

    <h3>데이터 품질 요약</h3>
    {dataframe_to_html(quality_summary)}

    <h3>조건별 유효값 및 제외값</h3>
    {dataframe_to_html(data.audit)}

    <h3>분석에서 제외된 조건</h3>
    {string_list_to_html(data.exclusions, "warning")}

    <h3>비수치 및 무한대 제외 셀</h3>
    {dataframe_to_html(data.invalid_cells)}

    <p class="note">
        각 조건 열의 결측값은 해당 조건에서만 제외했습니다.
        한 조건의 빈 셀 때문에 같은 Excel 행의 다른 조건값을 삭제하지
        않았습니다.
    </p>

    <h2>③ 분석 설정</h2>
    {dataframe_to_html(settings_table)}

    <h2>④ 조건별 기술통계</h2>
    {dataframe_to_html(descriptive)}

    <p class="note">
        평균 신뢰구간은 t 분포를 사용했습니다.
        Bootstrap을 선택한 경우 고정 난수 시드
        {RANDOM_SEED}와 {BOOTSTRAP_ITERATIONS:,}회 재표본추출을 사용했습니다.
        평균이 0 또는 0에 매우 가까우면 변동계수는 계산 불가로 표시합니다.
    </p>

    <h2>⑤ One-way ANOVA 결과</h2>
    {dataframe_to_html(tests.anova)}

    <p>
        귀무가설은 “모든 조건의 모집단 평균은 같다”이며,
        대립가설은 “적어도 하나의 조건 평균이 다르다”입니다.
    </p>

    <h2>⑥ 효과크기</h2>
    {dataframe_to_html(tests.effect_sizes)}

    <p class="note">
        효과크기는 통계적 유의성과 별개로 조건 효과의 크기를 나타냅니다.
        Omega squared와 Epsilon squared는 표본오차로 음수가 될 수 있으며,
        이 경우 효과가 0에 가까운 것으로 신중하게 해석할 수 있습니다.
    </p>

    <h2>⑦ ANOVA 가정 검정</h2>

    <h3>정규성 검정</h3>
    {dataframe_to_html(tests.normality)}

    <h3>등분산성 검정</h3>
    {dataframe_to_html(tests.homogeneity)}

    <p class="warning">
        정규성 검정의 비유의 결과는 완전한 정규성을 증명하지 않습니다.
        표본 수가 작으면 검정력이 낮고, 매우 크면 작은 이탈도 유의해질 수
        있으므로 Q-Q plot과 잔차 그래프를 함께 확인하십시오.
        Bartlett 검정은 정규성 위반에 민감하므로 Levene 또는
        Brown–Forsythe 결과를 우선 참고하십시오.
    </p>

    <h2>⑧ Welch ANOVA 및 비모수 참고 분석</h2>

    <h3>Welch ANOVA</h3>
    {dataframe_to_html(tests.welch)}

    <h3>Kruskal–Wallis 검정</h3>
    {dataframe_to_html(tests.kruskal)}

    <p class="note">
        이 분석에서 우선 참고한 전체 검정은
        <strong>{html.escape(tests.primary_method)}</strong>이며,
        결과는 <strong>{html.escape(p_text(tests.primary_p))}</strong>입니다.
        Kruskal–Wallis 검정은 평균 차이가 아니라 순위와 분포 위치 차이에
        대한 참고 검정이므로 일반 ANOVA와 완전히 동일한 가설을 검정하지
        않습니다.
    </p>

    <h2>⑨ 사후검정 및 쌍별 비교</h2>

    <h3>모수 사후검정</h3>
    {dataframe_to_html(tests.posthoc)}

    <h3>비모수 쌍별 비교</h3>
    {dataframe_to_html(tests.nonparametric_posthoc)}

    <p class="warning">
        등분산성이 충족된 경우 Tukey HSD를 사용하고, 등분산성 위반
        가능성이 있는 경우 Games–Howell을 사용했습니다.
        Kruskal–Wallis 검정이 유의한 경우에만 쌍별 Mann–Whitney U
        검정과 다중검정 보정을 추가했습니다.
    </p>

    <h2>⑩ 최적조건 선정 결과</h2>

    <div class="optimum-box">
        <p>
            <strong>수치상 최적조건:</strong>
            {html.escape(optimum.numerical_optimum)}
        </p>
        <p>
            <strong>통계적 최적 후보군:</strong>
            {html.escape(", ".join(optimum.candidate_set))}
        </p>
        <p>
            <strong>권장조건:</strong>
            {html.escape(optimum.recommended)}
        </p>
        <p>
            <strong>권장 사유:</strong>
            {html.escape(optimum.reason)}
        </p>
    </div>

    {dataframe_to_html(optimum_summary)}

    <h3>조건별 최적화 순위</h3>
    {dataframe_to_html(optimum.ranking)}

    <p class="warning">
        수치상 1위 조건과 통계적으로 유의한 차이가 확인되지 않은 조건은
        통계적 최적 후보군으로 분류했습니다. 이는 후보 조건들이 서로
        동등하다는 의미가 아닙니다. 동등성이나 비열등성을 입증하려면
        사전에 허용한계를 정한 별도의 동등성 또는 비열등성 검정이
        필요합니다.
    </p>

    <h2>⑪ 통계적 최적 후보군</h2>

    <h3>수치상 최적조건 기준 사후검정 비교</h3>
    {dataframe_to_html(difference_table)}

    <p>
        수치상 최적조건과 통계적으로 유의한 차이가 확인되지 않은 조건:
        <strong>
            {html.escape(", ".join(optimum.not_significantly_different) or "없음")}
        </strong>
    </p>

    <p>
        수치상 최적조건과 통계적으로 유의한 차이가 확인된 조건:
        <strong>
            {html.escape(", ".join(optimum.significantly_different) or "없음")}
        </strong>
    </p>

    <h2>⑫ 그래프</h2>
    <div class="plot-grid">
        {plot_section}
    </div>

    <h2>⑬ 이상치 및 영향점</h2>

    <p class="warning">
        통계적 기준을 초과한 관측치는 자동 삭제 대상이 아니라 데이터 입력
        오류, 측정 오류 또는 실제 특이 관측 여부를 확인해야 하는 검토
        대상입니다.
    </p>

    <h3>IQR 또는 Z점수 기준 이상치</h3>
    {dataframe_to_html(tests.outliers)}

    <h3>잔차·Leverage·Cook's distance 기준 검토 대상</h3>
    {dataframe_to_html(influence_review)}

    <h3>전체 영향점 진단표</h3>
    {dataframe_to_html(tests.influence)}

    <p class="note">
        참고 기준은 |외적 스튜던트화 잔차| &gt; 2,
        leverage &gt; 2p/n, Cook's distance &gt; 4/n입니다.
    </p>

    <h2>⑭ 자동 결과 해석</h2>
    {string_list_to_html(interpretations)}

    <h2>⑮ 분석 제한사항</h2>
    {string_list_to_html(limitations, "warning")}

    <h3>부분 실패 및 그래프 생략 정보</h3>
    {string_list_to_html(errors, "warning")}

    <h2>⑯ 재현성 정보</h2>
    {dataframe_to_html(package_versions())}

    <ul>
        <li>입력 파일: {html.escape(DATA_FILE.name)}</li>
        <li>분석 시트: {html.escape(config.sheet)}</li>
        <li>프로그램 기준 경로: 실행 파일이 위치한 폴더</li>
        <li>난수 시드: {RANDOM_SEED}</li>
        <li>로그 파일: report/one_way_anova.log</li>
        <li>보고서 문자 인코딩: UTF-8</li>
    </ul>

    <p class="footer">
        이 보고서는 자동 생성된 통계 분석 보조자료입니다.
        최종 조건 선정은 연구 설계, 표본의 대표성, 측정 신뢰성,
        기술적 규격, 비용, 안전성 및 독립적인 확인실험을 함께
        고려해야 합니다.
    </p>
</main>
</body>
</html>
"""

    try:
        report_path.write_text(
            report_html,
            encoding="utf-8",
        )
    except Exception as exc:
        raise AnalysisError(
            f"HTML 보고서를 저장할 수 없습니다: {exc}"
        ) from exc

    return report_path


# ============================================================
# 보고서 열기 및 오류 보고서
# ============================================================

def open_report(
    report_path: Path,
) -> None:
    """기본 웹브라우저에서 HTML 보고서를 연다."""
    try:
        webbrowser.open_new_tab(
            report_path.resolve().as_uri()
        )
    except Exception as exc:
        logging.warning(
            "보고서 자동 열기 실패: %s",
            exc,
        )
        print(
            "[알림] 보고서를 자동으로 열 수 없습니다.\n"
            f"다음 파일을 직접 여십시오: {report_path}"
        )


def write_emergency_report(
    message: str,
) -> Optional[Path]:
    """핵심 분석 실패 시 최소 오류 HTML 보고서를 작성한다."""
    try:
        REPORT_DIR.mkdir(
            parents=True,
            exist_ok=True,
        )

        timestamp = datetime.now().strftime(
            "%Y-%m-%d_%H%M%S"
        )
        path = REPORT_DIR / (
            f"one_way_anova_error_{timestamp}.html"
        )

        content = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>One-way ANOVA 분석 오류</title>
<style>
body {{
    max-width: 900px;
    margin: 30px auto;
    padding: 20px;
    line-height: 1.7;
    font-family:
        "Malgun Gothic",
        "Apple SD Gothic Neo",
        "Noto Sans KR",
        Arial,
        sans-serif;
}}
.error {{
    padding: 14px;
    white-space: pre-wrap;
    background: #f8d7da;
    border-left: 5px solid #a71d2a;
}}
</style>
</head>
<body>
<h1>One-way ANOVA 분석 오류</h1>
<div class="error">{html.escape(message)}</div>
<p>
상세 traceback은
<code>report/one_way_anova.log</code>에서 확인하십시오.
</p>
</body>
</html>
"""

        path.write_text(
            content,
            encoding="utf-8",
        )
        return path

    except Exception:
        return None


# ============================================================
# 전체 분석 실행
# ============================================================

def main() -> None:
    """전체 One-way ANOVA 및 최적조건 선정 절차를 실행한다."""
    setup_logging()
    errors: list[str] = []

    try:
        step("입력 파일과 분석 설정을 확인하는 중")
        config = get_config(DATA_FILE)

        print("\n[분석 설정]")
        print(f"  입력 파일: {DATA_FILE.name}")
        print(f"  분석 시트: {config.sheet}")
        print(f"  유의수준: {config.alpha}")
        print(
            "  최적화 특성: "
            f"{optimization_display_name(config.optimization)}"
        )
        print(
            "  최적조건 선정 방식: "
            f"{criterion_display_name(config.criterion)}"
        )

        step(
            "Wide-format 데이터를 조건별로 독립 검증하고 "
            "Long-format으로 변환하는 중"
        )
        data = validate_wide_data(
            DATA_FILE,
            config,
        )

        # 명시적인 변환 함수도 실제 호출하여 함수 관계를 일관되게 유지한다.
        data.long = convert_wide_to_long(
            data
        )

        print(
            f"  최종 조건 수: {len(data.groups):,}"
        )
        print(
            f"  전체 유효 관측 수: {len(data.long):,}"
        )

        step("조건별 기술통계를 계산하는 중")
        descriptive = (
            calculate_descriptive_statistics(
                data,
                config,
            )
        )

        step("일반 One-way ANOVA와 효과크기를 계산하는 중")
        model, anova_table, effect_sizes = (
            run_one_way_anova(data)
        )

        anova_p = finite_float(
            anova_table.iloc[0]["p값"]
        )

        step("정규성 가정을 검정하는 중")
        normality_table, residual_shapiro_p = (
            test_normality(
                data,
                model,
                config.alpha,
            )
        )

        step("등분산성 가정을 검정하는 중")
        homogeneity_table, brown_p = (
            test_homogeneity(
                data,
                config.alpha,
            )
        )

        step("Welch ANOVA를 계산하는 중")
        welch_table = run_welch_anova(
            data
        )
        welch_p = (
            finite_float(
                welch_table.iloc[0]["p값"]
            )
            if not welch_table.empty
            and "p값" in welch_table.columns
            else np.nan
        )

        step("Kruskal–Wallis 참고 분석을 수행하는 중")
        kruskal_table = run_kruskal_wallis(
            data,
            config.nonparametric,
        )

        heteroscedastic = bool(
            np.isfinite(brown_p)
            and brown_p < config.alpha
        )

        if (
            heteroscedastic
            and np.isfinite(welch_p)
        ):
            primary_p = welch_p
            primary_method = "Welch ANOVA"
        else:
            primary_p = anova_p
            primary_method = (
                "일반 One-way ANOVA"
            )

        step("조건별 사후검정을 수행하는 중")
        try:
            posthoc_table = run_posthoc_tests(
                data=data,
                config=config,
                anova_p=anova_p,
                welch_p=welch_p,
                brown_p=brown_p,
            )
        except Exception as exc:
            logging.exception(
                "사후검정 부분 실패"
            )
            errors.append(
                f"사후검정을 완료하지 못했습니다: {exc}"
            )
            posthoc_table = pd.DataFrame()

        step("비모수 쌍별 비교를 수행하는 중")
        try:
            nonparametric_table = (
                run_nonparametric_posthoc(
                    data,
                    config,
                    kruskal_table,
                )
            )
        except Exception as exc:
            logging.exception(
                "비모수 사후검정 부분 실패"
            )
            errors.append(
                f"비모수 쌍별 비교 실패: {exc}"
            )
            nonparametric_table = pd.DataFrame()

        step("이상치 및 영향점을 진단하는 중")
        try:
            outlier_table, influence_table = (
                detect_outliers(
                    data,
                    model,
                )
            )
        except Exception as exc:
            logging.exception(
                "영향점 진단 부분 실패"
            )
            errors.append(
                f"이상치 또는 영향점 진단 실패: {exc}"
            )
            outlier_table = pd.DataFrame()
            influence_table = pd.DataFrame(
                columns=[
                    "조건",
                    "값",
                    "원본 Excel 행",
                    "Cook's distance",
                    "검토 필요",
                ]
            )

        step("수치상 최적조건을 선정하는 중")
        (
            ranking,
            numerical_optimum,
            auto_bounds,
        ) = select_numerical_optimum(
            descriptive,
            data,
            config,
        )

        step("통계적 최적 후보군을 분류하는 중")
        optimum = identify_statistical_optimal_set(
            ranking=ranking,
            numerical_optimum=numerical_optimum,
            posthoc=posthoc_table,
            primary_p=primary_p,
            config=config,
            auto_bounds=auto_bounds,
        )

        tests = TestResult(
            model=model,
            anova=anova_table,
            effect_sizes=effect_sizes,
            normality=normality_table,
            homogeneity=homogeneity_table,
            welch=welch_table,
            kruskal=kruskal_table,
            posthoc=posthoc_table,
            nonparametric_posthoc=(
                nonparametric_table
            ),
            influence=influence_table,
            outliers=outlier_table,
            residual_shapiro_p=(
                residual_shapiro_p
            ),
            brown_p=brown_p,
            primary_p=primary_p,
            primary_method=primary_method,
        )

        step("분석 그래프를 생성하는 중")
        plots = create_plots(
            data=data,
            descriptive=descriptive,
            tests=tests,
            optimum=optimum,
            errors=errors,
        )

        step("자동 결과 해석을 작성하는 중")
        result_interpretations = (
            interpret_results(
                config=config,
                data=data,
                descriptive=descriptive,
                tests=tests,
                optimum=optimum,
            )
        )

        limitations = build_limitations(
            config=config,
            data=data,
            tests=tests,
            optimum=optimum,
        )

        step("HTML 보고서를 생성하는 중")
        report_path = generate_html_report(
            config=config,
            data=data,
            descriptive=descriptive,
            tests=tests,
            optimum=optimum,
            plots=plots,
            interpretations=(
                result_interpretations
            ),
            limitations=limitations,
            errors=errors,
        )

        logging.info(
            "분석 완료: %s",
            report_path,
        )

        print("\n" + "=" * 72)
        print("[완료] One-way ANOVA 분석이 완료되었습니다.")
        print(
            "[수치상 최적조건] "
            f"{optimum.numerical_optimum}"
        )
        print(
            "[통계적 최적 후보군] "
            + ", ".join(
                optimum.candidate_set
            )
        )
        print(
            f"[권장조건] {optimum.recommended}"
        )
        print(f"[HTML 보고서] {report_path}")
        print(f"[로그 파일] {LOG_FILE}")
        print("=" * 72)

        if config.auto_open:
            open_report(
                report_path
            )

    except AnalysisError as exc:
        message = str(exc)

        logging.error(
            "분석 오류: %s",
            message,
        )
        logging.debug(
            traceback.format_exc()
        )

        print("\n[분석 오류]")
        print(message)

        emergency_path = (
            write_emergency_report(
                message
            )
        )

        if emergency_path is not None:
            print(
                f"[오류 보고서] {emergency_path}"
            )

        raise SystemExit(1) from exc

    except KeyboardInterrupt:
        logging.warning(
            "사용자가 분석을 중단했습니다."
        )
        print(
            "\n[중단] 사용자가 분석을 중단했습니다."
        )
        raise SystemExit(130)

    except Exception as exc:
        message = (
            "예상하지 못한 오류가 발생했습니다.\n"
            f"{type(exc).__name__}: {exc}\n"
            "상세 내용은 report/one_way_anova.log를 "
            "확인하십시오."
        )

        logging.exception(
            "예상하지 못한 오류"
        )

        print("\n[예상하지 못한 오류]")
        print(message)

        emergency_path = (
            write_emergency_report(
                message
            )
        )

        if emergency_path is not None:
            print(
                f"[오류 보고서] {emergency_path}"
            )

        raise SystemExit(1) from exc

    finally:
        try:
            plt.close("all")
        except Exception:
            pass


if __name__ == "__main__":
    main()
