# -*- coding: utf-8 -*-
"""
설치 필수 패키지 명령어:
pip install pandas numpy scipy statsmodels matplotlib jinja2 openpyxl patsy
"""

import os
import sys
import glob
import math
import base64
import warnings
from io import BytesIO
from datetime import datetime
from pathlib import Path
import webbrowser

import pandas as pd
import numpy as np
import scipy.stats as stats
import statsmodels.api as sm
import statsmodels.formula.api as smf
from statsmodels.stats.multicomp import pairwise_tukeyhsd
import matplotlib.pyplot as plt
import matplotlib
import tkinter as tk
from tkinter import ttk, messagebox
from patsy import Sum  # Type III SS 계산 시 필수적인 Sum Contrast 적용

# 불필요한 경고 메시지 숨김
warnings.filterwarnings('ignore')

# 한글 폰트 및 마이너스 폰트 깨짐 방지
plt.rcParams['font.family'] = 'Malgun Gothic'
plt.rcParams['axes.unicode_minus'] = False
matplotlib.use('Agg') # GUI 에러 방지용 백엔드

BASE_DIR = Path(__file__).parent
REPORT_DIR = BASE_DIR / 'report'
REPORT_DIR.mkdir(exist_ok=True)

# ---------------------------------------------------------
# 1. Tkinter 기반 변수 선택 UI (방어적 프로그래밍 적용)
# ---------------------------------------------------------
class AnovaUI:
    def __init__(self, columns):
        self.columns = columns
        self.y_col = None
        self.x_cols = []
        
        self.root = tk.Tk()
        self.root.title("분산분석(ANOVA) 변수 설정")
        self.root.geometry("450x400")
        
        style = ttk.Style()
        style.theme_use('clam')
        
        ttk.Label(self.root, text="반응변수(Y)와 요인(X)을 선택하세요.", font=('Malgun Gothic', 12, 'bold')).pack(pady=15)
        
        # 반응변수(Y) 프레임
        y_frame = ttk.Frame(self.root)
        y_frame.pack(fill='x', padx=20, pady=5)
        ttk.Label(y_frame, text="반응변수 (Y, 1개 선택):", font=('Malgun Gothic', 10, 'bold')).pack(anchor='w')
        
        self.y_var = tk.StringVar()
        self.y_combo = ttk.Combobox(y_frame, textvariable=self.y_var, values=self.columns, state='readonly')
        self.y_combo.pack(fill='x', pady=5)
        self.y_combo.bind('<<ComboboxSelected>>', self.on_y_change)
        
        # 요인(X) 프레임
        x_frame = ttk.Frame(self.root)
        x_frame.pack(fill='both', expand=True, padx=20, pady=5)
        ttk.Label(x_frame, text="요인 (X, 다중 선택 가능):", font=('Malgun Gothic', 10, 'bold')).pack(anchor='w')
        
        # 다중 선택을 위한 Listbox와 Scrollbar
        scroll = ttk.Scrollbar(x_frame)
        scroll.pack(side='right', fill='y')
        self.x_listbox = tk.Listbox(x_frame, selectmode=tk.MULTIPLE, yscrollcommand=scroll.set, exportselection=0)
        self.x_listbox.pack(side='left', fill='both', expand=True)
        scroll.config(command=self.x_listbox.yview)
        
        self.update_x_listbox()
        
        # 실행 버튼
        ttk.Button(self.root, text="분석 시작", command=self.submit).pack(pady=20)
        
    def update_x_listbox(self):
        self.x_listbox.delete(0, tk.END)
        selected_y = self.y_var.get()
        for col in self.columns:
            if col != selected_y: # Y로 선택된 항목은 X 리스트에서 제외 (방어적 프로그래밍)
                self.x_listbox.insert(tk.END, col)
                
    def on_y_change(self, event):
        self.update_x_listbox()
        
    def submit(self):
        self.y_col = self.y_var.get()
        selected_indices = self.x_listbox.curselection()
        self.x_cols = [self.x_listbox.get(i) for i in selected_indices]
        
        # 예외 처리: Y 미선택 또는 X 미선택 방어
        if not self.y_col:
            messagebox.showwarning("입력 오류", "반응변수(Y)를 선택해 주세요.")
            return
        if not self.x_cols:
            messagebox.showwarning("입력 오류", "최소 1개 이상의 요인(X)을 선택해 주세요.")
            return
            
        self.root.destroy()
        
    def get_selections(self):
        self.root.mainloop()
        return self.y_col, self.x_cols


# ---------------------------------------------------------
# 2. 분석 및 유틸리티 포맷 함수
# ---------------------------------------------------------
def format_p(val):
    if pd.isna(val): return "-"
    if val < 0.001: return "< 0.001"
    return f"{val:.3f}"

def format_stat(val):
    if pd.isna(val): return "-"
    return f"{val:.2f}"

def fig_to_base64(fig):
    buf = BytesIO()
    fig.tight_layout()
    fig.savefig(buf, format='png', dpi=150)
    plt.close(fig)
    return base64.b64encode(buf.getvalue()).decode('utf-8')

# ---------------------------------------------------------
# 3. 모델링 및 통계 분석 (계층구조 유지 풀링)
# ---------------------------------------------------------
class AnovaAnalyzer:
    def __init__(self, df, y_col, x_cols):
        # 1. 데이터 클리닝 및 타입 강제 변환 (방어적 프로그래밍)
        # 결측치(NA)가 있는 행 제거
        self.df = df[[y_col] + x_cols].dropna().copy()
        self.y_col = y_col
        self.x_cols = x_cols
        
        # 요인(X)은 무조건 문자열(범주형)로 강제 변환하여 자유도(DF) 오류 방지
        for col in self.x_cols:
            self.df[col] = self.df[col].astype(str)
            
        # 수준(Level)이 1개뿐인 요인은 분산이 없으므로 자동 제외
        valid_x = []
        for col in self.x_cols:
            if self.df[col].nunique() > 1:
                valid_x.append(col)
            else:
                print(f"[경고] '{col}' 요인은 수준(Level)이 1개이므로 분석에서 자동 제외됩니다.")
                
        self.x_cols = valid_x
        
        self.anova_table = None
        self.final_model = None
        self.posthoc_results = {}
        self.assumption_results = {}
        self.plots = {}

    def build_formula(self, terms):
        # Type III SS 계산을 위해 명시적으로 Sum Contrast 지정
        parts = []
        for t in terms:
            parts.append(":".join([f"C({x}, Sum)" for x in t]))
        return f"{self.y_col} ~ " + " + ".join(parts)

    def is_protected(self, term, current_terms):
        # 계층구조 검증: 현재 항(term)이 자신을 포함하는 더 높은 차수의 상호작용항에 속해있는지 확인
        term_set = set(term)
        for ct in current_terms:
            if len(ct) > len(term) and term_set.issubset(set(ct)):
                return True
        return False

    def perform_hierarchical_anova(self):
        # 최대 2차 교호작용항까지만 고려하여 초기 모델 구성 (N-way)
        current_terms = [(x,) for x in self.x_cols]
        for i in range(len(self.x_cols)):
            for j in range(i+1, len(self.x_cols)):
                current_terms.append((self.x_cols[i], self.x_cols[j]))
                
        while True:
            formula = self.build_formula(current_terms)
            try:
                model = smf.ols(formula, data=self.df).fit()
                # 불균형 데이터를 고려하여 Type 3 SS 적용
                anova_res = sm.stats.anova_lm(model, typ=3)
            except Exception as e:
                print(f"[오류] 모델 적합 실패: {e}")
                return None
                
            # ANOVA 인덱스를 원래 튜플 형태로 매핑
            pvals = {}
            for t in current_terms:
                idx = ":".join([f"C({x}, Sum)" for x in t])
                if idx in anova_res.index:
                    pvals[t] = anova_res.loc[idx, 'PR(>F)']
                    
            # 풀링(제거) 대상 탐색: 유의수준 0.05 이상이면서 계층구조상 보호받지 않는 항
            removable = []
            for t in current_terms:
                if pvals.get(t, 0) > 0.05 and not self.is_protected(t, current_terms):
                    removable.append(t)
                    
            if not removable:
                # 더 이상 제거할 항이 없으면 최종 모델 확정
                self.final_model = model
                self.anova_table = anova_res
                break
                
            # 가장 P-value가 큰(유의하지 않은) 항부터 순차적으로 제거
            removable.sort(key=lambda x: pvals.get(x, 0), reverse=True)
            current_terms.remove(removable[0])
            
        return self.anova_table

    def perform_assumptions(self):
        # 1. 정규성 검정 (Shapiro-Wilk Test on Residuals)
        stat, p_val = stats.shapiro(self.final_model.resid)
        self.assumption_results['Shapiro-Wilk'] = {
            'Stat': stat, 'P-Value': p_val, 
            'Result': '정규성 만족' if p_val >= 0.05 else '정규성 위배'
        }
        
        # 2. 등분산성 검정 (Levene's Test)
        # N-way인 경우 전체 조합 그룹 생성 후 검정 수행
        if len(self.x_cols) > 0:
            self.df['_group'] = self.df[self.x_cols].agg('-'.join, axis=1)
            groups = [g.values for _, g in self.df.groupby('_group')[self.y_col]]
            if len(groups) > 1:
                stat, p_val = stats.levene(*groups, center='median')
                self.assumption_results["Levene's"] = {
                    'Stat': stat, 'P-Value': p_val,
                    'Result': '등분산 만족' if p_val >= 0.05 else '등분산 위배'
                }
            self.df.drop(columns=['_group'], inplace=True)

    def perform_posthoc(self):
        # 유의미한 1차 주효과(Main Effect) 중 수준이 3개 이상인 항목에 대해 사후 검정
        for x in self.x_cols:
            idx = f"C({x}, Sum)"
            if idx in self.anova_table.index:
                pval = self.anova_table.loc[idx, 'PR(>F)']
                if pval < 0.05 and self.df[x].nunique() > 2:
                    tukey = pairwise_tukeyhsd(endog=self.df[self.y_col], groups=self.df[x], alpha=0.05)
                    summary = tukey.summary()
                    
                    # 결과를 HTML 테이블로 쉽게 렌더링하기 위해 데이터프레임화
                    data = summary.data[1:]
                    cols = summary.data[0]
                    self.posthoc_results[x] = pd.DataFrame(data, columns=cols)

    def generate_plots(self):
        # 1. 잔차 진단 그래프 (폭의 40% 컨셉, 한 줄에 2개)
        fig, axes = plt.subplots(1, 2, figsize=(9, 4))
        
        resid = self.final_model.resid
        fitted = self.final_model.fittedvalues
        
        # 정규확률도
        stats.probplot(resid, dist="norm", plot=axes[0])
        axes[0].set_title("잔차 정규확률도 (QQ-Plot)", fontsize=10)
        
        # 잔차 대 적합치
        axes[1].scatter(fitted, resid, alpha=0.6, edgecolors='k')
        axes[1].axhline(0, color='red', linestyle='--')
        axes[1].set_title("잔차 대 적합치 (Residuals vs Fitted)", fontsize=10)
        axes[1].set_xlabel("Fitted Values")
        axes[1].set_ylabel("Residuals")
        
        self.plots['diagnostics'] = fig_to_base64(fig)
        
        # 2. 주효과 상자 수염 그림 (Box Plot)
        for x in self.x_cols:
            fig, ax = plt.subplots(figsize=(6, 4))
            # 범주별 정렬 처리
            sorted_cats = sorted(self.df[x].unique())
            bplot = self.df.boxplot(column=self.y_col, by=x, ax=ax, grid=False, patch_artist=True)
            
            # 박스플롯 색상 블루 테마 적용
            for patch in ax.patches:
                patch.set_facecolor('#DBEAFE')
                patch.set_edgecolor('#1E3A8A')
                
            plt.title(f"{x} 수준별 {self.y_col} 분포", fontsize=10)
            plt.suptitle('')
            plt.xlabel(x)
            plt.ylabel(self.y_col)
            
            self.plots[f'boxplot_{x}'] = fig_to_base64(fig)


# ---------------------------------------------------------
# 4. HTML 보고서 생성 엔진 (Jinja2)
# ---------------------------------------------------------
def generate_html_report(analyzer):
    html_template = """
    <!DOCTYPE html>
    <html lang="ko">
    <head>
        <meta charset="UTF-8">
        <title>분산분석(ANOVA) 결과 보고서</title>
        <style>
            body { font-family: 'Malgun Gothic', sans-serif; background-color: #f0f4f8; margin: 0; padding: 20px; }
            .container { max-width: 210mm; margin: 0 auto; background-color: white; padding: 30px; box-shadow: 0 4px 6px rgba(0,0,0,0.1); border-top: 5px solid #1E3A8A; }
            h1 { font-size: 14pt; color: #1E3A8A; border-bottom: 2px solid #DBEAFE; padding-bottom: 10px; margin-bottom: 20px; }
            h2 { font-size: 12pt; color: #1E40AF; margin-top: 30px; border-left: 4px solid #3B82F6; padding-left: 10px; }
            h3 { font-size: 11pt; color: #2563EB; margin-top: 20px; }
            p, div { font-size: 10pt; line-height: 1.6; color: #333; }
            
            .table-container { width: 100%; overflow-x: auto; margin-bottom: 20px; }
            table { width: max-content; min-width: 80%; border-collapse: collapse; font-size: 10pt; margin: auto; }
            th, td { border: 1px solid #E5E7EB; padding: 8px 15px; text-align: center; }
            th { background-color: #DBEAFE; color: #1E3A8A; font-weight: bold; }
            tr:nth-child(even) { background-color: #F9FAFB; }
            
            .summary-box { background-color: #F3F4F6; padding: 15px; border-radius: 5px; margin-bottom: 20px; }
            .summary-box ul { margin: 0; padding-left: 20px; }
            .summary-box li { margin-bottom: 5px; }
            
            .img-container { text-align: center; margin: 20px 0; }
            img { max-width: 100%; height: auto; border: 1px solid #E5E7EB; border-radius: 5px; }
            .diag-img { max-width: 90%; }
        </style>
    </head>
    <body>
        <div class="container">
            <h1>분산분석(ANOVA) 종합 보고서</h1>
            
            <div class="summary-box">
                <ul>
                    <li><b>분석 일시:</b> {{ date }}</li>
                    <li><b>반응변수 (Y):</b> {{ y_col }}</li>
                    <li><b>분석 요인 (X):</b> {{ x_cols | join(', ') }}</li>
                    <li><b>유효 데이터 수:</b> {{ n_obs }}개 (결측치 제외)</li>
                </ul>
            </div>

            <h2>1. 통계적 가정 검정 (Assumption Checks)</h2>
            <div class="table-container">
                <table>
                    <tr>
                        <th>검정 항목</th>
                        <th>통계량 (Statistic)</th>
                        <th>P-Value</th>
                        <th>판정 결과</th>
                    </tr>
                    {% for key, val in assumptions.items() %}
                    <tr>
                        <td>{{ key }} Test</td>
                        <td>{{ format_stat(val['Stat']) }}</td>
                        <td>{{ format_p(val['P-Value']) }}</td>
                        <td style="font-weight: bold; color: {{ '#15803d' if '만족' in val['Result'] else '#b91c1c' }};">
                            {{ val['Result'] }}
                        </td>
                    </tr>
                    {% endfor %}
                </table>
            </div>

            <h2>2. 분산분석표 (ANOVA Table - Type III SS)</h2>
            <p>※ 계층구조 원칙(Model Hierarchy)에 기반하여 유의하지 않은 항목(P > 0.05)은 풀링(Pooling) 처리되었습니다.</p>
            <div class="table-container">
                <table>
                    <tr>
                        <th>Source (변동 요인)</th>
                        <th>Sum of Sq. (SS)</th>
                        <th>DF (자유도)</th>
                        <th>Mean Sq. (MS)</th>
                        <th>F-Value</th>
                        <th>P-Value (PR>F)</th>
                    </tr>
                    {% for row in anova.itertuples() %}
                    <tr>
                        <td>{{ row.Index | replace("C(", "") | replace(", Sum)", "") }}</td>
                        <td>{{ format_stat(row.sum_sq) }}</td>
                        <td>{{ format_stat(row.df) }}</td>
                        <td>{{ format_stat(row.sum_sq / row.df) if row.df > 0 else "-" }}</td>
                        <td>{{ format_stat(row.F) }}</td>
                        <td style="font-weight: bold; color: {{ '#b91c1c' if row[4] < 0.05 else '#333' }};">
                            {{ format_p(row[4]) }}
                        </td>
                    </tr>
                    {% endfor %}
                </table>
            </div>
            
            {% if posthoc %}
            <h2>3. 사후 검정 (Tukey HSD Post-hoc)</h2>
            <p>※ P-value < 0.05로 유의미하며 수준(Level)이 3개 이상인 요인에 대해서만 수행되었습니다.</p>
            {% for factor, ph_df in posthoc.items() %}
            <h3>▶ 요인 [ {{ factor }} ] 사후 검정</h3>
            <div class="table-container">
                <table>
                    <tr>
                        {% for col in ph_df.columns %}
                        <th>{{ col }}</th>
                        {% endfor %}
                    </tr>
                    {% for _, row in ph_df.iterrows() %}
                    <tr>
                        {% for val in row %}
                        <td>{{ format_p(val) if val is float and val < 1 else format_stat(val) if val is float else val }}</td>
                        {% endfor %}
                    </tr>
                    {% endfor %}
                </table>
            </div>
            {% endfor %}
            {% endif %}

            <h2>4. 잔차 진단 및 분포 시각화</h2>
            <h3>잔차 진단 그래프</h3>
            <div class="img-container">
                <img class="diag-img" src="data:image/png;base64,{{ plots['diagnostics'] }}" alt="잔차 진단 그래프">
            </div>
            
            <h3>요인별 주효과 시각화 (Box Plot)</h3>
            {% for factor in x_cols %}
            <div class="img-container">
                <img src="data:image/png;base64,{{ plots['boxplot_' + factor] }}" alt="{{ factor }} Box Plot">
            </div>
            {% endfor %}
            
        </div>
    </body>
    </html>
    """
    
    from jinja2 import Template
    template = Template(html_template)
    
    # anova_table에서 PR(>F) 컬럼 위치는 인덱스 제외하고 4번째 (sum_sq, df, F, PR(>F))
    html_content = template.render(
        date=datetime.now().strftime("%Y-%m-%d %H:%M"),
        y_col=analyzer.y_col,
        x_cols=analyzer.x_cols,
        n_obs=len(analyzer.df),
        assumptions=analyzer.assumption_results,
        anova=analyzer.anova_table,
        posthoc=analyzer.posthoc_results,
        plots=analyzer.plots,
        format_stat=format_stat,
        format_p=format_p
    )
    
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    filename = REPORT_DIR / f"anova_report_{timestamp}.html"
    
    with open(filename, 'w', encoding='utf-8') as f:
        f.write(html_content)
        
    return filename

# ---------------------------------------------------------
# 5. 메인 실행 블록
# ---------------------------------------------------------
def main():
    print("분산분석(ANOVA) 프로그램을 시작합니다...")
    
    # 1. 데이터 로드 (현재 폴더에서 첫 번째 엑셀 파일 찾기)
    excel_files = glob.glob(str(BASE_DIR / "*.xlsx"))
    if not excel_files:
        print("데이터 파일(.xlsx)을 찾을 수 없습니다. 프로그램을 종료합니다.")
        sys.exit(1)
        
    data_path = excel_files[0]
    print(f"데이터 파일 로드: {Path(data_path).name}")
    try:
        df = pd.read_excel(data_path)
    except Exception as e:
        print(f"엑셀 파일 읽기 실패: {e}")
        sys.exit(1)
        
    # 2. Tkinter UI 호출
    ui = AnovaUI(df.columns.tolist())
    y_col, x_cols = ui.get_selections()
    
    if not y_col or not x_cols:
        print("UI 설정이 완료되지 않아 분석을 종료합니다.")
        sys.exit(0)
        
    # 3. 분석 수행
    print(f"[{y_col}]을(를) 반응변수로 하여 모델링을 시작합니다...")
    analyzer = AnovaAnalyzer(df, y_col, x_cols)
    
    if not analyzer.x_cols:
        print("분석 가능한 유효 요인(수준 2개 이상)이 없습니다. 종료합니다.")
        sys.exit(0)
        
    print("계층구조를 반영한 N-way ANOVA 분석 중...")
    anova_result = analyzer.perform_hierarchical_anova()
    if anova_result is None:
        sys.exit(1)
        
    print("통계적 가정 검정 수행 중...")
    analyzer.perform_assumptions()
    
    print("사후 검정(Tukey HSD) 확인 중...")
    analyzer.perform_posthoc()
    
    print("그래프 시각화 및 HTML 보고서 생성 중...")
    analyzer.generate_plots()
    report_file = generate_html_report(analyzer)
    
    print(f"분석 완료! 보고서가 자동 실행됩니다: {report_file}")
    
    # 4. 웹 브라우저 자동 오픈
    webbrowser.open(f'file://{report_file.resolve()}')

if __name__ == "__main__":
    main()