# -*- coding: utf-8 -*-
"""
VOC 민원데이터 분석/시각화 오프라인 GUI
- 지원 포맷: XLSX(첫행 헤더), CSV(첫행 헤더, 인코딩 자동감지/수동선택)
- 한글 폰트: Windows 기본 'Malgun Gothic' 자동 적용
- 날짜 표준화: 등록일자(B), 계약일(X; 혼합형), 종납년월(Y; YYYYMM), 요청일(AQ), 답변일(AR), 설계사/지점장 경위서 제출일(AY/AZ)
- 핵심 분석:
  · 월별 민원 추이 (등록일자 기준)
  · VOC구분1(대내/대외*사고/일반) 비중
  · 대분류/중분류 TOP 항목
  · 민원관리지점/모집지점 TOP
  · 처리결과(수용/불수용) 비율 및 대분류별 수용률
  · 소요일 분포(또는 요청~답변 경과일 계산)
  · 통제가능 민원(CJ) 비율, 중복여부(N/Y)
- 산출물:
  · GUI 내 그래프(오프라인)
  · self-contained HTML 보고서(Plotly, 오프라인 단일 파일)
  · 전처리된 CSV 내보내기
- exe 빌드: PyInstaller 안내 하단 참조
"""

import os
import sys
import io
import re
import math
from datetime import datetime
from collections import OrderedDict

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# 데이터/시각화
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# 엑셀 엔진
# pip install openpyxl
# CSV 인코딩 감지(선택): pip install chardet
try:
    import chardet
    HAS_CHARDET = True
except Exception:
    HAS_CHARDET = False

# HTML 보고서(오프라인 단일 파일)
# pip install plotly
import plotly.graph_objs as go
from plotly.subplots import make_subplots
from plotly.offline import plot as plotly_offline_plot


# ---------- 한글 폰트 설정 ----------
def configure_korean_font():
    try:
        plt.rcParams["font.family"] = "Malgun Gothic"  # Windows 기본 한글 폰트
        plt.rcParams["axes.unicode_minus"] = False
    except Exception:
        # 폰트가 없더라도 실행은 계속 (Plotly HTML 보고서는 브라우저 폰트 사용)
        pass


# ---------- 컬럼 표준 정의 ----------
# 파일의 첫행이 아래 '한글 컬럼명'이어야 합니다. (대소문자/공백은 자동 정리)
REQUIRED_COLUMNS = [
    "등록일자", "접수채널", "VOC구분1", "VOC제목", "민원관리지점",
    "모집지점", "모집설계사ID", "모집설계사명", "대분류", "중분류",
    "소분류", "계약자명", "계약번호", "상품군", "상품코드",
    "상품명", "계약일", "종납년월", "횟수", "보험료",
    "경과월", "처리방법", "문제행동여부", "대외기관명", "불판유의계약여부",
    "중복여부", "요청일", "답변일", "처리결과1", "처리결과2",
    "설계사경위서제출일자", "지점장경위서제출일자", "소요일", "민원발생원인1",
    "민원발생원인2", "민원발생원인3", "사인코드", "급부코드", "통제가능 민원 분류"
]

# 실제 업무에서 일부 열이 비어있을 수 있어 '핵심 최소세트'를 지정해 경고 후 진행 가능하게 합니다.
MIN_CORE_COLUMNS = [
    "등록일자", "VOC구분1", "대분류", "중분류", "민원관리지점",
    "모집지점", "처리결과1", "요청일", "답변일", "소요일", "통제가능 민원 분류", "중복여부"
]


# ---------- 유틸: 문자열 정리 ----------
def normalize_colname(name: str) -> str:
    if not isinstance(name, str):
        return str(name)
    return re.sub(r"\s+", "", name.strip())  # 공백 제거


# ---------- CSV 인코딩 자동감지 ----------
def detect_encoding(file_path: str, default="utf-8-sig") -> str:
    if not os.path.isfile(file_path):
        return default
    if not HAS_CHARDET:
        # chardet 미설치 시 흔한 인코딩 시도
        # (나중에 read_csv에서 실패하면 UTF-8-SIG -> CP949 -> EUC-KR 순으로 재시도)
        return default
    with open(file_path, "rb") as f:
        raw = f.read(500000)  # 500KB 샘플
    result = chardet.detect(raw)
    enc = result.get("encoding") or default
    return enc


# ---------- 날짜 파서 ----------
def parse_mixed_date_series(s: pd.Series):
    """
    '2025-01-02', '20231025', '2025/01/02', '2025.01.02' 혼재 가능
    """
    def _parse_one(x):
        if pd.isna(x):
            return pd.NaT
        text = str(x).strip()
        if not text:
            return pd.NaT
        # 숫자만 8자리 (YYYYMMDD)
        if re.fullmatch(r"\d{8}", text):
            try:
                return datetime.strptime(text, "%Y%m%d")
            except Exception:
                return pd.NaT
        # 공통 구분자 -, /, .
        text_std = re.sub(r"[./]", "-", text)
        try:
            return pd.to_datetime(text_std, errors="coerce", format=None)
        except Exception:
            return pd.NaT

    return s.apply(_parse_one)


def parse_yyyymm_series(s: pd.Series):
    """
    'YYYYMM' -> 해당 월 1일로 변환 (시각화 편의)
    """
    def _parse_one(x):
        if pd.isna(x):
            return pd.NaT
        text = re.sub(r"\D", "", str(x)).strip()
        if not text:
            return pd.NaT
        if len(text) == 6:
            try:
                return datetime.strptime(text, "%Y%m")
            except Exception:
                return pd.NaT
        # 여분 포맷은 일반 파서
        try:
            return pd.to_datetime(text, errors="coerce")
        except Exception:
            return pd.NaT
    return s.apply(_parse_one)


# ---------- 전처리 ----------
def preprocess(df: pd.DataFrame):
    # 원본 컬럼명 트림/공백제거
    colmap = {c: re.sub(r"\s+", "", str(c)) for c in df.columns}
    df = df.rename(columns=colmap)

    # 한글 표준 컬럼과 매칭(공백 제거된 형태로 비교)
    normalized_required = [normalize_colname(c) for c in REQUIRED_COLUMNS]
    existing_norm = [normalize_colname(c) for c in df.columns]

    missing_all = []
    # 사용자 파일에 실제로 없는(정말 없어도 되는) 컬럼은 NaN으로 추가
    for std_name, norm_name in zip(REQUIRED_COLUMNS, normalized_required):
        if norm_name not in existing_norm:
            missing_all.append(std_name)
            # 완전 필수(MIN_CORE_COLUMNS)도 포함될 수 있으므로 일단 빈열 추가
            df[std_name] = np.nan
        else:
            # 표준 컬럼명으로 재명명 (시각화/로직에서 한글 표준명만 사용)
            real_name = df.columns[existing_norm.index(norm_name)]
            if real_name != std_name:
                df = df.rename(columns={real_name: std_name})

    # 날짜형 변환
    if "등록일자" in df.columns:
        df["등록일자_dt"] = parse_mixed_date_series(df["등록일자"])
    if "계약일" in df.columns:
        df["계약일_dt"] = parse_mixed_date_series(df["계약일"])
    if "종납년월" in df.columns:
        df["종납년월_dt"] = parse_yyyymm_series(df["종납년월"])
    if "요청일" in df.columns:
        df["요청일_dt"] = parse_mixed_date_series(df["요청일"])
    if "답변일" in df.columns:
        df["답변일_dt"] = parse_mixed_date_series(df["답변일"])
    if "설계사경위서제출일자" in df.columns:
        df["설계사경위서제출일자_dt"] = parse_mixed_date_series(df["설계사경위서제출일자"])
    if "지점장경위서제출일자" in df.columns:
        df["지점장경위서제출일자_dt"] = parse_mixed_date_series(df["지점장경위서제출일자"])

    # 소요일 수치화: 우선 '소요일'이 있으면 사용, 없거나 비정상이면 (답변일-요청일)
    def _to_num(x):
        try:
            if pd.isna(x):
                return np.nan
            if isinstance(x, str):
                x = x.strip()
                if x == "":
                    return np.nan
            return float(x)
        except Exception:
            return np.nan

    if "소요일" in df.columns:
        df["소요일_num"] = df["소요일"].apply(_to_num)
    else:
        df["소요일_num"] = np.nan

    # 요청/답변 기반 계산 보정
    if df["소요일_num"].isna().all() and ("요청일_dt" in df.columns and "답변일_dt" in df.columns):
        df["소요일_num"] = (df["답변일_dt"] - df["요청일_dt"]).dt.days

    # 처리결과1 정규화(수용/불수용/기타/결측)
    if "처리결과1" in df.columns:
        def _norm_result(x):
            s = str(x).strip() if not pd.isna(x) else ""
            if s == "":
                return "미기재"
            if "불수용" in s:
                return "불수용"
            if "수용" in s:
                return "수용"
            return s
        df["처리결과1_norm"] = df["처리결과1"].apply(_norm_result)

    # 통제가능 민원 분류 표준화 (결측/공란 처리)
    if "통제가능 민원 분류" in df.columns:
        df["통제가능_norm"] = df["통제가능 민원 분류"].fillna("미기재").replace({"": "미기재"})

    # 중복여부 표준화
    if "중복여부" in df.columns:
        df["중복여부_norm"] = df["중복여부"].fillna("미기재").replace({"": "미기재"})

    # 분석 경고(핵심 최소세트 누락)
    normalized_exist = [normalize_colname(c) for c in df.columns]
    missing_core = [c for c in MIN_CORE_COLUMNS if normalize_colname(c) not in normalized_exist]

    return df, missing_all, missing_core


# ---------- 간단 요약 지표 ----------
def make_kpis(df: pd.DataFrame):
    total = len(df)
    by_result = df["처리결과1_norm"].value_counts(dropna=False) if "처리결과1_norm" in df.columns else pd.Series(dtype=int)
    accept = int(by_result.get("수용", 0))
    reject = int(by_result.get("불수용", 0))
    accept_rate = (accept / total * 100.0) if total else 0.0
    dup_rate = None
    if "중복여부_norm" in df.columns:
        dup_rate = ( (df["중복여부_norm"] == "Y").sum() / total * 100.0 ) if total else 0.0
    ctrl_rate = None
    if "통제가능_norm" in df.columns:
        ctrl_rate = ( (df["통제가능_norm"].astype(str).str.contains("통제", na=False)).sum() / total * 100.0 ) if total else 0.0
    avg_days = None
    if "소요일_num" in df.columns:
        avg_days = float(df["소요일_num"].dropna().mean()) if df["소요일_num"].notna().any() else None

    return {
        "총 건수": total,
        "수용 건수": accept,
        "불수용 건수": reject,
        "수용률(%)": round(accept_rate, 2),
        "중복여부=Y 비율(%)": None if dup_rate is None else round(dup_rate, 2),
        "통제 가능 비율(%)": None if ctrl_rate is None else round(ctrl_rate, 2),
        "평균 소요일(일)": None if avg_days is None else round(avg_days, 2),
    }


# ---------- Matplotlib 차트 ----------
def plot_monthly_trend(ax, df: pd.DataFrame):
    ax.clear()
    if "등록일자_dt" not in df.columns:
        ax.text(0.5, 0.5, "등록일자 칼럼이 없어 월별 추이를 표시할 수 없습니다.", ha="center", va="center")
        return
    temp = df.dropna(subset=["등록일자_dt"]).copy()
    if temp.empty:
        ax.text(0.5, 0.5, "등록일자 데이터가 비어 있습니다.", ha="center", va="center")
        return
    temp["월"] = temp["등록일자_dt"].dt.to_period("M").dt.to_timestamp()
    line_all = temp.groupby("월").size().sort_index()
    ax.plot(line_all.index, line_all.values, marker="o", label="전체")

    # VOC구분1별(대내 사고/일반, 대외 사고/일반)
    if "VOC구분1" in temp.columns:
        for cat, g in temp.groupby("VOC구분1"):
            s = g.groupby("월").size().sort_index()
            ax.plot(s.index, s.values, marker="o", linestyle="--", label=str(cat))

    ax.set_title("월별 민원 추이 (등록일자 기준)")
    ax.set_xlabel("월")
    ax.set_ylabel("건수")
    ax.legend()
    ax.grid(True)


def plot_category_bar(ax, df: pd.DataFrame, col="대분류", topn=15):
    ax.clear()
    if col not in df.columns:
        ax.text(0.5, 0.5, f"'{col}' 칼럼 없음", ha="center", va="center")
        return
    vc = df[col].fillna("미기재").astype(str).str.strip().replace({"": "미기재"}).value_counts().head(topn)
    vc = vc.sort_values(ascending=True)
    ax.barh(vc.index, vc.values)
    ax.set_title(f"{col} 상위 {topn} 건수")
    ax.set_xlabel("건수")
    ax.set_ylabel(col)
    ax.grid(axis="x", linestyle="--", alpha=0.4)


def plot_branch_bar(ax, df: pd.DataFrame, col="민원관리지점", topn=20):
    plot_category_bar(ax, df, col=col, topn=topn)


def plot_acceptance(ax, df: pd.DataFrame):
    ax.clear()
    if "처리결과1_norm" not in df.columns:
        ax.text(0.5, 0.5, "처리결과1 칼럼 없음", ha="center", va="center")
        return
    vc = df["처리결과1_norm"].fillna("미기재").value_counts()
    labels = vc.index.tolist()
    values = vc.values.tolist()
    ax.pie(values, labels=labels, autopct="%1.1f%%", startangle=90)
    ax.set_title("처리결과 비율(수용/불수용/기타)")


def plot_acceptance_by_big(ax, df: pd.DataFrame):
    ax.clear()
    if "처리결과1_norm" not in df.columns or "대분류" not in df.columns:
        ax.text(0.5, 0.5, "대분류/처리결과 칼럼 부족", ha="center", va="center")
        return
    temp = df.copy()
    temp["대분류"] = temp["대분류"].fillna("미기재").astype(str).str.strip().replace({"": "미기재"})
    pv = pd.crosstab(temp["대분류"], temp["처리결과1_norm"], normalize="index") * 100
    # 수용률 기준 정렬
    if "수용" in pv.columns:
        pv = pv.sort_values(by="수용", ascending=False)
    pv = pv.round(1)
    # 상위 15개만
    pv = pv.head(15)
    pv.plot(kind="bar", stacked=True, ax=ax)
    ax.set_ylabel("비율(%)")
    ax.set_title("대분류별 처리결과 비율(상위 15)")
    ax.legend(loc="best")
    ax.grid(axis="y", linestyle="--", alpha=0.4)


def plot_days_hist(ax, df: pd.DataFrame):
    ax.clear()
    if "소요일_num" not in df.columns:
        ax.text(0.5, 0.5, "소요일(또는 요청~답변 경과일) 정보 없음", ha="center", va="center")
        return
    series = df["소요일_num"].dropna()
    if series.empty:
        ax.text(0.5, 0.5, "소요일 데이터가 비어 있습니다.", ha="center", va="center")
        return
    ax.hist(series, bins=20, edgecolor="black")
    ax.set_title("소요일 분포")
    ax.set_xlabel("일수")
    ax.set_ylabel("건수")
    ax.grid(axis="y", linestyle="--", alpha=0.4)


def plot_control_duplicate(ax, df: pd.DataFrame):
    ax.clear()
    labels = []
    values = []
    if "통제가능_norm" in df.columns:
        labels.append("통제가능(포함) 비율")
        v = (df["통제가능_norm"].astype(str).str.contains("통제", na=False).sum() / len(df) * 100.0) if len(df) else 0
        values.append(v)
    if "중복여부_norm" in df.columns:
        labels.append("중복여부=Y 비율")
        v = ((df["중복여부_norm"] == "Y").sum() / len(df) * 100.0) if len(df) else 0
        values.append(v)
    if not labels:
        ax.text(0.5, 0.5, "통제가능/중복여부 칼럼 없음", ha="center", va="center")
        return
    ax.bar(labels, values)
    ax.set_ylim(0, 100)
    ax.set_ylabel("비율(%)")
    ax.set_title("통제가능/중복여부 비율")
    ax.grid(axis="y", linestyle="--", alpha=0.4)


# ---------- HTML 보고서(Plotly, 오프라인 단일파일) ----------
def export_html_report(df: pd.DataFrame, out_path: str):
    import plotly.graph_objs as go
    import numpy as np
    import pandas as pd
    import re
    import io
    from datetime import datetime

    # 1) 개별 Figure 생성
    figs = []

    # KPI 테이블
    kpis = make_kpis(df)
    kpi_rows = [{"지표": k, "값": v if v is not None else "N/A"} for k, v in kpis.items()]
    kpi_table = go.Figure(data=[go.Table(
        header=dict(values=list(kpi_rows[0].keys()), fill_color="#e0e0e0", align='center'),
        cells=dict(values=[[r["지표"] for r in kpi_rows], [r["값"] for r in kpi_rows]], align='center')
    )])
    kpi_table.update_layout(title="핵심 KPI")
    figs.append(kpi_table)

    # 월별 추이
    if "등록일자_dt" in df.columns and df["등록일자_dt"].notna().any():
        temp = df.dropna(subset=["등록일자_dt"]).copy()
        temp["월"] = temp["등록일자_dt"].dt.to_period("M").dt.to_timestamp()
        s_all = temp.groupby("월").size().sort_index()
        fig1 = go.Figure()
        fig1.add_trace(go.Scatter(x=s_all.index, y=s_all.values, mode="lines+markers", name="전체"))
        if "VOC구분1" in temp.columns:
            for cat, g in temp.groupby("VOC구분1"):
                s = g.groupby("월").size().sort_index()
                fig1.add_trace(go.Scatter(x=s.index, y=s.values, mode="lines+markers", name=str(cat)))
        fig1.update_layout(title="월별 민원 추이 (등록일자 기준)", xaxis_title="월", yaxis_title="건수")
        figs.append(fig1)

    # 대분류/중분류/지점 TOP
    for col in ["대분류", "중분류", "민원관리지점", "모집지점"]:
        if col in df.columns:
            vc = df[col].fillna("미기재").astype(str).str.strip().replace({"": "미기재"}).value_counts().head(20)
            fig = go.Figure(go.Bar(x=vc.index.tolist(), y=vc.values.tolist()))
            fig.update_layout(title=f"{col} 상위 20", xaxis_title=col, yaxis_title="건수")
            figs.append(fig)

    # 처리결과 파이
    if "처리결과1_norm" in df.columns:
        vc = df["처리결과1_norm"].fillna("미기재").value_counts()
        fig = go.Figure(go.Pie(labels=vc.index.tolist(), values=vc.values.tolist(), hole=0.3))
        fig.update_layout(title="처리결과 비율(수용/불수용/기타)")
        figs.append(fig)

    # 대분류별 처리결과 비율(스택)
    if "처리결과1_norm" in df.columns and "대분류" in df.columns:
        temp = df.copy()
        temp["대분류"] = temp["대분류"].fillna("미기재").astype(str).str.strip().replace({"": "미기재"})
        pv = pd.crosstab(temp["대분류"], temp["처리결과1_norm"], normalize="index") * 100
        pv = pv.round(1)
        if not pv.empty:
            # 수용 컬럼이 있으면 수용률 기준 정렬
            by_col = "수용" if "수용" in pv.columns else pv.columns[0]
            pv = pv.sort_values(by=by_col, ascending=False).head(20)
            fig = go.Figure()
            for c in pv.columns:
                fig.add_trace(go.Bar(name=str(c), x=pv.index.tolist(), y=pv[c].tolist()))
            fig.update_layout(barmode="stack", title="대분류별 처리결과 비율(상위 20)", xaxis_title="대분류", yaxis_title="비율(%)")
            figs.append(fig)

    # 소요일 히스토그램
    if "소요일_num" in df.columns and df["소요일_num"].notna().any():
        fig = go.Figure(data=[go.Histogram(x=df["소요일_num"].dropna().tolist(), nbinsx=20)])
        fig.update_layout(title="소요일 분포", xaxis_title="일수", yaxis_title="건수")
        figs.append(fig)

    # 통제/중복 비율
    labels = []
    values = []
    if "통제가능_norm" in df.columns:
        labels.append("통제가능(포함) 비율")
        v = (df["통제가능_norm"].astype(str).str.contains("통제", na=False).sum() / len(df) * 100.0) if len(df) else 0
        values.append(v)
    if "중복여부_norm" in df.columns:
        labels.append("중복여부=Y 비율")
        v = ((df["중복여부_norm"] == "Y").sum() / len(df) * 100.0) if len(df) else 0
        values.append(v)
    if labels:
        fig = go.Figure(go.Bar(x=labels, y=values))
        fig.update_layout(title="통제가능/중복여부 비율", yaxis_title="비율(%)", xaxis_title="")
        figs.append(fig)

    # 2) plotly.js 인라인 확보 (가장 안정적인 방법)
    plotly_js = ""
    try:
        # 권장: plotly.offline.get_plotlyjs()
        from plotly.offline import get_plotlyjs
        plotly_js = get_plotlyjs()
    except Exception:
        # 차선: to_html(…, include_plotlyjs='inline')에서 스크립트 추출
        import plotly.io as pio
        dummy_html = pio.to_html(go.Figure(), include_plotlyjs='inline', full_html=False)
        # 첫 번째 <script>...</script> 블록만 추출
        m = re.search(r"(<script[^>]*>.*?</script>)", dummy_html, flags=re.S)
        plotly_js = m.group(1) if m else "<script></script>"

    # 3) 각 figure를 full_html=False + include_plotlyjs=False로 변환
    parts = []
    for i, fig in enumerate(figs, 1):
        html = fig.to_html(full_html=False, include_plotlyjs=False)
        parts.append(f"<h2>섹션 {i}</h2>\n{html}")

    # 4) 완성 HTML
    full_html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<title>VOC 민원 분석 보고서</title>
{f'<script type="text/javascript">{plotly_js}</script>' if not plotly_js.strip().startswith('<script') else plotly_js}
<style>
body {{ font-family: "Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans KR", sans-serif; }}
h1 {{ margin: 12px 0 4px; }}
h2 {{ margin: 24px 0 12px; }}
</style>
</head>
<body>
<h1>VOC 민원 분석 보고서</h1>
<p>생성 일시: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
<div id="content">
{''.join(parts)}
</div>
</body>
</html>"""

    with io.open(out_path, "w", encoding="utf-8") as f:
        f.write(full_html)



# ---------- GUI ----------
class VOCApp(tk.Tk):
    def __init__(self):
        super().__init__()
        configure_korean_font()
        self.title("VOC 민원데이터 분석/시각화 (오프라인)")
        self.geometry("1200x800")

        self.file_path = tk.StringVar()
        self.encoding_var = tk.StringVar(value="자동감지")
        self.sheet_var = tk.StringVar(value="(xlsx만)")  # 엑셀 시트 선택(옵션)
        self.df = None

        self.create_widgets()
        self.figure, self.ax = plt.subplots(figsize=(8, 6))
        self.canvas = FigureCanvasTkAgg(self.figure, master=self.right_frame)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def create_widgets(self):
        # 좌측 컨트롤 패널
        self.left_frame = ttk.Frame(self)
        self.left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=8, pady=8)

        # 파일 선택
        ttk.Label(self.left_frame, text="파일 선택 (XLSX / CSV)").pack(anchor="w", pady=(0, 4))
        file_frame = ttk.Frame(self.left_frame)
        file_frame.pack(fill=tk.X)
        ttk.Entry(file_frame, textvariable=self.file_path).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(file_frame, text="찾기...", command=self.browse_file).pack(side=tk.LEFT, padx=4)

        # 인코딩( CSV )
        ttk.Label(self.left_frame, text="CSV 인코딩").pack(anchor="w", pady=(12, 4))
        enc_combo = ttk.Combobox(self.left_frame, textvariable=self.encoding_var,
                                 values=["자동감지", "utf-8-sig", "cp949", "euc-kr", "utf-8"])
        enc_combo.pack(fill=tk.X)

        # 엑셀 시트(옵션)
        ttk.Label(self.left_frame, text="엑셀 시트명(옵션)").pack(anchor="w", pady=(12, 4))
        self.sheet_entry = ttk.Entry(self.left_frame, textvariable=self.sheet_var)
        self.sheet_entry.pack(fill=tk.X)

        # 동작 버튼
        ttk.Button(self.left_frame, text="데이터 불러오기", command=self.load_data).pack(fill=tk.X, pady=(16, 4))
        ttk.Button(self.left_frame, text="전처리/검증 실행", command=self.run_preprocess).pack(fill=tk.X, pady=4)
        ttk.Button(self.left_frame, text="HTML 보고서 내보내기", command=self.export_report).pack(fill=tk.X, pady=4)
        ttk.Button(self.left_frame, text="전처리 CSV 저장", command=self.save_clean_csv).pack(fill=tk.X, pady=4)

        ttk.Separator(self.left_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=12)

        # 차트 선택
        ttk.Label(self.left_frame, text="차트 선택").pack(anchor="w", pady=(8, 4))
        self.chart_var = tk.StringVar(value="월별 민원 추이")
        chart_list = [
            "월별 민원 추이",
            "대분류 TOP",
            "중분류 TOP",
            "민원관리지점 TOP",
            "모집지점 TOP",
            "처리결과(수용/불수용) 비율",
            "대분류별 처리결과 비율",
            "소요일 분포",
            "통제/중복 비율"
        ]
        self.chart_combo = ttk.Combobox(self.left_frame, textvariable=self.chart_var, values=chart_list, state="readonly")
        self.chart_combo.pack(fill=tk.X)
        ttk.Button(self.left_frame, text="차트 표시", command=self.draw_chart).pack(fill=tk.X, pady=(6, 4))

        ttk.Separator(self.left_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=12)

        # 미리보기
        ttk.Label(self.left_frame, text="데이터 미리보기(상위 100행)").pack(anchor="w", pady=(8, 4))
        self.preview = ttk.Treeview(self.left_frame, height=16, show="headings")
        self.preview.pack(fill=tk.BOTH, expand=False)
        self.preview_scroll = ttk.Scrollbar(self.left_frame, orient=tk.VERTICAL, command=self.preview.yview)
        self.preview.configure(yscrollcommand=self.preview_scroll.set)
        self.preview_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # 우측 차트 영역
        self.right_frame = ttk.Frame(self)
        self.right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="파일 선택",
            filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv"), ("All", "*.*")]
        )
        if path:
            self.file_path.set(path)

    def load_data(self):
        path = self.file_path.get().strip()
        if not path:
            messagebox.showwarning("알림", "파일을 선택하세요.")
            return

        try:
            if path.lower().endswith((".xlsx", ".xls")):
                sheet = self.sheet_var.get().strip()
                if sheet and sheet != "(xlsx만)":
                    df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl")
                else:
                    df = pd.read_excel(path, engine="openpyxl")
            elif path.lower().endswith(".csv"):
                enc = self.encoding_var.get()
                if enc == "자동감지":
                    enc = detect_encoding(path, default="utf-8-sig")
                # 순차 재시도
                tried = []
                def _try_read(_enc):
                    tried.append(_enc)
                    return pd.read_csv(path, encoding=_enc)
                try:
                    df = _try_read(enc)
                except Exception:
                    # 흔한 한글 인코딩 재시도
                    for cand in ["utf-8-sig", "cp949", "euc-kr", "utf-8"]:
                        if cand.lower() == enc.lower():
                            continue
                        try:
                            df = _try_read(cand)
                            break
                        except Exception:
                            df = None
                    if df is None:
                        raise
            else:
                messagebox.showerror("오류", "지원하지 않는 확장자입니다. (xlsx/csv)")
                return

            self.df = df.copy()
            self.refresh_preview(self.df)

            messagebox.showinfo("완료", "데이터를 불러왔습니다. '전처리/검증 실행'을 눌러주세요.")
        except Exception as e:
            messagebox.showerror("오류", f"데이터 불러오기 실패\n{e}")

    def run_preprocess(self):
        if self.df is None:
            messagebox.showwarning("알림", "먼저 데이터를 불러오세요.")
            return
        try:
            df2, missing_all, missing_core = preprocess(self.df.copy())
            self.df = df2
            self.refresh_preview(self.df)
            msg = "전처리/검증 완료\n"
            if missing_core:
                msg += f"\n[경고] 핵심 분석 최소세트 누락: {', '.join(missing_core)}"
            if missing_all:
                msg += f"\n[참고] 표준 정의에 없던 컬럼은 빈값으로 생성됨: {', '.join(missing_all)}"
            messagebox.showinfo("완료", msg)
        except Exception as e:
            messagebox.showerror("오류", f"전처리 중 오류\n{e}")

    def export_report(self):
        if self.df is None:
            messagebox.showwarning("알림", "먼저 데이터를 불러오세요.")
            return
        path = filedialog.asksaveasfilename(
            title="HTML 보고서 저장",
            defaultextension=".html",
            filetypes=[("HTML", "*.html")]
        )
        if not path:
            return
        try:
            export_html_report(self.df.copy(), path)
            messagebox.showinfo("완료", f"HTML 보고서가 저장되었습니다.\n{path}\n(오프라인 단일 파일, 브라우저로 열면 됩니다)")
            os.startfile(path) if os.name == "nt" else None
        except Exception as e:
            messagebox.showerror("오류", f"보고서 생성 실패\n{e}")

    def save_clean_csv(self):
        if self.df is None:
            messagebox.showwarning("알림", "먼저 데이터를 불러오세요.")
            return
        path = filedialog.asksaveasfilename(
            title="전처리 CSV 저장",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")]
        )
        if not path:
            return
        try:
            self.df.to_csv(path, index=False, encoding="utf-8-sig")
            messagebox.showinfo("완료", f"전처리 데이터가 저장되었습니다.\n{path}")
        except Exception as e:
            messagebox.showerror("오류", f"CSV 저장 실패\n{e}")

    def refresh_preview(self, df: pd.DataFrame):
        # preview 초기화
        for c in self.preview.get_children():
            self.preview.delete(c)
        self.preview["columns"] = list(df.columns)
        # 헤더
        for col in df.columns:
            self.preview.heading(col, text=col)
            self.preview.column(col, width=160, anchor="w")
        # 데이터(상위 100행)
        for _, row in df.head(100).iterrows():
            vals = [str(x) if not pd.isna(x) else "" for x in row.tolist()]
            self.preview.insert("", "end", values=vals)

    def draw_chart(self):
        if self.df is None:
            messagebox.showwarning("알림", "먼저 데이터를 불러오세요.")
            return
        chart = self.chart_var.get()
        try:
            if chart == "월별 민원 추이":
                plot_monthly_trend(self.ax, self.df)
            elif chart == "대분류 TOP":
                plot_category_bar(self.ax, self.df, col="대분류", topn=15)
            elif chart == "중분류 TOP":
                plot_category_bar(self.ax, self.df, col="중분류", topn=15)
            elif chart == "민원관리지점 TOP":
                plot_branch_bar(self.ax, self.df, col="민원관리지점", topn=20)
            elif chart == "모집지점 TOP":
                plot_branch_bar(self.ax, self.df, col="모집지점", topn=20)
            elif chart == "처리결과(수용/불수용) 비율":
                plot_acceptance(self.ax, self.df)
            elif chart == "대분류별 처리결과 비율":
                plot_acceptance_by_big(self.ax, self.df)
            elif chart == "소요일 분포":
                plot_days_hist(self.ax, self.df)
            elif chart == "통제/중복 비율":
                plot_control_duplicate(self.ax, self.df)
            else:
                self.ax.clear()
                self.ax.text(0.5, 0.5, "미지원 차트", ha="center", va="center")
            self.figure.tight_layout()
            self.canvas.draw()
        except Exception as e:
            messagebox.showerror("오류", f"차트 렌더링 실패\n{e}")


if __name__ == "__main__":
    app = VOCApp()
    app.mainloop()

