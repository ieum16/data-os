import warnings

warnings.filterwarnings("ignore", category=DeprecationWarning)

import base64
import cgi
import io
import json
import math
import os
import tempfile
import textwrap
import traceback
import urllib.request
import uuid
from dataclasses import dataclass, field
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

import pandas as pd
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image as PdfImage
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer


APP_TITLE = "데이터 인사이트 변환기"
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
MAX_REPORT_CHARTS = 3
DEFAULT_GEMINI_MODEL = "gemini-2.5-flash-lite"
BASE_DIR = Path(__file__).resolve().parent
FONT_DIR = BASE_DIR / "assets" / "fonts"
PRETENDARD_REGULAR = FONT_DIR / "Pretendard-Regular.ttf"
PRETENDARD_BOLD = FONT_DIR / "Pretendard-Bold.ttf"
PRETENDARD_REGULAR_WOFF2 = FONT_DIR / "Pretendard-Regular.woff2"
PRETENDARD_BOLD_WOFF2 = FONT_DIR / "Pretendard-Bold.woff2"
JOBS: dict[str, "JobState"] = {}


@dataclass
class DatasetProfile:
    columns: list[dict[str, Any]]
    row_count: int
    date_columns: list[str]
    numeric_columns: list[str]
    category_columns: list[str]
    metric_candidates: list[str]
    date_range: dict[str, str] | None
    missing_values: dict[str, int]


@dataclass
class ChartSpec:
    chart_type: str
    x: str | None
    y: str | None
    group: str | None
    title: str
    include_in_report: bool = False


@dataclass
class AnalysisResult:
    summary_cards: list[dict[str, str]]
    insights: list[str]
    recommendations: list[ChartSpec]


@dataclass
class ReportDraft:
    title: str
    summary: str
    insights: list[str]
    actions: list[str]
    chart_ids: list[str]


@dataclass
class JobState:
    dataframe: pd.DataFrame
    profile: DatasetProfile
    analysis: AnalysisResult
    charts: dict[str, dict[str, Any]] = field(default_factory=dict)
    report: ReportDraft | None = None
    files: dict[str, Path] = field(default_factory=dict)


def korean_font_path() -> str | None:
    candidates = [
        str(PRETENDARD_REGULAR),
    ]
    for path in candidates:
        if Path(path).exists():
            return path
    return None


FONT_PATH = korean_font_path()


def pil_font(size: int, bold: bool = False) -> ImageFont.ImageFont:
    font_path = str(PRETENDARD_BOLD if bold and PRETENDARD_BOLD.exists() else PRETENDARD_REGULAR)
    if Path(font_path).exists():
        try:
            return ImageFont.truetype(font_path, size=size)
        except Exception:
            pass
    return ImageFont.load_default()


def register_pdf_fonts() -> tuple[str, str]:
    if not PRETENDARD_REGULAR.exists() or not PRETENDARD_BOLD.exists():
        raise RuntimeError(
            "Pretendard 폰트 파일이 없습니다. assets/fonts/Pretendard-Regular.ttf와 "
            "assets/fonts/Pretendard-Bold.ttf를 확인해주세요."
        )
    try:
        pdfmetrics.registerFont(TTFont("Pretendard", str(PRETENDARD_REGULAR)))
    except Exception:
        pass
    try:
        pdfmetrics.registerFont(TTFont("Pretendard-Bold", str(PRETENDARD_BOLD)))
    except Exception:
        pass
    return "Pretendard", "Pretendard-Bold"


def safe_number(value: Any) -> float:
    try:
        if pd.isna(value):
            return 0.0
        return float(value)
    except Exception:
        return 0.0


def format_number(value: float) -> str:
    abs_value = abs(value)
    if abs_value >= 1_000_000_000:
        return f"{value / 1_000_000_000:.1f}B"
    if abs_value >= 1_000_000:
        return f"{value / 1_000_000:.1f}M"
    if abs_value >= 1_000:
        return f"{value:,.0f}"
    if abs_value >= 10:
        return f"{value:,.1f}"
    return f"{value:,.2f}"


def read_uploaded_file(filename: str, payload: bytes) -> pd.DataFrame:
    suffix = Path(filename).suffix.lower()
    if suffix == ".xlsx":
        return pd.read_excel(io.BytesIO(payload), engine="openpyxl")
    if suffix == ".csv":
        for encoding in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
            try:
                return pd.read_csv(io.BytesIO(payload), encoding=encoding)
            except UnicodeDecodeError:
                continue
        return pd.read_csv(io.BytesIO(payload))
    raise ValueError("CSV 또는 XLSX 파일만 업로드할 수 있습니다.")


def normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(column).strip() for column in df.columns]
    df = df.dropna(how="all")
    for column in df.columns:
        if df[column].dtype == object:
            numeric = pd.to_numeric(
                df[column].astype(str).str.replace(",", "", regex=False),
                errors="coerce",
            )
            if numeric.notna().mean() > 0.75:
                df[column] = numeric
                continue
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", UserWarning)
                parsed = pd.to_datetime(df[column], errors="coerce")
            if parsed.notna().mean() > 0.65:
                df[column] = parsed
    return df


def build_profile(df: pd.DataFrame) -> DatasetProfile:
    date_columns = [
        column for column in df.columns if pd.api.types.is_datetime64_any_dtype(df[column])
    ]
    numeric_columns = [
        column for column in df.columns if pd.api.types.is_numeric_dtype(df[column])
    ]
    category_columns = [
        column
        for column in df.columns
        if column not in date_columns
        and column not in numeric_columns
        and df[column].nunique(dropna=True) <= max(40, len(df) * 0.7)
    ]
    metric_keywords = (
        "매출",
        "sales",
        "revenue",
        "금액",
        "amount",
        "전환",
        "conversion",
        "성과",
        "kpi",
        "광고",
        "비용",
        "cost",
        "profit",
        "이익",
    )
    metric_candidates = [
        column
        for column in numeric_columns
        if any(keyword in column.lower() for keyword in metric_keywords)
    ]
    metric_candidates = metric_candidates or numeric_columns[:3]
    date_range = None
    if date_columns:
        primary = date_columns[0]
        valid_dates = df[primary].dropna()
        if not valid_dates.empty:
            date_range = {
                "column": primary,
                "start": valid_dates.min().strftime("%Y-%m-%d"),
                "end": valid_dates.max().strftime("%Y-%m-%d"),
            }
    columns = []
    for column in df.columns:
        if column in date_columns:
            kind = "date"
        elif column in numeric_columns:
            kind = "number"
        else:
            kind = "category"
        columns.append(
            {
                "name": column,
                "type": kind,
                "unique": int(df[column].nunique(dropna=True)),
                "missing": int(df[column].isna().sum()),
            }
        )
    return DatasetProfile(
        columns=columns,
        row_count=int(len(df)),
        date_columns=date_columns,
        numeric_columns=numeric_columns,
        category_columns=category_columns,
        metric_candidates=metric_candidates,
        date_range=date_range,
        missing_values={column: int(df[column].isna().sum()) for column in df.columns},
    )


def build_analysis(df: pd.DataFrame, profile: DatasetProfile) -> AnalysisResult:
    cards = [{"label": "행 수", "value": f"{profile.row_count:,}"}]
    metric = profile.metric_candidates[0] if profile.metric_candidates else None
    if metric:
        series = pd.to_numeric(df[metric], errors="coerce").dropna()
        if not series.empty:
            cards.extend(
                [
                    {"label": f"{metric} 합계", "value": format_number(series.sum())},
                    {"label": f"{metric} 평균", "value": format_number(series.mean())},
                    {"label": f"{metric} 최대", "value": format_number(series.max())},
                ]
            )
    if profile.date_range:
        cards.append(
            {
                "label": "기간",
                "value": f"{profile.date_range['start']} ~ {profile.date_range['end']}",
            }
        )

    insights = generate_rule_based_insights(df, profile)
    recommendations = recommend_charts(profile)
    return AnalysisResult(cards[:5], insights, recommendations)


def generate_rule_based_insights(df: pd.DataFrame, profile: DatasetProfile) -> list[str]:
    insights: list[str] = []
    metric = profile.metric_candidates[0] if profile.metric_candidates else None
    if metric:
        metric_series = pd.to_numeric(df[metric], errors="coerce")
        total = metric_series.sum()
        avg = metric_series.mean()
        insights.append(
            f"{metric} 합계는 {format_number(total)}이고 평균은 {format_number(avg)}입니다."
        )
        if profile.category_columns:
            category = profile.category_columns[0]
            grouped = (
                df.assign(_metric=metric_series)
                .groupby(category, dropna=True)["_metric"]
                .sum()
                .sort_values(ascending=False)
            )
            if not grouped.empty and total:
                top_name = str(grouped.index[0])
                share = grouped.iloc[0] / total * 100
                insights.append(
                    f"{category} 기준 최상위 항목은 {top_name}이며 전체 {metric}의 {share:.1f}%를 차지합니다."
                )
        if profile.date_columns:
            date_col = profile.date_columns[0]
            trend_df = df[[date_col, metric]].dropna().sort_values(date_col)
            if len(trend_df) >= 4:
                midpoint = len(trend_df) // 2
                first = pd.to_numeric(trend_df.iloc[:midpoint][metric], errors="coerce").sum()
                second = pd.to_numeric(trend_df.iloc[midpoint:][metric], errors="coerce").sum()
                if first:
                    change = (second - first) / abs(first) * 100
                    direction = "증가" if change >= 0 else "감소"
                    insights.append(
                        f"후반부 {metric}는 전반부 대비 {abs(change):.1f}% {direction}했습니다."
                    )
        std = metric_series.std()
        if std and not math.isnan(std):
            high = metric_series[metric_series > metric_series.mean() + 2 * std]
            if not high.empty:
                insights.append(
                    f"평균보다 크게 높은 {metric} 이상치 후보가 {len(high)}건 발견되었습니다."
                )
    if len(insights) < 3:
        insights.append(
            f"데이터에는 {len(profile.numeric_columns)}개 수치 컬럼과 {len(profile.category_columns)}개 분류 후보가 있습니다."
        )
    if len(insights) < 3:
        insights.append("추가 해석을 위해 기간 컬럼 또는 분류 컬럼을 함께 제공하면 분석 품질이 좋아집니다.")
    return insights[:3]


def recommend_charts(profile: DatasetProfile) -> list[ChartSpec]:
    metric = profile.metric_candidates[0] if profile.metric_candidates else None
    recommendations: list[ChartSpec] = []
    if profile.date_columns and metric:
        recommendations.append(
            ChartSpec("line", profile.date_columns[0], metric, None, f"{metric} 기간별 추이")
        )
    if profile.category_columns and metric:
        recommendations.append(
            ChartSpec(
                "bar",
                profile.category_columns[0],
                metric,
                None,
                f"{profile.category_columns[0]}별 {metric}",
            )
        )
        recommendations.append(
            ChartSpec(
                "pie",
                profile.category_columns[0],
                metric,
                None,
                f"{profile.category_columns[0]}별 {metric} 비중",
            )
        )
    if len(profile.numeric_columns) >= 2:
        recommendations.append(
            ChartSpec(
                "scatter",
                profile.numeric_columns[0],
                profile.numeric_columns[1],
                None,
                f"{profile.numeric_columns[0]} vs {profile.numeric_columns[1]}",
            )
        )
    if profile.date_columns and metric and profile.category_columns:
        recommendations.append(
            ChartSpec(
                "stacked_bar",
                profile.date_columns[0],
                metric,
                profile.category_columns[0],
                f"{profile.category_columns[0]}별 {metric} 누적 추이",
            )
        )
    return recommendations[:3]


def chart_spec_to_dict(spec: ChartSpec) -> dict[str, Any]:
    return {
        "chart_type": spec.chart_type,
        "x": spec.x,
        "y": spec.y,
        "group": spec.group,
        "title": spec.title,
        "include_in_report": spec.include_in_report,
    }


def chart_spec_from_dict(payload: dict[str, Any]) -> ChartSpec:
    return ChartSpec(
        chart_type=str(payload.get("chart_type") or "bar"),
        x=payload.get("x"),
        y=payload.get("y"),
        group=payload.get("group") or None,
        title=str(payload.get("title") or "차트"),
        include_in_report=bool(payload.get("include_in_report")),
    )


def aggregate_chart_data(df: pd.DataFrame, spec: ChartSpec) -> dict[str, Any]:
    if not spec.x or not spec.y:
        raise ValueError("X축과 Y축 컬럼을 선택해주세요.")
    if spec.x not in df.columns or spec.y not in df.columns:
        raise ValueError("선택한 컬럼이 데이터에 없습니다.")
    clean = df[[column for column in [spec.x, spec.y, spec.group] if column]].dropna()
    if clean.empty:
        raise ValueError("선택한 컬럼 조합에 표시할 데이터가 없습니다.")
    if spec.chart_type == "scatter":
        x_values = pd.to_numeric(clean[spec.x], errors="coerce")
        y_values = pd.to_numeric(clean[spec.y], errors="coerce")
        points = [
            (safe_number(x), safe_number(y))
            for x, y in zip(x_values, y_values)
            if not pd.isna(x) and not pd.isna(y)
        ][:300]
        return {"kind": "scatter", "points": points}

    work = clean.copy()
    work["_y"] = pd.to_numeric(work[spec.y], errors="coerce")
    work = work.dropna(subset=["_y"])
    if pd.api.types.is_datetime64_any_dtype(work[spec.x]):
        work["_x"] = work[spec.x].dt.to_period("M").dt.to_timestamp()
    else:
        work["_x"] = work[spec.x].astype(str)

    if spec.chart_type == "stacked_bar" and spec.group and spec.group in work.columns:
        pivot = (
            work.groupby(["_x", spec.group])["_y"]
            .sum()
            .reset_index()
            .pivot(index="_x", columns=spec.group, values="_y")
            .fillna(0)
        )
        pivot = pivot.sort_index().tail(10)
        return {
            "kind": "stacked",
            "labels": [format_label(label) for label in pivot.index.tolist()],
            "series": {
                str(column): [safe_number(value) for value in pivot[column].tolist()]
                for column in pivot.columns[:6]
            },
        }

    grouped = work.groupby("_x")["_y"].sum().sort_values(ascending=False)
    if spec.chart_type == "line" and pd.api.types.is_datetime64_any_dtype(work[spec.x]):
        grouped = work.groupby("_x")["_y"].sum().sort_index()
    grouped = grouped.head(12)
    return {
        "kind": "series",
        "labels": [format_label(label) for label in grouped.index.tolist()],
        "values": [safe_number(value) for value in grouped.tolist()],
    }


def format_label(value: Any) -> str:
    if isinstance(value, pd.Timestamp):
        return value.strftime("%Y-%m")
    return str(value)


def chart_summary(spec: ChartSpec, data: dict[str, Any]) -> str:
    if data["kind"] == "scatter":
        return f"{spec.x}와 {spec.y}의 관계를 {len(data['points'])}개 포인트로 표시했습니다."
    if data["kind"] == "stacked":
        return f"{spec.group} 그룹별 {spec.y} 누적 구성을 {len(data['labels'])}개 구간으로 표시했습니다."
    labels = data.get("labels", [])
    values = data.get("values", [])
    if values:
        max_idx = max(range(len(values)), key=lambda idx: values[idx])
        return f"가장 큰 항목은 {labels[max_idx]}이며 값은 {format_number(values[max_idx])}입니다."
    return "선택한 기준으로 차트를 생성했습니다."


def generate_chart_png(df: pd.DataFrame, spec: ChartSpec) -> tuple[bytes, str]:
    data = aggregate_chart_data(df, spec)
    image = Image.new("RGB", (1000, 620), "white")
    draw = ImageDraw.Draw(image)
    title_font = pil_font(30, True)
    label_font = pil_font(18)
    small_font = pil_font(15)
    colors_list = ["#2f66e8", "#14b8a6", "#f59e0b", "#ef4444", "#8b5cf6", "#64748b"]
    draw.text((48, 32), spec.title, fill="#182235", font=title_font)
    plot = (86, 110, 930, 520)
    if data["kind"] == "scatter":
        draw_axes(draw, plot)
        points = data["points"]
        xs = [p[0] for p in points] or [0]
        ys = [p[1] for p in points] or [0]
        xmin, xmax = min(xs), max(xs)
        ymin, ymax = min(ys), max(ys)
        for x, y in points:
            px = scale(x, xmin, xmax, plot[0], plot[2])
            py = scale(y, ymin, ymax, plot[3], plot[1])
            draw.ellipse((px - 4, py - 4, px + 4, py + 4), fill="#2f66e8")
        draw.text((plot[0], plot[3] + 28), str(spec.x), fill="#475569", font=label_font)
        draw.text((plot[0] - 42, plot[1] - 28), str(spec.y), fill="#475569", font=label_font)
    elif spec.chart_type == "pie":
        draw_pie_chart(draw, plot, data, colors_list, label_font, small_font)
    elif data["kind"] == "stacked":
        draw_stacked_bar_chart(draw, plot, data, colors_list, label_font, small_font)
    elif spec.chart_type == "line":
        draw_line_chart(draw, plot, data, label_font, small_font)
    else:
        draw_bar_chart(draw, plot, data, label_font, small_font)
    output = io.BytesIO()
    image.save(output, format="PNG")
    return output.getvalue(), chart_summary(spec, data)


def scale(value: float, min_value: float, max_value: float, out_min: float, out_max: float) -> float:
    if max_value == min_value:
        return (out_min + out_max) / 2
    return out_min + (value - min_value) / (max_value - min_value) * (out_max - out_min)


def draw_axes(draw: ImageDraw.ImageDraw, plot: tuple[int, int, int, int]) -> None:
    draw.line((plot[0], plot[1], plot[0], plot[3], plot[2], plot[3]), fill="#cbd5e1", width=2)
    for i in range(1, 5):
        y = plot[1] + (plot[3] - plot[1]) * i / 5
        draw.line((plot[0], y, plot[2], y), fill="#e2e8f0", width=1)


def draw_bar_chart(draw, plot, data, label_font, small_font):
    draw_axes(draw, plot)
    labels = data["labels"]
    values = data["values"]
    if not values:
        return
    max_value = max(values) or 1
    slot = (plot[2] - plot[0]) / len(values)
    for idx, value in enumerate(values):
        left = plot[0] + idx * slot + slot * 0.18
        right = plot[0] + (idx + 1) * slot - slot * 0.18
        top = scale(value, 0, max_value, plot[3], plot[1])
        draw.rounded_rectangle((left, top, right, plot[3]), radius=6, fill="#2f66e8")
        label = truncate(labels[idx], 10)
        draw.text((left, plot[3] + 12), label, fill="#475569", font=small_font)
    draw.text((plot[0], plot[1] - 26), format_number(max_value), fill="#64748b", font=small_font)


def draw_line_chart(draw, plot, data, label_font, small_font):
    draw_axes(draw, plot)
    labels = data["labels"]
    values = data["values"]
    if not values:
        return
    max_value = max(values) or 1
    min_value = min(0, min(values))
    points = []
    for idx, value in enumerate(values):
        x = scale(idx, 0, max(1, len(values) - 1), plot[0], plot[2])
        y = scale(value, min_value, max_value, plot[3], plot[1])
        points.append((x, y))
    if len(points) > 1:
        draw.line(points, fill="#2f66e8", width=4)
    for x, y in points:
        draw.ellipse((x - 5, y - 5, x + 5, y + 5), fill="#14b8a6")
    for idx, label in enumerate(labels):
        if idx % max(1, len(labels) // 6) == 0:
            x = scale(idx, 0, max(1, len(labels) - 1), plot[0], plot[2])
            draw.text((x - 25, plot[3] + 12), truncate(label, 8), fill="#475569", font=small_font)


def draw_pie_chart(draw, plot, data, colors_list, label_font, small_font):
    labels = data["labels"][:6]
    values = data["values"][:6]
    total = sum(values) or 1
    box = (plot[0] + 120, plot[1] + 10, plot[0] + 520, plot[1] + 410)
    start = -90
    for idx, value in enumerate(values):
        angle = value / total * 360
        draw.pieslice(box, start, start + angle, fill=colors_list[idx % len(colors_list)])
        start += angle
    legend_x = plot[0] + 580
    legend_y = plot[1] + 60
    for idx, (label, value) in enumerate(zip(labels, values)):
        y = legend_y + idx * 48
        draw.rectangle((legend_x, y, legend_x + 22, y + 22), fill=colors_list[idx % len(colors_list)])
        pct = value / total * 100
        draw.text(
            (legend_x + 34, y - 2),
            f"{truncate(label, 16)} {pct:.1f}%",
            fill="#182235",
            font=label_font,
        )


def draw_stacked_bar_chart(draw, plot, data, colors_list, label_font, small_font):
    draw_axes(draw, plot)
    labels = data["labels"]
    series = data["series"]
    totals = [sum(values[idx] for values in series.values()) for idx in range(len(labels))]
    max_total = max(totals) if totals else 1
    slot = (plot[2] - plot[0]) / max(1, len(labels))
    for idx, label in enumerate(labels):
        bottom = plot[3]
        left = plot[0] + idx * slot + slot * 0.2
        right = plot[0] + (idx + 1) * slot - slot * 0.2
        for s_idx, values in enumerate(series.values()):
            value = values[idx]
            height = (value / max_total) * (plot[3] - plot[1])
            top = bottom - height
            draw.rectangle((left, top, right, bottom), fill=colors_list[s_idx % len(colors_list)])
            bottom = top
        draw.text((left, plot[3] + 12), truncate(label, 8), fill="#475569", font=small_font)
    legend_x = plot[0]
    legend_y = plot[1] - 34
    for idx, name in enumerate(list(series.keys())[:6]):
        x = legend_x + idx * 130
        draw.rectangle((x, legend_y, x + 18, legend_y + 18), fill=colors_list[idx % len(colors_list)])
        draw.text((x + 24, legend_y - 2), truncate(name, 10), fill="#475569", font=small_font)


def truncate(value: str, limit: int) -> str:
    return value if len(value) <= limit else value[: limit - 1] + "…"


def make_chart(job: JobState, spec: ChartSpec) -> dict[str, Any]:
    png, summary = generate_chart_png(job.dataframe, spec)
    chart_id = uuid.uuid4().hex
    job.charts[chart_id] = {
        "id": chart_id,
        "spec": chart_spec_to_dict(spec),
        "png": png,
        "summary": summary,
    }
    return {
        "id": chart_id,
        "spec": chart_spec_to_dict(spec),
        "summary": summary,
        "image_url": f"/chart_image?id={{job_id}}&chart_id={chart_id}",
    }


def profile_to_dict(profile: DatasetProfile) -> dict[str, Any]:
    return {
        "columns": profile.columns,
        "row_count": profile.row_count,
        "date_columns": profile.date_columns,
        "numeric_columns": profile.numeric_columns,
        "category_columns": profile.category_columns,
        "metric_candidates": profile.metric_candidates,
        "date_range": profile.date_range,
        "missing_values": profile.missing_values,
    }


def analysis_to_dict(analysis: AnalysisResult) -> dict[str, Any]:
    return {
        "summary_cards": analysis.summary_cards,
        "insights": analysis.insights,
        "recommendations": [chart_spec_to_dict(spec) for spec in analysis.recommendations],
    }


def request_llm_report(
    profile: DatasetProfile,
    analysis: AnalysisResult,
    chart_summaries: list[str],
    api_key: str | None = None,
    model: str | None = None,
) -> dict[str, Any] | None:
    api_key = (api_key or os.environ.get("GEMINI_API_KEY") or "").strip()
    if not api_key:
        return None
    model = (model or os.environ.get("GEMINI_MODEL") or DEFAULT_GEMINI_MODEL).strip()
    prompt = json.dumps(
        {
            "task": "Write a concise Korean internal business report draft. Return JSON only.",
            "profile": profile_to_dict(profile),
            "summary_cards": analysis.summary_cards,
            "insights": analysis.insights,
            "chart_summaries": chart_summaries,
            "format": {
                "summary": "2 Korean sentences",
                "insights": "3 bullet strings",
                "actions": "3 concrete action strings",
            },
        },
        ensure_ascii=False,
    )
    payload = {
        "contents": [
            {
                "role": "user",
                "parts": [{"text": prompt}],
            }
        ],
        "generationConfig": {"responseMimeType": "application/json"},
    }
    request = urllib.request.Request(
        f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "x-goog-api-key": api_key,
            "Content-Type": "application/json",
        },
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=45) as response:
        data = json.loads(response.read().decode("utf-8"))
    text = extract_response_text(data)
    if not text:
        return None
    return json.loads(clean_json_text(text))


def clean_json_text(text: str) -> str:
    cleaned = text.strip()
    if cleaned.startswith("```"):
        cleaned = cleaned.strip("`").strip()
        if cleaned.startswith("json"):
            cleaned = cleaned[4:].strip()
    return cleaned


def extract_response_text(data: dict[str, Any]) -> str | None:
    if "output_text" in data:
        return data["output_text"]
    candidates = data.get("candidates", [])
    if candidates:
        parts = candidates[0].get("content", {}).get("parts", [])
        for part in parts:
            if part.get("text"):
                return part["text"]
    for item in data.get("output", []):
        for content in item.get("content", []):
            if content.get("type") in {"output_text", "text"} and content.get("text"):
                return content["text"]
    return None


def fallback_report(profile: DatasetProfile, analysis: AnalysisResult, chart_summaries: list[str]) -> dict[str, Any]:
    metric = profile.metric_candidates[0] if profile.metric_candidates else "핵심 지표"
    summary = (
        f"총 {profile.row_count:,}개 행을 기준으로 {metric} 중심의 성과 데이터를 분석했습니다. "
        "아래 인사이트와 선택 차트를 바탕으로 우선순위가 높은 개선 액션을 검토할 수 있습니다."
    )
    actions = [
        "상위 기여 항목의 공통 요인을 확인하고 다음 기간 운영 계획에 반영합니다.",
        "하위 항목은 원인 후보를 분리해 예산, 채널, 제품, 담당 구간별로 재점검합니다.",
        "이상치 후보는 원본 데이터를 확인한 뒤 반복 가능한 성장 신호인지 일회성 이벤트인지 구분합니다.",
    ]
    if chart_summaries:
        actions[0] = f"선택 차트에서 확인된 패턴을 우선 검토합니다: {chart_summaries[0]}"
    return {"summary": summary, "insights": analysis.insights, "actions": actions}


def normalize_report_payload(
    payload: Any,
    fallback: dict[str, Any],
) -> dict[str, Any]:
    if not isinstance(payload, dict):
        payload = {}
    if isinstance(payload.get("report"), dict):
        payload = payload["report"]

    summary = payload.get("summary") or payload.get("요약") or fallback["summary"]
    insights = payload.get("insights") or payload.get("핵심 인사이트") or fallback["insights"]
    actions = payload.get("actions") or payload.get("recommended_actions") or payload.get("권장 액션") or fallback["actions"]

    if not isinstance(insights, list):
        insights = [str(insights)] if insights else []
    if not isinstance(actions, list):
        actions = [str(actions)] if actions else []

    normalized = {
        "summary": str(summary),
        "insights": [str(item) for item in insights if str(item).strip()][:3],
        "actions": [str(item) for item in actions if str(item).strip()][:3],
    }
    while len(normalized["insights"]) < 3:
        normalized["insights"].append(fallback["insights"][len(normalized["insights"])])
    while len(normalized["actions"]) < 3:
        normalized["actions"].append(fallback["actions"][len(normalized["actions"])])
    return normalized


def build_report(
    job_id: str,
    chart_ids: list[str],
    gemini_api_key: str | None = None,
    gemini_model: str | None = None,
) -> dict[str, Any]:
    job = get_job(job_id)
    selected_ids = [chart_id for chart_id in chart_ids if chart_id in job.charts][:MAX_REPORT_CHARTS]
    chart_summaries = [job.charts[chart_id]["summary"] for chart_id in selected_ids]
    fallback_payload = fallback_report(job.profile, job.analysis, chart_summaries)
    try:
        draft_payload = request_llm_report(
            job.profile,
            job.analysis,
            chart_summaries,
            api_key=gemini_api_key,
            model=gemini_model,
        )
        ai_used = draft_payload is not None
    except Exception:
        draft_payload = None
        ai_used = False
    draft_payload = normalize_report_payload(draft_payload, fallback_payload)
    report = ReportDraft(
        title="데이터 인사이트 보고서",
        summary=draft_payload["summary"],
        insights=draft_payload["insights"][:3],
        actions=draft_payload["actions"][:3],
        chart_ids=selected_ids,
    )
    job.report = report
    job.files["docx"] = create_docx_report(job)
    job.files["pdf"] = create_pdf_report(job)
    return {
        "ai_used": ai_used,
        "report": {
            "title": report.title,
            "summary": report.summary,
            "insights": report.insights,
            "actions": report.actions,
            "chart_ids": report.chart_ids,
        },
        "downloads": {
            "docx": f"/download/docx?id={job_id}",
            "pdf": f"/download/pdf?id={job_id}",
        },
    }


def create_docx_report(job: JobState) -> Path:
    assert job.report
    doc = Document()
    for style_name in ("Normal", "Title", "Heading 1", "Heading 2", "List Bullet", "List Number"):
        if style_name in doc.styles:
            doc.styles[style_name].font.name = "Pretendard"
            doc.styles[style_name]._element.rPr.rFonts.set(qn("w:eastAsia"), "Pretendard")
    doc.add_heading(job.report.title, level=0)
    doc.add_paragraph(f"생성일: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    doc.add_heading("요약", level=1)
    doc.add_paragraph(job.report.summary)
    doc.add_heading("핵심 수치", level=1)
    for card in job.analysis.summary_cards:
        doc.add_paragraph(f"{card['label']}: {card['value']}", style="List Bullet")
    doc.add_heading("핵심 인사이트", level=1)
    for insight in job.report.insights:
        doc.add_paragraph(insight, style="List Number")
    if job.report.chart_ids:
        doc.add_heading("선택 차트", level=1)
        for chart_id in job.report.chart_ids:
            chart = job.charts[chart_id]
            image_path = write_temp_png(chart["png"])
            doc.add_paragraph(chart["spec"]["title"])
            doc.add_picture(str(image_path), width=Inches(6.4))
            doc.add_paragraph(chart["summary"])
    doc.add_heading("권장 액션", level=1)
    for action in job.report.actions:
        doc.add_paragraph(action, style="List Bullet")
    output = Path(tempfile.gettempdir()) / f"insight-report-{uuid.uuid4().hex}.docx"
    doc.save(output)
    return output


def create_pdf_report(job: JobState) -> Path:
    assert job.report
    regular_font, bold_font = register_pdf_fonts()
    output = Path(tempfile.gettempdir()) / f"insight-report-{uuid.uuid4().hex}.pdf"
    doc = SimpleDocTemplate(str(output), pagesize=A4, rightMargin=18 * mm, leftMargin=18 * mm)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="KTitle", fontName=bold_font, fontSize=22, leading=28, spaceAfter=10))
    styles.add(ParagraphStyle(name="KHeading", fontName=bold_font, fontSize=14, leading=18, spaceBefore=10, spaceAfter=8, textColor=colors.HexColor("#182235")))
    styles.add(ParagraphStyle(name="KBody", fontName=regular_font, fontSize=10.5, leading=16))
    story = [
        Paragraph(job.report.title, styles["KTitle"]),
        Paragraph(f"생성일: {datetime.now().strftime('%Y-%m-%d %H:%M')}", styles["KBody"]),
        Spacer(1, 6),
        Paragraph("요약", styles["KHeading"]),
        Paragraph(escape_html(job.report.summary), styles["KBody"]),
        Paragraph("핵심 수치", styles["KHeading"]),
    ]
    for card in job.analysis.summary_cards:
        story.append(Paragraph(escape_html(f"- {card['label']}: {card['value']}"), styles["KBody"]))
    story.append(Paragraph("핵심 인사이트", styles["KHeading"]))
    for idx, insight in enumerate(job.report.insights, start=1):
        story.append(Paragraph(escape_html(f"{idx}. {insight}"), styles["KBody"]))
    if job.report.chart_ids:
        story.append(Paragraph("선택 차트", styles["KHeading"]))
        for chart_id in job.report.chart_ids:
            chart = job.charts[chart_id]
            image_path = write_temp_png(chart["png"])
            story.append(Paragraph(escape_html(chart["spec"]["title"]), styles["KBody"]))
            story.append(PdfImage(str(image_path), width=165 * mm, height=102 * mm))
            story.append(Paragraph(escape_html(chart["summary"]), styles["KBody"]))
            story.append(Spacer(1, 6))
    story.append(Paragraph("권장 액션", styles["KHeading"]))
    for action in job.report.actions:
        story.append(Paragraph(escape_html(f"- {action}"), styles["KBody"]))
    doc.build(story)
    return output


def write_temp_png(png: bytes) -> Path:
    path = Path(tempfile.gettempdir()) / f"chart-{uuid.uuid4().hex}.png"
    path.write_bytes(png)
    return path


def escape_html(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\n", "<br/>")
    )


def get_job(job_id: str) -> JobState:
    if job_id not in JOBS:
        raise ValueError("분석 세션을 찾을 수 없습니다. 파일을 다시 업로드해주세요.")
    return JOBS[job_id]


def analyze_upload(filename: str, payload: bytes) -> dict[str, Any]:
    if len(payload) > MAX_UPLOAD_BYTES:
        raise ValueError("업로드 파일은 20MB 이하만 지원합니다.")
    df = normalize_dataframe(read_uploaded_file(filename, payload))
    if df.empty:
        raise ValueError("분석할 행이 없습니다.")
    profile = build_profile(df)
    analysis = build_analysis(df, profile)
    job_id = uuid.uuid4().hex
    job = JobState(df, profile, analysis)
    JOBS[job_id] = job
    recommendation_charts = []
    for spec in analysis.recommendations:
        try:
            chart = make_chart(job, spec)
            chart["image_url"] = chart["image_url"].format(job_id=job_id)
            recommendation_charts.append(chart)
        except Exception:
            continue
    return {
        "job_id": job_id,
        "profile": profile_to_dict(profile),
        "analysis": analysis_to_dict(analysis),
        "charts": recommendation_charts,
    }


HTML = r"""<!doctype html>
<html lang="ko">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>데이터 인사이트 변환기</title>
  <style>
    @font-face {
      font-family: "Pretendard";
      src: url("/font/Pretendard-Regular.woff2") format("woff2");
      font-weight: 400;
      font-style: normal;
      font-display: swap;
    }
    @font-face {
      font-family: "Pretendard";
      src: url("/font/Pretendard-Bold.woff2") format("woff2");
      font-weight: 700;
      font-style: normal;
      font-display: swap;
    }
    :root {
      color-scheme: light;
      --ink: #182235;
      --muted: #667085;
      --line: #d9dee8;
      --blue: #2f66e8;
      --teal: #14b8a6;
      --bg: #f7f8fb;
      --panel: #ffffff;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "Pretendard", sans-serif;
      color: var(--ink);
      background: var(--bg);
    }
    header {
      padding: 28px 32px 20px;
      border-bottom: 1px solid var(--line);
      background: #fff;
    }
    h1 { margin: 0 0 6px; font-size: 28px; letter-spacing: 0; }
    h2 { margin: 0 0 14px; font-size: 20px; letter-spacing: 0; }
    h3 { margin: 0 0 8px; font-size: 16px; letter-spacing: 0; }
    p { margin: 0; color: var(--muted); line-height: 1.55; }
    main {
      display: grid;
      gap: 18px;
      padding: 22px;
      max-width: 1240px;
      margin: 0 auto;
    }
    section, .card {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 18px;
    }
    .upload-box {
      display: grid;
      grid-template-columns: minmax(0, 1fr) auto;
      gap: 12px;
      align-items: center;
    }
    .api-box {
      display: grid;
      grid-template-columns: minmax(220px, 1.2fr) minmax(160px, 0.6fr) auto;
      gap: 12px;
      align-items: end;
    }
    input, select, button {
      font: inherit;
      min-height: 40px;
    }
    input[type=file], input[type=password] {
      width: 100%;
      padding: 9px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
    }
    button {
      border: 0;
      border-radius: 8px;
      padding: 0 16px;
      background: var(--blue);
      color: #fff;
      font-weight: 700;
      cursor: pointer;
    }
    button.secondary {
      background: #eef3ff;
      color: var(--blue);
      border: 1px solid #c9d8ff;
    }
    button:disabled {
      opacity: 0.5;
      cursor: not-allowed;
    }
    .grid {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 12px;
    }
    .metric {
      border-left: 4px solid var(--blue);
      padding: 12px;
      background: #f9fbff;
      border-radius: 8px;
    }
    .metric strong { display: block; font-size: 18px; margin-top: 5px; }
    .layout {
      display: grid;
      grid-template-columns: 320px minmax(0, 1fr);
      gap: 18px;
    }
    label { display: block; margin-bottom: 6px; font-size: 13px; color: var(--muted); font-weight: 700; }
    select, input[type=text], input[type=password] {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 8px 10px;
      background: #fff;
    }
    .form-grid {
      display: grid;
      gap: 12px;
    }
    .charts {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 14px;
    }
    .chart-card img {
      width: 100%;
      aspect-ratio: 1000 / 620;
      object-fit: contain;
      border: 1px solid var(--line);
      border-radius: 6px;
      background: #fff;
    }
    .chart-card .top {
      display: flex;
      justify-content: space-between;
      gap: 10px;
      align-items: start;
      margin-bottom: 10px;
    }
    .include {
      white-space: nowrap;
      font-size: 13px;
      color: var(--muted);
      font-weight: 700;
    }
    ul { margin: 8px 0 0; padding-left: 20px; color: var(--ink); line-height: 1.55; }
    .hidden { display: none; }
    .status {
      min-height: 22px;
      color: var(--muted);
      font-size: 14px;
    }
    .downloads {
      display: flex;
      gap: 10px;
      flex-wrap: wrap;
    }
    .downloads a {
      display: inline-flex;
      align-items: center;
      min-height: 40px;
      padding: 0 14px;
      border-radius: 8px;
      background: var(--teal);
      color: #fff;
      text-decoration: none;
      font-weight: 800;
    }
    .saved-pill {
      display: inline-flex;
      align-items: center;
      min-height: 26px;
      padding: 0 9px;
      border-radius: 999px;
      background: #e9fbf7;
      color: #0f766e;
      font-size: 13px;
      font-weight: 700;
    }
    @media (max-width: 860px) {
      .upload-box, .api-box, .layout, .charts, .grid { grid-template-columns: 1fr; }
      header { padding: 22px 18px 16px; }
      main { padding: 14px; }
    }
  </style>
</head>
<body>
  <header>
    <h1>데이터 인사이트 변환기</h1>
    <p>엑셀/CSV를 업로드하면 핵심 인사이트 3개, 선택형 차트, 보고서 파일을 한 번에 만듭니다.</p>
  </header>
  <main>
    <section>
      <h2>Gemini API 설정</h2>
      <div class="api-box">
        <div>
          <label for="geminiApiKey">API 키</label>
          <input id="geminiApiKey" type="password" placeholder="Gemini API 키를 입력하세요" autocomplete="off" />
        </div>
        <div>
          <label for="geminiModel">모델</label>
          <input id="geminiModel" type="text" value="gemini-2.5-flash-lite" />
        </div>
        <button id="saveApiButton" type="button" class="secondary">키 적용</button>
      </div>
      <p id="apiStatus" class="status">키는 이 브라우저 세션에만 보관되고 보고서 생성 요청 때만 사용됩니다.</p>
    </section>

    <section>
      <h2>데이터 업로드</h2>
      <form id="uploadForm" class="upload-box">
        <input id="fileInput" type="file" name="file" accept=".csv,.xlsx" required />
        <button id="uploadButton" type="submit">분석 시작</button>
      </form>
      <p id="status" class="status"></p>
    </section>

    <section id="summarySection" class="hidden">
      <h2>분석 결과</h2>
      <div id="metrics" class="grid"></div>
      <h3 style="margin-top:18px;">핵심 인사이트</h3>
      <ul id="insights"></ul>
    </section>

    <section id="visualSection" class="hidden">
      <h2>시각화 코너</h2>
      <div class="layout">
        <div class="card">
          <h3>차트 만들기</h3>
          <div class="form-grid">
            <div>
              <label for="chartType">차트 종류</label>
              <select id="chartType">
                <option value="line">선</option>
                <option value="bar">막대</option>
                <option value="stacked_bar">누적 막대</option>
                <option value="pie">파이/도넛</option>
                <option value="scatter">산점도</option>
              </select>
            </div>
            <div>
              <label for="xColumn">X축</label>
              <select id="xColumn"></select>
            </div>
            <div>
              <label for="yColumn">Y축</label>
              <select id="yColumn"></select>
            </div>
            <div>
              <label for="groupColumn">분류/그룹</label>
              <select id="groupColumn"></select>
            </div>
            <div>
              <label for="chartTitle">차트 제목</label>
              <input id="chartTitle" type="text" />
            </div>
            <button id="createChartButton" type="button">차트 생성</button>
          </div>
        </div>
        <div>
          <p style="margin-bottom:12px;">추천 차트와 직접 생성한 차트 중 최대 3개를 보고서에 포함할 수 있습니다.</p>
          <div id="charts" class="charts"></div>
        </div>
      </div>
    </section>

    <section id="reportSection" class="hidden">
      <h2>보고서 출력</h2>
      <p style="margin-bottom:12px;">선택한 차트와 분석 결과를 바탕으로 내부 의사결정자용 보고서 초안을 생성합니다.</p>
      <button id="reportButton" type="button">보고서 생성</button>
      <p id="reportStatus" class="status"></p>
      <div id="reportPreview" class="hidden">
        <h3>보고서 미리보기</h3>
        <p id="reportSummary"></p>
        <ul id="reportActions"></ul>
        <div id="downloads" class="downloads"></div>
      </div>
    </section>
  </main>
  <script>
    let jobId = null;
    let profile = null;
    let selectedCharts = new Set();
    let geminiApiKey = sessionStorage.getItem("geminiApiKey") || "";
    let geminiModel = sessionStorage.getItem("geminiModel") || "gemini-2.5-flash-lite";
    const charts = document.getElementById("charts");
    const statusEl = document.getElementById("status");
    document.getElementById("geminiApiKey").value = geminiApiKey;
    document.getElementById("geminiModel").value = geminiModel;
    refreshApiStatus();

    document.getElementById("saveApiButton").addEventListener("click", () => {
      geminiApiKey = document.getElementById("geminiApiKey").value.trim();
      geminiModel = document.getElementById("geminiModel").value.trim() || "gemini-2.5-flash-lite";
      if (geminiApiKey) {
        sessionStorage.setItem("geminiApiKey", geminiApiKey);
      } else {
        sessionStorage.removeItem("geminiApiKey");
      }
      sessionStorage.setItem("geminiModel", geminiModel);
      refreshApiStatus();
    });

    document.getElementById("uploadForm").addEventListener("submit", async (event) => {
      event.preventDefault();
      const file = document.getElementById("fileInput").files[0];
      if (!file) return;
      const body = new FormData();
      body.append("file", file);
      setStatus("분석 중입니다...");
      document.getElementById("uploadButton").disabled = true;
      try {
        const response = await fetch("/analyze", { method: "POST", body });
        const data = await parseResponse(response);
        jobId = data.job_id;
        profile = data.profile;
        selectedCharts = new Set();
        renderSummary(data.analysis);
        renderControls(profile);
        charts.innerHTML = "";
        data.charts.forEach(addChartCard);
        document.getElementById("summarySection").classList.remove("hidden");
        document.getElementById("visualSection").classList.remove("hidden");
        document.getElementById("reportSection").classList.remove("hidden");
        setStatus("분석이 완료되었습니다.");
      } catch (error) {
        setStatus(error.message);
      } finally {
        document.getElementById("uploadButton").disabled = false;
      }
    });

    document.getElementById("createChartButton").addEventListener("click", async () => {
      if (!jobId) return;
      const payload = {
        job_id: jobId,
        chart_type: value("chartType"),
        x: value("xColumn"),
        y: value("yColumn"),
        group: value("groupColumn"),
        title: value("chartTitle") || "사용자 선택 차트"
      };
      setStatus("차트를 생성하는 중입니다...");
      try {
        const response = await fetch("/chart", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload)
        });
        const chart = await parseResponse(response);
        addChartCard(chart);
        setStatus("차트를 추가했습니다.");
      } catch (error) {
        setStatus(error.message);
      }
    });

    document.getElementById("reportButton").addEventListener("click", async () => {
      if (!jobId) return;
      const chartIds = Array.from(selectedCharts).slice(0, 3);
      document.getElementById("reportStatus").textContent = "보고서를 생성하는 중입니다...";
      try {
        const response = await fetch("/report", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            job_id: jobId,
            chart_ids: chartIds,
            gemini_api_key: geminiApiKey,
            gemini_model: geminiModel
          })
        });
        const data = await parseResponse(response);
        renderReport(data);
      } catch (error) {
        document.getElementById("reportStatus").textContent = error.message;
      }
    });

    function renderSummary(analysis) {
      document.getElementById("metrics").innerHTML = analysis.summary_cards.map(card => `
        <div class="metric"><span>${escapeHtml(card.label)}</span><strong>${escapeHtml(card.value)}</strong></div>
      `).join("");
      document.getElementById("insights").innerHTML = analysis.insights.map(item => `<li>${escapeHtml(item)}</li>`).join("");
    }

    function renderControls(profile) {
      fillSelect("xColumn", profile.columns.map(c => c.name), profile.date_columns[0] || profile.category_columns[0] || profile.columns[0]?.name);
      fillSelect("yColumn", profile.numeric_columns, profile.metric_candidates[0] || profile.numeric_columns[0]);
      fillSelect("groupColumn", ["", ...profile.category_columns], "");
      document.getElementById("chartTitle").value = "선택 차트";
    }

    function fillSelect(id, values, selected) {
      const select = document.getElementById(id);
      select.innerHTML = values.map(item => `<option value="${escapeAttr(item)}">${item || "없음"}</option>`).join("");
      if (selected !== undefined && selected !== null) select.value = selected;
    }

    function addChartCard(chart) {
      const div = document.createElement("div");
      div.className = "card chart-card";
      div.dataset.chartId = chart.id;
      div.innerHTML = `
        <div class="top">
          <div>
            <h3>${escapeHtml(chart.spec.title)}</h3>
            <p>${escapeHtml(chart.summary)}</p>
          </div>
          <label class="include">
            <input type="checkbox" data-chart-id="${escapeAttr(chart.id)}" />
            보고서 포함
          </label>
        </div>
        <img src="${chart.image_url}" alt="${escapeAttr(chart.spec.title)}" />
      `;
      div.querySelector("input").addEventListener("change", (event) => {
        const id = event.target.dataset.chartId;
        if (event.target.checked) {
          if (selectedCharts.size >= 3) {
            event.target.checked = false;
            setStatus("보고서에는 차트를 최대 3개까지만 포함할 수 있습니다.");
            return;
          }
          selectedCharts.add(id);
        } else {
          selectedCharts.delete(id);
        }
      });
      charts.prepend(div);
    }

    function renderReport(data) {
      document.getElementById("reportStatus").textContent = data.ai_used
        ? "Gemini 문장 생성까지 완료되었습니다."
        : "Gemini 키가 없거나 호출에 실패해 기본 보고서로 생성했습니다.";
      document.getElementById("reportPreview").classList.remove("hidden");
      document.getElementById("reportSummary").textContent = data.report.summary;
      document.getElementById("reportActions").innerHTML = data.report.actions.map(item => `<li>${escapeHtml(item)}</li>`).join("");
      document.getElementById("downloads").innerHTML = `
        <a href="${data.downloads.docx}">DOCX 다운로드</a>
        <a href="${data.downloads.pdf}">PDF 다운로드</a>
      `;
    }

    async function parseResponse(response) {
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || "요청을 처리하지 못했습니다.");
      return data;
    }

    function value(id) { return document.getElementById(id).value || null; }
    function setStatus(message) { statusEl.textContent = message; }
    function refreshApiStatus() {
      document.getElementById("apiStatus").innerHTML = geminiApiKey
        ? `<span class="saved-pill">Gemini 키 적용됨</span> ${escapeHtml(geminiModel)} 모델로 보고서를 생성합니다.`
        : "키는 이 브라우저 세션에만 보관되고 보고서 생성 요청 때만 사용됩니다.";
    }
    function escapeHtml(value) {
      return String(value).replace(/[&<>"']/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
    }
    function escapeAttr(value) { return escapeHtml(value ?? ""); }
  </script>
</body>
</html>
"""


class AppHandler(BaseHTTPRequestHandler):
    server_version = "InsightOS/0.1"

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/":
                self.send_html(HTML)
            elif parsed.path.startswith("/font/"):
                self.handle_font(parsed)
            elif parsed.path == "/chart_image":
                self.handle_chart_image(parsed)
            elif parsed.path.startswith("/download/"):
                self.handle_download(parsed)
            else:
                self.send_error_json(404, "페이지를 찾을 수 없습니다.")
        except Exception as exc:
            self.send_error_json(500, str(exc))

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/analyze":
                self.handle_analyze()
            elif parsed.path == "/chart":
                self.handle_chart()
            elif parsed.path == "/report":
                self.handle_report()
            else:
                self.send_error_json(404, "엔드포인트를 찾을 수 없습니다.")
        except Exception as exc:
            traceback.print_exc()
            self.send_error_json(400, str(exc))

    def handle_analyze(self) -> None:
        content_type = self.headers.get("Content-Type", "")
        if "multipart/form-data" not in content_type:
            raise ValueError("multipart/form-data 요청이 필요합니다.")
        form = cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": content_type,
                "CONTENT_LENGTH": self.headers.get("Content-Length", "0"),
            },
        )
        field = form["file"] if "file" in form else None
        if field is None or not getattr(field, "filename", None):
            raise ValueError("파일을 선택해주세요.")
        payload = field.file.read()
        result = analyze_upload(field.filename, payload)
        self.send_json(result)

    def handle_chart(self) -> None:
        payload = self.read_json()
        job_id = str(payload.get("job_id") or "")
        job = get_job(job_id)
        spec = chart_spec_from_dict(payload)
        chart = make_chart(job, spec)
        chart["image_url"] = chart["image_url"].format(job_id=job_id)
        self.send_json(chart)

    def handle_report(self) -> None:
        payload = self.read_json()
        job_id = str(payload.get("job_id") or "")
        chart_ids = payload.get("chart_ids") or []
        if not isinstance(chart_ids, list):
            raise ValueError("chart_ids는 배열이어야 합니다.")
        self.send_json(
            build_report(
                job_id,
                [str(chart_id) for chart_id in chart_ids],
                gemini_api_key=payload.get("gemini_api_key"),
                gemini_model=payload.get("gemini_model"),
            )
        )

    def handle_font(self, parsed) -> None:
        filename = Path(parsed.path).name
        allowed = {
            "Pretendard-Regular.woff2": PRETENDARD_REGULAR_WOFF2,
            "Pretendard-Bold.woff2": PRETENDARD_BOLD_WOFF2,
        }
        path = allowed.get(filename)
        if not path or not path.exists():
            raise ValueError("폰트 파일을 찾을 수 없습니다.")
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "font/woff2")
        self.send_header("Cache-Control", "public, max-age=86400")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def handle_chart_image(self, parsed) -> None:
        params = parse_qs(parsed.query)
        job = get_job(params.get("id", [""])[0])
        chart_id = params.get("chart_id", [""])[0]
        if chart_id not in job.charts:
            raise ValueError("차트를 찾을 수 없습니다.")
        png = job.charts[chart_id]["png"]
        self.send_response(200)
        self.send_header("Content-Type", "image/png")
        self.send_header("Content-Length", str(len(png)))
        self.end_headers()
        self.wfile.write(png)

    def handle_download(self, parsed) -> None:
        params = parse_qs(parsed.query)
        job = get_job(params.get("id", [""])[0])
        kind = parsed.path.rsplit("/", 1)[-1]
        if kind not in {"docx", "pdf"} or kind not in job.files:
            raise ValueError("먼저 보고서를 생성해주세요.")
        path = job.files[kind]
        content_type = (
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            if kind == "docx"
            else "application/pdf"
        )
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", f'attachment; filename="insight-report.{kind}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def read_json(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0"))
        if length > MAX_UPLOAD_BYTES:
            raise ValueError("요청이 너무 큽니다.")
        return json.loads(self.rfile.read(length).decode("utf-8"))

    def send_html(self, html: str) -> None:
        data = html.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_json(self, payload: dict[str, Any], status: int = 200) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_error_json(self, status: int, message: str) -> None:
        self.send_json({"error": message}, status=status)

    def log_message(self, format: str, *args: Any) -> None:
        print(f"[{self.log_date_time_string()}] {format % args}")


def run(host: str = "127.0.0.1", port: int = 8000) -> None:
    server = ThreadingHTTPServer((host, port), AppHandler)
    print(f"{APP_TITLE} running at http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    run(port=port)
