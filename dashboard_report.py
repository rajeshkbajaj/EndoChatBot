from html import escape
from io import BytesIO
from pathlib import Path
import re

import pandas as pd

from data_analytics import (
    MAX_COLUMNS_PER_SHEET,
    MAX_ROWS_PER_SHEET,
    _read_csv_bytes,
    profile_workbook,
)


def _read_csv(workbook_bytes):
    try:
        return pd.read_csv(BytesIO(workbook_bytes), encoding="utf-8-sig")
    except UnicodeDecodeError:
        return pd.read_csv(BytesIO(workbook_bytes), encoding="cp1252")


def _is_sensitive_name(name):
    normalized = re.sub(r"[^a-z0-9]+", "", str(name).lower())
    return any(
        marker in normalized
        for marker in (
            "email", "phone", "address", "birth", "dob", "ssn", "patient", "mrn",
            "firstname", "lastname", "fullname", "customername", "personname",
        )
    )


def _numeric_columns(frame):
    measures = []
    skip_exact = {"year", "month", "day", "zip", "zipcode", "postalcode"}
    skip_suffixes = ("id", "key", "code", "sku")
    for column in frame.columns:
        normalized = re.sub(r"[^a-z0-9]+", "", str(column).lower())
        if _is_sensitive_name(column) or normalized in skip_exact or normalized.endswith(skip_suffixes):
            continue
        numeric = pd.to_numeric(frame[column], errors="coerce")
        non_null_count = int(frame[column].notna().sum())
        if non_null_count and numeric.notna().sum() / non_null_count >= 0.8:
            measures.append((column, numeric))
    priority = ("sales", "revenue", "amount", "total", "price", "cost", "profit", "margin", "quantity", "units", "spend")
    measures.sort(
        key=lambda item: next(
            (index for index, token in enumerate(priority) if token in str(item[0]).lower()),
            len(priority),
        )
    )
    return measures


def _date_column(frame):
    for column in frame.columns:
        name = str(column).lower()
        if not (pd.api.types.is_datetime64_any_dtype(frame[column]) or any(word in name for word in ("date", "month", "timestamp"))):
            continue
        parsed = pd.to_datetime(frame[column], errors="coerce")
        count = int(frame[column].notna().sum())
        if count and parsed.notna().sum() / count >= 0.6:
            return column, parsed
    return None, None


def _format_value(value):
    try:
        number = float(value)
        if abs(number) >= 1_000_000:
            return f"{number / 1_000_000:,.1f}M"
        if abs(number) >= 10_000:
            return f"{number / 1_000:,.1f}K"
        return f"{number:,.2f}" if number % 1 else f"{number:,.0f}"
    except (TypeError, ValueError):
        return str(value)


def _line_svg(title, labels, values):
    width, height = 800, 300
    left, right, top, bottom = 58, 20, 42, 54
    plot_width, plot_height = width - left - right, height - top - bottom
    numbers = [float(value) if pd.notna(value) else 0.0 for value in values]
    maximum = max(numbers, default=0.0)
    minimum = min(numbers, default=0.0)
    span = maximum - min(0.0, minimum) or 1.0
    points = []
    for index, value in enumerate(numbers):
        x = left + plot_width * index / max(len(numbers) - 1, 1)
        y = top + plot_height * (maximum - value) / span
        points.append((x, y))
    polyline = " ".join(f"{x:.1f},{y:.1f}" for x, y in points)
    grid = "".join(
        f'<line x1="{left}" y1="{top + plot_height * step / 4:.1f}" x2="{width-right}" y2="{top + plot_height * step / 4:.1f}" stroke="#e2e8eb"/>'
        for step in range(5)
    )
    stride = max(1, len(labels) // 8)
    label_svg = "".join(
        f'<text x="{points[index][0]:.1f}" y="{height-22}" text-anchor="middle">{escape(str(labels[index]))}</text>'
        for index in range(len(labels)) if index % stride == 0 or index == len(labels) - 1
    )
    dots = "".join(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3"/>' for x, y in points)
    return (
        f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{escape(title)}">'
        f'<text class="chart-title" x="{left}" y="24">{escape(title)}</text>{grid}'
        f'<polyline points="{polyline}" fill="none" stroke="#087e8b" stroke-width="3"/>'
        f'<g fill="#087e8b">{dots}</g><g class="axis">{label_svg}</g></svg>'
    )


def _bar_svg(title, labels, values):
    width, row_height = 800, 32
    height = max(150, 50 + row_height * len(labels))
    left, right, top = 210, 20, 42
    plot_width = width - left - right
    numbers = [float(value) if pd.notna(value) else 0.0 for value in values]
    maximum = max([0.0] + numbers) or 1.0
    rows = []
    for index, (label, number) in enumerate(zip(labels, numbers)):
        y = top + index * row_height
        bar_width = max(0.0, min(plot_width, plot_width * number / maximum))
        rows.append(
            f'<text class="bar-label" x="{left-9}" y="{y+16}" text-anchor="end">{escape(str(label)[:36])}</text>'
            f'<rect x="{left}" y="{y}" width="{bar_width:.1f}" height="20" rx="3" fill="#2463a6"/>'
            f'<text class="bar-value" x="{min(left+bar_width+7,width-right-2):.1f}" y="{y+15}">{escape(_format_value(number))}</text>'
        )
    return (
        f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{escape(title)}">'
        f'<text class="chart-title" x="12" y="24">{escape(title)}</text>{"".join(rows)}</svg>'
    )


def _sheet_dashboard(sheet_name, frame):
    frame = frame.dropna(how="all")
    if len(frame) > MAX_ROWS_PER_SHEET or frame.shape[1] > MAX_COLUMNS_PER_SHEET:
        raise ValueError(f"Worksheet '{sheet_name}' exceeds the dashboard limits.")
    measures = _numeric_columns(frame)
    date_name, parsed_dates = _date_column(frame)
    missing = int(frame.isna().sum().sum())
    duplicate_rows = int(frame.duplicated().sum()) if len(frame) else 0

    cards = [
        ("Rows", f"{len(frame):,}"),
        ("Columns", f"{frame.shape[1]:,}"),
        ("Missing cells", f"{missing:,}"),
        ("Duplicate rows", f"{duplicate_rows:,}"),
    ]
    charts = []
    if measures:
        metric_name, metric_values = measures[0]
        cards.append((f"Sum · {metric_name}", _format_value(metric_values.sum(skipna=True))))
        if date_name is not None:
            time_frame = pd.DataFrame({"date": parsed_dates, "value": metric_values}).dropna(subset=["date"])
            if not time_frame.empty:
                span = (time_frame["date"].max() - time_frame["date"].min()).days
                time_frame["period"] = (
                    time_frame["date"].dt.to_period("M").dt.to_timestamp()
                    if span > 45 else time_frame["date"].dt.date
                )
                trend = time_frame.groupby("period", as_index=False)["value"].sum().sort_values("period")
                labels = [item.strftime("%b %Y") if hasattr(item, "strftime") else str(item) for item in trend["period"]]
                charts.append(_line_svg(f"{metric_name} over time · {date_name}", labels, trend["value"].tolist()))

    category_options = []
    for column in frame.columns:
        if column == date_name or _is_sensitive_name(column) or any(column == name for name, _ in measures):
            continue
        distinct = int(frame[column].nunique(dropna=True))
        if 2 <= distinct <= 50:
            category_options.append((column, distinct))
    preferred = ("category", "subcategory", "region", "territory", "product", "segment", "channel", "businessunit", "bu")
    category_options.sort(
        key=lambda item: (
            next((i for i, token in enumerate(preferred) if token in str(item[0]).lower()), len(preferred)),
            item[1],
        )
    )
    if category_options:
        category = category_options[0][0]
        if measures:
            grouped = pd.DataFrame({
                "category": frame[category].fillna("(Blank)").astype(str),
                "measure": measures[0][1],
            }).groupby("category")["measure"].sum().sort_values(ascending=False).head(10)
            chart_title = f"{measures[0][0]} by {category}"
        else:
            grouped = frame[category].fillna("(Blank)").astype(str).value_counts().head(10)
            chart_title = f"Rows by {category}"
        charts.append(_bar_svg(chart_title, grouped.index.tolist(), grouped.values.tolist()))
    if not charts:
        charts.append('<p class="empty">No suitable date or category chart could be inferred from this worksheet.</p>')

    cards_html = "".join(
        f'<article><span>{escape(label)}</span><strong>{escape(value)}</strong></article>'
        for label, value in cards
    )
    charts_html = "".join(f'<div class="chart">{chart}</div>' for chart in charts)
    return (
        f'<section class="sheet"><div class="eyebrow">Worksheet</div><h2>{escape(str(sheet_name))}</h2>'
        f'<div class="kpis">{cards_html}</div><div class="charts">{charts_html}</div></section>'
    )


def build_workbook_dashboard_html(filename, workbook_bytes, selected_sheets=None):
    profile = profile_workbook(filename, workbook_bytes, selected_sheets)
    suffix = Path(filename).suffix.lower()
    if suffix == ".csv":
        frame = _read_csv_bytes(workbook_bytes)
        frames = [(profile["selected_sheets"][0], frame)]
    else:
        with pd.ExcelFile(BytesIO(workbook_bytes)) as workbook:
            frames = [(name, workbook.parse(sheet_name=name)) for name in profile["selected_sheets"]]

    sections = "".join(_sheet_dashboard(name, frame) for name, frame in frames)
    title = escape(Path(filename).stem or "Workbook Dashboard")
    notes = (
        "Charts show local aggregates from selected worksheets; inferred measures and categories require review. "
        "This report contains no raw row-level records and does not create or publish a Power BI .pbix."
    )
    return f'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title} · Workbook Dashboard</title><style>
:root{{--ink:#172b3a;--muted:#60717b;--line:#dce5e8;--paper:#f2f5f6;--teal:#087e8b;--orange:#e07a32}}
*{{box-sizing:border-box}}body{{margin:0;background:var(--paper);color:var(--ink);font-family:Segoe UI,Arial,sans-serif}}
header{{padding:28px clamp(18px,5vw,64px);background:#17354a;color:white;border-bottom:5px solid var(--teal)}}header span{{font-size:11px;letter-spacing:1.2px;color:#b9dfe0;text-transform:uppercase;font-weight:700}}h1{{font-size:29px;margin:8px 0}}header p{{margin:0;color:#d6e2e7}}
main{{max-width:1380px;margin:auto;padding:22px clamp(14px,3vw,40px) 42px}}.notice{{padding:12px 15px;background:#fff7ec;border-left:4px solid var(--orange);margin-bottom:18px;line-height:1.5}}.sheet{{margin:18px 0 28px}}.eyebrow{{font-size:10px;letter-spacing:1.2px;color:var(--teal);font-weight:700;text-transform:uppercase}}h2{{font-size:20px;margin:4px 0 12px}}
.kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:9px;margin:10px 0 12px}}.kpis article,.chart,.notes{{background:white;border:1px solid var(--line);border-radius:7px;box-shadow:0 2px 8px rgba(23,43,58,.04)}}.kpis article{{padding:12px 14px;min-height:76px}}.kpis span{{display:block;font-size:11px;color:var(--muted);font-weight:650}}.kpis strong{{display:block;font-size:22px;margin-top:7px;overflow-wrap:anywhere}}
.charts{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:11px}}.chart{{padding:11px;min-width:0}}.chart svg{{display:block;width:100%;height:auto}}.chart-title{{font:600 14px Segoe UI,Arial;fill:var(--ink)}}.axis,.bar-label,.bar-value{{font:10px Segoe UI,Arial;fill:var(--muted)}}.empty{{color:var(--muted);font-size:13px}}.notes{{padding:14px 16px;color:var(--muted);font-size:12px;line-height:1.6}}
@media(max-width:760px){{.charts{{grid-template-columns:1fr}}h1{{font-size:24px}}}}
</style></head><body><header><span>Workbook analytics · HTML dashboard</span><h1>{title}</h1><p>{len(frames)} selected worksheet(s) · generated locally from aggregated data</p></header>
<main><div class="notice"><strong>Review before presenting:</strong> charts are inferred from column names and data types. Verify units, currency, data definitions, and business meaning.</div>{sections}<aside class="notes"><strong>Privacy and use:</strong> {escape(notes)}</aside></main></body></html>'''
