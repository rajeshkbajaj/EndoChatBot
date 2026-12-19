from io import BytesIO
import json
from pathlib import Path
import re
import zipfile

import pandas as pd


MAX_WORKBOOK_BYTES = 50 * 1024 * 1024
MAX_ROWS_PER_SHEET = 250_000
MAX_TOTAL_CELLS = 5_000_000
MAX_SHEETS_PER_ANALYSIS = 8
MAX_COLUMNS_PER_SHEET = 100
SAMPLE_ROWS = 5
SAMPLE_COLUMNS = 20


def list_workbook_sheets(filename, workbook_bytes):
    suffix = Path(filename or "").suffix.lower()
    if suffix == ".csv":
        return [Path(filename).stem or "Data"]
    if suffix not in {".xlsx", ".xls", ".xlsm"}:
        raise ValueError("Choose an .xlsx, .xls, .xlsm, or .csv file.")
    with pd.ExcelFile(BytesIO(workbook_bytes)) as workbook:
        return list(workbook.sheet_names)


def _read_csv_bytes(workbook_bytes, nrows=None):
    try:
        return pd.read_csv(BytesIO(workbook_bytes), nrows=nrows, encoding="utf-8-sig")
    except UnicodeDecodeError:
        return pd.read_csv(BytesIO(workbook_bytes), nrows=nrows, encoding="cp1252")


def _json_value(value):
    if pd.isna(value):
        return None
    if hasattr(value, "item"):
        value = value.item()
    if hasattr(value, "isoformat"):
        return value.isoformat()
    if isinstance(value, (str, int, float, bool)) or value is None:
        if isinstance(value, str) and len(value) > 120:
            return value[:117] + "..."
        return value
    value = str(value)
    return value[:117] + "..." if len(value) > 120 else value


def _profile_frame(sheet_name, frame):
    frame = frame.dropna(how="all")
    if frame.shape[1] > MAX_COLUMNS_PER_SHEET:
        raise ValueError(
            f"Sheet '{sheet_name}' has {frame.shape[1]:,} columns; the profiling limit is "
            f"{MAX_COLUMNS_PER_SHEET}. Select a narrower export."
        )

    columns = []
    for column in frame.columns:
        series = frame[column]
        try:
            unique_count = int(series.nunique(dropna=True))
        except TypeError:
            unique_count = None
        non_null = series.dropna()
        column_profile = {
            "name": str(column),
            "dtype": str(series.dtype),
            "non_null_count": int(series.notna().sum()),
            "missing_count": int(series.isna().sum()),
            "unique_count": unique_count,
            "sample_values": [_json_value(value) for value in non_null.head(3).tolist()],
        }
        if pd.api.types.is_numeric_dtype(series) and not pd.api.types.is_bool_dtype(series) and not non_null.empty:
            column_profile["numeric_summary"] = {
                "min": _json_value(non_null.min()),
                "max": _json_value(non_null.max()),
                "mean": _json_value(non_null.mean()),
            }
        columns.append(column_profile)

    sample_frame = frame.iloc[:SAMPLE_ROWS, :SAMPLE_COLUMNS]
    sample_rows = [
        {str(key): _json_value(value) for key, value in row.items()}
        for row in sample_frame.to_dict(orient="records")
    ]
    return {
        "sheet_name": str(sheet_name),
        "row_count": int(len(frame)),
        "column_count": int(frame.shape[1]),
        "duplicate_row_count": int(frame.duplicated().sum()) if len(frame) else 0,
        "columns": columns,
        "sample_rows": sample_rows,
    }


def profile_columns_for_display(columns):
    display_rows = []
    for column in columns:
        numeric_summary = column.get("numeric_summary") or {}
        sample_values = column.get("sample_values") or []
        display_rows.append({
            "Column": str(column.get("name", "")),
            "Type": str(column.get("dtype", "")),
            "Non-null": str(column.get("non_null_count", "")),
            "Missing": str(column.get("missing_count", "")),
            "Unique": str(column.get("unique_count", "Unknown")),
            "Sample values": ", ".join("(blank)" if value is None else str(value) for value in sample_values),
            "Numeric summary": ", ".join(
                f"{label}: {numeric_summary[label]}"
                for label in ("min", "max", "mean")
                if label in numeric_summary
            ),
        })
    return display_rows


def profile_workbook(filename, workbook_bytes, selected_sheets=None):
    if not workbook_bytes:
        raise ValueError("The workbook is empty.")
    if len(workbook_bytes) > MAX_WORKBOOK_BYTES:
        raise ValueError("Workbook exceeds the 50 MB local profiling limit.")

    available_sheets = list_workbook_sheets(filename, workbook_bytes)
    requested_sheets = list(selected_sheets or available_sheets)
    if not requested_sheets:
        raise ValueError("Select at least one worksheet to profile.")
    if len(requested_sheets) > MAX_SHEETS_PER_ANALYSIS:
        raise ValueError(f"Select no more than {MAX_SHEETS_PER_ANALYSIS} worksheets per analysis.")
    unknown_sheets = set(requested_sheets) - set(available_sheets)
    if unknown_sheets:
        raise ValueError("One or more selected worksheets are not in the uploaded workbook.")

    sheet_profiles = []
    total_cells = 0
    suffix = Path(filename).suffix.lower()
    if suffix == ".csv":
        sheet_frames = [(requested_sheets[0], _read_csv_bytes(workbook_bytes, nrows=MAX_ROWS_PER_SHEET + 1))]
    else:
        with pd.ExcelFile(BytesIO(workbook_bytes)) as workbook:
            sheet_frames = [
                (
                    sheet_name,
                    workbook.parse(sheet_name=sheet_name, nrows=MAX_ROWS_PER_SHEET + 1),
                )
                for sheet_name in requested_sheets
            ]

    for sheet_name, frame in sheet_frames:
        if len(frame) > MAX_ROWS_PER_SHEET:
            raise ValueError(
                f"Sheet '{sheet_name}' exceeds the {MAX_ROWS_PER_SHEET:,}-row profiling limit. "
                "Filter or aggregate the source before profiling."
            )
        total_cells += int(frame.shape[0] * frame.shape[1])
        if total_cells > MAX_TOTAL_CELLS:
            raise ValueError("Selected worksheets exceed the 5-million-cell local profiling limit.")
        sheet_profiles.append(_profile_frame(sheet_name, frame))

    return {
        "source_filename": Path(filename).name,
        "file_size_bytes": len(workbook_bytes),
        "available_sheets": available_sheets,
        "selected_sheets": requested_sheets,
        "not_profiled_sheets": [name for name in available_sheets if name not in requested_sheets],
        "total_rows": sum(sheet["row_count"] for sheet in sheet_profiles),
        "total_cells_profiled": total_cells,
        "sheets": sheet_profiles,
    }


def build_powerbi_prep_package(filename, workbook_bytes, profile, model_brief, dashboard_html=None):
    safe_name = Path(filename).name or "source-workbook.xlsx"
    brief_name = re.sub(r"[^A-Za-z0-9._-]+", "-", Path(safe_name).stem).strip("-_") or "workbook"
    public_profile = {
        key: value for key, value in profile.items() if key != "sheets"
    }
    public_profile["sheets"] = [
        {
            key: value
            for key, value in sheet.items()
            if key != "sample_rows"
        }
        for sheet in profile.get("sheets", [])
    ]
    readme = (
        "# Power BI Handoff Package\n\n"
        "This package contains the original workbook unchanged, a local data profile, and an AI-generated dashboard/model brief. "
        "It is not a .pbix file and has not been published to Power BI. Review the suggested relationships, Power Query steps, and DAX before use.\n"
    )
    buffer = BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as package:
        package.writestr(f"source/{safe_name}", workbook_bytes)
        package.writestr(
            "documentation/data-profile.json",
            json.dumps(public_profile, indent=2, ensure_ascii=False, default=str),
        )
        package.writestr(f"documentation/{brief_name}-powerbi-brief.md", model_brief)
        if dashboard_html:
            package.writestr(f"dashboard-preview/{brief_name}-dashboard.html", dashboard_html)
        package.writestr("README.md", readme)
    return buffer.getvalue()