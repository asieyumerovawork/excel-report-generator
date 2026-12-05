#!/usr/bin/env python3
"""Build a formatted Excel report from a CSV file.

Usage:
    python report.py data.csv
    python report.py data.csv -o out.xlsx --category Region --value Revenue
"""
from __future__ import annotations

import argparse
import csv
import io
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

NAVY = "0B1F3A"
CREAM = "F4EFE6"
MUTED = "6B7280"
WHITE = "FFFFFF"

THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# Column-name hints used to pick the most meaningful numeric column for the chart.
VALUE_HINTS = ("revenue", "sales", "amount", "total", "profit", "income", "cost")
MAX_CHART_CATEGORIES = 15


def read_csv(path: Path) -> tuple[list[str], list[dict[str, str]]]:
    """Read a CSV file, auto-detecting comma/semicolon/tab delimiters."""
    text = path.read_text(encoding="utf-8-sig")
    if not text.strip():
        raise ValueError("CSV file is empty")

    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel

    reader = csv.DictReader(io.StringIO(text), dialect=dialect)
    fields = reader.fieldnames or []
    rows = [row for row in reader]

    if not fields:
        raise ValueError("CSV has no header row")
    return fields, rows


def is_number(value: object) -> bool:
    if value is None:
        return False
    text = str(value).strip()
    if not text:
        return False
    try:
        float(text)
    except ValueError:
        return False
    return True


def column_type(values: list[object]) -> str:
    non_empty = [v for v in values if v is not None and str(v).strip() != ""]
    if non_empty and all(is_number(v) for v in non_empty):
        return "numeric"
    return "text"


def numeric_columns(fields: list[str], rows: list[dict[str, str]]) -> list[str]:
    result = []
    for field in fields:
        if column_type([row.get(field) for row in rows]) == "numeric":
            result.append(field)
    return result


def pick_value_column(fields: list[str], numeric: list[str]) -> str | None:
    """Prefer a numeric column that looks like money; otherwise the first one."""
    for field in fields:
        if field in numeric and any(hint in field.lower() for hint in VALUE_HINTS):
            return field
    return numeric[0] if numeric else None


def pick_category_column(
    fields: list[str], rows: list[dict[str, str]], exclude: tuple[str, ...] = ()
) -> str | None:
    """Pick the text column with the fewest distinct values (2..15) for the chart."""
    best = None
    best_unique = None
    for field in fields:
        if field in exclude:
            continue
        values = [row.get(field) for row in rows]
        if column_type(values) != "text":
            continue
        unique = {str(v).strip() for v in values if v and str(v).strip()}
        count = len(unique)
        if 1 < count <= MAX_CHART_CATEGORIES and (best_unique is None or count < best_unique):
            best, best_unique = field, count
    return best


def style_header(cell) -> None:
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(color=WHITE, bold=True)
    cell.alignment = Alignment(vertical="center")
    cell.border = BORDER


def build_report(
    input_path: str | Path,
    output_path: str | Path | None = None,
    category: str | None = None,
    value: str | None = None,
    top: int = 10,
) -> dict:
    """Build the workbook and return a summary dict."""
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    fields, rows = read_csv(input_path)
    if not rows:
        raise ValueError("CSV contains no data rows")

    numeric = numeric_columns(fields, rows)

    if value and value not in fields:
        raise ValueError(f"Unknown value column: {value}")
    if value and value not in numeric:
        raise ValueError(f"Value column must be numeric: {value}")
    if category and category not in fields:
        raise ValueError(f"Unknown category column: {category}")

    value_col = value or pick_value_column(fields, numeric)
    category_col = category or pick_category_column(
        fields, rows, exclude=(value_col,) if value_col else ()
    )

    output_path = Path(output_path) if output_path else input_path.with_name(
        f"{input_path.stem}-report.xlsx"
    )

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary.sheet_view.showGridLines = False

    summary["A1"] = "CSV Report"
    summary["A1"].font = Font(size=18, bold=True, color=NAVY)
    summary.merge_cells("A1:F1")

    meta = [
        ("Source file", input_path.name),
        ("Rows", len(rows)),
        ("Columns", len(fields)),
        ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    row = 3
    for label, value_ in meta:
        summary.cell(row=row, column=1, value=label).font = Font(bold=True, color=MUTED)
        summary.cell(row=row, column=2, value=value_)
        row += 1

    row = 8
    summary.cell(row=row, column=1, value="Columns").font = Font(size=12, bold=True, color=NAVY)
    row += 1
    for col, title in enumerate(("Column", "Type", "Missing", "Unique"), start=1):
        style_header(summary.cell(row=row, column=col, value=title))
    row += 1
    for field in fields:
        values = [r.get(field) for r in rows]
        missing = sum(1 for v in values if v is None or str(v).strip() == "")
        unique = len({str(v).strip() for v in values if v and str(v).strip()})
        summary.cell(row=row, column=1, value=field).border = BORDER
        summary.cell(row=row, column=2, value=column_type(values)).border = BORDER
        summary.cell(row=row, column=3, value=missing).border = BORDER
        summary.cell(row=row, column=4, value=unique).border = BORDER
        row += 1

    if numeric:
        row += 1
        summary.cell(row=row, column=1, value="Numeric summary").font = Font(
            size=12, bold=True, color=NAVY
        )
        row += 1
        for col, title in enumerate(
            ("Column", "Count", "Min", "Max", "Mean", "Sum"), start=1
        ):
            style_header(summary.cell(row=row, column=col, value=title))
        row += 1
        for field in numeric:
            values = [float(r[field]) for r in rows if is_number(r.get(field))]
            summary.cell(row=row, column=1, value=field).border = BORDER
            for col, stat in enumerate(
                (
                    len(values),
                    round(min(values), 2),
                    round(max(values), 2),
                    round(sum(values) / len(values), 2),
                    round(sum(values), 2),
                ),
                start=2,
            ):
                cell = summary.cell(row=row, column=col, value=stat)
                cell.border = BORDER
                if col >= 3:
                    cell.number_format = "#,##0.00"
            row += 1

    for col, width in enumerate((22, 14, 10, 10, 12, 14), start=1):
        summary.column_dimensions[get_column_letter(col)].width = width

    data = wb.create_sheet("Data")
    for col, field in enumerate(fields, start=1):
        style_header(data.cell(row=1, column=col, value=field))
    for r, row_data in enumerate(rows, start=2):
        for col, field in enumerate(fields, start=1):
            raw = row_data.get(field)
            if field in numeric:
                cell = data.cell(
                    row=r, column=col, value=float(raw) if is_number(raw) else None
                )
                cell.number_format = "#,##0.00"
            else:
                data.cell(row=r, column=col, value=raw)
    data.freeze_panes = "A2"
    data.auto_filter.ref = f"A1:{get_column_letter(len(fields))}{len(rows) + 1}"

    for col, field in enumerate(fields, start=1):
        longest = max([len(field)] + [len(str(r.get(field) or "")) for r in rows])
        data.column_dimensions[get_column_letter(col)].width = min(max(longest + 2, 10), 40)

    chart_info = None
    if category_col and value_col:
        totals: dict[str, float] = {}
        for row_data in rows:
            key = str(row_data.get(category_col) or "").strip() or "(blank)"
            try:
                amount = float(row_data.get(value_col) or 0)
            except (TypeError, ValueError):
                amount = 0.0
            totals[key] = totals.get(key, 0.0) + amount

        top_items = sorted(totals.items(), key=lambda item: item[1], reverse=True)[:top]

        chart_ws = wb.create_sheet("Chart")
        chart_ws["A1"] = f"{value_col} by {category_col}"
        chart_ws["A1"].font = Font(size=14, bold=True, color=NAVY)
        style_header(chart_ws["A3"])
        chart_ws["A3"] = category_col
        style_header(chart_ws["B3"])
        chart_ws["B3"] = value_col

        for r, (name, total) in enumerate(top_items, start=4):
            chart_ws.cell(row=r, column=1, value=name)
            cell = chart_ws.cell(row=r, column=2, value=round(total, 2))
            cell.number_format = "#,##0.00"
        chart_ws.column_dimensions["A"].width = 24
        chart_ws.column_dimensions["B"].width = 16

        chart = BarChart()
        chart.type = "bar"
        chart.style = 10
        chart.title = f"{value_col} by {category_col}"
        chart.x_axis.title = category_col
        chart.y_axis.title = value_col
        data_ref = Reference(
            chart_ws, min_col=2, min_row=3, max_row=3 + len(top_items)
        )
        cats = Reference(chart_ws, min_col=1, min_row=4, max_row=3 + len(top_items))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats)

        # openpyxl defaults categories to a numeric reference; force a string
        # reference so text labels actually render in Excel and LibreOffice.
        chart.series[0].cat = AxDataSource(
            strRef=StrRef(f=f"'Chart'!$A$4:$A${3 + len(top_items)}")
        )
        chart.legend = None
        chart.height = 9 + max(0, len(top_items) - 4) * 0.5
        chart.width = 16
        chart_ws.add_chart(chart, "A8")
        chart_ws.page_setup.fitToWidth = 1
        chart_ws.page_setup.fitToHeight = 1
        chart_ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

        chart_info = (category_col, value_col)

    wb.save(output_path)

    return {
        "output": str(output_path),
        "rows": len(rows),
        "columns": len(fields),
        "chart": chart_info,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Build a formatted Excel report from a CSV file."
    )
    parser.add_argument("input", type=Path, help="Path to the input CSV")
    parser.add_argument(
        "-o", "--output", type=Path, help="Output .xlsx path (default: <input>-report.xlsx)"
    )
    parser.add_argument("--category", help="Column used for the chart categories")
    parser.add_argument("--value", help="Numeric column used for the chart values")
    parser.add_argument("--top", type=int, default=10, help="Chart categories to show (default 10)")
    args = parser.parse_args(argv)

    try:
        result = build_report(args.input, args.output, args.category, args.value, args.top)
    except (FileNotFoundError, ValueError) as exc:
        parser.exit(1, f"error: {exc}\n")

    print(f"Report written to {result['output']}")
    print(f"Rows: {result['rows']} | Columns: {result['columns']}")
    if result["chart"]:
        print(f"Chart: {result['chart'][1]} by {result['chart'][0]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
