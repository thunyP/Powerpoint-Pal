import os
import ast
import json
import operator
import math
import sqlite3
from typing import Annotated, Literal, Optional
from typing_extensions import TypedDict, Required, NotRequired
import pandas as pd
import matplotlib
matplotlib.use("Agg")  # lets matplotlib save charts without opening a window
import matplotlib.pyplot as plt
import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from docx import Document
from pypdf import PdfReader
from langchain_core.tools import tool
from langchain_core.utils.function_calling import convert_to_openai_tool

# Folders the PowerPoint Builder tools use
SOURCE_FOLDER = "sources"        # uploaded source files live here
CHART_FOLDER = "output/charts"   # charts saved here
DECK_FOLDER = "output"           # finished .pptx files saved here

os.makedirs(SOURCE_FOLDER, exist_ok=True)
os.makedirs(CHART_FOLDER, exist_ok=True)
os.makedirs(DECK_FOLDER, exist_ok=True)


def set_project(project_folder):
    """Point every tool at one project's folders (projects/<name>/sources, /output, /output/charts).

    The tools read these globals each time they run, so switching projects in
    the app is just a matter of calling this before the agent runs.
    """
    global SOURCE_FOLDER, CHART_FOLDER, DECK_FOLDER
    SOURCE_FOLDER = os.path.join(project_folder, "sources")
    DECK_FOLDER = os.path.join(project_folder, "output")
    CHART_FOLDER = os.path.join(DECK_FOLDER, "charts")
    for folder in (SOURCE_FOLDER, DECK_FOLDER, CHART_FOLDER):
        os.makedirs(folder, exist_ok=True)


# ======================================================================
# Deck styles (themes). Each project picks one in the app; charts and
# slides both use the same colors so the whole deck looks consistent.
#   dark    title bars, title/section slides, table headers
#   accent  thin stripe under every title bar
#   text    body text        muted  sources, labels, footer
#   light   panels and table stripes
#   palette chart series / KPI cards / timeline dots, in order
# ======================================================================
THEMES = {
    "Match the app": {
        "dark": "0F3D1F", "accent": "C9A227", "text": "1F1F1F", "muted": "6B6B6B", "light": "F6F1E1",
        "palette": ["006400", "C9A227", "2E7D9A", "B5523B", "6B4C9A", "7A8B99"],
    },
    "Corporate": {
        "dark": "1F2A44", "accent": "2F80ED", "text": "1F2A44", "muted": "6B7280", "light": "EEF2F8",
        "palette": ["2F80ED", "1F2A44", "56CCF2", "F2994A", "27AE60", "9B51E0"],
    },
    "Bold": {
        "dark": "2E2E38", "accent": "FFE600", "text": "2E2E38", "muted": "747480", "light": "F4F4F7",
        "palette": ["FF5A5F", "00A699", "FFB400", "3D9BE9", "7B61FF", "2E2E38"],
    },
}
DEFAULT_THEME = "Match the app"
_theme = THEMES[DEFAULT_THEME]


def set_theme(name):
    """Choose the deck style used by make_chart and build_pptx (the app calls this per project)."""
    global _theme
    _theme = THEMES.get(name, THEMES[DEFAULT_THEME])


def _rgb(hex_color):
    return RGBColor.from_string(hex_color)


def _c(key):
    """A theme color as an RGBColor, e.g. _c('dark')."""
    return _rgb(_theme[key])


def _pal(i):
    """The i-th palette color (wraps around) as a hex string."""
    palette = _theme["palette"]
    return palette[i % len(palette)]


def _text_on(hex_color):
    """White or near-black, whichever is easier to read on this background color."""
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (0, 2, 4))
    return "1F1F1F" if (0.299 * r + 0.587 * g + 0.114 * b) > 160 else "FFFFFF"

# ======================================================================
# PowerPoint Builder Agent tools (moved here from agent.py section 2)
# ======================================================================
@tool
def list_sources() -> str:
    """
    Use this tool to see which source files the user has uploaded and which tool reads each one.
    ALWAYS call this FIRST, before any other tool, at the start of every new request.
    Call it again whenever the user says they added or removed files.
    NEVER assume a file exists without seeing it in this list.
    """
    files = sorted(os.listdir(SOURCE_FOLDER))
    if len(files) == 0:
        return "No source files found. Ask the user to upload some."

    lines = []
    for name in files:
        path = os.path.join(SOURCE_FOLDER, name)
        size_kb = round(os.path.getsize(path) / 1024, 1)
        ext = name.lower().split(".")[-1]

        if ext in ["xlsx", "xls", "csv"]:
            kind = "Spreadsheet (use summarize_excel)"
        elif ext in ["docx", "pdf"]:
            kind = "Document (use read_source)"
        elif ext in ["pptx"]:
            kind = "Prior deck (use read_source)"
        elif ext in ["txt", "md"]:
            kind = "Text / meeting notes (use read_source)"
        else:
            kind = "Other file"
        lines.append(f"- {name}: {kind}, {size_kb} KB")
    return "\n".join(lines)


@tool
def read_source(file_name: str) -> str:
    """
    Use this tool to read the text of a Word (.docx), PDF, PowerPoint (.pptx), .txt or .md source file.
    ALWAYS call it once for EVERY document, notes file and prior deck that list_sources shows, before you write an outline.
    Do NOT use it for .xlsx, .xls or .csv files. Use summarize_excel or query_data for those.
    Only the first 8000 characters are returned.
    """
    path = os.path.join(SOURCE_FOLDER, file_name)
    if not os.path.exists(path):
        return f"File not found: {file_name}"

    ext = file_name.lower().split(".")[-1]
    text = ""

    if ext in ["txt", "md"]:
        with open(path, "r", encoding="utf-8") as f:
            text = f.read()
    elif ext == "docx":
        doc = Document(path)
        for paragraph in doc.paragraphs:
            text += paragraph.text + "\n"
    elif ext == "pdf":
        reader = PdfReader(path)
        for page in reader.pages:
            text += (page.extract_text() or "") + "\n"
    elif ext == "pptx":
        deck = Presentation(path)
        for number, slide in enumerate(deck.slides, start=1):
            text += f"--- Slide {number} ---\n"
            for shape in slide.shapes:
                if shape.has_text_frame:
                    text += shape.text_frame.text + "\n"
    else:
        return "This file type cannot be read with read_source."

    # Keep the text a reasonable size for the model
    return text[:8000]


@tool
def summarize_excel(
    file_name: str,
    sheet_name: Annotated[Optional[str], "Optional sheet name"] = None,
) -> str:
    """
    Use this tool to get an overview of a spreadsheet (.xlsx, .xls, .csv): its columns, row count, totals, top 3 items and month-over-month changes.
    ALWAYS call it once for EVERY spreadsheet that list_sources shows, before you write an outline.
    Use the column names it returns when you call query_data.
    NEVER use it on Word, PDF, PowerPoint or text files.
    """
    path = os.path.join(SOURCE_FOLDER, file_name)
    if not os.path.exists(path):
        return f"File not found: {file_name}"

    if file_name.lower().endswith(".csv"):
        df = pd.read_csv(path)
    elif sheet_name:
        df = pd.read_excel(path, sheet_name=sheet_name)
    else:
        df = pd.read_excel(path)

    result = f"Columns: {list(df.columns)}\nRows: {len(df)}\n\n"

    number_columns = list(df.select_dtypes(include="number").columns)
    text_columns = list(df.select_dtypes(exclude="number").columns)

    # Totals for every number column
    result += "TOTALS:\n"
    for col in number_columns:
        result += f"- {col}: {df[col].sum():,.2f}\n"

    if len(number_columns) == 0:
        return result + "\nNo number columns to summarize."

    main_number = number_columns[0]  # the first number column is the main metric

    # Top 3 items for each text column (not the month column)
    for col in text_columns:
        if "month" in col.lower() or "date" in col.lower():
            continue
        top = df.groupby(col)[main_number].sum().sort_values(ascending=False).head(3)
        result += f"\nTOP 3 {col} by {main_number}:\n"
        for item, value in top.items():
            result += f"- {item}: {value:,.2f}\n"

    # Month-over-month change
    for col in df.columns:
        if "month" in col.lower() or "date" in col.lower():
            monthly = df.groupby(col, sort=False)[main_number].sum()
            result += f"\nMONTH-OVER-MONTH {main_number}:\n"
            previous = None
            for month, value in monthly.items():
                if previous is None or previous == 0:
                    result += f"- {month}: {value:,.2f}\n"
                else:
                    change = (value - previous) / previous * 100
                    result += f"- {month}: {value:,.2f} ({change:+.1f}% vs previous)\n"
                previous = value
            break

    return result


class ChartSeries(TypedDict):
    """One data series: a name for the legend and one value per label."""
    name: Required[str]
    values: Required[list[float]]


CHART_TYPES = ["bar", "horizontal_bar", "stacked_bar", "line", "area", "pie", "donut"]


@tool
def make_chart(
    chart_name: Annotated[str, "Short file name without extension"],
    chart_type: Annotated[
        Literal["bar", "horizontal_bar", "stacked_bar", "line", "area", "pie", "donut"],
        "bar: compare categories | horizontal_bar: rankings or long labels | stacked_bar: parts of a total per category "
        "| line: trend over time | area: volume over time | pie/donut: share of one whole (max 6 slices, one series)",
    ],
    title: str,
    labels: Annotated[list[str], "Category labels (x-axis, bar names, or slice names)"],
    series: Annotated[list[ChartSeries], "One or more series. Each series needs exactly one value per label. Use 2-4 series to compare (e.g. 2024 vs 2025)"],
    y_label: str = "",
    value_format: Annotated[Literal["number", "percent", "currency"], "percent: values are already percents (18 means 18%)"] = "number",
    highlight_label: Annotated[str, "Optional: one label to highlight in a different color (single-series bar charts)"] = "",
) -> str:
    """
    Use this tool to make a chart for a slide. It becomes a real, editable PowerPoint chart in the deck's colors.
    Use it ONLY after the user has approved the outline, and BEFORE you call build_pptx.
    Labels and values MUST be exact numbers from summarize_excel or query_data. NEVER invent or estimate them.
    Put the path it returns in that slide's chart_file field (bullets or chart layout).
    """
    if not labels or not series:
        return "Chart not made: give at least one label and one series."
    for s in series:
        if len(s["values"]) != len(labels):
            return f"Chart not made: series '{s['name']}' has {len(s['values'])} values but there are {len(labels)} labels."
        # An all-zero series is almost always a placeholder the model made up instead of looking
        # the numbers up, so refuse it and send the model back to the data tools.
        if all(float(v) == 0 for v in s["values"]):
            return (f"Chart not made: every value in series '{s['name']}' is 0, which looks like invented placeholder data. "
                    "Call query_data (use group_by for a breakdown) to get the real numbers, then call make_chart again.")
    if chart_type in ("pie", "donut"):
        series = series[:1]
        if len(labels) > 6:
            return "Chart not made: pie/donut charts can have at most 6 slices. Use a bar or horizontal_bar chart instead."

    spec = {
        "chart_type": chart_type, "title": title, "labels": [str(l) for l in labels],
        "series": [{"name": s["name"], "values": [float(v) for v in s["values"]]} for s in series],
        "y_label": y_label, "value_format": value_format, "highlight_label": highlight_label,
    }
    spec_path = os.path.join(CHART_FOLDER, chart_name + ".json")
    with open(spec_path, "w", encoding="utf-8") as f:
        json.dump(spec, f, indent=2)
    _chart_preview_png(spec, os.path.join(CHART_FOLDER, chart_name + ".png"))  # shown in the app
    return f"Chart saved: {spec_path}"


def _number_format(spec):
    """Excel-style number format for chart labels and axes."""
    whole = all(float(v).is_integer() for s in spec["series"] for v in s["values"])
    if spec.get("value_format") == "percent":
        return '#,##0"%"' if whole else '#,##0.0"%"'
    if spec.get("value_format") == "currency":
        return "$#,##0" if whole else "$#,##0.00"
    return "#,##0" if whole else "#,##0.0"


def _chart_preview_png(spec, path):
    """A matplotlib picture of the chart, in the same theme colors, for the app's chart gallery."""
    colors = ["#" + _pal(i) for i in range(6)]
    labels, series, kind = spec["labels"], spec["series"], spec["chart_type"]
    fig, ax = plt.subplots(figsize=(8, 4.5))
    if kind in ("pie", "donut"):
        ax.pie(series[0]["values"], labels=labels, colors=colors[:len(labels)], autopct="%1.0f%%", startangle=90,
               counterclock=False, wedgeprops={"width": 0.45} if kind == "donut" else None,
               textprops={"color": "#" + _theme["text"]})
        ax.axis("equal")
    else:
        x = np.arange(len(labels))
        if kind in ("line", "area"):
            for i, s in enumerate(series):
                ax.plot(x, s["values"], marker="o", color=colors[i], linewidth=2.5, label=s["name"])
                if kind == "area":
                    ax.fill_between(x, s["values"], alpha=0.25, color=colors[i])
        else:
            horizontal = kind == "horizontal_bar"
            draw = ax.barh if horizontal else ax.bar
            bottom = np.zeros(len(labels))
            width = 0.7 if kind == "stacked_bar" else 0.8 / len(series)
            for i, s in enumerate(series):
                values = np.array(s["values"])
                if kind == "stacked_bar":
                    pos, extra = x, {"bottom" if not horizontal else "left": bottom}
                    bottom = bottom + values
                else:
                    pos, extra = x - 0.4 + width * (i + 0.5), {}
                bar_colors = colors[i]
                if len(series) == 1 and spec.get("highlight_label") in labels:
                    bar_colors = [colors[1] if l == spec["highlight_label"] else colors[0] for l in labels]
                draw(pos, values, width if not horizontal else width, color=bar_colors, label=s["name"], **extra)
            if horizontal:
                ax.invert_yaxis()
        (ax.set_yticks if kind == "horizontal_bar" else ax.set_xticks)(x)
        (ax.set_yticklabels if kind == "horizontal_bar" else ax.set_xticklabels)(labels)
        if kind != "horizontal_bar":
            plt.setp(ax.get_xticklabels(), rotation=30 if len(labels) > 5 else 0, ha="right" if len(labels) > 5 else "center")
        (ax.set_xlabel if kind == "horizontal_bar" else ax.set_ylabel)(spec.get("y_label", ""))
        ax.grid(axis="x" if kind == "horizontal_bar" else "y", color="#D9D9D9")
        ax.set_axisbelow(True)
        for side in ("top", "right"):
            ax.spines[side].set_visible(False)
        if len(series) > 1:
            ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.15), ncol=len(series))
    ax.set_title(spec["title"], fontsize=14, fontweight="bold", color="#" + _theme["text"])
    fig.tight_layout()
    fig.savefig(path, dpi=150)
    plt.close(fig)


def _add_native_chart(slide, spec, left, top, width, height):
    """Draws a chart spec (from make_chart) as a real PowerPoint chart in the theme colors."""
    kind, labels = spec["chart_type"], spec["labels"]
    series = spec["series"][:1] if kind in ("pie", "donut") else spec["series"]
    if kind == "horizontal_bar":
        # PowerPoint draws horizontal bars bottom-up; reverse so the first label is on top, like a ranking
        labels = labels[::-1]
        series = [{"name": s["name"], "values": s["values"][::-1]} for s in series]
    multi = len(series) > 1
    fmt = _number_format(spec)
    xl_type = {
        "bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "horizontal_bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "stacked_bar": XL_CHART_TYPE.COLUMN_STACKED, "line": XL_CHART_TYPE.LINE_MARKERS,
        "area": XL_CHART_TYPE.AREA, "pie": XL_CHART_TYPE.PIE, "donut": XL_CHART_TYPE.DOUGHNUT,
    }[kind]

    data = CategoryChartData(number_format=fmt)
    data.categories = labels
    for s in series:
        data.add_series(s["name"], s["values"])
    chart = slide.shapes.add_chart(xl_type, left, top, width, height, data).chart
    chart.font.size = Pt(12)
    chart.font.color.rgb = _c("text")

    chart.has_title = True
    chart.chart_title.text_frame.text = spec["title"]
    title_font = chart.chart_title.text_frame.paragraphs[0].font
    title_font.size, title_font.bold, title_font.color.rgb = Pt(16), True, _c("text")

    plot = chart.plots[0]
    # Value labels only when they won't crowd: few points, and never on areas or multi-line charts
    show_labels = len(labels) * len(series) <= 12 and kind != "area" and not (kind == "line" and multi)

    if kind in ("pie", "donut"):
        for i, point in enumerate(plot.series[0].points):
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = _rgb(_pal(i))
            point.format.line.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.RIGHT
        chart.legend.include_in_layout = False
        plot.has_data_labels = True
        labels_fmt = plot.data_labels
        labels_fmt.show_value, labels_fmt.show_percentage = False, True
        labels_fmt.number_format, labels_fmt.number_format_is_linked = "0%", False
        labels_fmt.font.size, labels_fmt.font.bold = Pt(13), True
        if kind == "pie":
            labels_fmt.position = XL_LABEL_POSITION.OUTSIDE_END
        else:
            labels_fmt.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            hole = plot._element.find(qn("c:holeSize"))
            if hole is not None:
                hole.set("val", "55")
        return chart

    for i, s in enumerate(plot.series):
        color = _rgb(_pal(i))
        if kind == "line":
            s.smooth = False
            s.format.line.color.rgb = color
            s.format.line.width = Pt(2.75)
            s.marker.style, s.marker.size = XL_MARKER_STYLE.CIRCLE, 8
            s.marker.format.fill.solid()
            s.marker.format.fill.fore_color.rgb = color
            s.marker.format.line.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        else:
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = color
    if kind in ("bar", "horizontal_bar", "stacked_bar"):
        plot.gap_width = 60
        if multi and kind != "stacked_bar":
            plot.overlap = -10
        if not multi and spec.get("highlight_label") in labels:
            point = plot.series[0].points[labels.index(spec["highlight_label"])]
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = _rgb(_pal(1))

    chart.has_legend = multi
    if multi:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

    value_axis, category_axis = chart.value_axis, chart.category_axis
    value_axis.has_major_gridlines = True
    value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xD9, 0xD9, 0xD9)
    value_axis.format.line.fill.background()
    value_axis.tick_labels.font.size = Pt(11)
    value_axis.tick_labels.font.color.rgb = _c("muted")
    value_axis.tick_labels.number_format, value_axis.tick_labels.number_format_is_linked = fmt, False
    if spec.get("y_label"):
        value_axis.has_title = True
        value_axis.axis_title.text_frame.text = spec["y_label"]
        axis_font = value_axis.axis_title.text_frame.paragraphs[0].font
        axis_font.size, axis_font.bold, axis_font.color.rgb = Pt(11), False, _c("muted")
    category_axis.format.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)
    category_axis.tick_labels.font.size = Pt(11)

    if show_labels:
        plot.has_data_labels = True
        labels_fmt = plot.data_labels
        labels_fmt.number_format, labels_fmt.number_format_is_linked = fmt, False
        labels_fmt.font.size = Pt(11)
        if kind == "stacked_bar":
            labels_fmt.position = XL_LABEL_POSITION.CENTER
            labels_fmt.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        elif kind == "line":
            labels_fmt.position = XL_LABEL_POSITION.ABOVE
        else:
            labels_fmt.position = XL_LABEL_POSITION.OUTSIDE_END
    return chart


# ======================================================================
# query_data: get one exact number (or a ranked list) from a spreadsheet
# ======================================================================
def _load_table(file_name, sheet_name=None):
    """Reads a CSV or Excel file from the sources folder into a DataFrame."""
    # The error text goes straight back to the model, so name the spreadsheets it SHOULD use
    # (otherwise it tends to give up after trying a .txt or .pdf file).
    spreadsheets = [f for f in sorted(os.listdir(SOURCE_FOLDER)) if f.lower().endswith((".csv", ".xlsx", ".xls"))]
    hint = f" Spreadsheets available: {spreadsheets}" if spreadsheets else " There are no spreadsheets in this project."
    if not file_name.lower().endswith((".csv", ".xlsx", ".xls")):
        raise ValueError(f"'{file_name}' is not a spreadsheet. This tool only works on .csv, .xlsx and .xls files.{hint}")
    path = os.path.join(SOURCE_FOLDER, file_name)
    if not os.path.exists(path):
        raise FileNotFoundError(f"File not found: {file_name}.{hint}")
    if file_name.lower().endswith(".csv"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet_name or 0)


@tool
def query_data(
    file_name: str,
    value_column: Annotated[str, "Column to calculate on"],
    aggregation: Annotated[Literal["sum", "mean", "count", "min", "max", "median"],
                           "Use 'sum' for totals, including 'which month/region/product had the highest or lowest revenue' (highest TOTAL). "
                           "Use 'max'/'min' ONLY for the single largest/smallest row value, such as the biggest individual order."] = "sum",
    group_by: Annotated[Optional[str], "Column to group by, e.g. Region"] = None,
    filter_column: Annotated[Optional[str], "Column to filter on"] = None,
    filter_value: Annotated[Optional[str], "Keep only rows where filter_column equals this"] = None,
    sheet_name: Annotated[Optional[str], "Optional sheet name"] = None,
    top_n: Annotated[int, "How many groups to return, largest first"] = 10,
) -> str:
    """
    Use this tool to calculate an exact number from a spreadsheet: optionally filter rows, optionally group by a column, then sum, mean, count, min, max or median.
    ALWAYS use it whenever a slide, chart, table or answer needs a specific number that summarize_excel did not already give you (for example one region's total, the top 5 products or an average).
    Use group_by for any breakdown, such as revenue by month, by region or by product. summarize_excel does NOT give these breakdowns.
    "Highest/best/top month, region or product" means the highest TOTAL: use aggregation 'sum' with group_by. Do NOT use 'max' for that, because 'max' returns the largest single row, not the total.
    NEVER calculate, round or guess numbers yourself. Call this tool instead.
    Use column names exactly as summarize_excel returned them.
    """
    df = _load_table(file_name, sheet_name)
    for col in [value_column, group_by, filter_column]:
        if col and col not in df.columns:
            return f"Column '{col}' not found. Columns are: {list(df.columns)}"

    description = f"{aggregation} of {value_column}"
    if filter_column and filter_value is not None:
        df = df[df[filter_column].astype(str).str.strip().str.lower() == str(filter_value).strip().lower()]
        description += f" where {filter_column} = {filter_value}"
        if df.empty:
            return f"No rows where {filter_column} = {filter_value}."

    if aggregation == "count":
        values = df[value_column]
    else:
        values = pd.to_numeric(df[value_column], errors="coerce")

    if not group_by:
        result = getattr(values, aggregation)()
        return f"{description}: {result:,.2f} (from {len(df)} rows in {file_name})"

    grouped = getattr(values.groupby(df[group_by]), aggregation)().sort_values(ascending=False)
    lines = [f"{description} by {group_by} (from {len(df)} rows in {file_name}):"]
    # For totals, include each group's share of the grand total, worked out here in code.
    # Left to itself the model sometimes divides by a "target" it saw in a document instead of
    # the real total, so we hand it the right percentage rather than ask it to find the denominator.
    grand_total = grouped.sum() if aggregation == "sum" else 0
    for name, value in grouped.head(top_n).items():
        share = f" ({value / grand_total * 100:.2f}% of the total)" if grand_total else ""
        lines.append(f"- {name}: {value:,.2f}{share}")
    if len(grouped) > top_n:
        lines.append(f"... {len(grouped) - top_n} more groups not shown")
    if grand_total:
        lines.append(f"Total across all {len(grouped)} {group_by} groups: {grand_total:,.2f}")
    return "\n".join(lines)


# ======================================================================
# build_pptx: several slide designs + speaker notes
# ======================================================================
LAYOUTS = ["bullets", "section", "big_number", "two_column", "table", "quote", "chart", "kpis", "timeline"]


class KPI(TypedDict):
    """One KPI card: a short headline figure and what it means."""
    value: Required[Annotated[str, "Short figure, under 10 characters, e.g. '-6%' or '$4.2M'"]]
    label: Required[Annotated[str, "What the figure means, under 6 words"]]


class TimelineEvent(TypedDict):
    """One point on a timeline."""
    date: Required[Annotated[str, "Short date, e.g. 'Nov 3' or 'Q2 2025'"]]
    text: Required[Annotated[str, "What happened, under 12 words"]]


class SlideSpec(TypedDict):
    """
    One slide in the approved outline. ALWAYS fill title and source.
    Fill ONLY the fields that the chosen layout uses.
    """
    title: Required[str]
    layout: NotRequired[Annotated[
        Literal["bullets", "section", "big_number", "two_column", "table", "quote", "chart", "kpis", "timeline"],
        "Slide design. bullets (default, optional chart on the right) | section (divider) | big_number (one headline figure) "
        "| two_column (compare two things) | table (small data table) | quote (customer/leader quote) "
        "| chart (one full-width chart + takeaway) | kpis (2-4 headline figures as colored cards) | timeline (3-6 dated events in order)",
    ]]
    bullets: NotRequired[Annotated[list[str], "Bullets. Left column for two_column; subtitle for section; takeaway (first bullet) for table/chart; supporting points for big_number/kpis"]]
    source: Required[Annotated[str, "Source file name(s). Empty only for section slides"]]
    notes: NotRequired[Annotated[str, "Speaker notes: 2-4 sentences the presenter can say"]]
    chart_file: NotRequired[Annotated[str, "bullets or chart layout: path returned by make_chart"]]
    big_number: NotRequired[Annotated[str, "big_number layout: the figure, e.g. '$4.2M' or '+18%'"]]
    big_number_label: NotRequired[Annotated[str, "big_number layout: what the figure means"]]
    left_heading: NotRequired[Annotated[str, "two_column layout: heading over the left bullets"]]
    right_heading: NotRequired[Annotated[str, "two_column layout: heading over the right bullets"]]
    right_bullets: NotRequired[Annotated[list[str], "two_column layout: right column bullets"]]
    table_rows: NotRequired[Annotated[list[list[str]], "table layout: first row is the header. Max 8 rows x 6 columns"]]
    quote: NotRequired[Annotated[str, "quote layout: the quote text"]]
    quote_by: NotRequired[Annotated[str, "quote layout: who said it"]]
    kpis: NotRequired[Annotated[list[KPI], "kpis layout: 2-4 cards"]]
    events: NotRequired[Annotated[list[TimelineEvent], "timeline layout: 3-6 events, oldest first"]]


WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# Shape names. build_pptx names its shapes so review_deck can find them later.
TITLE, SOURCE, BULLETS, SECTION_BG, BIG_NUMBER, KPI_VALUE = "Title", "Source", "Bullets", "SectionBackground", "BigNumber", "KPI"


def _rect(slide, left, top, width, height, color, name=None, rounded=False):
    """Adds a solid rectangle (optionally with rounded corners) with no outline."""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE, left, top, width, height)
    if rounded:
        shape.adjustments[0] = 0.08
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    shape.shadow.inherit = False
    if name:
        shape.name = name
    return shape


def _text(slide, left, top, width, height, text, size, color=None, bold=False, italic=False, name=None,
          align=None, anchor=None):
    """Adds a text box with one styled line of text."""
    box = slide.shapes.add_textbox(left, top, width, height)
    frame = box.text_frame
    frame.word_wrap = True
    if anchor:
        frame.vertical_anchor = anchor
    frame.text = text
    paragraph = frame.paragraphs[0]
    paragraph.font.size = Pt(size)
    if align:
        paragraph.alignment = align
    for run in paragraph.runs:
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color if color is not None else _c("text")
    if name:
        box.name = name
    return box


def _bullets(slide, left, top, width, height, bullets, size=20, name=BULLETS, dot_color=None):
    """Adds a text box with one bullet per paragraph; the bullet dot is in a theme color."""
    box = slide.shapes.add_textbox(left, top, width, height)
    box.name = name
    frame = box.text_frame
    frame.word_wrap = True
    for i, bullet in enumerate(bullets):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.font.size = Pt(size)
        paragraph.space_after = Pt(12)
        dot, words = paragraph.add_run(), paragraph.add_run()
        dot.text, words.text = "•  ", bullet
        dot.font.size, dot.font.bold = Pt(size), True
        dot.font.color.rgb = dot_color or _rgb(_pal(0))
        words.font.size = Pt(size)
        words.font.color.rgb = _c("text")
    return box


def _color_stripe(prs, slide, top, height=Inches(0.12)):
    """A thin multi-color band made of the palette colors (title and section slides)."""
    n = len(_theme["palette"])
    seg = prs.slide_width // n
    for i in range(n):
        width = prs.slide_width - seg * i if i == n - 1 else seg
        _rect(slide, seg * i, top, width, height, _rgb(_pal(i)))


def _title_bar(prs, slide, title):
    """Dark bar with an accent stripe and the white slide title."""
    _rect(slide, 0, 0, prs.slide_width, Inches(1.25), _c("dark"))
    _rect(slide, 0, Inches(1.25), prs.slide_width, Inches(0.08), _c("accent"))
    _text(slide, Inches(0.6), Inches(0.2), Inches(12.1), Inches(0.9), title, 30, WHITE, bold=True, name=TITLE,
          anchor=MSO_ANCHOR.MIDDLE)


def _footer(prs, slide, deck_title, number, on_dark=False):
    """Deck title on the left and the slide number on the right, under a thin rule."""
    color = _c("light") if on_dark else _c("muted")
    if not on_dark:
        _rect(slide, Inches(0.6), Inches(7.0), prs.slide_width - Inches(1.2), Inches(0.015), RGBColor(0xD9, 0xD9, 0xD9))
    _text(slide, Inches(0.6), Inches(7.03), Inches(9), Inches(0.35), deck_title, 10, color)
    _text(slide, Inches(11.2), Inches(7.03), Inches(1.53), Inches(0.35), str(number), 10, color, bold=True, align=PP_ALIGN.RIGHT)


def _place_chart(slide, chart_file, left, top, width, height, warnings, number):
    """Adds a chart from make_chart: a native chart for .json specs, a picture for older .png charts."""
    if not chart_file:
        return False
    if not os.path.exists(chart_file):
        warnings.append(f"Slide {number}: chart file not found ({chart_file}); slide built without it.")
        return False
    if chart_file.lower().endswith(".json"):
        with open(chart_file, encoding="utf-8") as f:
            _add_native_chart(slide, json.load(f), left, top, width, height)
    else:
        slide.shapes.add_picture(chart_file, left, top, width=width)
    return True


@tool
def build_pptx(
    deck_title: str,
    slides: list[SlideSpec],
    file_name: Annotated[str, "Ends with .pptx"] = "draft_deck.pptx",
) -> str:
    """
    Use this tool to build the .pptx deck from the approved outline.
    Call it ONLY after the user has clearly approved the outline. NEVER call it while you are still proposing or revising the storyline.
    Call make_chart for every chart first and pass the returned paths as chart_file.
    Choose a layout for each slide and vary them. ALWAYS give every slide except section slides a source and speaker notes.
    ALWAYS call review_deck right after this tool.
    The title slide is created automatically from deck_title: do NOT add a title slide to `slides`. Start `slides` with the first content slide.
    """
    prs = Presentation()
    prs.slide_width = Inches(13.333)   # widescreen 16:9
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]
    warnings = []

    # The model often starts `slides` with a slide titled like the deck, which would give the
    # deck two identical title slides (and send the agent into a rebuild loop, because
    # review_deck flags it). Drop that slide here instead of relying on the model to notice.
    if slides and (slides[0].get("title") or "").strip().lower() == deck_title.strip().lower():
        slides = slides[1:]
        warnings.append("The first slide repeated the deck title, so it was removed (the title slide is made from deck_title).")
    dark, light = _c("dark"), _c("light")

    # ---- Title slide ----
    first = prs.slides.add_slide(blank_layout)
    _rect(first, 0, 0, prs.slide_width, prs.slide_height, dark, name=SECTION_BG)
    _rect(first, Inches(1), Inches(2.6), Inches(2), Inches(0.12), _c("accent"))
    _text(first, Inches(1), Inches(2.8), Inches(11), Inches(2), deck_title, 44, WHITE, bold=True, name=TITLE)
    _color_stripe(prs, first, prs.slide_height - Inches(0.25), Inches(0.25))

    # ---- Content slides ----
    for number, info in enumerate(slides, start=2):
        slide = prs.slides.add_slide(blank_layout)
        layout = info.get("layout") or "bullets"
        if layout not in LAYOUTS:
            warnings.append(f"Slide {number}: unknown layout '{layout}', used 'bullets'.")
            layout = "bullets"
        title = info.get("title", "")
        bullets = info.get("bullets") or []

        if layout == "section":
            # Full dark divider slide, like the title slide
            _rect(slide, 0, 0, prs.slide_width, prs.slide_height, dark, name=SECTION_BG)
            _rect(slide, Inches(1), Inches(2.9), Inches(1.5), Inches(0.1), _c("accent"))
            _text(slide, Inches(1), Inches(3.1), Inches(11), Inches(1.2), title, 40, WHITE, bold=True, name=TITLE)
            if bullets:
                _text(slide, Inches(1), Inches(4.3), Inches(11), Inches(1), bullets[0], 20, light)
            _color_stripe(prs, slide, prs.slide_height - Inches(0.12))

        elif layout == "big_number":
            _title_bar(prs, slide, title)
            figure = info.get("big_number", "")
            if not figure:
                warnings.append(f"Slide {number}: big_number layout but no big_number given.")
            _rect(slide, Inches(0.6), Inches(1.75), Inches(0.12), Inches(2.4), _rgb(_pal(1)))
            _text(slide, Inches(0.95), Inches(1.65), Inches(11.8), Inches(1.8), figure, 96, _rgb(_pal(0)), bold=True, name=BIG_NUMBER)
            _text(slide, Inches(0.95), Inches(3.45), Inches(11.8), Inches(0.8), info.get("big_number_label", ""), 24, _c("muted"))
            if bullets:
                _bullets(slide, Inches(0.6), Inches(4.5), Inches(12.1), Inches(2.0), bullets, size=18)

        elif layout == "two_column":
            _title_bar(prs, slide, title)
            for col, (x, heading, items, name) in enumerate([
                (Inches(0.6), info.get("left_heading", ""), bullets, BULLETS),
                (Inches(6.85), info.get("right_heading", ""), info.get("right_bullets") or [], BULLETS + " Right"),
            ]):
                color = _rgb(_pal(col))
                _rect(slide, x, Inches(1.7), Inches(5.9), Inches(4.75), light, rounded=True)
                _text(slide, x + Inches(0.3), Inches(1.9), Inches(5.3), Inches(0.6), heading, 22, color, bold=True)
                _rect(slide, x + Inches(0.3), Inches(2.5), Inches(1.0), Inches(0.06), color)
                _bullets(slide, x + Inches(0.3), Inches(2.65), Inches(5.3), Inches(3.7), items, size=18, name=name, dot_color=color)

        elif layout == "table":
            _title_bar(prs, slide, title)
            rows = [[str(cell) for cell in row] for row in (info.get("table_rows") or []) if row]
            if len(rows) > 8 or any(len(r) > 6 for r in rows):
                warnings.append(f"Slide {number}: table cut down to 8 rows x 6 columns.")
            rows = [r[:6] for r in rows[:8]]
            if not rows:
                warnings.append(f"Slide {number}: table layout but no table_rows given.")
            else:
                n_cols = max(len(r) for r in rows)
                table = slide.shapes.add_table(len(rows), n_cols, Inches(0.6), Inches(1.7), Inches(12.1), Inches(0.5) * len(rows)).table
                for r, row in enumerate(rows):
                    for c in range(n_cols):
                        cell = table.cell(r, c)
                        cell.text = row[c] if c < len(row) else ""
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = dark if r == 0 else (light if r % 2 == 0 else WHITE)
                        for paragraph in cell.text_frame.paragraphs:
                            for run in paragraph.runs:
                                run.font.size = Pt(16 if r == 0 else 14)
                                run.font.bold = r == 0
                                run.font.color.rgb = WHITE if r == 0 else _c("text")
            if bullets:
                _rect(slide, Inches(0.6), Inches(6.0), Inches(0.08), Inches(0.5), _rgb(_pal(1)))
                _text(slide, Inches(0.8), Inches(6.0), Inches(11.9), Inches(0.5), "Takeaway: " + bullets[0], 18, bold=True, name=BULLETS)

        elif layout == "quote":
            _title_bar(prs, slide, title)
            _text(slide, Inches(0.7), Inches(1.4), Inches(1.5), Inches(1.6), "“", 120, _rgb(_pal(1)), bold=True)
            _rect(slide, Inches(0.8), Inches(2.6), Inches(0.12), Inches(2.4), _rgb(_pal(0)))
            _text(slide, Inches(1.2), Inches(2.5), Inches(11), Inches(2.6), info.get("quote", ""), 32, italic=True, name="Quote")
            if info.get("quote_by"):
                _text(slide, Inches(1.2), Inches(5.2), Inches(11), Inches(0.6), "— " + info["quote_by"], 20, _rgb(_pal(0)), bold=True)

        elif layout == "chart":
            _title_bar(prs, slide, title)
            height = Inches(4.2) if bullets else Inches(4.9)
            if not _place_chart(slide, info.get("chart_file"), Inches(0.6), Inches(1.55), Inches(12.1), height, warnings, number):
                warnings.append(f"Slide {number}: chart layout but no usable chart_file.")
            if bullets:
                _rect(slide, Inches(0.6), Inches(5.95), Inches(0.08), Inches(0.5), _rgb(_pal(1)))
                _text(slide, Inches(0.8), Inches(5.95), Inches(11.9), Inches(0.5), "Takeaway: " + bullets[0], 18, bold=True, name=BULLETS)

        elif layout == "kpis":
            _title_bar(prs, slide, title)
            kpis = (info.get("kpis") or [])[:4]
            if len(kpis) < 2:
                warnings.append(f"Slide {number}: kpis layout needs 2-4 kpis.")
            if len(info.get("kpis") or []) > 4:
                warnings.append(f"Slide {number}: only the first 4 kpis were used.")
            gap = Inches(0.3)
            card_w = (Inches(12.1) - gap * (len(kpis) - 1)) // max(1, len(kpis))
            for i, kpi in enumerate(kpis):
                color = _pal(i)
                x = Inches(0.6) + (card_w + gap) * i
                _rect(slide, x, Inches(1.8), card_w, Inches(2.6), _rgb(color), rounded=True)
                on = _rgb(_text_on(color))
                _text(slide, x + Inches(0.25), Inches(2.0), card_w - Inches(0.5), Inches(1.3), kpi.get("value", ""), 48, on,
                      bold=True, name=f"{KPI_VALUE} {i + 1}", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
                _text(slide, x + Inches(0.25), Inches(3.3), card_w - Inches(0.5), Inches(0.9), kpi.get("label", ""), 16, on,
                      align=PP_ALIGN.CENTER)
            if bullets:
                _bullets(slide, Inches(0.6), Inches(4.75), Inches(12.1), Inches(1.75), bullets, size=18)

        elif layout == "timeline":
            _title_bar(prs, slide, title)
            events = (info.get("events") or [])[:6]
            if len(events) < 2:
                warnings.append(f"Slide {number}: timeline layout needs 3-6 events.")
            if len(info.get("events") or []) > 6:
                warnings.append(f"Slide {number}: only the first 6 events were used.")
            line_y, span_left, span = Inches(3.6), Inches(0.6), Inches(12.1)
            _rect(slide, span_left, line_y, span, Inches(0.06), RGBColor(0xBF, 0xBF, 0xBF))
            slot = span // max(1, len(events))
            dot = Inches(0.4)
            for i, event in enumerate(events):
                color = _rgb(_pal(i))
                center = span_left + slot * i + slot // 2
                circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, center - dot // 2, line_y + Inches(0.03) - dot // 2, dot, dot)
                circle.fill.solid()
                circle.fill.fore_color.rgb = color
                circle.line.color.rgb = WHITE
                circle.line.width = Pt(2.5)
                circle.shadow.inherit = False
                box_w = slot - Inches(0.2)
                _text(slide, center - box_w // 2, Inches(2.6), box_w, Inches(0.7), event.get("date", ""), 18, color,
                      bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
                _text(slide, center - box_w // 2, Inches(4.0), box_w, Inches(2.3), event.get("text", ""), 15,
                      name=f"{BULLETS} Timeline {i + 1}", align=PP_ALIGN.CENTER)

        else:  # bullets (default), with an optional chart on the right
            _title_bar(prs, slide, title)
            chart_file = info.get("chart_file")
            has_chart = bool(chart_file) and os.path.exists(chart_file)
            _bullets(slide, Inches(0.6), Inches(1.75), Inches(5.9) if has_chart else Inches(12.1), Inches(4.7), bullets)
            _place_chart(slide, chart_file, Inches(6.75), Inches(1.6), Inches(6.0), Inches(4.85), warnings, number)

        # Source note at the bottom (every layout except section)
        source = info.get("source", "")
        if source and layout != "section":
            _text(slide, Inches(0.6), Inches(6.55), Inches(12.1), Inches(0.4), "Source: " + source, 12, _c("muted"), italic=True, name=SOURCE)

        _footer(prs, slide, deck_title, number, on_dark=layout == "section")

        # Speaker notes
        if info.get("notes"):
            slide.notes_slide.notes_text_frame.text = info["notes"]

    path = os.path.join(DECK_FOLDER, file_name)
    prs.save(path)
    result = f"Deck saved: {path} ({len(slides) + 1} slides including the title slide)."
    if warnings:
        result += "\nWarnings:\n" + "\n".join("- " + w for w in warnings)
    return result + f"\nNext: call review_deck with file_name='{file_name}' to check it."


# ======================================================================
# review_deck: check a built deck against the rules before the user sees it
# ======================================================================
def _may_overflow(box):
    """Rough guess at whether the text is taller than its box."""
    paragraphs = [p for p in box.text_frame.paragraphs if p.text.strip()]
    if not paragraphs:
        return False
    font_pt = paragraphs[0].font.size.pt if paragraphs[0].font.size else 20
    width_pt, height_pt = box.width / 12700, box.height / 12700   # 12700 EMU per point
    chars_per_line = max(1, int(width_pt / (font_pt * 0.5)))
    lines = sum(max(1, math.ceil(len(p.text) / chars_per_line)) for p in paragraphs)
    needed = lines * font_pt * 1.2 + len(paragraphs) * 12
    return needed > height_pt


@tool
def review_deck(file_name: Annotated[str, "The .pptx file name in the output folder"] = "draft_deck.pptx") -> str:
    """
    Use this tool to check a built deck for rule breaks: long titles or bullets, too many bullets, missing sources or speaker notes, text likely to overflow, and repeated titles.
    ALWAYS call it right after EVERY build_pptx call, using the same file_name.
    If it reports problems, fix them in the slides and call build_pptx again with the same file_name, then call this tool again.
    Rebuild at most 2 times. After that, tell the user which problems remain.
    """
    path = os.path.join(DECK_FOLDER, file_name)
    if not os.path.exists(path):
        return f"Deck not found: {file_name}"

    deck = Presentation(path)
    problems = []
    seen_titles = {}

    for number, slide in enumerate(deck.slides, start=1):
        shapes = {}
        for shape in slide.shapes:
            shapes.setdefault(shape.name, shape)
        title = shapes[TITLE].text_frame.text.strip() if TITLE in shapes else ""
        where = f"Slide {number} ('{title[:40]}')"

        if not title:
            problems.append(f"Slide {number}: has no title.")
        elif len(title.split()) > 10:
            problems.append(f"{where}: title is {len(title.split())} words (max 10).")
        if title:
            key = title.lower()
            if key in seen_titles:
                hint = (" Slide 1 is the title slide that build_pptx creates from deck_title, so remove this slide from `slides`."
                        if seen_titles[key] == 1 else " Give it a different title.")
                problems.append(f"{where}: same title as slide {seen_titles[key]}.{hint}")
            seen_titles.setdefault(key, number)

        if number == 1:
            continue   # title slide needs no source or notes
        is_section = SECTION_BG in shapes

        for shape in slide.shapes:
            if not (shape.has_text_frame and shape.name.startswith(BULLETS)):
                continue
            bullets = [p.text.replace("•", "").strip() for p in shape.text_frame.paragraphs if p.text.strip()]
            if len(bullets) > 5:
                problems.append(f"{where}: {len(bullets)} bullets in one box (max 5).")
            too_long = [b for b in bullets if len(b.removeprefix("Takeaway:").split()) > 20]
            if too_long:
                problems.append(f"{where}: {len(too_long)} bullet(s) over 20 words, e.g. '{too_long[0][:50]}...'")
            if _may_overflow(shape):
                problems.append(f"{where}: text may overflow its box - shorten or split the slide.")

        if BIG_NUMBER in shapes and len(shapes[BIG_NUMBER].text_frame.text) > 10:
            problems.append(f"{where}: big number is too long to fit; keep it under 10 characters.")
        long_kpis = [s.text_frame.text for s in slide.shapes if s.name.startswith(KPI_VALUE + " ") and len(s.text_frame.text) > 10]
        if long_kpis:
            problems.append(f"{where}: KPI value '{long_kpis[0]}' is too long to fit; keep each under 10 characters.")
        if not is_section and SOURCE not in shapes:
            problems.append(f"{where}: no source listed.")
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if not is_section and not notes:
            problems.append(f"{where}: no speaker notes.")

    if not problems:
        return f"No problems found in {file_name} ({len(deck.slides)} slides). It is ready for the user."
    return (f"Found {len(problems)} problem(s) in {file_name}:\n" + "\n".join("- " + p for p in problems)
            + "\nFix these in the outline and call build_pptx again with the same file_name.")


# ----------------------------------------------------------------------
# calculate: exact arithmetic, because language models slip on division
# ----------------------------------------------------------------------
_ALLOWED_OPERATORS = {
    ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv,
    ast.FloorDiv: operator.floordiv, ast.Mod: operator.mod, ast.Pow: operator.pow,
}


def _eval_arithmetic(node):
    """Evaluates a parsed expression, allowing only numbers and basic arithmetic (never names or calls)."""
    if isinstance(node, ast.Expression):
        return _eval_arithmetic(node.body)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
        return node.value
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.USub, ast.UAdd)):
        value = _eval_arithmetic(node.operand)
        return -value if isinstance(node.op, ast.USub) else value
    if isinstance(node, ast.BinOp) and type(node.op) in _ALLOWED_OPERATORS:
        left, right = _eval_arithmetic(node.left), _eval_arithmetic(node.right)
        if isinstance(node.op, ast.Pow) and abs(right) > 100:
            raise ValueError("exponent too large")
        return _ALLOWED_OPERATORS[type(node.op)](left, right)
    raise ValueError("only numbers and + - * / ** % ( ) are allowed")


@tool
def calculate(expression: Annotated[str, "Arithmetic on plain numbers, e.g. '179629.49 / 587462.46 * 100' or '206051.78 - 184955.94'"]) -> str:
    """
    Use this tool for ANY arithmetic on numbers you already have from other tools or the user: a percentage, share, difference, ratio, growth rate, or the sum or average of a few numbers.
    ALWAYS use it instead of doing the math in your head, because language models make small arithmetic mistakes (especially division).
    Do NOT use it to look up data in a file (use query_data) or for anything that is not arithmetic.
    Write plain numbers only (no $ or % signs); commas are fine. Operators: + - * / ** % and parentheses.
    """
    cleaned = expression.replace(",", "").replace("$", "").strip()
    try:
        result = _eval_arithmetic(ast.parse(cleaned, mode="eval"))
    except ZeroDivisionError:
        return "Calculation error: division by zero. Check the numbers and try again."
    except (SyntaxError, ValueError) as error:  # bad input goes back to the model instead of crashing
        return f"Calculation error: could not evaluate '{expression}' ({error}). Use plain numbers and + - * / ** % ( )."
    return f"{cleaned} = {round(result, 4)}"


# ----------------------------------------------------------------------
# Tool registry
# ----------------------------------------------------------------------
# All of the agent's tools, as LangChain @tool objects. To add, remove, or edit
# a tool, just change this list and its function above - the OpenAI schema
# (TOOLS) is generated automatically from each function's type hints, defaults,
# and docstring, so there is no parallel description dict to keep in sync.
DECK_TOOLS = [list_sources, read_source, summarize_excel, query_data, calculate, make_chart, build_pptx, review_deck]

# OpenAI-format tool schemas, derived straight from the @tool objects.
TOOLS = [convert_to_openai_tool(t) for t in DECK_TOOLS]

# Lets us find a tool by the name the model uses.
TOOL_FUNCTIONS = {t.name: t for t in DECK_TOOLS}


def run_tool(name, arguments):
    """Runs one tool and returns its result as text."""
    try:
        tool_obj = TOOL_FUNCTIONS[name]
        return str(tool_obj.invoke(arguments))
    except Exception as error:
        return f"Tool error: {error}"
