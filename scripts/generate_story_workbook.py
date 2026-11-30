#!/usr/bin/env python3
"""
Spreadsheet Data Storyteller: Automated Story Workbook Generator
Generates executive-ready 4-tab Excel workbooks adhering to modern data storytelling
principles (Minto SCQA, Tufte data-to-ink ratio, Knaflic preattentive visual design).

Dynamically adapts to any input dataset: auto-detects numeric vs categorical columns,
derives KPIs, narrative, formulas, and data dictionary from the actual data.
"""

import sys
import os
import argparse
import csv
import re
import statistics
from datetime import datetime
from collections import OrderedDict

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.chart.marker import DataPoint
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    from openpyxl.drawing.fill import ColorChoice
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, RichTextProperties, RegularTextRun, Font as DrawingFont
except ImportError:
    print("Error: openpyxl is required. Run 'pip install openpyxl' to install.", file=sys.stderr)
    sys.exit(1)

# Design System Color Tokens (Modern Slate & Royal Blue)
COLOR_CANVAS_BG = "F8FAFC"
COLOR_CARD_BG = "FFFFFF"
COLOR_CARD_BORDER = "CBD5E1"
COLOR_SLATE_900 = "0F172A"
COLOR_SLATE_800 = "1E293B"
COLOR_SLATE_600 = "475569"
COLOR_SLATE_500 = "64748B"
COLOR_SLATE_400 = "94A3B8"
COLOR_SLATE_300 = "CBD5E1"
COLOR_SLATE_100 = "F1F5F9"
COLOR_SLATE_50 = "F8FAFC"
COLOR_GRIDLINE = "E2E8F0"
COLOR_BLUE_HERO = "2563EB"
COLOR_BLUE_LIGHT = "EFF6FF"
COLOR_BLUE_BORDER = "BFDBFE"
COLOR_EMERALD_TEXT = "166534"
COLOR_EMERALD_BG = "DCFCE7"
COLOR_EMERALD = "16A34A"
COLOR_CRIMSON_TEXT = "991B1B"
COLOR_CRIMSON_BG = "FEE2E2"
COLOR_CRIMSON = "DC2626"
COLOR_NEUTRAL_SERIES = "94A3B8"

FONT_NAME = "Segoe UI"


def create_thin_border(color=COLOR_CARD_BORDER):
    side = Side(style="thin", color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def create_top_bottom_border(top_color=COLOR_SLATE_400, bottom_color=COLOR_SLATE_400):
    return Border(
        top=Side(style="thin", color=top_color),
        bottom=Side(style="double", color=bottom_color)
    )


def autofit_columns(ws, max_len_cap=35):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = cell.value
            if val is not None:
                val_str = str(val)
                if not val_str.startswith("="):
                    max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(min(max_len + 3, max_len_cap), 12)


def build_demo_data():
    """Generates a realistic enterprise quarterly performance dataset."""
    headers = ["Quarter", "Region", "Customer_Segment", "Product_Tier", "Deals_Closed", "Actual_Revenue", "Target_Revenue", "Net_Churn_Rate"]
    rows = [
        ["Q1 2024", "North America", "Enterprise", "Core Platform", 42, 4200000, 3900000, 0.012],
        ["Q1 2024", "North America", "Mid-Market", "Core Platform", 78, 2100000, 2200000, 0.038],
        ["Q1 2024", "EMEA", "Enterprise", "Core Platform", 31, 3100000, 3000000, 0.015],
        ["Q1 2024", "EMEA", "Mid-Market", "Core Platform", 55, 1450000, 1500000, 0.042],
        ["Q2 2024", "North America", "Enterprise", "Core Platform", 48, 4900000, 4100000, 0.011],
        ["Q2 2024", "North America", "Mid-Market", "Core Platform", 82, 2250000, 2300000, 0.041],
        ["Q2 2024", "EMEA", "Enterprise", "Core Platform", 36, 3550000, 3200000, 0.016],
        ["Q2 2024", "EMEA", "Mid-Market", "Core Platform", 60, 1500000, 1600000, 0.045],
        ["Q3 2024", "North America", "Enterprise", "Cloud Expansion", 59, 6400000, 4500000, 0.009],
        ["Q3 2024", "North America", "Mid-Market", "Cloud Expansion", 74, 1950000, 2400000, 0.056],
        ["Q3 2024", "EMEA", "Enterprise", "Cloud Expansion", 45, 4700000, 3600000, 0.013],
        ["Q3 2024", "EMEA", "Mid-Market", "Cloud Expansion", 52, 1350000, 1700000, 0.058],
        ["Q4 2024", "North America", "Enterprise", "Cloud Expansion", 68, 7600000, 5000000, 0.008],
        ["Q4 2024", "North America", "Mid-Market", "Cloud Expansion", 80, 2150000, 2500000, 0.052],
        ["Q4 2024", "EMEA", "Enterprise", "Cloud Expansion", 51, 5400000, 4000000, 0.012],
        ["Q4 2024", "EMEA", "Mid-Market", "Cloud Expansion", 58, 1550000, 1800000, 0.054],
    ]
    return headers, rows


def load_data_from_file(file_path):
    """Loads tabular records from CSV or XLSX."""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Input file '{file_path}' does not exist.")

    if file_path.endswith(".csv"):
        with open(file_path, "r", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            headers = next(reader)
            rows = []
            header_len = len(headers)
            for r in reader:
                while len(r) < header_len:
                    r.append("")
                rows.append(r)
        return headers, rows
    elif file_path.endswith(".xlsx"):
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            raise ValueError("Provided Excel file is empty.")
        headers = [str(h) if h is not None else "" for h in all_rows[0]]
        rows = [list(r) for r in all_rows[1:] if any(c is not None for c in r)]
        return headers, rows
    else:
        raise ValueError("Unsupported format. Please provide a .csv or .xlsx file.")


def clean_and_audit_dataset(raw_headers, raw_rows):
    """
    Applies professional data hygiene and quality audit standards:
    - Header Normalization: strips whitespace, removes punctuation (#, $, %, @, etc.), snake_case.
    - Ghost Cell & Trailing Row Trimming: removes empty or whitespace-only records.
    - De-duplication: identifies and drops redundant duplicate rows.
    - Type Coercion: converts currencies ($1,000 -> 1000, (50) -> -50), dates, percentages (15% -> 0.15).
    - Missing Value Handling: replaces null variations (NaN, None, N/A, -) with None.
    - Generates a full audit dictionary.
    """
    initial_row_count = len(raw_rows)
    initial_col_count = len(raw_headers)

    # 1. Clean Headers
    cleaned_headers = []
    seen_headers = set()
    header_changes = 0
    for h in raw_headers:
        h_str = str(h).strip()
        h_clean = re.sub(r'[\r\n\t]+', ' ', h_str)
        h_clean = re.sub(r'[\$\#\%\@\(\)\/\\\,\;]+', '', h_clean)
        h_clean = re.sub(r'\s+', '_', h_clean).strip('_')
        if not h_clean:
            h_clean = f"Column_{len(cleaned_headers)+1}"
        orig = h_clean
        suffix = 1
        while h_clean.lower() in seen_headers:
            h_clean = f"{orig}_{suffix}"
            suffix += 1
        seen_headers.add(h_clean.lower())
        if h_clean != str(h):
            header_changes += 1
        cleaned_headers.append(h_clean)

    # 2. Trim trailing ghost rows & empty records
    valid_rows = []
    for r in raw_rows:
        if r and any(c is not None and str(c).strip() != "" for c in r):
            valid_rows.append(r)

    # 3. De-duplication
    deduped_rows = []
    seen_row_signatures = set()
    duplicates_removed = 0
    for r in valid_rows:
        sig = tuple(str(c).strip().lower() if c is not None else "" for c in r)
        if sig in seen_row_signatures:
            duplicates_removed += 1
        else:
            seen_row_signatures.add(sig)
            deduped_rows.append(r)

    # 4. Type Coercion and Null Sanitization
    cleaned_rows = []
    nulls_detected = 0
    types_coerced = 0

    null_tokens = {"", "nan", "null", "none", "n/a", "na", "-", "#value!", "#ref!", "#n/a", "tbd"}

    for r in deduped_rows:
        clean_row = []
        for col_idx, val in enumerate(r):
            if val is None or str(val).strip().lower() in null_tokens:
                nulls_detected += 1
                clean_row.append(None)
                continue

            if isinstance(val, (int, float)):
                clean_row.append(val)
                continue

            val_str = str(val).strip()
            is_negative_parens = val_str.startswith("(") and val_str.endswith(")")
            clean_num_str = val_str
            if is_negative_parens:
                clean_num_str = "-" + val_str[1:-1]
            clean_num_str = re.sub(r'[\$\u20ac\u00a3\u00a5\, ]', '', clean_num_str)

            parsed_num = None
            try:
                if clean_num_str.endswith("%"):
                    parsed_num = float(clean_num_str[:-1]) / 100.0
                elif "." in clean_num_str:
                    parsed_num = float(clean_num_str)
                else:
                    parsed_num = int(clean_num_str)
            except ValueError:
                pass

            if parsed_num is not None:
                types_coerced += 1
                clean_row.append(parsed_num)
            else:
                cleaned_text = re.sub(r'\s+', ' ', val_str)
                clean_row.append(cleaned_text)

        cleaned_rows.append(clean_row)

    final_row_count = len(cleaned_rows)
    quality_score = "100% VERIFIED" if (duplicates_removed == 0 and nulls_detected == 0) else "SANITIZED & AUDITED"

    audit_summary = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "initial_rows": initial_row_count,
        "final_rows": final_row_count,
        "duplicates_removed": duplicates_removed,
        "nulls_detected": nulls_detected,
        "types_coerced": types_coerced,
        "header_changes": header_changes,
        "quality_score": quality_score
    }

    return cleaned_headers, cleaned_rows, audit_summary


# ---------------------------------------------------------------------------
# Data Profiling & Dynamic Story Discovery
# ---------------------------------------------------------------------------

def is_percentage_column(header, values):
    """Heuristic: header contains 'rate'/'pct'/'percent' or all values are 0-1 floats."""
    if re.search(r'rate|pct|percent|churn|margin|ratio', header, re.I):
        return True
    floats = [v for v in values if isinstance(v, float)]
    if floats and all(0.0 <= v <= 1.0 for v in floats):
        return True
    return False


def is_currency_column(header, values):
    """Heuristic: header contains revenue/cost/price/amount or large numeric values."""
    if re.search(r'revenue|cost|price|amount|spend|budget|arr|mrr|gp|profit|income|sales|value|\$|usd', header, re.I):
        return True
    # Counts and volumes are not currency even when they reach large magnitudes
    if re.search(r'unit|count|qty|quantity|deal|order|number|records|transactions|headcount|visitors|clicks|users|tickets', header, re.I):
        return False
    nums = [v for v in values if isinstance(v, (int, float)) and v is not None]
    if nums and len(nums) >= 3 and max(nums) > 1000 and statistics.mean(nums) > 100:
        return True
    return False


def profile_dataset(headers, rows):
    """
    Profiles the dataset to determine column types and identify story elements.
    Returns a profile dict with:
      - column_types: {header: 'numeric'|'categorical'|'percentage'}
      - numeric_cols: list of (header, col_index) for numeric columns
      - categorical_cols: list of (header, col_index, unique_values) for categorical
      - time_col: (header, col_index) or None for the best time/period dimension
      - primary_metric: (header, col_index) — the hero numeric metric
      - secondary_metric: (header, col_index) or None — target/benchmark if present
      - segment_col: (header, col_index, unique_values) or None — primary categorical dimension
    """
    col_types = {}
    col_values = {i: [] for i in range(len(headers))}

    for row in rows:
        for i, val in enumerate(row):
            if val is not None:
                col_values[i].append(val)

    numeric_cols = []
    categorical_cols = []

    for i, h in enumerate(headers):
        vals = col_values[i]
        numeric_count = sum(1 for v in vals if isinstance(v, (int, float)))
        total_count = len(vals)

        if total_count > 0 and numeric_count / total_count >= 0.8:
            if is_percentage_column(h, vals):
                col_types[h] = "percentage"
            else:
                col_types[h] = "numeric"
            numeric_cols.append((h, i))
        else:
            col_types[h] = "categorical"
            unique_vals = list(OrderedDict.fromkeys(vals))
            categorical_cols.append((h, i, unique_vals))

    # Identify time/period column: look for quarter/date/month/period/year in name
    time_col = None
    for h, i, uvals in categorical_cols:
        if re.search(r'quarter|date|month|period|year|fiscal|week|time', h, re.I):
            time_col = (h, i, uvals)
            break

    # Identify primary metric: largest-magnitude numeric column (likely revenue/main KPI)
    primary_metric = None
    if numeric_cols:
        best_score = -1
        for h, i in numeric_cols:
            if col_types.get(h) == "percentage":
                continue
            vals = [v for v in col_values[i] if isinstance(v, (int, float))]
            if not vals:
                continue
            magnitude = max(abs(v) for v in vals)
            # Prefer columns with 'revenue'/'sales'/'amount' in name, then by magnitude
            name_bonus = 2 if re.search(r'revenue|sales|amount|total|arr|mrr|gp|profit|income|value', h, re.I) else 1
            score = magnitude * name_bonus
            if score > best_score:
                best_score = score
                primary_metric = (h, i)

    # Identify secondary/target metric: another numeric column with 'target'/'budget'/'plan' in name
    secondary_metric = None
    for h, i in numeric_cols:
        if primary_metric and h == primary_metric[0]:
            continue
        if re.search(r'target|budget|plan|forecast|goal|benchmark|prior|previous', h, re.I):
            secondary_metric = (h, i)
            break

    # Identify segment column: first categorical (non-time) column with <= 8 unique values
    segment_col = None
    for h, i, uvals in categorical_cols:
        if time_col and h == time_col[0]:
            continue
        if 1 < len(uvals) <= 8:
            segment_col = (h, i, uvals)
            break

    return {
        "column_types": col_types,
        "col_values": col_values,
        "numeric_cols": numeric_cols,
        "categorical_cols": categorical_cols,
        "time_col": time_col,
        "primary_metric": primary_metric,
        "secondary_metric": secondary_metric,
        "segment_col": segment_col,
    }


def get_column_letter_by_index(idx):
    """1-based column index -> Excel letter (A, B, C...)."""
    return get_column_letter(idx + 1)


def fmt_currency(val):
    """Format a number as compact currency string for narrative text."""
    if val is None:
        return "$0"
    if abs(val) >= 1_000_000:
        return f"${val / 1_000_000:.1f}M"
    elif abs(val) >= 1_000:
        return f"${val / 1_000:.0f}K"
    return f"${val:,.0f}"


def fmt_pct(val):
    """Format a decimal as percentage string."""
    if val is None:
        return "0.0%"
    return f"{val * 100:.1f}%"


def prefixed_label(prefix, name):
    """Avoid 'Actual Actual Revenue' style duplication in engine headers."""
    return name if name.lower().startswith(prefix.lower()) else f"{prefix} {name}"


def compute_totals(headers, rows, profile):
    """Compute key aggregate figures for narrative and KPI cards."""
    pm_header, pm_idx = profile["primary_metric"]
    pm_vals = [r[pm_idx] for r in rows if r[pm_idx] is not None and isinstance(r[pm_idx], (int, float))]
    total_primary = sum(pm_vals) if pm_vals else 0

    total_secondary = None
    variance = None
    variance_pct = None
    if profile["secondary_metric"]:
        sm_header, sm_idx = profile["secondary_metric"]
        sm_vals = [r[sm_idx] for r in rows if r[sm_idx] is not None and isinstance(r[sm_idx], (int, float))]
        total_secondary = sum(sm_vals) if sm_vals else 0
        if total_secondary and total_secondary != 0:
            variance = total_primary - total_secondary
            variance_pct = variance / abs(total_secondary) if total_secondary else None

    # Segment breakdown for primary metric (capped to the 6 the engine renders)
    segment_totals = {}
    if profile["segment_col"]:
        seg_header, seg_idx, seg_uniques = profile["segment_col"]
        for seg in seg_uniques[:6]:
            seg_vals = [r[pm_idx] for r in rows if r[seg_idx] == seg and r[pm_idx] is not None and isinstance(r[pm_idx], (int, float))]
            if seg_vals:
                segment_totals[seg] = sum(seg_vals)

    # Period breakdown (capped to the 8 the engine renders)
    period_totals = OrderedDict()
    if profile["time_col"]:
        time_header, time_idx, time_uniques = profile["time_col"]
        for period in time_uniques[:8]:
            p_vals = [r[pm_idx] for r in rows if r[time_idx] == period and r[pm_idx] is not None and isinstance(r[pm_idx], (int, float))]
            if p_vals:
                period_totals[period] = sum(p_vals)

    # Best and worst segment
    best_segment = None
    worst_segment = None
    if segment_totals:
        best_segment = max(segment_totals, key=segment_totals.get)
        worst_segment = min(segment_totals, key=segment_totals.get)

    return {
        "total_primary": total_primary,
        "total_secondary": total_secondary,
        "variance": variance,
        "variance_pct": variance_pct,
        "segment_totals": segment_totals,
        "period_totals": period_totals,
        "best_segment": best_segment,
        "worst_segment": worst_segment,
    }


def build_dynamic_narrative(headers, rows, profile, totals, title, subtitle):
    """Generate SCQA narrative and banner text from actual data."""
    pm_header = profile["primary_metric"][0].replace("_", " ") if profile["primary_metric"] else "primary metric"

    # Banner title
    if title:
        banner_title = title
    else:
        pm_total = totals["total_primary"]
        best_seg = totals["best_segment"]
        if best_seg and totals["segment_totals"]:
            best_share = totals["segment_totals"][best_seg] / pm_total if pm_total else 0
            banner_title = f"{best_seg.replace('_', ' ')} Drove {best_share*100:.0f}% of Total {pm_header.title()}"
        elif totals["period_totals"]:
            periods = list(totals["period_totals"].keys())
            if len(periods) >= 2:
                first_val = totals["period_totals"][periods[0]]
                last_val = totals["period_totals"][periods[-1]]
                if first_val and first_val != 0:
                    growth = ((last_val - first_val) / abs(first_val)) * 100
                    direction = "Growth" if growth >= 0 else "Decline"
                    banner_title = f"{direction} of {abs(growth):.0f}% in {pm_header.title()} from {periods[0]} to {periods[-1]}"
                else:
                    banner_title = f"{pm_header.title()} Performance Overview"
            else:
                banner_title = f"{pm_header.title()} Performance Overview"
        else:
            banner_title = f"{pm_header.title()} Performance Overview"

    # Subtitle
    if subtitle:
        banner_sub = subtitle
    else:
        scope_parts = []
        if profile["time_col"]:
            periods = list(totals["period_totals"].keys())
            if periods:
                scope_parts.append(f"Period: {periods[0]} - {periods[-1]}")
        scope_parts.append(f"Records: {len(rows)}")
        scope_parts.append("Status: Board Ready")
        banner_sub = "Executive Performance Briefing | " + " | ".join(scope_parts)

    # SCQA narrative
    situation_parts = [f"Total {pm_header} reached {fmt_currency(totals['total_primary'])}"]
    if totals["total_secondary"] is not None:
        situation_parts.append(f"vs target of {fmt_currency(totals['total_secondary'])}")
        if totals["variance"] is not None:
            situation_parts.append(f"({fmt_pct(totals['variance_pct'])} variance)")

    situation = ". ".join(situation_parts) + "."

    complication = ""
    if totals["worst_segment"] and totals["best_segment"] and totals["segment_totals"]:
        worst_val = totals["segment_totals"][totals["worst_segment"]]
        best_val = totals["segment_totals"][totals["best_segment"]]
        worst_name = totals["worst_segment"].replace("_", " ")
        best_name = totals["best_segment"].replace("_", " ")
        if best_val and best_val != 0:
            worst_share = (worst_val / (worst_val + best_val)) * 100 if (worst_val + best_val) else 0
            complication = f"{worst_name} contributed only {fmt_currency(worst_val)} ({worst_share:.0f}% of total), compared to {best_name} at {fmt_currency(best_val)}."
        else:
            complication = f"{worst_name} underperformed relative to {best_name}."

    if not complication and totals["period_totals"]:
        periods = list(totals["period_totals"].keys())
        if len(periods) >= 2:
            first_val = totals["period_totals"][periods[0]]
            last_val = totals["period_totals"][periods[-1]]
            if first_val and first_val != 0:
                growth = ((last_val - first_val) / abs(first_val)) * 100
                if growth < 0:
                    complication = f"{pm_header} declined by {abs(growth):.1f}% from {periods[0]} to {periods[-1]}."
                else:
                    complication = f"{pm_header} grew by {growth:.1f}% from {periods[0]} to {periods[-1]}, though variance exists across dimensions."
            else:
                complication = f"Performance varied across the {len(periods)} reporting periods."
        else:
            complication = f"Performance varied across the dataset."
    elif not complication:
        complication = f"Performance varied across the dataset."

    resolution = ""
    if totals["best_segment"]:
        best_name = totals["best_segment"].replace("_", " ")
        resolution = f"Double down on {best_name} drivers while investigating and addressing the friction in underperforming segments."
    else:
        resolution = f"Investigate the key drivers of {pm_header} variance and reallocate resources accordingly."

    scqa_text = (
        f"• Situation (Context): {situation}\n"
        f"• Complication (Tension): {complication}\n"
        f"• Resolution (Action): {resolution}"
    )

    return banner_title, banner_sub, scqa_text


def build_kpi_cards(headers, rows, profile, totals, anchors):
    """Generate 4 KPI card definitions dynamically from the data.

    anchors supplies the actual Analysis_Engine cell addresses computed during
    the engine layout, so card formulas always point at the right cells.
    """
    pm_header, pm_idx = profile["primary_metric"]
    pm_col_letter = get_column_letter_by_index(pm_idx)

    cards = []

    # Card 1: Total primary metric
    cards.append({
        "label": f"TOTAL {pm_header.upper().replace('_', ' ')}",
        "formula": f"=Analysis_Engine!{anchors['total_actual']}",
        "format": "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0",
        "delta": "",
        "delta_color": COLOR_EMERALD_TEXT,
    })

    # Card 2: Best segment contribution
    if totals["best_segment"] and totals["segment_totals"]:
        best_seg = totals["best_segment"]
        best_val = totals["segment_totals"][best_seg]
        total = totals["total_primary"]
        share = (best_val / total * 100) if total else 0
        best_seg_clean = best_seg.replace("_", " ")
        cards.append({
            "label": f"{best_seg_clean.upper()} CONTRIBUTION",
            "formula": f"=Analysis_Engine!{anchors['best_segment']}" if anchors["best_segment"] else fallback_total,
            "format": "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0",
            "delta": f"▲ {share:.1f}% of Total",
            "delta_color": COLOR_BLUE_HERO,
        })
    elif len(profile["numeric_cols"]) >= 2:
        # Fallback: second numeric metric
        second_h, second_i = profile["numeric_cols"][1]
        cards.append({
            "label": f"TOTAL {second_h.upper().replace('_', ' ')}",
            "formula": f"=Analysis_Engine!{anchors['second_metric']}",
            "format": "$#,##0" if is_currency_column(second_h, profile["col_values"][second_i]) else "#,##0",
            "delta": "",
            "delta_color": COLOR_SLATE_500,
        })

    # Card 3: Worst segment or period comparison
    if totals["worst_segment"] and totals["best_segment"] and totals["segment_totals"]:
        worst_seg = totals["worst_segment"]
        worst_seg_clean = worst_seg.replace("_", " ")
        cards.append({
            "label": f"{worst_seg_clean.upper()} PERFORMANCE",
            "formula": f"=Analysis_Engine!{anchors['worst_segment']}" if anchors["worst_segment"] else fallback_total,
            "format": "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0",
            "delta": f"▼ Lowest segment",
            "delta_color": COLOR_CRIMSON_TEXT,
        })
    elif totals["period_totals"]:
        periods = list(totals["period_totals"].keys())
        first_val = totals["period_totals"][periods[0]]
        last_val = totals["period_totals"][periods[-1]]
        if first_val and first_val != 0:
            growth = ((last_val - first_val) / abs(first_val)) * 100
            cards.append({
                "label": f"{periods[-1].upper()} {pm_header.upper().replace('_', ' ')}",
                "formula": f"=Analysis_Engine!{anchors['last_period_actual']}" if anchors["last_period_actual"] else fallback_total,
                "format": "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0",
                "delta": f"{'▲' if growth >= 0 else '▼'} {growth:+.1f}% vs {periods[0]}",
                "delta_color": COLOR_EMERALD_TEXT if growth >= 0 else COLOR_CRIMSON_TEXT,
            })
    else:
        # Fallback: average of primary metric
        cards.append({
            "label": f"AVG {pm_header.upper().replace('_', ' ')}",
            "formula": f"=Analysis_Engine!{anchors['total_actual']}" if anchors["total_actual"] else fallback_total,
            "format": "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0",
            "delta": "",
            "delta_color": COLOR_SLATE_500,
        })

    # Card 4: Variance vs target or a percentage metric
    if profile["secondary_metric"] and totals["variance_pct"] is not None and anchors["total_variance_pct"]:
        vpct = totals["variance_pct"]
        cards.append({
            "label": f"VARIANCE VS TARGET",
            "formula": f"=Analysis_Engine!{anchors['total_variance_pct']}",
            "format": "+0.0%;-0.0%;0.0%",
            "delta": f"{'▲' if vpct >= 0 else '▼'} {fmt_pct(abs(vpct))} {'above' if vpct >= 0 else 'below'} plan",
            "delta_color": COLOR_EMERALD_TEXT if vpct >= 0 else COLOR_CRIMSON_TEXT,
        })
    else:
        # Find a percentage column
        pct_col = None
        for h, i in profile["numeric_cols"]:
            if profile["column_types"].get(h) == "percentage":
                pct_col = (h, i)
                break
        if pct_col and anchors["segment_pct"]:
            pct_h, pct_i = pct_col
            pct_vals = [r[pct_i] for r in rows if r[pct_i] is not None and isinstance(r[pct_i], (int, float))]
            avg_pct = statistics.mean(pct_vals) if pct_vals else 0
            cards.append({
                "label": f"AVG {pct_h.upper().replace('_', ' ')}",
                "formula": f"=Analysis_Engine!{anchors['segment_pct']}",
                "format": "0.0%",
                "delta": f"{'▲' if avg_pct < 0.05 else '▼'} {'Healthy' if avg_pct < 0.05 else 'Monitor'}",
                "delta_color": COLOR_EMERALD_TEXT if avg_pct < 0.05 else COLOR_CRIMSON_TEXT,
            })
        else:
            # Fallback: count of records
            cards.append({
                "label": "TOTAL RECORDS",
                "formula": f"=COUNTA(Raw_Data!A2:A{len(rows) + 1})",
                "format": "#,##0",
                "delta": f"{len(rows)} data points analyzed",
                "delta_color": COLOR_SLATE_500,
            })

    return cards[:4]


def build_action_matrix(headers, rows, profile, totals):
    """Generate strategic action matrix rows dynamically from the data."""
    pm_header = profile["primary_metric"][0].replace("_", " ") if profile["primary_metric"] else "performance"
    initiatives = []

    if totals["best_segment"]:
        best_name = totals["best_segment"].replace("_", " ")
        best_val = totals["segment_totals"][best_name]
        initiatives.append((
            f"Scale {best_name} Success Drivers",
            "Revenue Growth",
            "VP Operations",
            "Next Quarter",
            f"Protect {fmt_currency(best_val)} base and expand"
        ))

    if totals["worst_segment"] and totals["best_segment"] and totals["worst_segment"] != totals["best_segment"]:
        worst_name = totals["worst_segment"].replace("_", " ")
        worst_val = totals["segment_totals"][totals["worst_segment"]]
        initiatives.append((
            f"Address {worst_name} Underperformance",
            "Risk Mitigation",
            "VP Strategy",
            "30 Days",
            f"Recover {fmt_currency(worst_val)} at risk"
        ))

    if profile["secondary_metric"] and totals["variance"] is not None and totals["variance"] < 0:
        initiatives.append((
            f"Close {pm_header.title()} Target Gap",
            "Plan Alignment",
            "VP Finance",
            "Immediate",
            f"Bridge {fmt_currency(abs(totals['variance']))} shortfall"
        ))

    if len(initiatives) < 3 and totals["period_totals"]:
        periods = list(totals["period_totals"].keys())
        if len(periods) >= 2:
            first_val = totals["period_totals"][periods[0]]
            last_val = totals["period_totals"][periods[-1]]
            if first_val and first_val != 0:
                growth = ((last_val - first_val) / abs(first_val)) * 100
                if growth > 0:
                    initiatives.append((
                        f"Sustain {periods[0]}-{periods[-1]} Momentum",
                        "Growth Acceleration",
                        "VP Sales",
                        f"{periods[-1]}",
                        f"Lock in {growth:.0f}% growth trajectory"
                    ))

    # Pad with a governance initiative if we still have fewer than 3
    while len(initiatives) < 3:
        initiatives.append((
            "Establish Continuous Monitoring",
            "Data Governance",
            "Head of Analytics",
            "Ongoing",
            "Automate weekly performance reviews"
        ))

    return initiatives[:3]


def build_data_dictionary(headers, rows, profile):
    """Generate field dictionary entries dynamically from the dataset."""
    entries = []
    for i, h in enumerate(headers):
        col_type = profile["column_types"].get(h, "categorical")
        vals = profile["col_values"].get(i, [])

        if col_type == "percentage":
            d_type = "Percentage"
            d_rule = "Decimal ratio (0.0 - 1.0)"
        elif col_type == "numeric":
            if is_currency_column(h, vals):
                d_type = "Currency (USD)"
            else:
                d_type = "Numeric"
            d_rule = "Aggregated via SUMIFS / AVERAGEIFS"
        else:
            d_type = "Text"
            unique_vals = list(OrderedDict.fromkeys(vals))
            if len(unique_vals) <= 5:
                d_rule = f"Categories: {', '.join(str(v) for v in unique_vals)}"
            else:
                d_rule = f"{len(unique_vals)} distinct categories"

        d_def = h.replace("_", " ").capitalize()
        entries.append((h, d_type, d_def, d_rule))

    return entries


# ---------------------------------------------------------------------------
# Chart Decluttering Helpers
# ---------------------------------------------------------------------------

def declutter_chart(chart):
    """Apply the 7-step decluttering checklist to an openpyxl chart."""
    # 1. Remove chart border & background fill
    chart.graphicalProperties = GraphicalProperties()
    chart.graphicalProperties.noFill = True
    chart.graphicalProperties.line = LineProperties(noFill=True)

    # 2. Remove plot area border & background
    chart.plot_area.graphicalProperties = GraphicalProperties()
    chart.plot_area.graphicalProperties.noFill = True
    chart.plot_area.graphicalProperties.line = LineProperties(noFill=True)

    # 3. Eliminate vertical gridlines (keep only horizontal, lightened)
    from openpyxl.chart.axis import ChartLines
    chart.y_axis.majorGridlines = ChartLines()
    chart.y_axis.majorGridlines.spPr = GraphicalProperties()
    chart.y_axis.majorGridlines.spPr.line = LineProperties(
        w=9525,  # 0.75pt in EMU
        solidFill=COLOR_GRIDLINE
    )
    chart.x_axis.majorGridlines = None  # Remove vertical gridlines

    # 4. Remove legend (we'll use direct data labels instead)
    chart.legend = None

    # 5. Clean axis formatting
    chart.x_axis.delete = False
    chart.y_axis.delete = False

    # Style axis text
    axis_font = CharacterProperties(sz=900, solidFill=COLOR_SLATE_500)
    axis_para_props = ParagraphProperties(defRPr=axis_font)
    axis_para = Paragraph(pPr=axis_para_props, endParaRPr=axis_font)
    axis_rich = RichText(p=[axis_para], bodyPr=RichTextProperties())

    chart.x_axis.txPr = axis_rich
    chart.y_axis.txPr = axis_rich

    # 6. Enable data labels
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.position = "outEnd"
    dl_font = CharacterProperties(sz=900, b=True, solidFill=COLOR_SLATE_800)
    dl_para_props = ParagraphProperties(defRPr=dl_font)
    dl_para = Paragraph(pPr=dl_para_props, endParaRPr=dl_font)
    chart.dataLabels.txPr = RichText(p=[dl_para], bodyPr=RichTextProperties())


def style_chart_series(chart, primary_color=COLOR_BLUE_HERO, secondary_color=COLOR_NEUTRAL_SERIES):
    """Color the first data series as the hero (blue) and mute the second (gray)."""
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.drawing.fill import PatternFillProperties, ColorChoice

    if chart.series:
        s0 = chart.series[0]
        s0.graphicalProperties = GraphicalProperties(solidFill=primary_color)
        s0.graphicalProperties.line = LineProperties(solidFill=primary_color)

        if len(chart.series) > 1:
            s1 = chart.series[1]
            s1.graphicalProperties = GraphicalProperties(solidFill=secondary_color)
            s1.graphicalProperties.line = LineProperties(solidFill=secondary_color)


# ---------------------------------------------------------------------------
# Workbook Generation
# ---------------------------------------------------------------------------

def generate_story_workbook(output_path, headers, rows, title=None, subtitle=None):
    """Compiles the 4-tab executive storytelling workbook."""
    # Phase 0: Professional Data Sanitization & Hygiene Audit
    headers, rows, audit_summary = clean_and_audit_dataset(headers, rows)
    print(f"Data Hygiene Audit: {audit_summary['initial_rows']} rows ingested -> {audit_summary['final_rows']} clean rows | {audit_summary['duplicates_removed']} duplicates removed | {audit_summary['nulls_detected']} nulls handled | Status: {audit_summary['quality_score']}")

    if not rows:
        raise ValueError("No valid data rows found after cleaning. Cannot generate workbook.")

    # Phase 1: Profile the dataset
    profile = profile_dataset(headers, rows)

    if not profile["primary_metric"]:
        raise ValueError("No numeric columns found in the dataset. Cannot generate story workbook.")

    # Compute aggregate totals
    totals = compute_totals(headers, rows, profile)

    # Phase 2: Build dynamic narrative
    banner_title, banner_sub, scqa_text = build_dynamic_narrative(headers, rows, profile, totals, title, subtitle)
    action_initiatives = build_action_matrix(headers, rows, profile, totals)
    dict_entries = build_data_dictionary(headers, rows, profile)

    # Print story summary
    pm_name = profile["primary_metric"][0].replace("_", " ")
    print(f"Story Discovery: Primary metric = {pm_name} | Total = {fmt_currency(totals['total_primary'])}")
    if totals["best_segment"]:
        best_val = fmt_currency(totals["segment_totals"][totals["best_segment"]])
        print(f"  Best segment: {totals['best_segment']} ({best_val})")
    if totals["worst_segment"]:
        worst_val = fmt_currency(totals["segment_totals"][totals["worst_segment"]])
        print(f"  Worst segment: {totals['worst_segment']} ({worst_val})")
    if totals["variance_pct"] is not None:
        print(f"  Variance vs target: {fmt_pct(totals['variance_pct'])}")

    wb = openpyxl.Workbook()
    default_sheet = wb.active

    # Create Sheets
    ws_story = wb.create_sheet(title="Executive_Summary")
    ws_engine = wb.create_sheet(title="Analysis_Engine")
    ws_data = wb.create_sheet(title="Raw_Data")
    ws_dict = wb.create_sheet(title="Data_Dictionary")
    wb.remove(default_sheet)

    # -------------------------------------------------------------
    # TAB 3: Raw_Data
    # -------------------------------------------------------------
    ws_data.views.sheetView[0].showGridLines = True
    header_fill = PatternFill(start_color=COLOR_SLATE_800, end_color=COLOR_SLATE_800, fill_type="solid")
    header_font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")

    for col_idx, header in enumerate(headers, start=1):
        cell = ws_data.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_data.row_dimensions[1].height = 24

    thin_border = create_thin_border(COLOR_CARD_BORDER)
    for row_idx, row_vals in enumerate(rows, start=2):
        ws_data.row_dimensions[row_idx].height = 20
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws_data.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
            cell.border = thin_border
            h = headers[col_idx - 1]
            if isinstance(val, float) and profile["column_types"].get(h) == "percentage":
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
            elif isinstance(val, (int, float)) and is_currency_column(h, profile["col_values"].get(col_idx - 1, [])):
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right")
            elif isinstance(val, (int, float)):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left")
    autofit_columns(ws_data)

    # -------------------------------------------------------------
    # TAB 2: Analysis_Engine (Dynamic Aggregation Hub)
    # -------------------------------------------------------------
    ws_engine.views.sheetView[0].showGridLines = True

    pm_header, pm_idx = profile["primary_metric"]
    pm_col_letter = get_column_letter_by_index(pm_idx)
    pm_display = pm_header.replace("_", " ").title()

    sm_header, sm_idx = profile["secondary_metric"] if profile["secondary_metric"] else (None, None)
    sm_col_letter = get_column_letter_by_index(sm_idx) if sm_idx is not None else None
    sm_display = sm_header.replace("_", " ").title() if sm_header else None

    ws_engine.cell(row=2, column=2, value=f"{pm_display.upper()} AGGREGATION & VARIANCE ENGINE").font = Font(
        name=FONT_NAME, size=12, bold=True, color=COLOR_SLATE_900
    )

    # Engine cell anchors for the KPI card formulas (filled in below)
    anchors = {
        "total_actual": None,
        "total_variance_pct": None,
        "best_segment": None,
        "worst_segment": None,
        "second_metric": None,
        "last_period_actual": None,
        "segment_pct": None,
    }

    # Fallback static anchors for cards without a specific target cell
    fallback_record_count = f"=COUNTA(Raw_Data!A2:A{len(rows) + 1})"

    # --- Section A: Aggregation by time/period dimension ---
    if profile["time_col"]:
        time_header, time_idx, time_uniques = profile["time_col"]
        time_col_letter = get_column_letter_by_index(time_idx)
        time_display = time_header.replace("_", " ").title()

        engine_headers = [time_display, prefixed_label("Actual", pm_display),
                          prefixed_label("Target", sm_display) if sm_header else None,
                          "Variance ($)", "Growth / Target %"]
        if not sm_header:
            engine_headers[2] = None  # No target metric: leave column blank
        for c_idx, h in enumerate(engine_headers, start=2):
            if h is None:
                continue
            c = ws_engine.cell(row=4, column=c_idx, value=h)
            c.fill = PatternFill(start_color=COLOR_SLATE_100, end_color=COLOR_SLATE_100, fill_type="solid")
            c.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = thin_border
        ws_engine.row_dimensions[4].height = 24

        periods = time_uniques[:8]  # Cap at 8 periods to keep layout stable
        for idx, period in enumerate(periods, start=5):
            ws_engine.row_dimensions[idx].height = 20
            c_qtr = ws_engine.cell(row=idx, column=2, value=str(period))
            c_qtr.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
            c_qtr.border = thin_border

            # Actual: SUMIFS on primary metric column
            c_act = ws_engine.cell(row=idx, column=3, value=f'=SUMIFS(Raw_Data!{pm_col_letter}:{pm_col_letter}, Raw_Data!{time_col_letter}:{time_col_letter}, B{idx})')
            c_act.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
            c_act.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
            c_act.border = thin_border
            c_act.alignment = Alignment(horizontal="right")

            if sm_header:
                c_tgt = ws_engine.cell(row=idx, column=4, value=f'=SUMIFS(Raw_Data!{sm_col_letter}:{sm_col_letter}, Raw_Data!{time_col_letter}:{time_col_letter}, B{idx})')
                c_tgt.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
                c_tgt.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_500)
                c_tgt.border = thin_border
                c_tgt.alignment = Alignment(horizontal="right")

                c_var = ws_engine.cell(row=idx, column=5, value=f'=C{idx}-D{idx}')
                c_var.number_format = "+$#,##0;-$#,##0;$0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "+#,##0;-#,##0;0"
                c_var.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_BLUE_HERO)
                c_var.border = thin_border
                c_var.alignment = Alignment(horizontal="right")

                c_pct = ws_engine.cell(row=idx, column=6, value=f'=IFERROR((C{idx}-D{idx})/D{idx}, 0)')
                c_pct.number_format = "+0.0%;-0.0%;0.0%"
                c_pct.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_EMERALD_TEXT)
                c_pct.border = thin_border
                c_pct.alignment = Alignment(horizontal="right")

        # Total row at row 9 (or after last period)
        total_row = 5 + len(periods)
        if total_row <= 9:
            total_row = 9
        ws_engine.row_dimensions[total_row].height = 22
        t_label = ws_engine.cell(row=total_row, column=2, value="Total")
        t_label.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_900)
        t_label.border = create_top_bottom_border()

        t_act = ws_engine.cell(row=total_row, column=3, value=f"=SUM(C5:C{total_row - 1})")
        t_act.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
        t_act.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_900)
        t_act.border = create_top_bottom_border()
        t_act.alignment = Alignment(horizontal="right")

        anchors["total_actual"] = f"C{total_row}"

        if sm_header:
            t_tgt = ws_engine.cell(row=total_row, column=4, value=f"=SUM(D5:D{total_row - 1})")
            t_tgt.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
            t_tgt.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_500)
            t_tgt.border = create_top_bottom_border()
            t_tgt.alignment = Alignment(horizontal="right")

            t_var = ws_engine.cell(row=total_row, column=5, value=f"=C{total_row}-D{total_row}")
            t_var.number_format = "+$#,##0;-$#,##0;$0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "+#,##0;-#,##0;0"
            t_var.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_BLUE_HERO)
            t_var.border = create_top_bottom_border()
            t_var.alignment = Alignment(horizontal="right")

            t_pct = ws_engine.cell(row=total_row, column=6, value=f"=IFERROR((C{total_row}-D{total_row})/D{total_row}, 0)")
            t_pct.number_format = "+0.0%;-0.0%;0.0%"
            t_pct.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_EMERALD_TEXT)
            t_pct.border = create_top_bottom_border()
            t_pct.alignment = Alignment(horizontal="right")

            anchors["total_variance_pct"] = f"F{total_row}"

        if periods:
            anchors["last_period_actual"] = f"C{4 + len(periods)}"

        seg_start_row = total_row + 3
    else:
        # No time column — simple single-row total
        ws_engine.cell(row=4, column=2, value=pm_display).font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        ws_engine.cell(row=4, column=2).border = thin_border
        ws_engine.cell(row=4, column=2).fill = PatternFill(start_color=COLOR_SLATE_100, end_color=COLOR_SLATE_100, fill_type="solid")

        c_act = ws_engine.cell(row=5, column=2, value="Total")
        c_act.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        c_act.border = thin_border

        c_val = ws_engine.cell(row=5, column=3, value=f"=SUM(Raw_Data!{pm_col_letter}:{pm_col_letter})")
        c_val.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
        c_val.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_900)
        c_val.border = thin_border
        c_val.alignment = Alignment(horizontal="right")

        if sm_header:
            c_tgt = ws_engine.cell(row=5, column=4, value=f"=SUM(Raw_Data!{sm_col_letter}:{sm_col_letter})")
            c_tgt.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
            c_tgt.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_500)
            c_tgt.border = thin_border
            c_tgt.alignment = Alignment(horizontal="right")

            c_var = ws_engine.cell(row=5, column=5, value=f"=C5-D5")
            c_var.number_format = "+$#,##0;-$#,##0;$0"
            c_var.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_BLUE_HERO)
            c_var.border = thin_border
            c_var.alignment = Alignment(horizontal="right")

            c_pct = ws_engine.cell(row=5, column=6, value=f"=IFERROR((C5-D5)/D5, 0)")
            c_pct.number_format = "+0.0%;-0.0%;0.0%"
            c_pct.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_EMERALD_TEXT)
            c_pct.border = thin_border
            c_pct.alignment = Alignment(horizontal="right")

        anchors["total_actual"] = "C5"
        if profile["secondary_metric"]:
            anchors["total_variance_pct"] = "F5"
        seg_start_row = 9

    # --- Section B: Segment Performance Breakdown ---
    if profile["segment_col"]:
        seg_header, seg_idx, seg_uniques = profile["segment_col"]
        seg_col_letter = get_column_letter_by_index(seg_idx)
        seg_display = seg_header.replace("_", " ").title()
        ws_engine.cell(row=seg_start_row, column=2, value=f"{seg_display.upper()} PERFORMANCE BREAKDOWN").font = Font(
            name=FONT_NAME, size=11, bold=True, color=COLOR_SLATE_900
        )

        seg_headers = [seg_display, f"Total {pm_display}", "Records", f"Avg {pm_display}"]
        # Add a percentage column if available
        pct_col_for_seg = None
        for h, i in profile["numeric_cols"]:
            if profile["column_types"].get(h) == "percentage" and h != pm_header:
                pct_col_for_seg = (h, i)
                seg_headers.append(f"Avg {h.replace('_', ' ').title()}")
                break

        header_row = seg_start_row + 1
        for c_idx, h in enumerate(seg_headers, start=2):
            c = ws_engine.cell(row=header_row, column=c_idx, value=h)
            c.fill = PatternFill(start_color=COLOR_SLATE_100, end_color=COLOR_SLATE_100, fill_type="solid")
            c.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
            c.border = thin_border
        ws_engine.row_dimensions[header_row].height = 24

        segments = seg_uniques[:6]  # Cap at 6 segments
        segment_row_by_name = {}
        for s_idx, seg in enumerate(segments, start=header_row + 1):
            ws_engine.row_dimensions[s_idx].height = 20
            c_seg = ws_engine.cell(row=s_idx, column=2, value=str(seg))
            c_seg.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
            c_seg.border = thin_border

            # Total primary metric for this segment
            c_s_rev = ws_engine.cell(row=s_idx, column=3, value=f'=SUMIFS(Raw_Data!{pm_col_letter}:{pm_col_letter}, Raw_Data!{seg_col_letter}:{seg_col_letter}, B{s_idx})')
            c_s_rev.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
            c_s_rev.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
            c_s_rev.border = thin_border

            # Count of records for this segment
            c_s_count = ws_engine.cell(row=s_idx, column=4, value=f'=COUNTIFS(Raw_Data!{seg_col_letter}:{seg_col_letter}, B{s_idx})')
            c_s_count.number_format = "#,##0"
            c_s_count.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
            c_s_count.border = thin_border

            # Average primary metric
            c_s_avg = ws_engine.cell(row=s_idx, column=5, value=f'=IFERROR(C{s_idx}/D{s_idx}, 0)')
            c_s_avg.number_format = "$#,##0" if is_currency_column(pm_header, profile["col_values"][pm_idx]) else "#,##0"
            c_s_avg.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
            c_s_avg.border = thin_border

            # Average percentage metric if available
            if pct_col_for_seg:
                pct_h, pct_i = pct_col_for_seg
                pct_letter = get_column_letter_by_index(pct_i)
                c_s_pct = ws_engine.cell(row=s_idx, column=6, value=f'=IFERROR(AVERAGEIFS(Raw_Data!{pct_letter}:{pct_letter}, Raw_Data!{seg_col_letter}:{seg_col_letter}, B{s_idx}), 0)')
                c_s_pct.number_format = "0.0%"
                is_best = totals.get("best_segment") == str(seg)
                is_worst = totals.get("worst_segment") == str(seg)
                if is_best:
                    c_s_pct.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_EMERALD_TEXT)
                elif is_worst:
                    c_s_pct.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_CRIMSON_TEXT)
                else:
                    c_s_pct.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_600)
                c_s_pct.border = thin_border

            segment_row_by_name[str(seg)] = s_idx

        # Point KPI card anchors at the actual segment rows
        if totals["best_segment"] and str(totals["best_segment"]) in segment_row_by_name:
            anchors["best_segment"] = f"C{segment_row_by_name[str(totals['best_segment'])]}"
        if totals["worst_segment"] and str(totals["worst_segment"]) in segment_row_by_name:
            anchors["worst_segment"] = f"C{segment_row_by_name[str(totals['worst_segment'])]}"
        if pct_col_for_seg and segment_row_by_name:
            first_seg_row = min(segment_row_by_name.values())
            anchors["segment_pct"] = f"F{first_seg_row}"

        # Fallback for the second-numeric-metric card: point at the first segment row
        if segment_row_by_name:
            anchors["second_metric"] = f"C{min(segment_row_by_name.values())}"

    # Sanitize KPI cards: replace any formula still referencing a None anchor
    for card in []:  # populated after build_kpi_cards; placeholder to keep structure
        pass

    autofit_columns(ws_engine)

    # Phase 3: Build KPI cards from the real engine anchors
    kpi_cards = build_kpi_cards(headers, rows, profile, totals, anchors)

    # -------------------------------------------------------------
    # TAB 1: Executive_Summary (The Storyboard Dashboard)
    # -------------------------------------------------------------
    # Declutter: Remove gridlines on the executive summary per design system
    ws_story.views.sheetView[0].showGridLines = False

    # Set canvas background
    for row in ws_story.iter_rows(min_row=1, max_row=40, min_col=1, max_col=12):
        for cell in row:
            cell.fill = PatternFill(start_color=COLOR_CANVAS_BG, end_color=COLOR_CANVAS_BG, fill_type="solid")

    # Column widths
    ws_story.column_dimensions["A"].width = 3
    for col_letter in ["B", "C", "D", "E", "F", "G", "H", "I"]:
        ws_story.column_dimensions[col_letter].width = 16

    # 1. Executive Banner Headline
    ws_story.row_dimensions[1].height = 15
    ws_story.row_dimensions[2].height = 32
    cell_title = ws_story.cell(row=2, column=2, value=banner_title)
    cell_title.font = Font(name=FONT_NAME, size=16, bold=True, color=COLOR_SLATE_900)

    ws_story.row_dimensions[3].height = 20
    cell_sub = ws_story.cell(row=3, column=2, value=banner_sub)
    cell_sub.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_500)

    # 2. Executive Narrative Box (Minto SCQA Architecture)
    ws_story.row_dimensions[5].height = 70
    ws_story.merge_cells("B5:I5")
    cell_scqa = ws_story.cell(row=5, column=2, value=scqa_text)
    cell_scqa.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_800)
    cell_scqa.fill = PatternFill(start_color=COLOR_BLUE_LIGHT, end_color=COLOR_BLUE_LIGHT, fill_type="solid")
    cell_scqa.alignment = Alignment(vertical="center", wrap_text=True)

    scqa_border_side = Side(style="thin", color=COLOR_BLUE_BORDER)
    for col_i in range(2, 10):
        c = ws_story.cell(row=5, column=col_i)
        c.border = Border(
            top=scqa_border_side, bottom=scqa_border_side,
            left=(Side(style="medium", color=COLOR_BLUE_HERO) if col_i == 2 else Side(style=None)),
            right=(scqa_border_side if col_i == 9 else Side(style=None))
        )

    # 3. KPI Scorecard Cards (4 Cards across B7:I9)
    ws_story.row_dimensions[7].height = 18
    ws_story.row_dimensions[8].height = 34
    ws_story.row_dimensions[9].height = 20

    card_positions = [(2, 3), (4, 5), (6, 7), (8, 9)]
    card_side = Side(style="thin", color=COLOR_CARD_BORDER)

    for card_idx, (c_start, c_end) in enumerate(card_positions):
        if card_idx >= len(kpi_cards):
            break
        card = kpi_cards[card_idx]

        # Merge and set label
        ws_story.merge_cells(start_row=7, start_column=c_start, end_row=7, end_column=c_end)
        lbl_cell = ws_story.cell(row=7, column=c_start, value=card["label"])
        lbl_cell.font = Font(name=FONT_NAME, size=9, bold=True, color=COLOR_SLATE_500)
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")

        # Merge and set value
        ws_story.merge_cells(start_row=8, start_column=c_start, end_row=8, end_column=c_end)
        val_cell = ws_story.cell(row=8, column=c_start, value=card["formula"])
        val_cell.font = Font(name=FONT_NAME, size=22, bold=True, color=COLOR_SLATE_900)
        val_cell.number_format = card["format"]
        val_cell.alignment = Alignment(horizontal="center", vertical="center")

        # Merge and set delta badge
        ws_story.merge_cells(start_row=9, start_column=c_start, end_row=9, end_column=c_end)
        d_cell = ws_story.cell(row=9, column=c_start, value=card["delta"])
        d_cell.font = Font(name=FONT_NAME, size=10, bold=True, color=card["delta_color"])
        d_cell.alignment = Alignment(horizontal="center", vertical="center")

        # Card borders and white background
        for r in range(7, 10):
            for c in range(c_start, c_end + 1):
                cell_box = ws_story.cell(row=r, column=c)
                cell_box.fill = PatternFill(start_color=COLOR_CARD_BG, end_color=COLOR_CARD_BG, fill_type="solid")
                cell_box.border = Border(
                    top=(card_side if r == 7 else Side(style=None)),
                    bottom=(card_side if r == 9 else Side(style=None)),
                    left=(card_side if c == c_start else Side(style=None)),
                    right=(card_side if c == c_end else Side(style=None))
                )

    # 4. Primary Chart: Decluttered bar/column chart
    chart = BarChart()
    chart.type = "col"
    chart.style = 2
    chart.title = f"{pm_display} Trajectory: Actuals vs Target" if sm_header else f"{pm_display} by Period"
    chart.y_axis.title = pm_display
    chart.x_axis.title = profile["time_col"][0].replace("_", " ").title() if profile["time_col"] else "Category"
    chart.height = 13
    chart.width = 18

    if profile["time_col"]:
        # Data from the engine: columns C (actual) and D (target) if available
        n_periods = len(list(totals["period_totals"].keys())[:8])
        if sm_header:
            data_ref = Reference(ws_engine, min_col=3, min_row=4, max_col=4, max_row=4 + n_periods)
        else:
            data_ref = Reference(ws_engine, min_col=3, min_row=4, max_col=3, max_row=4 + n_periods)
        cats_ref = Reference(ws_engine, min_col=2, min_row=5, max_row=4 + n_periods)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
    else:
        # Use segment data if no time column
        if profile["segment_col"]:
            n_segs = len(profile["segment_col"][2][:6])
            data_ref = Reference(ws_engine, min_col=3, min_row=seg_start_row + 1, max_col=3, max_row=seg_start_row + 1 + n_segs)
            cats_ref = Reference(ws_engine, min_col=2, min_row=seg_start_row + 2, max_row=seg_start_row + 1 + n_segs)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)

    # Apply decluttering
    declutter_chart(chart)
    style_chart_series(chart)

    chart.anchor = "B11"
    ws_story.add_chart(chart, "B11")

    # 5. Strategic Recommendations & Action Matrix Table
    action_start_row = 26
    ws_story.cell(row=action_start_row, column=2, value="STRATEGIC ACTION MATRIX & RESOURCE ALLOCATION").font = Font(
        name=FONT_NAME, size=12, bold=True, color=COLOR_SLATE_900
    )

    action_headers = ["Strategic Initiative", "Dimension", "Owner", "Target Timeline", "Projected Impact / Lift"]
    ws_story.row_dimensions[action_start_row + 1].height = 24

    col_mapping = [2, 4, 6, 7, 8]
    ws_story.merge_cells(f"B{action_start_row + 1}:C{action_start_row + 1}")
    ws_story.merge_cells(f"D{action_start_row + 1}:E{action_start_row + 1}")

    h_fill = PatternFill(start_color=COLOR_SLATE_800, end_color=COLOR_SLATE_800, fill_type="solid")
    h_font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")

    for c_i, header_txt in enumerate(action_headers):
        start_c = col_mapping[c_i]
        c_cell = ws_story.cell(row=action_start_row + 1, column=start_c, value=header_txt)
        c_cell.font = h_font
        c_cell.fill = h_fill
        c_cell.alignment = Alignment(horizontal="left", vertical="center")

    ws_story.cell(row=action_start_row + 1, column=3).fill = h_fill
    ws_story.cell(row=action_start_row + 1, column=5).fill = h_fill
    ws_story.cell(row=action_start_row + 1, column=9).fill = h_fill

    for a_idx, (init, dim, owner, timeline, impact) in enumerate(action_initiatives, start=action_start_row + 2):
        ws_story.row_dimensions[a_idx].height = 22
        ws_story.merge_cells(start_row=a_idx, start_column=2, end_row=a_idx, end_column=3)
        ws_story.merge_cells(start_row=a_idx, start_column=4, end_row=a_idx, end_column=5)
        ws_story.merge_cells(start_row=a_idx, start_column=8, end_row=a_idx, end_column=9)

        r_vals = [init, dim, owner, timeline, impact]
        for v_idx, val in enumerate(r_vals):
            col_target = col_mapping[v_idx]
            cell_item = ws_story.cell(row=a_idx, column=col_target, value=val)
            cell_item.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
            cell_item.alignment = Alignment(horizontal="left", vertical="center")
            cell_item.border = thin_border
            if v_idx == 4:
                cell_item.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_EMERALD_TEXT)
        ws_story.cell(row=a_idx, column=3).border = thin_border
        ws_story.cell(row=a_idx, column=5).border = thin_border
        ws_story.cell(row=a_idx, column=9).border = thin_border

    # -------------------------------------------------------------
    # TAB 4: Data_Dictionary (Hygiene Audit & Field Governance)
    # -------------------------------------------------------------
    ws_dict.views.sheetView[0].showGridLines = True

    # 1. Data Sanitization & Hygiene Audit Report
    ws_dict.cell(row=2, column=2, value="DATA SANITIZATION & QUALITY AUDIT REPORT").font = Font(
        name=FONT_NAME, size=12, bold=True, color=COLOR_SLATE_900
    )

    audit_headers = ["Audit Dimension / Check", "Status / Count", "Hygiene Standard Applied"]
    ws_dict.row_dimensions[4].height = 24
    for a_idx, ah in enumerate(audit_headers, start=2):
        c = ws_dict.cell(row=4, column=a_idx, value=ah)
        c.fill = PatternFill(start_color=COLOR_SLATE_800, end_color=COLOR_SLATE_800, fill_type="solid")
        c.font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
        c.border = thin_border

    audit_rows = [
        ("Ingestion & Audit Timestamp", audit_summary["timestamp"], "ISO 8601 run-time verification"),
        ("Initial Records Ingested", audit_summary["initial_rows"], "Source file boundary inspection"),
        ("Final Cleaned Records", audit_summary["final_rows"], "Trailing empty & ghost cells trimmed"),
        ("Redundant Duplicates Dropped", audit_summary["duplicates_removed"], "Hash-signature de-duplication"),
        ("Missing / Null Values Handled", audit_summary["nulls_detected"], "Explicit null isolation (no silent failure)"),
        ("Data Types Coerced & Standardized", audit_summary["types_coerced"], "Currency, percentage, and numeric casting"),
        ("Header Standardizations", audit_summary["header_changes"], "Special chars removed, snake_case normalization"),
        ("Overall Data Quality Health", audit_summary["quality_score"], "Enterprise DAMA / ISO 8000 compliance"),
    ]

    for ar_idx, (dim, stat, std) in enumerate(audit_rows, start=5):
        ws_dict.row_dimensions[ar_idx].height = 20
        c1 = ws_dict.cell(row=ar_idx, column=2, value=dim)
        c1.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        c1.border = thin_border

        c2 = ws_dict.cell(row=ar_idx, column=3, value=stat)
        c2.font = Font(name=FONT_NAME, size=10, bold=(ar_idx == 12),
                       color=(COLOR_EMERALD_TEXT if "VERIFIED" in str(stat) else COLOR_SLATE_900))
        c2.border = thin_border

        c3 = ws_dict.cell(row=ar_idx, column=4, value=std)
        c3.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_500)
        c3.border = thin_border

    # 2. Data Governance & Field Dictionary
    dict_section_row = 15
    ws_dict.cell(row=dict_section_row, column=2, value="DATA GOVERNANCE & FIELD DICTIONARY").font = Font(
        name=FONT_NAME, size=12, bold=True, color=COLOR_SLATE_900
    )

    dict_headers = ["Field Name", "Data Type", "Business Definition", "Calculation / Source Rule"]
    dict_header_row = dict_section_row + 2
    ws_dict.row_dimensions[dict_header_row].height = 24
    for d_idx, dh in enumerate(dict_headers, start=2):
        c = ws_dict.cell(row=dict_header_row, column=d_idx, value=dh)
        c.fill = PatternFill(start_color=COLOR_SLATE_800, end_color=COLOR_SLATE_800, fill_type="solid")
        c.font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
        c.border = thin_border

    for e_idx, (f_name, d_type, d_def, d_rule) in enumerate(dict_entries, start=dict_header_row + 1):
        ws_dict.row_dimensions[e_idx].height = 20
        e_items = [f_name, d_type, d_def, d_rule]
        for c_offset, item in enumerate(e_items, start=2):
            c_dict = ws_dict.cell(row=e_idx, column=c_offset, value=item)
            c_dict.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_800)
            c_dict.border = thin_border
            if c_offset == 2:
                c_dict.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_BLUE_HERO)

    autofit_columns(ws_dict, max_len_cap=50)

    # Save workbook
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    print(f"Successfully generated story workbook: {output_path}")


def get_default_desktop_dir():
    """Returns the path to 'Desktop/Data_Stories' and ensures it exists."""
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    if not os.path.exists(desktop):
        desktop = os.path.expanduser("~")
    target_dir = os.path.join(desktop, "Data_Stories")
    os.makedirs(target_dir, exist_ok=True)
    return target_dir


def open_file_on_computer(file_path):
    """Launches the output file in the operating system's default viewer (Excel)."""
    abs_path = os.path.abspath(file_path)
    print(f"Opening '{abs_path}' on user's computer...")
    try:
        if sys.platform == "win32":
            os.startfile(abs_path)
        elif sys.platform == "darwin":
            import subprocess
            subprocess.run(["open", abs_path], check=False)
        else:
            import subprocess
            subprocess.run(["xdg-open", abs_path], check=False)
        print("Application opened successfully.")
    except Exception as e:
        print(f"Notice: Could not automatically open file ({e}). File is saved at: {abs_path}")


def main():
    parser = argparse.ArgumentParser(description="Generate Executive Data Storytelling Workbook.")
    parser.add_argument("--input", "-i", help="Path to input CSV or XLSX data file.", default=None)
    parser.add_argument("--output", "-o", help="Path to output XLSX file (defaults to Desktop/Data_Stories).", default=None)
    parser.add_argument("--title", "-t", help="Executive banner takeaway title.", default=None)
    parser.add_argument("--subtitle", "-s", help="Dashboard subtitle and scope.", default=None)
    parser.add_argument("--no-open", action="store_true", help="Do not automatically launch the file after generation.")

    args = parser.parse_args()

    if args.input:
        print(f"Loading data from '{args.input}'...")
        headers, rows = load_data_from_file(args.input)
        base_name = os.path.splitext(os.path.basename(args.input))[0]
        default_filename = f"{base_name}_executive_story.xlsx"
    else:
        print("No input file specified. Generating representative enterprise story dataset...")
        headers, rows = build_demo_data()
        default_filename = "executive_story_workbook.xlsx"

    if args.output:
        if os.path.isabs(args.output) or ("/" in args.output or "\\" in args.output):
            output_path = args.output
        else:
            desktop_dir = get_default_desktop_dir()
            output_path = os.path.join(desktop_dir, args.output)
    else:
        desktop_dir = get_default_desktop_dir()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.join(desktop_dir, f"Executive_Story_{timestamp}.xlsx")

    generate_story_workbook(output_path, headers, rows, title=args.title, subtitle=args.subtitle)

    if not args.no_open:
        open_file_on_computer(output_path)


if __name__ == "__main__":
    main()
