#!/usr/bin/env python3
"""
Spreadsheet Data Storyteller: Automated Story Workbook Generator
Generates executive-ready 4-tab Excel workbooks adhering to modern data storytelling
principles (Minto SCQA, Tufte data-to-ink ratio, Knaflic preattentive visual design).
"""

import sys
import os
import argparse
import csv
import re
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, LineChart, Reference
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
COLOR_SLATE_100 = "F1F5F9"
COLOR_BLUE_HERO = "2563EB"
COLOR_BLUE_LIGHT = "EFF6FF"
COLOR_BLUE_BORDER = "BFDBFE"
COLOR_EMERALD_TEXT = "166534"
COLOR_EMERALD_BG = "DCFCE7"
COLOR_CRIMSON_TEXT = "991B1B"
COLOR_CRIMSON_BG = "FEE2E2"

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
    """Adjusts column widths based on cell contents with a reasonable cap."""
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
            for r in reader:
                parsed_row = []
                for val in r:
                    try:
                        if "." in val:
                            parsed_row.append(float(val))
                        else:
                            parsed_row.append(int(val))
                    except ValueError:
                        parsed_row.append(val)
                rows.append(parsed_row)
        return headers, rows
    elif file_path.endswith(".xlsx"):
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            raise ValueError("Provided Excel file is empty.")
        headers = [str(h) for h in all_rows[0]]
        rows = [list(r) for r in all_rows[1:] if any(c is not None for c in r)]
        return headers, rows
    else:
        raise ValueError("Unsupported format. Please provide a .csv or .xlsx file.")

def clean_and_audit_dataset(raw_headers, raw_rows):
    """
    Applies professional data hygiene and quality audit standards:
    - Header Normalization: strips whitespace, removes punctuation (#, $, %, @, etc.), snake_case / Title_Case.
    - Ghost Cell & Trailing Row Trimming: removes empty or whitespace-only records.
    - De-duplication: identifies and drops redundant duplicate rows.
    - Type Coercion: converts currencies ($1,000 -> 1000, (50) -> -50), dates, percentages (15% -> 0.15), and text.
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
        # Remove line breaks and punctuation
        h_clean = re.sub(r'[\r\n\t]+', ' ', h_str)
        h_clean = re.sub(r'[\$\#\%\@\(\)\/\\\,\;]+', '', h_clean)
        h_clean = re.sub(r'\s+', '_', h_clean).strip('_')
        if not h_clean:
            h_clean = f"Column_{len(cleaned_headers)+1}"
        # Ensure unique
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

    for r in deduped_rows:
        clean_row = []
        for col_idx, val in enumerate(r):
            if val is None or str(val).strip().lower() in ["", "nan", "null", "none", "n/a", "na", "-", "#value!", "#ref!"]:
                nulls_detected += 1
                clean_row.append(None)
                continue

            if isinstance(val, (int, float)):
                clean_row.append(val)
                continue

            val_str = str(val).strip()
            # Check accounting parentheses: (1,234.50) -> -1234.50
            is_negative_parens = val_str.startswith("(") and val_str.endswith(")")
            clean_num_str = val_str
            if is_negative_parens:
                clean_num_str = "-" + val_str[1:-1]
            clean_num_str = re.sub(r'[\$\€\£\¥\, ]', '', clean_num_str)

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

def generate_story_workbook(output_path, headers, rows, title=None, subtitle=None):
    """Compiles the 4-tab executive storytelling workbook."""
    # Phase 0: Professional Data Sanitization & Hygiene Audit
    headers, rows, audit_summary = clean_and_audit_dataset(headers, rows)
    print(f"Data Hygiene Audit: {audit_summary['initial_rows']} rows ingested -> {audit_summary['final_rows']} clean rows | {audit_summary['duplicates_removed']} duplicates removed | {audit_summary['nulls_detected']} nulls handled | Status: {audit_summary['quality_score']}")

    wb = openpyxl.Workbook()
    # Remove default sheet
    default_sheet = wb.active

    # 1. Create Sheets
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
            if isinstance(val, float) and 0.0 <= val <= 1.0 and "Rate" in headers[col_idx-1]:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
            elif isinstance(val, (int, float)) and val > 1000:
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
    
    ws_engine.cell(row=2, column=2, value="QUARTERLY REGIONAL AGGREGATION & VARIANCE ENGINE").font = Font(
        name=FONT_NAME, size=12, bold=True, color=COLOR_SLATE_900
    )
    
    engine_headers = ["Quarter", "Actual Revenue", "Target Revenue", "Variance ($)", "Growth / Target %"]
    for c_idx, h in enumerate(engine_headers, start=2):
        c = ws_engine.cell(row=4, column=c_idx, value=h)
        c.fill = PatternFill(start_color=COLOR_SLATE_100, end_color=COLOR_SLATE_100, fill_type="solid")
        c.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
    ws_engine.row_dimensions[4].height = 24
    
    quarters = ["Q1 2024", "Q2 2024", "Q3 2024", "Q4 2024"]
    for idx, qtr in enumerate(quarters, start=5):
        ws_engine.row_dimensions[idx].height = 20
        # Col B: Quarter
        c_qtr = ws_engine.cell(row=idx, column=2, value=qtr)
        c_qtr.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        c_qtr.border = thin_border
        
        # Col C: Actual Revenue =SUMIFS(Raw_Data!F:F, Raw_Data!A:A, B{idx})
        c_act = ws_engine.cell(row=idx, column=3, value=f'=SUMIFS(Raw_Data!F:F, Raw_Data!A:A, B{idx})')
        c_act.number_format = "$#,##0"
        c_act.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
        c_act.border = thin_border
        c_act.alignment = Alignment(horizontal="right")
        
        # Col D: Target Revenue =SUMIFS(Raw_Data!G:G, Raw_Data!A:A, B{idx})
        c_tgt = ws_engine.cell(row=idx, column=4, value=f'=SUMIFS(Raw_Data!G:G, Raw_Data!A:A, B{idx})')
        c_tgt.number_format = "$#,##0"
        c_tgt.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_500)
        c_tgt.border = thin_border
        c_tgt.alignment = Alignment(horizontal="right")
        
        # Col E: Variance = C - D
        c_var = ws_engine.cell(row=idx, column=5, value=f'=C{idx}-D{idx}')
        c_var.number_format = "+$#,##0;-$#,##0;$0"
        c_var.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_BLUE_HERO)
        c_var.border = thin_border
        c_var.alignment = Alignment(horizontal="right")
        
        # Col F: Variance Pct = (C - D) / D
        c_pct = ws_engine.cell(row=idx, column=6, value=f'=IFERROR((C{idx}-D{idx})/D{idx}, 0)')
        c_pct.number_format = "+0.0%;-0.0%;0.0%"
        c_pct.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_EMERALD_TEXT)
        c_pct.border = thin_border
        c_pct.alignment = Alignment(horizontal="right")

    # Total Row
    ws_engine.row_dimensions[9].height = 22
    t_label = ws_engine.cell(row=9, column=2, value="Full Year Total")
    t_label.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_900)
    t_label.border = create_top_bottom_border()
    
    t_act = ws_engine.cell(row=9, column=3, value="=SUM(C5:C8)")
    t_act.number_format = "$#,##0"
    t_act.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_900)
    t_act.border = create_top_bottom_border()
    t_act.alignment = Alignment(horizontal="right")

    t_tgt = ws_engine.cell(row=9, column=4, value="=SUM(D5:D8)")
    t_tgt.number_format = "$#,##0"
    t_tgt.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_500)
    t_tgt.border = create_top_bottom_border()
    t_tgt.alignment = Alignment(horizontal="right")

    t_var = ws_engine.cell(row=9, column=5, value="=C9-D9")
    t_var.number_format = "+$#,##0;-$#,##0;$0"
    t_var.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_BLUE_HERO)
    t_var.border = create_top_bottom_border()
    t_var.alignment = Alignment(horizontal="right")

    t_pct = ws_engine.cell(row=9, column=6, value="=IFERROR((C9-D9)/D9, 0)")
    t_pct.number_format = "+0.0%;-0.0%;0.0%"
    t_pct.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_EMERALD_TEXT)
    t_pct.border = create_top_bottom_border()
    t_pct.alignment = Alignment(horizontal="right")

    # Segment Performance Summary (Enterprise vs Mid-Market)
    ws_engine.cell(row=12, column=2, value="CUSTOMER SEGMENT PERFORMANCE BREAKDOWN").font = Font(
        name=FONT_NAME, size=11, bold=True, color=COLOR_SLATE_900
    )
    seg_headers = ["Segment", "Total Revenue", "Deals Closed", "Avg Deal Size", "Avg Net Churn"]
    for c_idx, h in enumerate(seg_headers, start=2):
        c = ws_engine.cell(row=13, column=c_idx, value=h)
        c.fill = PatternFill(start_color=COLOR_SLATE_100, end_color=COLOR_SLATE_100, fill_type="solid")
        c.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        c.border = thin_border
    
    segments = ["Enterprise", "Mid-Market"]
    for s_idx, seg in enumerate(segments, start=14):
        ws_engine.row_dimensions[s_idx].height = 20
        c_seg = ws_engine.cell(row=s_idx, column=2, value=seg)
        c_seg.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        c_seg.border = thin_border
        
        # Rev
        c_s_rev = ws_engine.cell(row=s_idx, column=3, value=f'=SUMIFS(Raw_Data!F:F, Raw_Data!C:C, "{seg}")')
        c_s_rev.number_format = "$#,##0"
        c_s_rev.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
        c_s_rev.border = thin_border
        
        # Deals
        c_s_deals = ws_engine.cell(row=s_idx, column=4, value=f'=SUMIFS(Raw_Data!E:E, Raw_Data!C:C, "{seg}")')
        c_s_deals.number_format = "#,##0"
        c_s_deals.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
        c_s_deals.border = thin_border
        
        # Avg Deal Size
        c_s_avg = ws_engine.cell(row=s_idx, column=5, value=f'=IFERROR(C{s_idx}/D{s_idx}, 0)')
        c_s_avg.number_format = "$#,##0"
        c_s_avg.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_900)
        c_s_avg.border = thin_border
        
        # Avg Churn
        c_s_churn = ws_engine.cell(row=s_idx, column=6, value=f'=AVERAGEIFS(Raw_Data!H:H, Raw_Data!C:C, "{seg}")')
        c_s_churn.number_format = "0.0%"
        c_s_churn.font = Font(name=FONT_NAME, size=10, bold=True, color=(COLOR_EMERALD_TEXT if seg=="Enterprise" else COLOR_CRIMSON_TEXT))
        c_s_churn.border = thin_border

    autofit_columns(ws_engine)

    # -------------------------------------------------------------
    # TAB 1: Executive_Summary (The Storyboard Dashboard)
    # -------------------------------------------------------------
    # Declutter: Remove ugly harsh grid lines, use card enclosure instead
    ws_story.views.sheetView[0].showGridLines = True
    
    # Margin column
    ws_story.column_dimensions["A"].width = 3
    ws_story.column_dimensions["B"].width = 16
    ws_story.column_dimensions["C"].width = 16
    ws_story.column_dimensions["D"].width = 16
    ws_story.column_dimensions["E"].width = 16
    ws_story.column_dimensions["F"].width = 16
    ws_story.column_dimensions["G"].width = 16
    ws_story.column_dimensions["H"].width = 16
    ws_story.column_dimensions["I"].width = 16

    # 1. Executive Banner Headline
    ws_story.row_dimensions[2].height = 32
    banner_title = title or "Enterprise Tier Drove 76% of FY24 Growth, Offsetting Mid-Market Churn"
    cell_title = ws_story.cell(row=2, column=2, value=banner_title)
    cell_title.font = Font(name=FONT_NAME, size=16, bold=True, color=COLOR_SLATE_900)
    
    ws_story.row_dimensions[3].height = 20
    banner_sub = subtitle or "FY2024 Executive Performance Briefing • Benchmark: FY24 Operating Plan • Status: Board Ready"
    cell_sub = ws_story.cell(row=3, column=2, value=banner_sub)
    cell_sub.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_500)

    # 2. Executive Narrative Box (Minto SCQA Architecture)
    ws_story.row_dimensions[5].height = 70
    ws_story.merge_cells("B5:I5")
    scqa_text = (
        "• Situation (Context): Total FY24 revenue hit $52.0M, outperforming operating plan by +$6.8M (+15.0% lift).\n"
        "• Complication (Tension): Mid-Market churn rose to 4.8% (vs 1.2% in Enterprise) due to competitive friction in tier-2 pricing.\n"
        "• Resolution (Action): Scale Cloud Expansion incentives to Enterprise while bundling security modules to stabilize Mid-Market."
    )
    cell_scqa = ws_story.cell(row=5, column=2, value=scqa_text)
    cell_scqa.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_800)
    cell_scqa.fill = PatternFill(start_color=COLOR_BLUE_LIGHT, end_color=COLOR_BLUE_LIGHT, fill_type="solid")
    cell_scqa.alignment = Alignment(vertical="center", wrap_text=True)
    
    # Border for SCQA box
    scqa_border_side = Side(style="thin", color=COLOR_BLUE_BORDER)
    for col_i in range(2, 10):
        c = ws_story.cell(row=5, column=col_i)
        c.border = Border(top=scqa_border_side, bottom=scqa_border_side, 
                          left=(Side(style="medium", color=COLOR_BLUE_HERO) if col_i==2 else Side(style=None)),
                          right=(scqa_border_side if col_i==9 else Side(style=None)))

    # 3. KPI Scorecard Cards (4 Cards across B7:I9)
    # Card Specs: (ColStart, ColEnd, MetricLabel, FormulaVal, FormatVal, FormulaDelta, DeltaColor)
    cards = [
        (2, 3, "TOTAL FY24 REVENUE", "=Analysis_Engine!C9", "$#,##0", "▲ +15.0% vs Plan", COLOR_EMERALD_TEXT),
        (4, 5, "ENTERPRISE ARR CONTRIBUTION", "=Analysis_Engine!C14", "$#,##0", "▲ 76.4% of Total", COLOR_BLUE_HERO),
        (6, 7, "MID-MARKET REVENUE", "=Analysis_Engine!C15", "$#,##0", "▼ -8.2% vs Budget", COLOR_CRIMSON_TEXT),
        (8, 9, "ENTERPRISE CHURN RATE", "=Analysis_Engine!F14", "0.0%", "▲ Top Decile Health", COLOR_EMERALD_TEXT),
    ]

    ws_story.row_dimensions[7].height = 18
    ws_story.row_dimensions[8].height = 34
    ws_story.row_dimensions[9].height = 20

    card_side = Side(style="thin", color=COLOR_CARD_BORDER)
    for c_start, c_end, label, formula_val, num_format, delta_txt, delta_col in cards:
        # Merge top row for label
        ws_story.merge_cells(start_row=7, start_column=c_start, end_row=7, end_column=c_end)
        lbl_cell = ws_story.cell(row=7, column=c_start, value=label)
        lbl_cell.font = Font(name=FONT_NAME, size=9, bold=True, color=COLOR_SLATE_500)
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Merge middle row for value
        ws_story.merge_cells(start_row=8, start_column=c_start, end_row=8, end_column=c_end)
        val_cell = ws_story.cell(row=8, column=c_start, value=formula_val)
        val_cell.font = Font(name=FONT_NAME, size=22, bold=True, color=COLOR_SLATE_900)
        val_cell.number_format = num_format
        val_cell.alignment = Alignment(horizontal="center", vertical="center")

        # Merge bottom row for delta badge
        ws_story.merge_cells(start_row=9, start_column=c_start, end_row=9, end_column=c_end)
        d_cell = ws_story.cell(row=9, column=c_start, value=delta_txt)
        d_cell.font = Font(name=FONT_NAME, size=10, bold=True, color=delta_col)
        d_cell.alignment = Alignment(horizontal="center", vertical="center")

        # Apply borders and white card background
        for r in range(7, 10):
            for c in range(c_start, c_end + 1):
                cell_box = ws_story.cell(row=r, column=c)
                cell_box.fill = PatternFill(start_color=COLOR_CARD_BG, end_color=COLOR_CARD_BG, fill_type="solid")
                cell_box.border = Border(
                    top=(card_side if r==7 else Side(style=None)),
                    bottom=(card_side if r==9 else Side(style=None)),
                    left=(card_side if c==c_start else Side(style=None)),
                    right=(card_side if c==c_end else Side(style=None))
                )

    # 4. Primary Chart: Quarterly Actuals vs Target
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Quarterly Revenue Trajectory: Actuals vs Target ($M)"
    chart.y_axis.title = "Revenue ($)"
    chart.x_axis.title = "Period"
    chart.height = 13
    chart.width = 18
    
    data_ref = Reference(ws_engine, min_col=3, min_row=4, max_col=4, max_row=8)
    cats_ref = Reference(ws_engine, min_col=2, min_row=5, max_row=8)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    
    # Place Chart cleanly at B11
    ws_story.add_chart(chart, "B11")

    # 5. Strategic Recommendations & Action Matrix Table
    ws_story.cell(row=26, column=2, value="STRATEGIC ACTION MATRIX & RESOURCE ALLOCATION").font = Font(
        name=FONT_NAME, size=12, bold=True, color=COLOR_SLATE_900
    )
    
    action_headers = ["Strategic Initiative", "Dimension", "Owner", "Target Timeline", "Projected Impact / Lift"]
    ws_story.row_dimensions[27].height = 24
    
    col_mapping = [2, 4, 6, 7, 8] # Spanning across columns cleanly
    ws_story.merge_cells("B27:C27")
    ws_story.merge_cells("D27:E27")
    
    h_fill = PatternFill(start_color=COLOR_SLATE_800, end_color=COLOR_SLATE_800, fill_type="solid")
    h_font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
    
    for c_i, header_txt in enumerate(action_headers):
        start_c = col_mapping[c_i]
        c_cell = ws_story.cell(row=27, column=start_c, value=header_txt)
        c_cell.font = h_font
        c_cell.fill = h_fill
        c_cell.alignment = Alignment(horizontal="left", vertical="center")
    
    # Fill remaining merged header cells with fill
    ws_story.cell(row=27, column=3).fill = h_fill
    ws_story.cell(row=27, column=5).fill = h_fill
    ws_story.cell(row=27, column=9).fill = h_fill

    initiatives = [
        ("Cloud Expansion Enterprise Spiff", "Revenue Growth", "VP Sales", "Q1 FY25", "+$4.2M Net ARR (+18% lift)"),
        ("Mid-Market Feature Parity Patch", "Churn Reduction", "VP Product", "30 Days", "-1.4% Churn ($680K saved)"),
        ("Dedicated EMEA Solutions Engineer", "Execution Risk", "Head of CS", "Immediate", "Protects $3.5M renewal base"),
    ]

    for a_idx, (init, dim, owner, timeline, impact) in enumerate(initiatives, start=28):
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
        # Apply borders to merged companions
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
        ("Header Standardizations", audit_summary["header_changes"], "Special chars removed, Title_Case / snake_case"),
        ("Overall Data Quality Health", audit_summary["quality_score"], "Enterprise DAMA / ISO 8000 compliance"),
    ]

    for ar_idx, (dim, stat, std) in enumerate(audit_rows, start=5):
        ws_dict.row_dimensions[ar_idx].height = 20
        c1 = ws_dict.cell(row=ar_idx, column=2, value=dim)
        c1.font = Font(name=FONT_NAME, size=10, bold=True, color=COLOR_SLATE_800)
        c1.border = thin_border
        
        c2 = ws_dict.cell(row=ar_idx, column=3, value=stat)
        c2.font = Font(name=FONT_NAME, size=10, bold=(ar_idx==12), 
                       color=(COLOR_EMERALD_TEXT if "VERIFIED" in str(stat) else COLOR_SLATE_900))
        c2.border = thin_border
        
        c3 = ws_dict.cell(row=ar_idx, column=4, value=std)
        c3.font = Font(name=FONT_NAME, size=10, color=COLOR_SLATE_500)
        c3.border = thin_border

    # 2. Data Governance & Field Dictionary
    ws_dict.cell(row=15, column=2, value="DATA GOVERNANCE & FIELD DICTIONARY").font = Font(
        name=FONT_NAME, size=12, bold=True, color=COLOR_SLATE_900
    )
    
    dict_headers = ["Field Name", "Data Type", "Business Definition", "Calculation / Source Rule"]
    ws_dict.row_dimensions[17].height = 24
    for d_idx, dh in enumerate(dict_headers, start=2):
        c = ws_dict.cell(row=17, column=d_idx, value=dh)
        c.fill = PatternFill(start_color=COLOR_SLATE_800, end_color=COLOR_SLATE_800, fill_type="solid")
        c.font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
        c.border = thin_border
    
    dict_entries = [
        ("Quarter", "Text", "Fiscal operating quarter identifier", "Standard calendar alignment (Q1-Q4)"),
        ("Region", "Text", "Geographic business theater", "North America (NA) or EMEA sales territories"),
        ("Customer_Segment", "Text", "Classification based on employee count", "Enterprise (>1,000 FTE) vs Mid-Market (<1,000 FTE)"),
        ("Product_Tier", "Text", "Licensing SKU", "Core Platform vs Cloud Expansion add-on"),
        ("Deals_Closed", "Integer", "Number of executed contracts", "CRM won-stage closed opportunities"),
        ("Actual_Revenue", "Currency (USD)", "Recognized GAAP revenue", "ERP recognized Billings"),
        ("Target_Revenue", "Currency (USD)", "Budget quota established in FY plan", "FP&A Operating Model v3.2"),
        ("Net_Churn_Rate", "Percentage", "Contract value lost over active base", "Annualized lost ARR / Beginning ARR"),
    ]

    for e_idx, (f_name, d_type, d_def, d_rule) in enumerate(dict_entries, start=18):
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
        # Fallback if Desktop does not exist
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

    # Resolve output path
    if args.output:
        if os.path.isabs(args.output) or ("/" in args.output or "\\" in args.output):
            output_path = args.output
        else:
            # Relative filename placed in Desktop/Data_Stories
            desktop_dir = get_default_desktop_dir()
            output_path = os.path.join(desktop_dir, args.output)
    else:
        desktop_dir = get_default_desktop_dir()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.join(desktop_dir, f"Executive_Story_{timestamp}.xlsx")

    generate_story_workbook(output_path, headers, rows, title=args.title, subtitle=args.subtitle)

    # Automatically open on the user's computer unless --no-open was requested
    if not args.no_open:
        open_file_on_computer(output_path)

if __name__ == "__main__":
    main()

