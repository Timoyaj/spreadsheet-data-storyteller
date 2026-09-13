# 📊 Spreadsheet Data Storyteller

> **Transform raw tabular data (Excel `.xlsx`, `.csv`, or Google Sheets) into executive-grade visual data stories with automated data cleaning, dynamic formula models, KPI scorecards, decluttered charts, and persuasive Minto SCQA narrative commentary.**

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](https://opensource.org/licenses/MIT)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-brightgreen.svg)](https://www.python.org/)
[![Excel 365 / 2021](https://img.shields.io/badge/Excel-365%20%7C%202021%2B-success.svg)](https://products.office.com/excel)
[![Google Sheets](https://img.shields.io/badge/Google%20Sheets-Compatible-34A853.svg)](https://sheets.google.com)

---

## 🎯 Overview

Spreadsheet Data Storyteller is an AI Agent Skill and automation toolkit designed to bridge the gap between raw data dumps and C-suite decision-making.

Most spreadsheets fail to communicate because they present walls of uncontextualized numbers and cluttered default charts. This project implements the **Data Storytelling Triad**:

```
                      ┌────────────────────────┐
                      │      NARRATIVE         │
                      │  (Minto / Dykes Arc)   │
                      └───────────┬────────────┘
                                 / \
                                /   \
                        Explain/     \Engage
                              /       \
                             /  CHANGE \
                            /  (ACTION) \
                           /             \
┌─────────────────────────┐/               \┌─────────────────────────┐
│          DATA           ├─────────────────┤         VISUALS         │
│(Clean, Modeled, Formulas)│    Enlighten    │(Tufte / Knaflic / Few)  │
└─────────────────────────┘                 └─────────────────────────┘
```

1. **Data Grounding (Formulas & Hygiene)**: Enforces ISO 8000 / DAMA data sanitization standards, models clean dynamic formulas (`SUMIFS`, `LET`, `XLOOKUP`, dynamic arrays), and decouples calculations from presentation.
2. **Visual Simplicity (Decluttering)**: Maximizes Edward Tufte's Data-to-Ink ratio and Cole Nussbaumer Knaflic's preattentive visual design (60-30-10 color rule, zero chartjunk, no vertical gridlines).
3. **Persuasive Business Narrative**: Structures executive commentary using Barbara Minto's Pyramid Principle (**BLUF** — Bottom Line Up Front) and the **SCQA** framework (Situation, Complication, Question, Answer).

---

## 📑 The 4-Tab Storyboard Architecture

Every generated workbook separates presentation from raw data across 4 dedicated worksheets:

```
┌───────────────────────────────────────────────────────────────────────────┐
│                        WORKBOOK STRUCTURE PATTERN                         │
├───────────────────┬───────────────────┬───────────────────┬───────────────┤
│ Tab 1: Executive  │ Tab 2: Analysis   │ Tab 3: Cleaned    │ Tab 4: Data   │
│ Storyboard & KPIs │ & Summary Engine  │ Normalized Data   │ Dictionary    │
│ (Presentation)    │ (Formula Hub)     │ (Source Tables)   │ (Governance)  │
└───────────────────┴───────────────────┴───────────────────┴───────────────┘
```

1. **`Executive_Summary`**:
   - **Executive Header**: Action-oriented takeaway headline + date scope.
   - **Minto SCQA Context Box**: Situation, Complication, Question, and Recommended Decision.
   - **KPI Scorecard Deck**: 4 styled cards featuring large 22pt bold values, `% variance` badges (`▲ +15.0%`), and semantic color cues.
   - **Primary Visual**: Decluttered chart comparing actuals vs. targets with direct labels.
   - **Strategic Action Matrix**: Key business initiatives, executive owners, target timelines, and expected financial ROI.
2. **`Analysis_Engine`**:
   - Dynamic formula aggregation hub (`SUMIFS`, `AVERAGEIFS`, `% Variance`, `IFERROR`). Keeps the presentation layout safe from accidental formula corruption.
3. **`Raw_Data`**:
   - Normalized source data with standardized headers, locked formats, and zero ghost cells.
4. **`Data_Dictionary`**:
   - **Data Sanitization & Quality Audit Report**: Records ingested rows, duplicates dropped, nulls handled, and data types coerced.
   - **Field Governance Dictionary**: Definitions, data types, and business calculation rules.

---

## 🧹 Professional Data Cleaning Standards (Phase 0)

Before analyzing data, the built-in sanitization engine enforces strict hygiene:
- **Header Sanitization**: Strips whitespace, removes special characters (`#`, `$`, `%`, `@`, etc.), and standardizes to `snake_case` or `Title_Case`.
- **Ghost Cell Trimming**: Removes empty trailing rows and blank columns.
- **De-duplication**: Identifies and drops duplicate rows based on hash-signatures.
- **Strict Type Coercion**:
  - Currency strings (`"$4,200,000"` $\rightarrow$ `4200000`).
  - Accounting negative parentheses (`"(1,250.00)"` $\rightarrow$ `-1250.0`).
  - Percentages (`"1.2%"` $\rightarrow$ `0.012`).
  - Dates normalized to ISO 8601 (`YYYY-MM-DD`).
- **Null Value Isolation**: Neutralizes `NaN`, `None`, `"N/A"`, and `"-"` to prevent `#VALUE!` formula failures.

---

## 🚀 Quick Start & CLI Usage

### Prerequisites
```bash
pip install openpyxl
```

### 1. Run with Demo Data
Compiles an enterprise quarterly performance story workbook, saves it to your Desktop in `Desktop/Data_Stories/`, and automatically opens it on your computer:
```bash
python scripts/generate_story_workbook.py
```

### 2. Run with Your Own Data (CSV or Excel)
```bash
python scripts/generate_story_workbook.py --input path/to/your_data.csv
```

### Command Line Options
```text
Options:
  -i, --input TEXT      Path to input CSV or XLSX data file.
  -o, --output TEXT     Path to output XLSX file (defaults to ~/Desktop/Data_Stories/).
  -t, --title TEXT      Custom executive takeaway banner headline.
  -s, --subtitle TEXT   Custom dashboard subtitle and scope.
  --no-open             Do not automatically launch the file after generation.
```

---

## 🧠 Using as an AI Agent Skill

This repository is formatted as an **Agent Skill** compatible with Google Antigravity, Claude Code, and OpenAI Operator.

### Installation
Clone or copy this directory into your agent skills root:
```bash
# For Google Antigravity / Gemini CLI:
git clone https://github.com/Timoyaj/spreadsheet-data-storyteller.git ~/.gemini/config/skills/spreadsheet-data-storyteller

# For Workspace-specific agents:
git clone https://github.com/Timoyaj/spreadsheet-data-storyteller.git .agents/skills/spreadsheet-data-storyteller
```

### Triggering the Skill in Chat
Simply upload or point to a dataset and prompt:
> *"Clean this data, analyze the core business drivers, and build an executive storytelling spreadsheet on my Desktop."*

---

## 📚 Reference Knowledge Base

- [**`references/principles.md`**](references/principles.md): Deep-dive into Knaflic, Dykes, Minto, Tufte, Gestalt visual perception, and preattentive design.
- [**`references/data-cleaning-standards.md`**](references/data-cleaning-standards.md): ISO 8000 / DAMA data quality standards and sanitization protocols.
- [**`references/visual-design-system.md`**](references/visual-design-system.md): Exact hex color tokens, typography hierarchy, row heights, and card layout specs.
- [**`references/excel-recipes.md`**](references/excel-recipes.md): Modern Excel formulas (`LET`, dynamic arrays, `XLOOKUP`, dynamic English commentary formulas).
- [**`references/sheets-recipes.md`**](references/sheets-recipes.md): Google Sheets formulas (`QUERY`, native `=SPARKLINE(...)`, and Google Apps Script).
- [**`references/chart-selection-matrix.md`**](references/chart-selection-matrix.md): Analytical goal-to-visual mapping, forbidden chart types, and the 7-step decluttering checklist.

---

## 📄 License

MIT License © 2026 Timothy Terungwa Yaji ([Timoyaj](https://github.com/Timoyaj)).
