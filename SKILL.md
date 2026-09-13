---
name: spreadsheet-data-storyteller
description: Transforms raw tabular data (Excel or Google Sheets) into executive-grade data stories featuring automated formula models, KPI scorecards, decluttered charts, and persuasive Minto SCQA narrative commentary.
argument-hint: "[file-path-or-sheet-url] [optional: business question/goal]"
metadata:
  author: antigravity
  version: "1.0.0"
---

# Spreadsheet Data Storyteller

Transform raw data (Excel `.xlsx`, `.csv`, or Google Sheets) into executive-grade visual data stories. The skill engineers robust spreadsheet formulas, designs decluttered C-suite dashboards, and writes persuasive narrative summaries following established data storytelling frameworks (Cole Nussbaumer Knaflic, Brent Dykes, Barbara Minto, and Edward Tufte).

---

## When to Use

Activate this skill whenever the user:
- Provides an Excel file (`.xlsx`), CSV file, or Google Sheets link and asks to "tell a story with the data", "analyze this", or "create an executive dashboard".
- Asks to write spreadsheet formulas (`SUMIFS`, `XLOOKUP`, `LET`, dynamic arrays, `QUERY`, `SPARKLINE`) that model and summarize business performance.
- Wants professional data visualization in Excel or Google Sheets (eliminating chart clutter, applying preattentive focus, styling KPI cards).
- Requests a C-suite presentation, slide summary, or executive brief based on spreadsheet data.

---

## Core Principles & Philosophy

Never present an uncontextualized wall of numbers or default spreadsheet charts. Every deliverable must adhere to the **Data Storytelling Triad**:
1. **Data Grounding**: All claims, metrics, and KPI cards must trace directly to dynamic spreadsheet formulas and verifiable math.
2. **Visual Simplicity (Decluttering)**: Maximize Tufte's Data-to-Ink ratio. Remove heavy borders, eliminate vertical gridlines, mute comparison series to neutral gray, and use a single deliberate accent color (`#2563EB`) to direct visual attention.
3. **Persuasive Narrative**: Structure the commentary using Barbara Minto's Pyramid Principle (**BLUF** — Bottom Line Up Front) and the **SCQA** framework (Situation, Complication, Question, Answer).

---

## Architecture of a Story Workbook

Every generated workbook must separate presentation from data storage across dedicated tabs:

```
┌───────────────────────────────────────────────────────────────────────────┐
│                        WORKBOOK STRUCTURE PATTERN                         │
├───────────────────┬───────────────────┬───────────────────┬───────────────┤
│ Tab 1: Executive  │ Tab 2: Analysis   │ Tab 3: Cleaned    │ Tab 4: Data   │
│ Storyboard & KPIs │ & Summary Engine  │ Normalized Data   │ Dictionary    │
│ (Presentation)    │ (Formula Hub)     │ (Source Tables)   │ (Governance)  │
└───────────────────┴───────────────────┴───────────────────┴───────────────┘
```

1. **`Executive_Summary` / `Storyboard`**:
   - **Executive Header**: Action-oriented takeaway headline + subtitle (date range, scope).
   - **Minto SCQA Context Box**: Situation, Complication, Question, and Recommended Answer.
   - **KPI Scorecard Deck**: 3 to 5 visual KPI metric cards (Large 22pt bold value, % delta badge with `▲`/`▼`, micro sparkline).
   - **Primary Visual**: Decluttered chart with in-chart callout annotations highlighting pivotal events/turning points.
   - **Action & Decision Matrix**: Specific business recommendations, ownership, timelines, and projected ROI.
2. **`Analysis_Engine`**:
   - Dynamic formula aggregation hub (`SUMIFS`, `XLOOKUP`, `LET`, `SORT`, `FILTER`, `UNIQUE`).
   - Keeps presentation layout pristine and resilient against accidental row/column deletions.
3. **`Raw_Data`**:
   - Cleaned, normalized source data formatted as an official Excel Table (`ListObject`) or named range.
4. **`Data_Dictionary`**:
   - Field definitions, data types, business calculation rules, and data freshness timestamps.

---

## Standard Execution Workflow

When a user provides data, execute these 6 phases:

### Phase 0: Professional Data Sanitization & Hygiene Audit
**MANDATORY**: Never analyze raw unwashed data. Before statistical profiling or formula modeling:
1. **Header Normalization**: Strip whitespace, remove disruptive punctuation (`#`, `$`, `%`, `@`), and convert to clean snake_case or Title_Case.
2. **Ghost Cell & Trailing Row Trimming**: Discard trailing empty rows and ghost columns that only contain spaces or delimiters.
3. **De-duplication**: Detect and drop redundant duplicate rows; log the count.
4. **Type Coercion**:
   - Strip currency symbols (`$`, `€`), commas, and whitespace.
   - Convert accounting negative parentheses `(1,200)` to `-1200`.
   - Coerce dates to ISO 8601 (`YYYY-MM-DD`).
   - Standardize percentages to consistent decimal floats (`0.15`).
   - Trim leading/trailing whitespace and internal double spaces in text.
5. **Missing Value Protocol**: Audit nulls, `NaN`, `"-"`, `"N/A"`, and `#VALUE!`. Never allow silent arithmetic corruption.
6. **Outlier & Anomaly Screening**: Calculate IQR fences to flag operational data entry errors.
7. **Compile Data Hygiene Audit Log**: Record records ingested vs. cleaned, duplicates removed, and type conversions performed. Refer to [`references/data-cleaning-standards.md`](references/data-cleaning-standards.md).

### Phase 1: Ingestion & Statistical Profiling
1. Inspect the cleaned dataset structure: row count, column data types, date range, numeric measures, and categorical dimensions.
2. Calculate foundational statistics: totals, averages, median, distributions, min/max, missing values, and anomalies.
3. Identify the key business questions:

   - What is the primary metric of success (e.g., ARR, Gross Margin, Retention, Conversion)?
   - Where is the variance coming from (which segment, geography, or product line)?
   - What is the friction point or leak?

### Phase 2: Story Discovery & Narrative Structuring
1. Find the **Hero Metric** (the top driver of growth or outperformance).
2. Find the **Tension Point** (the drag, bottleneck, cost blowout, or churn risk).
3. Draft the **Action Headline**:
   - *Weak*: "Quarterly Revenue by Region"
   - *Strong*: "Enterprise Tier Drove 72% of Q3 Growth, Offsetting a 14% Dip in Mid-Market Renewal Rate"
4. Structure the Minto SCQA narrative.

### Phase 3: Formula Modeling (Excel or Google Sheets)
- **For Excel**: Use modern Excel 365 / 2021 formulas: `LET`, `XLOOKUP`, `SUMIFS`, `SORT`, `FILTER`. Refer to [`excel-recipes.md`](references/excel-recipes.md).
- **For Google Sheets**: Use `QUERY`, `FILTER`, `ARRAYFORMULA`, and native `=SPARKLINE(...)`. Refer to [`sheets-recipes.md`](references/sheets-recipes.md).
- Always shield formulas with `IFERROR(..., 0)` or `IFNA(...)`.
- Use custom number formatting: `+0.0%;-0.0%;"0.0%"` or `▲ +$#,##0K;▼ -$#,##0K;"-$0K"`.

### Phase 4: Visual Staging & Chart Decluttering
- Choose the correct visual archetype using [`chart-selection-matrix.md`](references/chart-selection-matrix.md).
- Follow the **60-30-10 Color Rule** and typography tokens in [`visual-design-system.md`](references/visual-design-system.md).
- Remove default chartjunk: eliminate background fills, remove vertical gridlines, lighten horizontal lines to `#E2E8F0`, and label data points directly.

### Phase 5: Automated Delivery & Computer Launch
- **Desktop Directory Creation & Storage**:
  The skill automatically creates a dedicated `Data_Stories` folder on the user's Desktop:
  `C:\Users\<USER>\Desktop\Data_Stories\` (or `~/Desktop/Data_Stories/`).
  All generated `.xlsx` workbooks and visual assets are saved directly into this folder.
- **Automated Open on User's Computer**:
  Upon saving the output, the skill immediately triggers the operating system's native application launcher (`os.startfile(...)` on Windows, `open` on macOS, `xdg-open` on Linux) to open the final `.xlsx` workbook on the user's screen so they can inspect the interactive visuals, formulas, and cards immediately.
- **Direct Excel Generation Command**:
  Run the bundled script `scripts/generate_story_workbook.py`:
  ```powershell
  python C:\Users\USER\.gemini\config\skills\spreadsheet-data-storyteller\scripts\generate_story_workbook.py --input <data.csv|data.xlsx>
  ```
  *(By default, this writes to `Desktop/Data_Stories/` and automatically opens the file on the user's computer).*
- **Google Sheets Delivery**:
  Provide copy-pasteable formulas, structure tables, and the included Google Apps Script snippet from [`sheets-recipes.md`](references/sheets-recipes.md) for 1-click cloud generation.
- **Executive Presentation in Chat**:
  Provide a markdown executive briefing featuring the BLUF, KPI summary table, narrative insights, and strategic recommendations, with clickable links to the saved Desktop file.


---

## Reference Knowledge Base

| Topic | File Reference |
|---|---|
| **Data Cleaning Standards & Hygiene** | [`references/data-cleaning-standards.md`](references/data-cleaning-standards.md) |
| **Data Storytelling Principles** | [`references/principles.md`](references/principles.md) |
| **Visual Design System & Tokens** | [`references/visual-design-system.md`](references/visual-design-system.md) |
| **Excel Formula Recipes** | [`references/excel-recipes.md`](references/excel-recipes.md) |
| **Google Sheets & Apps Script Recipes** | [`references/sheets-recipes.md`](references/sheets-recipes.md) |
| **Chart Selection & Decluttering Matrix** | [`references/chart-selection-matrix.md`](references/chart-selection-matrix.md) |

