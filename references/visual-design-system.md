# Visual Design System for Spreadsheet Dashboards & Stories

A standardized design system that elevates raw spreadsheets into C-suite presentation surfaces.

---

## 1. Typography Standards

| Environment | Primary Font Family | Fallback Font | Key Trait |
|---|---|---|---|
| **Microsoft Excel** | `Aptos` (Excel 365) or `Segoe UI` | `Calibri`, `Arial` | High legibility at small sizes, clear tabular numerals |
| **Google Sheets** | `Inter` or `Roboto` | `Open Sans`, `Arial` | Modern grotesque sans-serif with crisp rendering |

### Type Scale & Hierarchy

| Role | Font Size | Weight | Color (Hex) | Alignment | Purpose |
|---|---|---|---|---|---|
| **Storyboard Title** | 18–20pt | Bold | `#0F172A` (Slate 900) | Left | Executive takeaway headline |
| **Storyboard Subtitle** | 10–11pt | Regular | `#64748B` (Slate 500) | Left | Context, date scope, benchmark |
| **Section Header** | 13–14pt | Bold | `#1E293B` (Slate 800) | Left | Major section title (e.g. "Core Growth Drivers") |
| **KPI Metric Value** | 20–24pt | Bold | `#0F172A` (Slate 900) | Center / Left | Big number hero value |
| **KPI Label** | 9–10pt | Semi-bold / Uppercase | `#64748B` (Slate 500) | Center / Left | Metric definition (e.g., "NET MRR EXPANSION") |
| **KPI Delta Badge** | 10–11pt | Bold | `#16A34A` / `#DC2626` | Center / Left | Period-over-period variance with `▲`/`▼` |
| **Table Header** | 10–11pt | Bold | `#FFFFFF` or `#1E293B` | Left/Right | Column headers in data tables |
| **Table Data Cells** | 10pt | Regular | `#1E293B` (Slate 800) | Left (text), Right (nums) | Standard row values |
| **Footnote / Source** | 8–9pt | Italic | `#94A3B8` (Slate 400) | Left | Data freshness, calculations, disclaimers |

---

## 2. Color Palettes & Design Tokens

### Executive Palette A: Modern Slate & Royal Blue (Default)
Ideal for SaaS, Tech, Operations, and General Corporate presentations.

| Token Name | Hex Code | Role | Description |
|---|---|---|---|
| `canvas_bg` | `#F8FAFC` | Background | Soft off-white page canvas |
| `card_bg` | `#FFFFFF` | Card Surface | Clean white card container |
| `card_border` | `#E2E8F0` | Card Border | 1px subtle boundary |
| `text_primary` | `#0F172A` | Primary Text | Slate 900, high contrast |
| `text_secondary`| `#475569` | Secondary Text | Slate 600, labels and context |
| `text_muted` | `#94A3B8` | Muted Text | Slate 400, footnotes and borders |
| `focal_accent` | `#2563EB` | Story Focus | Royal Blue 600, hero series and active callouts |
| `comparison` | `#CBD5E1` | Context Series | Slate 300, muted benchmark bars or prior-year lines |
| `alert_pos` | `#16A34A` | Success / Gain | Emerald 600, outperformance |
| `alert_neg` | `#DC2626` | Risk / Loss | Crimson 600, churn, budget overrun, drag |

### Executive Palette B: Tech Emerald & Dark Slate
Ideal for Sustainability, Climate Tech, Healthcare, and Growth-focused reports.
- Primary Focal Accent: `#0D9488` (Teal 600) or `#059669` (Emerald 600)
- Secondary Context: `#94A3B8` (Slate 400)
- Contrast Header Fill: `#0F172A` (Slate 900)

### Executive Palette C: Classic Finance & Navy
Ideal for Investment Banking, PE/VC, and Audit reports.
- Primary Focal Accent: `#1E3A8A` (Navy 900)
- Secondary Context: `#D1D5DB` (Gray 300)
- Semantic Gain/Loss: `#15803D` (Dark Green) / `#B91C1C` (Dark Red)

---

## 3. Cell Sizing & Grid Rhythm

### Row Heights (Points)
- **Top Margin / Buffer (Row 1)**: `15pt`
- **Dashboard Banner Title (Row 2)**: `30pt`
- **Dashboard Banner Subtitle (Row 3)**: `20pt`
- **Section Heading Rows**: `26pt`
- **KPI Card Header Row**: `18pt`
- **KPI Card Value Row**: `34pt`
- **KPI Card Delta & Sparkline Row**: `22pt`
- **Standard Table Header Row**: `24pt`
- **Standard Table Data Rows**: `20pt`
- **Spacer Rows between blocks**: `12pt`

### Column Widths
- **Margin Column A**: `3 to 4` (Provides breathing room from sheet border)
- **Standard Category / Dimension Columns**: `18 to 28`
- **Standard Numeric / Metric Columns**: `14 to 18`
- **Percentage / Ratio Columns**: `12 to 14`
- **KPI Card Width**: Span across `2 to 3` standardized columns (Total width ~ `24 to 30`)

---

## 4. Component Layout Blueprints

### A. The 3-Row KPI Card Layout
A single KPI card is structured over 3 merged rows within 2 columns (e.g., Columns B:C):

```
┌──────────────────────────────────────────────┐
│  Row 6: [B6:C6 Merged]  NET NEW ARR          │ (9pt Slate 500, Uppercase)
├──────────────────────────────────────────────┤
│  Row 7: [B7:C7 Merged]  $2,450,000           │ (22pt Bold Slate 900)
├──────────────────────┬───────────────────────┤
│  Row 8: [B8] ▲ +18.4%│ [C8] [ SPARKLINE ]    │ (10pt Bold Emerald / Line)
└──────────────────────┴───────────────────────┘
```
- **Styling**:
  - Fill: `#FFFFFF`
  - Border: Thin outline `#CBD5E1` around the perimeter `B6:C8`.
  - Number format in B7: `$#,##0` or `$#,##0K`
  - Formula in B8: `=(Actual - Benchmark)/ABS(Benchmark)` formatted as `+0.0%;-0.0%;"0.0%"`

### B. The Executive Narrative Callout Block
Place directly above or beside the primary visual to ensure executives read the takeaway first:

```
┌───────────────────────────────────────────────────────────────────────────────┐
│  EXECUTIVE BRIEFING & STRATEGIC TAKEAWAY                                      │
├───────────────────────────────────────────────────────────────────────────────┤
│  • Situation: Q3 total bookings reached $14.2M, beating target by +6.2%.      │
│  • Complication: Mid-Market renewal rates fell 12% due to feature gap in V2.  │
│  • Core Action: Expedite Patch 2.4 and assign dedicated technical TAMs to     │
│    the 24 at-risk enterprise accounts before Q4 renewal window.               │
└───────────────────────────────────────────────────────────────────────────────┘
```
- **Styling**:
  - Fill: `#F1F5F9` (Slate 100) or `#EFF6FF` (Blue 50)
  - Left Border: Thick 3px accent line (`#2563EB`)
  - Typography: 10pt Regular `#1E293B`

---

## 5. Conditional Formatting Discipline

Never paint spreadsheets like a rainbow. Restrict conditional formatting to 3 precise patterns:

1. **Directional Variance Pills**:
   - Condition: Value > 0 → Soft Light Green fill (`#DCFCE7`) with Dark Emerald text (`#166534`).
   - Condition: Value < 0 → Soft Light Red fill (`#FEE2E2`) with Dark Crimson text (`#991B1B`).
2. **Data Bars (Micro Horizontal Bar Charts)**:
   - Apply data bars inside tables for high-density ranking (e.g., pipeline volume by sales rep).
   - Rules: Use solid fill (never gradient), muted slate/blue (`#93C5FD`), and show numbers right-aligned.
3. **Top 10% / Outlier Alert**:
   - Highlight only values that exceed $2\sigma$ or 90th percentile to spot anomalies without visual noise.
