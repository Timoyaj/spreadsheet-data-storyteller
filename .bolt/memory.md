# Project memory

## Product intent & audience

- Python CLI tool / AI Agent Skill called "Spreadsheet Data Storyteller"
- Transforms raw tabular data (CSV/Excel) into styled 4-tab executive Excel workbooks
- Tabs: Executive Summary → Analysis Engine → Raw Data → Data Dictionary
- Includes KPI scorecards, decluttered charts, dynamic formulas, Minto SCQA narrative box
- Not a web app — no frontend, database, or server
- Built on `openpyxl`

## Brand personality & voice

- Methodology-driven, synthesizes Knaflic, Tufte, Minto, Dykes, Few
- Executive presentation tone — clear, decluttered, data-driven narrative
- Reference docs are thorough and well-researched

## Visual design & UX direction

- Decluttered aesthetic: chart borders removed, vertical gridlines eliminated, lightened horizontal gridlines, direct data labels
- Gridlines off on Executive Summary tab per design system
- KPI cards intended to include micro sparklines
- Chart style should follow 7-step decluttering checklist from reference docs
- Clean separation of presentation (Exec Summary), logic (Analysis Engine), governance (Data Dictionary)

## Decisions, constraints & rationale

- Cleaning pipeline: header normalization, ghost-row trimming, de-dup, currency/percentage/parentheses coercion, null isolation, audit log
- Demo-data path works end-to-end and produces valid `.xlsx`
- Known issues identified in review:
  - Analysis Engine formulas hardcode demo column refs (F:F, G:G, E:E, H:H); quarters/segments hardcoded
  - SCQA narrative, KPI labels/deltas, banner, action matrix, data dictionary all static strings matching demo data
  - Script sets `showGridLines=True` on all tabs, contradicting SKILL.md and design-system docs
  - BarChart uses `style=10` with default gridlines/borders/detached legend — no decluttering applied
  - No sparklines implemented (openpyxl lacks native support)
  - CSV parsing doesn't handle quoted fields with commas; value coercion fragile
  - Empty `package-lock.json` present in pure-Python project

## Open questions & assumptions

- Priority: make script dynamically adapt to arbitrary input data (formulas, narrative, KPI cards, data dictionary) vs. fix specific issues (chart decluttering, gridlines)
- User hasn't yet chosen direction for fixes
- Sparkline workaround approach undecided