# Excel Formula Recipes for Data Storytelling

A curated library of professional, robust Excel formulas designed for high-performance data modeling, dynamic dashboarding, and automated narrative generation.

---

## 1. Modular & Clean Logic with `LET`

The `LET` function allows you to assign names to calculation results, preventing repetitive nested formulas, speeding up calculation times, and creating self-documenting code.

### A. Shielded Period-over-Period Variance with Benchmark
Calculates percentage variance between current actuals and budget/target, gracefully handling zero or missing baselines:
```excel
=LET(
    actual, SUMIFS(Sales[Amount], Sales[Region], B5, Sales[Period], "Current"),
    target, SUMIFS(Sales[Amount], Sales[Region], B5, Sales[Period], "Target"),
    variance, actual - target,
    pct_var, IFERROR(variance / ABS(target), 0),
    pct_var
)
```

### B. Weighted Average Margin Calculation
```excel
=LET(
    rev, Sales[Revenue],
    margin_pct, Sales[MarginRate],
    total_rev, SUM(rev),
    IF(total_rev = 0, 0, SUMPRODUCT(rev, margin_pct) / total_rev)
)
```

---

## 2. Dynamic Array Story Engines (Excel 365 & 2021)

### A. Dynamic Top 5 Growth Drivers (Automated Leaderboard)
Extracts and sorts the top 5 contributing categories without needing PivotTables or manual copy-pasting:
```excel
=CHOOSEROWS(
    SORT(
        FILTER(HSTACK(ProductData[ProductName], ProductData[NetGrowth]), ProductData[NetGrowth] > 0),
        2, -1
    ),
    SEQUENCE(5)
)
```

### B. Segment-Filtered Unique Dropdown / Dimension List
```excel
=SORT(UNIQUE(FILTER(Sales[Region], Sales[Active] = TRUE)))
```

### C. Pareto Cumulative Distribution (80/20 Analysis)
In cell `D2` (where `C2#` is a sorted list of revenue):
```excel
=SCAN(0, C2#, LAMBDA(acc, val, acc + val)) / SUM(C2#)
```

---

## 3. High-Precision Lookups & Error Handling

### A. Multi-Condition Lookup with `XLOOKUP`
Finds target for a specific Region AND Product category without helper columns:
```excel
=XLOOKUP(1, (Targets[Region] = B5) * (Targets[Category] = C5), Targets[TargetAmount], 0)
```

### B. Universal Robust Lookup (`INDEX/MATCH` Fallback)
For environments where `XLOOKUP` is unavailable:
```excel
=IFERROR(
    INDEX(Targets[TargetAmount], MATCH(1, (Targets[Region]=B5) * (Targets[Category]=C5), 0)),
    0
)
```

---

## 4. Dynamic Narrative Generation in Cells

Automate executive commentary so that when numbers refresh, the spreadsheet writes its own English takeaway sentences!

### A. Dynamic Top-Performer Headline Formula
```excel
="Headline: "&INDEX(SORT(Summary[Category]:Summary[Revenue], 2, -1), 1, 1)&
 " led performance with "&TEXT(MAX(Summary[Revenue]), "$#,##0K")&
 " ("&TEXT(MAX(Summary[Revenue])/SUM(Summary[Revenue]), "0.0%")&" of total), accelerating at "&
 TEXT(VLOOKUP(INDEX(SORT(Summary[Category]:Summary[Revenue], 2, -1), 1, 1), Summary[Category]:Summary[YoYGrowth], 2, FALSE), "+0.0%;-0.0%")&" YoY."
```

### B. Dynamic Variance Alert Callout
```excel
=LET(
    act, Summary!C10,
    tgt, Summary!D10,
    gap, act - tgt,
    pct, IFERROR(gap / tgt, 0),
    IF(gap >= 0,
        "🟢 Target achieved: Surplus of "&TEXT(gap, "$#,##0")&" (+"&TEXT(pct, "0.0%")&").",
        "🔴 Under target: Deficit of "&TEXT(ABS(gap), "$#,##0")&" ("&TEXT(pct, "-0.0%")&"). Review drag in EMEA."
    )
)
```

---

## 5. Professional Custom Number Formatting Strings

Apply these strings via `Ctrl+1` > **Number** > **Custom**:

| Purpose | Format String | Display Example (Pos / Neg / Zero) |
|---|---|---|
| **KPI Variance Percentage** | `+0.0%;-0.0%;"0.0%"` | `+14.2%` / `-3.8%` / `0.0%` |
| **KPI Delta with Glyphs** | `▲ +0.0%;▼ -0.0%;" 0.0%"` | `▲ +14.2%` / `▼ -3.8%` / ` 0.0%` |
| **Currency in Thousands (K)**| `$#,##0,\K;($#,##0,\K);"-"` | `$4,250K` / `($120K)` / `-` |
| **Currency in Millions (M)** | `$#,##0.0,,\M;($#,##0.0,,\M);"-"` | `$12.4M` / `($0.8M)` / `-` |
| **KPI Card Short Number** | `[>=1000000]$#,##0.0,,"M";[>=1000]$#,##0,"K";$#,##0` | `$14.2M` / `$350K` / `$840` |
| **Muted Zero Values** | `#,##0.00;(#,##0.00);""` | Displays blank instead of `0.00` |
