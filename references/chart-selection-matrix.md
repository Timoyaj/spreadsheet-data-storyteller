# Chart Selection & Decluttering Matrix

Selecting the right chart and ruthlessly removing chart clutter are the two most critical steps in visual data storytelling.

---

## 1. Relationship-to-Visual Decision Matrix

| Analytical Goal | Recommended Chart | Muted Context Series | Focal Story Highlight | When to Avoid |
|---|---|---|---|---|
| **Trend Over Time (Continuous)** | **Line Chart** (1–4 lines max) | Gray `#94A3B8` lines | Thick `#2563EB` line + direct point label at end | Avoid when intervals are irregular or few (<3 data points) |
| **Discrete Period Comparison** | **Vertical Column Chart** | Neutral slate bars | Single colored bar for the anomalous/peak period | Avoid when category names are long (use horizontal bar) |
| **Category Ranking (Static)** | **Horizontal Bar Chart** (Sorted Descending) | `#CBD5E1` for ranks 2–10 | `#2563EB` for Rank #1 (Hero driver) | Avoid when sorting is random; always sort by value |
| **Part-to-Whole / Share** | **100% Stacked Bar** or **Waterfall** | Muted segments | High-contrast accent on the dominant segment | **NEVER use pie charts** with >3 slices or donut charts |
| **Variance vs Target / Budget** | **Bullet Graph** or **Overlapping Column** | Gray bar = Target | Slim colored bar = Actual | Avoid raw side-by-side grouped bars if variance is small |
| **Cumulative Impact / Bridge** | **Waterfall Chart** | Gray for start/end | Green `#16A34A` (lift), Red `#DC2626` (drag) | Avoid when intermediate steps have no chronological order |
| **Distribution** | **Histogram** or **Box Plot** | Neutral slate fill | Highlight the outlier bucket or interquartile range | Avoid line charts for non-time-series distributions |
| **Correlation (2 Variables)** | **Scatter Plot** | Soft gray circles | Highlighted quadrant or key outlier accounts | Avoid if correlation is spurious ($R^2 < 0.2$) |

---

## 2. Forbidden Chart Patterns & Antipatterns

| Antipattern | Why it Fails | What to Use Instead |
|---|---|---|
| **3D Charts (Cylinders, Ribbons)** | Distorts geometry, creates false perspective, makes comparison impossible. | Flat 2D bar or column chart. |
| **Pie Charts with 4+ Slices** | Humans cannot accurately judge angles and slice areas. | Sorted horizontal bar chart. |
| **Dual Y-Axes with Different Scales** | Misleads the audience; lines intersect arbitrarily based on arbitrary scale choices. | Two stacked mini-charts sharing the same x-axis. |
| **Rainbow Palette Charts** | Each bar gets a different arbitrary color (red, green, purple, yellow) with zero semantic meaning. | Monochromatic palette with a single focal accent. |
| **Detached Legends** | Forces the eye to bounce back and forth like a tennis match (cognitive friction). | Direct data labels at the end of lines or inside bars. |

---

## 3. The 7-Step Chart Decluttering Checklist

Before any chart is placed on the storyboard tab, apply this checklist:

1. **Delete Chart Title if Redundant**: Use an Action Title in the cell above the chart or within the chart header.
2. **Remove Outer Border & Background**: Set chart area fill to `None` and border to `None`. The chart should breathe seamlessly on the sheet canvas.
3. **Eliminate Vertical Gridlines**: Vertical gridlines are almost always useless. Delete them.
4. **Lighten Horizontal Gridlines**: Set gridline stroke to `0.75pt` and color to soft slate `#E2E8F0` (never black or dark gray).
5. **Direct Data Labeling**:
   - For line charts: Label the final data point directly with value and series name (e.g., `"Enterprise: $8.4M"`). Remove the legend.
   - For bar charts: Label the top 3 bars directly. Mute the rest.
6. **Zero-Baseline Integrity**: Ensure bar/column chart axes start strictly at **0**.
7. **Clean Number Formatting on Axis**: Use `$0M`, `$2M`, `$4M` instead of `$0.00`, `$2,000,000.00`.

---

## 4. In-Chart Story Annotations

Annotations convert an exploratory chart into an explanatory story.

```
  Revenue ($M)
    10 │                                          ● $9.4M (Enterprise Launch)
     8 │                             ●────●───────┘
     6 │               ●─────────────┘
     4 │  ●────────────┘
     2 │  [Q1 '23]   [Q2 '23]      [Q3 '23]     [Q4 '23]
       └─────────────────────────────────────────────────────
```

### Best Practices for Annotations:
- **Pinpoint the Inflection**: Draw a subtle leader line or position a text box directly above the turning point.
- **Answer "Why"**: Don't just say *"Sales rose in Q4"*; say *"Sales rose +35% in Q4 following the V2 Product Tier launch."*
- **Keep it to 1–2 Callouts per Chart**: Too many annotations re-introduce cognitive clutter.
