# Google Sheets & Apps Script Recipes for Data Storytelling

A comprehensive guide for building high-impact data stories, dynamic dashboards, and automated charts natively in **Google Sheets**.

---

## 1. Google Sheets Dynamic `QUERY` Engine

The `QUERY` function allows you to execute SQL-like queries directly inside a single Google Sheets cell.

### A. Executive Dimension Aggregation & Sorting
Aggregates sales volume and margin by Region, filtering out blanks, and sorting by revenue descending:
```excel
=QUERY(
    Raw_Data!A1:G,
    "SELECT B, SUM(D), AVG(E), SUM(F)
     WHERE A IS NOT NULL
     GROUP BY B
     ORDER BY SUM(D) DESC
     LABEL B 'Region', SUM(D) 'Total Revenue', AVG(E) 'Avg Margin', SUM(F) 'Net Profit'",
    1
)
```

### B. Top 5 Pareto Driver Table
```excel
=QUERY(
    Raw_Data!A1:E,
    "SELECT B, SUM(E)
     WHERE E > 0
     GROUP BY B
     ORDER BY SUM(E) DESC
     LIMIT 5
     LABEL B 'Key Driver', SUM(E) 'Incremental Lift'",
    1
)
```

---

## 2. Native In-Cell Sparklines with `=SPARKLINE()`

Google Sheets provides the most powerful in-cell micro-charting engine in the spreadsheet world. Use this to embed trendlines directly within KPI scorecards.

### A. Minimalist Executive Line Sparkline
Clean slate trendline with emerald maximum peak and crimson minimum trough:
```excel
=SPARKLINE(
    Analysis_Engine!C5:N5,
    {
        "charttype", "line";
        "linewidth", 2;
        "color", "#2563EB";
        "spotcolor", "#64748B";
        "maxspotcolor", "#16A34A";
        "minspotcolor", "#DC2626"
    }
)
```

### B. In-Cell Performance Bar (Target Completion Ratio)
Renders a horizontal progress bar inside a cell:
```excel
=SPARKLINE(
    B5,
    {
        "charttype", "bar";
        "max", 1;
        "color1", IF(B5 >= 1, "#16A34A", "#2563EB")
    }
)
```

### C. Win/Loss Column Sparkline
Renders positive gains as blue columns and losses as red columns:
```excel
=SPARKLINE(
    Analysis_Engine!C12:N12,
    {
        "charttype", "column";
        "color", "#2563EB";
        "negcolor", "#DC2626"
    }
)
```

---

## 3. Dynamic Narrative String Formulas

Google Sheets uses `&` or `CONCATENATE` paired with `TEXT` to generate automated business commentary:

```excel
="Key Takeaway: " &
INDEX(SORT(Summary!A2:B10, 2, FALSE), 1, 1) &
" generated the largest contribution at " &
TEXT(MAX(Summary!B2:B10), "$#,##0") &
" (" & TEXT(MAX(Summary!B2:B10)/SUM(Summary!B2:B10), "0.0%") & " of portfolio), growing " &
TEXT(VLOOKUP(INDEX(SORT(Summary!A2:B10, 2, FALSE), 1, 1), Summary!A2:C10, 3, FALSE), "+0.0%;-0.0%") & " vs prior quarter."
```

---

## 4. Automated Dashboard Setup via Google Apps Script

To deploy a styled executive storyboard into any Google Sheet with 1 click:
1. Open Google Sheet > **Extensions** > **Apps Script**.
2. Paste the snippet below and click **Run `buildExecutiveStory()`**.

```javascript
/**
 * Automated Executive Storyboard Builder for Google Sheets
 */
function buildExecutiveStory() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Create or get Executive_Summary sheet
  let storySheet = ss.getSheetByName("Executive_Summary");
  if (!storySheet) {
    storySheet = ss.insertSheet("Executive_Summary", 0);
  }
  storySheet.clear();
  storySheet.setGridlines(false); // Declutter: remove harsh gridlines
  
  // 2. Set Canvas Background & Row Heights
  storySheet.setRowHeight(1, 15);
  storySheet.setRowHeight(2, 35); // Title
  storySheet.setRowHeight(3, 20); // Subtitle
  storySheet.setRowHeight(5, 55); // Narrative box
  
  // 3. Set Dashboard Banner
  const titleCell = storySheet.getRange("B2");
  titleCell.setValue("Enterprise Tier Drove 74% of Q3 Growth, Offsetting SMB Churn");
  titleCell.setFontSize(16).setFontWeight("bold").setFontColor("#0F172A").setFontFamily("Inter");
  
  const subCell = storySheet.getRange("B3");
  subCell.setValue("Q3 FY2024 Performance Review • Benchmark: FY24 Operating Plan • Data Freshness: Real-time");
  subCell.setFontSize(10).setFontColor("#64748B").setFontFamily("Inter");
  
  // 4. Executive Narrative Box (SCQA)
  const scqaRange = storySheet.getRange("B5:J5");
  scqaRange.merge();
  scqaRange.setValue(
    "• Situation: Q3 Bookings hit $14.2M (+6.2% vs Plan).\n" +
    "• Complication: Mid-Market churn rose to 4.8% due to delayed API feature releases.\n" +
    "• Decision: Reallocate 3 Senior TAMs to Mid-Market accounts renewing in the next 60 days."
  );
  scqaRange.setBackground("#EFF6FF")
           .setFontColor("#1E293B")
           .setFontSize(10)
           .setWrap(true)
           .setBorder(true, true, true, true, false, false, "#BFDBFE", SpreadsheetApp.BorderStyle.SOLID);

  // 5. Build KPI Scorecard (e.g. Card 1 at B7:D9)
  function createKpiCard(colStart, title, valFormula, deltaFormula, sparkFormula) {
    const cardRange = storySheet.getRange(7, colStart, 3, 2);
    cardRange.setBackground("#FFFFFF")
             .setBorder(true, true, true, true, false, false, "#CBD5E1", SpreadsheetApp.BorderStyle.SOLID);
             
    // Title
    storySheet.getRange(7, colStart).setValue(title)
              .setFontSize(9).setFontWeight("bold").setFontColor("#64748B").setFontFamily("Inter");
              
    // Value
    storySheet.getRange(8, colStart).setFormula(valFormula)
              .setFontSize(20).setFontWeight("bold").setFontColor("#0F172A").setFontFamily("Inter");
              
    // Delta
    storySheet.getRange(9, colStart).setFormula(deltaFormula)
              .setFontSize(10).setFontWeight("bold").setFontColor("#16A34A").setFontFamily("Inter");
              
    // Sparkline
    storySheet.getRange(9, colStart + 1).setFormula(sparkFormula);
  }

  // Example KPI Cards
  createKpiCard(2, "TOTAL ARR", "=Analysis_Engine!B2", "=Analysis_Engine!C2", "=SPARKLINE(Analysis_Engine!D2:I2)");
  createKpiCard(5, "NET RETENTION (NDR)", "=Analysis_Engine!B3", "=Analysis_Engine!C3", "=SPARKLINE(Analysis_Engine!D3:I3)");
  createKpiCard(8, "GROSS MARGIN", "=Analysis_Engine!B4", "=Analysis_Engine!C4", "=SPARKLINE(Analysis_Engine!D4:I4)");

  SpreadsheetApp.flush();
}
```
