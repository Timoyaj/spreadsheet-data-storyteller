# Professional Data Cleaning Standards & Hygiene Guidelines

Before any analysis, formula construction, or data storytelling begins, tabular data must pass through rigorous data sanitization. Contaminated, unstandardized, or corrupted data produces erroneous calculations, broken spreadsheet formulas (`#VALUE!`, `#N/A`), and misleading narratives.

---

## 1. The 6 Dimensions of Data Quality (DAMA / ISO 8000)

| Dimension | Definition | Spreadsheet Failure Mode | Remediation Standard |
|---|---|---|---|
| **Completeness** | No critical fields are missing | Blank cells in categorical drivers or primary keys | Explicit null handling: impute median/zero or categorize as `"Unassigned"` with an audit flag. |
| **Uniqueness** | Zero duplicate records | Repeated CRM export rows or duplicate transaction IDs | Deduplicate based on primary business keys; log dropped row count in the audit ledger. |
| **Consistency** | Uniform representation across records | Mixed naming: `"US"`, `"USA"`, `"United States"`, `"u.s."` | Harmonize dimension dictionaries to canonical values. |
| **Validity** | Data conforms to domain rules & formats | Date strings: `"04/05/24"`, `"2024-05-04"`, serial `45416` | Standardize all dates to ISO 8601 (`YYYY-MM-DD`). |
| **Accuracy** | Data values reflect real-world truth | Negative transaction quantities, typos in currency values | Sanity validation bounds (e.g., $Q_1 - 1.5 \times \text{IQR}$); flag data entry anomalies. |
| **Integrity** | Referential alignment across tables | Orphan records where `Region_ID` has no matching master | Enforce validation tables or highlight unmatched keys before running `XLOOKUP`. |

---

## 2. Tabular Sanitization Protocol (Step-by-Step)

### Step 1: Header Cleaning & Normalization
- **Rule**: Headers must be syntactically clean, human-readable, and free of special characters.
- **Actions**:
  1. Strip leading and trailing whitespace.
  2. Remove line breaks (`\n`, `\r`) and tabs within header cells.
  3. Replace spaces with underscores or PascalCase: `"Customer  Name "` $\rightarrow$ `"Customer_Name"`.
  4. Strip disruptive punctuation characters: `#`, `$`, `%`, `@`, `(`, `)`, `/`, `\`.
  5. Ensure uniqueness: If headers repeat (e.g., two `"Revenue"` columns), suffix with `_1`, `_2` or prefix with parent group.

### Step 2: Ghost Cell & Trailing Row Elimination
- Spreadsheet exports frequently contain hundreds of invisible empty rows containing only formatting, spaces, or stray delimiters.
- **Action**: Slice the table strictly to the active data boundary where at least one meaningful primary business field contains data.

### Step 3: De-duplication & Business Key Validation
- Detect exact duplicate rows across all fields.
- Detect composite key duplicates (e.g., duplicate `[Transaction_ID, Line_Item_ID]`).
- Record exact duplicate indices, remove redundant instances, and log the count in the cleaning audit summary.

### Step 4: Robust Type Casting & Coercion
Spreadsheet formulas break when numeric or date values are stored as string text (common in CSV and CRM exports).

- **Currency & Numeric Cleaning**:
  - Remove currency symbols: `$`, `€`, `£`, `¥`.
  - Remove thousands grouping commas: `","`.
  - Convert accounting parentheses to negative signs: `"(1,250.00)"` $\rightarrow$ `-1250.0`.
  - Detect text strings like `"N/A"`, `"-"`, `"TBD"`, `"null"` and replace with `None` or explicit `0` (if mathematically valid).
- **Date Standardization**:
  - Detect and parse varied formats (`YYYY-MM-DD`, `MM/DD/YYYY`, `DD/MM/YYYY`, Excel serial integers like `45231`).
  - Coerce all dates into ISO 8601 standard: `YYYY-MM-DD`.
- **Categorical & Text Cleaning**:
  - Strip leading and trailing whitespace (`"  Enterprise "` $\rightarrow$ `"Enterprise"`).
  - Collapse internal multiple spaces (`"Cloud   Expansion"` $\rightarrow$ `"Cloud Expansion"`).
  - Standardize casing: Title Case for names/categories, UPPERCASE for country/currency codes.

### Step 5: Statistical Outlier & Anomaly Screening
- Calculate quartile fences for numeric measures:
  $$\text{IQR} = Q_3 - Q_1$$
  $$\text{Lower Bound} = Q_1 - 1.5 \times \text{IQR}, \quad \text{Upper Bound} = Q_3 + 1.5 \times \text{IQR}$$
- Differentiate between:
  1. **Valid High Performers**: Strategic enterprise deals (e.g., $10M deal in a $500K average pool). Retain in data, but annotate as an exceptional outlier in the story.
  2. **Data Entry Errors**: Typographical anomalies (e.g., quantity of `999999` or negative headcount). Quarantine or flag for user review.

---

## 3. The Professional Data Hygiene Audit Ledger

Never modify raw records silently. The skill must compile a **Data Quality Audit Log** documenting:
1. **Total Records Ingested** vs. **Final Clean Records Analyzed**.
2. **Duplicate Rows Detected & Removed**.
3. **Missing / Null Values Identified & Imputed**.
4. **Header Names Standardized**.
5. **Data Types Coerced (Dates, Numbers, Currencies)**.
6. **Anomalies / Extreme Outliers Flagged**.

This ledger is preserved directly inside the workbook under the `Data_Dictionary` tab or an `Audit_Log` section for full transparency and governance.
