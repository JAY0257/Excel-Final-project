# Sheet-by-Sheet Guide – `final.xlsx`

## Data dictionary (Raw Data)

| Column | Type | Description |
|---|---|---|
| Transaction_ID | Text | Unique transaction code (TRX0001–TRX0250) |
| Date | Date | Transaction date (11 Apr 2024 – 11 Apr 2025) |
| Customer_ID | Text | Customer code (CUST001–CUST050) |
| Customer_Name | Text | Customer full name |
| Product_ID | Text | Product code (P001–P010) |
| Product_Name | Text | Laptop, Smartphone, Headphones, Coffee Maker, Blender, Office Chair, Desk, Bookshelf, Monitor, Keyboard |
| Category | Text | Electronics, Furniture or Appliances |
| Quantity | Integer | Units purchased (1–5) |
| Unit_Price | Number | Price per unit |
| Payment_Method | Text | Cash, Credit Card, Debit Card, PayPal |
| Region | Text | Central, East, North, South, West |
| Customer_Segment | Text | Basic, Standard, Premium |
| Customer_Since | Date | Date the customer joined |
| Total_Amount | Number | `Quantity × Unit_Price` (stored as a value) |

Raw Data also has `=SUM(I2:I251)` in cell I253 (sum of unit prices, 74,167.50).

---

## 1. Raw Data
The untouched source table that every other sheet is built from. 250 rows, 14 columns, no missing values or duplicate IDs.

## 2. Date & Time Functions
Copy of the data plus four formula columns:

| Column | Formula | Result |
|---|---|---|
| O – `TODAY()` | `=TODAY()` | Current date |
| P – `NOW()` | `=NOW()` | Current date and time |
| Q – `DATEDIF()` | `=DATEDIF(M2,TODAY(),"Y")` | Customer tenure in whole years |
| R – `EOMONTH()` | `=EOMONTH(M2,0)` | Last day of the month the customer joined |

## 3. FILTER Function & Conditional Formatting
Copy of the data with **icon-set conditional formatting** applied to `Total_Amount` (N2:N251, plus an overlapping rule on N2:N85) to flag high/medium/low transactions at a glance. Use it to practise filtering with `FILTER()`.

## 4. WHAT-IF Analysis – Scenario Summary
Output of Excel's **Scenario Manager** (Data → What-If Analysis → Scenario Manager).

| Scenario | Changing cell `$A$1` |
|---|---|
| Low Unit Price | 200 |
| Medium Unit Price | 350 |
| High Unit Price | 500 |

Result cell: `$E$253`. All scenarios currently return 74,167.50 – see Known issues in `README.md`.

## 5. Linear Regression
Excel Data Analysis ToolPak output (250 observations) with `Unit_Price` as the predictor of `Quantity`.

| Statistic | Value |
|---|---|
| Multiple R | 0.0634 |
| R² | 0.0040 |
| Adjusted R² | ≈ 0 |
| Standard error | 1.337 |
| F / Significance F | 1.001 / 0.318 |
| Intercept | 2.9205 |
| Unit_Price coefficient | 0.000308 (p = 0.318) |

**Interpretation:** the relationship is not statistically significant; unit price explains well under 1% of the variation in quantity.

## 6. Data Analysis & Storytelling
KPI table with icon-set conditional formatting.

| KPI | Formula pattern |
|---|---|
| Total Revenue | `SUM` of Total_Amount |
| Total Transactions | `COUNTA` of Transaction_ID |
| Total Quantity Sold | `SUM` of Quantity |
| Average Order Value | `AVERAGE` of Total_Amount |
| Unique Customers | `COUNTA(UNIQUE(Customer_ID))` |
| Highest / Lowest Transaction | `MAX` / `MIN` of Total_Amount |

Expected values: 229,192.47 · 250 · 753 · 916.77 · 50 · 4,499.95 · 59.99.
⚠ Formulas point to an external workbook – see Known issues.

## 7. Dashboard
Three pivot tables and three charts.

| Pivot | Rows × Columns | Value | Chart |
|---|---|---|---|
| PivotTable 1 (A1) | Quantity (1–5) × Region | Sum of Unit_Price | Bar chart |
| PivotTable 2 (A19) | Product × Category | Sum of Quantity | Line chart |
| PivotTable 3 (A36) | Payment method × Customer segment | Sum of Unit_Price | Pie chart |

Highlights from the quantity pivot: Electronics 395 units, Furniture 232, Appliances 126 (753 total). Best seller by units is Bookshelf (102), then Smartphone (96) and Keyboard (89).

## 8. Slicers and Timelines
The data formatted as an Excel Table (`Table1`, A8:N258) with three slicers – **Product_Name**, **Quantity** and **Unit_Price** – for interactive filtering. Rows 1–7 are reserved for the slicer panels.

## 9. Most Frequently Purchased Product
- Column B: `=COUNTIF(A:A,A2)` – how often each product name appears.
- Column E: `=COUNTIFS(D:D,D2)` – how often each customer appears.
- `H6`: `=INDEX(A2:A10,MATCH(MAX(B2:B10),B2:B10,0))` – most frequent product (in the first 9 rows tested: **Blender**).
- `H9`: `=UNIQUE(FILTER(A2:A10,COUNTIF(A2:A10,A2:A10)>1))` – products that repeat.
- Top-10 conditional formatting highlights the most frequent items.

Note: the lookup ranges cover only rows 2–10, not the full 250 rows. Across the full dataset the most frequent product is **Bookshelf** (35 transactions), followed by Keyboard (34) and Smartphone (31).

## 10. Matching Date in a New Column
Compares each transaction `Date` with the `Customer_Since` column to find transactions that fall on a customer's join date.
- Rows 2–6: `=FILTER(A2:A100,COUNTIF(B2:B100,A2:A100)>0,"No Match")` (dynamic array)
- Rows 7–11: `=IF(COUNTIF(B:B,A7)>0,A7,"")`

The two approaches are mixed and cover only part of the data; use one consistent formula down the whole column.

## 11. TEXT Functions
Creates customer initials from the full name:
`=UPPER(LEFT(A2,1)&MID(A2,FIND(" ",A2)+1,1))` → "Paul Baker" becomes **PB**.

---

## Tips for extending the workbook
- Replace the external `[1]raw data` references with `'Raw Data'!` ranges.
- Base revenue pivots on `Total_Amount` instead of `Unit_Price`.
- Point the scenario's changing cell at a real input (e.g. a price assumption cell) and the result cell at revenue so scenarios actually change the output.
- Convert Raw Data to an Excel Table so formulas and pivots expand automatically.
