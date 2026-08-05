# Sales Analytics Dashboard — Excel Power Pivot

An interactive sales dashboard built on a Power Pivot star schema, covering
**1,064,624.75 EGP** of revenue across **299 orders**.

The interesting part of this project isn't the charts — it's the cleaning. The raw
data arrived with duplicates, missing totals, inconsistent capitalisation and a
malformed date, and each fix is documented in the workbook itself.

**Live charts:** <https://saifeleslamelgalaly.github.io/> — the five PivotCharts
redrawn from this workbook's own figures.

---

## Data model

A star schema in Power Pivot:

- `Fact_Sales` — transactional order rows, carrying product, customer, category
  and city attributes
- `Dim_Calendar` — date dimension, related to the fact table

## Cleaning log

Every issue below was found by auditing the raw data, and the fix is recorded in
the workbook:

**1. Duplicate rows.** Five rows were identical across every column — SAL-0006,
SAL-0013, SAL-0031, SAL-0056, SAL-0081. Removed, keeping only unique records.

**2. Inconsistent capitalisation.** The Category column had `furniture` instead of
`Furniture` on row 16. Capitalised each word for consistency — without this the
category split silently reports two categories where there is one.

**3. Null totals on otherwise valid rows.** Some rows had a null `TotalAmount`
despite valid Quantity, UnitPrice and Discount. Rather than dropping them, the
value was rebuilt in Power Query:

```
if [TotalAmount] = null
then [Quantity] * [UnitPrice] * (1 - [Discount])
else [TotalAmount]
```

The original column was then replaced by the calculated one.

**4. A date that broke the PivotTable.** SAL-0119 had a Date/Time format mismatch
that made it surface as `(blank)`. Removed from `Fact_Sales` in Power Query.

## What the dashboard shows

Five PivotCharts driven by four slicers (Year, Category, City, Discount):

| Chart | Covers |
|---|---|
| Revenue by month | 12 months — peak December at 131,961.50 |
| Revenue by year | 2022: 488,776.75 · 2023: 340,514 · 2024: 235,334 |
| Revenue by category | Furniture 531,126.50 · Technology 491,668.50 · Office Supplies 41,829.75 |
| Orders by city | 9 cities — Cairo leads with 133 of 299 orders |
| Top 5 products | Laptop Pro 15" 313,110 · Standing Desk 290,950 · Corner Desk 108,430 · Ergonomic Office Chair 105,480 · External SSD 1TB 63,030 |

Monthly, category and year each total independently to 1,064,624.75 EGP.

## Using it

Open `sales-analytics-dashboard.xlsx` in Excel with **Power Pivot enabled**
(File → Options → Add-ins → COM Add-ins → Microsoft Power Pivot for Excel). The
`Dashnoard` sheet holds the charts and slicers; `setup` holds the PivotTables they
are driven from.

The sales data is sample/training data, not real business data.

---

Built by Saif Elgalaly. More work: <https://saifeleslamelgalaly.github.io/>
