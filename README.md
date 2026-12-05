<p align="center">
  <img src="images/banner.svg" alt="banner" width="100%" />
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Excel-0b1030?style=for-the-badge&logo=microsoftexcel&logoColor=00f0ff" />
  <img src="https://img.shields.io/badge/Power_Query-0b1030?style=for-the-badge&logo=powerbi&logoColor=7b61ff" />
  <img src="https://img.shields.io/badge/Power_Pivot-0b1030?style=for-the-badge&logo=microsoftexcel&logoColor=ff2bd6" />
</p>

# Excel for Data Analysis: From Formulas to Power Query

Five progressive Excel projects that build up the core data-analyst toolkit: formatting and formulas, conditional business logic, PivotTables and what-if analysis, Power Pivot data models with DAX, and data cleaning with Power Query.

> Modules 1–5 of the **AI Native Data Analytics** course at [OSTAD](https://ostad.app/en) (Batch 21).

| # | Project | Key skills |
|---|---------|------------|
| 1 | [Student Performance Report](01-excel-basics-student-report) | Absolute references, Flash Fill, conditional formatting, sorting, filtering, freeze panes, print setup |
| 2 | [Sales Formulas for Business](02-business-formulas) | `IF`/`AND`/`OR`, `FILTER`, `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `INDEX`+`MATCH`, `TEXTJOIN` |
| 3 | [PivotTables and What-If Analysis](03-pivot-tables-what-if) | PivotTables, date grouping, slicers, Goal Seek, Scenario Manager |
| 4 | [Power Pivot Data Model and DAX](04-power-pivot-dax) | Relationships, DAX measures, distinct counts, PivotCharts |
| 5 | [Data Cleaning with Power Query](05-power-query-cleaning) | Trim and case cleaning, custom and conditional columns, merge (left join), append |

---

## 1. Student Performance Report
**File:** [`module-1-excel-practice.xlsx`](01-excel-basics-student-report/module-1-excel-practice.xlsx)

A formatted report for 9 students across three subjects:

- **Bonus marks** use an absolute reference to a single bonus cell (`=C2+$H$2`), so changing that one cell updates every student.
- **Student codes** (e.g. `RAH01`, `KAR02`) were generated with Flash Fill from two typed examples.
- **Conditional formatting** colours marks green (above 80), yellow (50–79) or red (below 50) and highlights attendance above 90%.
- Sorting, filtering, freeze panes, a custom header and footer, and a print area fitted to one page.

## 2. Sales Formulas for Business
**File:** [`module-2-business-formula-practice.xlsx`](02-business-formulas/module-2-business-formula-practice.xlsx)

A 16-order sales sheet with formulas that classify, summarise and look up data automatically:

```excel
Performance  =IF(AND(E2>=5,G2>=3000),"Excellent",IF(OR(E2>=5,G2>=3000),"Good","Average"))
Sales Info   =TEXTJOIN(" - ",TRUE,B2,D2,C2)          → "Rabbi - Laptop - East"
High-value   =FILTER('Sales Data'!A2:J17,'Sales Data'!G2:G17>2000,"No records")   (spills into its own sheet)
Price lookup =INDEX('Product Price List'!B2:B4,MATCH(M11,'Product Price List'!A2:A4,0))
```

| Summary metric | Function | Result |
|----------------|----------|-------:|
| Total laptop sales | `SUMIF` | 20,900 |
| Orders from the North region | `COUNTIF` | 3 |
| Mobile sales in the South region | `SUMIFS` | 12,300 |
| East-region orders above 1,000 | `COUNTIFS` | 3 |
| Average tablet sale | `AVERAGEIF` | 7,735 |
| Average North sale where quantity > 2 | `AVERAGEIFS` | 3,633 |

## 3. PivotTables and What-If Analysis
**File:** [`module-3-pivot-analysis.xlsx`](03-pivot-tables-what-if/module-3-pivot-analysis.xlsx)

- A **PivotTable** with Region in rows, Product in columns and Total Sales as values, in tabular layout with subtotals, refreshed after 5 new records were added
- **Date grouping** by year and month, sorting by sales, and **slicers** for Region and Product
- **Goal Seek:** finds the quantity needed to reach a sales target of 5,000 at a unit price of 1,000 (answer: **5 units**)
- **Scenario Manager:** Low, Medium and High scenarios that change both quantity and unit price, with an automatic Scenario Summary report:

| Scenario | Quantity | Unit Price | Total Sales |
|----------|---------:|-----------:|------------:|
| Low | 5 | 30,000 | 150,000 |
| Medium | 10 | 40,000 | 400,000 |
| High | 15 | 50,000 | 750,000 |

## 4. Power Pivot Data Model and DAX
**File:** [`module-4-power-pivot-dax.xlsx`](04-power-pivot-dax/module-4-power-pivot-dax.xlsx)

Three Excel Tables (**Customers**, **Products** and **Sales**) are loaded into the Excel Data Model and linked by `Customer ID` and `Product ID`. PivotTables then combine fields from different tables without a single `VLOOKUP`.

DAX measures: **Total Quantity**, **Average Quantity**, **Order Count**, **Distinct Order Count** and **Total Sales** (`Quantity` × the related product's `Unit Price`).
Results: 21 orders, 111 units and **156,100** in total sales. A PivotChart dashboard has a Region slicer.

> Requires Excel for Windows with Power Pivot.

## 5. Data Cleaning with Power Query
**File:** [`module-5-power-query-cleaning.xlsx`](05-power-query-cleaning/module-5-power-query-cleaning.xlsx)

A repeatable cleaning pipeline built in Power Query (M):

```powerquery
#"Trimmed Text"     = Table.TransformColumns(..., {{"Customer Name", Text.Trim}, ...}),
#"Uppercased Text"  = Table.TransformColumns(..., {{"Customer Name", Text.Upper}, ...}),
#"Added Custom"     = Table.AddColumn(..., "Total Sales", each [Quantity]*[Unit Price]),
#"Inserted Year"    = Table.AddColumn(..., "Year", each Date.Year([Order Date])),
#"Sales Category"   = Table.AddColumn(..., "Sales Catagory",
                        each if [Total Sales] >= 50000 then "High" else "Low"),
#"Filtered Rows"    = Table.SelectRows(..., each [Region] = "North" or [Region] = "West"),
Merge               = Table.NestedJoin(#"Sales Data", {"Customer ID"},
                        #"Customer Details", {"Customer ID"}, ..., JoinKind.LeftOuter)
```

The steps trim and standardise text, derive Total Sales, Year, Month Name and Sales Category, filter to two regions, **merge** in each customer's city with a left outer join, and **append** the tables. The result is loaded to a *Cleaned Data* sheet. Because the steps are recorded, refreshing re-runs the whole pipeline on new data.

---

## How to use

Download any workbook and open it in **Microsoft Excel 365 or 2021 for Windows**. Projects 4 and 5 use Power Pivot and Power Query, and project 2 uses dynamic-array functions (`FILTER`, `TEXTJOIN`).

## Tools

Microsoft Excel · Power Query (M) · Power Pivot · DAX · PivotTables · What-If Analysis

---
**Author:** Md. Ridwanul Kabir Mahi, BBA (MIS), BRAC University
