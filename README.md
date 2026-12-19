# 🛒 Global Superstore: Sales & Profit Analysis (Excel)

![Excel](https://img.shields.io/badge/Excel-PivotTables%20%26%20Slicers-217346?logo=microsoftexcel&logoColor=white)
![Formulas](https://img.shields.io/badge/Formulas-SUMIFS%20%7C%20GETPIVOTDATA-1F4E79)
![Focus](https://img.shields.io/badge/Focus-Sales%20%26%20Profit-E8590C)
![Dataset](https://img.shields.io/badge/Data-Kaggle%20Global%20Superstore-1E9E8F)

> **Sales grew 90% between 2011 and 2014, but the profit margin barely moved. Where is the money leaking?**

An end-to-end **Excel** analysis of **51,290 order lines** from a global retailer: data cleaning, pivot tables, formula-driven KPIs and an interactive dashboard, finishing with clear business recommendations. The biggest finding: **discounts above 20% lose about $815K**, and without them profit would be roughly **$2.28M instead of $1.47M**.

![Dashboard](Dashboard.png)

---

## 🎯 Business Questions

1. 📈 Is the business growing, and is it growing *profitably*?
2. 🪑 Which categories and sub-categories make or lose money?
3. 🌍 Which markets deserve more investment?
4. 🏷️ How much does discounting hurt profit?

## 📊 Headline Numbers

| Sales | Profit | Profit margin | Orders | Order lines | Customers | Countries |
|---|---|---|---|---|---|---|
| $12.64M | $1.47M | **11.6%** | 25,035 | 51,290 | 1,590 | 147 |

## 🔑 Key Findings

| # | Finding | Evidence |
|---|---|---|
| 1 | **Growth without efficiency.** Sales grew 90% but margin stayed flat. | Sales $2.26M → $4.30M (2011 → 2014); margin 11.0% → 11.7% |
| 2 | **Technology and Office Supplies carry the profit.** | Margins of 14.0% and 13.7% |
| 3 | **Furniture sells a lot but keeps little.** | $4.1M sales, only 6.9% margin; **Tables lose $64K** (−8.5% margin) |
| 4 | **Discounting is the biggest leak.** | 22% of order lines (11,328) have a discount above 20% and together lose about **$815K** |
| 5 | **Deep discounts destroy profit.** | Order lines with a discount above 40% run at a **−74% margin** |
| 6 | **The biggest market is not the most profitable.** | APAC leads on sales ($3.6M), but the Southeast Asia region earns a 2% margin and the EMEA market 5.5% |

## 💡 Recommendations

- ✂️ **Cap discounts at 20%.** Without the heavily discounted lines, total profit would be roughly **$2.28M instead of $1.47M**.
- 🪑 **Review Table pricing and costs**, since this sub-category loses money at any volume.
- 💻 **Push Technology and Office Supplies**, where each sale is worth more.
- 🔎 **Investigate low-margin regions** (Southeast Asia, EMEA) before spending more to grow sales there.

---

## 🧰 Tools and Workflow

| Stage | What I did |
|---|---|
| 1️⃣ Prepare | Converted text dates, built the Excel Table `tblSales`, added helper columns, logged every step |
| 2️⃣ Summarise | Pivot tables by year, category, market and discount band |
| 3️⃣ Calculate | A `Calc` sheet of `SUMIFS` / `COUNTIFS` formulas that respond to the dashboard dropdowns |
| 4️⃣ Present | One-page dashboard with Year, Month and Market dropdowns, KPI tiles, combo and donut charts |

## 📦 Dataset

| | |
|---|---|
| Source | [Global Super Store Dataset on Kaggle](https://www.kaggle.com/datasets/apoorvaappz/global-super-store-dataset) |
| Size | 51,290 order lines (25,035 unique orders), 24 original columns |
| Period | 1 January 2011 to 31 December 2014 |
| Coverage | 7 markets, 147 countries, 3 categories, 17 sub-categories |

> The raw CSV is not re-uploaded here. Please download it from the Kaggle link above.

## 🧹 Data Preparation

Every step is recorded in the **Cleaning Log** sheet of the workbook.

| Step | What I did | Result |
|---|---|---|
| 1 | Checked the original data | 51,290 rows, 24 columns |
| 2 | Converted `Order Date` and `Ship Date` from text (DD-MM-YYYY) to real dates with Text to Columns | Dates now work in pivot tables |
| 3 | Checked for duplicate rows | 0 duplicates |
| 4 | Removed `Postal Code` | 41,296 blanks (non-US countries) and not needed |
| 5 | Converted the data into an Excel Table, `tblSales` | Formulas and pivots update automatically |
| 6 | Added `Order Year`, `Month`, `MonthNo` and `Discount Band` | Easy grouping by time and discount level |
| 7 | Created a slim working copy, `Data_Dashboard`, with the 12 columns the dashboard needs | Faster formulas; the full `Data` sheet stays untouched |
| 8 | Added a `NewOrder` flag (1 for the first line of each order) | Counts 25,035 orders instead of 51,290 lines |

## 🧮 Key Formulas

```excel
Order Year:    =YEAR(tblSales[[#This Row],[Order Date]])
Discount Band: =IF([@Discount]=0,"0%",IF([@Discount]<=0.2,"0-20%",IF([@Discount]<=0.4,"20-40%","40%+")))
Month:         =TEXT(tblSales[[#This Row],[Order Date]],"mmm")
KPI (filtered by dropdowns):
               =SUMIFS(Data_Dashboard!$H:$H, Data_Dashboard!$B:$B, ">="&Calc!$B$1, Data_Dashboard!$B:$B, "<="&Calc!$B$2)
Month filter:  =IF(Dashboard!$I$4="All",1,MATCH(Dashboard!$I$4,{"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"},0))
```

The dropdowns on the `Dashboard` sheet feed a `Calc` sheet, so **every KPI and chart updates when the Year, Month or Market selection changes**.

## 💼 Skills Demonstrated

| Skill | Where it was used |
|---|---|
| Data cleaning | Date conversion, duplicate check, column removal, change log |
| Excel Tables and structured references | `tblSales` |
| PivotTables and PivotCharts | Year, category, market and discount band |
| Conditional aggregation | `SUMIFS`, `COUNTIFS`, `GETPIVOTDATA`, `IFERROR` |
| Interactivity | Data validation dropdowns that drive formulas |
| Dashboard design | KPI tiles, combo and donut charts, clear titles |
| Business storytelling | Findings tied to a number, then a recommendation |

## 💡 Recommendations

- **Cap discounts at 20%.** Without the heavily discounted lines, total profit would be roughly **$2.28M instead of $1.47M**.
- **Review Table pricing and costs**, since this sub-category loses money at any volume.
- **Push Technology and Office Supplies**, where each sale is worth more.
- **Investigate low-margin regions** (Southeast Asia, EMEA) before spending more to grow sales there.

## 🛠️ What's Inside the Workbook

| Sheet | Purpose |
|---|---|
| `Dashboard` | Interactive dashboard with Year, Month and Market dropdowns |
| `Pivot_Year`, `Pivot_Category`, `Pivot_Market`, `Pivot_Discount` | Pivot tables by year, category, market and discount band |
| `Calc` | Formulas that power the KPI tiles and charts |
| `Data` | Cleaned dataset (Excel Table `tblSales`) |
| `Data_Dashboard`, `Chart_Data` | Slim working copy and chart helper data |
| `Cleaning Log` | Record of every cleaning step |

**Excel skills used:** Tables, PivotTables and PivotCharts, SUMIFS / COUNTIFS, GETPIVOTDATA, data validation dropdowns, combo and donut charts, dashboard design.

## 📁 Repository Structure

```
excel-superstore-sales-analysis/
├── README.md
├── Dashboard.png
└── Global_Superstore_Analysis.xlsx
```

## ▶️ How to Use

1. Download `Global_Superstore_Analysis.xlsx`
2. Open the `Dashboard` sheet
3. Use the **Year**, **Month** and **Market** dropdowns at the top; every KPI and chart updates

## ⚠️ Limitations

- The findings show **patterns, not proven causes**. For example, heavy discounts and losses go together, but this data cannot show that discounts alone cause the losses.
- The profit figures are as recorded in the dataset; there is no information about how costs were allocated.
- Order-line counts are used for discount shares; one order can contain several lines.

## 👩‍💻 Author

**Imanathul Reyyan**: BSc Applied Data Analytics, University of Colombo
🔗 [LinkedIn](https://www.linkedin.com/in/imanathul-reyyan) · 🌐 [Portfolio](https://imanathulreyyan.github.io) · ✉️ imanareyyan@gmail.com

*Project 1 of 19 in my data analytics portfolio (Excel → SQL → Power BI → combined projects).*
