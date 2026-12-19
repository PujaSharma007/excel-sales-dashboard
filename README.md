# ShopEasy Sales Performance Dashboard 2025 (Excel)

An end-to-end sales analysis and interactive dashboard built in Microsoft Excel, answering the questions a Sales Head would ask about a full year of orders.

![Dashboard](dboard.png)

## The business problem

ShopEasy sells electronics, furniture and office supplies to businesses and consumers across India. The Sales Head wanted **one page** to understand how 2025 went and where to focus in 2026:

1. How much did we sell? (total sales, orders, average order value)
2. How did sales change month by month?
3. Which categories bring in the most revenue?
4. Which regions sell the most, and did they meet their targets?
5. Who are the top sales reps?
6. How do customers pay, and how many orders were returned?

## Dataset

- **Orders:** 320 orders from January to December 2025, with 13 columns (order date, region, city, segment, category, product, quantity, unit price, discount, payment mode, sales rep, status)
- **Targets:** monthly sales target for each region

The dataset is a realistic practice dataset created for learning purposes.

## Process

| Step | What I did | Excel skills |
|---|---|---|
| 1. Prepare the data | Converted the data into an Excel Table and added helper columns: Net Sales, Month, Month No, Order Size | Excel Tables, structured references, IF, IFS, TEXT, MONTH |
| 2. KPIs | Calculated the headline numbers | SUM, COUNTA, COUNTIF, cell references |
| 3. Analysis | Built one PivotTable per business question | PivotTables, sorting, Top 5 filter, % of Grand Total |
| 4. Visuals | Chose the right chart for each question | Line, bar/column and pie charts, PivotCharts |
| 5. Dashboard | Combined KPIs, charts and slicers on one page | Slicers, layout and formatting |
| 6. Insights | Wrote findings and a recommendation | Business interpretation |

### Key formulas

```
Net Sales   =IF(M2="Cancelled", 0, H2*I2*(1-J2))
Month       =TEXT(B2, "mmm")
Month No    =MONTH(B2)
Order Size  =IFS(N2>=50000, "Large", N2>=10000, "Medium", TRUE, "Small")
Total Sales =SUM(Sales[Net Sales])
Returned    =COUNTIF(Sales[Status], "Returned")
```

Net Sales counts cancelled orders as 0, because no money was received for them.

## Headline numbers

| KPI | Value |
|---|---|
| Total Net Sales | ₹58,58,275 |
| Total Orders | 320 |
| Average Order Value | ₹18,307 |
| Return Rate | 6.6% |

## Key insights

1. **Sales peaked in October (~₹6.7 lakh)** and dropped to their lowest in **December (~₹3.0 lakh)**.
2. **Electronics brings in about 55% of all sales**, more than Furniture and Office Supplies combined.
3. **South is the top region (~44% of sales)**; East is the smallest.
4. **West and East met their monthly targets on average**; South and North fell slightly short.
5. **UPI and Card are equally popular (33% each)**, and the return rate is low at about 7%.

**Recommendation:** stock more electronics before October, and investigate why sales drop sharply in December.

## Dashboard features

- KPI headline box (total sales, orders, average order value, return rate)
- Monthly sales trend (line chart)
- Net sales by category (bar chart)
- Orders by payment mode (pie chart with % labels)
- Top 5 sales reps (bar chart)
- Region and Category slicers to filter the monthly trend

**Note:** built in Excel for the web, where one slicer can control only one PivotTable. In desktop Excel, the slicers can be connected to every chart through Report Connections.

## Tools

Microsoft Excel (Excel for the web)

## Files

| File | Description |
|---|---|
| `Sales_Dashboard_Project.xlsx` | Data, KPIs, PivotTables and the dashboard |
| `dboard.png` | Screenshot of the final dashboard |
| `README.md` | This file |

## What I learned

- Turning a business question into the right PivotTable and chart
- Cleaning and preparing data with helper columns before analysis
- Presenting numbers so a manager can understand them in 30 seconds
- Writing insights that explain what the numbers mean, not just what they are

## Author

Puja Sharma
