# Retail Sales Dashboard (Excel · Power Pivot · DAX)

![Dashboard](png/Retail Sales Dashboard.png)
![Detailed Analysis](png/Detailed Analysis Dashboard.png)

An interactive two-page Excel dashboard built on a Power Pivot data model of 5,000 retail transactions. The **Dashboard** page gives a one-screen summary, and the **Detailed Analysis** page lets you analyze gender, age group, product, store and city behaviour, with a Sales / Profit / Cost metric slicer.

| Headline figures ||
|---|---|
| Total Sales | ₹ 14.30 M |
| Total Cost | ₹ 10.48 M |
| Total Profit | ₹ 3.83 M |
| Profit Margin | 26.75 % |
| Transactions | 5,000 |
| Quantity Sold | 14,949 |
| Average Order Value | ₹ 2,860 |

---

## Pages

| Page | Purpose | Contents |
|---|---|---|
| **Dashboard** | One-screen performance overview | 7 KPI cards, 8 charts, 6 slicers |
| **Detailed Analysis** | Detailed analysis of gender, age group, product, store and city behaviour, with a Sales / Profit / Cost metric slicer |

**Dashboard charts:** Monthly Sales Trend, Sales by Region, Profit by Product Category, Customer Acquisition Trend, Sales by Product Categories, Sales by Store, Top 10 Products by Profit, Top 10 Products by Sales.

**Detailed Analysis chart:** Sales by Payment Method, Sales by Gender (by category), Sales by Age Group (by gender), Top 10 Products by *selected metric*, Sales by Store Name, Sales by City.

**Slicers:** Year, Gender, Month, Category, Region, Payment Method. The customer acquisition trend charts have its own month slicer. Filters set on the Dashboard also apply on the Detailed Analysis page.

---

## Key insights

*(Figures read from the unfiltered dashboard view.)*

- **East** is the largest region at ₹ 5.60 M, about 39% of total sales. North, South and West are close together at ₹2.88 - 2.92 M each.
- **Electronics and Fashion** each contribute 44% of sales. Groceries contributes 12%.
- **Profit by category:** Fashion ₹1.66 M, Electronics ₹1.63 M, Groceries ₹0.53 M.
- **Top product by sales** is Accessories (₹ 1.92 M). **Top product by profit** is Smartphone (₹575 K).
- **Payment methods** are evenly split, from ₹ 3.39 M (Bank Transfer) to ₹3.68 M (Cash).
- **Customers:** make customers account for about 56% of sales. The 55+ age group is the highest-selling, led by male customers at about ₹2.6 M.
- **Stores** are tightly grouped: New Michele leads at ₹2.92 M, and Peckmouth is lowest at ₹2.75 M.

---

## Data Model

Star schema: 'Transactions' (fact table) related to 'Products', 'Stores' and 'Customers' on their ID columns.

| Table | Columns |
|---|---|
| Transactions | TransactionID, Date, CustomerID, ProductID, StoreID, Quantity, Discount, PaymentMethod |
| Stores | StoreID, StoreName, City, Region |
| Products | ProductID, ProductName, Category, SubCategory, UnitPrice, CostPrice |
| Customers | CustomerID, FirstName, LastName, Gender, BirthDate, City, JoinDate |
| Metric_Selector | Metric (Sales, Profit, Cost), a disconnected helper table with np relationships |

---
 
## DAX
 
### Measures
 
```dax
Total Quantity := SUM ( Transactions[Quantity] )
 
Total Sales :=
SUMX (
    Transactions,
    Transactions[Quantity] * RELATED ( Products[UnitPrice] ) * ( 1 - Transactions[Discount] )
)
 
Total Cost :=
SUMX ( Transactions, Transactions[Quantity] * RELATED ( Products[CostPrice] ) )
 
Total Profit := [Total Sales] - [Total Cost]
 
Profit Margin := DIVIDE ( [Total Profit], [Total Sales], 0 )
 
Total Transactions := DISTINCTCOUNT ( Transactions[TransactionID] )
 
Active Customers := DISTINCTCOUNT ( Transactions[CustomerID] )
 
Average Order Value := DIVIDE ( [Total Sales], [Total Transactions], 0 )
 
Average Profit per Transaction := DIVIDE ( [Total Profit], [Total Transactions], 0 )
```
 
### Calculated columns
 
```dax
-- Customer age on the transaction date (not today's age)
AgeAtTransaction =
YEAR ( Transactions[Date] ) - YEAR ( RELATED ( Customers[BirthDate] ) )
    - IF (
        DATE (
            YEAR ( Transactions[Date] ),
            MONTH ( RELATED ( Customers[BirthDate] ) ),
            DAY ( RELATED ( Customers[BirthDate] ) )
        ) > Transactions[Date],
        1,
        0
    )
 
AgeGroup =
SWITCH (
    TRUE (),
    Transactions[AgeAtTransaction] < 18, "Under 18",
    Transactions[AgeAtTransaction] <= 24, "18-24",
    Transactions[AgeAtTransaction] <= 34, "25-34",
    Transactions[AgeAtTransaction] <= 44, "35-44",
    Transactions[AgeAtTransaction] <= 54, "45-54",
    "55+"
)
 
-- Removes the "MegaMart" prefix so chart labels show only the store name
StoreName Clean = TRIM ( SUBSTITUTE ( Stores[StoreName], "MegaMart", "" ) )
```
 
---
 
## Dynamic metric selector
 
The **Metric** slicer on the Detailed Analysis page switches one chart between **Sales, Profit and Cost**, and its title updates automatically.
 
1. Create a table `Metric_Selector` with one column `Metric` (Sales, Profit, Cost) and add it to the data model. Do not relate it to any other table.
2. Add two measures to `Transactions`:
 
```dax
Metric Selector :=
SWITCH (
    SELECTEDVALUE ( Metric_Selector[Metric], "Sales" ),
    "Sales",  [Total Sales],
    "Profit", [Total Profit],
    "Cost",   [Total Cost]
)
 
Selected Metric Title := SELECTEDVALUE ( Metric_Selector[Metric], "Sales" )
```
 
3. Build a PivotChart with `Metric Selector` in Values, and a second small PivotTable with `Selected Metric Title` in Values.
4. In a helper cell, build the title text, for example `=$A$4 & " by Product"`. Select the chart title, type `=` in the formula bar, click that cell and press Enter.
5. Connect the slicer (Report Connections) to both PivotTables.
 
The `"Sales"` default means the chart still works if the slicer is cleared or multi-selected.
 
---
 
## Design notes
 
- **Customer Acquisition Trend** uses `Customers[JoinDate]`, a different date field from `Transactions[Date]`. Slicers on transaction dates do not filter it, so it has its own year selector.
- **Fixed-grid layout.** The canvas is `A1:BH31` with column width 2.7 and row height 18 pt, so every cell is a 24 px square. Charts and slicer panels sit in 11 × 11 cell blocks with 1-cell gutters, which makes five blocks across. Objects are snapped to the grid and set to "Don't move or size with cells", so the layout stays consistent on every screen.
- **KPI cards** are shapes whose text is linked to a `KPI_Summary` PivotTable (`=` in the formula bar, then click the value cell).
- **Number formats** use `0.0,,"M"` and `0,"K"` so axes read ₹ M and ₹ K.
- Chart field buttons and legends are hidden to keep the page clean.
- Helper sheets (PivotTables, selector table, dynamic titles) are kept separate from the two visible pages.
 
---
 
## How it was built
 
1. Loaded the four data sheets and converted each to an Excel Table (`Ctrl + T`), then renamed them.
2. Added all tables to the **Data Model** and created the relationships.
3. Wrote the DAX measures and calculated columns in Power Pivot.
4. Created one PivotTable and PivotChart per visual from the data model. Applied Top 10 filters, hid field buttons and legends, and formatted the axes.
5. Built the KPI cards, linked them to a summary PivotTable, and added the slicers with Report Connections to every PivotTable.
6. Added the dynamic Sales / Profit / Cost selector and its dynamic title.
7. Laid everything out on the fixed grid, using VBA alignment macros to snap shapes and charts to exact cell ranges, then applied the colour theme and typography.
8. Added navigation buttons between the two pages and exported the PDF and PNG previews.
 
---
 
## Tools and skills demonstrated
 
Excel · Power Pivot data model · star-schema relationships · DAX measures and calculated columns · PivotTables and PivotCharts · slicers and Report Connections · dashboard layout and visual design · dynamic titles and metric switching · VBA · Macros
 
---
## Data
 
Source and licence: *add the dataset source or state that it is synthetic/sample data here.*
 
---
 
## Author
 
*Ashitosh Rokade · linkedin.com/in/ashitosh-rokade · ashitosh19rokade@gmail.com *
 
