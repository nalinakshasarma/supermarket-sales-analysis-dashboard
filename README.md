# Supermarket Sales Analysis & Dashboard (Excel)

## Author
**Nalinaksha Sarma**

Data Analyst | Excel | SQL | Python | Power BI

## 1. Project Overview

This project focuses on analyzing grocery sales data to understand product category performance, outlet-level sales contribution, and the relationship between product visibility and sales. An interactive Excel dashboard was developed to help retail managers and business decision-makers monitor key sales metrics, compare product and outlet performance, and identify areas that require business attention.

## 2. Dataset Overview

The project uses the **BlinkIT Grocery Data** dataset.

| Description | Details |
|---|---|
| Total Records | 8,523 |
| Total Columns | 12 |
| Outlet Establishment Year | 2011–2022 |
| Transaction Date | Not available |
| Product Categories | 16 |
| Unique Outlets | 10 |

**Dataset Columns:**

- Item Fat Content
- Item Identifier
- Item Type
- Outlet Establishment Year
- Outlet Identifier
- Outlet Location Type
- Outlet Size
- Outlet Type
- Item Visibility
- Item Weight
- Sales
- Rating

**Analysis Scope:**

The workbook is organized into different analysis sections covering:

1. **Overall Sales Performance:** Total records, total sales, average sales, and average item visibility.
2. **Product Category Analysis:** Category-wise sales contribution, top and lowest-performing categories, and sales comparison across outlet types.
3. **Outlet Performance Analysis:** Low Fat versus Regular product sales across outlets, product visibility versus sales, and category sales contribution across outlet types.
4. **Statistical Analysis:** Average, median, minimum, maximum, standard deviation, variance, and IQR-based outlier detection.
5. **Average Sales Comparison:** Average sales across product categories, outlet types, and outlet location tiers.

## 3. Tools Used

- **Microsoft Excel 2019**
- PivotTables and PivotCharts
- Excel Slicers
- Excel formulas and statistical functions
- Data cleaning and standardization
- Interactive dashboard design and visualization

## 4. Business Objectives

The main objectives of this project were:

- Evaluate overall sales performance using key performance indicators.
- Identify the highest- and lowest-performing product categories.
- Analyze the sales contribution of leading categories compared with the remaining categories.
- Compare sales performance across different outlet types and locations.
- Understand the sales contribution of Low Fat and Regular products.
- Examine whether product visibility has a relationship with sales.
- Perform statistical analysis to understand sales distribution and identify potential outliers.
- Present the findings through an interactive dashboard for easier business interpretation.

## 5. Data Preparation

The original dataset was reviewed and a separate **Data Cleaned** worksheet was created.

**Data quality checks and cleaning steps:**

- **Missing Values:** Checked all columns. The Item Weight column contains 1,463 missing values, which were retained rather than filled with assumed values.
- **Duplicate Records:** Checked for duplicate rows; no exact duplicate records were identified.
- **Data Standardization:** Standardized inconsistent Item Fat Content labels:
  - `LF` and `low fat` → `Low Fat`
  - `reg` → `Regular`
- **Data Types:** Checked the data types of numerical and categorical fields to support accurate analysis.
- **Data Consistency:** Retained the original product, outlet, sales, visibility, and rating information.

**Calculated Fields:**

No additional row-level calculated columns, such as Profit Margin, Net Sales, or Month-Year, were created. The analysis primarily uses the existing dataset fields and PivotTables.

## 6. KPI Definitions

The dashboard includes four key performance indicators to summarize overall sales performance.

| KPI | Result | Formula / Calculation |
|---|---:|---|
| Total Records | 8,523 | `COUNTA(Item Identifier)` |
| Total Sales | ₹12,01,681.49 | `SUM(Sales)` |
| Average Sales | ₹140.99 | `AVERAGE(Sales)` |
| Average Item Visibility | 6.61% ~7% | `AVERAGE(Item Visibility)` |

## 7. Dashboard Preview

![Supermarket Sales Analysis Dashboard](screenshots/Supermarket%20Dashboard.png)

## 8. Dashboard Features

The dashboard provides a consolidated view of sales performance through KPI cards, charts, and interactive filters.

**Key features include:**

- **KPI Cards:** Display total records, total sales, average sales, and average item visibility.
- **Sales by Outlet Type:** Compares the total sales contribution of different outlet types.
- **Sales by Product Category:** Highlights the sales performance of individual product categories.
- **Top 4 Categories vs Remaining Categories:** Shows the contribution of the four leading categories compared with all other categories.
- **Low Fat vs Regular Sales:** Compares the sales of both product fat-content groups across outlets.
- **Product Visibility vs Sales:** Examines the relationship between product visibility and sales.
- **Category Sales Across Outlet Types:** Compares product category performance across different outlet formats.
- **Interactive Slicers:** Allow users to filter the dashboard using selected outlet and product attributes.

## 9. How to Use the Dashboard

The dashboard contains five interactive slicers:

| Slicer | Purpose |
|---|---|
| Item Fat Content | Filter results by Low Fat or Regular products. |
| Outlet Establishment Year | Analyze outlets based on their establishment year. |
| Outlet Location Type | Compare performance across Tier 1, Tier 2, and Tier 3 locations. |
| Outlet Size | Filter results by Small, Medium, or High outlet size. |
| Outlet Type | Analyze individual outlet formats, such as Supermarket Type1, Supermarket Type2, Supermarket Type3, and Grocery Store. |

**Instructions:**

1. Open the Excel workbook and navigate to the **Dashboard** worksheet.
2. Select the required values from the slicers.
3. The connected PivotTables and charts update to reflect the selected filters.
4. Use the slicer clear-filter option to return to the overall dashboard view.

## 10. Key Business Insights

1. **Leading Product Categories:** Fruits and Vegetables generated the highest sales of approximately ₹1,78,124, followed by Snack Foods at approximately ₹1,75,434. Together, the top four categories contributed **50.60% of total sales**.

2. **Outlet Performance:** Supermarket Type1 generated approximately ₹7,87,550 in sales, contributing **65.54% of total revenue**, making it the leading outlet type.

3. **Product Fat Content:** Low Fat products generated approximately ₹7,76,320 in sales, compared with ₹4,25,362 from Regular products.

4. **Lowest-Performing Categories:** Seafood recorded the lowest sales at approximately ₹9,078, followed by Breakfast at approximately ₹15,597.

5. **Product Visibility:** The analysis showed no clear linear relationship between product visibility and sales.

6. **Sales Distribution:** Average sales were approximately ₹140.99, while median sales were ₹143.01. Sales ranged from ₹31.29 to ₹266.89. The IQR method did not identify any potential outliers.

## 11. Business Recommendations

1. **Prioritize High-Performing Categories:** Maintain sufficient inventory and provide promotional support for leading categories such as Fruits and Vegetables and Snack Foods, which together contribute over half of total sales.

2. **Review Low-Performing Categories:** Investigate customer demand, pricing, product placement, and promotional strategies for categories such as Seafood and Breakfast to identify opportunities for improvement.

3. **Study Successful Outlet Practices:** Examine the operational and merchandising practices of Supermarket Type1 outlets and explore whether suitable practices can be applied to other outlet formats.

4. **Evaluate Product Visibility Strategies:** Since no clear relationship between visibility and sales was observed, test product placement and visibility improvements rather than assuming that higher visibility will automatically increase sales.

## 12. Conclusion

This project transformed raw grocery sales data into an interactive Excel dashboard supported by structured data preparation, PivotTables, statistical analysis, and visualizations.

The analysis identified the leading product categories, highlighted the sales dominance of Supermarket Type1 outlets, and compared the performance of Low Fat and Regular products. It also provided insights into sales distribution and product visibility.

The final dashboard offers a consolidated and interactive way to explore sales performance and supports data-driven retail business decisions.

## 13. Limitations

- **No Transaction Date:** The dataset does not contain transaction dates. Therefore, monthly, quarterly, yearly sales trends, and seasonal patterns cannot be analyzed.
- **No Profit or Cost Information:** Profit, profit margin, and cost-based performance cannot be calculated.
- **No Return Information:** Return rate, cancellation rate, and revenue loss from returns cannot be evaluated.
- **No Order or Quantity Information:** The dataset does not contain order IDs or quantity sold, so total orders and units sold cannot be calculated.
- **Missing Item Weight Values:** 1,463 records have missing Item Weight values. These were retained without imputation.
- **Limited Customer Information:** Customer-level purchasing behavior and customer segmentation are outside the scope of this dataset.

---

## Project Files

- [Supermarket Sales Analysis Dashboard.xlsx](dashboard/Supermarket%20Sales%20Analysis%20Dashboard.xlsx) – Complete Excel workbook containing the original dataset, cleaned data, analysis worksheets, PivotTables, charts, and final dashboard.
- [Supermarket Dashboard.png](screenshots/Supermarket%20Dashboard.png) – Final dashboard screenshot.

