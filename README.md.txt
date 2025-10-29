
AMAZON SALES DATA ANALYSIS AND DASHBOARD
========================================

PROJECT OVERVIEW
----------------
This project analyzes Amazon sales data using Microsoft Excel and Power BI to extract key insights about product performance, sales trends, and regional distribution. 
The main objective is to transform raw sales data into meaningful, visual insights that support data-driven decision-making.

OBJECTIVES
-----------
- Analyze total and category-wise sales performance.
- Identify top-performing products contributing to revenue.
- Study monthly and seasonal trends in sales.
- Evaluate regional sales distribution.
- Build an interactive Power BI dashboard with key KPIs.

DATASET INFORMATION
--------------------
File Used: Amazon_Sales_Data.xlsx

Column Descriptions:
- Order_ID: Unique order number
- Order_Date: Date of purchase
- Product_Category: Category of the product (Electronics, Fashion, etc.)
- Sub_Category: Subdivision of the main category
- Region: Sales region (North, South, East, West)
- City: Customer location
- Quantity: Number of units sold
- Unit_Price: Price per item
- Total_Sales: Total sale amount
- Profit: Profit earned per order
- Discount(%): Discount percentage applied
- Month / Year: Derived columns for time-based analysis

KEY PERFORMANCE INDICATORS (KPIs)
---------------------------------
- Total Sales: Total revenue generated
- Total Profit: Total profit earned across all orders
- Units Sold: Total number of items sold
- Average Unit Price: Mean price of products sold
- Profit Margin: Profit-to-sales ratio
- Sales Growth %: Month-over-month sales increase
- Sales by Category: Contribution of each product category to total sales
- Monthly Sales Trends: Variation of total sales by month

DAX MEASURES USED
-----------------
Total Sales = SUM(Sheet1[Total_Sales])
Total Profit = SUM(Sheet1[Profit])
Units Sold = SUM(Sheet1[Quantity])
Average Unit Price = AVERAGE(Sheet1[Unit_Price])
Profit Margin = DIVIDE(SUM(Sheet1[Profit]), [Total Sales])
Sales Growth % = 
VAR PrevMonth = CALCULATE([Total Sales], DATEADD(Sheet1[Order_Date], -1, MONTH))
RETURN DIVIDE([Total Sales] - PrevMonth, PrevMonth)

DASHBOARD VISUALS
-----------------
- Area Chart: Monthly Sales Trend
- Column Chart: Sales by Product Category
- Line Chart: Sales by Sub-Category
- Donut Chart: Sales by Region
- Bar Chart: Top 5 Performing Products
- Area Chart: Profit by Month
- KPI Cards: Total Sales, Profit, Units Sold, Average Unit Price
- Slicers: Region and Payment Mode filters

KEY INSIGHTS
-------------
1. Electronics category generated the highest sales.  
2. January and March had peak sales; February and July saw slight dips.  
3. North and West regions contributed the most revenue.  
4. Top 5 products accounted for a major portion of total sales.  
5. Stable pricing across months indicated consistent product demand.

RECOMMENDATIONS
----------------
- Increase marketing during low-sales months.  
- Expand high-demand categories like Electronics.  
- Improve regional performance in South and East zones.  
- Use predictive analytics for inventory forecasting.  
- Schedule automatic Power BI refreshes for real-time updates.

TOOLS USED
-----------
- Microsoft Excel – Data Cleaning and Preprocessing  
- Power BI – Dashboard Design and Data Visualization  
- DAX – Calculations for KPIs  
- GitHub – Version Control and Project Documentation  

CONCLUSION
-----------
This project demonstrates how to transform raw e-commerce data into interactive Power BI dashboards that help uncover trends, improve sales strategies, and drive better business outcomes.
