-- Sales Performance Analysis
-- SQL dialect: SQLite
-- Import sales_data.csv into a table named sales_data before running.
-- The source dataset is fictional and contains 144 sample orders.

-- 1. Overall business KPIs
SELECT
    COUNT(DISTINCT Order_ID) AS total_orders,
    SUM(Units_Sold) AS units_sold,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS total_revenue,
    ROUND(SUM(Units_Sold * Unit_Cost), 2) AS total_cost,
    ROUND(SUM(Units_Sold * (Unit_Price - Unit_Cost)), 2) AS total_profit,
    ROUND(
        100.0 * SUM(Units_Sold * (Unit_Price - Unit_Cost))
        / NULLIF(SUM(Units_Sold * Unit_Price), 0), 2
    ) AS profit_margin_pct
FROM sales_data;

-- 2. Monthly revenue and profit trend
SELECT
    strftime('%Y-%m', Order_Date) AS sales_month,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS revenue,
    ROUND(SUM(Units_Sold * (Unit_Price - Unit_Cost)), 2) AS profit,
    SUM(Units_Sold) AS units_sold
FROM sales_data
GROUP BY strftime('%Y-%m', Order_Date)
ORDER BY sales_month;

-- 3. Regional performance
SELECT
    Region,
    COUNT(DISTINCT Order_ID) AS orders,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS revenue,
    ROUND(SUM(Units_Sold * (Unit_Price - Unit_Cost)), 2) AS profit
FROM sales_data
GROUP BY Region
ORDER BY revenue DESC;

-- 4. Category performance
SELECT
    Category,
    SUM(Units_Sold) AS units_sold,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS revenue,
    ROUND(SUM(Units_Sold * (Unit_Price - Unit_Cost)), 2) AS profit
FROM sales_data
GROUP BY Category
ORDER BY revenue DESC;

-- 5. Product performance
SELECT
    Product,
    SUM(Units_Sold) AS units_sold,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS revenue,
    ROUND(SUM(Units_Sold * (Unit_Price - Unit_Cost)), 2) AS profit
FROM sales_data
GROUP BY Product
ORDER BY revenue DESC;

-- 6. Sales channel contribution
SELECT
    Sales_Channel,
    COUNT(DISTINCT Order_ID) AS orders,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS revenue,
    ROUND(
        100.0 * SUM(Units_Sold * Unit_Price)
        / NULLIF((SELECT SUM(Units_Sold * Unit_Price) FROM sales_data), 0), 2
    ) AS revenue_share_pct
FROM sales_data
GROUP BY Sales_Channel
ORDER BY revenue DESC;

-- 7. Payment method mix
SELECT
    Payment_Mode,
    COUNT(*) AS transactions,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS revenue
FROM sales_data
GROUP BY Payment_Mode
ORDER BY revenue DESC;

-- 8. State-level performance
SELECT
    State,
    COUNT(DISTINCT Order_ID) AS orders,
    ROUND(SUM(Units_Sold * Unit_Price), 2) AS revenue,
    ROUND(SUM(Units_Sold * (Unit_Price - Unit_Cost)), 2) AS profit
FROM sales_data
GROUP BY State
ORDER BY revenue DESC;

-- 9. Data quality: duplicate order IDs (expected result: zero rows)
SELECT Order_ID, COUNT(*) AS occurrences
FROM sales_data
GROUP BY Order_ID
HAVING COUNT(*) > 1;

-- 10. Data quality: invalid unit economics (expected result: zero rows)
SELECT *
FROM sales_data
WHERE Units_Sold <= 0
   OR Unit_Price <= 0
   OR Unit_Cost <= 0
   OR Unit_Cost > Unit_Price;
