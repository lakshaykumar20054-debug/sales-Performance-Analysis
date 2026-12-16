# Data Dictionary

Source file: sales_data.csv  
Record grain: one row per fictional sales order.  
Period: calendar year 2025.  
Currency: INR.

| Column | Meaning | Type / example |
|---|---|---|
| Order_Date | Date the order was recorded | ISO date, 2025-01-01 |
| Order_ID | Unique sample order identifier | Text, ORD-1001 |
| Region | Sales region | North / South / East / West |
| State | State associated with the order | Text, Delhi |
| Sales_Channel | Channel used for the order | Online / Distributor / Retail Store |
| Category | Product category | Electronics / Furniture / Office Supplies / Accessories |
| Product | Product name | Text, Wireless Mouse |
| Units_Sold | Number of units in the order | Positive integer |
| Unit_Price | Selling price per unit | INR |
| Unit_Cost | Cost per unit | INR |
| Payment_Mode | Payment method | UPI / Cash / Credit Card / Net Banking / Debit Card |

## Derived measures

| Measure | Definition |
|---|---|
| Revenue | Units_Sold × Unit_Price |
| Total Cost | Units_Sold × Unit_Cost |
| Profit | Revenue − Total Cost |
| Profit Margin | Profit ÷ Revenue |
| Average Order Value | Total Revenue ÷ Number of Orders |

All source records are fictional and intended only for portfolio demonstration.
