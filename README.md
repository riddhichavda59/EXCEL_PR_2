📊 Financial Data Analysis Workbook (PR. 2 Analyzer)
📌 Project Overview
This project presents a comprehensive Financial & Sales Data Analysis workbook developed from a retail transaction dataset of 200 orders across multiple regions and product categories. The project transforms raw transactional data into actionable business intelligence through automated Excel formulas, statistical modeling, what-if scenario planning, and an executive dashboard.

📂 Workbook Architecture (PR_2_Analyzer_Solved.xlsx)
The Excel workbook is structured into 3 core worksheets:


Executive Dashboard:

High-level KPI summary cards (Total Revenue, Total Profit, Profit Margin %, Total Orders).
Embedded visual charts (Regional Sales Column Chart, Category Breakdown Pie Chart, Monthly Sales Trend Line Chart).
Executive data storytelling and strategic recommendations.



Dataset:

Complete 200-row cleaned sales transaction dataset.
Dynamic Timestamp column (=NOW()).
Month-over-Month Growth % and custom visual Trend Arrows (▲ Up, ▼ Down, ─ Flat).
Soft-green conditional formatting highlighting top sales transactions.



Task Analytics & Solutions:

Detailed breakdown and formula implementations for all 10 project tasks.




🚀 Key Tasks & Analytical Methodology
1. Top 10 Customers & Transactions Analysis

Conditional Formatting Formula: =$E2>=LARGE($E$2:$E$201, 10)
Key Finding: Top single order generated $1,923.66 in revenue (James Wilson). Top overall customer account generated $11,611.06 across 11 orders (Linda Taylor).

2. WHAT-IF Analysis (Discount Impact on Profitability)

Methodology: Modeled revenue and profit sensitivity across -5%, 0%, +5%, and +10% discount shifts.
Results:

Base Case (Current): Revenue = $195,217.76 | Profit = $68,287.01
-5% Discount Shift: Revenue = $204,051.98 | Profit = $77,121.23 (+$8,834.22 Profit Gain)
+5% Discount Shift: Revenue = $184,316.40 | Profit = $57,385.65 (-$10,901.36 Profit Loss)
+10% Discount Shift: Revenue = $173,415.04 | Profit = $46,484.29 (-$21,802.72 Profit Loss)



3. Linear Regression (Profit vs. Sales)

Regression Equation: Profit = 0.3509 * Sales - 1.0316
Excel Formulas Used:

Slope ($m$): =SLOPE(Dataset!I2:I201, Dataset!E2:E201)
Intercept ($c$): =INTERCEPT(Dataset!I2:I201, Dataset!E2:E201)
R-Squared ($R^2$): =RSQ(Dataset!I2:I201, Dataset!E2:E201) $\rightarrow$ 0.5982
Standard Error: =STEYX(Dataset!I2:I201, Dataset!E2:E201) $\rightarrow$ 86.07


Interpretation: Approximately 59.82% of profit variance is directly explained by Sales revenue.

4. Descriptive Statistics

Sales Metrics:

Mean: $976.09 | Median: $976.72 | Std Dev: $299.27
Min: $258.51 | Max: $1,923.66 | Q1: $761.84 | Q3: $1,173.01
Variance: 89,564.78 | Skewness: 0.15 | Kurtosis: -0.09


Profit Metrics:

Mean: $341.44 | Median: $332.26 | Std Dev: $135.77
Min: $64.63 | Max: $769.46 | Q1: $240.84 | Q3: $440.04
Variance: 18,432.46 | Skewness: 0.57 | Kurtosis: 0.26



5. Monthly Sales Growth & Trend Indicators

Formula: =(Current_Month_Sales - Prior_Month_Sales) / Prior_Month_Sales
Trend Arrow Formula: =IF(Growth>0, "▲ Up", IF(Growth<0, "▼ Down", "─ Flat"))
Peak Growth Period: September 2024 (+103.47% ▲) with $20,533.50 in revenue.

6. Live Timestamp Column

Formula: =NOW() formatted as YYYY-MM-DD HH:MM:SS.

7. High-Value Customer Summary (INDEX + MATCH + SUMIF)

Name Lookup: =INDEX(Dataset!$B$2:$B$201, MATCH(Cust_ID, Dataset!$A$2:$A$201, 0))
Sales Summary: =SUMIF(Dataset!$A$2:$A$201, Cust_ID, Dataset!$E$2:$E$201)
Top Account: Linda Taylor (CUST015 - $11,611.06 Sales, $4,201.59 Profit).

8. Pivot Table Matrices (Region × Category)

Top Sales Region: West Region ($44,083.58 total sales).
Top Product Category: Books ($47,002.46 total sales).


📈 Executive Summary & Key Business Insights

Strong Overall Margin: The business maintains a healthy overall profit margin of 34.98%.
Discount Sensitivity: Expanding discount rates severely erodes profitability (a +5% discount increase drops net profit by ~15.9%). Recommending tighter discount caps.
Regional Performance: West ($44.1k) and Central ($43.5k) lead sales, while East ($32.4k) represents the lowest revenue region.


🛠 Tools & Technologies Used

Microsoft Excel / LibreOffice Calc: Advanced Formulas (SUMIFS, INDEX/MATCH, SLOPE, INTERCEPT, RSQ, STEYX, PERCENTILE.INC, SKEW, KURT), Pivot Tables, Conditional Formatting.
Python: openpyxl, pandas, scipy for calculation validation and automated workbook construction.


Generated for PR. 2 Financial Data Analysis Workbook Project.thumb_upGood content thumb_downBad content 
