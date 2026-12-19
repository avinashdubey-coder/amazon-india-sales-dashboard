# Amazon India Sales Dashboard

**Student:** Avinash Dubey (`@avinashdubey-coder`) | **Tool used:** Microsoft Excel / WPS Office

## 1. Project overview
This project transforms 10,000 raw Amazon India e-commerce order records into a clear, management-ready Excel dashboard designed for a non-technical stakeholder (Ravi). It brings together overall sales and profit trends, category and product performance, order status and revenue loss, and payment, fulfillment, and state-wise performance in one place to support faster business decision-making.

## 2. Dataset
- **Source file:** `data/Amazon_Sales_Data_India.xlsx` (unedited original dataset)
- **Size:** 10,000 rows × 13 columns (`Order_ID`, `Order_Date`, `Category`, `Product`, `Quantity`, `Unit_Price_INR`, `Discount_Pct`, `Total_Sales_INR`, `Profit_INR`, `Payment_Method`, `Fulfillment`, `Order_Status`, `Ship_State`)
- **Date range:** January 1, 2024 – August 30, 2026
- **Brief sections covered:**
  1. Overall Sales & Profit Performance (monthly trend, AOV, margin %)
  2. Category & Product Performance (category breakdown & Top 10 products)
  3. Order Status & Revenue Loss (delivered, shipped, returned, cancelled, loss rates)
  4. Payment, Fulfillment & Geographic Performance (payment methods, FBA/Seller Flex/FBM, and 10 Indian states)

## 3. Data preparation
- **Checks done:** Verified 0 missing/null values across all 13 columns, 10,000 unique `Order_ID` records (no duplicates), and consistent numeric/date data types while keeping the original `Order_Date` column untouched.
- **Fields created:** Added two derived helper columns in `Sheet1` of the dashboard workbook: `Year` (`=YEAR(B2)`) and `Year_Month` (`=TEXT(B2,"yyyy-mm")`) to power annual and monthly trend formulas.
- **How cancelled and returned orders were treated:** Cancelled (500 orders, ₹76.88 L) and Returned (485 orders, ₹79.61 L) rows are retained in `Sheet1` with their recorded sales value so gross order volume and revenue-at-risk remain fully transparent. They are isolated in `Order Status & Channels` and on the Executive Dashboard KPI cards (`Returned Orders`, `Cancelled Orders`, `Return Rate %`, `Cancellation Rate %`).

## 4. KPI definitions
- **Total Sales** = `=SUM(Sheet1!H2:H10001)` → **₹15,57,89,894** (₹15.58 Cr)
- **Total Profit** = `=SUM(Sheet1!I2:I10001)` → **₹3,31,67,008** (₹3.32 Cr)
- **Total Orders** = `=COUNTA(Sheet1!A2:A10001)` → **10,000**
- **Total Units Sold** = `=SUM(Sheet1!E2:E10001)` → **24,926**
- **Average Order Value (AOV)** = `=IFERROR(Total_Sales/Total_Orders,0)` → **₹15,579**
- **Profit Margin %** = `=IFERROR(Total_Profit/Total_Sales,0)` → **21.3%** (21.29%)
- **Return Rate %** = `=IFERROR(COUNTIF(Sheet1!L2:L10001,"Returned")/Total_Orders,0)` → **4.9%** (4.85%)
- **Cancellation Rate %** = `=IFERROR(COUNTIF(Sheet1!L2:L10001,"Cancelled")/Total_Orders,0)` → **5.0%** (5.00%)

## 5. Dashboard preview
![Dashboard](screenshots/dashboard.png)

*(A full-page PDF export is also available at [`screenshots/dashboard.pdf`](screenshots/dashboard.pdf).)*

## 6. Key findings
1. **Strong profitability with steady sales:** Across 10,000 orders (24,926 units), the business generated **₹15.58 Cr** in sales and **₹3.32 Cr** in profit (**21.29%** overall margin). Monthly sales peak in March, July, and October–November (reaching ₹64.4 L in July 2026) and dip in February and April.
2. **₹1.56 Cr at risk from returns and cancellations:** **985 orders (9.85%)** were returned (485 orders, ₹79.61 L) or cancelled (500 orders, ₹76.88 L). **Beauty & Personal Care** recorded the highest combined loss rate (**10.61%**), followed by **Apparel & Fashion** (**10.00%**).
3. **Heavy concentration in Electronics:** **Electronics & Mobiles** contributes **79.3% of total sales** (₹12.36 Cr) and profit (₹2.63 Cr), while **Pantry & Groceries** delivers the highest profit margin (**21.59%**) and lowest loss rate (**8.81%**) on under 1% of revenue.
4. **Channel and payment winners:** **Amazon (FBA)** handles **70.5%** of orders with the lowest loss rate (**9.31%**), outperforming Seller Flex (**11.24%**) and Merchant FBM (**10.92%**, **20.33%** margin). **UPI** leads volume (**49.7%** of orders, ₹7.85 Cr), while **Amazon Pay Later** posts the highest margin (**21.96%**) and lowest loss rate (**7.63%**).
5. **Top 3 states drive nearly half of revenue:** **Maharashtra** (₹2.96 Cr), **Karnataka** (₹2.44 Cr), and **Delhi** (₹2.24 Cr) generate **49.0%** of total sales. **Tamil Nadu** and **West Bengal** show strong ~21.6% margins, while **Rajasthan** and **Kerala** trail at ~20.8% margin and lower order volume.

## 7. Recommendations
1. **Cut preventable returns and cancellations:** Tighten pre-dispatch quality checks and packaging for Electronics and Beauty, and add clearer size/fit guides for Apparel to protect the ₹1.56 Cr currently at risk.
2. **Diversify beyond Electronics:** Bundle high-margin **Pantry & Groceries** (21.59% margin) and **Home & Kitchen** (21.35% margin) items with Electronics at checkout to reduce single-category risk.
3. **Optimize fulfillment and payment mix:** Shift repeat-return Seller Flex and FBM SKUs into **Amazon (FBA)**, and incentivize **UPI** and **Amazon Pay Later** at checkout to improve completion rates and margins.

## 8. How to use the dashboard
Open `dashboard/Amazon_India_Dashboard.xlsx` in Microsoft Excel or WPS Office:
- **`Executive Dashboard`:** Displays 12 live KPI cards (financial & order status), Category Performance Summary table, Category Sales & Profit bar chart, Monthly Trend line chart, and a concise Recommendation box.
- **`Sales & Trend`:** Annual and monthly breakdowns with an embedded trend chart.
- **`Category & Products`:** Category loss breakdown and all 25 products ranked by sales with a Top 10 horizontal bar chart.
- **`Order Status & Channels`:** Order status doughnut chart, payment method table/chart, and fulfillment channel table/chart.
- **`Geographic Performance`:** All 10 Indian states ranked by sales with an embedded bar chart.
- **`Sheet1`:** The underlying 10,000-row dataset plus `Year` and `Year_Month` helper formulas. Use Excel AutoFilter on `Sheet1` or add PivotTable Slicers (`Year`, `Category`, `Ship_State`) for interactive slicing.

## 9. Limitations
- Covers 2024 through August 2026 only (partial year 2026), so full-year 2026 projections should be annualized carefully.
- Customer-level identifiers (repeat buyer IDs), marketing spend/CAC, and shipping cost breakdowns are not included in the source dataset, so net marketing ROI and customer lifetime value (CLV) cannot be measured.
