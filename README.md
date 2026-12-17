# Online Retail Sales & Cancellation MIS Dashboard (Excel)

An interactive **Management Information System (MIS) Dashboard** built in **Microsoft Excel** on **1,061,164 cleaned transaction records** (Dec 2009 – Dec 2011) from the UCI Online Retail II dataset. Designed to track Gross Sales vs. Cancelled Orders vs. Net Sales across years and top markets.

## Business Problem
Online retail datasets exceed Excel's 1,048,576-row worksheet limit when raw data is pasted directly, and cancelled invoices (starting with `C`) distort revenue if not separated. Management needed a fast, automated report showing:
1. Total **Gross Sales**, **Cancelled Order Value**, **Net Sales**, and **Cancellation %**.
2. How sales and cancellations trend across **2009–2011**.
3. Which **top 5 countries** drive the highest sales and cancellation volume.

## Key Results
- **Records Processed:** 1,061,164 cleaned line items (1,041,670 Completed Sale + 19,494 Cancelled)
- **Gross Completed Sales:** 2,09,72,595
- **Cancelled Orders Value:** -15,26,668 (**7.3%** revenue loss rate)
- **Net Sales:** 1,94,45,927
- **Top 5 Markets:** United Kingdom, Netherlands, Germany, France, and EIRE

## Tools & Excel Features Used
- **Power Query (ETL):** Filtered out invalid zero/negative `Price` rows, calculated **`Line Total`** (`Quantity × Price`), and created a **`Transaction Status`** column (`Cancelled` if Invoice begins with `C`, `Return / Adjustment` if Quantity is negative, else `Completed Sale`).
- **Excel Data Model:** Loaded **1M+ rows** as a compressed connection (*Only Create Connection → Add to Data Model*) to bypass worksheet size limits and keep the workbook fast.
- **PivotTables & PivotCharts:** Built 3 PivotTables and 2 visuals — **Sales vs. Cancellations by Year** (Clustered Column) and **Top 5 Countries: Sales vs. Cancellations** (Clustered Bar using Top-N filtering).
- **`XLOOKUP` KPI Cards:** Linked 4 dynamic KPI cards (`Gross Sales`, `Cancelled Orders`, `Net Sales`, `Cancellation %`) using `XLOOKUP` and `IFERROR` so slicers never break the layout when categories collapse.
- **Interactive Slicers:** Cross-connected slicers for **Year** and **Country** linked to all 3 PivotTables.

## Files Included
- `Retail_Sales_Returns_MIS.xlsx` — Interactive MIS workbook (`Dashboard` and `Pivot_Analysis` sheets)
- `dashboard_preview.png` — Preview screenshot of the dashboard

## Dataset Source
- [Online Retail II UCI Dataset (Kaggle)](https://www.kaggle.com/datasets/mashlyn/online-retail-ii-uci/tasks)
