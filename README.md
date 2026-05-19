# Excel Sales Dashboard using Superstore Sales Data (Synthetic)

This project generates an interactive Excel dashboard similar to a “Superstore Sales” dataset.

## Project structure
- `data/` – generated CSV dataset
- `output/` – generated Excel dashboard (`Excel_Sales_Dashboard_using_Superstore_Sales_Data.xlsx`)
- `src/` – scripts to generate data and build the Excel file

## How to run (beginner-friendly)
### 1) Create a dataset (CSV)
1. Install Python 3.10+.
2. Open VSCode terminal in this folder: `c:/Users/aksha/Desktop/taskk1`
3. Run:
   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   pip install -r src/requirements.txt
   python src/generate_superstore_csv.py
   ```

### 2) Build the Excel dashboard (.xlsx)
Run:
```bash
python src/build_excel_dashboard.py
```

The dashboard workbook will be created at:
- `output/Excel_Sales_Dashboard_using_Superstore_Sales_Data.xlsx`

## What you get in Excel
### Sheets
1. **Raw Data** – imported dataset
2. **Cleaned Data** – cleaned/typed dataset
3. **Pivot Tables** – pivots used by dashboard
4. **Dashboard** – KPI cards, charts, slicers, timeline

### Dashboard features
- KPI cards: Total Sales, Total Profit, Total Orders, Average Profit
- Charts:
  - Monthly Sales Trend (line)
  - Profit by Category (bar)
  - Sales by Region (donut)
  - Top 10 Products (bar)
- Filters:
  - Slicers for **Region**, **Category**, **Segment**
  - Timeline for **Order Date**
- Conditional formatting:
  - Highlight high performers in green
  - Highlight loss-making categories in red

## Formulas used
Formulas are created inside the workbook by the builder script. If you want to inspect them:
- Open `output/Excel_Sales_Dashboard_using_Superstore_Sales_Data.xlsx`
- Go to `Dashboard` sheet

## Viva / college presentation script (short)
- I generated a Superstore-like synthetic dataset (Order Date, Region, Category, Sub-Category, Product, Sales, Profit, Quantity, Segment).
- I cleaned and typed the dataset, then created pivot tables for Sales/Profit/Orders.
- KPI cards read from pivots to stay dynamic with slicers.
- Charts visualize trends and breakdowns: monthly sales trend, profit by category, sales by region, and top products.
- I added slicers and a timeline so users can interactively filter results.
- Finally, I applied conditional formatting to quickly highlight high sales/profit and loss-making categories.

