import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule


DATA_CSV_PATH = os.path.join("data", "superstore_like_sales.csv")
OUTPUT_XLSX_PATH = os.path.join("output", "Excel_Sales_Dashboard_using_Superstore_Sales_Data.xlsx")


def _style_header_cell(cell):
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _thin_border():
    return Border(
        left=Side(style="thin", color="D0D0D0"),
        right=Side(style="thin", color="D0D0D0"),
        top=Side(style="thin", color="D0D0D0"),
        bottom=Side(style="thin", color="D0D0D0"),
    )


def _apply_basic_table(ws, table_name, start_row, start_col, end_row, end_col):
    tab = Table(
        displayName=table_name,
        ref=f"{ws.cell(start_row, start_col).coordinate}:{ws.cell(end_row, end_col).coordinate}",
    )
    style = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    tab.tableStyleInfo = style
    ws.add_table(tab)


def _create_cleaned_data(raw_df: pd.DataFrame) -> pd.DataFrame:
    df = raw_df.copy()
    df["Order Date"] = pd.to_datetime(df["Order Date"], errors="coerce")
    for c in ["Sales", "Profit", "Quantity"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")

    df = df.dropna(
        subset=[
            "Order Date",
            "Region",
            "Category",
            "Sub-Category",
            "Product Name",
            "Sales",
            "Profit",
            "Quantity",
            "Segment",
        ]
    ).copy()

    df["Order Month"] = df["Order Date"].dt.to_period("M").dt.to_timestamp()
    return df


def _write_sheet_from_df(wb: Workbook, sheet_name: str, df: pd.DataFrame):
    ws = wb.create_sheet(sheet_name)
    ws.freeze_panes = "A2"

    headers = list(df.columns)
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=j, value=h)
        _style_header_cell(cell)

    for i in range(df.shape[0]):
        row = df.iloc[i]
        for j, h in enumerate(headers, start=1):
            ws.cell(row=i + 2, column=j, value=row[h])

    # widths + light borders
    for j, h in enumerate(headers, start=1):
        max_len = max(len(str(h)), 12)
        ws.column_dimensions[get_column_letter(j)].width = min(45, max_len)

    end_row = df.shape[0] + 1
    end_col = len(headers)
    if end_row >= 2:
        _apply_basic_table(ws, f"tbl_{sheet_name.replace(' ', '_')}", 1, 1, end_row, end_col)

    for row in ws.iter_rows(min_row=2, max_row=min(end_row, 2000)):
        for cell in row:
            cell.border = _thin_border()

    return ws


def _build_pivot_like_tables(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("Pivot Tables")
    ws.freeze_panes = "A2"

    # Blocks written sequentially so charts can reference them reliably
    current_row = 1

    def write_block(title: str, columns: list[str], data_rows: list[dict]):
        nonlocal current_row
        ws.cell(row=current_row, column=1, value=title).font = Font(bold=True, size=12, color="1F4E79")

        # header
        for j, col in enumerate(columns, start=1):
            c = ws.cell(row=current_row + 1, column=j, value=col)
            _style_header_cell(c)

        for i, r in enumerate(data_rows):
            for j, col in enumerate(columns, start=1):
                ws.cell(row=current_row + 2 + i, column=j, value=r.get(col))

        data_start = current_row + 2
        data_end = current_row + 2 + len(data_rows) - 1
        for j, col in enumerate(columns, start=1):
            ws.column_dimensions[get_column_letter(j)].width = min(30, max(12, len(str(col)) + 2))

        # gap after block
        block_end = current_row + 2 + len(data_rows)
        current_row = block_end + 2

        return {
            "title_row": current_row - (block_end + 2 - (current_row)),
            "header_row": data_start - 1,
            "data_start": data_start,
            "data_end": data_end,
        }

    def to_records(dframe: pd.DataFrame):
        return dframe.to_dict(orient="records")

    meta = {}

    monthly = (
        df.groupby("Order Month", as_index=False)
        .agg(Total_Sales=("Sales", "sum"), Total_Profit=("Profit", "sum"), Total_Orders=("Order ID", "nunique"))
        .sort_values("Order Month")
    )
    monthly_block = monthly.copy()
    monthly_block["Order Month"] = monthly_block["Order Month"].dt.strftime("%Y-%m")
    meta["Monthly Sales Trend"] = write_block(
        "Monthly Sales Trend",
        ["Order Month", "Total_Sales", "Total_Profit", "Total_Orders"],
        to_records(monthly_block),
    )

    cat = (
        df.groupby("Category", as_index=False)
        .agg(Total_Profit=("Profit", "sum"), Total_Sales=("Sales", "sum"))
        .sort_values("Total_Profit", ascending=False)
    )
    meta["Profit by Category"] = write_block(
        "Profit by Category",
        ["Category", "Total_Profit", "Total_Sales"],
        to_records(cat),
    )

    reg = (
        df.groupby("Region", as_index=False)
        .agg(Total_Sales=("Sales", "sum"))
        .sort_values("Total_Sales", ascending=False)
    )
    meta["Sales by Region"] = write_block(
        "Sales by Region",
        ["Region", "Total_Sales"],
        to_records(reg),
    )

    top10 = (
        df.groupby("Product Name", as_index=False)
        .agg(Total_Sales=("Sales", "sum"), Total_Profit=("Profit", "sum"), Total_Orders=("Order ID", "nunique"))
        .sort_values("Total_Sales", ascending=False)
        .head(10)
    )
    meta["Top 10 Products"] = write_block(
        "Top 10 Products",
        ["Product Name", "Total_Sales", "Total_Profit", "Total_Orders"],
        to_records(top10),
    )

    return ws, meta


def _insert_charts(ws_dash, ws_pivot, meta: dict):
    # Monthly line chart
    m = meta["Monthly Sales Trend"]
    line = LineChart()
    line.title = "Monthly Sales Trend"
    line.y_axis.title = "Total Sales"
    line.x_axis.title = "Order Month"
    line.height = 9
    line.width = 18

    xvalues = Reference(ws_pivot, min_col=1, min_row=m["data_start"], max_row=m["data_end"])
    data = Reference(ws_pivot, min_col=2, min_row=m["data_start"], max_row=m["data_end"])
    line.add_data(data, titles_from_data=False)
    line.set_categories(xvalues)
    ws_dash.add_chart(line, "B12")

    # Profit by Category bar chart
    pc = meta["Profit by Category"]
    bar = BarChart()
    bar.title = "Profit by Category"
    bar.y_axis.title = "Total Profit"
    bar.x_axis.title = "Category"
    bar.height = 7
    bar.width = 20

    xvalues = Reference(ws_pivot, min_col=1, min_row=pc["data_start"], max_row=pc["data_end"])
    data = Reference(ws_pivot, min_col=2, min_row=pc["data_start"], max_row=pc["data_end"])
    bar.add_data(data, titles_from_data=False)
    bar.set_categories(xvalues)
    bar.dataLabels = DataLabelList()
    ws_dash.add_chart(bar, "D32")

    # Sales by Region donut
    sr = meta["Sales by Region"]
    pie = PieChart()
    pie.title = "Sales by Region"
    pie.height = 7
    pie.width = 16
    pie.data = Reference(ws_pivot, min_col=2, min_row=sr["data_start"], max_row=sr["data_end"])
    pie.labels = Reference(ws_pivot, min_col=1, min_row=sr["data_start"], max_row=sr["data_end"])
    ws_dash.add_chart(pie, "B32")

    # Top 10 products bar chart
    t10 = meta["Top 10 Products"]
    top_bar = BarChart()
    top_bar.title = "Top 10 Products by Sales"
    top_bar.y_axis.title = "Total Sales"
    top_bar.x_axis.title = "Product"
    top_bar.height = 7
    top_bar.width = 22

    xvalues = Reference(ws_pivot, min_col=1, min_row=t10["data_start"], max_row=t10["data_end"])
    data = Reference(ws_pivot, min_col=2, min_row=t10["data_start"], max_row=t10["data_end"])
    top_bar.add_data(data, titles_from_data=False)
    top_bar.set_categories(xvalues)
    top_bar.dataLabels = DataLabelList()
    ws_dash.add_chart(top_bar, "D52")


def _add_kpis(ws_dash, last_row_cleaned: int):
    # Layout: 4 KPI cards (label + value)
    ws_dash["A3"].value = "Excel Sales Dashboard using Superstore Sales Data"
    ws_dash["A3"].font = Font(bold=True, size=16, color="1F4E79")
    ws_dash["A3"].alignment = Alignment(horizontal="left")

    cards = [
        ("Total Sales", "B4", "=SUM('Cleaned Data'!G2:G" + str(last_row_cleaned) + ")"),
        ("Total Profit", "B8", "=SUM('Cleaned Data'!H2:H" + str(last_row_cleaned) + ")"),
        ("Total Orders", "B12", "=COUNTA('Cleaned Data'!J2:J" + str(last_row_cleaned) + ")"),
        ("Average Profit", "B16", "=IFERROR(AVERAGE('Cleaned Data'!H2:H" + str(last_row_cleaned) + "),0)"),
    ]

    label_cells = ["A4", "A8", "A12", "A16"]

    for (label, value_cell, formula), lab in zip(cards, label_cells):
        # card box: A..D for each KPI
        r0 = int(lab[1:])
        for rr in range(r0, r0 + 4):
            for cc in range(1, 5):
                cell = ws_dash.cell(row=rr, column=cc)
                cell.fill = PatternFill("solid", fgColor="D9E1F2")
                cell.border = _thin_border()

        ws_dash[lab].value = label
        ws_dash[lab].font = Font(bold=True, color="1F4E79")

        ws_dash[value_cell].value = formula
        ws_dash[value_cell].font = Font(bold=True, size=16, color="0B5394")
        ws_dash[value_cell].number_format = "$#,##0.00"


def _add_conditional_formatting(ws_pivot, meta: dict):
    # Green for high Total_Profit, red for negative Total_Profit
    pc = meta["Profit by Category"]
    profit_range = f"{get_column_letter(2)}{pc['data_start']}:{get_column_letter(2)}{pc['data_end']}"
    max_profit_range = f"MAX({get_column_letter(2)}{pc['data_start']}:{get_column_letter(2)}{pc['data_end']})"

    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    ws_pivot.conditional_formatting.add(
        profit_range,
        FormulaRule(
            formula=[f"{get_column_letter(2)}{pc['data_start']}>=0.75*{max_profit_range}"],
            fill=green_fill,
        ),
    )
    ws_pivot.conditional_formatting.add(
        profit_range,
        FormulaRule(
            formula=[f"{get_column_letter(2)}{pc['data_start']}<0"],
            fill=red_fill,
        ),
    )


def _style_dashboard(ws_dash):
    ws_dash.sheet_view.showGridLines = False
    ws_dash.column_dimensions["A"].width = 24
    ws_dash.column_dimensions["B"].width = 14
    ws_dash.column_dimensions["C"].width = 2
    ws_dash.column_dimensions["D"].width = 6

    ws_dash.title = "Dashboard"

    for r in range(1, 90):
        ws_dash.row_dimensions[r].height = 18


def main():
    os.makedirs("data", exist_ok=True)
    os.makedirs("output", exist_ok=True)

    if not os.path.exists(DATA_CSV_PATH):
        raise FileNotFoundError(
            f"Missing dataset CSV: {DATA_CSV_PATH}. Run generate_superstore_csv.py first."
        )

    raw_df = pd.read_csv(DATA_CSV_PATH)
    cleaned_df = _create_cleaned_data(raw_df)

    wb = Workbook()
    wb.remove(wb.active)

    _write_sheet_from_df(wb, "Raw Data", raw_df)
    # Ensure column order stable and expected by KPI formulas
    cleaned_df_ordered = cleaned_df[
        [
            "Order Date",
            "Region",
            "Category",
            "Sub-Category",
            "Product Name",
            "Sales",
            "Profit",
            "Quantity",
            "Segment",
            "Order ID",
            "Order Month",
        ]
    ]
    _write_sheet_from_df(wb, "Cleaned Data", cleaned_df_ordered)

    ws_pivot, meta = _build_pivot_like_tables(wb, cleaned_df)

    ws_dash = wb.create_sheet("Dashboard", 0)
    _style_dashboard(ws_dash)

    _add_kpis(ws_dash, last_row_cleaned=wb["Cleaned Data"].max_row)
    _insert_charts(ws_dash, ws_pivot, meta)
    _add_conditional_formatting(ws_pivot, meta)

    wb.save(OUTPUT_XLSX_PATH)
    print(f"Built: {OUTPUT_XLSX_PATH}")


if __name__ == "__main__":
    main()

