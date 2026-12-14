"""E-commerce financial and operations analysis for RizkTaKerZ case study."""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, Reference

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
OUTPUT = ROOT / "outputs" / "rizktakerz_financial_operations.xlsx"

def analyze(data_dir=DATA):
    orders = pd.read_csv(data_dir / "orders.csv")
    inventory = pd.read_csv(data_dir / "inventory.csv")
    aging = pd.read_csv(data_dir / "vendor_aging.csv")
    if len(orders) != 391:
        raise ValueError(f"Expected 391 orders; found {len(orders)}")
    if orders["order_id"].nunique() != 391:
        raise ValueError("Order IDs must be unique")
    orders["gross_revenue"] = orders["quantity"] * orders["unit_price"]
    inventory["calculated_unit_cost"] = inventory[["vendor_cost", "production_cost", "unit_overhead"]].sum(axis=1)
    if not (inventory["calculated_unit_cost"].round(2) == inventory["unit_cost"].round(2)).all():
        raise ValueError("Unit cost must equal vendor cost + production cost + unit overhead")
    costs = inventory[["sku", "unit_cost", "vendor"]]
    orders = orders.merge(costs, on=["sku", "vendor"], how="left", validate="many_to_one")
    if orders["unit_cost"].isna().any():
        raise ValueError("Missing unit cost for one or more SKUs")
    orders["cogs"] = orders["quantity"] * orders["unit_cost"]
    orders["gross_profit"] = orders["gross_revenue"] - orders["cogs"]
    sku = orders.groupby(["sku", "product_name", "vendor"], as_index=False).agg(
        units_sold=("quantity", "sum"), revenue=("gross_revenue", "sum"),
        cogs=("cogs", "sum"), gross_profit=("gross_profit", "sum"))
    sku["gross_margin_pct"] = sku["gross_profit"] / sku["revenue"]
    stock = inventory.merge(sku[["sku", "units_sold", "revenue", "gross_profit"]], on="sku", how="left")
    stock["stock_cover_ratio"] = stock["units_on_hand"] / stock["units_sold"].clip(lower=1)
    stock["demand_velocity_units_per_period"] = stock["units_sold"]
    stock["reorder_flag"] = stock["units_on_hand"] <= stock["reorder_point"]
    stock["suggested_reorder_qty"] = (2 * stock["reorder_point"] - stock["units_on_hand"]).clip(lower=0)
    revenue = round(float(orders["gross_revenue"].sum()), 2)
    sessions = 21722
    summary = {
        "orders": int(len(orders)), "gross_revenue": revenue, "sessions": sessions,
        "conversion_rate": len(orders) / sessions,
        "cogs": round(float(orders["cogs"].sum()), 2),
        "gross_profit": round(float(orders["gross_profit"].sum()), 2),
        "gross_margin_pct": float(orders["gross_profit"].sum() / revenue),
        "vendors": int(aging["vendor"].nunique())
    }
    return orders, sku, stock, aging, summary

def build_workbook(orders, sku, stock, aging, summary, output=OUTPUT):
    output.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    dash = wb.active
    dash.title = "Executive Dashboard"
    dash.append(["RizkTaKerZ — E-Commerce Financial & Operations Analysis"])
    dash.append(["Metric", "Result"])
    for label, key in [("Gross revenue", "gross_revenue"), ("Orders", "orders"),
                       ("Website sessions", "sessions"), ("Conversion rate", "conversion_rate"),
                       ("Cost of goods sold", "cogs"), ("Gross profit", "gross_profit"),
                       ("Gross margin", "gross_margin_pct")]:
        dash.append([label, summary[key]])
    dash[1][0].font = Font(bold=True, size=14, color="FFFFFF")
    dash[1][0].fill = PatternFill("solid", fgColor="17365D")
    for c in dash[2]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
    for r in (3, 7, 8):
        dash.cell(r, 2).number_format = '"$"#,##0.00'
    for r in (6, 9):
        dash.cell(r, 2).number_format = "0.0%"
    for title, frame in [("SKU Profitability", sku), ("Inventory Analysis", stock),
                         ("Vendor Aging", aging), ("Order Detail", orders)]:
        ws = wb.create_sheet(title)
        ws.append(list(frame.columns))
        for rec in frame.itertuples(index=False, name=None):
            ws.append(list(rec))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="17365D")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(30, max(12, max(len(str(x.value or "")) for x in col) + 2))
    chart = BarChart()
    chart.title = "Revenue by SKU"
    chart.y_axis.title = "Revenue ($)"
    chart.x_axis.title = "SKU"
    ws = wb["SKU Profitability"]
    chart.add_data(Reference(ws, min_col=5, min_row=1, max_row=ws.max_row), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
    dash.add_chart(chart, "D2")
    wb.save(output)
    return output

def run():
    orders, sku, stock, aging, summary = analyze()
    path = build_workbook(orders, sku, stock, aging, summary)
    print("RIZK SUMMARY", summary)
    print("Workbook:", path)
    return summary

if __name__ == "__main__":
    run()
