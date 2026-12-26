"""
NexLevr Data Analyst internship - Beginner track, Task 1.

Five questions on a real public sales dataset:
  1. Which products sell best?
  2. Which months are best?
  3. Which regions (countries) bring in the most?
  4. What is the average order value?
  5. How many buyers come back (repeat buyers)?

Dataset: "Online Retail" (UCI Machine Learning Repository, dataset 352).
Source:  https://archive.ics.uci.edu/dataset/352/online+retail
Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/)

Run:
    python analysis.py
It downloads the dataset into data/ if it is not there, then writes
answers.xlsx and summary.json next to this script and prints the summary.
"""

import io
import json
import os
import sys
import urllib.request
import zipfile

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font

DATASET_URL = "https://archive.ics.uci.edu/static/public/352/online+retail.zip"
DATA_DIR = "data"
XLSX_NAME = "Online Retail.xlsx"
DATA_PATH = os.path.join(DATA_DIR, XLSX_NAME)
OUT_XLSX = "answers.xlsx"
OUT_JSON = "summary.json"

# Stock codes in this dataset that are not products: postage, manual entries,
# carriage, bank charges, bad-debt adjustments, samples and gift vouchers.
NON_PRODUCT_CODES = {"DOT", "M", "m", "POST", "AMAZONFEE", "B", "C2", "BANK CHARGES", "S", "PADS"}


def ensure_data():
    """Download and unzip the UCI dataset if it is not on disk yet."""
    if os.path.exists(DATA_PATH):
        return
    os.makedirs(DATA_DIR, exist_ok=True)
    print("Downloading dataset from UCI ...", file=sys.stderr)
    req = urllib.request.Request(DATASET_URL, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=180) as resp:
        blob = resp.read()
    with zipfile.ZipFile(io.BytesIO(blob)) as zf:
        with zf.open(XLSX_NAME) as src, open(DATA_PATH, "wb") as dst:
            dst.write(src.read())
    print(f"Saved {DATA_PATH}", file=sys.stderr)


def load_clean():
    """Load the raw sheet and apply the cleaning rules documented in the README."""
    raw = pd.read_excel(DATA_PATH)
    rows_raw = len(raw)

    df = raw.copy()
    df["InvoiceNo"] = df["InvoiceNo"].astype(str)
    df["Description"] = df["Description"].astype(str).str.strip()

    # Cancellations are invoices whose number starts with "C".
    is_cancel = df["InvoiceNo"].str.upper().str.startswith("C")
    # Returns / stock adjustments carry a non-positive quantity; free lines a zero price.
    bad_qty = df["Quantity"] <= 0
    bad_price = df["UnitPrice"] <= 0
    no_desc = df["Description"].isin(["", "nan", "None"])
    # Postage, manual adjustments, bank charges and gift vouchers are lines on the
    # invoice, not products, so they are left out of the product ranking.
    non_product = df["StockCode"].isin(NON_PRODUCT_CODES) | df["StockCode"].str.startswith("gift_")

    df = df[~is_cancel & ~bad_qty & ~bad_price & ~no_desc & ~non_product].copy()
    df["Revenue"] = df["Quantity"] * df["UnitPrice"]
    df["InvoiceMonth"] = df["InvoiceDate"].dt.to_period("M").astype(str)

    stats = {
        "rows_raw": int(rows_raw),
        "rows_cancelled": int(is_cancel.sum()),
        "rows_non_positive_qty": int(bad_qty.sum()),
        "rows_zero_price": int(bad_price.sum()),
        "rows_missing_description": int(no_desc.sum()),
        "rows_non_product_lines": int((~is_cancel & ~bad_qty & ~bad_price & ~no_desc & non_product).sum()),
        "rows_clean": int(len(df)),
    }
    return df, stats


def main():
    ensure_data()
    df, clean_stats = load_clean()

    total_revenue = df["Revenue"].sum()
    invoices = df["InvoiceNo"].nunique()
    period_start = df["InvoiceDate"].min()
    period_end = df["InvoiceDate"].max()

    # ---- Q1: best products, by revenue -------------------------------------
    description_mode = (
        df.groupby(["StockCode", "Description"]).size().reset_index(name="n")
        .sort_values("n", ascending=False)
        .drop_duplicates("StockCode")
        .set_index("StockCode")["Description"]
    )
    products = (
        df.groupby("StockCode")
        .agg(
            Description=("Description", "first"),
            Revenue=("Revenue", "sum"),
            Units=("Quantity", "sum"),
            Orders=("InvoiceNo", "nunique"),
        )
        .sort_values("Revenue", ascending=False)
    )
    products["Description"] = description_mode.reindex(products.index)
    top_products = products.head(20).reset_index()
    top_product = top_products.iloc[0]
    top_products = top_products.rename(columns={"StockCode": "Product code"})

    # ---- Q2: best months, by revenue --------------------------------------
    monthly = (
        df.groupby("InvoiceMonth")
        .agg(Revenue=("Revenue", "sum"), Orders=("InvoiceNo", "nunique"))
        .reset_index()
        .sort_values("InvoiceMonth")
    )
    monthly["Share of total revenue"] = monthly["Revenue"] / total_revenue
    monthly["Complete month"] = (monthly["InvoiceMonth"] != period_end.strftime("%Y-%m")).map({True: "Yes", False: "No"})
    complete = monthly[monthly["Complete month"] == "Yes"]
    best_month = complete.loc[complete["Revenue"].idxmax()]
    partial_month_row = monthly[monthly["Complete month"] == "No"].iloc[-1] if (monthly["Complete month"] == "No").any() else None

    # ---- Q3: top regions (countries) --------------------------------------
    countries = (
        df.groupby("Country")
        .agg(Revenue=("Revenue", "sum"), Orders=("InvoiceNo", "nunique"))
        .sort_values("Revenue", ascending=False)
        .reset_index()
    )
    countries["Share of total revenue"] = countries["Revenue"] / total_revenue
    countries["Customers"] = countries["Country"].map(
        df[df["CustomerID"].notna()].groupby("Country")["CustomerID"].nunique()
    ).fillna(0).astype(int)
    top_country = countries.iloc[0]
    top5_share = countries.head(5)["Share of total revenue"].sum()

    # ---- Q4: average order value ------------------------------------------
    order_values = df.groupby("InvoiceNo")["Revenue"].sum()
    aov = order_values.mean()
    median_order = order_values.median()
    order_summary = [
        ("Total revenue (GBP)", float(total_revenue), "money"),
        ("Number of orders (invoices)", int(invoices), "count"),
        ("Average order value (GBP)", float(aov), "money"),
        ("Median order value (GBP)", float(median_order), "money"),
        ("Smallest order (GBP)", float(order_values.min()), "money"),
        ("Largest order (GBP)", float(order_values.max()), "money"),
        ("25th percentile order (GBP)", float(order_values.quantile(0.25)), "money"),
        ("75th percentile order (GBP)", float(order_values.quantile(0.75)), "money"),
    ]

    # ---- Q5: repeat buyers ------------------------------------------------
    known = df[df["CustomerID"].notna()].copy()
    known["CustomerID"] = known["CustomerID"].astype(int)
    per_customer = known.groupby("CustomerID").agg(
        Orders=("InvoiceNo", "nunique"),
        Revenue=("Revenue", "sum"),
        Country=("Country", "first"),
    )
    customers_total = len(per_customer)
    repeat = per_customer[per_customer["Orders"] >= 2]
    repeat_count = len(repeat)
    repeat_share_customers = repeat_count / customers_total
    repeat_share_revenue = repeat["Revenue"].sum() / per_customer["Revenue"].sum()
    top_repeat = (
        repeat.sort_values("Revenue", ascending=False)
        .head(20)
        .reset_index()[["CustomerID", "Country", "Orders", "Revenue"]]
    )
    one_time = per_customer[per_customer["Orders"] == 1]

    repeat_summary = [
        ("Customers with a customer ID", int(customers_total), "count"),
        ("Repeat buyers (2 or more orders)", int(repeat_count), "count"),
        ("One-time buyers (1 order)", int(len(one_time)), "count"),
        ("Share of customers who are repeat buyers", float(repeat_share_customers), "percent"),
        ("Average orders per repeat buyer", float(repeat["Orders"].mean()), "decimal"),
        ("Share of identified-customer revenue from repeat buyers", float(repeat_share_revenue), "percent"),
        ("Revenue from repeat buyers (GBP)", float(repeat["Revenue"].sum()), "money"),
        ("Revenue from one-time buyers (GBP)", float(one_time["Revenue"].sum()), "money"),
    ]

    # ---- write the workbook ----------------------------------------------

    answers = pd.DataFrame(
        [
            {
                "Question": "1. Best products",
                "Answer": f"{top_product['Description']} (code {top_product['StockCode']})",
                "Working": (
                    f"Revenue = Quantity x UnitPrice, grouped by product code, with postage, "
                    f"manual adjustments and gift vouchers left out. "
                    f"Top product brought in GBP {top_product['Revenue']:,.2f} from "
                    f"{top_product['Units']:,.0f} units across {top_product['Orders']:,.0f} orders. "
                    "Top 20 products are on sheet Q1_Top_Products."
                ),
            },
            {
                "Question": "2. Best months",
                "Answer": f"{best_month['InvoiceMonth']} (GBP {best_month['Revenue']:,.2f})",
                "Working": (
                    "Revenue grouped by calendar month. The data ends "
                    f"{period_end:%d %b %Y}, so {partial_month_row['InvoiceMonth']} is only a partial month "
                    f"(GBP {partial_month_row['Revenue']:,.2f} from 9 days) and is not counted as a best month. "
                    "All months are on sheet Q2_Monthly_Revenue."
                ),
            },
            {
                "Question": "3. Top regions",
                "Answer": f"{top_country['Country']} (GBP {top_country['Revenue']:,.2f}, {top_country['Share of total revenue']:.1%} of revenue)",
                "Working": (
                    "Revenue grouped by the country on the invoice. Top 5 countries together are "
                    f"{top5_share:.1%} of revenue. All {len(countries)} countries are on sheet Q3_Top_Regions."
                ),
            },
            {
                "Question": "4. Average order value",
                "Answer": f"GBP {aov:,.2f} per order (median GBP {median_order:,.2f})",
                "Working": (
                    f"Total revenue GBP {total_revenue:,.2f} divided by {invoices:,} distinct invoices. "
                    "The median is much lower than the mean because a few very large orders pull the average up; "
                    "both are on sheet Q4_Order_Value."
                ),
            },
            {
                "Question": "5. Repeat buyers",
                "Answer": f"{repeat_count:,} of {customers_total:,} customers ({repeat_share_customers:.1%}) ordered more than once",
                "Working": (
                    "Orders counted per customer ID (only rows that have a customer ID). Repeat buyers are "
                    f"{repeat_share_revenue:.1%} of identified-customer revenue. Detail on sheet Q5_Repeat_Buyers."
                ),
            },
        ]
    )

    about = pd.DataFrame(
        {
            "Item": [
                "Dataset",
                "Source",
                "Licence",
                "What it is",
                "Period covered",
                "Currency",
                "Raw rows",
                "Rows removed - cancellations (invoice starts with C)",
                "Rows removed - quantity <= 0",
                "Rows removed - unit price <= 0",
                "Rows removed - no product description",
                "Rows removed - non-product lines (postage, manual, bank charges, vouchers)",
                "Rows used in the analysis",
                "Analysis tools",
            ],
            "Detail": [
                "Online Retail (UCI Machine Learning Repository, dataset 352)",
                "https://archive.ics.uci.edu/dataset/352/online+retail",
                "CC BY 4.0 - https://creativecommons.org/licenses/by/4.0/",
                "Transaction lines from a UK online retailer of giftware: one row per product per invoice",
                f"{period_start:%d %b %Y} to {period_end:%d %b %Y}",
                "GBP (the dataset has no currency column; the retailer is UK-based)",
                clean_stats["rows_raw"],
                clean_stats["rows_cancelled"],
                clean_stats["rows_non_positive_qty"],
                clean_stats["rows_zero_price"],
                clean_stats["rows_missing_description"],
                clean_stats["rows_non_product_lines"],
                clean_stats["rows_clean"],
                "Python 3, pandas, openpyxl (analysis.py)",
            ],
        }
    )

    # round money to 2 decimals so the sheets do not show float noise
    for frame in (top_products, monthly, countries, top_repeat):
        for col in ("Revenue",):
            if col in frame.columns:
                frame[col] = frame[col].round(2)
        for col in ("Share of total revenue",):
            if col in frame.columns:
                frame[col] = frame[col].round(4)

    def summary_frame(rows):
        return pd.DataFrame({"Measure": [r[0] for r in rows], "Value": [r[1] for r in rows]})

    order_frame = summary_frame(order_summary)
    repeat_frame = summary_frame(repeat_summary)

    MONEY = "#,##0.00"
    COUNT = "#,##0"
    PERCENT = "0.0%"
    DECIMAL = "0.00"

    def apply_value_formats(ws, rows):
        for i, (_, _, kind) in enumerate(rows, start=2):
            cell = ws.cell(row=i, column=2)
            cell.number_format = {"money": MONEY, "count": COUNT, "percent": PERCENT, "decimal": DECIMAL}[kind]

    def autosize(ws, frame):
        for i, col in enumerate(frame.columns, start=1):
            width = max(len(str(col)), *(len(f"{v}") for v in frame[col].head(40))) + 2
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(width, 70)

    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        answers.to_excel(writer, sheet_name="Answers", index=False)
        about.to_excel(writer, sheet_name="About_the_data", index=False)
        top_products.to_excel(writer, sheet_name="Q1_Top_Products", index=False)
        monthly.to_excel(writer, sheet_name="Q2_Monthly_Revenue", index=False)
        countries.to_excel(writer, sheet_name="Q3_Top_Regions", index=False)
        order_frame.to_excel(writer, sheet_name="Q4_Order_Value", index=False)
        repeat_frame.to_excel(writer, sheet_name="Q5_Repeat_Buyers", index=False)
        top_repeat.to_excel(writer, sheet_name="Q5_Top_Repeat_Buyers", index=False)

        for name, frame in [
            ("Answers", answers),
            ("About_the_data", about),
            ("Q1_Top_Products", top_products),
            ("Q2_Monthly_Revenue", monthly),
            ("Q3_Top_Regions", countries),
            ("Q4_Order_Value", order_frame),
            ("Q5_Repeat_Buyers", repeat_frame),
            ("Q5_Top_Repeat_Buyers", top_repeat),
        ]:
            ws = writer.sheets[name]
            autosize(ws, frame)
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True)
            ws.page_setup.orientation = "landscape"
            ws.page_setup.fitToWidth = 1
            ws.sheet_properties.pageSetUpPr.fitToPage = True

        ws = writer.sheets["About_the_data"]
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=1):
            for cell in row:
                cell.alignment = Alignment(horizontal="left")
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, max_col=2):
            for cell in row:
                cell.alignment = Alignment(horizontal="left", wrap_text=False)

        ws = writer.sheets["Answers"]
        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 55
        ws.column_dimensions["C"].width = 88
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=3):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=1):
            for cell in row:
                cell.font = Font(bold=True)
        for i, (_, r) in enumerate(answers.iterrows(), start=2):
            lines = max(
                len(str(r["Working"])) / 82,
                len(str(r["Answer"])) / 50,
                len(str(r["Question"])) / 24,
            )
            ws.row_dimensions[i].height = max(15, (int(lines) + 1) * 14)

        ws = writer.sheets["Q1_Top_Products"]
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=5):
            for cell in row:
                if cell.column == 3:
                    cell.number_format = MONEY
                elif cell.column in (4, 5):
                    cell.number_format = COUNT
                elif cell.column in (1, 2):
                    cell.alignment = Alignment(horizontal="left")

        ws = writer.sheets["Q2_Monthly_Revenue"]
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, max_col=5):
            for cell in row:
                if cell.column == 2:
                    cell.number_format = MONEY
                elif cell.column == 3:
                    cell.number_format = COUNT
                elif cell.column == 4:
                    cell.number_format = PERCENT
        chart = BarChart()
        chart.title = "Revenue by month (GBP)"
        chart.y_axis.title = "Revenue (GBP)"
        chart.x_axis.title = "Month"
        chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=ws.max_row), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
        chart.height = 9
        chart.width = 22
        ws.add_chart(chart, "H2")

        ws = writer.sheets["Q3_Top_Regions"]
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, max_col=5):
            for cell in row:
                if cell.column == 2:
                    cell.number_format = MONEY
                elif cell.column in (3, 5):
                    cell.number_format = COUNT
                elif cell.column == 4:
                    cell.number_format = PERCENT

        apply_value_formats(writer.sheets["Q4_Order_Value"], order_summary)
        apply_value_formats(writer.sheets["Q5_Repeat_Buyers"], repeat_summary)

        ws = writer.sheets["Q5_Top_Repeat_Buyers"]
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=4):
            for cell in row:
                if cell.column == 3:
                    cell.number_format = COUNT
                elif cell.column == 4:
                    cell.number_format = MONEY
                elif cell.column == 2:
                    cell.alignment = Alignment(horizontal="left")

    summary = {
        "dataset": "UCI Online Retail (dataset 352), CC BY 4.0",
        "period": f"{period_start:%Y-%m-%d} to {period_end:%Y-%m-%d}",
        "rows_used": clean_stats["rows_clean"],
        "total_revenue_gbp": round(float(total_revenue), 2),
        "orders": int(invoices),
        "q1_top_product": {
            "code": str(top_product["StockCode"]),
            "description": str(top_product["Description"]),
            "revenue_gbp": round(float(top_product["Revenue"]), 2),
            "units": int(top_product["Units"]),
            "top5": [
                {
                    "description": str(r["Description"]),
                    "revenue_gbp": round(float(r["Revenue"]), 2),
                }
                for _, r in top_products.head(5).iterrows()
            ],
        },
        "q2_best_month": {
            "month": str(best_month["InvoiceMonth"]),
            "revenue_gbp": round(float(best_month["Revenue"]), 2),
            "partial_month_not_counted": str(partial_month_row["InvoiceMonth"]),
            "partial_month_revenue_gbp": round(float(partial_month_row["Revenue"]), 2),
        },
        "q3_top_regions": [
            {
                "country": str(r["Country"]),
                "revenue_gbp": round(float(r["Revenue"]), 2),
                "share": round(float(r["Share of total revenue"]), 4),
            }
            for _, r in countries.head(5).iterrows()
        ],
        "q4_average_order_value_gbp": round(float(aov), 2),
        "q4_median_order_value_gbp": round(float(median_order), 2),
        "q5_customers": int(customers_total),
        "q5_repeat_buyers": int(repeat_count),
        "q5_repeat_share_customers": round(float(repeat_share_customers), 4),
        "q5_repeat_share_revenue": round(float(repeat_share_revenue), 4),
        "q5_top_repeat_buyers": [
            {
                "customer_id": int(r["CustomerID"]),
                "country": str(r["Country"]),
                "orders": int(r["Orders"]),
                "revenue_gbp": round(float(r["Revenue"]), 2),
            }
            for _, r in top_repeat.head(5).iterrows()
        ],
        "cleaning": clean_stats,
    }
    with open(OUT_JSON, "w") as fh:
        json.dump(summary, fh, indent=2)

    print(json.dumps(summary, indent=2))
    print(f"\nWrote {OUT_XLSX}")


if __name__ == "__main__":
    main()
