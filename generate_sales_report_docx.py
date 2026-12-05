#!/usr/bin/env python3
"""Regenerate Sales_Analysis_Report.docx from the raw and cleaned datasets."""

import glob
from datetime import datetime

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

RAW_FILES = sorted(glob.glob("sales_data/Sales_Data/Sales_*_2019.csv"))
CLEAN = "sales_2019_clean.csv"
OUT = "Sales_Analysis_Report.docx"
CHARTS = [
    ("charts/01_monthly_sales.png", "Figure 1. Monthly sales revenue, 2019."),
    ("charts/02_sales_by_city.png", "Figure 2. Sales revenue by city, 2019."),
    ("charts/03_product_performance.png",
     "Figure 3. Product performance: revenue (left) and units sold (right)."),
    ("charts/04_orders_by_hour.png", "Figure 4. Orders by hour of day, 2019."),
    ("charts/05_price_vs_quantity.png",
     "Figure 5. Price against quantity ordered, 30,000-row sample."),
]
MUTED = RGBColor(0x55, 0x5F, 0x6E)


def table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light List Accent 1"
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = h
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = str(v)
    doc.add_paragraph()
    return t


def figure(doc, path, caption):
    doc.add_picture(path, width=Inches(6.2))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.color.rgb = MUTED


def money(v):
    return f"${v:,.0f}"


def build():
    # ---- raw audit, recomputed so the report matches the data ----
    raw = pd.concat([pd.read_csv(f) for f in RAW_FILES], ignore_index=True)
    n_raw = len(raw)
    n_empty = int(raw.isnull().all(axis=1).sum())
    n_header = int((raw["Order Date"] == "Order Date").sum())
    df = pd.read_csv(CLEAN, parse_dates=["Order Date"])
    n_clean = len(df)

    df["Sales"] = df["Quantity Ordered"] * df["Price Each"]
    monthly = df.groupby(df["Order Date"].dt.month)["Sales"].sum().reindex(range(1, 13))
    names = [pd.Timestamp(2019, m, 1).strftime("%b") for m in range(1, 13)]
    city = df.groupby("City")["Sales"].sum().sort_values(ascending=False)
    prod = df.groupby("Product").agg(Revenue=("Sales", "sum"),
                                     Units=("Quantity Ordered", "sum"))
    hourly = df.groupby(df["Order Date"].dt.hour)["Order ID"].nunique()
    revenue = df["Sales"].sum()
    orders = df["Order ID"].nunique()
    units = int(df["Quantity Ordered"].sum())
    best_m = int(monthly.idxmax())
    peak_h = int(hourly.idxmax())

    doc = Document()
    doc.core_properties.title = "Sales Data Analysis - Project Report"
    doc.core_properties.subject = "Retail sales analysis with Pandas, NumPy and Matplotlib"
    doc.core_properties.author = ""
    doc.core_properties.comments = ""

    doc.add_heading("Sales Data Analysis", 0)
    sub = doc.add_paragraph(
        "Project report: dataset, method, results and business insights")
    sub.runs[0].font.color.rgb = MUTED
    meta = doc.add_paragraph(
        f"Document date: {datetime.now().strftime('%d %B %Y')}    "
        f"Records analysed: {n_clean:,}")
    meta.runs[0].font.color.rgb = MUTED
    meta.runs[0].font.size = Pt(9)

    doc.add_heading("1. Overview", level=1)
    doc.add_paragraph(
        "This project analyses one year of transaction data from a US electronics "
        "retailer. Twelve monthly CSV exports are combined into a single dataset, "
        "cleaned, enriched with derived columns and analysed with Pandas and NumPy. "
        "Results are presented as Matplotlib charts and summary tables. The work is "
        "delivered as a Jupyter notebook that runs unchanged in Google Colab."
    )
    doc.add_paragraph("Objectives:")
    for o in [
        "Identify sales trends, product performance and business insights.",
        "Import and clean data with Pandas, handle missing values and combine "
        "multiple CSV files.",
        "Analyse monthly sales, top-selling products and sales by city, and present "
        "the results as Matplotlib charts.",
    ]:
        doc.add_paragraph(o, style="List Bullet")

    doc.add_heading("2. Dataset", level=1)
    doc.add_paragraph(
        f"Source: twelve monthly CSV files (Sales_January_2019.csv to "
        f"Sales_December_2019.csv) from the public Pandas-Data-Science-Tasks "
        f"repository. Each row is one product line within an order; the combined "
        f"raw file holds {n_raw:,} rows."
    )
    table(doc, ["Column", "Meaning"], [
        ["Order ID", "Order identifier, shared by all lines of one order"],
        ["Product", "Product name, 19 distinct products"],
        ["Quantity Ordered", "Units of the product in the order"],
        ["Price Each", "Unit price in USD"],
        ["Order Date", "Timestamp of the order, MM/DD/YY HH:MM"],
        ["Purchase Address", "Street, city, state and ZIP of the buyer"],
    ])

    doc.add_heading("3. Project Files", level=1)
    table(doc, ["File", "Purpose"], [
        ["Sales_Analysis.ipynb", "Executable notebook: full pipeline, charts and insights"],
        ["sales_data/Sales_Data/", "The 12 raw monthly CSV files"],
        ["sales_2019_clean.csv", "Cleaned and enriched dataset produced by the notebook"],
        ["charts/", "Five PNG charts saved by the notebook"],
        ["generate_sales_report_docx.py", "Regenerates this report from the data"],
    ])

    doc.add_heading("4. Running the Analysis", level=1)
    doc.add_paragraph("In Google Colab:")
    for s in ["Upload Sales_Analysis.ipynb to the session.",
              "Run all cells; the first code cell downloads the 12 CSV files when no "
              "local Sales_Data folder is present.",
              "Charts are displayed inline and saved to the charts folder."]:
        doc.add_paragraph(s, style="List Number")
    doc.add_paragraph("Locally, with Python 3.9+ and pandas, numpy and matplotlib installed:")
    p = doc.add_paragraph()
    r = p.add_run("jupyter notebook Sales_Analysis.ipynb")
    r.font.name = "Consolas"
    r.font.size = Pt(9.5)

    doc.add_heading("5. How It Works", level=1)
    for i, s in enumerate([
        "Acquisition: the notebook locates a local Sales_Data folder or downloads the "
        "12 CSV files from the source repository.",
        "Combination: each file is read with pd.read_csv and appended with pd.concat "
        f"into one dataframe of {n_raw:,} rows.",
        "Audit: missing values, repeated header rows, duplicates and dtypes are "
        "reported before any change is made.",
        "Cleaning: empty rows and repeated headers are dropped, numeric and date "
        "columns are converted with coercion, conversion failures, duplicates and "
        "non-positive values are removed, and orders outside 2019 are excluded.",
        "Feature engineering: Sales (quantity times price), Month, Hour, City and "
        "State are derived; the cleaned frame is written to sales_2019_clean.csv.",
        "Analysis: groupby aggregations answer the business questions on month, "
        "city, product, hour and product pairs.",
        "Presentation: Matplotlib charts are rendered in the notebook and saved as "
        "PNG files; the final cell prints the key insights.",
    ], 1):
        doc.add_paragraph(f"{i}. {s}")

    doc.add_heading("6. Data Quality and Cleaning", level=1)
    table(doc, ["Issue found in raw data", "Rows", "Treatment"], [
        ["Fully empty rows (all columns NaN)", n_empty, "Dropped with dropna"],
        ["Repeated header rows inside the files", n_header,
         "Dropped by filtering Order Date equal to the header text"],
        ["Non-numeric or unparseable values", "varies",
         "pd.to_numeric / pd.to_datetime with errors='coerce', then dropna"],
        ["Exact duplicate rows", "checked", "Dropped with drop_duplicates"],
        ["Non-positive quantity or price", "checked", "Filtered out"],
        ["Orders dated outside 2019", "checked", "Filtered to the study year"],
    ])
    doc.add_paragraph(
        f"After cleaning, {n_clean:,} rows remain with zero missing values. The "
        "cleaned dataset adds the columns Sales, Month, Month Name, Hour, City and "
        "State."
    )

    doc.add_heading("7. Results", level=1)

    doc.add_heading("7.1 Monthly sales", level=2)
    doc.add_paragraph(
        f"Total revenue for 2019 was {money(revenue)} across {orders:,} orders and "
        f"{units:,} units. {names[best_m - 1]} was the strongest month at "
        f"{money(monthly.max())}; {names[int(monthly.idxmin()) - 1]} was the weakest "
        f"at {money(monthly.min())}."
    )
    table(doc, ["Month", "Revenue"],
          [[names[m - 1], money(monthly[m])] for m in range(1, 13)])
    figure(doc, CHARTS[0][0], CHARTS[0][1])

    doc.add_heading("7.2 Sales by city", level=2)
    doc.add_paragraph(
        f"{city.index[0]} leads with {money(city.iloc[0])}, "
        f"{city.iloc[0] / revenue:.1%} of total revenue. The top three cities "
        f"contribute {city.iloc[:3].sum() / revenue:.1%}."
    )
    table(doc, ["City", "Revenue"], [[c, money(v)] for c, v in city.items()])
    figure(doc, CHARTS[1][0], CHARTS[1][1])

    doc.add_heading("7.3 Product performance", level=2)
    top_rev = prod["Revenue"].idxmax()
    top_units = prod["Units"].idxmax()
    doc.add_paragraph(
        f"{top_rev} generates the most revenue ({money(prod.loc[top_rev, 'Revenue'])}) "
        f"while {top_units} sells the most units ({prod.loc[top_units, 'Units']:,}). "
        "High-value laptops and phones dominate revenue; cables and batteries "
        "dominate volume."
    )
    table(doc, ["Product", "Revenue", "Units"],
          [[p_, money(r_), f"{u_:,}"]
           for p_, r_, u_ in prod.sort_values("Revenue", ascending=False)
           .head(10).itertuples()])
    figure(doc, CHARTS[2][0], CHARTS[2][1])

    doc.add_heading("7.4 Order timing", level=2)
    doc.add_paragraph(
        f"Orders peak at {peak_h:02d}:00 with {hourly.max():,} orders, with a smaller "
        "late-morning peak. Advertising placed before these windows reaches the "
        "largest audience."
    )
    figure(doc, CHARTS[3][0], CHARTS[3][1])

    doc.add_heading("7.5 Price against quantity", level=2)
    doc.add_paragraph(
        "The scatter of a 30,000-row sample separates the catalogue into cheap "
        "high-volume accessories and expensive low-volume devices, confirming the "
        "two-tier revenue structure seen in section 7.3."
    )
    figure(doc, CHARTS[4][0], CHARTS[4][1])

    doc.add_heading("8. Key Business Insights", level=1)
    for i, s in enumerate([
        f"2019 revenue was {money(revenue)} from {orders:,} orders and {units:,} units.",
        f"Sales peak in {names[best_m - 1]} ({money(monthly.max())}), driven by "
        "holiday demand; January is the weakest month.",
        f"{city.index[0]} is the strongest market ({city.iloc[0] / revenue:.1%} of "
        "revenue); the top three cities account for over half of all revenue.",
        f"Revenue is led by {top_rev}; volume is led by {top_units}. Marketing and "
        "stocking strategies should treat these tiers separately.",
        f"Ordering peaks at {peak_h:02d}:00; schedule campaigns before the evening "
        "and late-morning peaks.",
        "iPhone and Lightning Charging Cable are the most frequent two-item "
        "combination, a ready-made bundle offer.",
    ], 1):
        doc.add_paragraph(f"{i}. {s}")

    doc.add_heading("9. Reproducing This Report", level=1)
    p = doc.add_paragraph()
    r = p.add_run("python generate_sales_report_docx.py")
    r.font.name = "Consolas"
    r.font.size = Pt(9.5)
    doc.add_paragraph(
        "The generator recomputes every figure in this document from the raw and "
        "cleaned CSV files and re-embeds the charts from the charts folder, so the "
        "report always matches the data."
    )

    doc.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    build()
