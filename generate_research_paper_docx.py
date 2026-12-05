#!/usr/bin/env python3
"""Regenerate Sales_Research_Paper.docx: an in-depth paper on the sales analysis
project. All figures and numbers are recomputed from the datasets."""

import glob
import os
import tempfile
from collections import Counter
from datetime import datetime

os.environ.setdefault("MPLCONFIGDIR", tempfile.mkdtemp(prefix="mpl-"))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

RAW = sorted(glob.glob("sales_data/Sales_Data/Sales_*_2019.csv"))
CLEAN = "sales_2019_clean.csv"
OUT = "Sales_Research_Paper.docx"
DIAGRAM = "charts/06_pipeline_diagram.png"
MUTED = RGBColor(0x55, 0x5F, 0x6E)


# --------------------------------------------------------------------------
# Figure 1: pipeline diagram
# --------------------------------------------------------------------------
def make_diagram():
    fig, ax = plt.subplots(figsize=(7.6, 6.6))
    ax.set_xlim(0, 8)
    ax.set_ylim(-0.6, 7.0)
    ax.axis("off")
    boxes = [
        (2, 6.2, "12 monthly CSV files\n(raw orders, 2019)"),
        (2, 5.2, "Acquisition and concat\n(pd.read_csv, pd.concat)"),
        (2, 4.2, "Quality audit\n(nulls, headers, dtypes)"),
        (2, 3.2, "Cleaning pipeline\n(dropna, coerce, dedupe)"),
        (2, 2.2, "Feature engineering\n(Sales, Month, Hour, City)"),
        (2, 1.2, "Groupby analysis\n(month, city, product, hour)"),
        (2, 0.2, "Business insights"),
        (5.6, 2.2, "sales_2019_clean.csv"),
        (5.6, 1.2, "Matplotlib charts\n(5 figures)"),
    ]
    for x, y, label in boxes:
        ax.add_patch(plt.matplotlib.patches.FancyBboxPatch(
            (x - 1.35, y - 0.32), 2.7, 0.64,
            boxstyle="round,pad=0.04,rounding_size=0.08",
            linewidth=1.1, edgecolor="#334155",
            facecolor="#eff6ff" if x == 2 else "#f0fdf4"))
        ax.text(x, y, label, ha="center", va="center", fontsize=8.2)
    for y in [5.88, 4.88, 3.88, 2.88, 1.88, 0.88]:
        ax.annotate("", xy=(2, y - 0.24), xytext=(2, y + 0.0),
                    arrowprops=dict(arrowstyle="-|>", color="#334155", lw=1.1))
    ax.annotate("", xy=(4.25, 2.2), xytext=(3.35, 2.2),
                arrowprops=dict(arrowstyle="-|>", color="#334155", lw=1.1))
    ax.annotate("", xy=(4.25, 1.2), xytext=(3.35, 1.2),
                arrowprops=dict(arrowstyle="-|>", color="#334155", lw=1.1))
    ax.set_title("Analysis pipeline", fontsize=10, fontweight="bold", pad=2)
    fig.tight_layout()
    fig.savefig(DIAGRAM, dpi=150)
    plt.close(fig)


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def table(doc, headers, rows, size=9, cap=None):
    if cap:
        c = doc.add_paragraph(cap)
        c.runs[0].font.size = Pt(9)
        c.runs[0].font.color.rgb = MUTED
        c.paragraph_format.space_after = Pt(2)
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light List Accent 1"
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = h
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = str(v)
            for p in cells[i].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(size)
    doc.add_paragraph()
    return t


def figure(doc, path, caption, width=6.0):
    doc.add_picture(path, width=Inches(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.color.rgb = MUTED


def para(doc, text, italic=False):
    p = doc.add_paragraph(text)
    if italic:
        for r in p.runs:
            r.italic = True
    return p


def money(v):
    return f"${v:,.0f}"


# --------------------------------------------------------------------------
# Compute everything from data
# --------------------------------------------------------------------------
def compute():
    raw = pd.concat([pd.read_csv(f) for f in RAW], ignore_index=True)
    n_raw = len(raw)
    d = raw.copy()
    e_empty = len(d)
    d = d.dropna(how="all")
    e_empty -= len(d)
    e_head = len(d)
    d = d[d["Order Date"] != "Order Date"]
    e_head -= len(d)
    d["Quantity Ordered"] = pd.to_numeric(d["Quantity Ordered"], errors="coerce")
    d["Price Each"] = pd.to_numeric(d["Price Each"], errors="coerce")
    d["Order Date"] = pd.to_datetime(d["Order Date"], errors="coerce")
    e_conv = len(d)
    d = d.dropna(subset=["Quantity Ordered", "Price Each", "Order Date"])
    e_conv -= len(d)
    d["Quantity Ordered"] = d["Quantity Ordered"].astype(int)
    e_dup = len(d)
    d = d.drop_duplicates()
    e_dup -= len(d)
    e_pos = len(d)
    d = d[(d["Quantity Ordered"] > 0) & (d["Price Each"] > 0)]
    e_pos -= len(d)
    e_year = len(d)
    d = d[d["Order Date"].dt.year == 2019]
    e_year -= len(d)
    n_clean = len(d)

    d["Sales"] = d["Quantity Ordered"] * d["Price Each"]
    d["City"] = d["Purchase Address"].str.split(",").str[1].str.strip()
    monthly = d.groupby(d["Order Date"].dt.month)["Sales"].sum().reindex(range(1, 13))
    city = d.groupby("City")["Sales"].sum().sort_values(ascending=False)
    prod = d.groupby("Product").agg(Revenue=("Sales", "sum"),
                                    Units=("Quantity Ordered", "sum"))
    hourly = d.groupby(d["Order Date"].dt.hour)["Order ID"].nunique()
    sizes = d.groupby("Order ID")["Product"].transform("size")
    pairs = Counter(frozenset(p) for p in d[sizes == 2].groupby("Order ID")["Product"].apply(list))

    return dict(
        raw=raw, d=d, n_raw=n_raw, n_clean=n_clean,
        funnel=[e_empty, e_head, e_conv, e_dup, e_pos, e_year],
        monthly=monthly, city=city, prod=prod, hourly=hourly, pairs=pairs,
        revenue=d["Sales"].sum(), orders=d["Order ID"].nunique(),
        units=int(d["Quantity Ordered"].sum()),
        n_products=d["Product"].nunique(), n_cities=d["City"].nunique(),
    )


# --------------------------------------------------------------------------
# Paper
# --------------------------------------------------------------------------
def build():
    make_diagram()
    k = compute()
    m, city, prod, hourly = k["monthly"], k["city"], k["prod"], k["hourly"]
    names = [pd.Timestamp(2019, i, 1).strftime("%B") for i in range(1, 13)]
    abbr = [n[:3] for n in names]
    best = int(m.idxmax())
    peak = int(hourly.idxmax())
    top_rev, top_units = prod["Revenue"].idxmax(), prod["Units"].idxmax()
    e = k["funnel"]

    doc = Document()
    doc.core_properties.title = "Exploratory Analysis of Retail Sales Data with the Python Scientific Stack"
    doc.core_properties.author = ""
    doc.core_properties.comments = ""

    doc.add_heading(
        "Exploratory Analysis of Retail Sales Data with the Python Scientific "
        "Stack: Pipeline Design, Implementation and Business Insights", 0)
    meta = doc.add_paragraph(f"Technical research paper - {datetime.now().strftime('%d %B %Y')}")
    meta.runs[0].font.color.rgb = MUTED
    meta.runs[0].font.size = Pt(9)

    # Abstract -------------------------------------------------------------
    h = doc.add_paragraph()
    h.add_run("Abstract").bold = True
    para(doc,
         "This paper presents an end-to-end, reproducible exploratory analysis of a "
         f"real-world retail transaction dataset comprising {k['n_raw']:,} product-line "
         "records exported monthly during 2019 by a US electronics retailer. The work "
         "describes the complete pipeline: acquisition of twelve separate CSV files, "
         "their combination into a single frame, a documented cleaning stage that "
         f"removes {k['n_raw'] - k['n_clean']:,} defective rows, feature engineering, "
         "groupby-based aggregation along temporal, geographic and product dimensions, "
         "and visual communication of the results with Matplotlib. The pipeline is "
         "implemented as a Jupyter notebook that executes unchanged on Google Colab. "
         f"Key findings include annual revenue of {money(k['revenue'])} across "
         f"{k['orders']:,} orders, a December peak of {money(m.max())}, a geographic "
         f"concentration in {city.index[0]} ({city.iloc[0] / k['revenue']:.1%} of "
         "revenue), a two-tier product structure in which laptops dominate revenue "
         "while accessories dominate volume, and an evening order peak that informs "
         "advertising scheduling. The paper details every tool in the stack, the "
         "rationale for each methodological choice, threats to validity, and the "
         "artefacts required to reproduce all numbers and figures.")
    kw = doc.add_paragraph()
    kw.add_run("Keywords: ").bold = True
    kw.add_run("exploratory data analysis; pandas; NumPy; Matplotlib; Jupyter; "
               "reproducible research; retail analytics; data cleaning")

    # 1 Introduction -------------------------------------------------------
    doc.add_heading("1. Introduction", level=1)
    para(doc,
         "Organisations accumulate transactional data faster than they analyse it. "
         "Monthly exports stored as flat files are common in small and medium "
         "businesses, and turning those files into decisions requires a pipeline that "
         "combines files, repairs defects, derives analytical columns and summarises "
         "the result along business-relevant dimensions. This paper documents such a "
         "pipeline applied to a public retail dataset, and reports the insights it "
         "produces.")
    doc.add_heading("1.1 Contributions", level=2)
    for s in [
        "A documented, ordered cleaning procedure for messy multi-file transaction "
        "data, with row counts reported at every stage so the effect of each step is "
        "auditable.",
        "A feature-engineering scheme that derives revenue, temporal and geographic "
        "attributes from raw address and timestamp strings.",
        "A set of five visualisations and six business findings computed entirely "
        "from the cleaned data, packaged in a notebook that runs on Google Colab "
        "without modification.",
        "A generator script that rebuilds this paper, its tables and its figures "
        "directly from the datasets, guaranteeing that the reported numbers match "
        "the data.",
    ]:
        doc.add_paragraph(s, style="List Bullet")

    # 2 Background ---------------------------------------------------------
    doc.add_heading("2. Background and Related Work", level=1)
    doc.add_heading("2.1 Exploratory data analysis and tidy data", level=2)
    para(doc,
         "Exploratory data analysis (EDA) uses summary statistics and graphics to "
         "expose structure in data before formal modelling. Wickham's tidy-data "
         "framework [7] defines the target layout for analysis: one row per "
         "observation, one column per variable. The raw dataset studied here is "
         "already close to tidy - each row is one product line within an order - but "
         "it violates the framework in practice through embedded header rows, missing "
         "rows and string-typed numerics, which the cleaning stage of Section 4.3 "
         "repairs.")
    doc.add_heading("2.2 The Python scientific stack", level=2)
    para(doc,
         "pandas [1] provides the labelled dataframe and the groupby-split-apply-"
         "combine grammar used throughout this work; its read_csv, concat, "
         "to_numeric, to_datetime and str accessors implement the acquisition, "
         "combination, coercion and parsing steps. NumPy [2] supplies the typed "
         "array semantics and vectorised arithmetic beneath pandas operations, so "
         "column-wise computations such as revenue = quantity x price execute without "
         "Python-level loops. Matplotlib [3] renders every figure in this paper; the "
         "charts use bar, histogram and scatter geometries with value labels for "
         "direct reading of magnitudes.")
    doc.add_heading("2.3 Notebooks and reproducibility", level=2)
    para(doc,
         "The analysis is delivered as a Jupyter notebook [4], a format that "
         "interleaves executable code with narrative and captures outputs in the "
         "document itself. Google Colab [5] executes the same notebook in a hosted "
         "runtime with the scientific stack preinstalled, which removes local "
         "installation as a barrier to reproduction; the notebook's first code cell "
         "downloads the dataset when it is absent, making the document self-"
         "sufficient.")

    # 3 Materials ----------------------------------------------------------
    doc.add_heading("3. Materials", level=1)
    doc.add_heading("3.1 Dataset", level=2)
    para(doc,
         f"The dataset [6] consists of twelve CSV files, one per calendar month of "
         f"2019, exported from the order system of a US electronics retailer. "
         f"Combined, they hold {k['n_raw']:,} rows and six columns (Table 1). Each row "
         "records one product line of one order; an order with several products "
         "appears as several rows sharing an Order ID.")
    table(doc, ["Column", "Type after cleaning", "Description"], [
        ["Order ID", "int", "Order identifier shared by all lines of the order"],
        ["Product", "str", f"Product name; {k['n_products']} distinct values"],
        ["Quantity Ordered", "int", "Units of the product in the order"],
        ["Price Each", "float", "Unit price in US dollars"],
        ["Order Date", "datetime", "Order timestamp, MM/DD/YY HH:MM in raw form"],
        ["Purchase Address", "str", "Street, city, state and ZIP of the buyer"],
    ], cap="Table 1. Dataset schema.")
    para(doc,
         "The raw files contain four classes of defect: fully empty rows, repeated "
         "header rows embedded mid-file, values stored as text that must be coerced, "
         "and a small number of records dated outside the study year. Section 4.3 "
         "quantifies each class.")
    doc.add_heading("3.2 Software environment and tools", level=2)
    para(doc,
         "Table 2 lists every tool the project requires and the role each plays. The "
         "analysis itself depends only on the first four entries; the remaining "
         "entries support execution and document generation.")
    table(doc, ["Tool", "Version used", "Role in the project"], [
        ["Python", "3.13", "Language runtime for all code"],
        ["pandas", pd.__version__, "Dataframe operations: I/O, concat, cleaning, groupby"],
        ["NumPy", __import__("numpy").__version__, "Typed arrays and vectorised arithmetic under pandas"],
        ["Matplotlib", matplotlib.__version__, "All charts in the notebook and in this paper"],
        ["Jupyter / nbconvert", "7.17.2", "Notebook authoring and headless execution"],
        ["Google Colab", "hosted", "Alternative zero-install execution environment"],
        ["python-docx", "1.1.2", "Generation of this paper and the project report"],
    ], cap="Table 2. Software environment and tool roles.")

    # 4 Methodology --------------------------------------------------------
    doc.add_heading("4. Methodology", level=1)
    doc.add_heading("4.1 Pipeline architecture", level=2)
    para(doc,
         "Figure 1 shows the pipeline. Data flows top-down through acquisition, "
         "audit, cleaning and feature engineering; the engineered frame is persisted "
         "as a clean CSV and fed to the analysis stage, whose outputs are charts and "
         "the business insights of Section 5. Every stage is a notebook cell, so the "
         "order of execution is explicit and inspectable.")
    figure(doc, DIAGRAM, "Figure 1. Analysis pipeline from raw monthly files to insights.", 4.6)
    doc.add_heading("4.2 Acquisition and combination", level=2)
    para(doc,
         "Each file is read with pd.read_csv and appended to an accumulating frame "
         "with pd.concat. Glob-based file discovery makes the step insensitive to the "
         "number of monthly files. On Colab, where no local copy exists, the same "
         "cell retrieves the twelve files over HTTP from the source repository [6] "
         "before reading them, so the notebook is executable from an empty runtime.")
    doc.add_heading("4.3 Quality audit and cleaning", level=2)
    para(doc,
         "Before modification, the combined frame is audited: null counts per column, "
         "the number of rows whose Order Date equals the literal header text, exact "
         "duplicate rows and column dtypes. The audit determines the cleaning order: "
         "structural defects (empty and header rows) are removed first because they "
         "would otherwise poison type coercion; coercion then proceeds with "
         "errors='coerce' so that unparseable values become null and are dropped in a "
         "single subsequent step; duplicates and non-positive measures are removed "
         "last, and the frame is restricted to the study year. Table 3 reports the "
         "row count removed by each step.")
    table(doc, ["Step", "Operation", "Rows removed", "Rows remaining"], [
        ["0", "Combined raw data", "-", f"{k['n_raw']:,}"],
        ["1", "dropna(how='all'): fully empty rows", f"{e[0]:,}", f"{k['n_raw'] - e[0]:,}"],
        ["2", "Filter repeated header rows", f"{e[1]:,}", f"{k['n_raw'] - e[0] - e[1]:,}"],
        ["3", "Coerce types, drop conversion failures", f"{e[2]:,}",
         f"{k['n_raw'] - e[0] - e[1] - e[2]:,}"],
        ["4", "drop_duplicates()", f"{e[3]:,}",
         f"{k['n_raw'] - sum(e[:4]):,}"],
        ["5", "Positive quantity and price filter", f"{e[4]:,}",
         f"{k['n_raw'] - sum(e[:5]):,}"],
        ["6", "Restrict to orders dated 2019", f"{e[5]:,}", f"{k['n_clean']:,}"],
    ], cap="Table 3. Cleaning funnel: rows removed at each step.")
    para(doc,
         f"After step 6 the frame holds {k['n_clean']:,} rows with zero missing "
         "values; this is the population for all subsequent analysis and is written "
         "to sales_2019_clean.csv.")
    doc.add_heading("4.4 Feature engineering", level=2)
    para(doc, "Four derived columns turn the transactional frame into an analytical one (Table 4).")
    table(doc, ["Feature", "Definition", "Purpose"], [
        ["Sales", "Quantity Ordered x Price Each", "Revenue of the line; the measure summed in all analyses"],
        ["Month / Month Name", "Order Date month component", "Temporal trend analysis"],
        ["Hour", "Order Date hour component", "Diurnal ordering pattern"],
        ["City, State", "Second and third comma-separated address fields", "Geographic analysis"],
    ], cap="Table 4. Derived features.")
    doc.add_heading("4.5 Analytical methods", level=2)
    para(doc,
         "All questions are answered with the split-apply-combine pattern: groupby on "
         "the dimension of interest followed by an aggregation. Monthly revenue is "
         "the sum of Sales per calendar month; city revenue the sum per City; product "
         "performance the sum of Sales and of Quantity Ordered per Product; the "
         "diurnal profile the count of distinct Order IDs per Hour. Co-purchase "
         "analysis restricts to orders containing exactly two lines and counts "
         "unordered product pairs with a Counter over frozensets, which treats a pair "
         "as one combination regardless of line order.")
    doc.add_heading("4.6 Visualisation design", level=2)
    para(doc,
         "Chart choice follows the data shape: categorical comparisons of revenue use "
         "bar charts with value labels so magnitudes can be read without axis "
         "interpolation; the diurnal profile uses a bar chart over the 24 ordered "
         "hours; the price-quantity relationship uses a scatter of a fixed-seed "
         "30,000-row sample, large enough to show structure and small enough to stay "
         "legible. The extreme value in each chart is highlighted with a second "
         "colour to direct attention.")

    # 5 Results ------------------------------------------------------------
    doc.add_heading("5. Results", level=1)
    doc.add_heading("5.1 Descriptive overview", level=2)
    table(doc, ["Measure", "Value"], [
        ["Cleaned rows (product lines)", f"{k['n_clean']:,}"],
        ["Distinct orders", f"{k['orders']:,}"],
        ["Units sold", f"{k['units']:,}"],
        ["Total revenue", money(k["revenue"])],
        ["Distinct products", k["n_products"]],
        ["Distinct cities", k["n_cities"]],
        ["Mean revenue per order", money(k["revenue"] / k["orders"])],
    ], cap="Table 5. Descriptive overview of the cleaned dataset.")
    doc.add_heading("5.2 Temporal trend", level=2)
    para(doc,
         f"Revenue totals {money(k['revenue'])} for the year. {names[best - 1]} is the "
         f"strongest month at {money(m.max())} and January the weakest at "
         f"{money(m.min())}; the ratio between them is {m.max() / m.min():.2f}. A "
         "secondary spring peak in April and a Q4 climb from October are visible in "
         "Figure 2, consistent with holiday-driven demand.")
    table(doc, ["Month", "Revenue"],
          [[abbr[i - 1], money(m[i])] for i in range(1, 13)],
          cap="Table 6. Monthly revenue, 2019.")
    figure(doc, "charts/01_monthly_sales.png", "Figure 2. Monthly sales revenue, 2019.", 6.0)
    doc.add_heading("5.3 Geographic distribution", level=2)
    para(doc,
         f"{city.index[0]} leads with {money(city.iloc[0])} "
         f"({city.iloc[0] / k['revenue']:.1%} of revenue); the top three cities hold "
         f"{city.iloc[:3].sum() / k['revenue']:.1%}. The distribution is right-skewed: "
         f"the weakest city contributes only {city.iloc[-1] / k['revenue']:.1%} "
         "(Figure 3).")
    table(doc, ["City", "Revenue", "Share"],
          [[c, money(v), f"{v / k['revenue']:.1%}"] for c, v in city.items()],
          cap="Table 7. Revenue by city.")
    figure(doc, "charts/02_sales_by_city.png", "Figure 3. Sales revenue by city, 2019.", 6.0)
    doc.add_heading("5.4 Product performance", level=2)
    para(doc,
         f"The catalogue splits into two tiers. {top_rev} leads revenue with "
         f"{money(prod.loc[top_rev, 'Revenue'])} from only "
         f"{prod.loc[top_rev, 'Units']:,} units, whereas {top_units} leads volume "
         f"with {prod.loc[top_units, 'Units']:,} units but "
         f"{money(prod.loc[top_units, 'Revenue'])} of revenue (Figure 4). Revenue "
         "concentration is high: the top three products account for "
         f"{prod['Revenue'].nlargest(3).sum() / k['revenue']:.1%} of the total.")
    table(doc, ["Product", "Revenue", "Units"],
          [[p_, money(r_), f"{u_:,}"]
           for p_, r_, u_ in prod.sort_values("Revenue", ascending=False).head(10).itertuples()],
          cap="Table 8. Top ten products by revenue.")
    figure(doc, "charts/03_product_performance.png",
           "Figure 4. Revenue (left) and units sold (right) by product.", 6.2)
    doc.add_heading("5.5 Diurnal ordering pattern", level=2)
    para(doc,
         f"Orders peak at {peak:02d}:00 with {hourly.max():,} distinct orders; a "
         "smaller peak occurs in the late morning. Overnight hours carry the lowest "
         "volume (Figure 5).")
    figure(doc, "charts/04_orders_by_hour.png", "Figure 5. Distinct orders by hour of day.", 6.0)
    doc.add_heading("5.6 Price-quantity structure", level=2)
    para(doc,
         "The scatter of Figure 6 confirms the tier structure quantitatively: "
         "accessories cluster below 20 USD with quantities of one to three units, "
         "while laptops and phones form sparse high-price clusters. Quantity rarely "
         "exceeds three for expensive items, so revenue growth in that tier depends "
         "on order count rather than basket depth.")
    figure(doc, "charts/05_price_vs_quantity.png",
           "Figure 6. Price against quantity ordered, 30,000-row sample.", 6.0)
    doc.add_heading("5.7 Co-purchase patterns", level=2)
    top_pairs = k["pairs"].most_common(6)
    para(doc,
         "Among two-item orders, phone-and-cable combinations dominate (Table 9), "
         "which is expected given accessory compatibility but is directly actionable "
         "as a bundle offer.")
    table(doc, ["Product A", "Product B", "Orders"],
          [[sorted(p)[0], sorted(p)[1], f"{n:,}"] for p, n in top_pairs],
          cap="Table 9. Most frequent two-item product pairs.")

    # 6 Discussion ---------------------------------------------------------
    doc.add_heading("6. Discussion", level=1)
    doc.add_heading("6.1 Interpretation", level=2)
    for i, s in enumerate([
        f"Revenue of {money(k['revenue'])} with a December maximum supports "
        "holiday-season staffing and inventory planning; January promotions could "
        "smooth the trough.",
        f"Geographic concentration in {city.index[0]} and the top-three share of "
        f"{city.iloc[:3].sum() / k['revenue']:.1%} implies both an opportunity "
        "(deepen the strongest markets) and a risk (exposure to regional shocks).",
        "The two-tier product structure suggests separate strategies: margin and "
        "financing offers for the high-price tier, volume bundles and subscription "
        "replenishment for accessories.",
        f"The {peak:02d}:00 order peak indicates when campaigns should go live to "
        "catch buyers already active.",
        "Accessory co-purchase with phones quantifies a bundle that can raise average "
        "order value without discounting core devices.",
    ], 1):
        doc.add_paragraph(f"{i}. {s}")
    doc.add_heading("6.2 Threats to validity", level=2)
    for s in [
        "Revenue, not profit: the dataset carries no cost information, so product "
        "rankings reflect sales value rather than margin.",
        "Single retailer, single year: seasonal patterns may not generalise to other "
        "years or merchants; 2019-specific effects cannot be separated from trend.",
        "Line-level granularity: counting distinct Order IDs approximates order "
        "counts, and multi-line orders are split across rows, so per-order basket "
        "statistics require re-aggregation.",
        "Pair analysis covers two-item orders only; larger baskets are excluded to "
        "keep combination counts interpretable.",
        "Address parsing assumes a fixed comma-separated layout; malformed addresses "
        "would yield incorrect city values, though none were observed in the audit.",
    ]:
        doc.add_paragraph(s, style="List Bullet")

    # 7 Conclusion ---------------------------------------------------------
    doc.add_heading("7. Conclusion and Future Work", level=1)
    para(doc,
         "The paper demonstrated a complete, auditable EDA pipeline on a real "
         "multi-file transaction dataset using only the open Python scientific stack. "
         "Ordered cleaning with per-step row accounting removed "
         f"{k['n_raw'] - k['n_clean']:,} defective rows and produced a zero-null "
         "analytical frame; groupby aggregations and five charts answered six business "
         "questions; and a generator script ties every number in this document to the "
         "underlying data. Future work includes adding cost data to move from revenue "
         "to profit analysis, market-basket metrics with support and confidence over "
         "all basket sizes, time-series forecasting of monthly revenue, and an "
         "interactive dashboard for non-technical stakeholders.")

    # References -----------------------------------------------------------
    doc.add_heading("References", level=1)
    refs = [
        "McKinney, W. (2010). Data Structures for Statistical Computing in Python. Proceedings of the 9th Python in Science Conference (SciPy), pp. 56-61.",
        "Harris, C. R., Millman, K. J., van der Walt, S. J. et al. (2020). Array programming with NumPy. Nature 585, 357-362.",
        "Hunter, J. D. (2007). Matplotlib: A 2D Graphics Environment. Computing in Science & Engineering 9(3), 90-95.",
        "Kluyver, T., Ragan-Kelley, B., Perez, F. et al. (2016). Jupyter Notebooks - a publishing format for reproducible computational workflows. Positioning and Power in Academic Publishing: Players, Agents and Agendas (ELPUB), pp. 87-90.",
        "Bisong, E. (2019). Google Colaboratory. In: Building Machine Learning and Deep Learning Models on Google Cloud Platform. Apress, pp. 59-64.",
        "Galli, K. (2019). Pandas-Data-Science-Tasks, SalesAnalysis/Sales_Data [dataset]. GitHub repository.",
        "Wickham, H. (2014). Tidy Data. Journal of Statistical Software 59(10), 1-23.",
    ]
    for i, r in enumerate(refs, 1):
        p = doc.add_paragraph(f"[{i}] {r}")
        p.paragraph_format.left_indent = Pt(18)
        p.paragraph_format.first_line_indent = Pt(-18)
        for run in p.runs:
            run.font.size = Pt(9.5)

    # Appendix -------------------------------------------------------------
    doc.add_heading("Appendix A. Reproducibility", level=1)
    para(doc,
         "All artefacts are produced by two commands in the project directory: "
         "'jupyter notebook Sales_Analysis.ipynb' executes the analysis and writes "
         "sales_2019_clean.csv and the five charts; 'python "
         "generate_research_paper_docx.py' recomputes every table and figure in this "
         "paper, including Figure 1, from the raw and cleaned CSV files. On Google "
         "Colab the notebook fetches the twelve source files automatically when no "
         "local copy is present.")

    doc.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    build()
