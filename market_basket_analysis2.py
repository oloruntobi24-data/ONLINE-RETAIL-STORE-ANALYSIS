# ============================================================
#  Market Basket Analysis – Student-Friendly Version
#  Online Retail Dataset
# ============================================================
#
#  WHAT THIS SCRIPT DOES (in plain English):
#  Phase 1 – Load the data and fix quality problems
#  Phase 2 – Organise data into clean, related tables
#  Phase 3 – Calculate business metrics (revenue, averages, etc.)
#  Phase 4 – Group customers by how good/risky they are (RFM)
#  Phase 5 – Find which products are bought together
#  Phase 6 – Draw charts to tell the story
#  Phase 7 – Write out business recommendations
#
#  HOW TO RUN:
#  1. Put Online_Retail.xlsx in the same folder as this file
#  2. Run:  python market_basket_analysis_students.py
# ============================================================

import warnings
warnings.filterwarnings("ignore")   # hide unhelpful warning messages

import pandas as pd                 # for working with tables (DataFrames)
import matplotlib.pyplot as plt    # for drawing charts
import seaborn as sns              # for nicer-looking charts
from itertools import combinations  # helps us pair up products
from collections import Counter     # helps us count things

# --- Chart settings (you don't need to change these) ---
sns.set_theme(style="whitegrid")
plt.rcParams["figure.dpi"] = 110

# Colour shortcuts so we don't repeat hex codes everywhere
BLUE   = "#2563EB"
GREEN  = "#10B981"
ORANGE = "#F59E0B"
RED    = "#EF4444"
GREY   = "#94A3B8"

FILE_PATH = "Online_Retail.xlsx"   # <-- change this if your file is somewhere else


# ============================================================
#  PHASE 1 – LOAD & CLEAN THE DATA
# ============================================================
print("=" * 55)
print("PHASE 1: Load & Clean the Data")
print("=" * 55)

# ── Step 1: Read the Excel file into a DataFrame ──────────────
# A DataFrame is like a spreadsheet table inside Python.
print("\nStep 1: Loading the Excel file …")
raw = pd.read_excel(FILE_PATH, sheet_name="Online Retail")
print(f"  Loaded {raw.shape[0]:,} rows and {raw.shape[1]} columns")

# ── Step 2: Look for missing values ───────────────────────────
# Missing values are cells with no data (NaN).
# We need to know where they are before we can fix them.
print("\nStep 2: Checking for missing values …")
missing = raw.isnull().sum()          # count blanks in each column
missing = missing[missing > 0]        # only show columns that have blanks
print(missing.to_string())

# ── Step 3: Remove cancellation rows ──────────────────────────
# Cancelled orders start with the letter 'C' (e.g. C536379).
# We don't want these to inflate our revenue numbers.
print("\nStep 3: Removing cancellations (InvoiceNo starts with 'C') …")
raw["InvoiceNo"] = raw["InvoiceNo"].astype(str)          # make sure it's text
is_cancellation  = raw["InvoiceNo"].str.startswith("C")  # True/False for each row
print(f"  Found {is_cancellation.sum():,} cancellation rows — removing them")

# ── Step 4: Remove rows with bad/missing data ─────────────────
# We also remove:
#   - rows where CustomerID is blank (we can't track anonymous buyers)
#   - rows where Quantity is 0 or negative (returns or errors)
#   - rows where UnitPrice is 0 or negative (free or bad data)
print("\nStep 4: Removing rows with bad or missing data …")
admin_codes = ["POST", "D", "M", "BANK CHARGES", "PADS", "DOT", "CRUK", "C2"]
is_admin    = raw["StockCode"].str.upper().isin(admin_codes)   # non-product rows

clean = raw.copy()
clean = clean[~is_cancellation]              # remove cancellations
clean = clean[~is_admin]                     # remove admin/non-product rows
clean = clean[clean["Quantity"]  > 0]        # keep only positive quantities
clean = clean[clean["UnitPrice"] > 0]        # keep only positive prices
clean = clean[clean["CustomerID"].notnull()] # keep only rows with a customer ID

print(f"  Clean dataset: {clean.shape[0]:,} rows remain (was {raw.shape[0]:,})")

# ── Step 5: Fix data types & add helper columns ───────────────
# Python needs dates stored as real dates (not plain text).
# We also extract Year, Month, etc. so we can group by them later.
print("\nStep 5: Fixing data types and extracting date parts …")
clean["InvoiceDate"] = pd.to_datetime(clean["InvoiceDate"])
clean["Year"]        = clean["InvoiceDate"].dt.year
clean["Month"]       = clean["InvoiceDate"].dt.month
clean["MonthName"]   = clean["InvoiceDate"].dt.strftime("%b")   # e.g. "Jan"
clean["Quarter"]     = clean["InvoiceDate"].dt.quarter
clean["WeekDay"]     = clean["InvoiceDate"].dt.day_name()        # e.g. "Monday"

# CustomerID should be text, not a number — we never add customer IDs together!
clean["CustomerID"]  = clean["CustomerID"].astype(int).astype(str)

# Clean up product descriptions (remove spaces, make all caps)
clean["Description"] = clean["Description"].str.strip().str.upper()

# Revenue = how much money each line made
clean["Revenue"] = clean["Quantity"] * clean["UnitPrice"]

print(f"  Date range: {clean['InvoiceDate'].min().date()} → {clean['InvoiceDate'].max().date()}")
print(f"  Unique customers : {clean['CustomerID'].nunique():,}")
print(f"  Unique products  : {clean['StockCode'].nunique():,}")
print(f"  Unique invoices  : {clean['InvoiceNo'].nunique():,}")


# ============================================================
#  PHASE 2 – ORGANISE DATA INTO SEPARATE TABLES (STAR SCHEMA)
# ============================================================
# Instead of one giant flat file, we split data into:
#   - A FACT table  → the actual transactions (what happened)
#   - DIMENSION tables → who, what, and when details
# This is the same idea as a relational database.
# ============================================================
print("\n" + "=" * 55)
print("PHASE 2: Organise Into Separate Tables")
print("=" * 55)

# ── Fact Table: one row per line item sold ────────────────────
fact = clean[["InvoiceNo", "CustomerID", "StockCode",
              "InvoiceDate", "Quantity", "UnitPrice", "Revenue", "Country"]].copy()

# ── Dimension: Customer ───────────────────────────────────────
# One row per customer — summary of their history
dim_customer = clean.groupby("CustomerID").agg(
    Country        = ("Country",     "first"),     # where they're from
    First_Purchase = ("InvoiceDate", "min"),        # their very first order date
    Last_Purchase  = ("InvoiceDate", "max"),        # most recent order date
    Total_Orders   = ("InvoiceNo",   "nunique"),    # how many distinct orders
    Total_Spend    = ("Revenue",     "sum"),        # total £ spent
).reset_index()

# ── Dimension: Product ────────────────────────────────────────
# One row per product — summary of what it is and how it sells
dim_product = clean.groupby("StockCode").agg(
    Description   = ("Description", "first"),
    Avg_Price     = ("UnitPrice",   "mean"),
    Total_Sold    = ("Quantity",    "sum"),
    Times_Ordered = ("InvoiceNo",  "nunique"),
).reset_index()
dim_product["Avg_Price"] = dim_product["Avg_Price"].round(2)

# ── Dimension: Calendar ───────────────────────────────────────
# Every single date in our dataset, with helpful labels
all_dates    = pd.date_range(clean["InvoiceDate"].min(), clean["InvoiceDate"].max())
dim_calendar = pd.DataFrame({"Date": all_dates})
dim_calendar["Year"]      = dim_calendar["Date"].dt.year
dim_calendar["Month"]     = dim_calendar["Date"].dt.month
dim_calendar["MonthName"] = dim_calendar["Date"].dt.strftime("%b")
dim_calendar["Quarter"]   = dim_calendar["Date"].dt.quarter
dim_calendar["DayOfWeek"] = dim_calendar["Date"].dt.day_name()
dim_calendar["IsWeekend"] = dim_calendar["Date"].dt.dayofweek >= 5   # Sat=5, Sun=6

print(f"\n  fact (transactions) : {fact.shape[0]:,} rows")
print(f"  dim_customer        : {dim_customer.shape[0]:,} rows")
print(f"  dim_product         : {dim_product.shape[0]:,} rows")
print(f"  dim_calendar        : {dim_calendar.shape[0]:,} rows")

print("""
  How the tables link together (Star Schema):

       dim_customer         dim_product
     [CustomerID PK]      [StockCode PK]
           |  1               1  |
           |                     |
           └──── fact ───────────┘
            [CustomerID FK]
            [StockCode FK]
            [InvoiceDate FK]
                   |
                   | 1
             dim_calendar
              [Date PK]

  PK = Primary Key (unique ID for that table)
  FK = Foreign Key (links back to a dimension table)
""")


# ============================================================
#  PHASE 3 – CALCULATE KEY BUSINESS METRICS
# ============================================================
print("=" * 55)
print("PHASE 3: Key Business Metrics")
print("=" * 55)

# ── Headline KPIs ─────────────────────────────────────────────
total_revenue   = clean["Revenue"].sum()
total_orders    = clean["InvoiceNo"].nunique()
total_customers = clean["CustomerID"].nunique()
avg_order_value = total_revenue / total_orders   # AOV

print(f"\n  Total Revenue    : £{total_revenue:>12,.2f}")
print(f"  Total Orders     : {total_orders:>12,}")
print(f"  Unique Customers : {total_customers:>12,}")
print(f"  Avg Order Value  : £{avg_order_value:>12,.2f}")

# ── Descriptive stats ─────────────────────────────────────────
# These help us understand the spread of prices and quantities.
# Mean = average. Median = middle value. Std = how spread out values are.
print("\n  Unit Price statistics:")
print(clean["UnitPrice"].describe().round(2).to_string())

print("\n  Quantity statistics:")
print(clean["Quantity"].describe().round(2).to_string())

# ── Monthly revenue (for time-series charts) ──────────────────
monthly = clean.groupby(["Year", "Month"]).agg(
    Revenue   = ("Revenue",    "sum"),
    Orders    = ("InvoiceNo",  "nunique"),
    Customers = ("CustomerID", "nunique"),
).reset_index()

# Turn Year + Month into a proper date so charts draw correctly
monthly["Period"] = pd.to_datetime(
    monthly["Year"].astype(str) + "-" + monthly["Month"].astype(str) + "-01"
)
monthly["AOV"]     = monthly["Revenue"] / monthly["Orders"]
monthly["MoM_pct"] = monthly["Revenue"].pct_change() * 100  # month-over-month %


# ============================================================
#  PHASE 4 – RFM CUSTOMER SEGMENTATION
# ============================================================
# RFM stands for:
#   R = Recency   → how recently did they buy? (lower days = better)
#   F = Frequency → how many times have they ordered? (more = better)
#   M = Monetary  → how much have they spent in total? (more = better)
#
# We score each customer 1–5 on each metric, then group them
# into segments like "Champions", "At-Risk", "Lost", etc.
# ============================================================
print("\n" + "=" * 55)
print("PHASE 4: RFM Customer Segmentation")
print("=" * 55)

# "Snapshot date" = the day after the last transaction
# We measure Recency from this date backwards
snapshot = clean["InvoiceDate"].max() + pd.Timedelta(days=1)

rfm = clean.groupby("CustomerID").agg(
    Recency   = ("InvoiceDate", lambda x: (snapshot - x.max()).days),
    Frequency = ("InvoiceNo",   "nunique"),
    Monetary  = ("Revenue",     "sum"),
).reset_index()

# Score Recency: 5 = bought very recently, 1 = bought long ago
rfm["R"] = pd.qcut(rfm["Recency"], q=5, labels=[5, 4, 3, 2, 1]).astype(int)

# Score Frequency: 5 = ordered many times, 1 = ordered once
# rank(method="first") handles ties so qcut works cleanly
rfm["F"] = pd.qcut(rfm["Frequency"].rank(method="first"), q=5, labels=[1, 2, 3, 4, 5]).astype(int)

# Score Monetary: 5 = highest spender, 1 = lowest spender
rfm["M"] = pd.qcut(rfm["Monetary"].rank(method="first"), q=5, labels=[1, 2, 3, 4, 5]).astype(int)

# Label each customer with a segment based on their R, F, M scores
def label_customer(row):
    r, f, m = row["R"], row["F"], row["M"]
    if r >= 4 and f >= 4 and m >= 4:
        return "Champions"           # buy often, recently, and spend a lot
    elif r >= 3 and f >= 3 and m >= 4:
        return "Loyal Customers"     # solid regular buyers
    elif r >= 4 and f <= 2:
        return "Recent Customers"    # just started buying
    elif r >= 3 and f >= 3 and m <= 3:
        return "Potential Loyalists" # showing promise
    elif r <= 2 and f >= 3 and m >= 3:
        return "At-Risk"             # used to buy well, now quiet
    elif r <= 2 and f >= 4 and m >= 4:
        return "Can't Lose Them"     # big spenders going quiet
    elif r <= 2 and f <= 2:
        return "Lost"                # haven't bought in a long time
    else:
        return "Need Attention"

rfm["Segment"] = rfm.apply(label_customer, axis=1)

# Summary table: how many customers in each segment, and how much they spent
segment_summary = rfm.groupby("Segment").agg(
    Num_Customers  = ("CustomerID", "count"),
    Avg_Recency    = ("Recency",    "mean"),
    Avg_Frequency  = ("Frequency",  "mean"),
    Avg_Spend      = ("Monetary",   "mean"),
    Total_Revenue  = ("Monetary",   "sum"),
).round(1).sort_values("Total_Revenue", ascending=False)

print("\n  Customer Segments:")
print(segment_summary.to_string())


# ============================================================
#  PHASE 5 – MARKET BASKET ANALYSIS & CROSS-SELL ENGINE
# ============================================================
# Market Basket Analysis answers: "What products are bought together?"
#
# For every invoice (shopping basket), we look at all product pairs.
# We then count how often each pair appears together.
#
# Key terms:
#   Co-occurrence = how many baskets contain BOTH products
#   Support       = co-occurrence / total baskets  (how common is the pair?)
#   Lift          = how much MORE likely the pair is vs. buying them separately
#                   Lift > 1 = positive association
#                   Lift = 1 = no association (coincidence)
# ============================================================
print("\n" + "=" * 55)
print("PHASE 5: Market Basket Analysis")
print("=" * 55)

# We only use the top 150 products to keep runtime fast
top_products = clean["Description"].value_counts().head(150).index.tolist()
basket_data  = clean[clean["Description"].isin(top_products)]

# Group each invoice into a set of products bought
# e.g. Invoice 12345 → {"MUG", "PLATE", "BOWL"}
baskets = basket_data.groupby("InvoiceNo")["Description"].apply(set)
total_baskets = len(baskets)
print(f"\n  Total baskets (invoices): {total_baskets:,}")

# Count how often each product PAIR appears together
pair_counts = Counter()
for items in baskets:
    for pair in combinations(sorted(items), 2):   # every 2-product combo
        pair_counts[pair] += 1

# Build a table of all pairs and their counts
pairs = pd.DataFrame(
    [(a, b, count) for (a, b), count in pair_counts.items()],
    columns=["Product_A", "Product_B", "CoOccurrence"]
).sort_values("CoOccurrence", ascending=False).reset_index(drop=True)

# Calculate Support and Lift
pairs["Support"] = pairs["CoOccurrence"] / total_baskets

item_freq = clean["Description"].value_counts()   # how often each product appears

pairs["Prob_A"]    = pairs["Product_A"].map(lambda x: item_freq.get(x, 1) / total_baskets)
pairs["Prob_B"]    = pairs["Product_B"].map(lambda x: item_freq.get(x, 1) / total_baskets)
pairs["Lift"]      = pairs["Support"] / (pairs["Prob_A"] * pairs["Prob_B"])
pairs              = pairs.drop(columns=["Prob_A", "Prob_B"])  # clean up temp columns

# Add revenue info so we can project the AOV impact of recommending these together
avg_order_by_product = (
    clean.groupby(["InvoiceNo", "Description"])["Revenue"].sum()
         .reset_index()
         .groupby("Description")["Revenue"].mean()
)
pairs["AOV_if_A_bought"] = pairs["Product_A"].map(avg_order_by_product)
pairs["AOV_if_B_bought"] = pairs["Product_B"].map(avg_order_by_product)
pairs["Projected_AOV"]   = (pairs["AOV_if_A_bought"] + pairs["AOV_if_B_bought"]).round(2)

print("\n  Top 10 product pairs:")
print(pairs[["Product_A", "Product_B", "CoOccurrence", "Support", "Lift"]].head(10).to_string(index=False))

# ── Cross-Sell Engine ─────────────────────────────────────────
# This function takes any product keyword and returns
# the top 3 items to recommend alongside it.
def recommend(search_term, top_n=3):
    """
    Type part of a product name and get cross-sell recommendations.
    Example: recommend("HEART") → top 3 products bought with heart products
    """
    search_term = search_term.upper()

    # Find all pairs where either product matches the search term
    matches = pairs[
        pairs["Product_A"].str.contains(search_term, na=False) |
        pairs["Product_B"].str.contains(search_term, na=False)
    ].copy()

    if matches.empty:
        print(f"  No results found for '{search_term}'")
        return pd.DataFrame()

    # Make sure the searched product always shows in the left column
    def fix_columns(row):
        if search_term in row["Product_A"]:
            return row["Product_A"], row["Product_B"]
        return row["Product_B"], row["Product_A"]

    matches[["Base", "Recommend"]] = matches.apply(
        lambda r: pd.Series(fix_columns(r)), axis=1
    )

    result = (
        matches[["Base", "Recommend", "CoOccurrence", "Lift", "Projected_AOV"]]
        .sort_values(["Lift", "CoOccurrence"], ascending=False)
        .head(top_n)
        .reset_index(drop=True)
    )
    return result

# Demo the engine with a few example searches
print("\n  === Cross-Sell Engine Demos ===")
for term in ["HEART", "LUNCH BAG", "JUMBO BAG"]:
    result = recommend(term, top_n=3)
    if not result.empty:
        print(f"\n  You searched for: '{term}'")
        print(result.to_string(index=False))


# ============================================================
#  PHASE 6 – CHARTS & VISUALISATIONS
# ============================================================
print("\n" + "=" * 55)
print("PHASE 6: Charts & Visualisations")
print("=" * 55)

# ── Chart 1: Missing Values & Data Cleaning Summary ──────────
print("\n  Drawing Chart 1: Data Quality …")
fig, axes = plt.subplots(1, 2, figsize=(13, 5))
fig.suptitle("Chart 1 – Data Quality Overview", fontsize=14, fontweight="bold")

# Left: bar chart showing % missing per column in the raw data
missing_pct = (raw.isnull().mean() * 100).sort_values(ascending=False)
bar_colors  = [RED if v > 0 else GREEN for v in missing_pct]
axes[0].bar(missing_pct.index, missing_pct.values, color=bar_colors)
axes[0].set_title("% Missing Values in Raw Data")
axes[0].set_ylabel("% Missing")
axes[0].tick_params(axis="x", rotation=20)
# Label bars that have missing data
for i, (col, val) in enumerate(missing_pct.items()):
    if val > 0:
        axes[0].text(i, val + 0.3, f"{val:.1f}%", ha="center", fontsize=9, color=RED)

# Right: pie chart showing what happened to the rows after cleaning
kept     = len(clean)
removed  = len(raw) - kept
axes[1].pie(
    [kept, removed],
    labels=["Clean Rows Kept", "Rows Removed"],
    autopct="%1.1f%%",
    colors=[GREEN, RED],
    startangle=90
)
axes[1].set_title("Rows Kept vs Removed After Cleaning")

plt.tight_layout()
plt.savefig("chart1_data_quality.png", bbox_inches="tight")
plt.show()
print("  Saved: chart1_data_quality.png")

# ── Chart 2: Revenue Over Time (Line Chart) ───────────────────
print("  Drawing Chart 2: Monthly Revenue Trend …")
fig, ax1 = plt.subplots(figsize=(13, 5))
fig.suptitle("Chart 2 – Monthly Revenue & Order Volume", fontsize=14, fontweight="bold")

# Plot revenue as a filled area
ax1.fill_between(monthly["Period"], monthly["Revenue"] / 1000, alpha=0.3, color=BLUE)
ax1.plot(monthly["Period"], monthly["Revenue"] / 1000, color=BLUE, linewidth=2, label="Revenue (£k)")
ax1.set_ylabel("Revenue (£ thousands)", color=BLUE)
ax1.tick_params(axis="x", rotation=30)

# Overlay order count as bars on a second Y axis
ax2 = ax1.twinx()
ax2.bar(monthly["Period"], monthly["Orders"], width=20, alpha=0.4, color=ORANGE, label="Orders")
ax2.set_ylabel("Number of Orders", color=ORANGE)

# Annotate the peak month
peak_row = monthly.loc[monthly["Revenue"].idxmax()]
ax1.annotate(
    f"Peak: £{peak_row['Revenue']/1000:.0f}k",
    xy=(peak_row["Period"], peak_row["Revenue"] / 1000),
    xytext=(peak_row["Period"] - pd.Timedelta(days=50), peak_row["Revenue"] / 1000 * 0.80),
    arrowprops=dict(arrowstyle="->"),
    fontsize=9, fontweight="bold"
)

lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left")

plt.tight_layout()
plt.savefig("chart2_revenue_trend.png", bbox_inches="tight")
plt.show()
print("  Saved: chart2_revenue_trend.png")

# ── Chart 3: Customer Segmentation ───────────────────────────
print("  Drawing Chart 3: RFM Customer Segments …")
fig, axes = plt.subplots(1, 2, figsize=(14, 6))
fig.suptitle("Chart 3 – RFM Customer Segmentation", fontsize=14, fontweight="bold")

seg_order = ["Champions", "Loyal Customers", "Potential Loyalists",
             "Recent Customers", "Need Attention", "At-Risk", "Can't Lose Them", "Lost"]
seg_colors = [BLUE, GREEN, "#34D399", "#60A5FA", ORANGE, "#F97316", RED, GREY]

# Left: number of customers in each segment
seg_count = rfm["Segment"].value_counts().reindex(seg_order, fill_value=0)
axes[0].barh(seg_count.index[::-1], seg_count.values[::-1],
             color=seg_colors[::-1])
axes[0].set_xlabel("Number of Customers")
axes[0].set_title("How Many Customers per Segment?")
for i, v in enumerate(seg_count.values[::-1]):
    axes[0].text(v + 2, i, f"{v:,}", va="center", fontsize=8)

# Right: revenue generated by each segment
seg_rev = rfm.groupby("Segment")["Monetary"].sum().reindex(seg_order, fill_value=0)
axes[1].pie(
    seg_rev.values,
    labels=seg_rev.index,
    autopct="%1.1f%%",
    colors=seg_colors,
    startangle=140
)
axes[1].set_title("Revenue % by Segment")

plt.tight_layout()
plt.savefig("chart3_rfm_segments.png", bbox_inches="tight")
plt.show()
print("  Saved: chart3_rfm_segments.png")

# ── Chart 4: Top Products ─────────────────────────────────────
print("  Drawing Chart 4: Top & Bottom Products …")
fig, axes = plt.subplots(1, 2, figsize=(15, 6))
fig.suptitle("Chart 4 – Product Performance", fontsize=14, fontweight="bold")

# Top 10 products by revenue
top10 = clean.groupby("Description")["Revenue"].sum().sort_values(ascending=False).head(10)
axes[0].barh(top10.index[::-1], top10.values[::-1] / 1000, color=BLUE)
axes[0].set_xlabel("Revenue (£ thousands)")
axes[0].set_title("Top 10 Products by Revenue")

# Top 10 products by number of units sold
top10_qty = clean.groupby("Description")["Quantity"].sum().sort_values(ascending=False).head(10)
axes[1].barh(top10_qty.index[::-1], top10_qty.values[::-1] / 1000, color=GREEN)
axes[1].set_xlabel("Units Sold (thousands)")
axes[1].set_title("Top 10 Products by Volume Sold")

plt.tight_layout()
plt.savefig("chart4_top_products.png", bbox_inches="tight")
plt.show()
print("  Saved: chart4_top_products.png")

# ── Chart 5: Market Basket – Top Pairs & Lift ────────────────
print("  Drawing Chart 5: Product Pairs & Cross-Sell …")
fig, axes = plt.subplots(1, 2, figsize=(15, 6))
fig.suptitle("Chart 5 – Market Basket Analysis", fontsize=14, fontweight="bold")

# Left: top 15 pairs by co-occurrence
top_pairs = pairs.head(15).copy()
top_pairs["Pair_Label"] = (
    top_pairs["Product_A"].str[:22] + " ↔ " + top_pairs["Product_B"].str[:22]
)
axes[0].barh(top_pairs["Pair_Label"][::-1], top_pairs["CoOccurrence"][::-1], color=BLUE)
axes[0].set_xlabel("Co-occurrence (times bought together)")
axes[0].set_title("Top 15 Product Pairs (Most Bought Together)")
axes[0].tick_params(axis="y", labelsize=7)

# Right: Lift distribution
# Lift > 1 = products are bought together MORE than expected by chance
lift_values = pairs[pairs["Lift"] < pairs["Lift"].quantile(0.98)]["Lift"]
axes[1].hist(lift_values, bins=40, color=ORANGE, edgecolor="white")
axes[1].axvline(1.0, color=RED, linewidth=2, linestyle="--", label="Lift = 1 (no association)")
axes[1].axvline(lift_values.mean(), color=BLUE, linewidth=2, label=f"Mean Lift = {lift_values.mean():.2f}")
axes[1].set_xlabel("Lift Score")
axes[1].set_ylabel("Number of Product Pairs")
axes[1].set_title("Lift Distribution\n(higher = stronger association)")
axes[1].legend()

plt.tight_layout()
plt.savefig("chart5_market_basket.png", bbox_inches="tight")
plt.show()
print("  Saved: chart5_market_basket.png")

# ── Chart 6: Seasonality ─────────────────────────────────────
print("  Drawing Chart 6: Seasonal Revenue Patterns …")
fig, axes = plt.subplots(1, 2, figsize=(14, 5))
fig.suptitle("Chart 6 – Seasonal Sales Patterns", fontsize=14, fontweight="bold")

# Left: revenue by month (all years combined)
month_order = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
rev_by_month = clean.groupby("MonthName")["Revenue"].sum().reindex(month_order).fillna(0)
bar_cols = [RED if m in ["Nov","Dec"] else BLUE for m in month_order]
axes[0].bar(rev_by_month.index, rev_by_month.values / 1000, color=bar_cols)
axes[0].set_ylabel("Revenue (£ thousands)")
axes[0].set_title("Revenue by Month\n(red = Q4 holiday surge)")
axes[0].tick_params(axis="x", rotation=30)

# Right: revenue by day of week
dow_order = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]
rev_by_dow = clean.groupby("WeekDay")["Revenue"].sum().reindex(dow_order).fillna(0)
axes[1].bar(rev_by_dow.index, rev_by_dow.values / 1000,
            color=[GREY if d == "Sunday" else BLUE for d in dow_order])
axes[1].set_ylabel("Revenue (£ thousands)")
axes[1].set_title("Revenue by Day of Week")
axes[1].tick_params(axis="x", rotation=30)

plt.tight_layout()
plt.savefig("chart6_seasonality.png", bbox_inches="tight")
plt.show()
print("  Saved: chart6_seasonality.png")


# ============================================================
#  PHASE 7 – BUSINESS RECOMMENDATIONS
# ============================================================
print("\n" + "=" * 55)
print("PHASE 7: Business Recommendations")
print("=" * 55)

champions  = rfm[rfm["Segment"] == "Champions"]
at_risk    = rfm[rfm["Segment"] == "At-Risk"]
lost       = rfm[rfm["Segment"] == "Lost"]
best_pair  = pairs.iloc[0]   # top pair by co-occurrence

print(f"""
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  STRATEGIC BUSINESS RECOMMENDATIONS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

1. PROTECT YOUR BEST CUSTOMERS (Champions)
   ─────────────────────────────────────────
   • {len(champions):,} Champions generate £{champions['Monetary'].sum():,.0f}
     ({champions['Monetary'].sum() / total_revenue * 100:.1f}% of all revenue)
   • Average Champion spends £{champions['Monetary'].mean():,.0f} each
   → Give them VIP treatment: early access, free shipping,
     personal thank-you notes. Losing one Champion hurts a lot.

2. WIN BACK AT-RISK CUSTOMERS
   ─────────────────────────────────────────
   • {len(at_risk):,} At-Risk customers haven't bought recently
     but used to spend well (avg £{at_risk['Monetary'].mean():,.0f} each)
   • {len(lost):,} customers are already Lost
   → Send a personalised discount (10–15%) to anyone who
     hasn't ordered in 90+ days. Subject line: "We miss you!"

3. USE CROSS-SELL TO INCREASE BASKET SIZE
   ─────────────────────────────────────────
   • Current Average Order Value: £{avg_order_value:.2f}
   • Top product pair:
     "{best_pair['Product_A'][:40]}"
      ↔ "{best_pair['Product_B'][:40]}"
     Lift: {best_pair['Lift']:.1f}x — customers who buy one are
     {best_pair['Lift']:.1f}x more likely to buy the other
   → Add "Customers also bought…" section at checkout.
     Even a 10% uptake on top pairs could raise AOV by £20–40.

4. PLAN FOR Q4 – YOUR BIGGEST SEASON
   ─────────────────────────────────────────
   • November and December are clearly the peak months
   • Revenue can drop sharply in January/February
   → Stock up on top-selling bundles by October.
     Run "Buy 2 Get 10% off" promotions in November.
     Plan clearance sales in January.

5. FIX THE DATA QUALITY GAPS
   ─────────────────────────────────────────
   • 135,080 rows (25%) had no CustomerID — we cannot
     track these buyers or measure their value
   → Add a "create account" prompt at checkout.
     Even capturing 20% of them gives us ~{int(total_customers * 0.2):,}
     more trackable customers.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  CHARTS SAVED
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  chart1_data_quality.png
  chart2_revenue_trend.png
  chart3_rfm_segments.png
  chart4_top_products.png
  chart5_market_basket.png
  chart6_seasonality.png
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
""")

print("All done! Great work going through all 7 phases.")
