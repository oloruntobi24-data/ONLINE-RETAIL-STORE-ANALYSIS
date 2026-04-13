# Online Retail — Customer Intelligence & Cross-Sell Engine

> **End-to-end data analysis project** covering data engineering, customer segmentation, product analytics, and a revenue recommendation engine — built on a real-world retail dataset of 540,000+ records.

---

## About This Project

This project demonstrates the full workflow of a Lead Data Analyst — from raw, messy data all the way through to boardroom-ready business recommendations.

Starting with over half a million raw records riddled with quality issues, I cleaned, modelled, and analysed the data across 7 structured phases, ultimately identifying **£1.5M – £2.2M in untapped revenue opportunities** for a UK-based online retailer.

---

## Skills Demonstrated

| Area | What's Covered |
|---|---|
| **Data Engineering** | Data cleaning, validation, type casting, feature engineering |
| **Data Modelling** | Star schema design — Fact + Dimension tables |
| **Business Analytics** | KPI calculation, MoM growth, AOV, cohort-level metrics |
| **Customer Analytics** | RFM scoring, behavioural segmentation, lifetime value |
| **Product Analytics** | Revenue concentration, long-tail analysis, portfolio performance |
| **Machine Learning (Unsupervised)** | Market basket analysis, co-occurrence, lift & support scoring |
| **Data Visualisation** | 6 publication-ready charts using Matplotlib & Seaborn |
| **Business Storytelling** | Executive BI report + strategic recommendations with £ impact |

---

## Project at a Glance

| Metric | Value |
|---|---|
| Raw records ingested | 540,909 |
| Clean transactions after QA | 391,150 |
| Analysis period | Dec 2010 – Dec 2011 |
| Verified revenue | £8.76M |
| Unique customers | 4,334 |
| Products analysed | 3,660 SKUs |
| Geographic markets | UK (85%), EU (10%), Rest of World (5%) |
| Revenue opportunity identified | £1.5M – £2.2M |

---

## Repository Structure

```
├── data/
│   ├── raw/                                     # Original unprocessed dataset (Online_Retail.xlsx)
│   └── clean/
│       └── Clean_Identified_Transactions.csv    # Validated, analysis-ready dataset
│
├── market_basket_analysis2.py                   # Main analysis script (all 7 phases)
│
├── outputs/
│   ├── chart1_data_quality.png                  # Missing values + rows removed
│   ├── chart2_revenue_trend.png                 # Monthly revenue & order volume
│   ├── chart3_rfm_segments.png                  # Customer segment distribution
│   ├── chart4_top_products.png                  # Top products by revenue & volume
│   ├── chart5_market_basket.png                 # Product pairs & lift distribution
│   ├── chart6_seasonality.png                   # Revenue by month & day of week
│   └── BI_Report.pptx                           # Executive presentation
│
├── requirements.txt
└── README.md
```

---

## The 7-Phase Analysis Pipeline

### Phase 1 — Data Cleaning & Quality Assurance
The raw dataset arrived with significant quality issues before any analysis could begin:

- Cancelled orders recorded as revenue (invoice prefix `C`)
- 135,080 rows (25%) with no CustomerID — untraceable buyers
- Negative quantities and zero-price records polluting aggregates
- Admin/non-product stock codes mixed into the transaction log
- One B2B bulk order (80,995 units) distorting every product average

**Outcome:** 540,909 raw rows → 391,150 clean, verified transactions ready for analysis.

---

### Phase 2 — Data Modelling (Star Schema)
Rather than working from a single flat file, the clean data was restructured into a proper relational model:

```
     dim_customer          dim_product
   [CustomerID PK]       [StockCode PK]
         |   1              1   |
         |                      |
         └───────── fact ────────┘
                [CustomerID FK]
                [StockCode FK]
                [InvoiceDate FK]
                       |
                 dim_calendar
                  [Date PK]
```

This mirrors how production data warehouses are built, enabling clean joins, accurate aggregations, and scalable queries.

---

### Phase 3 — Key Business Metrics

| KPI | Value |
|---|---|
| Total Revenue | £8,762,014 |
| Total Orders | 18,402 |
| Unique Customers | 4,334 |
| Average Order Value (AOV) | £476 |
| Monthly Revenue Range | £513K – £1.14M |
| Q4 Revenue Surge | +101% (Sep → Nov) |

---

### Phase 4 — RFM Customer Segmentation
Every customer was scored on three dimensions — **Recency**, **Frequency**, and **Monetary value** — and assigned to one of 8 behavioural segments.

| Segment | Customers | Revenue | Share |
|---|---|---|---|
| Champions | 958 | £5.72M | 65.3% |
| Loyal Customers | 765 | £1.36M | 15.5% |
| At-Risk | 451 | £728K | 8.3% |
| Hibernating | 241 | — | 3.7% |
| Lost | 827 | £188K | 2.1% |
| New / Recent | 319 | — | 1.6% |
| Others | 773 | — | 3.5% |

**Key insight:** 958 customers (22% of the base) are responsible for 65% of all revenue. Losing one Champion costs the business more than acquiring ten new ones.

---

### Phase 5 — Market Basket Analysis & Cross-Sell Engine
Using co-occurrence analysis across all purchase baskets, the script identifies which products are bought together and quantifies the strength of those relationships.

**Metrics calculated per product pair:**
- **Co-occurrence** — how many baskets contained both products
- **Support** — what % of all baskets contained the pair
- **Lift** — how much more likely the pair is versus pure chance (Lift > 1 = genuine association)

**Top product pair identified:**

> Jumbo Bag Pink Polkadot ↔ Jumbo Bag Red Retrospot
> 546 co-occurrences | 3.19% support | **6.56x lift**

A built-in `recommend()` function powers a live cross-sell engine — enter any product keyword and receive the top 3 recommended pairings ranked by lift score.

**Revenue potential from a "Customers also bought" feature:**

| Adoption Scenario | Additional Annual Revenue |
|---|---|
| Conservative (5%) | +£438,000 |
| Moderate (10%) | +£876,000 |
| Optimistic (15%) | +£1,310,000 |

---

### Phase 6 — Data Visualisation
Six charts produced covering every key area of the analysis:

1. **Data Quality Overview** — missing values & rows removed
2. **Monthly Revenue Trend** — dual-axis line + bar chart with peak annotation
3. **RFM Customer Segments** — horizontal bar + revenue pie breakdown
4. **Top Product Performance** — revenue vs. volume side-by-side
5. **Market Basket Analysis** — top product pairs + lift score distribution
6. **Seasonality Patterns** — revenue by month and by day of week

---

### Phase 7 — Business Recommendations
Five prioritised, commercially-grounded recommendations with implementation timelines and expected revenue impact:

1. **Protect Champions** — VIP programme for 958 top customers protecting £5.72M in annual revenue
2. **Win back At-Risk customers** — personalised discount campaign targeting 451 declining buyers (£728K at stake)
3. **Activate the cross-sell engine** — "Customers also bought" feature deployment worth £438K–£1.31M
4. **Plan for Q4** — inventory and campaign preparation 3 months ahead of the November peak
5. **Fix the CustomerID gap** — 135,080 untracked transactions; a checkout account prompt could recover ~800 additional trackable customers

---

## How to Run

### 1. Clone the repository
```bash
git clone https://github.com/yourusername/online-retail-bi.git
cd online-retail-bi
```

### 2. Install dependencies
```bash
pip install -r requirements.txt
```

### 3. Add the source data
Place `Online_Retail.xlsx` in the root project folder.
*(Dataset available from the [UCI Machine Learning Repository](https://archive.ics.uci.edu/ml/datasets/online+retail))*

### 4. Run the full pipeline
```bash
python market_basket_analysis2.py
```
All 7 phases run sequentially. Charts are saved automatically to the `/outputs` folder.

---

## Tech Stack

| Tool | Purpose |
|---|---|
| Python 3.10+ | Core language |
| Pandas | Data manipulation & aggregation |
| NumPy | Numerical operations |
| Matplotlib | Chart rendering |
| Seaborn | Chart styling |
| itertools / collections | Market basket pair generation & counting |

---

## Dataset

**Online Retail Dataset** — UCI Machine Learning Repository

> Chen, D., Sain, S.L., and Guo, K. (2012). Data mining for the online retail industry: A case study of RFM model-based customer segmentation using data mining. *Journal of Database Marketing and Customer Strategy Management*, 19(3), 197–208.

📎 [UCI Repository](https://archive.ics.uci.edu/ml/datasets/online+retail)

---

## Contact

📧 your.email@gmail.com
💼 [LinkedIn](https://linkedin.com/in/yourprofile)
🐙 [GitHub](https://github.com/yourusername)

---

*Built as part of a personal #100DaysOfData challenge — demonstrating what a structured, business-first approach to data analysis looks like end to end.*
