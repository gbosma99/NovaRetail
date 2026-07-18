# 📊 NovaRetail Customer Intelligence Dashboard

An interactive, executive-facing business intelligence dashboard built with
**Streamlit** and **Plotly**, analyzing NovaRetail's customer transaction data
to surface revenue drivers, segment performance, and retention risk.

Built as part of a university data analytics / dashboarding assignment.

---

## 1. Project Overview

NovaRetail's Director of Customer Intelligence needs a single view that
answers:

- Which customers generate the most revenue?
- Which customer segments are performing best — and which show early
  warning signs of decline?
- Which product categories deserve more investment?
- Which regions perform best?
- How do Online and Physical Store sales compare?
- Where should marketing and retention efforts be focused?

This dashboard loads `NR_dataset.xlsx`, runs an automated data-quality
pipeline, and presents the results as interactive KPI cards, Plotly charts,
a sortable customer table, and auto-generated executive insights.

## 2. Features

- **Automated data cleaning pipeline** — missing values, duplicate rows,
  duplicate Transaction IDs, invalid values, and IQR-based outlier
  detection, all logged in an expandable **Data Quality Report**.
- **Dynamic sidebar filters** — Segment, Product Category, Region, Retail
  Channel, Gender, Age Group, and Transaction Date Range. Every chart and
  KPI updates live.
- **Executive KPI cards** — Total Revenue, Total Customers, Total
  Transactions, Average Purchase Amount, Average Satisfaction, Top
  Segment, Top Region.
- **Interactive Plotly visualizations** — revenue by segment, category,
  region, and channel; monthly revenue trend; satisfaction distribution
  and by-segment box plot; revenue by age group; a Region × Category
  revenue heatmap.
- **Sortable Top Customers table** ranked by total revenue contribution.
- **Auto-generated "Key Business Insights"** — plain-English executive
  recommendations, not just chart restatements.
- Clean, modern styling with custom KPI cards and a consistent color
  palette — designed to avoid a "student project" look.

## 3. Dataset Description

`NR_dataset.xlsx` contains customer transaction records with the following
columns:

| Column | Description |
|---|---|
| `idx` | Row index |
| `label` | Customer behavioral segment: Promising, Growth, Stable, Decline |
| `CustomerID` | Unique customer identifier |
| `TransactionID` | Transaction identifier |
| `TransactionDate` | Date of transaction |
| `ProductCategory` | Product category purchased |
| `PurchaseAmount` | Transaction value (USD) |
| `CustomerAgeGroup` | Customer age bracket |
| `CustomerGender` | Customer gender |
| `CustomerRegion` | Customer region: North, South, East, West |
| `CustomerSatisfaction` | Satisfaction rating, 1–5 |
| `RetailChannel` | Online or Physical Store |

**Data quality notes / assumptions (see comments in `app.py`):**

- `ProductCategory` contained ~35 overlapping labels (e.g. "Fashion",
  "Fashion & Apparel", "Clothing"). These were consolidated into ~11
  consistent, executive-readable categories via `CATEGORY_MAP`.
- `CustomerAgeGroup` contained both `"55-64"` and `"55+"`; these were
  merged into a single `"55+"` bucket via `AGE_GROUP_MAP`.
- `TransactionID` had many duplicate values, but the underlying rows are
  **not** duplicate transactions (customer, date, and amount all differ).
  These are flagged and reported in the Data Quality Report rather than
  deleted, since removing them would discard real revenue.
- Outliers in `PurchaseAmount` (IQR method) are detected and reported, but
  **retained** in all analysis per the assignment requirements.

## 4. Local Installation

**Prerequisites:** Python 3.9+

```bash
# 1. Clone the repository
git clone https://github.com/<your-username>/novaretail-dashboard.git
cd novaretail-dashboard

# 2. (Recommended) create a virtual environment
python -m venv venv
source venv/bin/activate      # On Windows: venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Place NR_dataset.xlsx in the project root (same folder as app.py)

# 5. Run the app
streamlit run app.py
```

The app will open automatically at `http://localhost:8501`.

## 5. GitHub Deployment

```bash
git init
git add app.py requirements.txt README.md NR_dataset.xlsx
git commit -m "Initial commit: NovaRetail Customer Intelligence Dashboard"
git branch -M main
git remote add origin https://github.com/<your-username>/novaretail-dashboard.git
git push -u origin main
```

> **Note:** Ensure `NR_dataset.xlsx` is committed to the repository (or
> otherwise made available) so Streamlit Community Cloud can find it at
> the path referenced in `app.py`.

## 6. Streamlit Community Cloud Deployment

1. Go to [share.streamlit.io](https://share.streamlit.io) and sign in with
   GitHub.
2. Click **"New app"**.
3. Select your repository, branch (`main`), and set the main file path to
   `app.py`.
4. Click **"Deploy"**. Streamlit Cloud will install `requirements.txt`
   automatically and launch the app.
5. Once deployed, your dashboard will be available at a public URL such
   as `https://<your-app-name>.streamlit.app`.

## 7. Screenshots

_Add screenshots here after deployment, e.g.:_

```
![Dashboard Overview](screenshots/overview.png)
![Revenue Breakdown](screenshots/revenue_breakdown.png)
![Key Business Insights](screenshots/insights.png)
```

## 8. Future Improvements

- Add predictive churn scoring for the "Decline" segment using a simple
  classification model.
- Add cohort/retention analysis across transaction dates.
- Add a CSV/Excel export button for filtered views and the Top Customers
  table.
- Add authentication for internal, non-public deployment.
- Add automated alerts (e.g. email/Slack) when a segment's revenue drops
  below a defined threshold.
- Expand geographic analysis with an interactive map if ZIP/city-level
  data becomes available.

---

*Built with Streamlit, Plotly, and pandas.*
