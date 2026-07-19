"""
NovaRetail Customer Intelligence Dashboard
============================================
An executive-facing Streamlit dashboard for analyzing customer transaction
behavior, revenue drivers, and retention risk across NovaRetail's customer
base.

Author: Generated for a university capstone assignment.
Data source: NR_dataset.xlsx (place in the same folder as this file).

Run locally with:
    streamlit run app.py
"""

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ---------------------------------------------------------------------------
# PAGE CONFIGURATION
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="NovaRetail Customer Intelligence Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# CONSTANTS
# ---------------------------------------------------------------------------
DATA_PATH = "NR_dataset.xlsx"
VALID_SEGMENTS = ["Promising", "Growth", "Stable", "Decline"]
VALID_CHANNELS = ["Online", "Physical Store"]

# The raw dataset contains 35 near-duplicate ProductCategory labels
# (e.g. "Fashion", "Fashion & Apparel", "Fashion Accessories", "Clothing").
# ASSUMPTION: these are consolidated into consistent executive-level
# categories below. Without this step the charts would be split across
# 35 near-identical bars and unreadable for leadership.
CATEGORY_MAP = {
    "Electronics": "Electronics",
    "Home Appliances": "Home & Furniture",
    "Clothing": "Clothing & Fashion",
    "Groceries": "Groceries & Food",
    "Grocery": "Groceries & Food",
    "Grocery Items": "Groceries & Food",
    "Food & Beverages": "Groceries & Food",
    "Books": "Books & Media",
    "Books & Magazines": "Books & Media",
    "Toys": "Toys & Games",
    "Toys & Games": "Toys & Games",
    "Gaming": "Toys & Games",
    "Health & Wellness": "Health & Wellness",
    "Health & Beauty": "Health & Wellness",
    "Health Supplements": "Health & Wellness",
    "Beauty Products": "Beauty & Personal Care",
    "Beauty & Personal Care": "Beauty & Personal Care",
    "Cosmetics": "Beauty & Personal Care",
    "Sporting Goods": "Sporting Goods & Outdoors",
    "Sports & Outdoors": "Sporting Goods & Outdoors",
    "Sports Equipment": "Sporting Goods & Outdoors",
    "Sportswear": "Sporting Goods & Outdoors",
    "Outdoor Equipment": "Sporting Goods & Outdoors",
    "Fashion": "Clothing & Fashion",
    "Fashion & Apparel": "Clothing & Fashion",
    "Fashion Accessories": "Clothing & Fashion",
    "Children's Clothing": "Clothing & Fashion",
    "Home & Garden": "Home & Furniture",
    "Home Decor": "Home & Furniture",
    "Home Improvement": "Home & Furniture",
    "Furniture": "Home & Furniture",
    "Furniture & Decor": "Home & Furniture",
    "Gardening Tools": "Home & Furniture",
    "Office Supplies": "Office Supplies",
    "Automotive": "Automotive",
}

# "55-64" and "55+" both appear in the raw data and represent the same
# executive age band. ASSUMPTION: merged into a single "55+" bucket.
AGE_GROUP_MAP = {"55-64": "55+", "55+": "55+"}

CUSTOM_CSS = """
<style>
    .kpi-card {
        background: linear-gradient(135deg, #1e3a5f 0%, #2c5282 100%);
        border-radius: 12px;
        padding: 18px 20px;
        color: white;
        box-shadow: 0 4px 10px rgba(0,0,0,0.12);
        text-align: left;
    }
    .kpi-title {
        font-size: 13px;
        font-weight: 500;
        opacity: 0.85;
        margin-bottom: 6px;
        text-transform: uppercase;
        letter-spacing: 0.03em;
    }
    .kpi-value {
        font-size: 26px;
        font-weight: 700;
        line-height: 1.2;
    }
    .section-header {
        font-size: 22px;
        font-weight: 700;
        color: #1e3a5f;
        margin-top: 10px;
        margin-bottom: 2px;
    }
    .section-sub {
        font-size: 14px;
        color: #667085;
        margin-bottom: 14px;
    }
    .insight-box {
        background-color: #f7f9fc;
        border-left: 4px solid #2c5282;
        padding: 12px 16px;
        border-radius: 6px;
        margin-bottom: 10px;
        font-size: 15px;
    }
    .insight-box.growth { border-left-color: #2f9e44; background-color: #f4faf6; }
    .insight-box.warning { border-left-color: #e03131; background-color: #fdf5f5; }
    .insight-box.strategy { border-left-color: #e2a13c; background-color: #fdf9f2; }
    .insight-subheader {
        font-size: 17px;
        font-weight: 700;
        margin-top: 18px;
        margin-bottom: 8px;
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

COLOR_SEQUENCE = px.colors.qualitative.Prism
CHANNEL_COLORS = {"Online": "#2c5282", "Physical Store": "#e2a13c"}


# ---------------------------------------------------------------------------
# DATA LOADING & CLEANING
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner="Loading and cleaning transaction data...")
def load_and_clean_data(path: str):
    """
    Load the raw NovaRetail dataset and run a full data-quality pipeline.

    Returns
    -------
    df : pd.DataFrame
        Cleaned transaction-level dataframe ready for analysis.
    report : dict
        A structured log of every cleaning action taken, used to render
        the "Data Quality Report" expander in the UI.
    """
    report = {
        "missing_values_before": {},
        "missing_values_fixed": [],
        "duplicate_rows_removed": 0,
        "duplicate_ids_flagged": 0,
        "type_conversions": [],
        "invalid_records": [],
        "outliers_detected": 0,
        "rows_excluded": 0,
        "starting_rows": 0,
        "final_rows": 0,
    }

    df = pd.read_excel(path)
    report["starting_rows"] = len(df)

    # --- Missing values -----------------------------------------------
    missing_counts = df.isnull().sum()
    report["missing_values_before"] = {
        col: int(cnt) for col, cnt in missing_counts.items() if cnt > 0
    }

    # Dates: only column where we drop rows if missing.
    before = len(df)
    df = df.dropna(subset=["TransactionDate"])
    if before - len(df) > 0:
        report["rows_excluded"] += before - len(df)
        report["missing_values_fixed"].append(
            f"Removed {before - len(df)} row(s) missing TransactionDate."
        )

    # Numeric columns: impute with median.
    for col in ["PurchaseAmount", "CustomerSatisfaction"]:
        if df[col].isnull().any():
            n = int(df[col].isnull().sum())
            median_val = df[col].median()
            df[col] = df[col].fillna(median_val)
            report["missing_values_fixed"].append(
                f"Imputed {n} missing value(s) in '{col}' with median ({median_val:.2f})."
            )

    # Categorical columns: fill with "Unknown".
    categorical_cols = [
        "label",
        "ProductCategory",
        "CustomerAgeGroup",
        "CustomerGender",
        "CustomerRegion",
        "RetailChannel",
    ]
    for col in categorical_cols:
        if df[col].isnull().any():
            n = int(df[col].isnull().sum())
            df[col] = df[col].fillna("Unknown")
            report["missing_values_fixed"].append(
                f"Filled {n} missing value(s) in '{col}' with 'Unknown'."
            )

    # --- Duplicate records ----------------------------------------------
    before = len(df)
    df = df.drop_duplicates()
    removed = before - len(df)
    report["duplicate_rows_removed"] = removed

    # TransactionID duplicates: in this dataset, duplicate IDs point to
    # otherwise DIFFERENT transactions (different customer/date/amount),
    # so they are a data-entry/ID-generation issue rather than copies of
    # the same event. We flag/report them but do NOT delete the
    # underlying transactions, since doing so would silently discard
    # real revenue. This decision is documented here rather than hidden.
    dup_id_mask = df.duplicated(subset=["TransactionID"], keep=False)
    report["duplicate_ids_flagged"] = int(dup_id_mask.sum())

    # --- Data type conversions ------------------------------------------
    if not pd.api.types.is_datetime64_any_dtype(df["TransactionDate"]):
        df["TransactionDate"] = pd.to_datetime(df["TransactionDate"], errors="coerce")
        report["type_conversions"].append("Converted 'TransactionDate' to datetime.")

    if not pd.api.types.is_numeric_dtype(df["PurchaseAmount"]):
        df["PurchaseAmount"] = pd.to_numeric(df["PurchaseAmount"], errors="coerce")
        report["type_conversions"].append("Converted 'PurchaseAmount' to numeric.")

    if not pd.api.types.is_numeric_dtype(df["CustomerSatisfaction"]):
        df["CustomerSatisfaction"] = pd.to_numeric(
            df["CustomerSatisfaction"], errors="coerce"
        )
        report["type_conversions"].append(
            "Converted 'CustomerSatisfaction' to numeric."
        )

    # --- Invalid values ---------------------------------------------------
    # Negative or zero purchase amounts are not valid transactions.
    invalid_amount_mask = (df["PurchaseAmount"] <= 0) | (df["PurchaseAmount"].isna())
    n_invalid_amount = int(invalid_amount_mask.sum())
    if n_invalid_amount:
        df = df.loc[~invalid_amount_mask]
        report["invalid_records"].append(
            f"Removed {n_invalid_amount} record(s) with negative, zero, or missing PurchaseAmount."
        )
        report["rows_excluded"] += n_invalid_amount

    # Satisfaction must be within 1-5; clip rather than drop (minor data-entry issue).
    invalid_sat_mask = ~df["CustomerSatisfaction"].between(1, 5)
    n_invalid_sat = int(invalid_sat_mask.sum())
    if n_invalid_sat:
        df.loc[invalid_sat_mask, "CustomerSatisfaction"] = df["CustomerSatisfaction"].clip(
            1, 5
        )
        report["invalid_records"].append(
            f"Clipped {n_invalid_sat} CustomerSatisfaction value(s) to the valid 1-5 range."
        )

    # Invalid customer segments (anything not in VALID_SEGMENTS, incl. 'Unknown').
    invalid_segment_mask = ~df["label"].isin(VALID_SEGMENTS)
    n_invalid_segment = int(invalid_segment_mask.sum())
    if n_invalid_segment:
        report["invalid_records"].append(
            f"Flagged {n_invalid_segment} record(s) with a missing/invalid customer segment "
            f"(labeled 'Unknown'); retained in the dataset for transparency."
        )

    # Invalid retail channels.
    invalid_channel_mask = ~df["RetailChannel"].isin(VALID_CHANNELS)
    n_invalid_channel = int(invalid_channel_mask.sum())
    if n_invalid_channel:
        report["invalid_records"].append(
            f"Flagged {n_invalid_channel} record(s) with an invalid RetailChannel value."
        )

    # --- Outlier detection (IQR method) — detected, NOT removed ----------
    q1 = df["PurchaseAmount"].quantile(0.25)
    q3 = df["PurchaseAmount"].quantile(0.75)
    iqr = q3 - q1
    lower_bound = q1 - 1.5 * iqr
    upper_bound = q3 + 1.5 * iqr
    outlier_mask = (df["PurchaseAmount"] < lower_bound) | (df["PurchaseAmount"] > upper_bound)
    report["outliers_detected"] = int(outlier_mask.sum())
    df["IsOutlier"] = outlier_mask

    # --- Category & age-group standardization (documented assumption) ----
    df["ProductCategory"] = (
        df["ProductCategory"].map(CATEGORY_MAP).fillna(df["ProductCategory"])
    )
    df["CustomerAgeGroup"] = (
        df["CustomerAgeGroup"].map(AGE_GROUP_MAP).fillna(df["CustomerAgeGroup"])
    )

    report["final_rows"] = len(df)
    return df, report


# ---------------------------------------------------------------------------
# HELPER / AGGREGATION FUNCTIONS
# ---------------------------------------------------------------------------
def apply_filters(df: pd.DataFrame, filters: dict) -> pd.DataFrame:
    """Apply sidebar filter selections to the cleaned dataframe."""
    out = df.copy()
    if filters["segment"]:
        out = out[out["label"].isin(filters["segment"])]
    if filters["category"]:
        out = out[out["ProductCategory"].isin(filters["category"])]
    if filters["region"]:
        out = out[out["CustomerRegion"].isin(filters["region"])]
    if filters["channel"]:
        out = out[out["RetailChannel"].isin(filters["channel"])]
    if filters["gender"]:
        out = out[out["CustomerGender"].isin(filters["gender"])]
    if filters["age_group"]:
        out = out[out["CustomerAgeGroup"].isin(filters["age_group"])]
    start, end = filters["date_range"]
    out = out[
        (out["TransactionDate"] >= pd.Timestamp(start))
        & (out["TransactionDate"] <= pd.Timestamp(end))
    ]
    return out


def kpi_card(col, title, value, icon):
    """Render a single KPI card using custom HTML/CSS."""
    col.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-title">{icon} {title}</div>
            <div class="kpi-value">{value}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def section_title(title, subtitle=None):
    st.markdown(f'<div class="section-header">{title}</div>', unsafe_allow_html=True)
    if subtitle:
        st.markdown(f'<div class="section-sub">{subtitle}</div>', unsafe_allow_html=True)


def insight_box(text, kind="default"):
    """Render a single insight statement, color-coded by category
    (growth / warning / strategy) so the three requirement areas are
    visually distinguishable at a glance."""
    css_class = f"insight-box {kind}".strip()
    st.markdown(f'<div class="{css_class}">{text}</div>', unsafe_allow_html=True)


def compute_segment_trends(df: pd.DataFrame):
    """
    Compare each segment's first available month vs its most recent
    available month (within the currently filtered data) on both revenue
    and transaction volume. This is what turns a snapshot dashboard into
    one that can flag *emerging* growth or *early* decline, rather than
    only reporting current totals.

    Returns
    -------
    trend_df : pd.DataFrame indexed by segment with columns:
        revenue_first, revenue_last, revenue_change_pct,
        txn_first, txn_last, txn_change_pct
    has_multi_month : bool — False if the filtered data only spans one
        month, in which case trend claims are not meaningful and the
        caller should fall back to snapshot-only language.
    """
    months = df["TransactionDate"].dt.to_period("M")
    unique_months = sorted(months.unique())
    has_multi_month = len(unique_months) >= 2

    if not has_multi_month:
        return None, has_multi_month

    first_month, last_month = unique_months[0], unique_months[-1]
    tmp = df.assign(Month=months)

    rev = tmp.groupby(["label", "Month"])["PurchaseAmount"].sum().unstack(fill_value=0)
    txn = tmp.groupby(["label", "Month"])["TransactionID"].count().unstack(fill_value=0)

    trend_df = pd.DataFrame(index=rev.index)
    trend_df["revenue_first"] = rev.get(first_month, 0)
    trend_df["revenue_last"] = rev.get(last_month, 0)
    trend_df["txn_first"] = txn.get(first_month, 0)
    trend_df["txn_last"] = txn.get(last_month, 0)

    def pct_change(first, last):
        if first > 0:
            return (last - first) / first * 100
        return float("inf") if last > 0 else 0.0

    trend_df["revenue_change_pct"] = trend_df.apply(
        lambda r: pct_change(r["revenue_first"], r["revenue_last"]), axis=1
    )
    trend_df["txn_change_pct"] = trend_df.apply(
        lambda r: pct_change(r["txn_first"], r["txn_last"]), axis=1
    )
    return trend_df, has_multi_month


# ---------------------------------------------------------------------------
# LOAD DATA
# ---------------------------------------------------------------------------
try:
    raw_df, quality_report = load_and_clean_data(DATA_PATH)
except FileNotFoundError:
    st.error(
        f"Could not find '{DATA_PATH}'. Please place the NR_dataset.xlsx file "
        "in the same folder as app.py."
    )
    st.stop()

# ---------------------------------------------------------------------------
# HEADER
# ---------------------------------------------------------------------------
st.markdown(
    """
    <h1 style="margin-bottom:0;">📊 NovaRetail Customer Intelligence Dashboard</h1>
    <p style="color:#667085; font-size:16px; margin-top:4px;">
        Executive view of revenue, customer segments, and retention risk
    </p>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# SIDEBAR FILTERS
# ---------------------------------------------------------------------------
st.sidebar.header("🔎 Filters")

min_date = raw_df["TransactionDate"].min().date()
max_date = raw_df["TransactionDate"].max().date()

filters = {
    "segment": st.sidebar.multiselect(
        "Customer Segment", sorted(raw_df["label"].unique()), help="Filter by behavioral segment"
    ),
    "category": st.sidebar.multiselect(
        "Product Category", sorted(raw_df["ProductCategory"].unique())
    ),
    "region": st.sidebar.multiselect(
        "Customer Region", sorted(raw_df["CustomerRegion"].unique())
    ),
    "channel": st.sidebar.multiselect(
        "Retail Channel", sorted(raw_df["RetailChannel"].unique())
    ),
    "gender": st.sidebar.multiselect(
        "Customer Gender", sorted(raw_df["CustomerGender"].unique())
    ),
    "age_group": st.sidebar.multiselect(
        "Customer Age Group", sorted(raw_df["CustomerAgeGroup"].unique())
    ),
    "date_range": st.sidebar.date_input(
        "Transaction Date Range",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date,
    ),
}

# date_input can return a single date while the user is mid-selection.
if not isinstance(filters["date_range"], tuple) or len(filters["date_range"]) != 2:
    filters["date_range"] = (min_date, max_date)

df = apply_filters(raw_df, filters)

if df.empty:
    st.warning("No transactions match the selected filters. Please broaden your selection.")
    st.stop()

st.sidebar.markdown("---")
st.sidebar.caption(f"Showing **{len(df)}** of **{len(raw_df)}** cleaned transactions.")

# ---------------------------------------------------------------------------
# EXECUTIVE KPI CARDS
# ---------------------------------------------------------------------------
section_title("Executive Summary")

total_revenue = df["PurchaseAmount"].sum()
total_customers = df["CustomerID"].nunique()
total_transactions = len(df)
avg_purchase = df["PurchaseAmount"].mean()
avg_satisfaction = df["CustomerSatisfaction"].mean()
top_segment = df.groupby("label")["PurchaseAmount"].sum().idxmax()
top_region = df.groupby("CustomerRegion")["PurchaseAmount"].sum().idxmax()

kpi_cols = st.columns(7)
kpi_card(kpi_cols[0], "Total Revenue", f"${total_revenue:,.0f}", "💰")
kpi_card(kpi_cols[1], "Total Customers", f"{total_customers:,}", "👥")
kpi_card(kpi_cols[2], "Total Transactions", f"{total_transactions:,}", "🧾")
kpi_card(kpi_cols[3], "Avg. Purchase", f"${avg_purchase:,.2f}", "🛒")
kpi_card(kpi_cols[4], "Avg. Satisfaction", f"{avg_satisfaction:.2f} / 5", "⭐")
kpi_card(kpi_cols[5], "Top Segment", top_segment, "🚀")
kpi_card(kpi_cols[6], "Top Region", top_region, "🌍")

st.markdown("<br>", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# REVENUE BREAKDOWN CHARTS
# ---------------------------------------------------------------------------
section_title("Revenue Breakdown", "How revenue is distributed across segments, products, and geography")

row1_col1, row1_col2 = st.columns(2)

with row1_col1:
    seg_rev = (
        df.groupby("label")["PurchaseAmount"].sum().sort_values(ascending=False).reset_index()
    )
    fig = px.bar(
        seg_rev,
        x="label",
        y="PurchaseAmount",
        title="Revenue by Customer Segment",
        labels={"label": "Segment", "PurchaseAmount": "Revenue ($)"},
        color="label",
        color_discrete_sequence=COLOR_SEQUENCE,
        text_auto=".2s",
    )
    fig.update_layout(showlegend=False, title_x=0.02)
    st.plotly_chart(fig, use_container_width=True)

with row1_col2:
    cat_rev = (
        df.groupby("ProductCategory")["PurchaseAmount"]
        .sum()
        .sort_values(ascending=True)
        .reset_index()
    )
    fig = px.bar(
        cat_rev,
        x="PurchaseAmount",
        y="ProductCategory",
        orientation="h",
        title="Revenue by Product Category",
        labels={"ProductCategory": "Category", "PurchaseAmount": "Revenue ($)"},
        color="PurchaseAmount",
        color_continuous_scale="Blues",
        text_auto=".2s",
    )
    fig.update_layout(coloraxis_showscale=False, title_x=0.02)
    st.plotly_chart(fig, use_container_width=True)

row2_col1, row2_col2 = st.columns(2)

with row2_col1:
    region_rev = (
        df.groupby("CustomerRegion")["PurchaseAmount"].sum().sort_values(ascending=False).reset_index()
    )
    fig = px.bar(
        region_rev,
        x="CustomerRegion",
        y="PurchaseAmount",
        title="Revenue by Region",
        labels={"CustomerRegion": "Region", "PurchaseAmount": "Revenue ($)"},
        color="CustomerRegion",
        color_discrete_sequence=COLOR_SEQUENCE,
        text_auto=".2s",
    )
    fig.update_layout(showlegend=False, title_x=0.02)
    st.plotly_chart(fig, use_container_width=True)

with row2_col2:
    channel_rev = df.groupby("RetailChannel")["PurchaseAmount"].sum().reset_index()
    fig = px.pie(
        channel_rev,
        names="RetailChannel",
        values="PurchaseAmount",
        title="Revenue by Retail Channel",
        hole=0.55,
        color="RetailChannel",
        color_discrete_map=CHANNEL_COLORS,
    )
    fig.update_traces(textinfo="percent+label")
    fig.update_layout(title_x=0.02)
    st.plotly_chart(fig, use_container_width=True)

# ---------------------------------------------------------------------------
# TRENDS & SATISFACTION
# ---------------------------------------------------------------------------
section_title("Trends & Customer Satisfaction")

row3_col1, row3_col2 = st.columns(2)

with row3_col1:
    # Segment-level (rather than aggregate) monthly revenue trend. Plotting
    # each segment as its own line surfaces *emerging* growth or decline —
    # e.g. a segment's line climbing month-over-month (growth signal) or
    # dropping toward zero (early warning signal) — which a single blended
    # revenue line cannot show.
    monthly_segment = (
        df.assign(Month=df["TransactionDate"].dt.to_period("M").dt.to_timestamp())
        .groupby(["Month", "label"])["PurchaseAmount"]
        .sum()
        .reset_index()
    )
    monthly_segment["MonthLabel"] = monthly_segment["Month"].dt.strftime("%b %Y")
    fig = px.line(
        monthly_segment,
        x="MonthLabel",
        y="PurchaseAmount",
        color="label",
        markers=True,
        title="Segment Revenue Trend by Month",
        labels={"PurchaseAmount": "Revenue ($)", "MonthLabel": "Month", "label": "Segment"},
        color_discrete_sequence=COLOR_SEQUENCE,
    )
    fig.update_layout(title_x=0.02, legend_title_text="Segment")
    st.plotly_chart(fig, use_container_width=True)
    if monthly_segment["Month"].nunique() < 3:
        st.caption(
            "⚠️ Limited date range in the current data/filters — trend direction is "
            "indicative, not yet statistically robust. More months of data will "
            "sharpen this signal."
        )


with row3_col2:
    fig = px.histogram(
        df,
        x="CustomerSatisfaction",
        nbins=5,
        title="Customer Satisfaction Distribution",
        labels={"CustomerSatisfaction": "Satisfaction (1-5)"},
        color_discrete_sequence=["#2c5282"],
    )
    fig.update_layout(bargap=0.15, title_x=0.02)
    st.plotly_chart(fig, use_container_width=True)

row4_col1, row4_col2 = st.columns(2)

with row4_col1:
    fig = px.box(
        df,
        x="label",
        y="CustomerSatisfaction",
        title="Customer Satisfaction by Segment",
        labels={"label": "Segment", "CustomerSatisfaction": "Satisfaction (1-5)"},
        color="label",
        color_discrete_sequence=COLOR_SEQUENCE,
    )
    fig.update_layout(showlegend=False, title_x=0.02)
    st.plotly_chart(fig, use_container_width=True)

with row4_col2:
    age_rev = (
        df.groupby("CustomerAgeGroup")["PurchaseAmount"].sum().reset_index()
    )
    age_order = ["18-24", "25-34", "35-44", "45-54", "55+"]
    age_rev["CustomerAgeGroup"] = pd.Categorical(
        age_rev["CustomerAgeGroup"], categories=age_order, ordered=True
    )
    age_rev = age_rev.sort_values("CustomerAgeGroup")
    fig = px.bar(
        age_rev,
        x="CustomerAgeGroup",
        y="PurchaseAmount",
        title="Revenue by Age Group",
        labels={"CustomerAgeGroup": "Age Group", "PurchaseAmount": "Revenue ($)"},
        color_discrete_sequence=["#e2a13c"],
        text_auto=".2s",
    )
    fig.update_layout(title_x=0.02)
    st.plotly_chart(fig, use_container_width=True)

# ---------------------------------------------------------------------------
# REVENUE HEATMAP
# ---------------------------------------------------------------------------
section_title("Revenue Heatmap", "Region × Product Category")

heatmap_data = df.pivot_table(
    index="CustomerRegion", columns="ProductCategory", values="PurchaseAmount", aggfunc="sum", fill_value=0
)
fig = go.Figure(
    data=go.Heatmap(
        z=heatmap_data.values,
        x=heatmap_data.columns,
        y=heatmap_data.index,
        colorscale="Blues",
        hovertemplate="Region: %{y}<br>Category: %{x}<br>Revenue: $%{z:,.0f}<extra></extra>",
    )
)
fig.update_layout(title="Total Revenue: Region vs Product Category", title_x=0.02, height=420)
st.plotly_chart(fig, use_container_width=True)

# ---------------------------------------------------------------------------
# TOP CUSTOMERS TABLE
# ---------------------------------------------------------------------------
section_title("Top Customers", "Ranked by total revenue contribution")

top_customers = (
    df.groupby("CustomerID")
    .agg(
        Total_Revenue=("PurchaseAmount", "sum"),
        Num_Transactions=("TransactionID", "count"),
        Avg_Purchase=("PurchaseAmount", "mean"),
        Segment=("label", lambda x: x.mode().iloc[0] if not x.mode().empty else "Unknown"),
    )
    .reset_index()
    .sort_values("Total_Revenue", ascending=False)
)
top_customers.columns = [
    "Customer ID",
    "Total Revenue",
    "Number of Transactions",
    "Average Purchase Amount",
    "Customer Segment",
]

st.dataframe(
    top_customers.style.format(
        {"Total Revenue": "${:,.2f}", "Average Purchase Amount": "${:,.2f}"}
    ),
    use_container_width=True,
    height=380,
)

# ---------------------------------------------------------------------------
# KEY BUSINESS INSIGHTS (auto-generated)
# ---------------------------------------------------------------------------
section_title(
    "Key Business Insights",
    "Automatically generated, data-driven recommendations for commercial and marketing decision-making",
)

seg_totals = df.groupby("label")["PurchaseAmount"].sum().sort_values(ascending=False)
seg_satisfaction = df.groupby("label")["CustomerSatisfaction"].mean()
region_totals = df.groupby("CustomerRegion")["PurchaseAmount"].sum().sort_values(ascending=False)
cat_totals = df.groupby("ProductCategory")["PurchaseAmount"].sum().sort_values(ascending=False)
channel_totals = df.groupby("RetailChannel")["PurchaseAmount"].sum().sort_values(ascending=False)

highest_segment = seg_totals.index[0]
lowest_segment = seg_totals.index[-1]
best_region = region_totals.index[0]
worst_region = region_totals.index[-1]
top_category = cat_totals.index[0]
lowest_satisfaction_segment = seg_satisfaction.idxmin()
strongest_channel = channel_totals.index[0]

decline_share = (
    (df["label"] == "Decline").sum() / len(df) * 100 if "Decline" in df["label"].values else 0
)

trend_df, has_multi_month = compute_segment_trends(df)

# ============================================================
# 1) GROWTH OPPORTUNITIES — potential/emerging growth within
#    the existing customer base.
# ============================================================
st.markdown('<div class="insight-subheader">📈 Growth Opportunities</div>', unsafe_allow_html=True)

insight_box(
    f"**Segment to expand:** '{highest_segment}' is already the top revenue segment "
    f"(${seg_totals.iloc[0]:,.0f}); its customers are the best-fit audience for upsell and "
    f"loyalty offers because they've already demonstrated high spend intent.",
    "growth",
)
insight_box(
    f"**Category to invest in:** '{top_category}' is the strongest revenue driver "
    f"(${cat_totals.iloc[0]:,.0f}). Expanding inventory, promotion, and cross-sell of this "
    f"category to other segments/regions is the clearest near-term revenue lever.",
    "growth",
)
insight_box(
    f"**Geographic expansion:** {best_region} outperforms all other regions "
    f"(${region_totals.iloc[0]:,.0f}) — a strong candidate for increased marketing spend "
    f"and potential replication of what's working there in other regions.",
    "growth",
)

if has_multi_month:
    emerging = trend_df[trend_df["revenue_change_pct"] > 0].sort_values(
        "revenue_change_pct", ascending=False
    )
    if not emerging.empty:
        top_emerging = emerging.index[0]
        change = emerging.iloc[0]["revenue_change_pct"]
        change_text = "a new revenue stream (0 → active)" if change == float("inf") else f"+{change:.0f}%"
        insight_box(
            f"**Emerging trend:** '{top_emerging}' segment revenue moved {change_text} between "
            f"the earliest and most recent month in view — an early sign of momentum worth "
            f"reinforcing with timely, targeted offers.",
            "growth",
        )
    else:
        insight_box(
            "**Emerging trend:** no segment shows month-over-month revenue growth in the "
            "current selection — treat category/region-level opportunities above as the "
            "primary growth levers until a positive trend emerges.",
            "growth",
        )
else:
    insight_box(
        "**Emerging trend:** the current filters span only one month, so month-over-month "
        "growth cannot be computed yet. Widen the Transaction Date Range filter to reveal "
        "trend-based (rather than snapshot-based) growth signals.",
        "growth",
    )

# ============================================================
# 2) EARLY WARNING SIGNALS — detection of decline or reduced
#    engagement before it shows up in headline revenue.
# ============================================================
st.markdown('<div class="insight-subheader">⚠️ Early Warning Signals</div>', unsafe_allow_html=True)

insight_box(
    f"**Weakest segment today:** '{lowest_segment}' contributes the least revenue "
    f"(${seg_totals.iloc[-1]:,.0f}) of all segments in the current view.",
    "warning",
)
insight_box(
    f"**Satisfaction risk:** '{lowest_satisfaction_segment}' reports the lowest average "
    f"satisfaction ({seg_satisfaction.min():.2f}/5) — satisfaction typically drops before "
    f"revenue does, making this the earliest warning signal available in the data.",
    "warning",
)
insight_box(
    f"**Segment at greatest risk:** 'Decline' customers represent {decline_share:.1f}% of "
    f"transactions in the current view; without intervention, this share is likely to grow.",
    "warning",
)
insight_box(
    f"**Region needing attention:** {worst_region} underperforms every other region "
    f"(${region_totals.iloc[-1]:,.0f}) — worth investigating whether this reflects reduced "
    f"local engagement or a channel/assortment gap.",
    "warning",
)

if has_multi_month:
    declining = trend_df[trend_df["revenue_change_pct"] < 0].sort_values("revenue_change_pct")
    dropped_out = trend_df[(trend_df["txn_last"] == 0) & (trend_df["txn_first"] > 0)]

    if not dropped_out.empty:
        vanished = ", ".join(dropped_out.index.tolist())
        insight_box(
            f"**Engagement drop-off:** the '{vanished}' segment(s) recorded transactions in "
            f"the earliest month but **zero transactions in the most recent month** — a "
            f"stronger early-warning signal than a revenue decline alone, since it suggests "
            f"these customers have stopped engaging entirely.",
            "warning",
        )
    elif not declining.empty:
        worst_trend_segment = declining.index[0]
        change = declining.iloc[0]["revenue_change_pct"]
        insight_box(
            f"**Declining trend:** '{worst_trend_segment}' segment revenue fell {change:.0f}% "
            f"between the earliest and most recent month in view — an emerging decline signal "
            f"worth acting on before it fully materializes in headline revenue.",
            "warning",
        )
    else:
        insight_box(
            "**Declining trend:** no segment shows a month-over-month revenue decline in the "
            "current selection — early-warning monitoring should continue as new data arrives.",
            "warning",
        )
else:
    insight_box(
        "**Declining trend:** the current filters span only one month, so early decline "
        "cannot yet be distinguished from a low-but-stable segment. Widen the Transaction "
        "Date Range filter to enable trend-based early-warning detection.",
        "warning",
    )

# ============================================================
# 3) STRATEGIC RECOMMENDATIONS — data-driven actions for
#    commercial and marketing initiatives.
# ============================================================
st.markdown('<div class="insight-subheader">🎯 Strategic Recommendations</div>', unsafe_allow_html=True)

insight_box(
    f"**Marketing action:** cross-promote '{top_category}' — the top revenue category — to "
    f"customers in the '{lowest_segment}' segment to lift their average spend toward "
    f"higher-performing segments.",
    "strategy",
)
insight_box(
    f"**Retention action:** launch a satisfaction-recovery program targeted at the "
    f"'{lowest_satisfaction_segment}' segment before they migrate into 'Decline'.",
    "strategy",
)
insight_box(
    f"**Channel action:** {strongest_channel} drives the most revenue "
    f"(${channel_totals.iloc[0]:,.0f}); ensure staffing, fulfillment, and marketing capacity "
    f"scale with this channel's demand rather than being split evenly by default.",
    "strategy",
)
insight_box(
    f"**Executive recommendation:** concentrate retention budget on '{highest_segment}' and "
    f"'{lowest_satisfaction_segment}' simultaneously — protect the most valuable segment while "
    f"addressing the segment most likely to churn next. This pairs the clearest growth "
    f"opportunity with the clearest warning sign into a single, prioritized action.",
    "strategy",
)

# ---------------------------------------------------------------------------
# DATA QUALITY REPORT
# ---------------------------------------------------------------------------
with st.expander("🔍 Data Quality Report", expanded=False):
    st.markdown(f"**Starting rows:** {quality_report['starting_rows']}")
    st.markdown(f"**Final rows after cleaning:** {quality_report['final_rows']}")

    st.markdown("**Missing values detected (before cleaning):**")
    if quality_report["missing_values_before"]:
        st.table(pd.DataFrame(
            list(quality_report["missing_values_before"].items()),
            columns=["Column", "Missing Count"],
        ))
    else:
        st.write("No missing values detected.")

    st.markdown("**Missing value handling actions:**")
    for action in quality_report["missing_values_fixed"] or ["None required."]:
        st.write(f"- {action}")

    st.markdown(f"**Duplicate rows removed:** {quality_report['duplicate_rows_removed']}")
    st.markdown(
        f"**Duplicate TransactionIDs flagged (not removed — see code comments):** "
        f"{quality_report['duplicate_ids_flagged']}"
    )

    st.markdown("**Data type conversions:**")
    for action in quality_report["type_conversions"] or ["No conversions were necessary."]:
        st.write(f"- {action}")

    st.markdown("**Invalid value handling:**")
    for action in quality_report["invalid_records"] or ["No invalid records found."]:
        st.write(f"- {action}")

    st.markdown(
        f"**Outliers detected in PurchaseAmount (IQR method):** "
        f"{quality_report['outliers_detected']} (retained in all analysis)"
    )
    st.markdown(f"**Total records excluded:** {quality_report['rows_excluded']}")

    st.caption(
        "Assumption: ProductCategory and CustomerAgeGroup values were standardized "
        "(e.g. 'Fashion Accessories' → 'Clothing & Fashion', '55-64' → '55+') to keep "
        "executive-facing charts readable. See CATEGORY_MAP / AGE_GROUP_MAP in the source code."
    )

st.markdown("---")
st.caption("NovaRetail Customer Intelligence Dashboard · Built with Streamlit & Plotly")
