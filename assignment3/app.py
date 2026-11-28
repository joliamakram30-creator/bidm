
# ============================================================
# EXECUTIVE RETAIL SALES DASHBOARD
# Business Intelligence & Data Analytics
# Dataset: UCI Online Retail
# ============================================================

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from pathlib import Path


# ============================================================
# 1. PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Executive Retail Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)


# ============================================================
# 2. CUSTOM DESIGN
# ============================================================

st.markdown("""
<style>

/* Main background */
.stApp {
    background: #0b1020;
    color: #f1f5f9;
}

header[data-testid="stHeader"] {
    background: #0b1020;
}

.main .block-container {
    max-width: 1500px;
    padding-top: 1.5rem;
    padding-bottom: 2rem;
}

/* Sidebar */
[data-testid="stSidebar"] {
    background: #111a2e;
    border-right: 1px solid #263653;
}

[data-testid="stSidebar"] * {
    color: #e2e8f0 !important;
}

[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    color: #ffffff !important;
}

/* Main typography */
h1, h2, h3, h4 {
    color: #f8fafc !important;
    font-weight: 700 !important;
}

p, label, span {
    color: #e2e8f0;
}

.main-title {
    font-size: 36px;
    font-weight: 800;
    color: #ffffff !important;
    margin-bottom: 0;
}

.sub-title {
    color: #94a3b8 !important;
    font-size: 14px;
    margin-top: 4px;
    margin-bottom: 20px;
}

/* KPI cards */
div[data-testid="stMetric"] {
    background: linear-gradient(145deg, #172554, #172033);
    border: 1px solid #334b70;
    padding: 18px;
    border-radius: 14px;
    box-shadow: 0 5px 18px rgba(0,0,0,0.18);
}

div[data-testid="stMetric"] label {
    color: #cbd5e1 !important;
    font-size: 13px !important;
}

div[data-testid="stMetric"] [data-testid="stMetricValue"] {
    color: #38bdf8 !important;
    font-size: 25px !important;
    font-weight: 750 !important;
}

/* Tabs */
.stTabs [data-baseweb="tab-list"] {
    gap: 8px;
    background: #111a2e;
    padding: 9px;
    border-radius: 12px;
}

.stTabs [data-baseweb="tab"] {
    background: transparent;
    border-radius: 8px;
    color: #cbd5e1 !important;
    padding: 10px 16px;
    font-weight: 600;
}

.stTabs [aria-selected="true"] {
    background: #1d4ed8 !important;
    color: #ffffff !important;
}

.stTabs [data-baseweb="tab-highlight"] {
    background: #38bdf8;
}

/* Inputs */
.stSelectbox label,
.stDateInput label,
.stTextInput label {
    color: #e2e8f0 !important;
    font-weight: 600 !important;
}

.stSelectbox div[data-baseweb="select"],
.stDateInput input,
.stTextInput input {
    background-color: #1e293b !important;
    color: #ffffff !important;
    border-color: #475569 !important;
    border-radius: 9px !important;
}

/* Charts */
div[data-testid="stPlotlyChart"] {
    background: #111a2e;
    border: 1px solid #263653;
    border-radius: 14px;
    padding: 8px;
    margin-bottom: 12px;
}

/* Buttons */
.stButton button,
.stDownloadButton button {
    background: linear-gradient(90deg, #2563eb, #7c3aed);
    color: white !important;
    border: none;
    border-radius: 9px;
    font-weight: 600;
}

/* Tables */
[data-testid="stDataFrame"] {
    border: 1px solid #334155;
    border-radius: 10px;
}

/* Dividers and captions */
hr {
    border-color: #334155 !important;
}

[data-testid="stCaptionContainer"] {
    color: #94a3b8 !important;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 3. LOAD DATASET
# ============================================================

@st.cache_data
def load_data():

    data_path = Path(__file__).resolve().parent / "data" / "Online Retail.xlsx"

    if not data_path.exists():
        raise FileNotFoundError(
            f"Dataset file was not found at: {data_path}. "
            "Make sure the Excel file is inside the data folder."
        )

    data = pd.read_excel(data_path)

    data.columns = data.columns.str.strip()

    data["InvoiceNo"] = data["InvoiceNo"].astype(str).str.strip()

    data["InvoiceDate"] = pd.to_datetime(
        data["InvoiceDate"],
        errors="coerce"
    )

    data["Quantity"] = pd.to_numeric(
        data["Quantity"],
        errors="coerce"
    )

    data["UnitPrice"] = pd.to_numeric(
        data["UnitPrice"],
        errors="coerce"
    )

    data["Country"] = data["Country"].fillna("Unknown")

    data["Description"] = data["Description"].fillna(
        "Unknown Product"
    )

    return data


try:
    df = load_data()

except Exception as error:
    st.error(f"Could not load dataset: {error}")
    st.info("Make sure Online Retail.xlsx is inside the data folder next to app.py.")
    st.stop()


# ============================================================
# 4. DATA PREPARATION
# ============================================================

df = df.dropna(
    subset=["InvoiceDate", "Quantity", "UnitPrice"]
).copy()

df["Revenue"] = df["Quantity"] * df["UnitPrice"]

df["IsCancelled"] = (
    df["InvoiceNo"].str.upper().str.startswith("C")
)

df["Month"] = df["InvoiceDate"].dt.to_period("M").astype(str)

df["Hour"] = df["InvoiceDate"].dt.hour


# Sales transactions
sales_data = df[
    (df["Quantity"] > 0) &
    (df["UnitPrice"] > 0) &
    (~df["IsCancelled"])
].copy()


# Return transactions
returns_data = df[
    (df["Quantity"] < 0) &
    (~df["IsCancelled"])
].copy()


# Cancelled invoices
cancelled_data = df[
    df["IsCancelled"]
].copy()


# ============================================================
# 5. DASHBOARD HEADER
# ============================================================

st.markdown(
    '<p class="main-title">📊 Executive Retail Sales Dashboard</p>',
    unsafe_allow_html=True
)

st.markdown(
    '<p class="sub-title">'
    'Business Intelligence | Retail Performance | Data Analytics'
    '</p>',
    unsafe_allow_html=True
)


# ============================================================
# 6. SIDEBAR FILTERS
# ============================================================

st.sidebar.title("🎛️ Dashboard Filters")

st.sidebar.caption("Customize your analysis")

min_date = sales_data["InvoiceDate"].min().date()
max_date = sales_data["InvoiceDate"].max().date()

date_range = st.sidebar.date_input(
    "Select Date Range",
    value=(min_date, max_date),
    min_value=min_date,
    max_value=max_date
)

countries = sorted(
    sales_data["Country"].unique().tolist()
)

selected_country = st.sidebar.selectbox(
    "Select Country",
    ["All Countries"] + countries
)

st.sidebar.divider()

st.sidebar.markdown("### 📁 Dataset Information")
st.sidebar.caption("Dataset: UCI Online Retail")
st.sidebar.caption("Currency: GBP (£)")
st.sidebar.caption("Source: Online Retail Transactions")

st.sidebar.divider()

st.sidebar.caption(
    "Use the filters above to update all dashboard sections."
)


# ============================================================
# 7. APPLY FILTERS
# ============================================================

if isinstance(date_range, (tuple, list)) and len(date_range) == 2:
    start_date, end_date = date_range
else:
    start_date, end_date = min_date, max_date


def apply_filters(data):

    result = data[
        (data["InvoiceDate"].dt.date >= start_date) &
        (data["InvoiceDate"].dt.date <= end_date)
    ].copy()

    if selected_country != "All Countries":
        result = result[
            result["Country"] == selected_country
        ]

    return result


filtered_sales = apply_filters(sales_data)

filtered_returns = apply_filters(returns_data)

filtered_cancelled = apply_filters(cancelled_data)


# ============================================================
# 8. CALCULATE KPIs
# ============================================================

total_revenue = filtered_sales["Revenue"].sum()

total_orders = filtered_sales["InvoiceNo"].nunique()

total_customers = filtered_sales["CustomerID"].nunique()

total_units = filtered_sales["Quantity"].sum()

average_order_value = (
    total_revenue / total_orders
    if total_orders > 0 else 0
)

total_returns_value = abs(
    filtered_returns["Revenue"].sum()
)

total_return_units = abs(
    filtered_returns["Quantity"].sum()
)

total_cancelled = filtered_cancelled["InvoiceNo"].nunique()


# ============================================================
# 9. CHART STYLE
# ============================================================

def style_chart(fig, height=370):

    fig.update_layout(
        template="plotly_dark",
        paper_bgcolor="#111a2e",
        plot_bgcolor="#111a2e",
        font=dict(
            color="#e2e8f0",
            family="Arial"
        ),
        height=height,
        margin=dict(l=25, r=25, t=65, b=35),
        title_font=dict(
            size=17,
            color="#f8fafc"
        ),
        legend=dict(
            bgcolor="rgba(0,0,0,0)"
        )
    )

    fig.update_xaxes(
        gridcolor="#263653",
        zerolinecolor="#263653"
    )

    fig.update_yaxes(
        gridcolor="#263653",
        zerolinecolor="#263653"
    )

    return fig


# ============================================================
# 10. DASHBOARD TABS
# ============================================================

tab_overview, tab_sales, tab_products, tab_customers, tab_returns, tab_data = st.tabs([
    "🏠 Overview",
    "📈 Sales Analysis",
    "🏆 Products",
    "👥 Customers",
    "↩️ Returns",
    "🔎 Data Explorer"
])


# ============================================================
# TAB 1: EXECUTIVE OVERVIEW
# ============================================================

with tab_overview:

    st.subheader("Executive Overview")

    st.caption(
        "A quick summary of the selected retail business performance."
    )

    if filtered_sales.empty:

        st.warning("No sales data found for the selected filters.")

    else:

        # KPI ROW 1
        c1, c2, c3, c4 = st.columns(4)

        c1.metric(
            "💰 Total Revenue",
            f"£{total_revenue:,.2f}"
        )

        c2.metric(
            "🧾 Total Orders",
            f"{total_orders:,}"
        )

        c3.metric(
            "👥 Customers",
            f"{total_customers:,}"
        )

        c4.metric(
            "📦 Units Sold",
            f"{total_units:,.0f}"
        )

        # KPI ROW 2
        c5, c6, c7 = st.columns(3)

        c5.metric(
            "🛍️ Average Order Value",
            f"£{average_order_value:,.2f}"
        )

        c6.metric(
            "↩️ Returned Value",
            f"£{total_returns_value:,.2f}"
        )

        c7.metric(
            "❌ Cancelled Invoices",
            f"{total_cancelled:,}"
        )

        st.divider()

        # Revenue Trend
        monthly_sales = (
            filtered_sales.groupby("Month", as_index=False)["Revenue"]
            .sum()
            .sort_values("Month")
        )

        fig_trend = px.line(
            monthly_sales,
            x="Month",
            y="Revenue",
            markers=True,
            title="Monthly Revenue Trend",
            color_discrete_sequence=["#38bdf8"]
        )

        fig_trend.update_traces(
            line=dict(width=3),
            marker=dict(size=8)
        )

        fig_trend = style_chart(fig_trend, 350)

        # Country Chart
        country_sales = (
            filtered_sales.groupby("Country", as_index=False)["Revenue"]
            .sum()
            .sort_values("Revenue", ascending=False)
            .head(8)
        )

        fig_country = px.bar(
            country_sales.sort_values("Revenue"),
            x="Revenue",
            y="Country",
            orientation="h",
            title="Top Countries by Revenue",
            color="Revenue",
            color_continuous_scale="Tealgrn"
        )

        fig_country.update_layout(
            coloraxis_showscale=False
        )

        fig_country = style_chart(fig_country, 350)

        col1, col2 = st.columns(2)

        with col1:
            st.plotly_chart(
                fig_trend,
                width="stretch"
            )

        with col2:
            st.plotly_chart(
                fig_country,
                width="stretch"
            )

        st.divider()

        # Revenue Distribution
        fig_distribution = px.pie(
            country_sales,
            names="Country",
            values="Revenue",
            title="Revenue Distribution by Country",
            hole=0.55,
            color_discrete_sequence=px.colors.qualitative.Bold
        )

        fig_distribution.update_traces(
            textposition="inside",
            textinfo="percent"
        )

        fig_distribution = style_chart(
            fig_distribution,
            350
        )

        st.plotly_chart(
            fig_distribution,
            width="stretch"
        )


# ============================================================
# TAB 2: SALES ANALYSIS
# ============================================================

with tab_sales:

    st.subheader("📈 Sales Performance Analysis")

    st.caption(
        "Explore revenue trends and customer shopping behavior."
    )

    if filtered_sales.empty:

        st.warning("No sales data available.")

    else:

        # Monthly Revenue
        monthly_sales = (
            filtered_sales.groupby("Month", as_index=False)
            .agg(
                Revenue=("Revenue", "sum"),
                Orders=("InvoiceNo", "nunique")
            )
            .sort_values("Month")
        )

        fig_monthly = px.area(
            monthly_sales,
            x="Month",
            y="Revenue",
            title="Monthly Revenue Performance",
            color_discrete_sequence=["#38bdf8"]
        )

        fig_monthly = style_chart(fig_monthly, 390)

        st.plotly_chart(
            fig_monthly,
            width="stretch"
        )

        col1, col2 = st.columns(2)

        with col1:

            fig_orders = px.bar(
                monthly_sales,
                x="Month",
                y="Orders",
                title="Monthly Number of Orders",
                color="Orders",
                color_continuous_scale="Blues"
            )

            fig_orders.update_layout(
                coloraxis_showscale=False
            )

            fig_orders = style_chart(fig_orders)

            st.plotly_chart(
                fig_orders,
                width="stretch"
            )

        with col2:

            hourly_sales = (
                filtered_sales.groupby("Hour", as_index=False)
                .agg(
                    Total_Orders=("InvoiceNo", "nunique"),
                    Revenue=("Revenue", "sum")
                )
            )

            fig_hours = px.bar(
                hourly_sales,
                x="Hour",
                y="Total_Orders",
                title="Orders by Hour of Day",
                color="Total_Orders",
                color_continuous_scale="Teal"
            )

            fig_hours.update_layout(
                coloraxis_showscale=False
            )

            fig_hours = style_chart(fig_hours)

            st.plotly_chart(
                fig_hours,
                width="stretch"
            )

        st.subheader("Sales Summary")

        st.dataframe(
            monthly_sales,
            width="stretch",
            hide_index=True
        )


# ============================================================
# TAB 3: PRODUCT ANALYSIS
# ============================================================

with tab_products:

    st.subheader("🏆 Product Performance")

    st.caption(
        "Identify the products generating the highest revenue."
    )

    if filtered_sales.empty:

        st.warning("No product data available.")

    else:

        product_sales = (
            filtered_sales.groupby("Description", as_index=False)
            .agg(
                Total_Revenue=("Revenue", "sum"),
                Total_Quantity=("Quantity", "sum")
            )
            .sort_values("Total_Revenue", ascending=False)
            .head(10)
        )

        fig_products = px.bar(
            product_sales.sort_values("Total_Revenue"),
            x="Total_Revenue",
            y="Description",
            orientation="h",
            title="Top 10 Products by Revenue",
            color="Total_Revenue",
            color_continuous_scale="Sunset"
        )

        fig_products.update_layout(
            coloraxis_showscale=False
        )

        fig_products = style_chart(
            fig_products,
            450
        )

        st.plotly_chart(
            fig_products,
            width="stretch"
        )

        st.caption(
            "Products are ranked by revenue, not by quantity."
        )

        st.subheader("Product Details")

        st.dataframe(
            product_sales,
            width="stretch",
            hide_index=True
        )


# ============================================================
# TAB 4: CUSTOMER ANALYSIS
# ============================================================

with tab_customers:

    st.subheader("👥 Customer Insights")

    st.caption(
        "Understand customer spending and order behavior."
    )

    customer_sales = (
        filtered_sales.dropna(subset=["CustomerID"])
        .groupby("CustomerID", as_index=False)
        .agg(
            Total_Spending=("Revenue", "sum"),
            Total_Orders=("InvoiceNo", "nunique"),
            Total_Units=("Quantity", "sum")
        )
        .sort_values("Total_Spending", ascending=False)
        .head(10)
    )

    if customer_sales.empty:

        st.warning("No customer information available.")

    else:

        fig_customers = px.bar(
            customer_sales,
            x="CustomerID",
            y="Total_Spending",
            title="Top 10 Customers by Spending",
            color="Total_Spending",
            color_continuous_scale="Viridis"
        )

        fig_customers.update_layout(
            coloraxis_showscale=False
        )

        fig_customers = style_chart(
            fig_customers,
            400
        )

        st.plotly_chart(
            fig_customers,
            width="stretch"
        )

        st.subheader("Top Customers Details")

        st.dataframe(
            customer_sales,
            width="stretch",
            hide_index=True
        )


# ============================================================
# TAB 5: RETURNS AND CANCELLATIONS
# ============================================================

with tab_returns:

    st.subheader("↩️ Returns & Cancellations")

    st.caption(
        "Monitor returned products and cancelled invoices."
    )

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Returned Units",
        f"{total_return_units:,.0f}"
    )

    c2.metric(
        "Returned Value",
        f"£{total_returns_value:,.2f}"
    )

    c3.metric(
        "Cancelled Invoices",
        f"{total_cancelled:,}"
    )

    st.divider()

    col1, col2 = st.columns(2)

    with col1:

        st.markdown("### Return Information")

        st.metric(
            "Return Transactions",
            f"{len(filtered_returns):,}"
        )

        st.metric(
            "Returned Units",
            f"{total_return_units:,.0f}"
        )

    with col2:

        st.markdown("### Cancellation Information")

        st.metric(
            "Cancelled Records",
            f"{len(filtered_cancelled):,}"
        )

        st.metric(
            "Cancelled Invoices",
            f"{total_cancelled:,}"
        )

    if not filtered_returns.empty:

        return_summary = (
            filtered_returns.groupby("Country", as_index=False)
            .agg(
                Returned_Units=(
                    "Quantity",
                    lambda x: abs(x.sum())
                ),
                Returned_Value=(
                    "Revenue",
                    lambda x: abs(x.sum())
                )
            )
            .sort_values(
                "Returned_Value",
                ascending=False
            )
            .head(10)
        )

        fig_returns = px.bar(
            return_summary,
            x="Country",
            y="Returned_Value",
            title="Top Countries by Returned Value",
            color="Returned_Value",
            color_continuous_scale="Reds"
        )

        fig_returns.update_layout(
            coloraxis_showscale=False
        )

        fig_returns = style_chart(
            fig_returns,
            400
        )

        st.plotly_chart(
            fig_returns,
            width="stretch"
        )

        st.subheader("Returns Summary")

        st.dataframe(
            return_summary,
            width="stretch",
            hide_index=True
        )

    else:

        st.info("No return transactions found for this selection.")


# ============================================================
# TAB 6: DATA EXPLORER
# ============================================================

with tab_data:

    st.subheader("🔎 Sales Data Explorer")

    st.caption(
        "Search and explore individual sales transactions."
    )

    search_product = st.text_input(
        "Search for a product",
        placeholder="Enter product name..."
    )

    explorer_data = filtered_sales.copy()

    if search_product:

        explorer_data = explorer_data[
            explorer_data["Description"].str.contains(
                search_product,
                case=False,
                na=False
            )
        ]

    st.write(
        f"Found {len(explorer_data):,} matching transactions."
    )

    display_columns = [
        "InvoiceNo",
        "Description",
        "Quantity",
        "InvoiceDate",
        "UnitPrice",
        "Revenue",
        "Country",
        "CustomerID"
    ]

    st.dataframe(
        explorer_data[display_columns]
        .head(500)
        .astype(str),
        width="stretch",
        hide_index=True
    )

    st.caption(
        "The table displays up to 500 rows to keep the dashboard fast."
    )

    st.divider()

    st.subheader("Download Filtered Sales Data")

    export_data = explorer_data[
        display_columns
    ].head(5000)

    csv_data = export_data.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label="⬇️ Download Sales Data (First 5,000 Rows)",
        data=csv_data,
        file_name="retail_sales_data.csv",
        mime="text/csv"
    )

    st.caption(
        f"Exporting {len(export_data):,} rows out of "
        f"{len(explorer_data):,} matching transactions."
    )


# ============================================================
# 11. FOOTER
# ============================================================

st.divider()

st.markdown(
    """
    <div style="
        text-align:center;
        color:#94a3b8;
        padding:12px;
        font-size:13px;
    ">
        Executive Retail Sales Dashboard
        <br>
        Business Intelligence & Data Analytics
        <br>
        Built with Python | Streamlit | Pandas | Plotly
    </div>
    """,
    unsafe_allow_html=True
)
