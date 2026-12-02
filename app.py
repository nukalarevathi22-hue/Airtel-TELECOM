import streamlit as st
import pandas as pd
import plotly.express as px

# ---------------------------------------------------------
# Airtel Hyderabad Telecom KPI Analysis - Executive Overview
# ---------------------------------------------------------

st.set_page_config(
    page_title="Airtel Hyderabad | Executive Overview",
    page_icon="🔴",
    layout="wide"
)

AIRTEL_RED = "#E60000"
PALE_RED = "#FFF1F1"
DARK_TEXT = "#222222"

# Improve readability across the complete Streamlit page.
st.markdown(
    f"""
    <style>
    html, body, [class*="css"] {{
        font-family: Arial, sans-serif;
        color: {DARK_TEXT};
    }}
    .stApp {{
        background: #FFFFFF;
    }}
    .block-container {{
        max-width: 1600px;
        padding-top: 1.4rem;
        padding-bottom: 2rem;
        padding-left: 2rem;
        padding-right: 2rem;
    }}
    [data-testid="stHeader"] {{
        background: rgba(255,255,255,0.95);
    }}
    .airtel-header {{
        background: {AIRTEL_RED};
        color: #FFFFFF;
        padding: 24px 20px;
        border-radius: 10px;
        text-align: center;
        margin-bottom: 18px;
    }}
    .airtel-wordmark {{
        font-size: 38px;
        font-weight: 800;
        line-height: 1.15;
        letter-spacing: -1px;
    }}
    .airtel-header h2 {{
        color: #FFFFFF !important;
        font-size: 25px !important;
        margin: 8px 0 5px 0 !important;
    }}
    .airtel-header h3 {{
        color: #FFFFFF !important;
        font-size: 18px !important;
        margin: 0 !important;
    }}
    .airtel-header p {{
        color: #FFFFFF !important;
        font-size: 14px !important;
        margin-top: 8px !important;
    }}
    .section-heading {{
        color: {AIRTEL_RED};
        background: {PALE_RED};
        border-left: 5px solid {AIRTEL_RED};
        padding: 11px 14px;
        border-radius: 5px;
        margin: 18px 0 12px 0;
        font-size: 17px;
        font-weight: 700;
    }}
    div[data-testid="stMetric"] {{
        background: #FFF4F4;
        border: 1px solid #FFD1D1;
        border-bottom: 4px solid {AIRTEL_RED};
        padding: 16px 15px;
        border-radius: 9px;
        min-height: 112px;
    }}
    div[data-testid="stMetric"] label,
    div[data-testid="stMetric"] [data-testid="stMetricLabel"] p {{
        color: #333333 !important;
        font-size: 14px !important;
        font-weight: 600 !important;
    }}
    div[data-testid="stMetric"] [data-testid="stMetricValue"],
    div[data-testid="stMetric"] [data-testid="stMetricValue"] div {{
        color: #B00000 !important;
        font-size: 25px !important;
        font-weight: 750 !important;
    }}
    div[data-testid="stSelectbox"] label {{
        color: #222222 !important;
        font-size: 14px !important;
        font-weight: 600 !important;
    }}
    .airtel-footer {{
        background: {AIRTEL_RED};
        color: #FFFFFF;
        text-align: center;
        padding: 14px;
        border-radius: 8px;
        margin-top: 24px;
        font-size: 14px;
    }}
    </style>
    """,
    unsafe_allow_html=True
)

st.markdown(
    """
    <div class="airtel-header">
        <div class="airtel-wordmark">airtel</div>
        <h2>AIRTEL HYDERABAD</h2>
        <h3>Telecom KPI Analysis – Executive Overview</h3>
        <p>Python Interactive Dashboard</p>
    </div>
    """,
    unsafe_allow_html=True
)

DATA_FILE = "Airtel_Hyderabad_Telecom_KPI_Master_Cleaned.xlsx"

@st.cache_data
def load_excel(file_or_path):
    return pd.read_excel(file_or_path, sheet_name="Customer_Data", header=1)

try:
    df = load_excel(DATA_FILE)
except Exception:
    st.info(
        f"Upload **{DATA_FILE}** if it is not present in the same folder as app.py."
    )
    uploaded_file = st.file_uploader(
        "Browse and select the cleaned Airtel Excel workbook",
        type=["xlsx"]
    )
    if uploaded_file is None:
        st.stop()
    try:
        df = load_excel(uploaded_file)
    except Exception as exc:
        st.error(f"Could not read the Excel workbook: {exc}")
        st.stop()

required_columns = [
    "Customer ID", "Location", "Plan Category", "Plan Name",
    "Plan Price (₹)", "Validity (Days)",
    "Actual Data Usage (GB/day)", "Recharge Frequency",
    "Main Data Usage", "Monthly Recharge Spending (₹)"
]
missing_columns = [col for col in required_columns if col not in df.columns]
if missing_columns:
    st.error("The workbook is missing required columns: " + ", ".join(missing_columns))
    st.stop()

numeric_columns = [
    "Plan Price (₹)", "Validity (Days)",
    "Actual Data Usage (GB/day)", "Monthly Recharge Spending (₹)"
]
for column in numeric_columns:
    df[column] = pd.to_numeric(df[column], errors="coerce")

# Shared Plotly styling: white backgrounds and dark, readable labels.
def style_chart(fig, height=420, horizontal=False):
    fig.update_layout(
        template="plotly_white",
        height=height,
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(family="Arial, sans-serif", size=13, color="#222222"),
        title=dict(font=dict(size=18, color="#222222"), x=0.02, xanchor="left"),
        margin=dict(l=55 if horizontal else 45, r=35, t=75, b=55),
        showlegend=True,
        legend=dict(font=dict(size=12, color="#222222"))
    )
    fig.update_xaxes(
        title_font=dict(size=13, color="#222222"),
        tickfont=dict(size=12, color="#222222"),
        gridcolor="#E6E6E6",
        zerolinecolor="#CCCCCC"
    )
    fig.update_yaxes(
        title_font=dict(size=13, color="#222222"),
        tickfont=dict(size=12, color="#222222"),
        gridcolor="#E6E6E6",
        zerolinecolor="#CCCCCC"
    )
    return fig

# --------------------------- Filters ---------------------------
st.markdown('<div class="section-heading">INTERACTIVE FILTERS</div>', unsafe_allow_html=True)

f1, f2, f3, f4, f5 = st.columns([1, 1.35, 2.2, 1.35, 1.2])

def options_for(column):
    values = sorted(df[column].dropna().astype(str).unique().tolist())
    return ["All"] + values

with f1:
    selected_location = st.selectbox("Location", options_for("Location"))
with f2:
    selected_category = st.selectbox("Plan Category", options_for("Plan Category"))
with f3:
    selected_plan = st.selectbox("Plan Name", options_for("Plan Name"))
with f4:
    selected_frequency = st.selectbox("Recharge Frequency", options_for("Recharge Frequency"))
with f5:
    selected_usage = st.selectbox("Main Data Usage", options_for("Main Data Usage"))

filtered_df = df.copy()
for column, selected_value in [
    ("Location", selected_location),
    ("Plan Category", selected_category),
    ("Plan Name", selected_plan),
    ("Recharge Frequency", selected_frequency),
    ("Main Data Usage", selected_usage)
]:
    if selected_value != "All":
        filtered_df = filtered_df[filtered_df[column].astype(str) == selected_value]

# ----------------------------- KPIs -----------------------------
st.markdown('<div class="section-heading">KEY PERFORMANCE INDICATORS</div>', unsafe_allow_html=True)

if filtered_df.empty:
    st.warning("No records match the selected filters. Change one or more filters.")
    st.stop()

total_customers = filtered_df["Customer ID"].nunique()
avg_price = filtered_df["Plan Price (₹)"].mean()
avg_usage = filtered_df["Actual Data Usage (GB/day)"].mean()
avg_spending = filtered_df["Monthly Recharge Spending (₹)"].mean()
avg_validity = filtered_df["Validity (Days)"].mean()

kpi_cols = st.columns(5)
kpi_cols[0].metric("Total Customers", f"{total_customers:,}")
kpi_cols[1].metric("Avg Recharge Price", f"₹{avg_price:,.2f}" if pd.notna(avg_price) else "—")
kpi_cols[2].metric("Avg Daily Usage", f"{avg_usage:.2f} GB" if pd.notna(avg_usage) else "—")
kpi_cols[3].metric("Avg Monthly Spending", f"₹{avg_spending:,.2f}" if pd.notna(avg_spending) else "—")
kpi_cols[4].metric("Avg Plan Validity", f"{avg_validity:.2f} Days" if pd.notna(avg_validity) else "—")

# ----------------------------- Charts -----------------------------
st.markdown('<div class="section-heading">EXECUTIVE ANALYTICS</div>', unsafe_allow_html=True)

chart1, chart2 = st.columns(2)

with chart1:
    location_data = (
        filtered_df.groupby("Location")["Customer ID"]
        .nunique().sort_values(ascending=False)
        .reset_index(name="Customers")
    )
    fig_location = px.bar(
        location_data, x="Location", y="Customers",
        title="Customer Distribution by Location",
        text="Customers", color_discrete_sequence=[AIRTEL_RED]
    )
    fig_location.update_traces(textposition="outside", cliponaxis=False)
    fig_location.update_layout(showlegend=False, xaxis_title="Location", yaxis_title="Number of Customers")
    st.plotly_chart(style_chart(fig_location, 430), use_container_width=True)

with chart2:
    validity_order = [28, 54, 86, 90, 365]
    validity_data = (
        filtered_df[filtered_df["Validity (Days)"].isin(validity_order)]
        .groupby("Validity (Days)")["Customer ID"]
        .nunique().reindex(validity_order, fill_value=0)
        .rename_axis("Validity (Days)").reset_index(name="Customers")
    )
    validity_data["Validity (Days)"] = validity_data["Validity (Days)"].astype(str)
    fig_validity = px.bar(
        validity_data, x="Validity (Days)", y="Customers",
        title="Customer Preference by Plan Validity",
        text="Customers", color_discrete_sequence=[AIRTEL_RED]
    )
    fig_validity.update_traces(textposition="outside", cliponaxis=False)
    fig_validity.update_layout(showlegend=False, xaxis_title="Plan Validity (Days)", yaxis_title="Number of Customers")
    st.plotly_chart(style_chart(fig_validity, 430), use_container_width=True)

chart3, chart4 = st.columns(2)

with chart3:
    spending_data = (
        filtered_df.groupby("Location")["Monthly Recharge Spending (₹)"]
        .mean().sort_values(ascending=False)
        .reset_index(name="Average Monthly Spending")
    )
    fig_spending = px.bar(
        spending_data, x="Location", y="Average Monthly Spending",
        title="Average Monthly Spending by Location",
        text="Average Monthly Spending", color_discrete_sequence=[AIRTEL_RED]
    )
    fig_spending.update_traces(
        texttemplate="₹%{y:,.0f}", textposition="outside", cliponaxis=False
    )
    fig_spending.update_layout(showlegend=False, xaxis_title="Location", yaxis_title="Average Monthly Spending (₹)")
    st.plotly_chart(style_chart(fig_spending, 430), use_container_width=True)

with chart4:
    frequency_data = (
        filtered_df.groupby("Recharge Frequency")["Customer ID"]
        .nunique().sort_values(ascending=False)
        .reset_index(name="Customers")
    )
    fig_frequency = px.pie(
        frequency_data, names="Recharge Frequency", values="Customers",
        title="Recharge Frequency Distribution", hole=0.42,
        color_discrete_sequence=["#E60000", "#FF6666", "#FF9999", "#CC0000", "#FFCCCC", "#990000"]
    )
    fig_frequency.update_traces(
        textposition="inside", textinfo="percent+label",
        textfont=dict(size=12, color="#FFFFFF")
    )
    fig_frequency.update_layout(
        template="plotly_white", height=430,
        paper_bgcolor="#FFFFFF", plot_bgcolor="#FFFFFF",
        font=dict(family="Arial, sans-serif", size=13, color="#222222"),
        title=dict(font=dict(size=18, color="#222222"), x=0.02),
        margin=dict(l=25, r=25, t=75, b=35),
        legend=dict(font=dict(size=12, color="#222222"))
    )
    st.plotly_chart(fig_frequency, use_container_width=True)

plan_data = (
    filtered_df.groupby("Plan Name")["Customer ID"]
    .nunique().sort_values(ascending=False)
    .head(10).sort_values(ascending=True)
    .reset_index(name="Customers")
)
fig_plan = px.bar(
    plan_data, x="Customers", y="Plan Name",
    orientation="h", title="Popularity of Recharge Plans – Top 10",
    text="Customers", color_discrete_sequence=[AIRTEL_RED]
)
fig_plan.update_traces(textposition="outside", cliponaxis=False)
fig_plan.update_layout(
    showlegend=False, xaxis_title="Number of Customers",
    yaxis_title="Recharge Plans"
)
st.plotly_chart(style_chart(fig_plan, 560, horizontal=True), use_container_width=True)

st.markdown(
    """
    <div class="airtel-footer">
        <b>AIRTEL HYDERABAD</b><br>
        Telecom KPI Analysis | Python Interactive Dashboard
    </div>
    """,
    unsafe_allow_html=True
)
