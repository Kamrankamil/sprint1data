from __future__ import annotations

from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from build_sprint1_outputs import main as build_outputs


ROOT = Path(__file__).resolve().parent
CLEANED_WORKBOOK = ROOT / "Sprint1_Cleaned_Pack.xlsx"
CSV_OUTPUT = ROOT / "DataDriven_TeamName_Sprint1.csv"
REPORT_FILE = ROOT / "Sprint1_Report.md"


st.set_page_config(
    page_title="BlueCart Sprint 1 Assignment",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_data(show_spinner=False)
def load_workbook_data() -> dict[str, pd.DataFrame]:
    if not CLEANED_WORKBOOK.exists() or not CSV_OUTPUT.exists():
        build_outputs()

    sheets = {
        "summary": pd.read_excel(CLEANED_WORKBOOK, sheet_name="Summary"),
        "transactions": pd.read_excel(CLEANED_WORKBOOK, sheet_name="Transactions_Clean"),
        "customers": pd.read_excel(CLEANED_WORKBOOK, sheet_name="Customers_Clean"),
        "marketing": pd.read_excel(CLEANED_WORKBOOK, sheet_name="Marketing_Clean"),
        "inventory": pd.read_excel(CLEANED_WORKBOOK, sheet_name="Inventory_Clean"),
        "analysis": pd.read_excel(CLEANED_WORKBOOK, sheet_name="Analysis_Join"),
        "dictionary": pd.read_excel(CLEANED_WORKBOOK, sheet_name="Data_Dictionary"),
    }
    return sheets


def metric_card(label: str, value: object, help_text: str | None = None) -> None:
    st.metric(label, value, help=help_text)


def apply_dashboard_style() -> None:
    st.markdown(
        """
        <style>
        .stApp {
            background:
                radial-gradient(circle at top right, rgba(255, 196, 61, 0.18), transparent 30%),
                radial-gradient(circle at left bottom, rgba(25, 42, 86, 0.16), transparent 28%),
                linear-gradient(180deg, #f5f1e8 0%, #eef2f6 100%);
            color: #111827;
        }
        .block-container {
            padding-top: 1.2rem;
            padding-bottom: 2.5rem;
            max-width: 1400px;
        }
        h1, h2, h3 {
            letter-spacing: -0.03em;
        }
        .hero {
            padding: 1.4rem 1.6rem;
            border-radius: 24px;
            background: linear-gradient(135deg, rgba(17,24,39,0.95), rgba(30,64,175,0.92));
            color: white;
            box-shadow: 0 18px 40px rgba(17,24,39,0.18);
            margin-bottom: 1.1rem;
        }
        .hero .subtitle {
            color: rgba(255,255,255,0.82);
            font-size: 0.98rem;
        }
        div[data-testid="metric-container"] {
            background: rgba(255,255,255,0.72);
            border: 1px solid rgba(17,24,39,0.08);
            padding: 0.8rem 1rem;
            border-radius: 18px;
            box-shadow: 0 10px 24px rgba(15,23,42,0.05);
        }
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0f172a 0%, #1e293b 100%);
        }
        section[data-testid="stSidebar"] * {
            color: #e5e7eb !important;
        }
        .small-note {
            color: #475569;
            font-size: 0.92rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def clean_analysis_frame(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    result["Order_Date"] = pd.to_datetime(result["Order_Date"], errors="coerce")
    result["Total_Sales"] = pd.to_numeric(result["Total_Sales"], errors="coerce")
    result["State"] = result["State"].fillna("Unassigned")
    return result


def clean_marketing_frame(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    result["Campaign_Date"] = pd.to_datetime(result["Campaign_Date"], errors="coerce")
    result["Reach"] = pd.to_numeric(result["Reach"], errors="coerce")
    result["CTR"] = pd.to_numeric(result["CTR"], errors="coerce")
    return result


def clean_inventory_frame(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    result["Stock"] = pd.to_numeric(result["Stock"], errors="coerce")
    result["Unit_Price_Amount"] = pd.to_numeric(result["Unit_Price_Amount"], errors="coerce")
    return result


def main() -> None:
    apply_dashboard_style()
    data = load_workbook_data()

    analysis = clean_analysis_frame(data["analysis"])
    marketing = clean_marketing_frame(data["marketing"])
    inventory = clean_inventory_frame(data["inventory"])
    customers = data["customers"].copy()
    summary = data["summary"].copy()
    dictionary = data["dictionary"].copy()

    sales_only = analysis.dropna(subset=["Total_Sales"])
    date_values = sales_only.dropna(subset=["Order_Date"])
    min_date = date_values["Order_Date"].min()
    max_date = date_values["Order_Date"].max()
    date_range = (min_date, max_date) if pd.notna(min_date) and pd.notna(max_date) else None

    with st.sidebar:
        st.markdown("## BlueCart Controls")
        st.caption("Use the filters below to inspect the sprint data.")
        state_options = ["All"] + sorted([state for state in analysis["State"].dropna().unique() if state != "Unassigned"])
        channel_options = ["All"] + sorted(marketing["Channel"].dropna().unique().tolist())
        selected_state = st.selectbox("State", state_options)
        selected_channel = st.selectbox("Marketing channel", channel_options)
        if date_range:
            selected_dates = st.date_input("Order date range", value=(date_range[0].date(), date_range[1].date()))
        else:
            selected_dates = None
        show_joined_only = st.checkbox("Joined orders only", value=False)
        st.divider()
        st.markdown("### Outputs")
        st.download_button(
            "Download cleaned CSV",
            data=CSV_OUTPUT.read_bytes(),
            file_name=CSV_OUTPUT.name,
            mime="text/csv",
            width="stretch",
        )
        st.download_button(
            "Download cleaned workbook",
            data=CLEANED_WORKBOOK.read_bytes(),
            file_name=CLEANED_WORKBOOK.name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
        if REPORT_FILE.exists():
            st.download_button(
                "Download report notes",
                data=REPORT_FILE.read_bytes(),
                file_name=REPORT_FILE.name,
                mime="text/markdown",
                width="stretch",
            )

    st.markdown(
        """
        <div class="hero">
            <h1>BlueCart Retail Sprint 1 Assignment</h1>
            <p class="subtitle">This dashboard presents the cleaned data, summary measures, exploratory analysis, and documentation required for Sprint 1.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if selected_dates and len(selected_dates) == 2:
        start_date = pd.Timestamp(selected_dates[0])
        end_date = pd.Timestamp(selected_dates[1])
    else:
        start_date = None
        end_date = None

    filtered_analysis = analysis.copy()
    if selected_state != "All":
        filtered_analysis = filtered_analysis[filtered_analysis["State"] == selected_state]
    if start_date is not None and end_date is not None:
        filtered_analysis = filtered_analysis[
            filtered_analysis["Order_Date"].between(start_date, end_date, inclusive="both")
        ]
    if show_joined_only:
        filtered_analysis = filtered_analysis[filtered_analysis["Customer_Name"].notna()]

    filtered_marketing = marketing.copy()
    if selected_channel != "All":
        filtered_marketing = filtered_marketing[filtered_marketing["Channel"] == selected_channel]

    total_sales = float(filtered_analysis["Total_Sales"].sum(skipna=True)) if not filtered_analysis.empty else 0.0
    avg_sales = float(filtered_analysis["Total_Sales"].mean(skipna=True)) if not filtered_analysis.empty else 0.0
    order_count = int(filtered_analysis["Order_ID"].nunique())
    customer_count = int(filtered_analysis["Customer_ID_Masked"].nunique(dropna=True))
    joined_count = int(filtered_analysis["Customer_Name"].notna().sum())
    avg_ctr = float(filtered_marketing["CTR"].mean(skipna=True)) if not filtered_marketing.empty else 0.0

    kpi_cols = st.columns(6)
    with kpi_cols[0]:
        metric_card("Total sales", f"{total_sales:,.2f}")
    with kpi_cols[1]:
        metric_card("Average order value", f"{avg_sales:,.2f}")
    with kpi_cols[2]:
        metric_card("Orders", f"{order_count}")
    with kpi_cols[3]:
        metric_card("Unique customers", f"{customer_count}")
    with kpi_cols[4]:
        metric_card("Joined orders", f"{joined_count}")
    with kpi_cols[5]:
        metric_card("Avg CTR", f"{avg_ctr:.2%}")

    tab_overview, tab_cleaning, tab_customer, tab_marketing, tab_inventory, tab_dictionary = st.tabs(
        ["Overview", "Cleaning", "Customer view", "Marketing view", "Inventory view", "Data dictionary"]
    )

    with tab_overview:
        left, right = st.columns([1.1, 0.9], gap="large")
        with left:
            st.subheader("Sales by state")
            state_sales = (
                filtered_analysis.dropna(subset=["Total_Sales"])
                .groupby("State", as_index=False)["Total_Sales"]
                .sum()
                .sort_values("Total_Sales", ascending=False)
            )
            if not state_sales.empty:
                fig_state = px.bar(
                    state_sales,
                    x="State",
                    y="Total_Sales",
                    color="Total_Sales",
                    color_continuous_scale=["#fef3c7", "#f59e0b", "#b45309"],
                    title="Sales concentration by state",
                )
                fig_state.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=10, t=50, b=10))
                st.plotly_chart(fig_state, width="stretch")
            else:
                st.info("No sales rows match the current filters.")

        with right:
            st.subheader("Sales over time")
            daily_sales = (
                filtered_analysis.dropna(subset=["Order_Date", "Total_Sales"])
                .assign(Order_Date=lambda frame: frame["Order_Date"].dt.date)
                .groupby("Order_Date", as_index=False)["Total_Sales"]
                .sum()
                .sort_values("Order_Date")
            )
            if not daily_sales.empty:
                fig_time = px.line(
                    daily_sales,
                    x="Order_Date",
                    y="Total_Sales",
                    markers=True,
                    title="Daily sales trend",
                )
                fig_time.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=10, t=50, b=10))
                st.plotly_chart(fig_time, width="stretch")
            else:
                st.info("No dated sales rows match the current filters.")

        bottom_left, bottom_right = st.columns([1, 1], gap="large")
        with bottom_left:
            st.subheader("Top states")
            st.dataframe(state_sales.head(10), width="stretch", hide_index=True)
        with bottom_right:
            st.subheader("Recent joined orders")
            st.dataframe(
                filtered_analysis.sort_values("Order_Date", ascending=False).head(10),
                width="stretch",
                hide_index=True,
            )

    with tab_cleaning:
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st.metric("Transactions rows", int(data["transactions"].shape[0]))
        with c2:
            st.metric("Customers rows", int(customers.shape[0]))
        with c3:
            st.metric("Marketing rows", int(marketing.shape[0]))
        with c4:
            st.metric("Inventory rows", int(inventory.shape[0]))

        st.markdown("### Cleaning summary")
        st.dataframe(summary.fillna("").astype(str), width="stretch", hide_index=True)

        st.markdown("### Raw vs cleaned sample")
        sample_cols = st.columns(2)
        with sample_cols[0]:
            st.write("Transactions")
            st.dataframe(
                data["transactions"].head(8),
                width="stretch",
                hide_index=True,
            )
        with sample_cols[1]:
            st.write("Analysis join")
            st.dataframe(
                filtered_analysis.head(8),
                width="stretch",
                hide_index=True,
            )

    with tab_customer:
        c1, c2 = st.columns([1.05, 0.95], gap="large")
        with c1:
            st.subheader("Customer distribution by state")
            customer_states = customers.copy()
            if "State" in customer_states.columns:
                customer_states["State"] = customer_states["State"].fillna("Unknown")
                customer_state_counts = customer_states.groupby("State", as_index=False).size().sort_values("size", ascending=False)
                fig_customer_state = px.bar(
                    customer_state_counts,
                    x="State",
                    y="size",
                    title="Customer counts by state",
                    color="size",
                    color_continuous_scale=["#e0f2fe", "#38bdf8", "#0f766e"],
                )
                fig_customer_state.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=10, t=50, b=10))
                st.plotly_chart(fig_customer_state, width="stretch")
        with c2:
            st.subheader("Privacy masking check")
            privacy_preview = customers[[col for col in customers.columns if col in ["Customer_ID_Masked", "Email_Masked", "State", "Customer_Name"]]]
            st.dataframe(privacy_preview.head(12), width="stretch", hide_index=True)

        st.markdown("### Customer table")
        st.dataframe(customers, width="stretch", hide_index=True)

    with tab_marketing:
        c1, c2 = st.columns([1.05, 0.95], gap="large")
        with c1:
            st.subheader("CTR by channel")
            channel_ctr = (
                filtered_marketing.dropna(subset=["CTR"])
                .groupby("Channel", as_index=False)["CTR"]
                .mean()
                .sort_values("CTR", ascending=False)
            )
            if not channel_ctr.empty:
                fig_ctr = px.bar(
                    channel_ctr,
                    x="Channel",
                    y="CTR",
                    title="Average click-through rate by channel",
                    color="CTR",
                    color_continuous_scale=["#f0f9ff", "#60a5fa", "#1d4ed8"],
                )
                fig_ctr.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=10, t=50, b=10))
                st.plotly_chart(fig_ctr, width="stretch")
            else:
                st.info("No CTR values available for the selected filter.")
        with c2:
            st.subheader("Reach vs CTR")
            scatter_data = filtered_marketing.dropna(subset=["Reach", "CTR"])
            if not scatter_data.empty:
                fig_scatter = px.scatter(
                    scatter_data,
                    x="Reach",
                    y="CTR",
                    color="Channel",
                    title="Marketing reach and engagement",
                )
                fig_scatter.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=10, t=50, b=10))
                st.plotly_chart(fig_scatter, width="stretch")
            else:
                st.info("No marketing rows match the current filter.")

        st.markdown("### Marketing table")
        st.dataframe(filtered_marketing, width="stretch", hide_index=True)

    with tab_inventory:
        c1, c2 = st.columns([1.05, 0.95], gap="large")
        with c1:
            st.subheader("Stock by product")
            stock_plot = inventory.sort_values("Stock", ascending=True).head(20)
            fig_stock = px.bar(
                stock_plot,
                x="Product_Name",
                y="Stock",
                color="Stock",
                color_continuous_scale=["#fef2f2", "#f87171", "#991b1b"],
                title="Lowest-stock products",
            )
            fig_stock.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=10, t=50, b=10), xaxis_title="Product")
            st.plotly_chart(fig_stock, width="stretch")
        with c2:
            st.subheader("Price distribution")
            price_data = inventory.dropna(subset=["Unit_Price_Amount"])
            fig_price = px.histogram(
                price_data,
                x="Unit_Price_Amount",
                nbins=12,
                title="Unit price distribution",
                color_discrete_sequence=["#f59e0b"],
            )
            fig_price.update_layout(template="plotly_white", height=420, margin=dict(l=10, r=10, t=50, b=10))
            st.plotly_chart(fig_price, width="stretch")

        st.markdown("### Inventory table")
        st.dataframe(inventory, width="stretch", hide_index=True)

    with tab_dictionary:
        st.subheader("Data dictionary")
        st.dataframe(dictionary, width="stretch", hide_index=True)

        st.markdown("### Assignment framing")
        st.write(
            "This section summarises how the dashboard supports the Sprint 1 assignment requirements."
        )
        st.markdown(
            "- Part 1: import, inspect, clean, standardize, integrate, and document the datasets.\n"
            "- Part 2: mask sensitive data, perform exploratory analysis, define the problem statement and KPIs, and answer the guiding questions."
        )


if __name__ == "__main__":
    main()