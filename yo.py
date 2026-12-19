import streamlit as st
import pandas as pd
import requests
from io import BytesIO

# ---------------- CONFIG ---------------- #
ONEDRIVE_LINK = "https://1drv.ms/x/c/85250d208930ef66/IQAFkHOrAsyTT5rHITiHJ1yHAaC5zGljv29wSwl4YQMYtps?e=AvTVgs&download=1"
# ---------------------------------------- #

st.set_page_config(
    page_title="Orders Viewer",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.title("📋 Orders Viewer")

@st.cache_data(ttl=60)
def load_orders():
    try:
        response = requests.get(ONEDRIVE_LINK, timeout=20)
        response.raise_for_status()
        df = pd.read_excel(BytesIO(response.content))
        df.columns = df.columns.str.strip()
        return df
    except Exception as e:
        st.error(f"Could not load data.\n\nError: {e}")
        return None

df = load_orders()
if df is None:
    st.stop()

# Clean Party Name
df["Party Name"] = df["Party Name"].astype(str).str.strip()
df.loc[df["Party Name"].str.lower() == "nan", "Party Name"] = ""

# ---------------- TABS ---------------- #
tab1, tab2, tab3 = st.tabs(["📦 All Orders", "📦 Stock", "👥 Party Dashboard"])

# ==============================================
# TAB 1: ALL ORDERS
# ==============================================
with tab1:
    st.subheader("Search Orders")

    # Simple Search
    search = st.text_input("🔍 Search anything", placeholder="Type Order ID, Party, Car, Colour...")

    # Extra Filters
    with st.expander("➕ More Filters (Optional)"):
        col1, col2 = st.columns(2)
        with col1:
            party_filter = st.selectbox(
                "Filter by Party",
                options=["All Parties"] + sorted([p for p in df["Party Name"].unique() if p]),
            )
        with col2:
            product_filter = st.selectbox(
                "Filter by Product",
                options=["All Products"] + sorted([p for p in df["Product"].dropna().unique() if p]),
            )

    # Sorting
    col1, col2 = st.columns(2)
    with col1:
        sort_by = st.selectbox("Sort by", ["Order ID", "Party Name", "Car", "Product", "Packed On"])
    with col2:
        sort_order = st.radio("Order", ["Newest First", "Oldest First"], horizontal=True)

    # Apply filters
    filtered = df.copy()

    if search:
        mask = filtered.astype(str).apply(lambda x: x.str.contains(search, case=False, na=False).any(), axis=1)
        filtered = filtered[mask]

    if party_filter != "All Parties":
        filtered = filtered[filtered["Party Name"] == party_filter]

    if product_filter != "All Products":
        filtered = filtered[filtered["Product"] == product_filter]

    # Sort
    ascending = sort_order == "Oldest First"
    if sort_by in filtered.columns:
        filtered = filtered.sort_values(by=sort_by, ascending=ascending)

    st.success(f"Found **{len(filtered)}** orders")
    st.dataframe(filtered, use_container_width=True, hide_index=True, height=500)

    st.download_button(
        "⬇️ Download Results",
        data=filtered.to_csv(index=False).encode("utf-8"),
        file_name="orders.csv",
        mime="text/csv"
    )

# ==============================================
# TAB 2: STOCK
# ==============================================
with tab2:
    st.subheader("Stock Items")

    stock_df = df[df["Party Name"].str.lower() == "stock"].copy()

    search_stock = st.text_input("🔍 Search in Stock", placeholder="Order ID, Car, Colour, Product...")

    col1, col2 = st.columns(2)
    with col1:
        sort_by_s = st.selectbox("Sort by", ["Order ID", "Car", "Product", "Colour", "Packed On"], key="sort_s")
    with col2:
        sort_order_s = st.radio("Order", ["Newest First", "Oldest First"], horizontal=True, key="order_s")

    if search_stock:
        mask = stock_df.astype(str).apply(lambda x: x.str.contains(search_stock, case=False, na=False).any(), axis=1)
        stock_df = stock_df[mask]

    ascending = sort_order_s == "Oldest First"
    if sort_by_s in stock_df.columns:
        stock_df = stock_df.sort_values(by=sort_by_s, ascending=ascending)

    st.success(f"Found **{len(stock_df)}** stock items")
    st.dataframe(stock_df, use_container_width=True, hide_index=True, height=500)

    st.download_button(
        "⬇️ Download Stock",
        data=stock_df.to_csv(index=False).encode("utf-8"),
        file_name="stock.csv",
        mime="text/csv",
        key="dl_stock"
    )

# ==============================================
# TAB 3: PARTY DASHBOARD
# ==============================================
with tab3:
    st.subheader("Party Dashboard")

    # Summary
    party_summary = (
        df[df["Party Name"] != ""]
        .groupby("Party Name")
        .agg(Total_Orders=("Order ID", "count"))
        .reset_index()
        .sort_values("Total_Orders", ascending=False)
    )

    search_party = st.text_input("🔍 Search Party", placeholder="Type party name...")

    if search_party:
        party_summary = party_summary[
            party_summary["Party Name"].str.contains(search_party, case=False, na=False)
        ]

    st.write(f"**Total Parties:** {len(party_summary)}")
    st.dataframe(party_summary, use_container_width=True, hide_index=True, height=300)

    st.divider()
    st.subheader("View Orders of a Party")

    selected_party = st.selectbox(
        "Select Party",
        options=["-- Select Party --"] + sorted(party_summary["Party Name"].tolist())
    )

    if selected_party != "-- Select Party --":
        party_orders = df[df["Party Name"] == selected_party].sort_values("Order ID", ascending=False)
        st.info(f"**{selected_party}** has **{len(party_orders)}** orders")
        st.dataframe(party_orders, use_container_width=True, hide_index=True, height=450)

        st.download_button(
            f"⬇️ Download {selected_party}",
            data=party_orders.to_csv(index=False).encode("utf-8"),
            file_name=f"{selected_party}.csv",
            mime="text/csv",
            key="dl_party"
        )

st.caption("Live data from OneDrive • Auto refresh every 60 seconds")