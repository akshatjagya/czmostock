
import streamlit as st
import pandas as pd
import requests
from io import BytesIO

# ==========================================
# CONFIGURATION
# ==========================================

ONEDRIVE_LINK = "https://1drv.ms/x/c/85250d208930ef66/IQAFkHOrAsyTT5rHITiHJ1yHAaC5zGljv29wSwl4YQMYtps?e=AvTVgs&download=1"

st.set_page_config(
    page_title="Carizmo | Stock & Orders",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ==========================================
# PASSWORD LOGIN
# ==========================================

def login():
    if st.session_state.get("authenticated", False):
        return True

    st.markdown(
        """
        <style>
        .block-container {
            max-width: 500px;
            padding-top: 12vh;
        }
        </style>
        """,
        unsafe_allow_html=True
    )

    st.markdown("<h1 style='text-align:center'>CARIZMO</h1>",
                unsafe_allow_html=True)
    st.markdown(
        "<p style='text-align:center;color:gray'>STOCK & ORDER MANAGEMENT</p>",
        unsafe_allow_html=True
    )

    st.write("")
    st.write("")

    with st.form("login_form"):
        password = st.text_input(
            "Enter Password",
            type="password",
            placeholder="Your access password"
        )

        submitted = st.form_submit_button(
            "Login",
            use_container_width=True
        )

        if submitted:
            correct_password = st.secrets["APP_PASSWORD"]

            if password == correct_password:
                st.session_state["authenticated"] = True
                st.rerun()
            else:
                st.error("Incorrect password. Please try again.")

    return False


if not login():
    st.stop()


# ==========================================
# CUSTOM STYLING
# ==========================================

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
    }

    div[data-testid="stMetric"] {
        background-color: rgba(128,128,128,0.08);
        padding: 15px;
        border-radius: 12px;
    }

    div[data-testid="stTabs"] button {
        font-weight: 600;
    }

    div.stButton > button {
        border-radius: 8px;
        min-height: 42px;
    }

    </style>
    """,
    unsafe_allow_html=True
)


# ==========================================
# HEADER
# ==========================================

st.title("📦 CARIZMO")
st.caption("Stock & Order Management")


# ==========================================
# LOAD EXCEL DATA
# ==========================================

@st.cache_data(ttl=60)
def load_orders():

    response = requests.get(
        ONEDRIVE_LINK,
        timeout=30
    )

    response.raise_for_status()

    df = pd.read_excel(
        BytesIO(response.content),
        engine="openpyxl"
    )

    df.columns = df.columns.astype(str).str.strip()

    return df


try:
    df = load_orders()

except Exception as e:
    st.error(f"Unable to load Excel data: {e}")
    st.stop()


# ==========================================
# DATA CLEANING
# ==========================================

required_columns = ["Party Name", "Product", "Order ID"]

missing = [c for c in required_columns if c not in df.columns]

if missing:
    st.error(f"Missing required Excel columns: {', '.join(missing)}")
    st.stop()

df["Party Name"] = (
    df["Party Name"]
    .fillna("")
    .astype(str)
    .str.strip()
)

df["Product"] = (
    df["Product"]
    .fillna("")
    .astype(str)
    .str.strip()
)

for col in df.columns:
    if df[col].dtype == "object":
        df[col] = df[col].astype("string").fillna("").str.strip()

df.loc[
    df["Party Name"].str.lower().isin(["nan", "none"]),
    "Party Name"
] = ""

df.loc[
    df["Product"].str.lower().isin(["nan", "none"]),
    "Product"
] = ""


# ==========================================
# HELPER FUNCTIONS
# ==========================================

def search_dataframe(data, query):

    if not query:
        return data

    mask = data.astype(str).apply(
        lambda col: col.str.contains(
            query,
            case=False,
            na=False,
            regex=False
        )
    ).any(axis=1)

    return data[mask]


def sort_dataframe(data, column, ascending=False):

    if column and column in data.columns:
        return data.sort_values(
            by=column,
            ascending=ascending,
            na_position="last"
        )

    return data


def download_button(data, filename, label="⬇️ Download CSV"):

    st.download_button(
        label,
        data=data.to_csv(index=False).encode("utf-8-sig"),
        file_name=filename,
        mime="text/csv",
        use_container_width=True
    )


# ==========================================
# SEPARATE STOCK AND ORDERS
# ==========================================

stock_df = df[
    df["Party Name"].str.casefold() == "stock"
].copy()

orders_df = df[
    df["Party Name"].str.casefold() != "stock"
].copy()


# ==========================================
# MAIN NAVIGATION
# STOCK IS THE FIRST PAGE
# ==========================================

stock_tab, orders_tab, party_tab = st.tabs([
    "📦 STOCK",
    "📋 ALL ORDERS",
    "👥 PARTIES"
])


# ==========================================
# TAB 1: STOCK DASHBOARD
# ==========================================

with stock_tab:

    st.subheader("Stock Dashboard")

    st.caption("Find available stock by series and car model.")

    # ---------------- FILTERS ----------------

    col1, col2 = st.columns(2)

    with col1:

        series = st.selectbox(
            "1. Select Series",
            [
                "All Series",
                "Cosmo",
                "Krystal",
                "Sapphire"
            ]
        )

    with col2:

        car_options = ["All Cars"]

        if "Car" in stock_df.columns:

            cars = sorted(
                [
                    str(c).strip()
                    for c in stock_df["Car"].dropna().unique()
                    if str(c).strip()
                ],
                key=str.casefold
            )

            car_options += cars

        car_filter = st.selectbox(
            "2. Select Car Model",
            car_options
        )

    search_stock = st.text_input(
        "3. Search Stock",
        placeholder="Search order ID, colour, car, product..."
    )

    # ---------------- APPLY FILTERS ----------------

    filtered_stock = stock_df.copy()

    if series != "All Series":

        filtered_stock = filtered_stock[
            filtered_stock["Product"].str.contains(
                series,
                case=False,
                na=False,
                regex=False
            )
        ]

    if car_filter != "All Cars":

        filtered_stock = filtered_stock[
            filtered_stock["Car"].astype(str) == car_filter
        ] if "Car" in filtered_stock.columns else filtered_stock.iloc[0:0]

    filtered_stock = search_dataframe(
        filtered_stock,
        search_stock
    )

    st.divider()

    # ---------------- STOCK SUMMARY ----------------

    total_stock = len(stock_df)
    showing_stock = len(filtered_stock)

    col1, col2 = st.columns(2)

    with col1:
        st.metric(
            "Total Stock Items",
            total_stock
        )

    with col2:
        st.metric(
            "Matching Items",
            showing_stock
        )

    st.divider()

    # ---------------- STOCK RESULTS ----------------

    st.subheader("Available Stock")

    if filtered_stock.empty:

        st.info(
            "No stock found. Try changing your filters."
        )

    else:

        st.dataframe(
            filtered_stock,
            use_container_width=True,
            hide_index=True,
            height=480
        )

        download_button(
            filtered_stock,
            "carizmo_stock.csv",
            "⬇️ Download Filtered Stock"
        )


# ==========================================
# TAB 2: ALL ORDERS
# ==========================================

with orders_tab:

    st.subheader("All Orders")

    st.caption("Search and view customer orders.")

    search_orders = st.text_input(
        "Search Orders",
        placeholder="Order ID, party, car, colour..."
    )

    col1, col2 = st.columns(2)

    with col1:

        party_options = ["All Parties"] + sorted(
            [
                p for p in orders_df["Party Name"].unique()
                if p
            ],
            key=str.casefold
        )

        selected_party = st.selectbox(
            "Filter by Party",
            party_options
        )

    with col2:

        product_options = ["All Products"] + sorted(
            [
                p for p in orders_df["Product"].unique()
                if p
            ],
            key=str.casefold
        )

        selected_product = st.selectbox(
            "Filter by Product",
            product_options
        )

    col1, col2 = st.columns(2)

    with col1:

        sort_options = [
            c for c in
            ["Order ID", "Party Name", "Car", "Product", "Packed On"]
            if c in orders_df.columns
        ]

        sort_by = st.selectbox(
            "Sort By",
            sort_options
        )

    with col2:

        sort_order = st.radio(
            "Order",
            ["Newest First", "Oldest First"],
            horizontal=True
        )

    filtered_orders = search_dataframe(
        orders_df.copy(),
        search_orders
    )

    if selected_party != "All Parties":

        filtered_orders = filtered_orders[
            filtered_orders["Party Name"] == selected_party
        ]

    if selected_product != "All Products":

        filtered_orders = filtered_orders[
            filtered_orders["Product"] == selected_product
        ]

    filtered_orders = sort_dataframe(
        filtered_orders,
        sort_by,
        ascending=(sort_order == "Oldest First")
    )

    st.divider()

    st.metric(
        "Orders Found",
        len(filtered_orders)
    )

    st.dataframe(
        filtered_orders,
        use_container_width=True,
        hide_index=True,
        height=500
    )

    download_button(
        filtered_orders,
        "carizmo_orders.csv"
    )


# ==========================================
# TAB 3: PARTY DASHBOARD
# ==========================================

with party_tab:

    st.subheader("Party Dashboard")

    party_summary = (
        orders_df[orders_df["Party Name"] != ""]
        .groupby("Party Name")
        .agg(
            Total_Orders=("Order ID", "count")
        )
        .reset_index()
        .sort_values(
            "Total_Orders",
            ascending=False
        )
    )

    search_party = st.text_input(
        "Search Party",
        placeholder="Enter customer name..."
    )

    if search_party:

        party_summary = party_summary[
            party_summary["Party Name"].str.contains(
                search_party,
                case=False,
                na=False,
                regex=False
            )
        ]

    st.metric(
        "Total Parties",
        len(party_summary)
    )

    st.dataframe(
        party_summary,
        use_container_width=True,
        hide_index=True,
        height=350
    )

    st.divider()

    st.subheader("Customer Order History")

    selected_customer = st.selectbox(
        "Select Customer",
        ["Select a Party"] + sorted(
            party_summary["Party Name"].tolist(),
            key=str.casefold
        )
    )

    if selected_customer != "Select a Party":

        customer_orders = orders_df[
            orders_df["Party Name"] == selected_customer
        ].copy()

        customer_orders = customer_orders.sort_values(
            "Order ID",
            ascending=False
        )

        st.info(
            f"{selected_customer} | {len(customer_orders)} Orders"
        )

        st.dataframe(
            customer_orders,
            use_container_width=True,
            hide_index=True,
            height=450
        )

        download_button(
            customer_orders,
            f"{selected_customer}_orders.csv",
            "⬇️ Download Customer Orders"
        )


# ==========================================
# FOOTER
# ==========================================

st.divider()

st.caption(
    "CARIZMO | Live OneDrive Data | Refreshes every 60 seconds"
)
