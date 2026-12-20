
import streamlit as st
import pandas as pd
import requests

from io import BytesIO
from datetime import datetime
from zoneinfo import ZoneInfo
from streamlit_autorefresh import st_autorefresh


# =====================================================
# CONFIGURATION
# =====================================================

ONEDRIVE_LINK = (
    "https://1drv.ms/x/c/85250d208930ef66/"
    "IQAFkHOrAsyTT5rHITiHJ1yHAaC5zGljv29wSwl4YQMYtps"
    "?e=AvTVgs&download=1"
)

st.set_page_config(
    page_title="CARIZMO",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed"
)


# =====================================================
# DESIGN
# =====================================================

st.markdown("""
<style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    .block-container {
        padding-top: 1rem;
        padding-bottom: 2rem;
        max-width: 100%;
    }

    h1 {
        font-size: 1.8rem !important;
        font-weight: 800 !important;
    }

    div.stButton > button,
    div.stDownloadButton > button {
        width: 100%;
        border-radius: 8px;
        min-height: 42px;
    }

    @media (max-width: 600px) {
        .block-container {
            padding-left: 0.7rem;
            padding-right: 0.7rem;
        }

        h1 {
            font-size: 1.5rem !important;
        }
    }
</style>
""", unsafe_allow_html=True)


# =====================================================
# PASSWORD LOGIN
# =====================================================

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:

    st.title("CARIZMO")
    st.caption("Stock & Order Management")

    st.subheader("Login")

    password = st.text_input(
        "Enter Password",
        type="password",
        placeholder="Enter access password"
    )

    if st.button("Login", use_container_width=True):

        correct_password = st.secrets.get(
            "APP_PASSWORD", "AJKING"
        )

        if password == correct_password:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("Incorrect password.")

    st.stop()


# =====================================================
# AUTOMATIC REFRESH
# =====================================================

refresh_count = st_autorefresh(
    interval=30_000,
    limit=None,
    key="carizmo_auto_refresh"
)


# =====================================================
# LOAD EXCEL
# =====================================================

@st.cache_data(ttl=120)
def load_orders(refresh_number):

    headers = {
        "Cache-Control": "no-cache, no-store, must-revalidate",
        "Pragma": "no-cache",
        "Expires": "0"
    }

    response = requests.get(
        ONEDRIVE_LINK,
        headers=headers,
        timeout=30
    )

    response.raise_for_status()

    data = pd.read_excel(
        BytesIO(response.content),
        engine="openpyxl"
    )

    data.columns = data.columns.astype(str).str.strip()

    last_updated = datetime.now(
        ZoneInfo("Asia/Kolkata")
    ).strftime("%d %b %Y, %I:%M:%S %p")

    return data, last_updated


try:
    df, last_synced = load_orders(refresh_count)

except Exception as e:
    st.error(f"Unable to load Excel data: {e}")
    st.stop()


# =====================================================
# CLEAN DATA
# =====================================================

df.columns = df.columns.astype(str).str.strip()

required_columns = [
    "Party Name",
    "Product",
    "Order ID"
]

missing_columns = [
    col for col in required_columns
    if col not in df.columns
]

if missing_columns:
    st.error(
        "Missing required Excel columns: "
        + ", ".join(missing_columns)
    )
    st.stop()

for col in df.columns:
    if (
        pd.api.types.is_object_dtype(df[col])
        or pd.api.types.is_string_dtype(df[col])
    ):
        df[col] = df[col].fillna("").astype(str).str.strip()

df["Party Name"] = (
    df["Party Name"].fillna("").astype(str).str.strip()
)

df["Product"] = (
    df["Product"].fillna("").astype(str).str.strip()
)


# =====================================================
# HELPER FUNCTIONS
# =====================================================

def search_dataframe(data, search_text):

    if not search_text:
        return data

    search_text = search_text.strip()

    if not search_text:
        return data

    mask = data.astype(str).apply(
        lambda column: column.str.contains(
            search_text,
            case=False,
            na=False,
            regex=False
        )
    ).any(axis=1)

    return data[mask]


def safe_sort(data, column, ascending=False):

    if column not in data.columns:
        return data

    return data.sort_values(
        by=column,
        ascending=ascending,
        key=lambda series: series.astype(str).str.lower()
    )


def show_table(data, empty_message="No records found."):

    if data.empty:
        st.info(empty_message)
        return

    st.dataframe(
        data,
        use_container_width=True,
        hide_index=True,
        height=min(650, max(180, 42 * (len(data) + 1)))
    )


def download_csv(data, filename, key):

    st.download_button(
        label="⬇️ Download CSV",
        data=data.to_csv(index=False).encode("utf-8-sig"),
        file_name=filename,
        mime="text/csv",
        key=key,
        use_container_width=True
    )


# =====================================================
# HEADER
# =====================================================

header_col1, header_col2 = st.columns([3, 1])

with header_col1:
    st.title("CARIZMO")
    st.caption("Stock & Order Management")

with header_col2:
    st.write("")
    if st.button("🔄 Refresh", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

st.caption(
    f"🟢 Last synced: {last_synced} | "
    "Auto-refresh: 30 seconds"
)

st.divider()


# =====================================================
# SEPARATE STOCK AND ORDERS
# =====================================================

stock_df = df[
    df["Party Name"].str.lower() == "stock"
].copy()

orders_df = df[
    df["Party Name"].str.lower() != "stock"
].copy()


# =====================================================
# NAVIGATION
# =====================================================

page = st.radio(
    "Navigation",
    ["📦 Stock", "📋 Orders", "👥 Parties"],
    horizontal=True,
    label_visibility="collapsed"
)

st.divider()


# =====================================================
# PAGE 1: STOCK
# =====================================================

if page == "📦 Stock":

    st.subheader("📦 Stock")

    st.metric(
        "Total Stock Items",
        len(stock_df)
    )

    # CAR-WISE AND QUALITY-WISE FILTERS

    filter_col1, filter_col2 = st.columns(2)

    with filter_col1:

        if "Car" in stock_df.columns:

            car_options = sorted(
                [
                    str(car).strip()
                    for car in stock_df["Car"].unique()
                    if str(car).strip()
                ],
                key=str.lower
            )

            selected_car = st.selectbox(
                "Filter by Car",
                ["All Cars"] + car_options,
                key="stock_car"
            )

        else:
            selected_car = "All Cars"
            st.warning("Car column not found in Excel.")

    with filter_col2:

        selected_quality = st.selectbox(
            "Filter by Quality",
            ["All Qualities", "Cosmo", "Krystal", "Sapphire"],
            key="stock_quality"
        )

    filtered_stock = stock_df.copy()

    # Apply car filter

    if selected_car != "All Cars":
        filtered_stock = filtered_stock[
            filtered_stock["Car"] == selected_car
        ]

    # Apply quality filter using Product column

    if selected_quality != "All Qualities":
        filtered_stock = filtered_stock[
            filtered_stock["Product"].str.contains(
                selected_quality,
                case=False,
                na=False,
                regex=False
            )
        ]

    # Search

    stock_search = st.text_input(
        "🔍 Search Stock",
        placeholder="Search Order ID, Car, Colour, Product..."
    )

    filtered_stock = search_dataframe(
        filtered_stock,
        stock_search
    )

    # Sorting

    sort_columns = [
        col for col in [
            "Order ID",
            "Car",
            "Product",
            "Colour",
            "Packed On"
        ]
        if col in filtered_stock.columns
    ]

    if sort_columns:

        sort_col1, sort_col2 = st.columns(2)

        with sort_col1:
            sort_by = st.selectbox(
                "Sort by",
                sort_columns,
                key="stock_sort"
            )

        with sort_col2:
            sort_order = st.selectbox(
                "Sort order",
                ["Newest First", "Oldest First"],
                key="stock_order"
            )

        filtered_stock = safe_sort(
            filtered_stock,
            sort_by,
            ascending=(sort_order == "Oldest First")
        )

    st.divider()

    st.write(
        f"**Showing {len(filtered_stock)} stock records**"
    )

    # TABLE ONLY

    show_table(filtered_stock)

    download_csv(
        filtered_stock,
        "carizmo_stock.csv",
        "download_stock"
    )


# =====================================================
# PAGE 2: ORDERS
# =====================================================

elif page == "📋 Orders":

    st.subheader("📋 All Orders")

    st.metric(
        "Total Orders",
        len(orders_df)
    )

    order_search = st.text_input(
        "🔍 Search Orders",
        placeholder="Order ID, Party, Car, Colour..."
    )

    filtered_orders = search_dataframe(
        orders_df.copy(),
        order_search
    )

    with st.expander("➕ More Filters"):

        if "Party Name" in orders_df.columns:

            party_options = sorted(
                [
                    party for party in orders_df["Party Name"].unique()
                    if party
                ],
                key=str.lower
            )

            selected_party = st.selectbox(
                "Filter by Party",
                ["All Parties"] + party_options,
                key="orders_party"
            )

            if selected_party != "All Parties":
                filtered_orders = filtered_orders[
                    filtered_orders["Party Name"] == selected_party
                ]

        if "Product" in orders_df.columns:

            product_options = sorted(
                [
                    product for product in orders_df["Product"].unique()
                    if product
                ],
                key=str.lower
            )

            selected_product = st.selectbox(
                "Filter by Product",
                ["All Products"] + product_options,
                key="orders_product"
            )

            if selected_product != "All Products":
                filtered_orders = filtered_orders[
                    filtered_orders["Product"] == selected_product
                ]

    sort_columns = [
        col for col in [
            "Order ID",
            "Party Name",
            "Car",
            "Product",
            "Packed On"
        ]
        if col in filtered_orders.columns
    ]

    if sort_columns:

        sort_col1, sort_col2 = st.columns(2)

        with sort_col1:
            sort_by = st.selectbox(
                "Sort by",
                sort_columns,
                key="orders_sort"
            )

        with sort_col2:
            sort_order = st.selectbox(
                "Sort order",
                ["Newest First", "Oldest First"],
                key="orders_order"
            )

        filtered_orders = safe_sort(
            filtered_orders,
            sort_by,
            ascending=(sort_order == "Oldest First")
        )

    st.divider()

    st.write(
        f"**Showing {len(filtered_orders)} orders**"
    )

    # TABLE ONLY

    show_table(filtered_orders)

    download_csv(
        filtered_orders,
        "carizmo_orders.csv",
        "download_orders"
    )


# =====================================================
# PAGE 3: PARTIES
# =====================================================

elif page == "👥 Parties":

    st.subheader("👥 Party Dashboard")

    party_data = orders_df[
        orders_df["Party Name"] != ""
    ].copy()

    party_summary = (
        party_data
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

    col1, col2 = st.columns(2)

    with col1:
        st.metric(
            "Total Parties",
            len(party_summary)
        )

    with col2:
        st.metric(
            "Total Orders",
            len(orders_df)
        )

    party_search = st.text_input(
        "🔍 Search Party",
        placeholder="Type party name..."
    )

    if party_search:
        party_summary = party_summary[
            party_summary["Party Name"].str.contains(
                party_search,
                case=False,
                na=False,
                regex=False
            )
        ]

    st.write("### Party List")

    # PARTY TABLE ONLY

    show_table(party_summary)

    st.divider()

    st.write("### View Orders of a Party")

    all_parties = sorted(
        [
            party for party in party_data["Party Name"].unique()
            if party
        ],
        key=str.lower
    )

    selected_party = st.selectbox(
        "Select Party",
        ["-- Select Party --"] + all_parties,
        key="party_orders_select"
    )

    if selected_party != "-- Select Party --":

        party_orders = party_data[
            party_data["Party Name"] == selected_party
        ].copy()

        party_orders = safe_sort(
            party_orders,
            "Order ID",
            ascending=False
        )

        st.info(
            f"{selected_party} has "
            f"{len(party_orders)} orders."
        )

        # PARTY ORDERS TABLE ONLY

        show_table(party_orders)

        download_csv(
            party_orders,
            "party_orders.csv",
            "download_party"
        )


# =====================================================
# FOOTER
# =====================================================

st.divider()

st.caption(
    "CARIZMO | Live data from OneDrive | "
    "Automatic refresh every 30 seconds"
)
