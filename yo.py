import hmac
import logging
import re
from datetime import datetime
from io import BytesIO
from zoneinfo import ZoneInfo
from urllib.parse import quote

import pandas as pd
import requests
import streamlit as st

# ---------------- CONFIGURATION ----------------
REFRESH_SECONDS = 30
STOCK_COLUMNS = ["Order ID", "Product", "Car", "Seater", "Colour", "Packed On"]
QUALITIES = ["Cosmo", "Krystal", "Sapphire"]
DEALER_COLUMNS = ["Car", "Product", "Seater", "Colour"]
IST = ZoneInfo("Asia/Kolkata")

st.set_page_config(
    page_title="CARIZMO | Stock & Orders",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
    .block-container {
        max-width: 1200px;
        padding-top: 1.25rem;
        padding-bottom: 6rem;
    }
    h1 {font-size: 1.7rem !important; font-weight: 800 !important;}
    h2 {font-size: 1.25rem !important;}
    .stButton button, .stDownloadButton button, .stFormSubmitButton button {
        min-height: 44px;
        border-radius: 9px;
    }
    .st-key-bottom_nav {
        position: fixed;
        bottom: 0;
        left: 0;
        right: 0;
        width: 100%;
        z-index: 999;
        background: #111111 !important;
        color: #ffffff !important;
        border-top: 1px solid #333333;
        padding: 10px 12px calc(12px + env(safe-area-inset-bottom, 0px));
        box-shadow: 0 -3px 16px rgba(0,0,0,.06);
    }
    .st-key-bottom_nav div[role="radiogroup"] {
        display: flex;
        flex-wrap: nowrap;
        justify-content: space-around;
        width: 100%;
        gap: 6px;
    }
    .st-key-bottom_nav label {min-height: 44px;}
    .st-key-bottom_nav label,
    .st-key-bottom_nav label p,
    .st-key-bottom_nav span {color: #ffffff !important;}
    @media (max-width: 640px) {
        .block-container {padding-left: .75rem; padding-right: .75rem;}
        h1 {font-size: 1.5rem !important;}
        .st-key-bottom_nav {font-size: .9rem;}
    }
</style>
""", unsafe_allow_html=True)


# ---------------- PASSWORD ----------------
def get_secret(name):
    try:
        return str(st.secrets[name])
    except (KeyError, FileNotFoundError):
        return ""


def authenticate(password, admin_password, dealer_password):
    if admin_password and hmac.compare_digest(password.encode(), admin_password.encode()):
        return "admin"
    if (dealer_password and dealer_password != admin_password
            and hmac.compare_digest(password.encode(), dealer_password.encode())):
        return "dealer"
    return None


admin_password = get_secret("APP_PASSWORD")
dealer_password = get_secret("DEALER_PASSWORD")
if not admin_password:
    st.error("Admin password is not configured. Add APP_PASSWORD in Streamlit Secrets.")
    st.stop()

role = st.session_state.get("access_role")
if role not in ("admin", "dealer") or (role == "dealer" and
        (not dealer_password or dealer_password == admin_password)):
    st.session_state.pop("access_role", None)
    st.title("CARIZMO")
    st.caption("Stock & Order Management")
    with st.form("login", clear_on_submit=True):
        password = st.text_input("Access password", type="password")
        submitted = st.form_submit_button("Login", width="stretch")
    if submitted:
        matched_role = authenticate(password, admin_password, dealer_password)
        if matched_role:
            st.session_state.clear()
            st.session_state["access_role"] = matched_role
            st.rerun()
        else:
            st.error("Incorrect password. Please try again.")
    st.stop()

ONEDRIVE_LINK = get_secret("ONEDRIVE_LINK")
if not ONEDRIVE_LINK:
    st.error("Add ONEDRIVE_LINK in Streamlit Secrets.")
    st.stop()


# ---------------- EXCEL DATA ----------------
def clean_value(value):
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_packed_date(value):
    """Read Excel dates, Excel serial numbers, and common date strings."""
    if pd.isna(value) or str(value).strip() == "":
        return pd.NaT
    if isinstance(value, (int, float)):
        parsed = pd.to_datetime(value, unit="D", origin="1899-12-30", errors="coerce")
    elif isinstance(value, str):
        iso = bool(re.match(r"^\d{4}-\d{2}-\d{2}", value.strip()))
        parsed = pd.to_datetime(value, dayfirst=not iso, errors="coerce")
    else:
        parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return pd.NaT
    if parsed.tzinfo is not None:
        parsed = parsed.tz_localize(None)
    return parsed


def natural_order_id(value):
    """Compare numeric components as numbers: CZ100 sorts after CZ99."""
    return tuple(
        (1, int(part)) if part.isdigit() else (0, part.casefold())
        for part in re.split(r"(\d+)", clean_value(value))
    )


def sort_newest(data):
    """Highest natural Order ID first, regardless of packing date."""
    if "Order ID" not in data.columns:
        return data.reset_index(drop=True)
    values = data["Order ID"].tolist()
    indexes = sorted(
        range(len(data)),
        key=lambda i: (bool(clean_value(values[i])), natural_order_id(values[i])),
        reverse=True,
    )
    return data.iloc[indexes].reset_index(drop=True)


@st.cache_data(ttl=25, show_spinner=False, max_entries=4)
def load_orders(link):
    response = requests.get(
        link,
        headers={
            "Cache-Control": "no-cache, no-store, must-revalidate",
            "Pragma": "no-cache",
            "Expires": "0",
        },
        timeout=(10, 30),
    )
    response.raise_for_status()
    data = pd.read_excel(BytesIO(response.content), engine="openpyxl", dtype=object)
    data.columns = data.columns.astype(str).str.strip()

    # Normalize capitalization and recognize common header variations.
    known = {c.casefold(): c for c in STOCK_COLUMNS + ["Party Name"]}
    known.update({"color": "Colour", "car model": "Car", "seat": "Seater",
                  "seating": "Seater", "packed on date": "Packed On"})
    for col in list(data.columns):
        canonical = known.get(col.casefold(), col)
        if canonical != col and canonical not in data.columns:
            data = data.rename(columns={col: canonical})

    required = ["Order ID", "Product", "Car", "Party Name"]
    missing = [c for c in required if c not in data.columns]
    if missing:
        raise ValueError("Missing Excel columns: " + ", ".join(missing))

    # Ignore completely empty worksheet rows; retain mixed-type IDs as text.
    data = data.dropna(how="all").copy()
    for col in data.columns:
        if col != "Packed On":
            data[col] = data[col].map(clean_value)

    # Use short date formatting and real date sorting where possible.
    if "Packed On" in data.columns:
        raw = data["Packed On"]
        dates = raw.map(parse_packed_date)
        nonempty = raw.notna() & raw.astype(str).str.strip().ne("")
        if dates[nonempty].notna().all():
            data["Packed On"] = pd.to_datetime(dates)
        else:
            # Preserve original text rather than losing unrecognized dates.
            data["Packed On"] = raw.map(clean_value)

    return sort_newest(data), datetime.now(IST)


# ---------------- HELPERS ----------------
def options(data, col):
    if col not in data.columns:
        return []
    values = {clean_value(v) for v in data[col]}
    return sorted(values - {""}, key=str.casefold)


def search(data, query):
    query = query.strip()
    if not query:
        return data
    mask = data.astype(str).apply(
        lambda col: col.str.contains(query, case=False, na=False, regex=False)
    ).any(axis=1)
    return data.loc[mask]


def multiselect(label, values, key, placeholder, disabled=False):
    # Drop selections which no longer exist after an Excel update.
    if key in st.session_state:
        valid = [v for v in st.session_state[key] if v in values]
        if valid != st.session_state[key]:
            st.session_state[key] = valid
    return st.multiselect(
        label, values, key=key, placeholder=placeholder, disabled=disabled
    )


def show_table(data, key):
    if data.empty:
        st.info("No matching records. Try changing the filters.")
        return

    widths = {
        "Order ID": 112, "Product": 100, "Car": 140,
        "Seater": 72, "Colour": 130, "Packed On": 108,
        "Party Name": 180,
    }
    config = {}
    for col in data.columns:
        if col == "Packed On" and pd.api.types.is_datetime64_any_dtype(data[col]):
            config[col] = st.column_config.DateColumn(
                "Packed On", format="DD/MM/YY", width=108
            )
        elif col in widths:
            config[col] = st.column_config.TextColumn(
                col, width=widths[col], pinned=(col == "Order ID")
            )

    st.dataframe(
        data,
        width="stretch",
        hide_index=True,
        height=min(560, max(150, 32 * (len(data) + 1) + 8)),
        row_height=32,
        column_config=config,
        key=key,
    )


def download(data, filename, key):
    if not data.empty:
        st.download_button(
            "⬇ Download CSV",
            data=data.to_csv(index=False, date_format="%d/%m/%Y").encode("utf-8-sig"),
            file_name=filename,
            mime="text/csv",
            key=key,
            width="stretch",
        )


def clear_stock_filters():
    for key in ("stock_car", "stock_quality", "stock_colour", "stock_seater"):
        st.session_state[key] = []
    st.session_state["stock_search"] = ""


# ---------------- STOCK SUMMARY & SHARING ----------------
def stock_summary(data):
    """Count each matching stock row once; unmatched products go into Other."""
    cars = data["Car"].map(clean_value).replace("", "Not specified")
    products = data["Product"].map(clean_value).str.casefold()
    category = pd.Series("Other", index=data.index, dtype="object")
    for quality in reversed(QUALITIES):
        category.loc[products.str.contains(quality.casefold(), regex=False)] = quality
    grouped = (
        pd.DataFrame({"Car": cars, "Quality": category})
        .groupby(["Car", "Quality"], sort=False).size().unstack(fill_value=0)
        .reindex(index=cars.drop_duplicates().tolist(), fill_value=0)
    )
    columns = QUALITIES + (["Other"] if "Other" in grouped.columns else [])
    grouped = grouped.reindex(columns=columns, fill_value=0)
    grouped["Total"] = grouped.sum(axis=1)
    return grouped.reset_index()


def availability_table(data):
    """Public dealer table: no customer information, IDs, or packing dates."""
    fields = data.reindex(columns=DEALER_COLUMNS, fill_value="").copy()
    for col in DEALER_COLUMNS:
        fields[col] = fields[col].map(clean_value).replace("", "Not specified")
    return (
        fields.groupby(DEALER_COLUMNS, as_index=False, sort=False)
        .size().rename(columns={"size": "Available"})
    )


def stock_only_for_dealer(data):
    """Enforce the dealer data boundary server-side before storing/rendering."""
    stock = data.loc[data["Party Name"].str.casefold().eq("stock")]
    return stock.reindex(columns=DEALER_COLUMNS, fill_value="").copy()


def whatsapp_message(data):
    rows = availability_table(data)
    lines = ["CARIZMO | AVAILABLE STOCK", ""]
    for (car, product), group in rows.groupby(["Car", "Product"], sort=False):
        lines.append(f"*{car} | {product}*")
        for row in group.itertuples(index=False, name=None):
            _, _, seater, colour, quantity = row
            seat_label = f" · {seater} seater" if seater.isdigit() else (
                f" · {seater}" if seater != "Not specified" else ""
            )
            unit = "set" if quantity == 1 else "sets"
            lines.append(f"• {colour}{seat_label} — {quantity} {unit}")
        lines.append("")
    lines.extend([f"Total: {len(data)} sets", "Subject to current stock availability."])
    return "\n".join(lines)


def sharing_panel(data):
    if data.empty:
        return
    with st.expander("Share stock on WhatsApp"):
        st.caption("This message includes only the current filtered stock. No Order IDs or packing dates.")
        message = whatsapp_message(data)
        url = "https://wa.me/?text=" + quote(message, safe="")
        if len(url) <= 1800:
            st.link_button("Share on WhatsApp", url, width="stretch", type="primary")
        else:
            st.info("Message is long. Use the copy control or narrow your filters before sharing.")
        st.code(message, language=None, wrap_lines=True)


# ---------------- STOCK PAGE ----------------
def stock_page(stock, dealer=False):
    st.subheader("Available Stock")

    # Only six requested columns are ever sent to the stock table or CSV.
    visible_columns = DEALER_COLUMNS if dealer else STOCK_COLUMNS
    absent = [col for col in visible_columns if col not in stock.columns]
    display = stock.reindex(columns=visible_columns, fill_value="").copy()

    if absent:
        st.warning("Missing Excel fields: " + ", ".join(absent))

    left, right = st.columns(2)
    with left:
        cars = multiselect("Car", options(display, "Car"), "stock_car", "All cars")
    with right:
        qualities = multiselect(
            "Quality", QUALITIES, "stock_quality", "All qualities"
        )

    query = st.text_input(
        "Search stock", placeholder="Car, product, colour…" if dealer else "Order ID, car, colour…", key="stock_search",
        label_visibility="collapsed",
    )

    with st.expander("More filters · Colour & Seater"):
        colours = multiselect(
            "Colour", options(display, "Colour"), "stock_colour", "All colours",
            disabled="Colour" in absent,
        )
        seaters = multiselect(
            "Seater", options(display, "Seater"), "stock_seater", "All seaters",
            disabled="Seater" in absent,
        )

    active = bool(cars or qualities or colours or seaters or query.strip())
    if active:
        st.button("Clear filters", on_click=clear_stock_filters, width="stretch")

    result = display.copy()
    if cars:
        result = result[result["Car"].isin(cars)]
    if qualities:
        product = result["Product"].astype(str)
        mask = pd.Series(False, index=result.index)
        for quality in qualities:
            mask |= product.str.contains(quality, case=False, na=False, regex=False)
        result = result[mask]
    if colours:
        result = result[result["Colour"].isin(colours)]
    if seaters:
        result = result[result["Seater"].isin(seaters)]
    result = search(result, query)

    st.markdown(f"**{len(result)}** matching · **{len(stock)}** total stock")
    with st.expander("Car-wise stock summary"):
        st.caption("Based on your current filters. One row is counted as one set.")
        summary = stock_summary(result)
        show_table(summary, "stock_summary")
    sharing_panel(result)

    if dealer:
        st.caption("Available sets by car, product, seater and colour.")
        detail = availability_table(result)
    else:
        st.caption("Highest Order ID first · Swipe table sideways · Tap headings to sort.")
        detail = result
    show_table(detail, "stock_table")
    download(detail, "carizmo_stock.csv", "download_stock")


# ---------------- ORDERS PAGE ----------------
def orders_page(orders):
    st.subheader("Orders")
    query = st.text_input(
        "Search orders", placeholder="Order ID, party, car, colour…",
        key="orders_search", label_visibility="collapsed"
    )
    with st.expander("More filters"):
        parties = multiselect(
            "Party", options(orders, "Party Name"), "orders_party", "All parties"
        )
        products = multiselect(
            "Product", options(orders, "Product"), "orders_product", "All products"
        )
    result = orders.copy()
    if parties:
        result = result[result["Party Name"].isin(parties)]
    if products:
        result = result[result["Product"].isin(products)]
    result = search(result, query)

    st.markdown(f"**{len(result)}** matching · **{len(orders)}** total orders")
    st.caption("Highest Order ID first · Swipe sideways · Tap headings to sort.")
    show_table(result, "orders_table")
    download(result, "carizmo_orders.csv", "download_orders")


# ---------------- PARTIES PAGE ----------------
def parties_page(orders):
    st.subheader("Party Dashboard")
    party_data = orders[orders["Party Name"].ne("")]
    summary = (
        party_data.groupby("Party Name", as_index=False, sort=False)
        .size().rename(columns={"size": "Total Orders"})
    )
    query = st.text_input(
        "Search party", placeholder="Party name…", key="party_search",
        label_visibility="collapsed"
    )
    if query.strip():
        summary = summary[
            summary["Party Name"].str.contains(query.strip(), case=False, na=False, regex=False)
        ]
    st.markdown(f"**{len(summary)}** matching parties")
    st.caption("Parties with the highest Order ID appear first.")
    show_table(summary, "parties_table")

    st.markdown("**View orders of a party**")
    parties = options(party_data, "Party Name")
    if st.session_state.get("party_selected") not in [None] + parties:
        st.session_state["party_selected"] = None
    selected = st.selectbox(
        "Select party", parties, index=None, placeholder="Choose a party",
        key="party_selected"
    )
    if selected is not None:
        result = party_data[party_data["Party Name"] == selected]
        st.markdown(f"**{len(result)}** orders")
        show_table(result, "party_orders_table")
        download(result, "carizmo_party_orders.csv", "download_party")


# ---------------- NAVIGATION ----------------
st.title("CARIZMO")

st.caption("Admin access" if role == "admin" else "Dealer access · Available stock only")
if role == "admin":
    if not dealer_password or dealer_password == admin_password:
        st.caption("Dealer access is disabled until a different DEALER_PASSWORD is configured.")
    with st.container(key="bottom_nav"):
        page = st.radio(
            "Navigation", ["📦 Stock", "📋 Orders", "👥 Parties"],
            horizontal=True, index=0, key="navigation", label_visibility="collapsed",
        )
else:
    page = "📦 Stock"


# ---------------- LIVE DASHBOARD ----------------
def force_refresh():
    load_orders.clear()


@st.fragment(run_every=f"{REFRESH_SECONDS}s")
def live_dashboard():
    # Guard the fragment on every automatic refresh as well as full reruns.
    if st.session_state.get("access_role") != role:
        st.rerun()
    # Callback runs before data loading, so manual refresh fetches immediately.
    st.button("↻ Refresh data", key="refresh_data",
              on_click=force_refresh, width="stretch")
    try:
        data, last_synced = load_orders(ONEDRIVE_LINK)
        if role == "dealer":
            data = stock_only_for_dealer(data)
        st.session_state["last_good_data_" + role] = (data, last_synced)
        st.caption(f"🟢 Last synced: {last_synced:%d/%m/%y · %I:%M:%S %p} · Auto: 30s")
    except Exception:
        logging.exception("Carizmo workbook refresh failed")
        previous = st.session_state.get("last_good_data_" + role)
        if previous is None:
            st.error("Unable to load Excel. Check the OneDrive link and file permissions, then refresh.")
            return
        data, last_synced = previous
        st.warning(f"Refresh failed. Showing saved data from {last_synced:%d/%m/%y %I:%M:%S %p}.")

    if role == "dealer":
        stock_page(data.reindex(columns=DEALER_COLUMNS, fill_value=""), dealer=True)
        return

    is_stock = data["Party Name"].str.casefold().eq("stock")
    stock = data.loc[is_stock].copy()
    orders = data.loc[~is_stock].copy()

    if page == "📦 Stock":
        stock_page(stock)
    elif page == "📋 Orders":
        orders_page(orders)
    else:
        parties_page(orders)


live_dashboard()

with st.expander("Account"):
    if st.button("Log out", width="stretch"):
        st.session_state.clear()
        st.rerun()
