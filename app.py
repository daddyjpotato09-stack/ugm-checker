import io
from datetime import date
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="UGM - Settlement & Escrow Checking App",
    page_icon="🧾",
    layout="wide",
)

# Soft Lavender/Indigo theme distinct from Lazada (blue), Shopee (orange), and Combined (green)
st.markdown(
    """
    <style>
    .stApp {
        background-color: #EEF2FF;
    }
    .main-header {
        background-color: #E0E7FF;
        padding: 20px;
        border-radius: 10px;
        border-left: 6px solid #4338CA;
        margin-bottom: 20px;
    }
    .main-header h1 {
        color: #1E1B4B;
        margin: 0;
        font-size: 26px;
    }
    .main-header p {
        color: #3730A3;
        margin: 5px 0 0 0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="main-header">
        <h1>🧾 Lazada & Shopee Checking & Reconciliation Summary</h1>
        <p>Total Gross, Total Escrow, Discounts & Platform Charges (Money Received − Gross), and Funds Release</p>
    </div>
    """,
    unsafe_allow_html=True,
)


def read_excel_or_csv(uploaded_file, preferred_sheet=None, header_row=0):
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(uploaded_file, header=header_row)
    else:
        xls = pd.ExcelFile(uploaded_file)
        sheet = preferred_sheet if preferred_sheet in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=sheet, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def load_shopee_income(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
        df.columns = [str(c).strip() for c in df.columns]
        return df

    xls = pd.ExcelFile(uploaded_file)
    sheet = "Income" if "Income" in xls.sheet_names else xls.sheet_names[0]
    raw = pd.read_excel(xls, sheet_name=sheet, header=None)
    hdr_idx = 0
    for i in range(min(25, len(raw))):
        vals = [str(v).strip() for v in raw.iloc[i].tolist() if pd.notna(v)]
        if "Order ID" in vals:
            hdr_idx = i
            break
    df = pd.read_excel(xls, sheet_name=sheet, header=hdr_idx)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def parse_date_picker(picked_val, fallback_start, fallback_end):
    if isinstance(picked_val, (tuple, list)):
        if len(picked_val) == 2:
            return picked_val[0], picked_val[1]
        if len(picked_val) == 1:
            return picked_val[0], picked_val[0]
        return fallback_start, fallback_end
    if picked_val is not None:
        return picked_val, picked_val
    return fallback_start, fallback_end


# --- SIDEBAR: FILE UPLOADERS & REUSABLE DATE RANGE PICKER ---
st.sidebar.header("📁 Upload All 4 Platform Files")
laz_ord_file = st.sidebar.file_uploader(
    "1. Lazada Orders File", type=["xlsx", "csv"], key="chk_laz_ord"
)
laz_stmt_file = st.sidebar.file_uploader(
    "2. Lazada Statement / Money Received File", type=["xlsx", "csv"], key="chk_laz_stmt"
)
shp_ord_file = st.sidebar.file_uploader(
    "3. Shopee Orders File", type=["xlsx", "csv"], key="chk_shp_ord"
)
shp_inc_file = st.sidebar.file_uploader(
    "4. Shopee Income / Money Received File", type=["xlsx", "csv"], key="chk_shp_inc"
)

# Pre-load order files if present so date picker bounds match the uploaded data
laz_ord_df = None
shp_ord_df = None
min_d = date(2026, 11, 9)
max_d = date(2026, 11, 13)
date_bounds = []

if laz_ord_file is not None:
    laz_ord_df = read_excel_or_csv(laz_ord_file, preferred_sheet="sheet1", header_row=0)
    laz_ord_df["_dt"] = pd.to_datetime(laz_ord_df["createTime"], format="%d %b %Y %H:%M", errors="coerce")
    if laz_ord_df["_dt"].notna().any():
        date_bounds.append(laz_ord_df["_dt"].dropna())

if shp_ord_file is not None:
    shp_ord_df = read_excel_or_csv(shp_ord_file, preferred_sheet="orders", header_row=0)
    shp_ord_df["_dt"] = pd.to_datetime(shp_ord_df["Order Creation Date"], errors="coerce")
    if shp_ord_df["_dt"].notna().any():
        date_bounds.append(shp_ord_df["_dt"].dropna())

if date_bounds:
    all_ord_dt = pd.concat(date_bounds)
    min_d = all_ord_dt.min().date()
    max_d = all_ord_dt.max().date()

st.sidebar.markdown("---")
st.sidebar.header("📅 Date Range Chooser")

default_start = max(min_d, date(2026, 11, 9)) if min_d <= date(2026, 11, 13) <= max_d else min_d
default_end = min(max_d, date(2026, 11, 13)) if min_d <= date(2026, 11, 13) <= max_d else max_d
if default_start > default_end:
    default_start, default_end = min_d, max_d

picked_range = st.sidebar.date_input(
    "Select Start and End Date",
    value=(default_start, default_end),
    min_value=min_d,
    max_value=max_d,
    key="reusable_date_range_picker",
)

start_d, end_d = parse_date_picker(picked_range, default_start, default_end)
if start_d > end_d:
    st.sidebar.warning("Start date is after end date; swapping dates automatically.")
    start_d, end_d = end_d, start_d

auto_tag = f"{start_d.strftime('%b%d').lower()}-{end_d.strftime('%b%d-%Y').lower()}"
date_tag_input = st.sidebar.text_input("Output File Date Range Label", value=auto_tag).strip() or auto_tag

gross_basis = st.sidebar.radio(
    "Charges Basis (Money Received − Gross)",
    options=["Released Orders Gross Only", "All Window Orders Gross"],
    index=0,
)

# --- RUN CHECKING WHEN ALL 4 FILES ARE UPLOADED ---
if laz_ord_file and laz_stmt_file and shp_ord_file and shp_inc_file:
    laz_stmt_df = read_excel_or_csv(laz_stmt_file, preferred_sheet="Transaction Overview", header_row=0)
    shp_inc_df = load_shopee_income(shp_inc_file)

    start_ts = pd.Timestamp(start_d)
    end_ts = pd.Timestamp(end_d).replace(hour=23, minute=59, second=59)

    st.info(f"**Active Checking Window:** `{start_d.strftime('%Y-%m-%d')}` to `{end_d.strftime('%Y-%m-%d')}`")

    # --- LAZADA ---
    l_sub = laz_ord_df[(laz_ord_df["_dt"] >= start_ts) & (laz_ord_df["_dt"] <= end_ts)].copy()
    l_gross_col = "unitPrice" if "unitPrice" in l_sub.columns else "paidPrice"
    l_sub[l_gross_col] = pd.to_numeric(l_sub[l_gross_col], errors="coerce").fillna(0.0)

    l_grp = (
        l_sub.groupby("orderNumber", as_index=False)
        .agg({"_dt": "min", "customerName": "first", l_gross_col: "sum"})
        .rename(columns={"orderNumber": "Order ID", l_gross_col: "Gross Sales"})
    )
    l_grp["Order ID"] = l_grp["Order ID"].astype(str).str.strip()
    l_grp["Platform"] = "Lazada"

    laz_stmt_df["Order No."] = laz_stmt_df["Order No."].astype(str).str.strip()
    laz_stmt_df["Amount"] = pd.to_numeric(laz_stmt_df["Amount"], errors="coerce").fillna(0.0)
    l_stmt_grp = laz_stmt_df.groupby("Order No.", as_index=False)["Amount"].sum()

    l_merged = pd.merge(l_grp, l_stmt_grp, left_on="Order ID", right_on="Order No.", how="left")
    l_merged["Funds Release"] = l_merged["Amount"].fillna(0.0).round(2)
    l_merged["Status"] = l_merged["Amount"].notna().map({True: "Released", False: "Escrow / On Hold"})
    l_merged["Escrow Amount"] = l_merged.apply(
        lambda r: round(r["Gross Sales"], 2) if pd.isna(r["Amount"]) else 0.0, axis=1
    )
    l_merged["Released Gross"] = l_merged.apply(
        lambda r: round(r["Gross Sales"], 2) if pd.notna(r["Amount"]) else 0.0, axis=1
    )

    l_total_gross = round(float(l_merged["Gross Sales"].sum()), 2)
    l_rel_gross = round(float(l_merged["Released Gross"].sum()), 2)
    l_total_escrow = round(float(l_merged["Escrow Amount"].sum()), 2)
    l_total_funds = round(float(l_merged["Funds Release"].sum()), 2)
    l_base_charges = l_rel_gross if gross_basis.startswith("Released") else l_total_gross
    l_charges = round(l_total_funds - l_base_charges, 2)

    l_window_ids = set(l_merged["Order ID"])
    l_stmt_outside = l_stmt_grp[
        ~l_stmt_grp["Order No."].isin(l_window_ids) & (l_stmt_grp["Order No."] != "")
    ]

    # --- SHOPEE ---
    s_sub = shp_ord_df[(shp_ord_df["_dt"] >= start_ts) & (shp_ord_df["_dt"] <= end_ts)].copy()
    s_gross_col = "Product Subtotal" if "Product Subtotal" in s_sub.columns else "Grand Total"
    s_cust_col = "Receiver Name" if "Receiver Name" in s_sub.columns else "Username (Buyer)"
    s_sub[s_gross_col] = pd.to_numeric(s_sub[s_gross_col], errors="coerce").fillna(0.0)

    s_grp = (
        s_sub.groupby("Order ID", as_index=False)
        .agg({"_dt": "min", s_cust_col: "first", s_gross_col: "sum"})
        .rename(columns={s_cust_col: "customerName", s_gross_col: "Gross Sales"})
    )
    s_grp["Order ID"] = s_grp["Order ID"].astype(str).str.strip()
    s_grp["Platform"] = "Shopee"

    shp_payout_col = "Total Released Amount (₱)"
    if shp_payout_col not in shp_inc_df.columns:
        cands = [c for c in shp_inc_df.columns if "released amount" in c.lower()]
        shp_payout_col = cands[0] if cands else shp_inc_df.columns[-1]

    shp_inc_df["Order ID"] = shp_inc_df["Order ID"].astype(str).str.strip()
    shp_inc_df[shp_payout_col] = pd.to_numeric(shp_inc_df[shp_payout_col], errors="coerce").fillna(0.0)
    s_inc_grp = shp_inc_df.groupby("Order ID", as_index=False)[shp_payout_col].sum()

    s_merged = pd.merge(s_grp, s_inc_grp, on="Order ID", how="left")
    s_merged["Funds Release"] = s_merged[shp_payout_col].fillna(0.0).round(2)
    s_merged["Status"] = s_merged[shp_payout_col].notna().map({True: "Released", False: "Escrow / On Hold"})
    s_merged["Escrow Amount"] = s_merged.apply(
        lambda r: round(r["Gross Sales"], 2) if pd.isna(r[shp_payout_col]) else 0.0, axis=1
    )
    s_merged["Released Gross"] = s_merged.apply(
        lambda r: round(r["Gross Sales"], 2) if pd.notna(r[shp_payout_col]) else 0.0, axis=1
    )

    s_total_gross = round(float(s_merged["Gross Sales"].sum()), 2)
    s_rel_gross = round(float(s_merged["Released Gross"].sum()), 2)
    s_total_escrow = round(float(s_merged["Escrow Amount"].sum()), 2)
    s_total_funds = round(float(s_merged["Funds Release"].sum()), 2)
    s_base_charges = s_rel_gross if gross_basis.startswith("Released") else s_total_gross
    s_charges = round(s_total_funds - s_base_charges, 2)

    s_window_ids = set(s_merged["Order ID"])
    s_inc_outside = s_inc_grp[
        ~s_inc_grp["Order ID"].isin(s_window_ids) & (s_inc_grp["Order ID"] != "")
    ]

    # --- COMBINED ---
    c_total_gross = round(l_total_gross + s_total_gross, 2)
    c_total_escrow = round(l_total_escrow + s_total_escrow, 2)
    c_total_funds = round(l_total_funds + s_total_funds, 2)
    c_charges = round(l_charges + s_charges, 2)

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Gross", f"₱{c_total_gross:,.2f}")
    k2.metric("Total Escrow", f"₱{c_total_escrow:,.2f}")
    k3.metric("Discounts & Platform Charges", f"₱{c_charges:,.2f}")
    k4.metric("Total Funds Release", f"₱{c_total_funds:,.2f}")

    st.caption(f"Formula: **Total Money Received − Total Gross ({gross_basis})**")

    summary_df = pd.DataFrame(
        [
            {
                "Platform": "Lazada",
                "Orders in Window": len(l_merged),
                "Released Orders": int((l_merged["Status"] == "Released").sum()),
                "Escrow Orders": int((l_merged["Status"] == "Escrow / On Hold").sum()),
                "Total Gross": l_total_gross,
                "Total Escrow": l_total_escrow,
                "Discounts & Platform Charges": l_charges,
                "Total Funds Release": l_total_funds,
            },
            {
                "Platform": "Shopee",
                "Orders in Window": len(s_merged),
                "Released Orders": int((s_merged["Status"] == "Released").sum()),
                "Escrow Orders": int((s_merged["Status"] == "Escrow / On Hold").sum()),
                "Total Gross": s_total_gross,
                "Total Escrow": s_total_escrow,
                "Discounts & Platform Charges": s_charges,
                "Total Funds Release": s_total_funds,
            },
            {
                "Platform": "Combined Total",
                "Orders in Window": len(l_merged) + len(s_merged),
                "Released Orders": int(
                    (l_merged["Status"] == "Released").sum() + (s_merged["Status"] == "Released").sum()
                ),
                "Escrow Orders": int(
                    (l_merged["Status"] == "Escrow / On Hold").sum()
                    + (s_merged["Status"] == "Escrow / On Hold").sum()
                ),
                "Total Gross": c_total_gross,
                "Total Escrow": c_total_escrow,
                "Discounts & Platform Charges": c_charges,
                "Total Funds Release": c_total_funds,
            },
        ]
    )

    st.markdown("---")
    st.subheader("📊 Checking Summary Table")
    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    st.subheader("🔍 Checking Notes")
    c_chk1, c_chk2 = st.columns(2)
    with c_chk1:
        st.info(
            f"**Lazada Statement Orders Outside Selected Order Window:** {len(l_stmt_outside)} orders "
            f"(₱{l_stmt_outside['Amount'].sum():,.2f})"
        )
    with c_chk2:
        st.info(
            f"**Shopee Income Orders Outside Selected Order Window:** {len(s_inc_outside)} orders "
            f"(₱{s_inc_outside[shp_payout_col].sum():,.2f})"
        )

    detail_cols = [
        "_dt",
        "Platform",
        "Order ID",
        "customerName",
        "Status",
        "Gross Sales",
        "Funds Release",
        "Escrow Amount",
    ]
    combined_detail = (
        pd.concat([l_merged[detail_cols], s_merged[detail_cols]], ignore_index=True)
        .sort_values(by=["_dt", "Platform", "Order ID"])
        .reset_index(drop=True)
    )
    combined_detail["Discounts & Platform Charges"] = (
        combined_detail["Funds Release"] - combined_detail["Gross Sales"]
    ).round(2)
    combined_detail["Transaction Date"] = combined_detail["_dt"].dt.strftime("%Y-%m-%d %H:%M")

    combined_detail_out = combined_detail[
        [
            "Transaction Date",
            "Platform",
            "Order ID",
            "customerName",
            "Status",
            "Gross Sales",
            "Discounts & Platform Charges",
            "Funds Release",
            "Escrow Amount",
        ]
    ].rename(columns={"customerName": "Customer Name"})

    with st.expander("📋 View Chronological Order-Level Checking Table"):
        st.dataframe(combined_detail_out, use_container_width=True, hide_index=True)

    out_filename = f"UGM-CHECKING-{date_tag_input}.xlsx"
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Checking Summary", index=False)
        combined_detail_out.to_excel(writer, sheet_name="Order Checking Detail", index=False)

    st.sidebar.markdown("---")
    st.sidebar.download_button(
        label=f"📥 Download {out_filename}",
        data=buf.getvalue(),
        file_name=out_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info(
        f"👈 Use the **Date Range Chooser** in the sidebar (`{start_d}` to `{end_d}`) and upload all 4 files "
        "(Lazada Orders, Lazada Statement, Shopee Orders, Shopee Income) to run the check."
    )