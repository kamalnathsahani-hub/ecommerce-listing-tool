"""
pages/9_Monthly_PnL.py
AJIO ledger + order CSV upload karo -> Month-wise Order / Return / Payment / P&L Excel download karo.
(pnl_engine.py repo ke root me rakho, jahan app.py hai)
"""
import sys
from pathlib import Path

import pandas as pd
import streamlit as st

sys.path.append(str(Path(__file__).resolve().parent.parent))  # root folder import ke liye
from pnl_engine import read_ledger, read_orders, prepare, build_workbook

st.set_page_config(page_title="Monthly PnL", layout="wide")
st.title("📊 Monthly P&L - Orders, Returns, Payment Received / Pending")

c1, c2 = st.columns(2)
ledger_file = c1.file_uploader("1) AJIO Vendor Ledger (.xlsx)", type=["xlsx"])
order_files = c2.file_uploader("2) Order export (.csv) - ek ya zyada", type=["csv"], accept_multiple_files=True)

if ledger_file and order_files:
    st.info(f"📁 Ledger: **{ledger_file.name}** | Orders: **{len(order_files)}** CSV file(s) ready.")
    if st.button("📈 Generate Monthly P&L Report", type="primary", use_container_width=True):
        try:
            with st.status("📈 Monthly P&L calculate ho raha hai...", expanded=True) as status:
                st.write("1/3 Ledger aur Order CSV read ho rahe hain...")
                ledger = read_ledger(ledger_file)
                orders = read_orders(order_files)
                st.write("2/3 Orders, Returns aur Pending Payments reconcile ho rahe hain...")
                P = prepare(ledger, orders)
                st.write("3/3 Multi-sheet Excel workbook ban raha hai...")
                data = build_workbook(ledger, orders)
                status.update(label="✅ Monthly P&L Ready!", state="complete", expanded=False)
            st.session_state["pnl_last_result"] = {"P": P, "data": data}
        except Exception as e:
            st.error(f"Error: {e}")

    pnl_res = st.session_state.get("pnl_last_result")
    if pnl_res:
        P, data = pnl_res["P"], pnl_res["data"]
        L, inv, O = P["L"], P["inv"], P["O"]

        # ---- on-screen quick view (Excel me same numbers formulas se aate hain)
        cat = L.pivot_table(index="Doc Month", columns="Category", values="Receivable", aggfunc="sum", fill_value=0)
        st.subheader("Ledger month-wise (Receivable = AJIO ko hamein dena hai)")
        st.dataframe(cat.style.format("{:,.0f}"), use_container_width=True)

        m = st.columns(4)
        m[0].metric("Gross Sales", f"₹{L.loc[L.Category=='Sales Invoice','Receivable'].sum():,.0f}")
        m[1].metric("Returns", f"₹{-L.loc[L.Category=='Return / Credit Note','Receivable'].sum():,.0f}")
        m[2].metric("Payment Received", f"₹{L.loc[L.Category=='Payment (Bank)','Amount'].sum():,.0f}")
        m[3].metric("Payment Pending", f"₹{-L['Amount'].sum():,.0f}")

        # ---- SKU quick view
        sku = P["sku"]
        cols = {"sku": "SKU", "lines": "Order lines", "ret_pct": "Return %", "rev": "Net revenue",
                "net_profit": "Net profit", "margin": "Margin %"}
        fmt = {"Return %": "{:.0%}", "Margin %": "{:.0%}", "Net revenue": "{:,.0f}", "Net profit": "{:,.0f}"}
        t1, t2, t3 = st.tabs(["🏆 Top 20 by Profit", "📦 Top 20 by Orders", "⚠️ Highest Return"])
        with t1:
            st.dataframe(sku.sort_values("net_profit", ascending=False).head(20)[list(cols)].rename(columns=cols)
                         .style.format(fmt), use_container_width=True)
        with t2:
            st.dataframe(sku.head(20)[list(cols)].rename(columns=cols).style.format(fmt), use_container_width=True)
        with t3:
            st.dataframe(sku[sku["lines"] >= 10].sort_values("ret_pct", ascending=False).head(20)[list(cols)]
                         .rename(columns=cols).style.format(fmt), use_container_width=True)

        st.download_button("⬇️ Download Monthly P&L Workbook", data,
                           file_name="Monthly_PnL.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")
        st.caption("Workbook me sheets: Monthly_PnL, Action_Plan, Order_Summary, Order_Settlement, SKU_Analysis, Pending_Payments. Excel me kholte hi formulas calculate ho jayenge. 'Other operating expenses' ki yellow row me apne kharche bharo.")
else:
    st.session_state.pop("pnl_last_result", None)
    st.info("Dono files upload karo.")
