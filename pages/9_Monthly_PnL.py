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
    try:
        ledger = read_ledger(ledger_file)
        orders = read_orders(order_files)
        P = prepare(ledger, orders)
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

        with st.spinner("Workbook ban raha hai..."):
            data = build_workbook(ledger, orders)
        st.download_button("⬇️ Download Monthly P&L Workbook", data,
                           file_name="Monthly_PnL.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.caption("Excel me kholte hi formulas calculate ho jayenge. 'Other operating expenses' ki yellow row me apne kharche bharo.")
    except Exception as e:
        st.error(f"Error: {e}")
else:
    st.info("Dono files upload karo.")
