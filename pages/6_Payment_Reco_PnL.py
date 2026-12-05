import os
import sys
import pandas as pd
import streamlit as st

_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

from reco_engine import (
    APPS_SCRIPT_TEMPLATE,
    add_month_columns,
    apply_cost_file,
    apply_cost_master_to_df,
    build_ajio_pnl_workbook,
    build_channel_summary,
    build_cost_template,
    build_master_workbook,
    build_month_comparison,
    build_parent_style_summary,
    build_reprice_export,
    build_sku_action_plan,
    classify_table,
    detect_month_tag,
    get_gsheet_status,
    harvest_and_sync_costs_from_df,
    load_cost_master,
    normalize_direct_marketplace,
    normalize_oms_guru,
    normalize_snapdeal,
    normalize_uniware_nfr,
    parse_ads_table,
    prepare_ajio_pnl,
    read_ajio_ledger,
    read_ajio_orders,
    read_raw_tables,
)
from reco_engine.analytics import build_ad_performance_df

st.set_page_config(page_title="Payment Reco & Monthly P&L", page_icon="🧾", layout="wide")

st.title("🧾 Payment Reconciliation & Monthly P&L")
st.caption(
    "OMS Guru • Uniware (NFR Reco) • Snapdeal • Direct Marketplace (Orders + Payments + Ads) • AJIO Vendor Ledger & Orders | "
    "Multi-Month Side-by-Side Comparison + SKU & Style Action Plan"
)

gst_rate = 0.0

# --- SIDEBAR SETTINGS ---
with st.sidebar:
    st.header("⚙️ Reco & P&L Settings")
    default_mp_name = (
        st.text_input(
            "Default Marketplace Name (Direct Files)",
            value="",
            placeholder="e.g., Flipkart, Amazon, Myntra",
            help="Agar direct marketplace file me channel name column na ho to ye naam use hoga.",
        ).strip()
        or "Marketplace"
    )
    if st.button("⬅️ Back to Home", use_container_width=True):
        st.switch_page("app.py")
    st.divider()
    st.subheader("☁️ Google Sheet Cost Sync")
    gs_mode, gs_label = get_gsheet_status()
    st.caption(gs_label)
    _master_costs = load_cost_master()
    st.caption(f"💾 Saved SKU Cost Library: **{len(_master_costs)}** SKUs")
    with st.expander("🔗 Connect Google Sheet (1-Time Setup)", expanded=False):
        st.caption("Streamlit Cloud `Secrets` me `COST_SHEET_WEBHOOK_URL` dalein ya yahan paste karein:")
        wh_in = st.text_input(
            "Apps Script Web App URL:",
            value=st.session_state.get("gsheet_webhook_override", ""),
            placeholder="https://script.google.com/macros/s/.../exec",
            key="gsheet_wh_input",
        )
        if wh_in.strip() != st.session_state.get("gsheet_webhook_override", ""):
            st.session_state["gsheet_webhook_override"] = wh_in.strip()
            st.session_state.pop("gsheet_cost_cache", None)
            st.rerun()
        if st.button("🔄 Refresh Costs from Sheet", use_container_width=True):
            load_cost_master(force_remote=True)
            st.rerun()
        st.caption("Google Sheet -> Extensions -> Apps Script me ye code paste karke Web App deploy karein:")
        st.code(APPS_SCRIPT_TEMPLATE, language="javascript")

# --- STEP 1: SOURCE SELECTION ---
SOURCE_MODES = {
    "🔄 Auto-Detect (OMS / Uniware / Marketplace)": "AUTO",
    "📦 OMS Guru (Order Info CSV / ZIP)": "OMS_GURU",
    "🏭 Uniware / Snapdeal (NFR Reco & Settlement)": "UNIWARE",
    "🛒 Direct Marketplace (Orders + Payments + Ads)": "DIRECT",
    "🛍️ AJIO Vendor Ledger & Orders (Monthly P&L)": "AJIO_LEDGER",
}

selected_mode_label = st.radio(
    "1️⃣ Aap kis source ki files upload kar rahe hain?",
    options=list(SOURCE_MODES.keys()),
    horizontal=True,
    key="reco_source_mode",
)
selected_mode = SOURCE_MODES[selected_mode_label]

# =========================================================
# MODE A: AJIO VENDOR LEDGER & ORDERS (MONTHLY P&L)
# =========================================================
if selected_mode == "AJIO_LEDGER":
    st.subheader("🛍️ AJIO Vendor Ledger & Order Export — Monthly P&L & Pending Payments")
    c1, c2 = st.columns(2)
    ledger_file = c1.file_uploader("1) AJIO Vendor Ledger (.xlsx)", type=["xlsx"], key="ajio_ledger_up")
    order_files = c2.file_uploader("2) Order Export (.csv) — ek ya zyada", type=["csv"], accept_multiple_files=True, key="ajio_orders_up")

    if ledger_file and order_files:
        st.info(f"📁 Ledger: **{ledger_file.name}** | Orders: **{len(order_files)}** CSV file(s) ready.")
        if st.button("📈 Generate AJIO Monthly P&L & Payment Reco", type="primary", use_container_width=True, key="ajio_pnl_btn"):
            try:
                with st.status("📈 AJIO Ledger & Orders reconcile ho rahe hain...", expanded=True) as status:
                    st.write("1/3 AJIO Vendor Ledger aur Order CSV read ho rahe hain...")
                    ledger = read_ajio_ledger(ledger_file)
                    orders = read_ajio_orders(order_files)
                    st.write("2/3 Month-wise Sales, Returns, Pending Payments aur SKU Action Plan ban raha hai...")
                    P = prepare_ajio_pnl(ledger, orders)
                    st.write("3/3 Formula-based Multi-sheet Excel workbook generate ho raha hai...")
                    data = build_ajio_pnl_workbook(ledger, orders)
                    status.update(label="✅ AJIO Monthly P&L & Payment Reco Ready!", state="complete", expanded=False)
                st.session_state["ajio_pnl_result"] = {"P": P, "data": data}
            except Exception as e:
                st.error(f"Error: {e}")

        pnl_res = st.session_state.get("ajio_pnl_result")
        if pnl_res:
            P, data = pnl_res["P"], pnl_res["data"]
            L = P["L"]

            st.download_button(
                "⬇️ Download AJIO Monthly P&L & Reco Workbook (Monthly_PnL.xlsx)",
                data,
                file_name="Monthly_PnL.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
            st.caption(
                "Workbook sheets: Monthly_PnL, Action_Plan, Order_Summary, Order_Settlement, SKU_Analysis, Pending_Payments. "
                "Excel me kholte hi formulas calculate ho jayenge."
            )

            m = st.columns(4)
            m[0].metric("Gross Sales", f"₹{L.loc[L.Category=='Sales Invoice','Receivable'].sum():,.0f}")
            m[1].metric("Returns", f"₹{-L.loc[L.Category=='Return / Credit Note','Receivable'].sum():,.0f}")
            m[2].metric("Payment Received", f"₹{L.loc[L.Category=='Payment (Bank)','Amount'].sum():,.0f}")
            m[3].metric("Payment Pending", f"₹{-L['Amount'].sum():,.0f}")

            cat = L.pivot_table(index="Doc Month", columns="Category", values="Receivable", aggfunc="sum", fill_value=0)
            st.subheader("📅 Month-wise Ledger Comparison (Receivable = AJIO ko hamein dena hai)")
            st.dataframe(cat.style.format("{:,.0f}"), use_container_width=True)

            sku = P["sku"]
            cols = {
                "sku": "SKU", "lines": "Order lines", "ret_pct": "Return %",
                "rev": "Net revenue", "net_profit": "Net profit", "margin": "Margin %",
            }
            fmt = {"Return %": "{:.0%}", "Margin %": "{:.0%}", "Net revenue": "{:,.0f}", "Net profit": "{:,.0f}"}
            t1, t2, t3 = st.tabs(["🏆 Top 20 by Profit", "📦 Top 20 by Orders", "⚠️ Highest Return (Action Required)"])
            with t1:
                st.dataframe(sku.sort_values("net_profit", ascending=False).head(20)[list(cols)].rename(columns=cols).style.format(fmt), use_container_width=True)
            with t2:
                st.dataframe(sku.head(20)[list(cols)].rename(columns=cols).style.format(fmt), use_container_width=True)
            with t3:
                st.dataframe(sku[sku["lines"] >= 10].sort_values("ret_pct", ascending=False).head(20)[list(cols)].rename(columns=cols).style.format(fmt), use_container_width=True)
    else:
        st.session_state.pop("ajio_pnl_result", None)
        st.info("👆 AJIO Vendor Ledger (.xlsx) aur Order Export (.csv) dono files upload karein.")

# =========================================================
# MODE B: OMS GURU / UNIWARE / SNAPDEAL / DIRECT MARKETPLACE
# =========================================================
else:
    uploaded_files = st.file_uploader(
        "2️⃣ Apni Files Upload Karein — CSV, XLSX, XLS, ya ZIP (Ek ya multiple months ki files ek saath upload kar sakte hain)",
        type=["csv", "xlsx", "xls", "zip"],
        accept_multiple_files=True,
        key="reco_files_up",
    )

    if uploaded_files:
        st.info(f"📁 **{len(uploaded_files)}** file(s) uploaded (`{selected_mode_label}`). Process karne ke liye niche button dabayein.")

        if st.button("🧾 Step 1: Parse & Prepare Data", type="primary", use_container_width=True, key="reco_parse_btn"):
            st.session_state.pop("reco_final_result", None)
            with st.status("🔍 Files read aur normalize ho rahi hain...", expanded=True) as status:
                legacy_norms = []
                direct_orders = []
                direct_payments = []
                ads_tables = []
                detected_log = []

                for f_obj in uploaded_files:
                    for tbl_name, raw_tbl in read_raw_tables(f_obj):
                        ftype = classify_table(raw_tbl, tbl_name)

                        if selected_mode == "OMS_GURU" and ftype in ["UNKNOWN", "DIRECT_ORDER"]:
                            if "order status" in [str(c).strip().lower() for c in raw_tbl.columns]:
                                ftype = "OMS_GURU"
                        elif selected_mode == "UNIWARE" and ftype == "UNKNOWN":
                            cols_l = [str(c).strip().lower() for c in raw_tbl.columns]
                            if "channel code" in cols_l:
                                ftype = "UNIWARE_NFR"

                        if ftype != "AUX_PAYMENT_SHEET":
                            detected_log.append(f"{tbl_name} → **{ftype}** ({len(raw_tbl):,} rows)")

                        if ftype == "UNIWARE_NFR":
                            legacy_norms.append(normalize_uniware_nfr(raw_tbl))
                        elif ftype == "SNAPDEAL_RECO":
                            legacy_norms.append(normalize_snapdeal(raw_tbl))
                        elif ftype == "OMS_GURU":
                            legacy_norms.append(normalize_oms_guru(raw_tbl))
                        elif ftype == "DIRECT_ORDER":
                            direct_orders.append(raw_tbl)
                        elif ftype == "DIRECT_PAYMENT":
                            direct_payments.append(raw_tbl)
                        elif ftype == "DIRECT_ADS":
                            ads_tables.append(parse_ads_table(raw_tbl, tbl_name, default_mp_name))

                all_norms = list(legacy_norms)
                if direct_orders or direct_payments:
                    all_norms.append(normalize_direct_marketplace(direct_orders, direct_payments, default_mp_name))

                if not all_norms:
                    status.update(label="❌ Koi Order ya Payment table detect nahi hui", state="error")
                    st.error("⚠️ Uploaded files me koi valid Order/Payment table nahi mili. Kripya file headers ya source mode check karein.")
                    st.session_state.pop("reco_parsed_data", None)
                else:
                    df = pd.concat(all_norms, ignore_index=True)
                    df = add_month_columns(df)
                    df, auto_cost_filled = apply_cost_master_to_df(df)
                    ads_df = pd.concat(ads_tables, ignore_index=True) if ads_tables else pd.DataFrame()
                    st.session_state["reco_parsed_data"] = {
                        "df": df,
                        "ads_df": ads_df,
                        "detected_log": detected_log,
                        "auto_cost_filled": auto_cost_filled,
                    }
                    status.update(label=f"✅ {len(df):,} Order rows parsed successfully!", state="complete", expanded=False)

        parsed_state = st.session_state.get("reco_parsed_data")
        if parsed_state:
            df = parsed_state["df"]
            ads_df = parsed_state["ads_df"]
            st.caption("Detected Tables: " + " | ".join(parsed_state["detected_log"]))
            if parsed_state.get("auto_cost_filled", 0) > 0:
                st.success(f"💾 Master SKU Cost Library se **{parsed_state['auto_cost_filled']:,}** rows ki Product Cost automatic fill ho gayi!")

            zero_cost_ratio = (df["Effective_COGS"] == 0).mean() if len(df) > 0 else 0
            cost_ready = True
            if zero_cost_ratio > 0.50:
                st.warning("⚠️ Uploaded files me Product Cost (COGS) missing hai! Accurate Profit & GST calculation ke liye SKU Cost upload karein ya Skip karein.")
                c1, c2, c3 = st.columns([1.2, 1.5, 1])
                with c1:
                    tmpl_bytes = build_cost_template(df)
                    st.download_button(
                        label="⬇️ Download SKU Cost Template",
                        data=tmpl_bytes,
                        file_name="SKU_Cost_Template.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                with c2:
                    cost_upload = st.file_uploader("Upload Filled Cost File (XLSX/CSV)", type=["xlsx", "xls", "csv"], key="reco_cost_up")
                    save_master_chk = st.checkbox("Save these costs to Master SKU Cost Library (Next time auto-fill hoga)", value=True, key="reco_save_master")
                with c3:
                    skip_cost = st.checkbox("Skip Cost & Continue (COGS = 0)", value=False, key="reco_skip_cost")

                if cost_upload is not None:
                    df = apply_cost_file(df, cost_upload, save_to_master=save_master_chk)
                    st.success("✅ Product Cost apply ho gayi!" + (" (Master Library me save bhi ho gayi)" if save_master_chk else ""))
                elif not skip_cost:
                    cost_ready = False
                    st.info("👆 P&L generate karne ke liye ya to filled Cost file upload karein ya 'Skip Cost & Continue' tick karein.")

            if cost_ready:
                if st.button("🚀 Step 2: Generate P&L, Multi-Month Comparison & Action Plan", type="primary", use_container_width=True, key="reco_build_btn"):
                    with st.status("📊 Multi-Month P&L, SKU Action Plan aur Excel Workbook ban raha hai...", expanded=True) as build_st:
                        ad_perf_df = build_ad_performance_df(df, ads_df)
                        month_tag = detect_month_tag(df)
                        monthly_df, side_df = build_month_comparison(df, ads_df, gst_rate)
                        ch_df = build_channel_summary(df, gst_rate)
                        sku_act_df = build_sku_action_plan(df, ads_df, gst_rate)
                        parent_df = build_parent_style_summary(sku_act_df)
                        reprice_bytes, reprice_cnt = build_reprice_export(sku_act_df)
                        excel_bytes, ordered_mps = build_master_workbook(df, ads_df, ad_perf_df, month_tag, gst_rate)
                        synced_cnt, sync_msg = harvest_and_sync_costs_from_df(df)
                        build_st.update(label="✅ Complete P&L & Action Plan Ready!", state="complete", expanded=False)
                    st.session_state["reco_final_result"] = {
                        "month_tag": month_tag,
                        "monthly_df": monthly_df,
                        "side_df": side_df,
                        "ch_df": ch_df,
                        "sku_act_df": sku_act_df,
                        "parent_df": parent_df,
                        "reprice_bytes": reprice_bytes,
                        "reprice_cnt": reprice_cnt,
                        "ad_perf_df": ad_perf_df,
                        "has_ads": not ads_df.empty,
                        "excel_bytes": excel_bytes,
                        "ordered_mps": ordered_mps,
                        "synced_cnt": synced_cnt,
                        "sync_msg": sync_msg,
                    }

        res = st.session_state.get("reco_final_result")
        if res:
            st.divider()
            st.success(
                f"🎉 Master Reconciliation Ready! **{len(res['ordered_mps'])}** Channel Tab(s) + "
                f"**{len(res['monthly_df'])}** Month(s) Comparison + SKU Action Plan"
            )
            if res.get("synced_cnt", 0) > 0:
                st.info(f"☁️ Cost Auto-Sync: **{res['synced_cnt']}** SKU / Master-SKU costs updated ({res.get('sync_msg', '')})")
            st.download_button(
                label=f"⬇️ Download Master Reco & Action Plan Excel (Payment_Reco_Master_{res['month_tag']}.xlsx)",
                data=res["excel_bytes"],
                file_name=f"Payment_Reco_Master_{res['month_tag']}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )

            ch_df = res["ch_df"]
            if not ch_df.empty:
                k1, k2, k3, k4, k5 = st.columns(5)
                k1.metric("Total Orders", f"{int(ch_df['Total Orders'].sum()):,}")
                k2.metric("Delivered", f"{int(ch_df['Delivered'].sum()):,}")
                k3.metric("Delivered Payout", f"₹{ch_df['Delivered Payout (₹)'].sum():,.0f}")
                tot_np = ch_df["True Net Profit (₹)"].sum()
                k4.metric("True Net Profit", f"₹{tot_np:,.0f}")
                k5.metric("Unpaid / Disputed", f"{int(ch_df['Unpaid / Disputed'].sum()):,}")

            tab_titles = ["📅 Month-by-Month Comparison", "🎯 SKU Action Plan", "👕 Parent Style P&L", "🏪 Channel Summary"]
            if res["has_ads"]:
                tab_titles.append("📣 Ad Performance & ROAS")
            tabs = st.tabs(tab_titles)

            with tabs[0]:
                st.subheader("📅 Side-by-Side Month-over-Month P&L Comparison")
                if not res["side_df"].empty:
                    st.dataframe(res["side_df"], use_container_width=True, hide_index=True)
                    if len(res["monthly_df"]) > 1:
                        chart_df = res["monthly_df"].set_index("Month")[["Delivered Payout (₹)", "Net Profit (₹)"]]
                        st.bar_chart(chart_df)
                else:
                    st.info("Month data detect nahi hua (Order Date missing hai).")

            with tabs[1]:
                st.subheader("🎯 SKU & Product Action Plan (Kya Action Lena Hai)")
                sku_act = res["sku_act_df"]
                c_f1, c_f2 = st.columns([2, 1])
                with c_f1:
                    action_opts = ["All"] + sorted(sku_act["Priority_Action"].unique().tolist())
                    sel_act = st.selectbox("Filter by Priority Action:", action_opts, key="reco_act_filter")
                with c_f2:
                    if res.get("reprice_cnt", 0) > 0 and res.get("reprice_bytes"):
                        st.download_button(
                            label=f"💰 Export {res['reprice_cnt']} Loss/High-Return SKUs for Pricing Calculator",
                            data=res["reprice_bytes"],
                            file_name=f"Reprice_Input_{res['month_tag']}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )
                view_act = sku_act if sel_act == "All" else sku_act[sku_act["Priority_Action"] == sel_act]
                show_cols = [
                    "Priority_Action", "Marketplace", "SKU_Code", "Product_Name",
                    "Total_Orders", "Delivered", "Returns", "Return_Rate_Pct",
                    "Unit_COGS", "Avg_Price", "Suggested_Price", "Net_Profit",
                    "Margin_Pct", "Top_Reason", "Specific_Next_Step"
                ]
                st.dataframe(view_act[show_cols], use_container_width=True, hide_index=True)

            with tabs[2]:
                st.subheader("👕 Parent-Style (Design-Level) P&L Summary")
                if not res["parent_df"].empty:
                    st.dataframe(res["parent_df"], use_container_width=True, hide_index=True)
                else:
                    st.info("Parent Style data available nahi hai.")

            with tabs[3]:
                st.subheader("🏪 Channel-Wise Consolidated Summary")
                st.dataframe(ch_df, use_container_width=True, hide_index=True)

            if res["has_ads"]:
                with tabs[4]:
                    st.subheader("📣 Product-Wise Ad Performance & ROAS")
                    st.dataframe(
                        res["ad_perf_df"][[
                            "Ad_Action", "Marketplace", "SKU_Code", "Total_Orders", "Ad_Orders",
                            "Organic_Orders", "Ad_Spend", "Ad_Revenue", "ROAS", "Net_Profit_After_Ads"
                        ]],
                        use_container_width=True,
                        hide_index=True,
                    )
    else:
        st.session_state.pop("reco_parsed_data", None)
        st.session_state.pop("reco_final_result", None)
        st.info("👆 Upar apna Source Mode chunein aur CSV / Excel / ZIP files upload karein.")
