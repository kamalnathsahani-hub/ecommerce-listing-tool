import io
import numpy as np
import pandas as pd
import streamlit as st
from reco_engine.common import (
    clean_order_item_id,
    clean_sku_val,
    find_col,
    get_parent_style,
    norm_col_key,
    safe_read_csv,
)


def detect_marketplace_from_table(raw_df, source_name="") -> str:
    """Auto-detect Marketplace name from filename, sheet name, and column headers."""
    sname = str(source_name or "").lower()
    cols_str = " ".join(norm_col_key(c) for c in raw_df.columns)

    if "flipkart" in sname or "fsn" in cols_str or "order item id" in cols_str or "bank settlement value" in cols_str:
        return "Flipkart"
    if "amazon" in sname or "asin" in cols_str or "amazon-order-id" in cols_str:
        return "Amazon"
    if "myntra" in sname or "ppmp" in sname or "style id" in cols_str:
        return "Myntra"
    if "ajio" in sname or "jiomart" in sname:
        return "Ajio"
    if "meesho" in sname or "sub order no" in cols_str:
        return "Meesho"
    if "snapdeal" in sname or "supc" in cols_str:
        return "Snapdeal"
    return "Marketplace"


def classify_table(raw_df, source_name):
    cols_norm = {norm_col_key(c): c for c in raw_df.columns}
    sname = source_name.lower()

    if "channel code" in cols_norm and "actual net settlement" in cols_norm:
        return "UNIWARE_NFR"
    if "actual tp" in cols_norm or ("seller code" in cols_norm and "settled" in cols_norm):
        return "SNAPDEAL_RECO"
    if "channel order id" in cols_norm and "product sku code" in cols_norm:
        return "OMS_GURU"

    if any("bank settlement value" in k for k in cols_norm) and any("order item id" in k or "order id" in k for k in cols_norm):
        return "DIRECT_PAYMENT"

    if "::" in sname and any(
        x in sname
        for x in [
            "::gst_details",
            "::tds",
            "::tcs",
            "::fines",
            "::storage",
            "::value added",
            "::support",
            "::review",
            "::insight",
            "::google ads",
            "::mp fee",
            "::ads",
            "::non_order_spf",
        ]
    ):
        return "AUX_PAYMENT_SHEET"

    ad_signals = ["ad spend", "banner spend", "total spend", "direct units", "indirect units", "views", "clicks", "campaign id", "adgroup"]
    if sum(1 for k in ad_signals if any(k in c for c in cols_norm)) >= 3:
        return "DIRECT_ADS"

    ord_signals = ["order item id", "order id", "order item status", "order status", "order state", "sku", "fsn", "asin", "product title", "order date"]
    if sum(1 for k in ord_signals if any(k in c for c in cols_norm)) >= 3:
        return "DIRECT_ORDER"

    return "UNKNOWN"


def parse_ads_table(raw_df, source_name, mp_name=None):
    if not mp_name or mp_name == "AUTO":
        mp_name = detect_marketplace_from_table(raw_df, source_name)
    cols_norm = {norm_col_key(c): c for c in raw_df.columns}
    df = raw_df.copy()

    sku_col = find_col(cols_norm, ["sku id", "sku", "seller sku", "product sku", "fsn", "ad group name", "adgroup name", "campaign name"])
    name_col = find_col(cols_norm, ["product name", "adgroup name", "ad group name", "campaign name", "title"])
    spend_col = find_col(cols_norm, ["ad spend", "banner spend", "total spend", "spend", "cost"])
    dir_ord_col = find_col(cols_norm, ["direct units sold", "direct units", "total converted units", "ad orders", "units sold", "orders"])
    ind_ord_col = find_col(cols_norm, ["indirect units sold", "indirect units"])
    rev_col = find_col(cols_norm, ["total revenue", "direct revenue", "ad revenue", "revenue", "sales"])
    ind_rev_col = find_col(cols_norm, ["indirect revenue"])
    imp_col = find_col(cols_norm, ["views", "impressions"])
    clk_col = find_col(cols_norm, ["clicks"])
    date_col = find_col(cols_norm, ["date", "report date", "day", "month"])

    ad_norm = pd.DataFrame(index=df.index)
    ad_norm["Marketplace"] = mp_name
    ad_norm["Ad_Source"] = "PCA" if "pca" in source_name.lower() else ("PLA" if "pla" in source_name.lower() else "ADS")
    ad_norm["SKU_Code"] = df[sku_col].apply(clean_sku_val) if sku_col else "UNKNOWN_SKU"
    ad_norm["Product_Name"] = df[name_col].fillna("Ad Product").astype(str).str.strip() if name_col else ad_norm["SKU_Code"]
    ad_norm["Parent_Style"] = ad_norm["SKU_Code"].apply(get_parent_style)
    ad_norm["Ad_Spend"] = pd.to_numeric(df[spend_col], errors="coerce").fillna(0.0) if spend_col else 0.0

    dir_orders = pd.to_numeric(df[dir_ord_col], errors="coerce").fillna(0.0) if dir_ord_col else 0.0
    ind_orders = pd.to_numeric(df[ind_ord_col], errors="coerce").fillna(0.0) if ind_ord_col else 0.0
    ad_norm["Ad_Orders"] = dir_orders + ind_orders

    dir_rev = pd.to_numeric(df[rev_col], errors="coerce").fillna(0.0) if rev_col else 0.0
    ind_rev = pd.to_numeric(df[ind_rev_col], errors="coerce").fillna(0.0) if ind_rev_col else 0.0
    ad_norm["Ad_Revenue"] = dir_rev + ind_rev

    ad_norm["Impressions"] = pd.to_numeric(df[imp_col], errors="coerce").fillna(0.0) if imp_col else 0.0
    ad_norm["Clicks"] = pd.to_numeric(df[clk_col], errors="coerce").fillna(0.0) if clk_col else 0.0

    if date_col:
        dt = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
        ad_norm["Order_Month_Key"] = dt.dt.strftime("%Y-%m").fillna("9999-99")
    else:
        ad_norm["Order_Month_Key"] = "9999-99"

    ad_norm = ad_norm[(ad_norm["Ad_Spend"] > 0) | (ad_norm["Ad_Orders"] > 0) | (ad_norm["Clicks"] > 0)].copy()
    return ad_norm


def normalize_direct_marketplace(order_dfs, payment_dfs, mp_name=None):
    if not mp_name or mp_name == "AUTO":
        sample_df = order_dfs[0] if order_dfs else (payment_dfs[0] if payment_dfs else pd.DataFrame())
        mp_name = detect_marketplace_from_table(sample_df, "") if not sample_df.empty else "Marketplace"
    if order_dfs:
        ord_raw = pd.concat(order_dfs, ignore_index=True)
        o_cols = {norm_col_key(c): c for c in ord_raw.columns}
        o_id_col = find_col(o_cols, ["order item id", "sub order id", "suborder code", "order id"])
        o_main_id = find_col(o_cols, ["order id", "order item id"])
        o_sku = find_col(o_cols, ["sku", "seller sku", "product sku", "sku id", "fsn"])
        o_name = find_col(o_cols, ["product title", "product name", "title", "product"])
        o_status = find_col(o_cols, ["order item status", "order state", "order status", "status"])
        o_ret_reason = find_col(o_cols, ["return reason", "return sub reason", "cancellation reason"])
        o_date = find_col(o_cols, ["order date", "ordered on", "created date"])
        o_del_date = find_col(o_cols, ["order delivery date", "delivery date", "delivered on"])
        o_ret_date = find_col(o_cols, ["order return approval date", "return date"])
        o_qty = find_col(o_cols, ["quantity", "qty"])
        o_price = find_col(o_cols, ["sale amount", "selling price", "invoice amount", "total"])
        o_trk = find_col(o_cols, ["delivery tracking id", "tracking id", "awb"])

        odf = pd.DataFrame(index=ord_raw.index)
        odf["Join_Key"] = ord_raw[o_id_col].apply(clean_order_item_id) if o_id_col else ""
        odf["Order_ID"] = ord_raw[o_main_id].astype(str).str.strip() if o_main_id else odf["Join_Key"]
        odf["Sub_Order_ID"] = odf["Join_Key"]
        odf["SKU_Code"] = ord_raw[o_sku].apply(clean_sku_val) if o_sku else "UNKNOWN_SKU"
        odf["Product_Name"] = ord_raw[o_name].fillna("Product").astype(str).str.replace('"', "", regex=False).str.strip() if o_name else odf["SKU_Code"]
        odf["Raw_Status"] = ord_raw[o_status].fillna("").astype(str).str.strip() if o_status else ""
        odf["Return_Reason"] = ord_raw[o_ret_reason].fillna("Not Specified").astype(str).str.strip() if o_ret_reason else "Not Specified"
        odf["Order_Date"] = ord_raw[o_date] if o_date else ""
        odf["Delivery_Date"] = ord_raw[o_del_date] if o_del_date else ""
        odf["Return_Date"] = ord_raw[o_ret_date] if o_ret_date else ""
        odf["Qty"] = pd.to_numeric(ord_raw[o_qty], errors="coerce").fillna(1.0) if o_qty else 1.0
        odf["Gross_Sale"] = pd.to_numeric(ord_raw[o_price], errors="coerce").fillna(0.0) if o_price else 0.0
        odf["Invoice_No"] = ""
        odf["Tracking_ID"] = ord_raw[o_trk].fillna("").astype(str) if o_trk else ""
        odf = odf[(odf["Join_Key"] != "") & (odf["Join_Key"].str.lower() != "nan")].drop_duplicates(subset=["Join_Key"], keep="last")
    else:
        odf = pd.DataFrame()

    if payment_dfs:
        pay_raw = pd.concat(payment_dfs, ignore_index=True)
        p_cols = {norm_col_key(c): c for c in pay_raw.columns}
        p_id_col = find_col(p_cols, ["order item id", "sub order id", "order id"])
        p_settle = find_col(p_cols, ["bank settlement value", "settlement value", "net settlement"])
        p_pf = find_col(p_cols, ["protection fund", "spf", "claim", "compensation"])
        p_sale = find_col(p_cols, ["sale amount", "order amount", "item price"])
        p_ret_type = find_col(p_cols, ["return type", "order type", "transaction type"])
        p_sku = find_col(p_cols, ["seller sku", "sku", "sku id", "fsn"])

        pdf = pd.DataFrame(index=pay_raw.index)
        pdf["Join_Key"] = pay_raw[p_id_col].apply(clean_order_item_id) if p_id_col else ""
        pdf["Actual_Settlement"] = pd.to_numeric(pay_raw[p_settle], errors="coerce").fillna(0.0) if p_settle else 0.0
        pdf["Protection_Fund"] = pd.to_numeric(pay_raw[p_pf], errors="coerce").fillna(0.0) if p_pf else 0.0
        pdf["Pay_Sale_Amt"] = pd.to_numeric(pay_raw[p_sale], errors="coerce").fillna(0.0) if p_sale else 0.0
        pdf["Pay_Return_Type"] = pay_raw[p_ret_type].fillna("").astype(str).str.strip() if p_ret_type else ""
        pdf["Pay_SKU"] = pay_raw[p_sku].apply(clean_sku_val) if p_sku else "UNKNOWN_SKU"

        pdf = pdf[(pdf["Join_Key"] != "") & (pdf["Join_Key"].str.lower() != "nan")].groupby("Join_Key", as_index=False).agg(
            {
                "Actual_Settlement": "sum",
                "Protection_Fund": "sum",
                "Pay_Sale_Amt": "max",
                "Pay_Return_Type": "last",
                "Pay_SKU": "first",
            }
        )
    else:
        pdf = pd.DataFrame(columns=["Join_Key", "Actual_Settlement", "Protection_Fund", "Pay_Sale_Amt", "Pay_Return_Type", "Pay_SKU"])

    if not odf.empty and not pdf.empty:
        merged = odf.merge(pdf, on="Join_Key", how="left")
        merged["SKU_Code"] = merged["SKU_Code"].replace("UNKNOWN_SKU", np.nan).fillna(merged["Pay_SKU"]).fillna("UNKNOWN_SKU")
        merged["Gross_Sale"] = np.where(merged["Gross_Sale"] > 0, merged["Gross_Sale"], merged["Pay_Sale_Amt"].fillna(0.0))
        merged["Actual_Settlement"] = merged["Actual_Settlement"].fillna(0.0)
        merged["Protection_Fund"] = merged["Protection_Fund"].fillna(0.0)
        merged["Return_Type_Raw"] = merged["Pay_Return_Type"].fillna("")
    elif not odf.empty:
        merged = odf.copy()
        merged["Actual_Settlement"] = 0.0
        merged["Protection_Fund"] = 0.0
        merged["Return_Type_Raw"] = ""
    else:
        merged = pdf.copy()
        merged["Order_ID"] = merged["Join_Key"]
        merged["Sub_Order_ID"] = merged["Join_Key"]
        merged["SKU_Code"] = merged["Pay_SKU"]
        merged["Product_Name"] = merged["Pay_SKU"]
        merged["Gross_Sale"] = merged["Pay_Sale_Amt"]
        merged["Qty"] = 1.0
        merged["Raw_Status"] = merged["Pay_Return_Type"]
        merged["Return_Type_Raw"] = merged["Pay_Return_Type"]
        merged["Return_Reason"] = "Not Specified"
        merged["Order_Date"] = ""
        merged["Delivery_Date"] = ""
        merged["Return_Date"] = ""
        merged["Invoice_No"] = ""
        merged["Tracking_ID"] = ""

    st_u = merged["Raw_Status"].astype(str).str.upper()
    rt_u = merged["Return_Type_Raw"].astype(str).str.upper()

    is_cancelled = st_u.str.contains("CANCEL")
    is_rto = (~is_cancelled) & (st_u.str.contains("RTO|COURIER") | rt_u.str.contains("COURIER|RTO"))
    is_cir = (~is_cancelled) & (~is_rto) & (st_u.str.contains("RETURN") | rt_u.str.contains("CUSTOMER|CIR"))
    is_in_transit = (~is_cancelled) & (~is_rto) & (~is_cir) & st_u.str.contains("SHIP|DISPATCH|PACK|READY|TRANSIT|APPROVED|NEW")

    norm = pd.DataFrame(index=merged.index)
    norm["Source_Format"] = "DIRECT_MARKETPLACE"
    norm["Marketplace"] = mp_name
    norm["Order_ID"] = merged["Order_ID"].astype(str)
    norm["Sub_Order_ID"] = merged["Sub_Order_ID"].astype(str)
    norm["Invoice_No"] = merged["Invoice_No"].astype(str)
    norm["Order_Date"] = merged["Order_Date"]
    norm["Delivery_Date"] = merged["Delivery_Date"]
    norm["Return_Date"] = merged["Return_Date"]
    norm["SKU_Code"] = merged["SKU_Code"].astype(str).str.strip()
    norm["Product_Name"] = merged["Product_Name"].astype(str).str.strip()
    norm["Parent_Style"] = norm["SKU_Code"].apply(get_parent_style)
    norm["Qty"] = merged["Qty"]
    norm["Gross_Sale"] = merged["Gross_Sale"]
    norm["Actual_Settlement"] = merged["Actual_Settlement"]
    norm["Expected_Settlement"] = np.where(merged["Actual_Settlement"] != 0, merged["Actual_Settlement"], 0.0)
    norm["Unit_COGS"] = 0.0
    norm["Effective_COGS"] = 0.0
    norm["Protection_Fund"] = merged["Protection_Fund"]
    norm["Loss_Initiated_Flag"] = False
    norm["Status_Bucket"] = np.where(
        is_cancelled,
        "Cancelled",
        np.where(is_rto, "RTO", np.where(is_cir, "Customer Return", np.where(is_in_transit, "In-Transit / Active", "Delivered (Success)"))),
    )
    norm["Raw_Status"] = merged["Raw_Status"]
    norm["Return_Charge"] = np.where(is_cir & (merged["Actual_Settlement"] < 0), -merged["Actual_Settlement"], 0.0)
    norm["RTO_Charge"] = np.where(is_rto & (merged["Actual_Settlement"] < 0), -merged["Actual_Settlement"], 0.0)
    norm["Good_Return_Qty"] = np.where(is_cir | is_rto, merged["Qty"], 0.0)
    norm["Bad_Return_Qty"] = 0.0
    norm["Bad_Return_Loss"] = 0.0
    norm["Return_Reason"] = merged["Return_Reason"]
    norm["Tracking_ID"] = merged["Tracking_ID"]
    norm["Is_Unpaid_Delivered"] = (norm["Status_Bucket"] == "Delivered (Success)") & (norm["Actual_Settlement"] == 0)
    norm["Pending_Payout_Amt"] = np.where(norm["Is_Unpaid_Delivered"], norm["Gross_Sale"] * 0.70, 0.0)
    norm["Delivered_Profit"] = np.where(
        norm["Status_Bucket"] == "Delivered (Success)",
        norm["Actual_Settlement"] - norm["Effective_COGS"],
        0.0,
    )
    return norm


def build_cost_template(df):
    sku_tbl = df.groupby(["SKU_Code", "Parent_Style", "Product_Name"], as_index=False).agg(
        Total_Orders=("Order_ID", "count"),
        Avg_Selling_Price=("Gross_Sale", "mean"),
    )
    sku_tbl["Avg_Selling_Price"] = sku_tbl["Avg_Selling_Price"].round(2)
    sku_tbl["Unit_Cost"] = 0.0
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        sku_tbl.to_excel(writer, index=False, sheet_name="SKU_Cost_Master")
    return out.getvalue()


def apply_cost_file(df, cost_file, save_to_master=False):
    if cost_file.name.lower().endswith(".csv"):
        cdf = safe_read_csv(cost_file.getvalue())
    else:
        cdf = pd.read_excel(cost_file)
    c_cols = {norm_col_key(c): c for c in cdf.columns}
    sku_c = find_col(c_cols, ["sku code", "sku", "seller sku"])
    cost_c = find_col(c_cols, ["unit cost", "cost", "cost price", "purchase price", "cogs"])
    if not sku_c or not cost_c:
        st.error("❌ Cost file me 'SKU_Code' aur 'Unit_Cost' columns nahi mile.")
        return df
    cost_map = dict(zip(cdf[sku_c].apply(clean_sku_val), pd.to_numeric(cdf[cost_c], errors="coerce").fillna(0.0)))
    if save_to_master:
        from reco_engine.cost_master import save_cost_master
        save_cost_master(cost_map)
    df = df.copy()
    df["Unit_COGS"] = df["SKU_Code"].map(cost_map).fillna(df["Unit_COGS"])
    df["Effective_COGS"] = df["Unit_COGS"] * df["Qty"]
    df["Delivered_Profit"] = np.where(
        df["Status_Bucket"] == "Delivered (Success)",
        np.where(df["Actual_Settlement"] != 0, df["Actual_Settlement"], df["Expected_Settlement"]) - df["Effective_COGS"],
        0.0,
    )
    return df
