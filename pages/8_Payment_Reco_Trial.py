import streamlit as st
import pandas as pd
import numpy as np
import zipfile
import io
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

st.set_page_config(page_title="Payment Reco v4.0 — Universal + Direct Marketplace & Ads", layout="wide")
st.title("📊 Universal Marketplace Payment & Ad Reconciliation (v4.0)")
st.info(
    "✅ Supports: (1) Uniware NFR Reco, (2) Snapdeal Settlement, (3) OMS Guru Order Info, "
    "(4) Direct Marketplace Orders + Payments + PLA/PCA Ad Reports (CSV/XLSX/ZIP)"
)

# --- SIDEBAR SETTINGS ---
with st.sidebar:
    st.header("⚙️ Reco Settings")
    gst_rate = st.number_input(
        "Purchase GST % on Actual Product Cost (DN)",
        min_value=0.0,
        max_value=28.0,
        value=5.0,
        step=0.5,
        help="Actual Product Cost (Success + SPF) par ye GST % alag se DN me count hoga."
    )
    default_mp_name = st.text_input(
        "Default Marketplace Name (for Direct Files)",
        value="",
        placeholder="e.g., Flipkart, Amazon, Myntra",
        help="Agar direct marketplace file me channel name column na ho to ye naam use hoga."
    ).strip() or "Marketplace"

uploaded_files = st.file_uploader(
    "Upload Order, Payment, Ad (PLA/PCA) ya Reco File(s) — CSV, XLSX, XLS, or ZIP",
    type=["csv", "xlsx", "xls", "zip"],
    accept_multiple_files=True
)

CHANNEL_DISPLAY_MAP = {
    "JBFASHION_MYNTRA": "Myntra (JB Fashion)",
    "FLIPKART_POSHAX": "Flipkart (Poshax)",
    "AJIO_VRATI_FASHION_PX": "Ajio PX (Vrati)",
    "AJIO_LERIYA_FASHION_AT": "Ajio AT (Leriya)"
}

def clean_order_info_mp(ch):
    s = str(ch)
    if "Myntra" in s:
        return "Myntra"
    if "Amazon" in s:
        return "Amazon"
    if "Ajio" in s:
        return "Ajio"
    if "Flipkart" in s:
        return "Flipkart"
    return s.strip() if s.strip() else "Other"

def get_parent_style(sku):
    return re.sub(
        r"-(28|30|32|34|36|38|40|42|XS|S|M|L|XL|XXL|3XL)$",
        "",
        str(sku),
        flags=re.IGNORECASE
    )

def find_col(cols_lower, candidates):
    for cand in candidates:
        if cand in cols_lower:
            return cols_lower[cand]
    for cand in candidates:
        for k, orig in cols_lower.items():
            if cand in k:
                return orig
    return None

def get_return_action_plan(reason_str, ret_rate_pct):
    r = str(reason_str).lower()
    if any(k in r for k in ["small", "tight"]):
        return "📏 Size Too Small: Size chart me +1 inch chest/waist update karein & 'Order 1 Size Up' likhein"
    elif any(k in r for k in ["large", "loose", "big"]):
        return "📏 Size Too Large: Garment measurements verify karein & Relaxed/Loose Fit mention karein"
    elif any(k in r for k in ["different", "wrong", "incorrect"]):
        return "📦 Wrong Product Sent: Warehouse barcode/SKU sticker mapping check karein & pack-scan mandatory karein"
    elif any(k in r for k in ["quality", "fabric", "material", "stitch", "tear", "damage", "defect"]):
        return "🧵 Quality / Defect Issue: Supplier lot ka QC check karein & damaged returns par SPF claim dalein"
    elif any(k in r for k in ["color", "colour", "shade", "image", "look", "description"]):
        return "📸 Color / Image Mismatch: True-color photos upload karein & fabric finish clear likhein"
    elif any(k in r for k in ["mind", "longer needed", "better price", "late"]):
        return "🚚 Impulse / Late Delivery: Same-day dispatch (SLA) maintain karein"
    elif "dispute" in r or "overdue" in r:
        return "⚖️ Payment Disputed/Overdue: Seller portal par ticket raise karke POD/return proof attach karein"
    else:
        if ret_rate_pct >= 40:
            return "🔍 High Return Audit: Top return comments check karke listing title, size chart aur packaging improve karein"
        return "✅ Monitor: Return comments/settlement status track karein"

def safe_read_csv(raw_bytes):
    # 1. Decode sample lines to find the actual header row (skips PLA/PCA metadata rows)
    text_sample = ""
    for enc in ("utf-8-sig", "utf-8", "latin1"):
        try:
            text_sample = raw_bytes[:50000].decode(enc, errors="replace")
            break
        except Exception:
            continue

    lines = text_sample.splitlines()
    best_skip = 0
    max_cols = 0
    for idx, line in enumerate(lines[:30]):
        col_count = line.count(",")
        if col_count > max_cols:
            max_cols = col_count
            best_skip = idx

    # 2. Try fast C-engine first, then fallback to python engine with on_bad_lines="skip"
    for enc in ("utf-8-sig", "latin1"):
        try:
            return pd.read_csv(
                io.BytesIO(raw_bytes),
                skiprows=best_skip,
                encoding=enc,
                low_memory=False
            )
        except Exception:
            try:
                return pd.read_csv(
                    io.BytesIO(raw_bytes),
                    skiprows=best_skip,
                    encoding=enc,
                    engine="python",
                    on_bad_lines="skip"
                )
            except Exception:
                continue

    return pd.DataFrame()

def read_raw_tables(file_obj):
    fname = file_obj.name
    lower = fname.lower()
    tables = []
    if lower.endswith(".zip"):
        with zipfile.ZipFile(file_obj, "r") as z:
            for inner in z.namelist():
                if inner.startswith("__MACOSX") or inner.endswith("/"):
                    continue
                ilower = inner.lower()
                with z.open(inner) as f:
                    raw_bytes = f.read()
                    if ilower.endswith(".csv"):
                        df_csv = safe_read_csv(raw_bytes)
                        if not df_csv.empty:
                            tables.append((inner, df_csv))
                    elif ilower.endswith((".xlsx", ".xls")):
                        xl = pd.ExcelFile(io.BytesIO(raw_bytes))
                        for sh in xl.sheet_names:
                            sh_df = xl.parse(sh)
                            if not sh_df.empty and len(sh_df.columns) >= 3:
                                tables.append((f"{inner}::{sh}", sh_df))
    elif lower.endswith(".csv"):
        df_csv = safe_read_csv(file_obj.read())
        if not df_csv.empty:
            tables.append((fname, df_csv))
    elif lower.endswith((".xlsx", ".xls")):
        xl = pd.ExcelFile(file_obj)
        for sh in xl.sheet_names:
            sh_df = xl.parse(sh)
            if not sh_df.empty and len(sh_df.columns) >= 3:
                tables.append((f"{fname}::{sh}", sh_df))
    return tables

def classify_table(raw_df, source_name):
    cols_lower = {str(c).strip().lower(): c for c in raw_df.columns}
    sname = source_name.lower()

    # 1. Existing 3 Reco Formats
    if "channel code" in cols_lower and "actual net settlement" in cols_lower:
        return "NFR_RECO"
    if "actual tp" in cols_lower or ("seller code" in cols_lower and "settled" in cols_lower):
        return "SNAPDEAL_RECO"
    if "channel order id" in cols_lower and "product sku code" in cols_lower:
        return "ORDER_INFO"

    # 2. Ad Reports (PLA / PCA / Sponsored Ads)
    ad_signals = [
        "ad spend", "total spend", "spend", "ad_spend", "cost",
        "direct units", "total converted units", "ad orders", "units sold",
        "views", "impressions", "clicks", "campaign name", "ad group"
    ]
    ad_hits = sum(1 for k in ad_signals if any(k in c for c in cols_lower))
    if ad_hits >= 3 or any(x in sname for x in ["pla", "pca", "ads", "ad_report", "campaign"]):
        if any(k in c for c in cols_lower for k in ["spend", "cost", "clicks", "impressions", "views"]):
            return "DIRECT_ADS"

    # 3. Direct Marketplace Payment / Settlement File
    pay_signals = [
        "bank settlement value", "settlement value", "neft id", "settlement ref",
        "protection fund", "marketplace fee", "commission", "fixed fee", "tcs", "tds"
    ]
    pay_hits = sum(1 for k in pay_signals if any(k in c for c in cols_lower))
    if pay_hits >= 2:
        return "DIRECT_PAYMENT"

    # 4. Direct Marketplace Order File
    ord_signals = [
        "order item id", "order id", "sub order", "order state", "order status",
        "sku", "fsn", "asin", "seller sku", "ordered on", "order date"
    ]
    ord_hits = sum(1 for k in ord_signals if any(k in c for c in cols_lower))
    if ord_hits >= 3:
        return "DIRECT_ORDER"

    return "UNKNOWN"

def parse_ads_table(raw_df, source_name, mp_name):
    cols_lower = {str(c).strip().lower(): c for c in raw_df.columns}
    df = raw_df.copy()

    sku_col = find_col(cols_lower, ["sku", "sku id", "seller sku", "product sku", "fsn", "listing id", "asin", "product id"])
    name_col = find_col(cols_lower, ["product name", "ad name", "campaign name", "title", "listing title"])
    spend_col = find_col(cols_lower, ["ad spend", "total spend", "spend", "amount spent", "cost"])
    orders_col = find_col(cols_lower, ["total converted units", "direct units sold", "converted units", "ad orders", "units sold", "orders", "conversions"])
    rev_col = find_col(cols_lower, ["total revenue", "direct revenue", "ad revenue", "revenue", "sales", "gmv"])
    imp_col = find_col(cols_lower, ["views", "impressions"])
    clk_col = find_col(cols_lower, ["clicks"])

    ad_norm = pd.DataFrame(index=df.index)
    ad_norm["Marketplace"] = mp_name
    ad_norm["Ad_Source"] = "PCA" if "pca" in source_name.lower() else ("PLA" if "pla" in source_name.lower() else "ADS")
    ad_norm["SKU_Code"] = df[sku_col].fillna("UNKNOWN_SKU").astype(str).str.strip() if sku_col else "UNKNOWN_SKU"
    ad_norm["Product_Name"] = df[name_col].fillna("Ad Product").astype(str).str.strip() if name_col else ad_norm["SKU_Code"]
    ad_norm["Parent_Style"] = ad_norm["SKU_Code"].apply(get_parent_style)
    ad_norm["Ad_Spend"] = pd.to_numeric(df[spend_col], errors="coerce").fillna(0.0) if spend_col else 0.0
    ad_norm["Ad_Orders"] = pd.to_numeric(df[orders_col], errors="coerce").fillna(0.0) if orders_col else 0.0
    ad_norm["Ad_Revenue"] = pd.to_numeric(df[rev_col], errors="coerce").fillna(0.0) if rev_col else 0.0
    ad_norm["Impressions"] = pd.to_numeric(df[imp_col], errors="coerce").fillna(0.0) if imp_col else 0.0
    ad_norm["Clicks"] = pd.to_numeric(df[clk_col], errors="coerce").fillna(0.0) if clk_col else 0.0

    ad_norm = ad_norm[(ad_norm["Ad_Spend"] > 0) | (ad_norm["Ad_Orders"] > 0) | (ad_norm["Clicks"] > 0)].copy()
    return ad_norm

def normalize_direct_marketplace(order_dfs, payment_dfs, mp_name):
    if order_dfs:
        ord_raw = pd.concat(order_dfs, ignore_index=True)
        o_cols = {str(c).strip().lower(): c for c in ord_raw.columns}
        o_id_col = find_col(o_cols, ["order item id", "sub order id", "suborder code", "order id", "amazon-order-id"])
        o_main_id = find_col(o_cols, ["order id", "amazon-order-id", "order item id"])
        o_sku = find_col(o_cols, ["sku", "seller sku", "product sku", "sku id", "fsn", "asin"])
        o_name = find_col(o_cols, ["product", "product name", "title", "item name"])
        o_status = find_col(o_cols, ["order state", "order status", "status", "item status"])
        o_ret_type = find_col(o_cols, ["return type", "return sub-type", "cancellation type"])
        o_ret_reason = find_col(o_cols, ["return reason", "cancellation reason", "reason"])
        o_date = find_col(o_cols, ["ordered on", "order date", "purchase-date", "created date"])
        o_del_date = find_col(o_cols, ["delivery date", "delivered on", "order delivery date"])
        o_ret_date = find_col(o_cols, ["return date", "return requested on", "return created date"])
        o_qty = find_col(o_cols, ["quantity", "qty", "item quantity"])
        o_price = find_col(o_cols, ["total", "selling price", "invoice amount", "item price", "sale amount", "order amount"])
        o_inv = find_col(o_cols, ["invoice no", "invoice number", "buyer invoice id"])
        o_trk = find_col(o_cols, ["tracking id", "awb", "shipment id"])

        odf = pd.DataFrame(index=ord_raw.index)
        odf["Join_Key"] = ord_raw[o_id_col].astype(str).str.strip().str.lstrip("'").str.lstrip("`") if o_id_col else ""
        odf["Order_ID"] = ord_raw[o_main_id].astype(str).str.strip().str.lstrip("'") if o_main_id else odf["Join_Key"]
        odf["Sub_Order_ID"] = odf["Join_Key"]
        odf["SKU_Code"] = ord_raw[o_sku].fillna("UNKNOWN_SKU").astype(str).str.strip() if o_sku else "UNKNOWN_SKU"
        odf["Product_Name"] = ord_raw[o_name].fillna("Product").astype(str).str.strip() if o_name else odf["SKU_Code"]
        odf["Raw_Status"] = ord_raw[o_status].fillna("").astype(str).str.strip() if o_status else ""
        odf["Return_Type_Raw"] = ord_raw[o_ret_type].fillna("").astype(str).str.strip() if o_ret_type else ""
        odf["Return_Reason"] = ord_raw[o_ret_reason].fillna("Not Specified").astype(str).str.strip() if o_ret_reason else "Not Specified"
        odf["Order_Date"] = ord_raw[o_date] if o_date else ""
        odf["Delivery_Date"] = ord_raw[o_del_date] if o_del_date else ""
        odf["Return_Date"] = ord_raw[o_ret_date] if o_ret_date else ""
        odf["Qty"] = pd.to_numeric(ord_raw[o_qty], errors="coerce").fillna(1.0) if o_qty else 1.0
        odf["Gross_Sale"] = pd.to_numeric(ord_raw[o_price], errors="coerce").fillna(0.0) if o_price else 0.0
        odf["Invoice_No"] = ord_raw[o_inv].fillna("").astype(str) if o_inv else ""
        odf["Tracking_ID"] = ord_raw[o_trk].fillna("").astype(str) if o_trk else ""
        odf = odf[odf["Join_Key"] != ""].drop_duplicates(subset=["Join_Key"], keep="last")
    else:
        odf = pd.DataFrame()

    if payment_dfs:
        pay_raw = pd.concat(payment_dfs, ignore_index=True)
        p_cols = {str(c).strip().lower(): c for c in pay_raw.columns}
        p_id_col = find_col(p_cols, ["order item id", "sub order id", "suborder code", "order id"])
        p_settle = find_col(p_cols, ["bank settlement value", "settlement value", "net settlement", "settled amount", "total settlement"])
        p_pf = find_col(p_cols, ["protection fund", "spf", "claim", "compensation", "seller protection"])
        p_sale = find_col(p_cols, ["sale amount", "order amount", "item price", "gross sale"])
        p_ret_type = find_col(p_cols, ["return type", "order type", "transaction type"])
        p_sku = find_col(p_cols, ["seller sku", "sku", "sku id", "fsn"])

        pdf = pd.DataFrame(index=pay_raw.index)
        pdf["Join_Key"] = pay_raw[p_id_col].astype(str).str.strip().str.lstrip("'").str.lstrip("`") if p_id_col else ""
        pdf["Actual_Settlement"] = pd.to_numeric(pay_raw[p_settle], errors="coerce").fillna(0.0) if p_settle else 0.0
        pdf["Protection_Fund"] = pd.to_numeric(pay_raw[p_pf], errors="coerce").fillna(0.0) if p_pf else 0.0
        pdf["Pay_Sale_Amt"] = pd.to_numeric(pay_raw[p_sale], errors="coerce").fillna(0.0) if p_sale else 0.0
        pdf["Pay_Return_Type"] = pay_raw[p_ret_type].fillna("").astype(str).str.strip() if p_ret_type else ""
        pdf["Pay_SKU"] = pay_raw[p_sku].fillna("UNKNOWN_SKU").astype(str).str.strip() if p_sku else "UNKNOWN_SKU"

        pdf = pdf[pdf["Join_Key"] != ""].groupby("Join_Key", as_index=False).agg({
            "Actual_Settlement": "sum",
            "Protection_Fund": "sum",
            "Pay_Sale_Amt": "max",
            "Pay_Return_Type": "last",
            "Pay_SKU": "first"
        })
    else:
        pdf = pd.DataFrame(columns=["Join_Key", "Actual_Settlement", "Protection_Fund", "Pay_Sale_Amt", "Pay_Return_Type", "Pay_SKU"])

    if not odf.empty and not pdf.empty:
        merged = odf.merge(pdf, on="Join_Key", how="outer")
        merged["SKU_Code"] = merged["SKU_Code"].fillna(merged["Pay_SKU"]).fillna("UNKNOWN_SKU")
        merged["Product_Name"] = merged["Product_Name"].fillna(merged["SKU_Code"])
        merged["Order_ID"] = merged["Order_ID"].fillna(merged["Join_Key"])
        merged["Sub_Order_ID"] = merged["Sub_Order_ID"].fillna(merged["Join_Key"])
        merged["Gross_Sale"] = merged["Gross_Sale"].fillna(merged["Pay_Sale_Amt"]).fillna(0.0)
        merged["Qty"] = merged["Qty"].fillna(1.0)
        merged["Actual_Settlement"] = merged["Actual_Settlement"].fillna(0.0)
        merged["Protection_Fund"] = merged["Protection_Fund"].fillna(0.0)
        merged["Raw_Status"] = merged["Raw_Status"].fillna(merged["Pay_Return_Type"]).fillna("")
        merged["Return_Type_Raw"] = merged["Return_Type_Raw"].fillna(merged["Pay_Return_Type"]).fillna("")
        merged["Return_Reason"] = merged["Return_Reason"].fillna("Not Specified")
        merged["Order_Date"] = merged["Order_Date"].fillna("")
        merged["Delivery_Date"] = merged["Delivery_Date"].fillna("")
        merged["Return_Date"] = merged["Return_Date"].fillna("")
        merged["Invoice_No"] = merged["Invoice_No"].fillna("")
        merged["Tracking_ID"] = merged["Tracking_ID"].fillna("")
    elif not odf.empty:
        merged = odf.copy()
        merged["Actual_Settlement"] = 0.0
        merged["Protection_Fund"] = 0.0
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
    is_rto = (~is_cancelled) & (st_u.str.contains("RTO|COURIER_RETURN|COURIER RETURN") | rt_u.str.contains("COURIER|RTO"))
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
        is_cancelled, "Cancelled",
        np.where(is_rto, "RTO",
        np.where(is_cir, "Customer Return",
        np.where(is_in_transit, "In-Transit / Active", "Delivered (Success)")))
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
        0.0
    )
    return norm

def detect_and_normalize_legacy(raw_df, fmt_type):
    cols_lower = {str(c).strip().lower(): c for c in raw_df.columns}

    if fmt_type == "NFR_RECO":
        df = raw_df.copy()
        ch_col = cols_lower["channel code"]
        df["Marketplace"] = df[ch_col].astype(str).str.strip().str.upper().map(
            lambda x: CHANNEL_DISPLAY_MAP.get(x, x)
        )
        st_col = cols_lower.get("order status")
        rt_col = cols_lower.get("return type")
        fr_col = cols_lower.get("forward reco status")

        order_st = df[st_col].astype(str).str.strip().str.upper() if st_col else pd.Series("", index=df.index)
        ret_type = df[rt_col].astype(str).str.strip().str.upper() if rt_col else pd.Series("NONE", index=df.index)
        fwd_reco = df[fr_col].astype(str).str.strip().str.upper() if fr_col else pd.Series("", index=df.index)

        act_settle = pd.to_numeric(df[cols_lower["actual net settlement"]], errors="coerce").fillna(0.0)
        exp_settle = pd.to_numeric(df[cols_lower["expected net settlement"]], errors="coerce").fillna(0.0) if "expected net settlement" in cols_lower else pd.Series(0.0, index=df.index)
        cost_price = pd.to_numeric(df[cols_lower["cost price"]], errors="coerce").fillna(0.0) if "cost price" in cols_lower else pd.Series(0.0, index=df.index)
        pf_val = pd.to_numeric(df[cols_lower["protection fund"]], errors="coerce").fillna(0.0) if "protection fund" in cols_lower else pd.Series(0.0, index=df.index)
        selling_price = pd.to_numeric(df[cols_lower["net selling price"]], errors="coerce").fillna(0.0) if "net selling price" in cols_lower else pd.Series(0.0, index=df.index)
        sale_qty = pd.to_numeric(df[cols_lower["uc sale quantity"]], errors="coerce").fillna(1.0) if "uc sale quantity" in cols_lower else pd.Series(1.0, index=df.index)
        ret_qty = pd.to_numeric(df[cols_lower["uc return quantity"]], errors="coerce").fillna(0.0) if "uc return quantity" in cols_lower else pd.Series(0.0, index=df.index)

        is_cancelled = (order_st == "CANCELLED") | ((ret_type == "NONE") & (act_settle == 0) & (fwd_reco == "CANCELLED"))
        is_rto = (~is_cancelled) & (ret_type == "RTO")
        is_cir = (~is_cancelled) & (ret_type == "CIR")
        is_in_transit = (~is_cancelled) & (~is_rto) & (~is_cir) & (order_st.isin(["SHIPPED", "DISPATCHED", "READY_TO_SHIP", "COURIER_ALLOCATED", "CREATED"]))

        norm = pd.DataFrame(index=df.index)
        norm["Source_Format"] = "NFR_RECO"
        norm["Marketplace"] = df["Marketplace"]
        norm["Order_ID"] = df[cols_lower.get("channel order code", cols_lower.get("order code"))].astype(str)
        norm["Sub_Order_ID"] = df[cols_lower.get("channel item code", cols_lower.get("order code"))].astype(str)
        norm["Invoice_No"] = df[cols_lower["sale invoice display code"]].fillna("").astype(str) if "sale invoice display code" in cols_lower else ""
        norm["Order_Date"] = df[cols_lower["channel created time"]] if "channel created time" in cols_lower else ""
        norm["Delivery_Date"] = df[cols_lower["channel delivered time"]] if "channel delivered time" in cols_lower else ""
        norm["Return_Date"] = df[cols_lower["return initiated date"]] if "return initiated date" in cols_lower else ""
        norm["SKU_Code"] = df[cols_lower["sku code"]].fillna("UNKNOWN_SKU").astype(str).str.strip() if "sku code" in cols_lower else "UNKNOWN_SKU"
        norm["Product_Name"] = norm["SKU_Code"]
        norm["Parent_Style"] = norm["SKU_Code"].apply(get_parent_style)
        norm["Qty"] = sale_qty
        norm["Gross_Sale"] = selling_price
        norm["Actual_Settlement"] = act_settle
        norm["Expected_Settlement"] = exp_settle
        norm["Unit_COGS"] = np.where(sale_qty > 0, cost_price / sale_qty, cost_price)
        norm["Effective_COGS"] = cost_price
        norm["Protection_Fund"] = pf_val
        norm["Loss_Initiated_Flag"] = False
        norm["Status_Bucket"] = np.where(
            is_cancelled, "Cancelled",
            np.where(is_rto, "RTO",
            np.where(is_cir, "Customer Return",
            np.where(is_in_transit, "In-Transit / Active", "Delivered (Success)")))
        )
        norm["Raw_Status"] = order_st + " (" + ret_type + ")"
        norm["Return_Charge"] = np.where(act_settle < 0, -act_settle, np.where(is_cir & (act_settle > 0), np.abs(exp_settle), 0.0))
        norm["RTO_Charge"] = np.where(is_rto, np.abs(act_settle), 0.0)
        norm["Good_Return_Qty"] = np.where(is_cir | is_rto, ret_qty, 0.0)
        norm["Bad_Return_Qty"] = 0.0
        norm["Bad_Return_Loss"] = 0.0
        rem_col = cols_lower.get("return remarks")
        rev_col = cols_lower.get("reverse reco status")
        rem_s = df[rem_col].fillna("").astype(str).str.strip() if rem_col else pd.Series("", index=df.index)
        rev_s = df[rev_col].fillna("").astype(str).str.strip() if rev_col else pd.Series("", index=df.index)
        norm["Return_Reason"] = np.where(rem_s != "", rem_s, np.where(rev_s != "", "CIR (" + rev_s + ")", "Customer Return (CIR)"))
        norm["Tracking_ID"] = df[cols_lower["order code"]].astype(str) if "order code" in cols_lower else ""
        norm["Is_Unpaid_Delivered"] = (norm["Status_Bucket"] == "Delivered (Success)") & ((act_settle == 0) | (fwd_reco.isin(["PAYMENT_DISPUTED", "PAYMENT_OVERDUE", "AWAITING_PAYMENT"])))
        norm["Pending_Payout_Amt"] = np.where(act_settle == 0, exp_settle, np.maximum(exp_settle - act_settle, 0.0))
        norm["Delivered_Profit"] = np.where(norm["Status_Bucket"] == "Delivered (Success)", np.where(act_settle != 0, act_settle, exp_settle) - cost_price, 0.0)
        return norm

    elif fmt_type == "SNAPDEAL_RECO":
        df = raw_df.copy()
        if "seller code" in cols_lower:
            sc_s = df[cols_lower["seller code"]].astype(str).str.strip().str.upper()
            if (sc_s == "S08163").any():
                df = df[sc_s == "S08163"].copy()
        st_col = cols_lower["order status"]
        df = df[df[st_col].notna() & (df[st_col].astype(str).str.strip() != "")].copy()
        order_st = df[st_col].astype(str).str.strip().str.upper()
        pay_st = df[cols_lower["payment status"]].astype(str).str.strip().str.upper() if "payment status" in cols_lower else pd.Series("", index=df.index)
        act_col = cols_lower.get("actual tp", cols_lower.get("settled"))
        exp_col = cols_lower.get("our tp", cols_lower.get("unsettled"))
        act_val = pd.to_numeric(df[act_col], errors="coerce").fillna(0.0) if act_col else pd.Series(0.0, index=df.index)
        exp_val = pd.to_numeric(df[exp_col], errors="coerce").fillna(0.0) if exp_col else pd.Series(0.0, index=df.index)
        cost_val = pd.to_numeric(df[cols_lower["cost price"]], errors="coerce").fillna(0.0) if "cost price" in cols_lower else pd.Series(0.0, index=df.index)
        pf_val = pd.to_numeric(df[cols_lower["claims & compensation"]], errors="coerce").fillna(0.0) if "claims & compensation" in cols_lower else pd.Series(0.0, index=df.index)
        sale_amt = pd.to_numeric(df[cols_lower["order amount"]], errors="coerce").fillna(0.0) if "order amount" in cols_lower else pd.Series(0.0, index=df.index)
        rpr_chg = pd.to_numeric(df[cols_lower["rpr charges (h)"]], errors="coerce").fillna(0.0) if "rpr charges (h)" in cols_lower else pd.Series(0.0, index=df.index)
        rto_chg = pd.to_numeric(df[cols_lower["rto charges (i)"]], errors="coerce").fillna(0.0) if "rto charges (i)" in cols_lower else pd.Series(0.0, index=df.index)

        is_cancelled = order_st.str.contains("CANCEL") | (pay_st == "CANCELLED ORDER")
        is_rto = (~is_cancelled) & order_st.isin(["COURIER RETURN", "RTO"])
        is_cir = (~is_cancelled) & order_st.isin(["CUSTOMER RETURN", "CIR"])
        is_loss = (~is_cancelled) & (~is_rto) & (~is_cir) & (order_st == "LOSS INITIATED")

        sku_col = cols_lower.get("uni sku", cols_lower.get("sku"))
        pname_col = cols_lower.get("product name", sku_col)

        norm = pd.DataFrame(index=df.index)
        norm["Source_Format"] = "SNAPDEAL_RECO"
        norm["Marketplace"] = "Snapdeal"
        norm["Order_ID"] = df[cols_lower["suborder code"]].astype(str) if "suborder code" in cols_lower else ""
        norm["Sub_Order_ID"] = norm["Order_ID"]
        norm["Invoice_No"] = df[cols_lower["supc"]].astype(str) if "supc" in cols_lower else ""
        norm["Order_Date"] = df[cols_lower["order_date"]] if "order_date" in cols_lower else ""
        norm["Delivery_Date"] = df[cols_lower["del_date"]] if "del_date" in cols_lower else ""
        norm["Return_Date"] = df[cols_lower["rpr_date"]] if "rpr_date" in cols_lower else ""
        norm["SKU_Code"] = df[sku_col].fillna("UNKNOWN_SKU").astype(str).str.strip() if sku_col else "UNKNOWN_SKU"
        norm["Product_Name"] = df[pname_col].fillna("Snapdeal Product").astype(str).str.strip() if pname_col else "Snapdeal Product"
        norm["Parent_Style"] = norm["SKU_Code"].apply(get_parent_style)
        norm["Qty"] = 1.0
        norm["Gross_Sale"] = sale_amt
        norm["Actual_Settlement"] = act_val
        norm["Expected_Settlement"] = exp_val
        norm["Unit_COGS"] = cost_val
        norm["Effective_COGS"] = cost_val
        norm["Protection_Fund"] = pf_val
        norm["Loss_Initiated_Flag"] = is_loss
        norm["Status_Bucket"] = np.where(is_cancelled, "Cancelled", np.where(is_rto, "RTO", np.where(is_cir, "Customer Return", np.where(is_loss, "Loss Initiated", "Delivered (Success)"))))
        norm["Raw_Status"] = order_st
        norm["Return_Charge"] = np.where(act_val < 0, -act_val, np.where(is_cir & (act_val > 0), np.abs(exp_val), np.abs(rpr_chg)))
        norm["RTO_Charge"] = np.where(is_rto, np.abs(act_val) + np.abs(rto_chg), 0.0)
        norm["Good_Return_Qty"] = np.where(is_cir | is_rto, 1.0, 0.0)
        norm["Bad_Return_Qty"] = np.where(is_loss, 1.0, 0.0)
        norm["Bad_Return_Loss"] = np.where(is_loss, cost_val, 0.0)
        norm["Return_Reason"] = np.where(is_loss, "Courier Loss Initiated (Claimable)", np.where(is_cir, "Customer Return (RPR)", "Courier Return (RTO)"))
        norm["Tracking_ID"] = norm["Order_ID"]
        norm["Is_Unpaid_Delivered"] = (norm["Status_Bucket"] == "Delivered (Success)") & (act_val == 0)
        norm["Pending_Payout_Amt"] = np.where(act_val == 0, exp_val, 0.0)
        norm["Delivered_Profit"] = np.where(norm["Status_Bucket"] == "Delivered (Success)", np.where(act_val != 0, act_val, exp_val) - cost_val, 0.0)
        return norm

    else:  # ORDER_INFO
        df = raw_df.copy()
        num_cols = ["Total", "Expected Payment", "Cost of Goods", "Calc Last Purchase Price", "Qty", "Expected Profit", "Return Good Qty", "Return Bad Qty", "Reverse Shipping Fee", "Settlement Amount"]
        for col in num_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0) if col in df.columns else 0.0
        st_s = df["Order Status"].fillna("").astype(str).str.strip() if "Order Status" in df.columns else pd.Series("", index=df.index)
        is_cancelled = st_s == "Cancelled"
        is_rto = st_s.isin(["Cancelled Return Received", "Cancel Init"])
        is_cir = st_s.isin(["Return Init", "Return Received"])
        is_in_transit = st_s.isin(["In Transit", "Ready to ship", "Packed", "New"])
        eff_cogs = np.where(df["Cost of Goods"] > 0, df["Cost of Goods"], df["Calc Last Purchase Price"] * df["Qty"])
        ret_chg = np.where(df["Expected Payment"] < 0, -df["Expected Payment"], df["Reverse Shipping Fee"])
        bad_loss = df["Return Bad Qty"] * df["Calc Last Purchase Price"]

        norm = pd.DataFrame(index=df.index)
        norm["Source_Format"] = "ORDER_INFO"
        norm["Marketplace"] = df["Channel Name"].apply(clean_order_info_mp) if "Channel Name" in df.columns else "Marketplace"
        norm["Order_ID"] = df["Channel Order Id"].astype(str) if "Channel Order Id" in df.columns else ""
        norm["Sub_Order_ID"] = df["Channel Sub Order Id"].astype(str) if "Channel Sub Order Id" in df.columns else ""
        norm["Invoice_No"] = df["Invoice Number"].fillna("").astype(str) if "Invoice Number" in df.columns else ""
        norm["Order_Date"] = df["Order Date"] if "Order Date" in df.columns else ""
        norm["Delivery_Date"] = df["Delivery Date"] if "Delivery Date" in df.columns else ""
        norm["Return_Date"] = df["Return Date"] if "Return Date" in df.columns else ""
        norm["SKU_Code"] = df["Product Sku Code"].fillna("UNKNOWN_SKU").astype(str).str.strip() if "Product Sku Code" in df.columns else "UNKNOWN_SKU"
        norm["Product_Name"] = df["Product Name"].fillna("Unknown Product").astype(str).str.strip() if "Product Name" in df.columns else "Product"
        norm["Parent_Style"] = norm["SKU_Code"].apply(get_parent_style)
        norm["Qty"] = df["Qty"]
        norm["Gross_Sale"] = df["Total"]
        norm["Actual_Settlement"] = df["Settlement Amount"]
        norm["Expected_Settlement"] = df["Expected Payment"]
        norm["Unit_COGS"] = df["Calc Last Purchase Price"]
        norm["Effective_COGS"] = eff_cogs
        norm["Protection_Fund"] = bad_loss
        norm["Loss_Initiated_Flag"] = False
        norm["Status_Bucket"] = np.where(is_cancelled, "Cancelled", np.where(is_rto, "RTO", np.where(is_cir, "Customer Return", np.where(is_in_transit, "In-Transit / Active", "Delivered (Success)"))))
        norm["Raw_Status"] = st_s
        norm["Return_Charge"] = np.where(is_cir, ret_chg, 0.0)
        norm["RTO_Charge"] = np.where(is_rto, ret_chg, 0.0)
        norm["Good_Return_Qty"] = df["Return Good Qty"]
        norm["Bad_Return_Qty"] = df["Return Bad Qty"]
        norm["Bad_Return_Loss"] = bad_loss
        norm["Return_Reason"] = df["Return Reason"].fillna("Not Specified").astype(str).str.strip() if "Return Reason" in df.columns else "Not Specified"
        norm["Tracking_ID"] = df["Shipment Tracker"].fillna("").astype(str) if "Shipment Tracker" in df.columns else ""
        pay_rec = df["Payment Received"].fillna("No").astype(str).str.strip().str.lower() if "Payment Received" in df.columns else pd.Series("no", index=df.index)
        norm["Is_Unpaid_Delivered"] = (norm["Status_Bucket"] == "Delivered (Success)") & (pay_rec != "yes")
        norm["Pending_Payout_Amt"] = np.where(norm["Is_Unpaid_Delivered"], df["Expected Payment"], 0.0)
        norm["Delivered_Profit"] = np.where(norm["Status_Bucket"] == "Delivered (Success)", df["Expected Profit"], 0.0)
        return norm

def build_cost_template(df):
    sku_tbl = df.groupby(["SKU_Code", "Parent_Style", "Product_Name"], as_index=False).agg(
        Total_Orders=("Order_ID", "count"),
        Avg_Selling_Price=("Gross_Sale", "mean")
    )
    sku_tbl["Avg_Selling_Price"] = sku_tbl["Avg_Selling_Price"].round(2)
    sku_tbl["Unit_Cost"] = 0.0
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        sku_tbl.to_excel(writer, index=False, sheet_name="SKU_Cost_Master")
    return out.getvalue()

def apply_cost_file(df, cost_file):
    if cost_file.name.lower().endswith(".csv"):
        cdf = safe_read_csv(cost_file.read())
    else:
        cdf = pd.read_excel(cost_file)
    c_cols = {str(c).strip().lower(): c for c in cdf.columns}
    sku_c = find_col(c_cols, ["sku_code", "sku", "sku code", "seller sku"])
    cost_c = find_col(c_cols, ["unit_cost", "cost", "cost price", "purchase price", "cogs"])
    if not sku_c or not cost_c:
        st.error("❌ Cost file me 'SKU_Code' aur 'Unit_Cost' columns nahi mile.")
        return df
    cost_map = dict(zip(cdf[sku_c].astype(str).str.strip(), pd.to_numeric(cdf[cost_c], errors="coerce").fillna(0.0)))
    df = df.copy()
    mapped_unit = df["SKU_Code"].map(cost_map).fillna(df["Unit_COGS"])
    df["Unit_COGS"] = mapped_unit
    df["Effective_COGS"] = df["Unit_COGS"] * df["Qty"]
    df["Delivered_Profit"] = np.where(
        df["Status_Bucket"] == "Delivered (Success)",
        np.where(df["Actual_Settlement"] != 0, df["Actual_Settlement"], df["Expected_Settlement"]) - df["Effective_COGS"],
        0.0
    )
    return df

def build_ad_performance_df(df, ads_df):
    ord_sku = df.groupby(["Marketplace", "Parent_Style", "SKU_Code", "Product_Name"], as_index=False).agg(
        Total_Orders=("Order_ID", "count"),
        Delivered_Orders=("Status_Bucket", lambda x: (x == "Delivered (Success)").sum()),
        Returns=("Status_Bucket", lambda x: (x == "Customer Return").sum()),
        Delivered_Profit=("Delivered_Profit", "sum"),
        Return_Charges=("Return_Charge", "sum")
    )
    ord_sku["Net_Profit_Before_Ads"] = ord_sku["Delivered_Profit"] - ord_sku["Return_Charges"]

    if ads_df is not None and not ads_df.empty:
        ad_grp = ads_df.groupby(["Marketplace", "SKU_Code"], as_index=False).agg(
            Ad_Spend=("Ad_Spend", "sum"),
            Ad_Orders=("Ad_Orders", "sum"),
            Ad_Revenue=("Ad_Revenue", "sum"),
            Impressions=("Impressions", "sum"),
            Clicks=("Clicks", "sum")
        )
        merged = ord_sku.merge(ad_grp, on=["Marketplace", "SKU_Code"], how="outer")
        for col in ["Total_Orders", "Delivered_Orders", "Returns", "Delivered_Profit", "Return_Charges", "Net_Profit_Before_Ads", "Ad_Spend", "Ad_Orders", "Ad_Revenue", "Impressions", "Clicks"]:
            merged[col] = merged[col].fillna(0.0)
        merged["Parent_Style"] = merged["Parent_Style"].fillna(merged["SKU_Code"].apply(get_parent_style))
        merged["Product_Name"] = merged["Product_Name"].fillna(merged["SKU_Code"])
    else:
        merged = ord_sku.copy()
        for col in ["Ad_Spend", "Ad_Orders", "Ad_Revenue", "Impressions", "Clicks"]:
            merged[col] = 0.0

    merged["Organic_Orders"] = np.maximum(merged["Total_Orders"] - merged["Ad_Orders"], 0.0)
    merged["ROAS"] = np.where(merged["Ad_Spend"] > 0, merged["Ad_Revenue"] / merged["Ad_Spend"], 0.0)
    merged["Net_Profit_After_Ads"] = merged["Net_Profit_Before_Ads"] - merged["Ad_Spend"]

    def ad_decision(r):
        if r["Ad_Spend"] > 0:
            if r["Net_Profit_After_Ads"] > 0 and (r["ROAS"] >= 3.0 or r["Ad_Orders"] >= 3):
                return "🟢 SCALE ADS — Winner (Budget Badhao)"
            elif r["Ad_Orders"] == 0 or r["Net_Profit_After_Ads"] < 0:
                return "🔴 REMOVE FROM ADS — Loss / Zero Ad Orders"
            else:
                return "🟡 OPTIMIZE ADS — Bid / Listing Check Karein"
        else:
            if r["Organic_Orders"] >= 5 and r["Net_Profit_Before_Ads"] > 0:
                return "🚀 START ADS — Strong Organic Winner"
            elif r["Organic_Orders"] >= 2 and r["Net_Profit_Before_Ads"] > 0:
                return "🔵 TEST ADS — Good Organic Potential"
            else:
                return "⚪ NO ACTION — Low Volume / Monitor"

    merged["Ad_Action"] = merged.apply(ad_decision, axis=1)
    rank_map = {"🔴": 1, "🚀": 2, "🟢": 3, "🟡": 4, "🔵": 5, "⚪": 6}
    merged["Rank"] = merged["Ad_Action"].apply(lambda x: rank_map.get(str(x)[:1], 9))
    return merged.sort_values(["Rank", "Ad_Spend", "Organic_Orders"], ascending=[True, False, False])

def detect_month_tag(df):
    if "Order_Date" not in df.columns:
        return "Report"
    parsed = pd.to_datetime(df["Order_Date"], errors="coerce").dropna()
    if parsed.empty:
        return "Report"
    return parsed.max().strftime("%b-%y")

def auto_fit_columns(ws, skip_cols=None, max_width=42, min_width=10, header_row=4):
    if skip_cols is None:
        skip_cols = set()
    for col in ws.columns:
        col_idx = col[0].column
        col_letter = get_column_letter(col_idx)
        if col_letter in skip_cols:
            continue
        max_len = 0
        for cell in col:
            if cell.row < header_row and cell.row in [1, 2]:
                continue
            val = str(cell.value or "")
            if val.startswith("="):
                max_len = max(max_len, 12)
            else:
                lines = val.split("\n")
                max_len = max(max_len, max((len(line) for line in lines), default=0))
        ws.column_dimensions[col_letter].width = min(max(max_len + 2.5, min_width), max_width)

def build_master_workbook(df, ads_df, ad_perf_df, month_tag, gst_rate):
    wb = openpyxl.Workbook()
    default_ws = wb.active

    FONT_SHEET_TITLE = Font(name="Calibri", size=14, bold=True, color="1B365D")
    FONT_TBL_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    FONT_LABEL = Font(name="Calibri", size=10, color="1A202C")
    FONT_LABEL_BOLD = Font(name="Calibri", size=10, bold=True, color="1A202C")
    FONT_VAL = Font(name="Calibri", size=10, color="1A202C")
    FONT_VAL_BOLD = Font(name="Calibri", size=10, bold=True, color="1A202C")
    FONT_NOTE_HINT = Font(name="Calibri", size=9, italic=True, color="4A5568")
    FONT_RED = Font(name="Calibri", size=10, bold=True, color="9B2C2C")
    FONT_AMBER = Font(name="Calibri", size=10, bold=True, color="975A16")
    FONT_GREEN = Font(name="Calibri", size=10, bold=True, color="22543D")

    FILL_NAVY = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    FILL_SLATE = PatternFill(start_color="2C5282", end_color="2C5282", fill_type="solid")
    FILL_PEACH = PatternFill(start_color="FBD38D", end_color="FBD38D", fill_type="solid")
    FILL_MINT = PatternFill(start_color="C6F6D5", end_color="C6F6D5", fill_type="solid")
    FILL_RED_SOFT = PatternFill(start_color="FED7D7", end_color="FED7D7", fill_type="solid")
    FILL_BLUE_SOFT = PatternFill(start_color="BEE3F8", end_color="BEE3F8", fill_type="solid")
    FILL_TOTAL = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")

    BORDER_CELL = Border(
        left=Side(style="thin", color="CBD5E0"), right=Side(style="thin", color="CBD5E0"),
        top=Side(style="thin", color="CBD5E0"), bottom=Side(style="thin", color="CBD5E0")
    )
    BORDER_BOX = Border(
        left=Side(style="thin", color="718096"), right=Side(style="thin", color="718096"),
        top=Side(style="thin", color="718096"), bottom=Side(style="thin", color="718096")
    )

    ordered_mps = list(df["Marketplace"].unique())

    # 1. CHANNEL-WISE RECO TABS
    for mp in ordered_mps:
        sub = df[df["Marketplace"] == mp].copy()
        tab_title = f"{mp} {month_tag}"[:31]
        ws = wb.create_sheet(title=tab_title)
        ws.views.sheetView[0].showGridLines = True

        tot_order = len(sub)
        cancelled = int((sub["Status_Bucket"] == "Cancelled").sum())
        rto_rows = sub[sub["Status_Bucket"] == "RTO"]
        cret_rows = sub[sub["Status_Bucket"] == "Customer Return"]
        loss_rows = sub[sub["Status_Bucket"] == "Loss Initiated"]

        rto = len(rto_rows)
        c_return = len(cret_rows)
        loss_cnt = len(loss_rows)

        rto_charge = round(rto_rows["RTO_Charge"].sum())
        pf_rows = sub[sub["Protection_Fund"] != 0]
        pf_sum = round(abs(pf_rows["Protection_Fund"].sum()))
        pf_cnt = len(pf_rows)
        spf_cogs = round(abs(pf_rows["Effective_COGS"].sum()))

        mp_ad_spend = 0.0
        if ads_df is not None and not ads_df.empty:
            mp_ad_spend = round(ads_df.loc[ads_df["Marketplace"] == mp, "Ad_Spend"].sum())

        neg_settle_sum = round(abs(sub.loc[sub["Actual_Settlement"] < 0, "Actual_Settlement"].sum()))
        pos_cir_rows = cret_rows[cret_rows["Actual_Settlement"] > 0]
        exp_pos_cir_sum = round(abs(pos_cir_rows["Expected_Settlement"].sum()))
        if neg_settle_sum == 0 and exp_pos_cir_sum == 0:
            exp_pos_cir_sum = round(cret_rows["Return_Charge"].sum())

        succ_rows = sub[sub["Status_Bucket"].isin(["Delivered (Success)", "In-Transit / Active"])]
        del_rows = sub[sub["Status_Bucket"] == "Delivered (Success)"]

        b14_count = len(succ_rows)
        del_only_count = len(del_rows)

        b15_actual_pay = round(abs(succ_rows.loc[succ_rows["Actual_Settlement"] != 0, "Actual_Settlement"].sum()))
        zero_act_rows = succ_rows[succ_rows["Actual_Settlement"] == 0]
        c15_exp_pay = round(abs(zero_act_rows["Expected_Settlement"].sum()))

        b16_cogs = round(abs(succ_rows["Effective_COGS"].sum()))
        zero_cogs_cnt = int((succ_rows["Effective_COGS"] == 0).sum())
        del_only_cogs = round(del_rows["Effective_COGS"].sum())

        ws["A1"] = tab_title
        ws["A1"].font = FONT_SHEET_TITLE
        ws["B1"] = "RECO SUMMARY"
        ws["B1"].font = Font(name="Calibri", size=10, bold=True, color="1B365D")
        ws["B1"].fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
        ws["B1"].border = BORDER_BOX

        ws["E1"] = "Other Charges / DN"
        ws["E1"].font = FONT_LABEL_BOLD
        ws["F1"] = "Amount (₹)"
        ws["F1"].font = FONT_LABEL_BOLD
        ws["F1"].alignment = Alignment(horizontal="right")

        ws["H1"] = "Other CN / SPF"
        ws["H1"].font = FONT_LABEL_BOLD
        ws["I1"] = "Amount (₹)"
        ws["I1"].font = FONT_LABEL_BOLD
        ws["I1"].alignment = Alignment(horizontal="right")

        ws["E2"] = "VFH / VFS Charges (Manual Entry)"
        ws["F2"] = 0
        ws["E3"] = "MFB Marketing Charges (Manual Entry)"
        ws["F3"] = 0
        ws["E4"] = "Ad Spend (Auto from PLA/PCA or Manual)"
        ws["F4"] = mp_ad_spend
        ws["E5"] = f"SPF Claim Product Cost ({pf_cnt} orders - Auto DN)"
        ws["F5"] = spf_cogs
        ws["E6"] = f"GST on Actual Product Cost ({gst_rate}% - Auto DN)"
        ws["F6"] = f"=ROUND((B16+F5)*{gst_rate/100}, 0)"

        ws["H2"] = f"Protection Fund / SPF Claim ({pf_cnt} orders)"
        ws["I2"] = pf_sum
        ws["H3"] = "Other Credit Notes (Manual Entry)"
        ws["I3"] = 0

        for r_idx in range(2, 7):
            ws.cell(row=r_idx, column=5).font = FONT_LABEL_BOLD if r_idx in [5, 6] else FONT_NOTE_HINT
            ws.cell(row=r_idx, column=6).number_format = "#,##0"
            ws.cell(row=r_idx, column=6).border = BORDER_CELL
            if r_idx <= 3:
                ws.cell(row=r_idx, column=8).font = FONT_NOTE_HINT
                ws.cell(row=r_idx, column=9).number_format = "#,##0"
                ws.cell(row=r_idx, column=9).border = BORDER_CELL

        rows_spec = [
            (2, "Total Order", tot_order, None, None, "#,##0", None),
            (3, "Cancelled", cancelled, None, None, "#,##0", None),
            (4, "RTO", rto, None, None, "#,##0", None),
            (5, "SPF Claim Amount (Info - Added in CN I2)", pf_sum, None, None, "#,##0",
             f"{pf_cnt} order(s) me SPF Claim mila hai (CN I2 me add hai, aur inka Product Cost DN F5 me deduct hua hai)."),
            (6, "Loss Initiated", loss_cnt, None, None, "#,##0", None),
            (8, "C. Return", c_return, None, None, "#,##0", None),
            (9, "RTO Charge", rto_charge, None, None, "#,##0", None),
            (10, "C. Return Charge", neg_settle_sum, exp_pos_cir_sum, None, "#,##0", None),
            (11, "Per order return charge", "=IFERROR(ROUND((B10+C10)/B8, 2), 0)", None, None, "#,##0.00", None),
            (12, "Return %", "=IFERROR((B4+B8)/(B2-B3), 0)", None, None, "0%", None),
            (14, "Success order", "=B2-B3-B4-B6-B8", del_only_count, None, "#,##0", None),
            (15, "Success order payout", b15_actual_pay, c15_exp_pay, None, "#,##0", None),
            (16, "Success Order product cost", b16_cogs, del_only_cogs, None, "#,##0",
             f"B16 = ₹{b16_cogs:,} COGS ({zero_cogs_cnt} orders me Cost 0 hai)."),
            (17, "Per order return charge on success order", "=IFERROR(ROUND((B10+C10)/B14, 0), 0)", None, None, "#,##0", None),
            (19, "Gross Profit", "=ROUND(B15+C15-B16, 0)", None, None, "#,##0", None),
            (20, "Less Return Charge", "=ROUND(ABS(B10+C10), 0)", None, FILL_PEACH, "#,##0", None),
            (21, "Less Other Charges / DN (Incl. Ads, SPF Cost, GST)", "=ROUND(SUM(F2:F21), 0)", None, FILL_PEACH, "#,##0", None),
            (23, "Add other CN (Incl. SPF Claim)", "=ROUND(SUM(I2:I21), 0)", None, FILL_MINT, "#,##0", None),
            (25, "Net Profit", "=ROUND(B19-B20-B21+B23, 0)", None, None, "#,##0", None),
            (27, "Profit per success Order", "=IFERROR(ROUND(B25/B14, 2), 0)", None, None, "#,##0.00", None),
        ]

        for r_num, lbl, val_b, val_c, fill_b, num_fmt, note_txt in rows_spec:
            c_a = ws.cell(row=r_num, column=1, value=lbl)
            c_b = ws.cell(row=r_num, column=2, value=val_b)
            is_key_row = r_num in [19, 25, 27]
            c_a.font = FONT_LABEL_BOLD if is_key_row else FONT_LABEL
            c_b.font = FONT_VAL_BOLD if is_key_row else FONT_VAL
            c_b.number_format = num_fmt
            c_b.alignment = Alignment(horizontal="right", vertical="center")
            c_a.border = BORDER_CELL
            c_b.border = BORDER_CELL
            if fill_b:
                c_b.fill = fill_b
            elif r_num == 25:
                c_b.fill = FILL_MINT
            if val_c is not None:
                c_c = ws.cell(row=r_num, column=3, value=val_c)
                c_c.font = FONT_VAL
                c_c.number_format = "#,##0"
                c_c.alignment = Alignment(horizontal="right", vertical="center")
                c_c.border = BORDER_CELL
            if note_txt:
                c_b.comment = Comment(note_txt, "Payment Reco")

        auto_fit_columns(ws, skip_cols={"D", "G"}, max_width=45, min_width=12, header_row=1)
        ws.column_dimensions["D"].width = 2.5
        ws.column_dimensions["G"].width = 2.5

    # 2. AD PERFORMANCE & PRODUCT ACTION REPORT TAB
    ws_ad = wb.create_sheet(title="Ad Performance & Actions")
    ws_ad.views.sheetView[0].showGridLines = True
    ws_ad["A1"] = "PRODUCT-WISE AD SPEND, ORGANIC vs AD ORDERS & ACTION REPORT"
    ws_ad["A1"].font = FONT_SHEET_TITLE
    ws_ad["A2"] = "Kaunsa product ads ke sath winner hai, kisko ads se nikalna hai, aur kis organic winner par ads start karna hai"
    ws_ad["A2"].font = FONT_NOTE_HINT

    ad_headers = [
        "Ad Action Recommendation", "Marketplace", "Parent Style", "SKU Code", "Product Name",
        "Total Orders", "Ad Orders", "Normal (Organic) Orders", "Returns",
        "Ad Spend (₹)", "Ad Revenue (₹)", "ROAS", "Impressions", "Clicks",
        "Net Profit Before Ads (₹)", "Net Profit After Ads (₹)"
    ]
    ws_ad.row_dimensions[4].height = 28
    for c, h in enumerate(ad_headers, start=1):
        cell = ws_ad.cell(row=4, column=c, value=h)
        cell.fill = FILL_NAVY
        cell.font = FONT_TBL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL

    cols_ad = [
        "Ad_Action", "Marketplace", "Parent_Style", "SKU_Code", "Product_Name",
        "Total_Orders", "Ad_Orders", "Organic_Orders", "Returns",
        "Ad_Spend", "Ad_Revenue", "ROAS", "Impressions", "Clicks",
        "Net_Profit_Before_Ads", "Net_Profit_After_Ads"
    ]
    for r_i, row in enumerate(ad_perf_df[cols_ad].itertuples(index=False), start=5):
        for c_i, val in enumerate(row, start=1):
            cell = ws_ad.cell(row=r_i, column=c_i, value=val)
            cell.font = FONT_VAL
            cell.border = BORDER_CELL
            if c_i in [6, 7, 8, 9, 13, 14]:
                cell.number_format = "#,##0"
            elif c_i == 12:
                cell.number_format = "0.00"
            elif c_i in [10, 11, 15, 16]:
                cell.number_format = "₹#,##0"
            if c_i == 1:
                s = str(val)
                if "🔴" in s:
                    cell.fill = FILL_RED_SOFT
                    cell.font = FONT_RED
                elif "🟢" in s:
                    cell.fill = FILL_MINT
                    cell.font = FONT_GREEN
                elif "🚀" in s:
                    cell.fill = FILL_BLUE_SOFT
                    cell.font = FONT_LABEL_BOLD
                elif "🟡" in s:
                    cell.fill = FILL_PEACH
                    cell.font = FONT_AMBER

    auto_fit_columns(ws_ad, max_width=44, min_width=11, header_row=4)
    ws_ad.freeze_panes = "A5"
    if len(ad_perf_df) > 0:
        ws_ad.auto_filter.ref = f"A4:P{4 + len(ad_perf_df)}"

    # 3. ALL CHANNELS SUMMARY TAB
    ws_exec = wb.create_sheet(title="All Channels Summary")
    ws_exec.views.sheetView[0].showGridLines = True
    ws_exec["A1"] = f"CONSOLIDATED MARKETPLACE PAYMENT & AD RECO ({month_tag.upper()})"
    ws_exec["A1"].font = FONT_SHEET_TITLE

    exec_headers = [
        "Marketplace", "Total Orders", "Delivered", "Cancelled", "RTO", "C. Return", "Return %",
        "Delivered Payout (₹)", "Delivered Cost (₹)", "SPF Claim CN (₹)", "SPF Product Cost DN (₹)",
        f"GST on Cost ({gst_rate}%) DN (₹)", "Ad Spend DN (₹)", "Return Charges (₹)", "True Net Profit (₹)"
    ]
    ws_exec.row_dimensions[4].height = 28
    for c, h in enumerate(exec_headers, start=1):
        cell = ws_exec.cell(row=4, column=c, value=h)
        cell.fill = FILL_NAVY
        cell.font = FONT_TBL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL

    for r_i, mp in enumerate(ordered_mps, start=5):
        sub = df[df["Marketplace"] == mp]
        del_s = sub[sub["Status_Bucket"] == "Delivered (Success)"]
        can_cnt = int((sub["Status_Bucket"] == "Cancelled").sum())
        rto_cnt = int((sub["Status_Bucket"] == "RTO").sum())
        ret_cnt = int((sub["Status_Bucket"] == "Customer Return").sum())
        del_pay = round(np.where(del_s["Actual_Settlement"] != 0, del_s["Actual_Settlement"], del_s["Expected_Settlement"]).sum())
        del_cost = round(del_s["Effective_COGS"].sum())
        pf_s = sub[sub["Protection_Fund"] != 0]
        spf_cn = round(abs(pf_s["Protection_Fund"].sum()))
        spf_dn = round(abs(pf_s["Effective_COGS"].sum()))
        gst_dn = round((del_cost + spf_dn) * (gst_rate / 100.0))
        ad_dn = round(ads_df.loc[ads_df["Marketplace"] == mp, "Ad_Spend"].sum()) if (ads_df is not None and not ads_df.empty) else 0
        ret_chg = round(sub["Return_Charge"].sum())

        vals = [
            mp, len(sub), len(del_s), can_cnt, rto_cnt, ret_cnt,
            f"=IFERROR((E{r_i}+F{r_i})/(B{r_i}-D{r_i}), 0)",
            del_pay, del_cost, spf_cn, spf_dn, gst_dn, ad_dn, ret_chg,
            f"=H{r_i}-I{r_i}+J{r_i}-K{r_i}-L{r_i}-M{r_i}-N{r_i}"
        ]
        for c_i, v in enumerate(vals, start=1):
            cell = ws_exec.cell(row=r_i, column=c_i, value=v)
            cell.font = FONT_LABEL_BOLD if c_i in [1, 15] else FONT_VAL
            cell.border = BORDER_CELL
            if c_i in [2, 3, 4, 5, 6]:
                cell.number_format = "#,##0"
            elif c_i == 7:
                cell.number_format = "0.0%"
            elif c_i >= 8:
                cell.number_format = "₹#,##0"

    auto_fit_columns(ws_exec, max_width=28, min_width=13, header_row=4)

    wb.remove(default_ws)
    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue(), ordered_mps

# ================= MAIN APP FLOW =================
if uploaded_files:
    legacy_norms = []
    direct_orders = []
    direct_payments = []
    ads_tables = []
    detected_log = []

    for f_obj in uploaded_files:
        for tbl_name, raw_tbl in read_raw_tables(f_obj):
            ftype = classify_table(raw_tbl, tbl_name)
            detected_log.append(f"{tbl_name} → **{ftype}** ({len(raw_tbl):,} rows)")
            if ftype in ["NFR_RECO", "SNAPDEAL_RECO", "ORDER_INFO"]:
                legacy_norms.append(detect_and_normalize_legacy(raw_tbl, ftype))
            elif ftype == "DIRECT_ORDER":
                direct_orders.append(raw_tbl)
            elif ftype == "DIRECT_PAYMENT":
                direct_payments.append(raw_tbl)
            elif ftype == "DIRECT_ADS":
                ads_tables.append(parse_ads_table(raw_tbl, tbl_name, default_mp_name))

    st.caption("Detected Files: " + " | ".join(detected_log))

    all_norms = list(legacy_norms)
    if direct_orders or direct_payments:
        all_norms.append(normalize_direct_marketplace(direct_orders, direct_payments, default_mp_name))

    if not all_norms:
        st.warning("⚠️ Koi bhi Order ya Payment table detect nahi hui. File headers check karein.")
        st.stop()

    df = pd.concat(all_norms, ignore_index=True)
    ads_df = pd.concat(ads_tables, ignore_index=True) if ads_tables else pd.DataFrame()

    # --- MISSING PRODUCT COST WORKFLOW ---
    zero_cost_ratio = (df["Effective_COGS"] == 0).mean() if len(df) > 0 else 0
    if zero_cost_ratio > 0.50:
        st.warning("⚠️ Uploaded files me Product Cost (COGS) missing hai! Accurate Profit & GST calculation ke liye SKU Cost upload karein ya Skip karein.")
        c1, c2, c3 = st.columns([1.2, 1.5, 1])
        with c1:
            tmpl_bytes = build_cost_template(df)
            st.download_button(
                label="⬇️ 1. Download SKU Cost Template",
                data=tmpl_bytes,
                file_name="SKU_Cost_Template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        with c2:
            cost_upload = st.file_uploader("2. Upload Filled Cost File (XLSX/CSV)", type=["xlsx", "xls", "csv"], key="cost_up")
        with c3:
            skip_cost = st.checkbox("Skip Cost & Continue (COGS = 0)", value=False)

        if cost_upload is not None:
            df = apply_cost_file(df, cost_upload)
            st.success("✅ Product Cost successfully apply ho gayi!")
        elif not skip_cost:
            st.info("👆 Aage badhne ke liye ya to filled Cost file upload karein ya 'Skip Cost & Continue' tick karein.")
            st.stop()

    # --- BUILD REPORTS ---
    ad_perf_df = build_ad_performance_df(df, ads_df)
    month_tag = detect_month_tag(df)
    excel_bytes, ordered_mps = build_master_workbook(df, ads_df, ad_perf_df, month_tag, gst_rate)

    st.success(f"✅ Master Workbook Ready! ({len(ordered_mps)} Channel RECO Tabs + Ad Performance Report + Consolidated Summary)")
    st.download_button(
        label=f"⬇️ Download Master Reco Excel (Marketplace_Payment_Ad_Reco_{month_tag}.xlsx)",
        data=excel_bytes,
        file_name=f"Marketplace_Payment_Ad_Reco_{month_tag}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )

    st.subheader("1. Product-Wise Ad Performance & Action Report")
    st.dataframe(
        ad_perf_df[[
            "Ad_Action", "Marketplace", "SKU_Code", "Total_Orders", "Ad_Orders",
            "Organic_Orders", "Ad_Spend", "Ad_Revenue", "ROAS", "Net_Profit_After_Ads"
        ]],
        use_container_width=True
    )
