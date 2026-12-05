import numpy as np
import pandas as pd
from reco_engine.common import CHANNEL_DISPLAY_MAP, clean_sku_val, get_parent_style, norm_col_key


def normalize_uniware_nfr(raw_df):
    """Normalize Uniware (Unicommerce) Forward Return Payment Reconciliation CSV."""
    cols_lower = {norm_col_key(c): c for c in raw_df.columns}
    df = raw_df.copy()

    ch_col = cols_lower["channel code"]
    df["Marketplace"] = df[ch_col].astype(str).str.strip().str.upper().map(lambda x: CHANNEL_DISPLAY_MAP.get(x, x))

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
    norm["Source_Format"] = "UNIWARE_NFR"
    norm["Marketplace"] = df["Marketplace"]
    norm["Order_ID"] = df[cols_lower.get("channel order code", cols_lower.get("order code"))].astype(str)
    norm["Sub_Order_ID"] = df[cols_lower.get("channel item code", cols_lower.get("order code"))].astype(str)
    norm["Invoice_No"] = df[cols_lower["sale invoice display code"]].fillna("").astype(str) if "sale invoice display code" in cols_lower else ""
    norm["Order_Date"] = df[cols_lower["channel created time"]] if "channel created time" in cols_lower else ""
    norm["Delivery_Date"] = df[cols_lower["channel delivered time"]] if "channel delivered time" in cols_lower else ""
    norm["Return_Date"] = df[cols_lower["return initiated date"]] if "return initiated date" in cols_lower else ""
    norm["SKU_Code"] = df[cols_lower["sku code"]].apply(clean_sku_val) if "sku code" in cols_lower else "UNKNOWN_SKU"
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
        is_cancelled,
        "Cancelled",
        np.where(is_rto, "RTO", np.where(is_cir, "Customer Return", np.where(is_in_transit, "In-Transit / Active", "Delivered (Success)"))),
    )
    norm["Raw_Status"] = order_st + " (" + ret_type + ")"
    norm["Return_Charge"] = np.where(
        act_settle < 0,
        -act_settle,
        np.where(is_cir & (act_settle > 0), np.abs(exp_settle), 0.0),
    )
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

    norm["Is_Unpaid_Delivered"] = (norm["Status_Bucket"] == "Delivered (Success)") & (
        (act_settle == 0) | (fwd_reco.isin(["PAYMENT_DISPUTED", "PAYMENT_OVERDUE", "AWAITING_PAYMENT"]))
    )
    norm["Pending_Payout_Amt"] = np.where(act_settle == 0, exp_settle, np.maximum(exp_settle - act_settle, 0.0))
    norm["Delivered_Profit"] = np.where(
        norm["Status_Bucket"] == "Delivered (Success)",
        np.where(act_settle != 0, act_settle, exp_settle) - cost_price,
        0.0,
    )
    return norm


def normalize_snapdeal(raw_df):
    """Normalize Snapdeal Settlement Report (XLSX / CSV)."""
    cols_lower = {norm_col_key(c): c for c in raw_df.columns}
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
    norm["SKU_Code"] = df[sku_col].apply(clean_sku_val) if sku_col else "UNKNOWN_SKU"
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

    norm["Status_Bucket"] = np.where(
        is_cancelled,
        "Cancelled",
        np.where(is_rto, "RTO", np.where(is_cir, "Customer Return", np.where(is_loss, "Loss Initiated", "Delivered (Success)"))),
    )
    norm["Raw_Status"] = order_st
    norm["Return_Charge"] = np.where(
        act_val < 0,
        -act_val,
        np.where(is_cir & (act_val > 0), np.abs(exp_val), np.abs(rpr_chg)),
    )
    norm["RTO_Charge"] = np.where(is_rto, np.abs(act_val) + np.abs(rto_chg), 0.0)
    norm["Good_Return_Qty"] = np.where(is_cir | is_rto, 1.0, 0.0)
    norm["Bad_Return_Qty"] = np.where(is_loss, 1.0, 0.0)
    norm["Bad_Return_Loss"] = np.where(is_loss, cost_val, 0.0)
    norm["Return_Reason"] = np.where(
        is_loss,
        "Courier Loss Initiated (Claimable)",
        np.where(is_cir, "Customer Return (RPR)", "Courier Return (RTO)"),
    )
    norm["Tracking_ID"] = norm["Order_ID"]
    norm["Is_Unpaid_Delivered"] = (norm["Status_Bucket"] == "Delivered (Success)") & (act_val == 0)
    norm["Pending_Payout_Amt"] = np.where(act_val == 0, exp_val, 0.0)
    norm["Delivered_Profit"] = np.where(
        norm["Status_Bucket"] == "Delivered (Success)",
        np.where(act_val != 0, act_val, exp_val) - cost_val,
        0.0,
    )
    return norm
