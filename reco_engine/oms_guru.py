import numpy as np
import pandas as pd
from reco_engine.common import clean_order_info_mp, clean_sku_val, get_parent_style


def normalize_oms_guru(raw_df):
    """Normalize OMS Guru Order Info CSV/ZIP export."""
    df = raw_df.copy()
    num_cols = [
        "Total",
        "Expected Payment",
        "Cost of Goods",
        "Calc Last Purchase Price",
        "Qty",
        "Expected Profit",
        "Return Good Qty",
        "Return Bad Qty",
        "Reverse Shipping Fee",
        "Settlement Amount",
    ]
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
    norm["Source_Format"] = "OMS_GURU"
    norm["Marketplace"] = df["Channel Name"].apply(clean_order_info_mp) if "Channel Name" in df.columns else "Marketplace"
    norm["Order_ID"] = df["Channel Order Id"].astype(str) if "Channel Order Id" in df.columns else ""
    norm["Sub_Order_ID"] = df["Channel Sub Order Id"].astype(str) if "Channel Sub Order Id" in df.columns else ""
    norm["Invoice_No"] = df["Invoice Number"].fillna("").astype(str) if "Invoice Number" in df.columns else ""
    norm["Order_Date"] = df["Order Date"] if "Order Date" in df.columns else ""
    norm["Delivery_Date"] = df["Delivery Date"] if "Delivery Date" in df.columns else ""
    norm["Return_Date"] = df["Return Date"] if "Return Date" in df.columns else ""
    norm["SKU_Code"] = df["Product Sku Code"].apply(clean_sku_val) if "Product Sku Code" in df.columns else "UNKNOWN_SKU"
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

    norm["Status_Bucket"] = np.where(
        is_cancelled,
        "Cancelled",
        np.where(
            is_rto,
            "RTO",
            np.where(is_cir, "Customer Return", np.where(is_in_transit, "In-Transit / Active", "Delivered (Success)")),
        ),
    )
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
