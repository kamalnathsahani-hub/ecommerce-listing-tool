import numpy as np
import pandas as pd
from reco_engine.common import get_return_action_plan


def build_channel_summary(df, gst_rate=0.0):
    rows = []
    ordered_mps = sorted(df["Marketplace"].unique())
    for mp in ordered_mps:
        grp = df[df["Marketplace"] == mp]
        d = grp[grp["Status_Bucket"] == "Delivered (Success)"]
        a = grp[grp["Status_Bucket"] == "In-Transit / Active"]
        c = grp[grp["Status_Bucket"] == "Cancelled"]
        rto = grp[grp["Status_Bucket"] == "RTO"]
        ret = grp[grp["Status_Bucket"] == "Customer Return"]

        denom = len(grp) - len(c)
        del_pay = np.where(d["Actual_Settlement"] != 0, d["Actual_Settlement"], d["Expected_Settlement"]).sum()
        pf_val = grp["Protection_Fund"].sum()
        cogs_val = d["Effective_COGS"].sum()
        gst_val = cogs_val * (gst_rate / 100.0)
        ret_chg = grp["Return_Charge"].sum()
        rto_chg = grp["RTO_Charge"].sum() if "RTO_Charge" in grp.columns else 0.0
        bad_loss = grp["Bad_Return_Loss"].sum()
        net_prof = (del_pay + pf_val) - cogs_val - gst_val - ret_chg - rto_chg - bad_loss

        rows.append(
            {
                "Marketplace": mp,
                "Total Orders": len(grp),
                "Delivered": len(d),
                "In-Transit": len(a),
                "Cancelled": len(c),
                "RTO": len(rto),
                "C. Return": len(ret),
                "Return %": round(((len(rto) + len(ret)) / denom * 100) if denom > 0 else 0.0, 1),
                "Delivered Payout (₹)": round(del_pay, 2),
                "Protection Fund (₹)": round(pf_val, 2),
                "Product Cost (₹)": round(cogs_val, 2),
                "Purchase GST (₹)": round(gst_val, 2),
                "Return Charges (₹)": round(ret_chg + rto_chg, 2),
                "Bad/Lost Loss (₹)": round(bad_loss, 2),
                "True Net Profit (₹)": round(net_prof, 2),
                "Margin %": round((net_prof / del_pay * 100) if del_pay > 0 else 0.0, 1),
                "Unpaid / Disputed": int(d["Is_Unpaid_Delivered"].sum()),
            }
        )
    return pd.DataFrame(rows)


def build_month_comparison(df, ads_df=None, gst_rate=0.0):
    """Build month-wise table + side-by-side MoM comparison across ALL sources."""
    if "Order_Month_Key" not in df.columns or "Order_Month_Label" not in df.columns:
        return pd.DataFrame(), pd.DataFrame()

    month_pairs = (
        df[["Order_Month_Key", "Order_Month_Label"]]
        .drop_duplicates()
        .sort_values("Order_Month_Key")
    )

    ads_by_month = {}
    total_ads_untagged = 0.0
    if ads_df is not None and not ads_df.empty:
        if "Order_Month_Key" in ads_df.columns:
            for mk, g in ads_df.groupby("Order_Month_Key"):
                if mk == "9999-99":
                    total_ads_untagged += g["Ad_Spend"].sum()
                else:
                    ads_by_month[mk] = g["Ad_Spend"].sum()
        else:
            total_ads_untagged = ads_df["Ad_Spend"].sum()

    monthly_rows = []
    valid_months_count = max(1, len(month_pairs[month_pairs["Order_Month_Key"] != "9999-99"]))
    untagged_per_month = total_ads_untagged / valid_months_count if total_ads_untagged > 0 else 0.0

    for _, mp_row in month_pairs.iterrows():
        mk = mp_row["Order_Month_Key"]
        ml = mp_row["Order_Month_Label"]
        grp = df[df["Order_Month_Key"] == mk]
        d = grp[grp["Status_Bucket"] == "Delivered (Success)"]
        c = grp[grp["Status_Bucket"] == "Cancelled"]
        rto = grp[grp["Status_Bucket"] == "RTO"]
        ret = grp[grp["Status_Bucket"] == "Customer Return"]

        denom = len(grp) - len(c)
        gross_sale = grp["Gross_Sale"].sum()
        del_pay = np.where(d["Actual_Settlement"] != 0, d["Actual_Settlement"], d["Expected_Settlement"]).sum()
        pf_val = grp["Protection_Fund"].sum()
        cogs_val = d["Effective_COGS"].sum()
        gst_val = cogs_val * (gst_rate / 100.0)
        ret_chg = grp["Return_Charge"].sum() + (grp["RTO_Charge"].sum() if "RTO_Charge" in grp.columns else 0.0)
        bad_loss = grp["Bad_Return_Loss"].sum()
        ad_spend = ads_by_month.get(mk, untagged_per_month if mk != "9999-99" else 0.0)
        net_prof = (del_pay + pf_val) - cogs_val - gst_val - ret_chg - bad_loss - ad_spend

        monthly_rows.append(
            {
                "Month_Key": mk,
                "Month": ml,
                "Total Orders": int(len(grp)),
                "Delivered": int(len(d)),
                "Cancelled": int(len(c)),
                "RTO": int(len(rto)),
                "Customer Return": int(len(ret)),
                "Return %": round(((len(rto) + len(ret)) / denom * 100) if denom > 0 else 0.0, 1),
                "Gross Sale (₹)": round(gross_sale, 2),
                "Delivered Payout (₹)": round(del_pay, 2),
                "Protection Fund (₹)": round(pf_val, 2),
                "Product Cost (₹)": round(cogs_val, 2),
                "Purchase GST (₹)": round(gst_val, 2),
                "Return Charges (₹)": round(ret_chg, 2),
                "Bad/Lost Loss (₹)": round(bad_loss, 2),
                "Ad Spend (₹)": round(ad_spend, 2),
                "Net Profit (₹)": round(net_prof, 2),
                "Margin %": round((net_prof / del_pay * 100) if del_pay > 0 else 0.0, 1),
                "Unpaid Orders": int(d["Is_Unpaid_Delivered"].sum()),
            }
        )

    monthly_df = pd.DataFrame(monthly_rows)
    if monthly_df.empty:
        return monthly_df, pd.DataFrame()

    # Build Side-by-Side Pivot: Metrics as rows, Months as columns
    metric_cols = [
        "Total Orders",
        "Delivered",
        "Cancelled",
        "RTO",
        "Customer Return",
        "Return %",
        "Gross Sale (₹)",
        "Delivered Payout (₹)",
        "Protection Fund (₹)",
        "Product Cost (₹)",
        "Purchase GST (₹)",
        "Return Charges (₹)",
        "Bad/Lost Loss (₹)",
        "Ad Spend (₹)",
        "Net Profit (₹)",
        "Margin %",
        "Unpaid Orders",
    ]
    side = pd.DataFrame({"Metric": metric_cols})
    for _, r in monthly_df.iterrows():
        side[r["Month"]] = [r[m] for m in metric_cols]

    month_labels = list(monthly_df["Month"])
    if len(month_labels) > 1:
        sum_metrics = set(metric_cols) - {"Return %", "Margin %"}
        totals = []
        for m in metric_cols:
            if m in sum_metrics:
                totals.append(round(monthly_df[m].sum(), 2))
            elif m == "Return %":
                tot_den = monthly_df["Total Orders"].sum() - monthly_df["Cancelled"].sum()
                tot_ret = monthly_df["RTO"].sum() + monthly_df["Customer Return"].sum()
                totals.append(round((tot_ret / tot_den * 100) if tot_den > 0 else 0.0, 1))
            else:
                tot_pay = monthly_df["Delivered Payout (₹)"].sum()
                tot_np = monthly_df["Net Profit (₹)"].sum()
                totals.append(round((tot_np / tot_pay * 100) if tot_pay > 0 else 0.0, 1))
        side["Total / Overall"] = totals

        last_m, prev_m = month_labels[-1], month_labels[-2]
        side[f"Change ({last_m} vs {prev_m})"] = [
            round(float(side.loc[i, last_m]) - float(side.loc[i, prev_m]), 2) for i in range(len(metric_cols))
        ]

    return monthly_df, side


def build_ad_performance_df(df, ads_df):
    ord_sku = df.groupby(["Marketplace", "Parent_Style", "SKU_Code", "Product_Name"], as_index=False).agg(
        Total_Orders=("Order_ID", "count"),
        Delivered_Orders=("Status_Bucket", lambda x: (x == "Delivered (Success)").sum()),
        Returns=("Status_Bucket", lambda x: (x == "Customer Return").sum()),
        Delivered_Profit=("Delivered_Profit", "sum"),
        Return_Charges=("Return_Charge", "sum"),
    )
    if ads_df is not None and not ads_df.empty:
        ad_sku = ads_df.groupby(["Marketplace", "SKU_Code"], as_index=False).agg(
            Ad_Spend=("Ad_Spend", "sum"),
            Ad_Orders=("Ad_Orders", "sum"),
            Ad_Revenue=("Ad_Revenue", "sum"),
            Impressions=("Impressions", "sum"),
            Clicks=("Clicks", "sum"),
        )
        merged = ord_sku.merge(ad_sku, on=["Marketplace", "SKU_Code"], how="outer")
    else:
        merged = ord_sku.copy()
        for col in ["Ad_Spend", "Ad_Orders", "Ad_Revenue", "Impressions", "Clicks"]:
            merged[col] = 0.0

    for col in ["Total_Orders", "Delivered_Orders", "Returns", "Delivered_Profit", "Return_Charges", "Ad_Spend", "Ad_Orders", "Ad_Revenue", "Impressions", "Clicks"]:
        merged[col] = merged[col].fillna(0.0)

    merged["Parent_Style"] = merged["Parent_Style"].fillna(merged["SKU_Code"].apply(lambda x: str(x)))
    merged["Product_Name"] = merged["Product_Name"].fillna(merged["SKU_Code"])
    merged["Organic_Orders"] = np.maximum(merged["Total_Orders"] - merged["Ad_Orders"], 0.0)
    merged["ROAS"] = np.where(merged["Ad_Spend"] > 0, merged["Ad_Revenue"] / merged["Ad_Spend"], 0.0).round(2)
    merged["Net_Profit_Before_Ads"] = (merged["Delivered_Profit"] - merged["Return_Charges"]).round(2)
    merged["Net_Profit_After_Ads"] = (merged["Net_Profit_Before_Ads"] - merged["Ad_Spend"]).round(2)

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


def build_sku_action_plan(df, ads_df=None, gst_rate=0.0):
    """Combined SKU-level P&L + Pricing + Return Root-Cause + Ad Action Plan."""
    sku_grp = df.groupby(["Marketplace", "Parent_Style", "SKU_Code", "Product_Name"], as_index=False).agg(
        Total_Orders=("Order_ID", "count"),
        Delivered=("Status_Bucket", lambda x: (x == "Delivered (Success)").sum()),
        Returns=("Status_Bucket", lambda x: (x == "Customer Return").sum()),
        RTO=("Status_Bucket", lambda x: (x == "RTO").sum()),
        Cancelled=("Status_Bucket", lambda x: (x == "Cancelled").sum()),
        Unit_COGS=("Unit_COGS", "max"),
        Avg_Price=("Gross_Sale", "mean"),
        Del_Payout=("Actual_Settlement", lambda x: x[df.loc[x.index, "Status_Bucket"] == "Delivered (Success)"].sum()),
        Del_Exp_Payout=("Expected_Settlement", lambda x: x[df.loc[x.index, "Status_Bucket"] == "Delivered (Success)"].sum()),
        Del_Profit=("Delivered_Profit", "sum"),
        Ret_Charges=("Return_Charge", "sum"),
        Bad_Loss=("Bad_Return_Loss", "sum"),
        Top_Reason=("Return_Reason", lambda x: x.value_counts().index[0] if len(x) else "Not Specified"),
    )

    if ads_df is not None and not ads_df.empty:
        ad_sku = ads_df.groupby(["Marketplace", "SKU_Code"], as_index=False).agg(
            Ad_Spend=("Ad_Spend", "sum"),
            Ad_Orders=("Ad_Orders", "sum"),
            Ad_Revenue=("Ad_Revenue", "sum"),
        )
        sku_grp = sku_grp.merge(ad_sku, on=["Marketplace", "SKU_Code"], how="left")
    else:
        sku_grp["Ad_Spend"] = 0.0
        sku_grp["Ad_Orders"] = 0.0
        sku_grp["Ad_Revenue"] = 0.0

    for col in ["Ad_Spend", "Ad_Orders", "Ad_Revenue"]:
        sku_grp[col] = sku_grp[col].fillna(0.0)

    denom = np.maximum(sku_grp["Delivered"] + sku_grp["Returns"] + sku_grp["RTO"], 1)
    sku_grp["Return_Rate_Pct"] = ((sku_grp["Returns"] + sku_grp["RTO"]) / denom * 100).round(1)
    sku_grp["ROAS"] = np.where(sku_grp["Ad_Spend"] > 0, sku_grp["Ad_Revenue"] / sku_grp["Ad_Spend"], 0.0).round(2)
    sku_grp["Net_Profit"] = (sku_grp["Del_Profit"] - sku_grp["Ret_Charges"] - sku_grp["Bad_Loss"] - sku_grp["Ad_Spend"]).round(2)

    eff_rev = np.where(sku_grp["Del_Payout"] != 0, sku_grp["Del_Payout"], sku_grp["Del_Exp_Payout"])
    sku_grp["Margin_Pct"] = np.where(eff_rev > 0, (sku_grp["Net_Profit"] / eff_rev) * 100, 0.0).round(1)

    def _classify(row):
        np_val = row["Net_Profit"]
        rr = row["Return_Rate_Pct"]
        avg_p = row["Avg_Price"]
        cogs = row["Unit_COGS"]
        ad_sp = row["Ad_Spend"]
        roas = row["ROAS"]
        del_cnt = row["Delivered"]

        if np_val < 0:
            sugg = max(avg_p + 70, cogs * 1.65)
            sugg = round(sugg, -1) - 1 if sugg > 50 else round(avg_p + 50, 0)
            msg = f"Price ₹{sugg:.0f} karein (Loss cover karne ke liye)"
            if ad_sp > 0 and roas < 2.0:
                msg += " + Ads turant pause karein"
            if rr >= 35:
                msg += f" | {get_return_action_plan(row['Top_Reason'], rr)}"
            return "🔴 LOSS — Price Badhao / Stop", sugg, msg
        elif rr >= 40:
            sugg = round(avg_p + 40, -1) - 1 if avg_p > 50 else round(avg_p + 30, 0)
            return "🟠 HIGH RETURN — Audit Listing", sugg, get_return_action_plan(row["Top_Reason"], rr)
        elif ad_sp > 0 and roas < 2.0:
            return "🟡 OPTIMIZE ADS — Low ROAS", round(avg_p, 0), "Ad bids kam karein / negative keywords add karein & main image improve karein"
        elif del_cnt >= 5 and np_val > 0 and ad_sp == 0:
            return "🚀 SCALE — Start Ads (Winner)", round(avg_p, 0), "Strong organic margin! Is SKU par PLA/Sponsored Ads start karein"
        elif ad_sp > 0 and roas >= 3.0 and np_val > 0:
            return "🟢 HERO WINNER — Scale Budget", round(avg_p, 0), "High ROAS & Profit! Daily ad budget 20-30% badhayein & stock ready rakhein"
        else:
            return "🟢 HEALTHY — Maintain", round(avg_p, 0), "Stable performance — inventory aur buy-box maintain rakhein"

    res = sku_grp.apply(_classify, axis=1)
    sku_grp["Priority_Action"] = [r[0] for r in res]
    sku_grp["Suggested_Price"] = [r[1] for r in res]
    sku_grp["Specific_Next_Step"] = [r[2] for r in res]

    rank_map = {"🔴": 1, "🟠": 2, "🟡": 3, "🚀": 4, "🟢": 5}
    sku_grp["Rank"] = sku_grp["Priority_Action"].apply(lambda x: rank_map.get(str(x)[:1], 9))
    return sku_grp.sort_values(["Rank", "Net_Profit", "Returns"], ascending=[True, True, False]).reset_index(drop=True)


def build_parent_style_summary(sku_act_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate SKU-level performance into Parent_Style (design-level) P&L."""
    if sku_act_df.empty:
        return pd.DataFrame()
    p = sku_act_df.groupby(["Marketplace", "Parent_Style"], as_index=False).agg(
        SKU_Variants=("SKU_Code", "count"),
        Total_Orders=("Total_Orders", "sum"),
        Delivered=("Delivered", "sum"),
        Returns=("Returns", "sum"),
        RTO=("RTO", "sum"),
        Avg_Price=("Avg_Price", "mean"),
        Del_Profit=("Del_Profit", "sum"),
        Ret_Charges=("Ret_Charges", "sum"),
        Bad_Loss=("Bad_Loss", "sum"),
        Ad_Spend=("Ad_Spend", "sum"),
        Net_Profit=("Net_Profit", "sum"),
    )
    denom = np.maximum(p["Delivered"] + p["Returns"] + p["RTO"], 1)
    p["Return_Rate_Pct"] = ((p["Returns"] + p["RTO"]) / denom * 100).round(1)
    p["Avg_Price"] = p["Avg_Price"].round(0)
    p["Net_Profit"] = p["Net_Profit"].round(2)
    p["Style_Verdict"] = np.where(
        p["Net_Profit"] < 0,
        "🔴 LOSS STYLE — Reprice / Pause",
        np.where(
            p["Return_Rate_Pct"] >= 40,
            "🟠 HIGH RETURN STYLE — Audit Fit/Quality",
            np.where(p["Delivered"] >= 10, "🟢 WINNER STYLE — Scale Stock & Ads", "🟢 HEALTHY"),
        ),
    )
    return p.sort_values("Net_Profit", ascending=False).reset_index(drop=True)


def build_reprice_export(sku_act_df: pd.DataFrame) -> tuple[bytes, int]:
    """Export Loss & High-Return SKUs in Pricing Calculator input format."""
    import io
    need = sku_act_df[sku_act_df["Priority_Action"].str.startswith(("🔴", "🟠"))].copy()
    if need.empty:
        return b"", 0
    export_df = pd.DataFrame({
        "ASIN": need["SKU_Code"],
        "SKU": need["SKU_Code"],
        "Product Cost": need["Unit_COGS"],
        "MRP": (need["Suggested_Price"] * 2).round(-1) - 1,
        "Current Avg Price": need["Avg_Price"].round(0),
        "Suggested New Price": need["Suggested_Price"],
        "Current Net Profit": need["Net_Profit"],
        "Return %": need["Return_Rate_Pct"],
        "Priority Action": need["Priority_Action"],
    })
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False, sheet_name="Reprice_SKUs")
    return buf.getvalue(), len(export_df)
