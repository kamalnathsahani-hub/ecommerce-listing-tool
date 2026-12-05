import io
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from reco_engine.analytics import build_channel_summary, build_month_comparison, build_parent_style_summary, build_sku_action_plan
from reco_engine.common import auto_fit_columns, get_return_action_plan


def build_master_workbook(df, ads_df, ad_perf_df, month_tag, gst_rate=0.0):
    wb = openpyxl.Workbook()
    default_ws = wb.active

    FONT_SHEET_TITLE = Font(name="Calibri", size=14, bold=True, color="1B365D")
    FONT_TBL_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    FONT_LABEL = Font(name="Calibri", size=10, color="1A202C")
    FONT_LABEL_BOLD = Font(name="Calibri", size=10, bold=True, color="1A202C")
    FONT_VAL = Font(name="Calibri", size=10, color="1A202C")
    FONT_VAL_BOLD = Font(name="Calibri", size=10, bold=True, color="1A202C")
    FONT_GREEN = Font(name="Calibri", size=10, bold=True, color="155724")
    FONT_RED = Font(name="Calibri", size=10, bold=True, color="9B1C1C")
    FONT_AMBER = Font(name="Calibri", size=10, bold=True, color="9C4221")
    FONT_BLUE = Font(name="Calibri", size=10, bold=True, color="1E40AF")
    FONT_NOTE_HINT = Font(name="Calibri", size=9, italic=True, color="4A5568")

    FILL_NAVY = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    FILL_SLATE = PatternFill(start_color="2C5282", end_color="2C5282", fill_type="solid")
    FILL_GREEN_SOFT = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    FILL_RED_SOFT = PatternFill(start_color="FEEBC8", end_color="FEEBC8", fill_type="solid")
    FILL_ROSE = PatternFill(start_color="FED7D7", end_color="FED7D7", fill_type="solid")
    FILL_PEACH = PatternFill(start_color="FEFCBF", end_color="FEFCBF", fill_type="solid")
    FILL_BLUE_SOFT = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    FILL_UNPAID = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")

    THIN = Side(border_style="thin", color="CBD5E0")
    MED_NAVY = Side(border_style="medium", color="1B365D")
    BORDER_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    BORDER_TOTAL = Border(top=THIN, bottom=MED_NAVY, left=THIN, right=THIN)

    ordered_mps = sorted(df["Marketplace"].unique())

    # ---------------------------------------------------------
    # 1. MONTH_COMPARISON + CHANNEL SUMMARY SHEET
    # ---------------------------------------------------------
    ws_cmp = wb.create_sheet(title="Month_Comparison")
    ws_cmp.views.sheetView[0].showGridLines = True
    ws_cmp["A1"] = f"MULTI-MONTH SIDE-BY-SIDE P&L COMPARISON & CHANNEL SUMMARY ({month_tag})"
    ws_cmp["A1"].font = FONT_SHEET_TITLE
    ws_cmp["A2"] = f"Purchase GST Rate: {gst_rate}% | Har mahine ka data side-by-side compare karein"
    ws_cmp["A2"].font = FONT_NOTE_HINT

    _, side_df = build_month_comparison(df, ads_df, gst_rate)
    cur_row = 4
    if not side_df.empty:
        ws_cmp.cell(row=cur_row, column=1, value="1. MONTH-OVER-MONTH SIDE-BY-SIDE COMPARISON").font = FONT_LABEL_BOLD
        cur_row += 1
        for c, col_name in enumerate(side_df.columns, start=1):
            cell = ws_cmp.cell(row=cur_row, column=c, value=col_name)
            cell.fill = FILL_NAVY
            cell.font = FONT_TBL_HDR
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER_CELL
        ws_cmp.row_dimensions[cur_row].height = 24
        cur_row += 1

        pct_metrics = {"Return %", "Margin %"}
        cnt_metrics = {"Total Orders", "Delivered", "Cancelled", "RTO", "Customer Return", "Unpaid Orders"}
        for _, r in side_df.iterrows():
            m_name = r["Metric"]
            for c_i, col_name in enumerate(side_df.columns, start=1):
                val = r[col_name]
                cell = ws_cmp.cell(row=cur_row, column=c_i, value=val)
                cell.font = FONT_LABEL_BOLD if (c_i == 1 or m_name == "Net Profit (₹)") else FONT_VAL
                cell.border = BORDER_CELL
                if c_i > 1:
                    if m_name in pct_metrics:
                        cell.number_format = '0.0"%"'
                    elif m_name in cnt_metrics:
                        cell.number_format = "#,##0"
                    else:
                        cell.number_format = "₹#,##0"
                if m_name == "Net Profit (₹)":
                    cell.fill = FILL_GREEN_SOFT if (c_i > 1 and float(val) >= 0) else (FILL_ROSE if c_i > 1 else PatternFill())
            cur_row += 1
        cur_row += 2

    ch_df = build_channel_summary(df, gst_rate)
    ws_cmp.cell(row=cur_row, column=1, value="2. CHANNEL-WISE CONSOLIDATED EXECUTIVE SUMMARY").font = FONT_LABEL_BOLD
    cur_row += 1
    if not ch_df.empty:
        for c, col_name in enumerate(ch_df.columns, start=1):
            cell = ws_cmp.cell(row=cur_row, column=c, value=col_name)
            cell.fill = FILL_SLATE
            cell.font = FONT_TBL_HDR
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER_CELL
        ws_cmp.row_dimensions[cur_row].height = 26
        cur_row += 1

        for _, r in ch_df.iterrows():
            for c_i, col_name in enumerate(ch_df.columns, start=1):
                val = r[col_name]
                cell = ws_cmp.cell(row=cur_row, column=c_i, value=val)
                cell.font = FONT_LABEL_BOLD if col_name in ["Marketplace", "True Net Profit (₹)"] else FONT_VAL
                cell.border = BORDER_CELL
                if col_name in ["Total Orders", "Delivered", "In-Transit", "Cancelled", "RTO", "C. Return", "Unpaid / Disputed"]:
                    cell.number_format = "#,##0"
                elif col_name in ["Return %", "Margin %"]:
                    cell.number_format = '0.0"%"'
                elif col_name != "Marketplace":
                    cell.number_format = "₹#,##0"
            cur_row += 1

    auto_fit_columns(ws_cmp, max_width=30, min_width=13, header_row=5)
    ws_cmp.freeze_panes = "B6"

    # ---------------------------------------------------------
    # 2. SKU_ACTION_PLAN SHEET
    # ---------------------------------------------------------
    sku_act = build_sku_action_plan(df, ads_df, gst_rate)
    ws_act = wb.create_sheet(title="SKU_Action_Plan")
    ws_act.views.sheetView[0].showGridLines = True
    ws_act["A1"] = "SKU & PRODUCT PERFORMANCE ACTION PLAN"
    ws_act["A1"].font = FONT_SHEET_TITLE
    ws_act["A2"] = "Har SKU ki profitability, return rate, ads ROAS aur exact next action"
    ws_act["A2"].font = FONT_NOTE_HINT

    act_cols = [
        ("Priority Action", "Priority_Action", "text"),
        ("Marketplace", "Marketplace", "text"),
        ("Parent Style", "Parent_Style", "text"),
        ("SKU Code", "SKU_Code", "text"),
        ("Product Name", "Product_Name", "text"),
        ("Total Orders", "Total_Orders", "int"),
        ("Delivered", "Delivered", "int"),
        ("Returns", "Returns", "int"),
        ("Return %", "Return_Rate_Pct", "pct"),
        ("Unit COGS (₹)", "Unit_COGS", "curr"),
        ("Avg Price (₹)", "Avg_Price", "curr"),
        ("Suggested Price (₹)", "Suggested_Price", "curr"),
        ("Ad Spend (₹)", "Ad_Spend", "curr"),
        ("ROAS", "ROAS", "dec"),
        ("Net Profit (₹)", "Net_Profit", "curr"),
        ("Margin %", "Margin_Pct", "pct"),
        ("Top Return Reason", "Top_Reason", "text"),
        ("Specific Action Plan", "Specific_Next_Step", "text"),
    ]
    ws_act.row_dimensions[4].height = 26
    for c, (hdr, _, _) in enumerate(act_cols, start=1):
        cell = ws_act.cell(row=4, column=c, value=hdr)
        cell.fill = FILL_NAVY
        cell.font = FONT_TBL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL

    for r_i, (_, row) in enumerate(sku_act.iterrows(), start=5):
        for c_i, (_, key, kind) in enumerate(act_cols, start=1):
            val = row[key]
            cell = ws_act.cell(row=r_i, column=c_i, value=val)
            cell.font = FONT_VAL
            cell.border = BORDER_CELL
            if kind == "int":
                cell.number_format = "#,##0"
            elif kind == "curr":
                cell.number_format = "₹#,##0"
            elif kind == "pct":
                cell.number_format = '0.0"%"'
            elif kind == "dec":
                cell.number_format = "0.00"
            if c_i == 1:
                sval = str(val)
                if "🔴" in sval:
                    cell.fill = FILL_ROSE
                    cell.font = FONT_RED
                elif "🟠" in sval:
                    cell.fill = FILL_RED_SOFT
                    cell.font = FONT_AMBER
                elif "🟡" in sval:
                    cell.fill = FILL_PEACH
                    cell.font = FONT_AMBER
                elif "🚀" in sval:
                    cell.fill = FILL_BLUE_SOFT
                    cell.font = FONT_BLUE
                else:
                    cell.fill = FILL_GREEN_SOFT
                    cell.font = FONT_GREEN

    auto_fit_columns(ws_act, max_width=44, min_width=11, header_row=4)
    ws_act.freeze_panes = "E5"
    if len(sku_act) > 0:
        ws_act.auto_filter.ref = f"A4:{get_column_letter(len(act_cols))}{4 + len(sku_act)}"

    # ---------------------------------------------------------
    # 2B. PARENT_STYLE_PNL SHEET
    # ---------------------------------------------------------
    parent_df = build_parent_style_summary(sku_act)
    if not parent_df.empty:
        ws_par = wb.create_sheet(title="Parent_Style_PnL")
        ws_par.views.sheetView[0].showGridLines = True
        ws_par["A1"] = "PARENT-STYLE (DESIGN-LEVEL) P&L SUMMARY"
        ws_par["A1"].font = FONT_SHEET_TITLE
        par_hdrs = [
            "Style Verdict", "Marketplace", "Parent Style", "SKU Variants",
            "Total Orders", "Delivered", "Returns", "RTO", "Return %",
            "Avg Price (₹)", "Delivered Profit (₹)", "Return Charges (₹)",
            "Bad Loss (₹)", "Ad Spend (₹)", "Net Profit (₹)"
        ]
        par_keys = [
            "Style_Verdict", "Marketplace", "Parent_Style", "SKU_Variants",
            "Total_Orders", "Delivered", "Returns", "RTO", "Return_Rate_Pct",
            "Avg_Price", "Del_Profit", "Ret_Charges", "Bad_Loss", "Ad_Spend", "Net_Profit"
        ]
        ws_par.row_dimensions[3].height = 26
        for c, h in enumerate(par_hdrs, start=1):
            cell = ws_par.cell(row=3, column=c, value=h)
            cell.fill = FILL_SLATE
            cell.font = FONT_TBL_HDR
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER_CELL
        for r_i, (_, row) in enumerate(parent_df.iterrows(), start=4):
            for c_i, key in enumerate(par_keys, start=1):
                cell = ws_par.cell(row=r_i, column=c_i, value=row[key])
                cell.font = FONT_VAL
                cell.border = BORDER_CELL
                if 4 <= c_i <= 8:
                    cell.number_format = "#,##0"
                elif c_i == 9:
                    cell.number_format = '0.0"%"'
                elif c_i >= 10:
                    cell.number_format = "₹#,##0"
        auto_fit_columns(ws_par, max_width=40, min_width=11, header_row=3)
        ws_par.freeze_panes = "D4"

    # ---------------------------------------------------------
    # 3. AD PERFORMANCE SHEET (if ads data exists)
    # ---------------------------------------------------------
    if ads_df is not None and not ads_df.empty and ad_perf_df is not None and not ad_perf_df.empty:
        ws_ad = wb.create_sheet(title="Ad_Performance")
        ws_ad.views.sheetView[0].showGridLines = True
        ws_ad["A1"] = "PRODUCT-WISE AD PERFORMANCE & ROAS"
        ws_ad["A1"].font = FONT_SHEET_TITLE
        ad_hdrs = [
            "Ad Decision", "Marketplace", "Parent Style", "SKU Code", "Product Name",
            "Total Orders", "Delivered", "Ad Orders", "Organic Orders",
            "Ad Spend (₹)", "Ad Revenue (₹)", "ROAS", "Profit Before Ads (₹)", "Net Profit After Ads (₹)"
        ]
        ad_keys = [
            "Ad_Action", "Marketplace", "Parent_Style", "SKU_Code", "Product_Name",
            "Total_Orders", "Delivered_Orders", "Ad_Orders", "Organic_Orders",
            "Ad_Spend", "Ad_Revenue", "ROAS", "Net_Profit_Before_Ads", "Net_Profit_After_Ads"
        ]
        ws_ad.row_dimensions[3].height = 26
        for c, h in enumerate(ad_hdrs, start=1):
            cell = ws_ad.cell(row=3, column=c, value=h)
            cell.fill = FILL_NAVY
            cell.font = FONT_TBL_HDR
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER_CELL
        for r_i, (_, row) in enumerate(ad_perf_df.iterrows(), start=4):
            for c_i, key in enumerate(ad_keys, start=1):
                cell = ws_ad.cell(row=r_i, column=c_i, value=row[key])
                cell.font = FONT_VAL
                cell.border = BORDER_CELL
                if c_i in [6, 7, 8, 9]:
                    cell.number_format = "#,##0"
                elif c_i in [10, 11, 13, 14]:
                    cell.number_format = "₹#,##0"
                elif c_i == 12:
                    cell.number_format = "0.00"
        auto_fit_columns(ws_ad, max_width=40, min_width=11, header_row=3)
        ws_ad.freeze_panes = "E4"

    # ---------------------------------------------------------
    # 4. RETURN ROOT-CAUSE & SPF CLAIMS SHEET
    # ---------------------------------------------------------
    ws_ret = wb.create_sheet(title="Return_&_SPF_Claims")
    ws_ret.views.sheetView[0].showGridLines = True
    ws_ret["A1"] = "RETURN ROOT-CAUSE & DAMAGED / LOST SPF CLAIMS"
    ws_ret["A1"].font = FONT_SHEET_TITLE

    ret_df = df[df["Status_Bucket"].isin(["Customer Return", "RTO", "Loss Initiated"])].copy()
    reason_grp = (
        ret_df.groupby(["Marketplace", "Return_Reason"], as_index=False)
        .agg(Return_Count=("Order_ID", "count"), Return_Charges=("Return_Charge", "sum"))
        .sort_values("Return_Count", ascending=False)
    )
    ret_headers = ["Marketplace", "Return Reason", "Return Count", "Return Charges (₹)", "Recommended Fix"]
    for c, h in enumerate(ret_headers, start=1):
        cell = ws_ret.cell(row=3, column=c, value=h)
        cell.fill = FILL_NAVY
        cell.font = FONT_TBL_HDR
        cell.border = BORDER_CELL

    for idx_r, row in enumerate(reason_grp.itertuples(index=False), start=4):
        vals = [row.Marketplace, row.Return_Reason, row.Return_Count, row.Return_Charges, get_return_action_plan(row.Return_Reason, 50)]
        for c_i, v in enumerate(vals, start=1):
            cell = ws_ret.cell(row=idx_r, column=c_i, value=v)
            cell.font = FONT_VAL
            cell.border = BORDER_CELL
            if c_i == 3:
                cell.number_format = "#,##0"
            elif c_i == 4:
                cell.number_format = "₹#,##0"

    auto_fit_columns(ws_ret, max_width=44, min_width=12, header_row=3)

    # ---------------------------------------------------------
    # 5. INDIVIDUAL CHANNEL RECO TABS
    # ---------------------------------------------------------
    headers_ord = [
        "Month", "Status Bucket", "Raw Status", "Order ID", "Sub Order ID",
        "Order Date", "SKU Code", "Product Name", "Qty",
        "Gross Sale (₹)", "Expected Payout (₹)", "Actual Settlement (₹)",
        "Unit COGS (₹)", "Effective COGS (₹)", "Return Charge (₹)",
        "Bad Return Loss (₹)", "Net Profit (₹)", "Payment Status", "Return Reason", "Tracking ID"
    ]
    used_titles = set(wb.sheetnames)
    for mp in ordered_mps:
        safe_title = f"{mp[:24]} RECO".replace("/", "-").replace("\\", "-").replace("*", "").replace("?", "").replace("[", "").replace("]", "")
        while safe_title in used_titles:
            safe_title = safe_title[:28] + "_"
        used_titles.add(safe_title)

        ws = wb.create_sheet(title=safe_title)
        ws.views.sheetView[0].showGridLines = True
        ws["A1"] = f"{mp.upper()} — ORDER-LEVEL PAYMENT RECONCILIATION"
        ws["A1"].font = FONT_SHEET_TITLE

        sub = df[df["Marketplace"] == mp].copy()
        ws.row_dimensions[3].height = 26
        for c, h in enumerate(headers_ord, start=1):
            cell = ws.cell(row=3, column=c, value=h)
            cell.fill = FILL_SLATE
            cell.font = FONT_TBL_HDR
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER_CELL

        for r_i, (_, row) in enumerate(sub.iterrows(), start=4):
            pay_flag = "UNPAID / PENDING" if row["Is_Unpaid_Delivered"] else ("SETTLED" if row["Actual_Settlement"] != 0 else "-")
            eff_pay = row["Actual_Settlement"] if row["Actual_Settlement"] != 0 else row["Expected_Settlement"]
            net_p = (eff_pay - row["Effective_COGS"] - row["Return_Charge"] - row["Bad_Return_Loss"]) if row["Status_Bucket"] == "Delivered (Success)" else (-row["Return_Charge"] - row["Bad_Return_Loss"])
            row_vals = [
                row.get("Order_Month_Label", ""),
                row["Status_Bucket"],
                row["Raw_Status"],
                row["Order_ID"],
                row["Sub_Order_ID"],
                str(row["Order_Date"]),
                row["SKU_Code"],
                row["Product_Name"],
                row["Qty"],
                row["Gross_Sale"],
                row["Expected_Settlement"],
                row["Actual_Settlement"],
                row["Unit_COGS"],
                row["Effective_COGS"],
                row["Return_Charge"],
                row["Bad_Return_Loss"],
                round(net_p, 2),
                pay_flag,
                row["Return_Reason"],
                row["Tracking_ID"],
            ]
            for c_i, v in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_i, column=c_i, value=v)
                cell.font = FONT_VAL
                cell.border = BORDER_CELL
                if c_i == 9:
                    cell.number_format = "#,##0"
                elif 10 <= c_i <= 17:
                    cell.number_format = "₹#,##0"
                if row["Is_Unpaid_Delivered"]:
                    cell.fill = FILL_UNPAID

        auto_fit_columns(ws, max_width=38, min_width=10, header_row=3)
        ws.freeze_panes = "D4"
        if len(sub) > 0:
            ws.auto_filter.ref = f"A3:{get_column_letter(len(headers_ord))}{3 + len(sub)}"

    wb.remove(default_ws)
    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue(), ordered_mps
