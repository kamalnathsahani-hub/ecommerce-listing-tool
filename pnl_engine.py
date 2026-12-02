"""
pnl_engine.py  -  AJIO (Urban Pockets) Month-wise Order / Return / Payment / P&L workbook builder

INPUT 1 : AJIO vendor ledger  (xlsx)  e.g. DV00356694_01-01-26_to_30-11-26_Urban_Pocket.xlsx
INPUT 2 : Unicommerce/Vinculum last-6-month order export (csv)  e.g. Last_6_month_order_as_on_30-11_Urban_pocket.csv
OUTPUT  : Excel workbook (bytes) - live formulas (SUMIFS) on top of Data_* sheets

Use:
    from pnl_engine import read_ledger, read_orders, build_workbook
    ledger = read_ledger(ledger_file)
    orders = read_orders([csv1, csv2])
    xlsx_bytes = build_workbook(ledger, orders)

Ledger sign convention (SAP vendor ledger):
    Amount NEGATIVE = credit = AJIO owes us   (G4 sales invoice)
    Amount POSITIVE = debit  = reduces what AJIO owes (IC return, KG GST hold, ZK charges, KP payment)
    "Receivable" column = -Amount  ->  positive = money AJIO has to pay us.
"""
from __future__ import annotations

import io
from datetime import date, datetime

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL

FONT = "Arial"
NUM = '#,##0;(#,##0);"-"'
NUM2 = '#,##0.00;(#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
DATEF = "dd-mmm-yyyy"

# --------------------------------------------------------------------------------------
# 1. READ
# --------------------------------------------------------------------------------------
def read_ledger(file) -> pd.DataFrame:
    df = pd.read_excel(file, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    need = {"DT", "REFERENCE", "DOCDATE", "DOCNO", "AMOUNT", "DUEDATE", "DD",
            "CLEARINGDOC", "CLEARINGDOCUMENTDATE", "TEXT", "PAYMENTBLOCK",
            "INVOICE REFERENCE NUMBER"}
    miss = need - set(df.columns)
    if miss:
        raise ValueError(f"Ledger file me ye columns nahi mile: {sorted(miss)}")
    return df


def read_orders(files) -> pd.DataFrame:
    if not isinstance(files, (list, tuple)):
        files = [files]
    parts = [pd.read_csv(f, low_memory=False) for f in files]
    df = pd.concat(parts, ignore_index=True).drop_duplicates()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _to_date(s: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    out = pd.to_datetime(s, format="%d.%m.%Y", errors="coerce")
    if out.isna().mean() > 0.5:
        out = pd.to_datetime(s, errors="coerce", dayfirst=True)
    return out


def _clean_id(s: pd.Series) -> pd.Series:
    return s.astype("string").str.strip().str.lstrip("`").str.strip()


STATUS_GROUP = {
    "Delivered": "Delivered",
    "Return Received": "Returned", "Return Init": "Returned", "Partial Return Received": "Returned",
    "Cancelled": "Cancelled", "Cancel Init": "Cancelled",
    "Cancelled Return Received": "Cancelled", "Partial Cancelled Return Received": "Cancelled",
    "Ready to ship": "In Process", "In Transit": "In Process", "New": "In Process",
}


# --------------------------------------------------------------------------------------
# 2. PREPARE (python side: cleaning + linking only; all totals are Excel formulas)
# --------------------------------------------------------------------------------------
def prepare(ledger_raw: pd.DataFrame, orders_raw: pd.DataFrame, as_of: date | None = None):
    # ---------------- orders ----------------
    O = orders_raw.copy()
    O["Order Date"] = pd.to_datetime(O["Order Date"], format="%B %d, %Y %I:%M:%S %p", errors="coerce")
    if O["Order Date"].isna().mean() > 0.5:
        O["Order Date"] = pd.to_datetime(orders_raw["Order Date"], errors="coerce")
    O["Order Date"] = O["Order Date"].dt.normalize()          # time hata diya - sirf date
    for c in ["Delivery Date", "Return Date"]:
        O[c] = pd.to_datetime(O[c], format="%B %d, %Y %I:%M:%S %p", errors="coerce").dt.normalize()
    O["Order Month"] = O["Order Date"].dt.strftime("%Y-%m")
    O["Invoice Number"] = _clean_id(O["Invoice Number"])
    O["Channel Order Id"] = _clean_id(O["Channel Order Id"])
    for c in ["Qty", "Total", "Cgst Amount", "Sgst Amount", "Igst Amount", "Calc Last Purchase Price"]:
        O[c] = pd.to_numeric(O[c], errors="coerce").fillna(0)
    O["GST Amt"] = O["Cgst Amount"] + O["Sgst Amount"] + O["Igst Amount"]
    O["Status Group"] = O["Order Status"].map(STATUS_GROUP).fillna("In Process")

    # cost per unit: actual -> sku median -> overall median
    cost = O["Calc Last Purchase Price"].where(O["Calc Last Purchase Price"] > 0)
    sku_med = cost.groupby(O["Product Sku Code"]).transform("median")
    overall = cost.median()
    O["Cost Used"] = cost.fillna(sku_med).fillna(overall)
    O["Cost Source"] = np.where(cost.notna(), "Actual", "Estimated (SKU median)")

    # ---------------- ledger ----------------
    L = ledger_raw.copy()
    L["Amount"] = pd.to_numeric(L["AMOUNT"], errors="coerce").fillna(0.0)
    L["DocDate"] = _to_date(L["DOCDATE"])
    L["DueDate"] = pd.to_datetime(L["DUEDATE"], errors="coerce")
    L["ClrDate"] = _to_date(L["CLEARINGDOCUMENTDATE"])
    L["Doc Month"] = L["DocDate"].dt.strftime("%Y-%m")
    for c in ["REFERENCE", "DOCNO", "CLEARINGDOC", "INVOICE REFERENCE NUMBER"]:
        L[c] = L[c].astype("string").str.strip()

    if as_of is None:
        as_of = O["Order Date"].max().date() if O["Order Date"].notna().any() else L["DocDate"].max().date()
    as_of_ts = pd.Timestamp(as_of)

    g4 = L[L["DT"] == "G4"]
    docno_to_inv = dict(zip(g4["DOCNO"], g4["REFERENCE"]))
    inv_set = set(g4["REFERENCE"])

    def _inv(r):
        if r["DT"] == "G4":
            return r["REFERENCE"]
        x = docno_to_inv.get(r["INVOICE REFERENCE NUMBER"])
        if x:
            return x
        if r["DT"] == "KG" and r["REFERENCE"] in inv_set:
            return r["REFERENCE"]
        return ""
    L["Invoice No"] = L.apply(_inv, axis=1)

    def _cat(r):
        dt, amt, txt = r["DT"], r["Amount"], str(r["TEXT"] or "")
        if dt == "G4": return "Sales Invoice"
        if dt == "IC": return "Return / Credit Note"
        if dt == "KG": return "GST Held by AJIO" if amt > 0 else "GST Released by AJIO"
        if dt == "KP": return "Payment (Bank)"
        if dt == "AB": return "Clearing (nets to 0)"
        if dt == "ZK":
            t = txt.lower()
            if "cancel" in t: return "Charge - Order Cancel"
            if "rvp" in t: return "Charge - RVP Slab"
            if "tot" in t or "mkt" in t: return "Charge - Marketing (TOT)"
            return "Charge - Other"
        return "Other"
    L["Category"] = L.apply(_cat, axis=1)
    L["Type"] = L["TYPE"] if "TYPE" in L.columns else L["DT"]

    has_clr = L["CLEARINGDOC"].notna()
    L["Settlement"] = np.where(~has_clr, "Pending",
                        np.where(L["ClrDate"] > as_of_ts, "In Process", "Cleared"))

    # invoice level facts from orders
    OI = O[O["Invoice Number"].notna()].copy()
    OI["LineCost"] = OI["Qty"] * OI["Cost Used"]
    inv_o = OI.groupby("Invoice Number").agg(
        order_month=("Order Month", "first"), status=("Status Group", "first"),
        tot=("Total", "sum"), gst=("GST Amt", "sum"), cost=("LineCost", "sum"),
        order_date=("Order Date", "min"), order_id=("Channel Order Id", "first"),
        sku=("Product Sku Code", lambda x: ", ".join(pd.unique(x.dropna().astype(str)))),
        units=("Qty", "sum"), ostatus=("Order Status", "first"))
    inv_o["gst_ratio"] = np.where(inv_o["tot"] > 0, inv_o["gst"] / inv_o["tot"], 0.0)

    L["GST Ratio"] = np.where(L["Category"].isin(["Sales Invoice", "Return / Credit Note"]),
                              L["Invoice No"].map(inv_o["gst_ratio"]), np.nan)
    L.loc[L["Category"].isin(["Sales Invoice", "Return / Credit Note"]) & L["GST Ratio"].isna(), "GST Ratio"] = 0.0

    # invoice master (one row per G4)
    L["Receivable"] = -L["Amount"]
    linked = L[L["Invoice No"] != ""]
    inv = g4[["REFERENCE", "DOCNO"]].rename(columns={"REFERENCE": "Invoice No", "DOCNO": "Ledger DocNo"}).copy()
    inv["Invoice Month"] = inv["Invoice No"].map(L[L["DT"] == "G4"].set_index("REFERENCE")["Doc Month"])
    inv["Order Month"] = inv["Invoice No"].map(inv_o["order_month"]).fillna(inv["Invoice Month"])
    inv["Status Group"] = inv["Invoice No"].map(inv_o["status"]).fillna("Not in order file")
    piv = lambda cats: linked[linked["Category"].isin(cats)].groupby("Invoice No")["Receivable"].sum()
    inv["Invoice Amount"] = inv["Invoice No"].map(piv(["Sales Invoice"])).fillna(0)
    inv["Return Credit"] = inv["Invoice No"].map(piv(["Return / Credit Note"])).fillna(0)
    inv["GST Net"] = inv["Invoice No"].map(piv(["GST Held by AJIO", "GST Released by AJIO"])).fillna(0)
    for k in ["Cleared", "Pending", "In Process"]:
        s = linked[linked["Settlement"] == k].groupby("Invoice No")["Receivable"].sum()
        inv[k] = inv["Invoice No"].map(s).fillna(0)
    inv["Invoice Cost"] = inv["Invoice No"].map(inv_o["cost"]).fillna(0)
    inv["Order Date"] = inv["Invoice No"].map(inv_o["order_date"])
    inv["Order Id"] = inv["Invoice No"].map(inv_o["order_id"])
    inv["SKU"] = inv["Invoice No"].map(inv_o["sku"])
    inv["Units"] = inv["Invoice No"].map(inv_o["units"]).fillna(0)
    inv["Order Status"] = inv["Invoice No"].map(inv_o["ostatus"])
    inv["Invoice Date"] = inv["Invoice No"].map(g4.set_index("REFERENCE")["DocDate"])
    pend = L[(L["Settlement"] == "Pending") & (L["Invoice No"] != "")].groupby("Invoice No")["DueDate"].min()
    inv["Next Due"] = inv["Invoice No"].map(pend)
    inv["GST Ratio"] = inv["Invoice No"].map(inv_o["gst_ratio"]).fillna(0)
    inv = inv.sort_values(["Order Date", "Invoice No"]).reset_index(drop=True)

    months = sorted(set(L["Doc Month"].dropna()) | set(O["Order Month"].dropna()))
    P = dict(O=O, L=L, inv=inv, months=months, as_of=as_of)
    P.update(_rank_tables(P))
    return P


def _rank_tables(P, min_lines=10):
    """SKU table (same maths as the Excel formulas) + ranked row positions used by Action_Plan."""
    O, L, inv = P["O"], P["L"], P["inv"]
    ii = inv.set_index("Invoice No")
    ratio = (-ii["Return Credit"] / ii["Invoice Amount"].replace(0, np.nan)).clip(0, 1).fillna(0)
    ratio = ratio[~ratio.index.duplicated()]
    d = O.copy()
    d["inl"] = d["Invoice Number"].isin(ii.index)
    d["rr"] = d["Invoice Number"].map(ratio).fillna(0.0).where(d["inl"], 0.0)
    d["billed"] = d["Total"].where(d["inl"], 0.0)
    d["retv"] = d["billed"] * d["rr"]
    d["netsales"] = d["billed"] - d["retv"]
    d["rev"] = ((d["Total"] - d["GST Amt"]) * (1 - d["rr"])).where(d["inl"], 0.0)
    d["cogs"] = (d["Qty"] * d["Cost Used"] * (1 - d["rr"])).where(d["inl"], 0.0)
    d["gp"] = d["rev"] - d["cogs"]
    d["retv_can"] = d["retv"].where(d["Status Group"] == "Cancelled", 0.0)
    pool = lambda cats: L.loc[L["Category"].isin(cats), "Receivable"].sum()
    p_mkt = pool(["Charge - Marketing (TOT)", "Charge - Other"])
    p_rvp = pool(["Charge - RVP Slab"])
    p_can = pool(["Charge - Order Cancel"])
    g = d.groupby("Product Sku Code")
    t = pd.DataFrame({
        "category": g["Category Name"].first() if "Category Name" in d.columns else "",
        "lines": g.size(), "units": g["Qty"].sum(),
        "billed": g["billed"].sum(), "retv": g["retv"].sum(), "rev": g["rev"].sum(),
        "cogs": g["cogs"].sum(), "gp": g["gp"].sum(), "retv_can": g["retv_can"].sum(),
        "price": g["Total"].sum()})
    div = lambda a, b: a / b if b else 0.0
    t["charges"] = (p_mkt * t["billed"] / t["billed"].sum() if t["billed"].sum() else 0) \
        + (p_rvp * t["retv"] / t["retv"].sum() if t["retv"].sum() else 0) \
        + (p_can * t["retv_can"] / t["retv_can"].sum() if t["retv_can"].sum() else 0)
    t["net_profit"] = t["gp"] + t["charges"]
    t["margin"] = np.where(t["rev"] != 0, t["net_profit"] / t["rev"], 0)
    t["ret_pct"] = np.where(t["billed"] != 0, t["retv"] / t["billed"], 0)
    t = t.reset_index().rename(columns={"Product Sku Code": "sku"})
    t["category"] = t["category"].fillna("")
    t = t.sort_values(["lines", "sku"], ascending=[False, True]).reset_index(drop=True)
    ok = t["lines"] >= min_lines
    pos = lambda idx: [int(i) for i in idx]
    P2 = dict(sku=t)
    P2["loss_idx"] = pos(t[ok].sort_values("net_profit").head(20).index)   # loss ya sabse kam profit
    P2["highret_idx"] = pos(t[ok].sort_values("ret_pct", ascending=False).head(20).index)
    P2["top_orders_idx"] = pos(t.head(20).index)
    P2["top_profit_idx"] = pos(t.sort_values("net_profit", ascending=False).head(20).index)
    # oldest pending invoices (position in inv == row in Order_Settlement)
    age = (pd.Timestamp(P["as_of"]) - inv["Invoice Date"]).dt.days
    pend = inv[(inv["Pending"] > 0.5) & (age >= 8)].sort_values("Pending", ascending=False).head(25)
    P2["oldest_pending"] = pos(pend.index)
    return P2


# --------------------------------------------------------------------------------------
# 3. EXCEL HELPERS
# --------------------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", fgColor="1F3864")
SEC_FILL = PatternFill("solid", fgColor="D9E1F2")
TOT_FILL = PatternFill("solid", fgColor="F2F2F2")
INP_FILL = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="999999")


def _f(bold=False, color="000000", size=10, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)


def _hdr(ws, row, c1, values, widths=None):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=c1 + i, value=v)
        c.font = _f(True, "FFFFFF"); c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[CL(c1 + i)].width = w


def _month_label(m):
    return datetime.strptime(m, "%Y-%m").strftime("%b-%Y")


def _write_df(ws, df, cols, fmts=None, widths=None):
    _hdr(ws, 1, 1, [c[0] for c in cols], widths)
    ws.row_dimensions[1].height = 32
    fmts = fmts or {}
    for r, row in enumerate(df.itertuples(index=False), start=2):
        for j, v in enumerate(row, start=1):
            if v is pd.NaT or (isinstance(v, float) and np.isnan(v)) or v is pd.NA:
                v = None
            elif isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            c = ws.cell(row=r, column=j, value=v)
            c.font = _f()
            if j in fmts:
                c.number_format = fmts[j]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{CL(len(cols))}{len(df) + 1}"


# --------------------------------------------------------------------------------------
# 4. BUILD WORKBOOK
# --------------------------------------------------------------------------------------
def build_workbook(ledger_raw: pd.DataFrame, orders_raw: pd.DataFrame, as_of: date | None = None) -> bytes:
    P = prepare(ledger_raw, orders_raw, as_of)
    O, L, inv, months, as_of = P["O"], P["L"], P["inv"], P["months"], P["as_of"]
    wb = Workbook()

    # ---------------- Data_Ledger ----------------
    wl = wb.active; wl.title = "Data_Ledger"
    nL = len(L)
    ledger_cols = [
        ("DT", 6), ("Type", 22), ("Category", 24), ("Reference", 20), ("Invoice No", 12), ("Doc Date", 12),
        ("Doc Month", 10), ("Doc No", 13), ("Amount (Ledger)", 14), ("Receivable from AJIO (=-Amount)", 16),
        ("Due Date", 12), ("Due Status", 16), ("Clearing Doc", 13), ("Clearing Date", 12),
        ("Settlement", 12), ("Text", 24), ("Pay Block", 8), ("GST Ratio", 9), ("GST in Amount", 12),
        ("COGS Impact", 12)]
    out = pd.DataFrame({
        "DT": L["DT"], "Type": L["Type"], "Category": L["Category"], "Reference": L["REFERENCE"],
        "Invoice No": L["Invoice No"].replace("", None), "Doc Date": L["DocDate"], "Doc Month": L["Doc Month"],
        "Doc No": L["DOCNO"], "Amount": L["Amount"], "Recv": None, "Due": L["DueDate"], "DD": L["DD"],
        "Clr": L["CLEARINGDOC"], "ClrDate": L["ClrDate"], "Settle": L["Settlement"], "Text": L["TEXT"],
        "Block": L["PAYMENTBLOCK"], "Ratio": L["GST Ratio"], "GST": None, "COGS": None})
    _write_df(wl, out, ledger_cols, {6: DATEF, 9: NUM2, 10: NUM2, 11: DATEF, 14: DATEF, 18: "0.0000", 19: NUM2, 20: NUM2},
              [w for _, w in ledger_cols])
    nI = len(inv)
    ie = nI + 1
    for r in range(2, nL + 2):
        wl[f"J{r}"] = f"=-I{r}"
        wl[f"S{r}"] = f'=IF(R{r}="",0,J{r}*R{r})'
        wl[f"T{r}"] = (f'=IF(C{r}="Sales Invoice",IFERROR(INDEX(Data_Invoices!$N$2:$N${ie},MATCH(E{r},Data_Invoices!$A$2:$A${ie},0)),0),'
                       f'IF(C{r}="Return / Credit Note",IFERROR(INDEX(Data_Invoices!$N$2:$N${ie},MATCH(E{r},Data_Invoices!$A$2:$A${ie},0))'
                       f'*J{r}/INDEX(Data_Invoices!$F$2:$F${ie},MATCH(E{r},Data_Invoices!$A$2:$A${ie},0)),0),0))')
        for col in "JST":
            wl[f"{col}{r}"].font = _f(); wl[f"{col}{r}"].number_format = NUM2

    # ---------------- Data_Invoices ----------------
    wi = wb.create_sheet("Data_Invoices")
    inv_cols = [("Invoice No", 12), ("Ledger DocNo", 13), ("Order Month", 11), ("Invoice Month", 11),
                ("Order Status Group", 14), ("Invoice Amount (G4)", 14), ("Return Credit (IC)", 14),
                ("GST Held/(Released) net (KG)", 15), ("Net Receivable (=J+K+L)", 15), ("Received (Cleared)", 14),
                ("Pending (Open)", 14), ("In Process (clearing after as-of)", 15), ("Check (F+G+H-I)", 11),
                ("Invoice Cost (COGS)", 14),
                ("Order Date", 12), ("Channel Order Id", 16), ("SKU", 22), ("Units", 7), ("Order Status", 20),
                ("Invoice Date", 12), ("Next Due Date (open items)", 14), ("GST Ratio", 9)]
    di = pd.DataFrame({
        "a": inv["Invoice No"], "b": inv["Ledger DocNo"], "c": inv["Order Month"], "d": inv["Invoice Month"],
        "e": inv["Status Group"], "f": inv["Invoice Amount"], "g": inv["Return Credit"], "h": inv["GST Net"],
        "i": None, "j": inv["Cleared"], "k": inv["Pending"], "l": inv["In Process"], "m": None, "n": inv["Invoice Cost"],
        "o": inv["Order Date"], "p": inv["Order Id"], "q": inv["SKU"], "r": inv["Units"], "s": inv["Order Status"],
        "t": inv["Invoice Date"], "u": inv["Next Due"], "v": inv["GST Ratio"]})
    _write_df(wi, di, inv_cols, {6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: NUM2, 11: NUM2, 12: NUM2, 13: NUM2, 14: NUM2,
                                 15: DATEF, 20: DATEF, 21: DATEF, 22: "0.0000"},
              [w for _, w in inv_cols])
    for r in range(2, nI + 2):
        wi[f"I{r}"] = f"=J{r}+K{r}+L{r}"
        wi[f"M{r}"] = f"=ROUND(F{r}+G{r}+H{r}-I{r},2)"
        for col in "IM":
            wi[f"{col}{r}"].font = _f(); wi[f"{col}{r}"].number_format = NUM2

    # ---------------- Data_Orders ----------------
    wo = wb.create_sheet("Data_Orders")
    nO = len(O)
    inv_set = set(inv["Invoice No"])
    ord_cols = [("Order Date", 17), ("Order Month", 10), ("Channel Order Id", 16), ("Invoice Number", 12),
                ("SKU", 18), ("Category", 14), ("Qty", 6), ("Total (incl GST)", 12), ("GST Amt", 10),
                ("Order Status", 22), ("Status Group", 12), ("Cost / Unit Used", 11), ("Cost Source", 20),
                ("Line Cost (=Qty x Cost)", 13), ("Order Type", 9), ("Shipping Co", 13), ("Delivery Date", 14),
                ("Return Date", 14), ("Invoice in Ledger?", 11),
                ("Inv Row (match)", 9), ("Return Ratio (invoice)", 10), ("Gross Billed", 12), ("Returned Value", 12),
                ("Net Sales incl GST", 12), ("Net Revenue ex-GST", 12), ("Net COGS", 12), ("Gross Profit", 12)]
    do = pd.DataFrame({
        "a": O["Order Date"], "b": O["Order Month"], "c": O["Channel Order Id"], "d": O["Invoice Number"],
        "e": O["Product Sku Code"], "f": O.get("Category Name"), "g": O["Qty"], "h": O["Total"], "i": O["GST Amt"],
        "j": O["Order Status"], "k": O["Status Group"], "l": O["Cost Used"], "m": O["Cost Source"], "n": None,
        "o": O.get("Order Type"), "p": O.get("Shipping Company"), "q": O["Delivery Date"], "r": O["Return Date"],
        "s": np.where(O["Invoice Number"].isin(inv_set), "Yes", "No"),
        "t": None, "u": None, "v": None, "w": None, "x": None, "y": None, "z": None, "aa": None})
    _write_df(wo, do, ord_cols, {1: DATEF, 8: NUM2, 9: NUM2, 12: NUM2, 14: NUM2, 17: DATEF, 18: DATEF,
                                 21: "0.0000", 22: NUM2, 23: NUM2, 24: NUM2, 25: NUM2, 26: NUM2, 27: NUM2},
              [w for _, w in ord_cols])
    for r in range(2, nO + 2):
        wo[f"N{r}"] = f"=G{r}*L{r}"
        wo[f"T{r}"] = f"=IFERROR(MATCH(D{r},Data_Invoices!$A$2:$A${ie},0),0)"
        wo[f"U{r}"] = (f"=IF(T{r}=0,0,MAX(0,MIN(1,IFERROR(-INDEX(Data_Invoices!$G$2:$G${ie},T{r})"
                       f"/INDEX(Data_Invoices!$F$2:$F${ie},T{r}),0))))")
        wo[f"V{r}"] = f"=IF(T{r}=0,0,H{r})"
        wo[f"W{r}"] = f"=V{r}*U{r}"
        wo[f"X{r}"] = f"=V{r}-W{r}"
        wo[f"Y{r}"] = f"=IF(T{r}=0,0,(H{r}-I{r})*(1-U{r}))"
        wo[f"Z{r}"] = f"=IF(T{r}=0,0,N{r}*(1-U{r}))"
        wo[f"AA{r}"] = f"=Y{r}-Z{r}"
        for col in ["N", "T", "U", "V", "W", "X", "Y", "Z", "AA"]:
            wo[f"{col}{r}"].font = _f()
            wo[f"{col}{r}"].number_format = "0" if col == "T" else ("0.0000" if col == "U" else NUM2)

    # range helpers
    LR = lambda col: f"Data_Ledger!${col}$2:${col}${nL + 1}"
    OR = lambda col: f"Data_Orders!${col}$2:${col}${nO + 1}"
    IR = lambda col: f"Data_Invoices!${col}$2:${col}${nI + 1}"

    nm = len(months)
    first_c, last_c = 2, 1 + nm
    tot_c = last_c + 1
    cl = CL

    # =============================================================== Monthly_PnL
    ws = wb.create_sheet("Monthly_PnL", 0)
    ws.sheet_view.showGridLines = False
    ws["A1"] = "URBAN POCKETS LIFESTYLE - AJIO  |  Month-wise Profit & Loss + Payment Status"
    ws["A1"].font = _f(True, size=14)
    ws["A2"] = ("Accrual basis = by ledger document month (invoice / credit-note / charge date).  Amounts in INR.  "
                "Yellow cells = manual input.")
    ws["A2"].font = _f(italic=True, color="595959")
    _hdr(ws, 4, 1, ["Particulars"] + [_month_label(m) for m in months] + ["TOTAL"])
    ws.cell(row=5, column=1, value="month key (used by formulas)").font = _f(italic=True, color="808080", size=8)
    for i, m in enumerate(months):
        c = ws.cell(row=5, column=first_c + i, value=m)
        c.font = _f(color="808080", size=8); c.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 52
    for c in range(first_c, tot_c + 1):
        ws.column_dimensions[cl(c)].width = 15
    ws.freeze_panes = "B6"

    R = {}
    cur = [6]

    def section(title):
        r = cur[0]
        for c in range(1, tot_c + 1):
            ws.cell(row=r, column=c).fill = SEC_FILL
        ws.cell(row=r, column=1, value=title).font = _f(True)
        cur[0] += 1

    def line(key, label, fn, fmt=NUM, bold=False, total="sum", fill=None, note=None, inp=False):
        r = cur[0]; R[key] = r
        ws.cell(row=r, column=1, value=label).font = _f(bold)
        for i in range(nm):
            col = cl(first_c + i)
            c = ws.cell(row=r, column=first_c + i, value=fn(col, i))
            c.number_format = fmt
            c.font = _f(bold, "0000FF" if inp else "000000")
            if inp: c.fill = INP_FILL
        tc = ws.cell(row=r, column=tot_c)
        if total == "sum":
            tc.value = f"=SUM({cl(first_c)}{r}:{cl(last_c)}{r})"
        elif total == "last":
            tc.value = f"={cl(last_c)}{r}"
        elif callable(total):
            tc.value = total(cl(tot_c), None)
        tc.number_format = fmt; tc.font = _f(True)
        if fill:
            for c in range(1, tot_c + 1):
                ws.cell(row=r, column=c).fill = fill
        if bold:
            for c in range(1, tot_c + 1):
                ws.cell(row=r, column=c).border = Border(top=thin)
        if note:
            ws.cell(row=r, column=tot_c + 1, value=note).font = _f(italic=True, color="808080", size=9)
        cur[0] += 1
        return r

    key = lambda col: f"{col}$5"
    S = lambda cat, sumcol, col: f'SUMIFS({LR(sumcol)},{LR("C")},"{cat}",{LR("G")},{key(col)})'

    # ---- A. P&L
    section("A.  PROFIT & LOSS (accrual)")
    line("gross", "Gross Sales invoiced (incl. GST)", lambda c, i: "=" + S("Sales Invoice", "J", c))
    line("ret", "Less: Returns / Cancellations (credit notes)", lambda c, i: "=" + S("Return / Credit Note", "J", c))
    line("net", "Net Sales (incl. GST)", lambda c, i: f"={c}{R['gross']}+{c}{R['ret']}", bold=True, fill=TOT_FILL)
    line("gst", "Less: GST on net sales",
         lambda c, i: f"=-({S('Sales Invoice', 'S', c)}+{S('Return / Credit Note', 'S', c)})",
         note="GST ratio taken invoice-wise from order file (5% slab)")
    line("rev", "Net Revenue (ex-GST)", lambda c, i: f"={c}{R['net']}+{c}{R['gst']}", bold=True, fill=TOT_FILL)
    line("cogs", "Less: COGS (purchase cost of net units sold)",
         lambda c, i: f'=-SUMIFS({LR("T")},{LR("G")},{key(c)})',
         note="Cost = 'Calc Last Purchase Price'; returns assumed restocked")
    line("gp", "GROSS PROFIT", lambda c, i: f"={c}{R['rev']}+{c}{R['cogs']}", bold=True, fill=TOT_FILL)
    line("gm", "Gross margin % (on net revenue)",
         lambda c, i: f"=IFERROR({c}{R['gp']}/{c}{R['rev']},0)", fmt=PCT,
         total=lambda c, i: f"=IFERROR({c}{R['gp']}/{c}{R['rev']},0)")
    cur[0] += 1
    section("Marketplace deductions (AJIO ledger - ZK documents)")
    for k, cat, lab in [("ch1", "Charge - Order Cancel", "Order cancellation charges"),
                        ("ch2", "Charge - RVP Slab", "RVP % slab charges (return pickup)"),
                        ("ch3", "Charge - Marketing (TOT)", "TOT marketing contribution"),
                        ("ch4", "Charge - Other", "Other charges")]:
        line(k, lab, lambda c, i, cat=cat: "=" + S(cat, "J", c))
    line("chT", "Total marketplace deductions", lambda c, i: f"=SUM({c}{R['ch1']}:{c}{R['ch4']})", bold=True, fill=TOT_FILL)
    line("opex", "Other operating expenses (packing, salary, ads, return damage...) - INPUT",
         lambda c, i: 0, inp=True, note="Manual entry, negative number = expense")
    line("np", "NET PROFIT (before income tax)", lambda c, i: f"={c}{R['gp']}+{c}{R['chT']}+{c}{R['opex']}",
         bold=True, fill=TOT_FILL)
    line("npm", "Net margin % (on net revenue)", lambda c, i: f"=IFERROR({c}{R['np']}/{c}{R['rev']},0)", fmt=PCT,
         total=lambda c, i: f"=IFERROR({c}{R['np']}/{c}{R['rev']},0)")
    cur[0] += 1

    # ---- B. volume
    section("B.  ORDER / RETURN VOLUME (by invoice month)")
    line("ninv", "Invoices raised (#)", lambda c, i: f'=COUNTIFS({LR("C")},"Sales Invoice",{LR("G")},{key(c)})')
    line("ncn", "Credit notes / returns (#)", lambda c, i: f'=COUNTIFS({LR("C")},"Return / Credit Note",{LR("G")},{key(c)})')
    line("retp", "Return % (value)", lambda c, i: f"=IFERROR(-{c}{R['ret']}/{c}{R['gross']},0)", fmt=PCT,
         total=lambda c, i: f"=IFERROR(-{c}{R['ret']}/{c}{R['gross']},0)",
         note="Month-of-posting basis. Cohort basis (by order month) is on Order_Summary")
    cur[0] += 1

    # ---- C. payments
    section("C.  PAYMENT RECEIVED vs PENDING (AJIO ledger running balance)")
    line("p1", "Sales invoices", lambda c, i: "=" + S("Sales Invoice", "J", c))
    line("p2", "Returns / credit notes", lambda c, i: "=" + S("Return / Credit Note", "J", c))
    line("p3", "GST held by AJIO", lambda c, i: "=" + S("GST Held by AJIO", "J", c))
    line("p4", "GST released by AJIO", lambda c, i: "=" + S("GST Released by AJIO", "J", c))
    line("p5", "Marketplace deductions", lambda c, i: f"={c}{R['chT']}")
    line("acc", "Net receivable accrued in month", lambda c, i: f"=SUM({c}{R['p1']}:{c}{R['p5']})", bold=True, fill=TOT_FILL)
    line("rcv", "PAYMENT RECEIVED in bank (KP documents)",
         lambda c, i: f'=SUMIFS({LR("I")},{LR("C")},"Payment (Bank)",{LR("G")},{key(c)})', bold=True)

    def closing(c, i):
        prev = f"{cl(first_c + i - 1)}{cur[0]}+" if i > 0 else ""
        return f"={prev}{c}{R['acc']}-{c}{R['rcv']}"
    line("clo", "PAYMENT PENDING - closing balance (AJIO owes us)", closing, bold=True, total="last", fill=TOT_FILL,
         note="Opening balance assumed 0 at start of file")
    line("chk", "Check: closing vs ledger total (should be 0)",
         lambda c, i: "", total=lambda c, i: f"=ROUND({cl(last_c)}{R['clo']}+SUM({LR('I')}),2)")
    ws.cell(row=R["chk"], column=tot_c).font = _f(True, "C00000")

    # =============================================================== Order_Summary
    wsO = wb.create_sheet("Order_Summary", 1)
    wsO.sheet_view.showGridLines = False
    wsO["A1"] = "ORDER SUMMARY - by ORDER month (cohort view)"; wsO["A1"].font = _f(True, size=14)
    wsO["A2"] = ("Counts = order lines from order file. Payment columns = invoice-level settlement from AJIO ledger "
                 "(Data_Invoices) for orders placed in that month.")
    wsO["A2"].font = _f(italic=True, color="595959")
    heads = ["Order Month", "Order lines (#)", "Units", "Order value (incl GST)", "Delivered (#)", "Returned (#)",
             "Cancelled / RTO (#)", "In process (#)", "Return % of shipped", "Cancel % of orders",
             "Invoiced (G4)", "Return credit (IC)", "GST net (KG)", "Net receivable", "Payment RECEIVED (cleared)",
             "Payment PENDING (open)", "In process (clearing after as-of)"]
    _hdr(wsO, 4, 1, heads, [12, 11, 9, 16, 11, 11, 13, 11, 12, 12, 15, 15, 13, 15, 16, 16, 16])
    wsO.row_dimensions[4].height = 45
    wsO.freeze_panes = "B5"
    r0 = 5
    for i, m in enumerate(months):
        r = r0 + i
        wsO.cell(row=r, column=1, value=m).font = _f(True)
        f = {
            2: f'=COUNTIFS({OR("B")},$A{r})',
            3: f'=SUMIFS({OR("G")},{OR("B")},$A{r})',
            4: f'=SUMIFS({OR("H")},{OR("B")},$A{r})',
            5: f'=COUNTIFS({OR("B")},$A{r},{OR("K")},"Delivered")',
            6: f'=COUNTIFS({OR("B")},$A{r},{OR("K")},"Returned")',
            7: f'=COUNTIFS({OR("B")},$A{r},{OR("K")},"Cancelled")',
            8: f'=COUNTIFS({OR("B")},$A{r},{OR("K")},"In Process")',
            9: f"=IFERROR(F{r}/(E{r}+F{r}),0)",
            10: f"=IFERROR(G{r}/B{r},0)",
            11: f'=SUMIFS({IR("F")},{IR("C")},$A{r})',
            12: f'=SUMIFS({IR("G")},{IR("C")},$A{r})',
            13: f'=SUMIFS({IR("H")},{IR("C")},$A{r})',
            14: f"=K{r}+L{r}+M{r}",
            15: f'=SUMIFS({IR("J")},{IR("C")},$A{r})',
            16: f'=SUMIFS({IR("K")},{IR("C")},$A{r})',
            17: f'=SUMIFS({IR("L")},{IR("C")},$A{r})',
        }
        for c, v in f.items():
            x = wsO.cell(row=r, column=c, value=v); x.font = _f()
            x.number_format = PCT if c in (9, 10) else NUM
    rt = r0 + nm
    wsO.cell(row=rt, column=1, value="TOTAL").font = _f(True)
    for c in range(2, 18):
        L_ = cl(c)
        if c == 9:
            v = f"=IFERROR(F{rt}/(E{rt}+F{rt}),0)"
        elif c == 10:
            v = f"=IFERROR(G{rt}/B{rt},0)"
        else:
            v = f"=SUM({L_}{r0}:{L_}{rt - 1})"
        x = wsO.cell(row=rt, column=c, value=v); x.font = _f(True); x.fill = TOT_FILL
        x.number_format = PCT if c in (9, 10) else NUM
    wsO.cell(row=rt, column=1).fill = TOT_FILL
    wsO.cell(row=rt + 1, column=1,
             value="Note: Net receivable here covers only invoice-linked items. Un-linked items (GST release lumps, ZK charges) "
                   "are in the reconciliation below.").font = _f(italic=True, color="808080", size=9)

    # status-wise table
    rs = rt + 4
    wsO.cell(row=rs - 1, column=1, value="Order status break-up (# lines)").font = _f(True, size=12)
    statuses = sorted(O["Order Status"].dropna().unique(), key=lambda s: (list(STATUS_GROUP).index(s) if s in STATUS_GROUP else 99))
    _hdr(wsO, rs, 1, ["Order Month"] + statuses + ["Total"])
    wsO.row_dimensions[rs].height = 45
    for i, m in enumerate(months):
        r = rs + 1 + i
        wsO.cell(row=r, column=1, value=m).font = _f(True)
        for j, s in enumerate(statuses):
            x = wsO.cell(row=r, column=2 + j, value=f'=COUNTIFS({OR("B")},$A{r},{OR("J")},{cl(2 + j)}${rs})')
            x.font = _f(); x.number_format = NUM
        x = wsO.cell(row=r, column=2 + len(statuses), value=f"=SUM(B{r}:{cl(1 + len(statuses))}{r})")
        x.font = _f(True); x.number_format = NUM
    r = rs + 1 + nm
    wsO.cell(row=r, column=1, value="TOTAL").font = _f(True)
    for j in range(len(statuses) + 1):
        c = 2 + j
        x = wsO.cell(row=r, column=c, value=f"=SUM({cl(c)}{rs + 1}:{cl(c)}{r - 1})")
        x.font = _f(True); x.fill = TOT_FILL; x.number_format = NUM
    wsO.cell(row=r, column=1).fill = TOT_FILL

    # reconciliation
    rr = r + 3
    wsO.cell(row=rr - 1, column=1, value="Reconciliation: invoice-linked vs full ledger").font = _f(True, size=12)
    rec = [
        ("Net receivable - invoice-linked (above)", f"=N{rt}"),
        ("Add: ZK charges (unlinked)", f'=SUMIFS({LR("J")},{LR("C")},"Charge - Order Cancel")+SUMIFS({LR("J")},{LR("C")},"Charge - RVP Slab")'
                                      f'+SUMIFS({LR("J")},{LR("C")},"Charge - Marketing (TOT)")+SUMIFS({LR("J")},{LR("C")},"Charge - Other")'),
        ("Add: GST/other items not linked to an invoice",
         f'=SUMIFS({LR("J")},{LR("C")},"GST Held by AJIO",{LR("E")},"")+SUMIFS({LR("J")},{LR("C")},"GST Released by AJIO",{LR("E")},"")'
         f'+SUMIFS({LR("J")},{LR("C")},"Sales Invoice",{LR("E")},"")+SUMIFS({LR("J")},{LR("C")},"Return / Credit Note",{LR("E")},"")'),
        ("Less: payments received (KP)", f'=-SUMIFS({LR("I")},{LR("C")},"Payment (Bank)")'),
        ("Closing balance per ledger (AJIO owes us)", None),
        ("Ledger total (-SUM of Amount)", f'=-SUM({LR("I")})'),
        ("Difference (should be 0)", None),
    ]
    for k, (lab, fx) in enumerate(rec):
        rw = rr + k
        wsO.cell(row=rw, column=1, value=lab).font = _f(k in (4, 6))
        if lab.startswith("Closing balance"):
            fx = f"=SUM(D{rr}:D{rr + 3})"
        if lab.startswith("Difference"):
            fx = f"=ROUND(D{rr + 4}-D{rr + 5},2)"
        x = wsO.cell(row=rw, column=4, value=fx); x.font = _f(k in (4, 6)); x.number_format = NUM2
    wsO.column_dimensions["A"].width = 44

    # =============================================================== Pending_Payments
    wp = wb.create_sheet("Pending_Payments", 2)
    wp.sheet_view.showGridLines = False
    wp["A1"] = "PAYMENT PENDING - as on"; wp["A1"].font = _f(True, size=14)
    wp["C1"] = datetime.combine(as_of, datetime.min.time()); wp["C1"].number_format = DATEF
    wp["C1"].font = _f(True, "0000FF"); wp["C1"].fill = INP_FILL
    wp["A2"] = "Change the yellow date to re-age the pending amounts (settlement status itself is fixed at build time)."
    wp["A2"].font = _f(italic=True, color="595959")
    wp.column_dimensions["A"].width = 46
    for c in "BCDE": wp.column_dimensions[c].width = 18

    wp["A4"] = "1. Pending by document type"; wp["A4"].font = _f(True, size=12)
    _hdr(wp, 5, 1, ["Category", "Pending (open)", "In process (clearing after as-of)", "Total owed by AJIO"])
    wp.row_dimensions[5].height = 32
    cats = ["Sales Invoice", "Return / Credit Note", "GST Held by AJIO", "GST Released by AJIO",
            "Charge - Order Cancel", "Charge - RVP Slab", "Charge - Marketing (TOT)", "Charge - Other",
            "Payment (Bank)", "Clearing (nets to 0)"]
    for k, cat in enumerate(cats):
        r = 6 + k
        wp.cell(row=r, column=1, value=cat).font = _f()
        wp.cell(row=r, column=2, value=f'=SUMIFS({LR("J")},{LR("C")},$A{r},{LR("O")},"Pending")')
        wp.cell(row=r, column=3, value=f'=SUMIFS({LR("J")},{LR("C")},$A{r},{LR("O")},"In Process")')
        wp.cell(row=r, column=4, value=f"=B{r}+C{r}")
        for c in (2, 3, 4):
            wp.cell(row=r, column=c).number_format = NUM; wp.cell(row=r, column=c).font = _f()
    rT = 6 + len(cats)
    wp.cell(row=rT, column=1, value="TOTAL PENDING").font = _f(True)
    for c in (2, 3, 4):
        x = wp.cell(row=rT, column=c, value=f"=SUM({cl(c)}6:{cl(c)}{rT - 1})")
        x.font = _f(True); x.fill = TOT_FILL; x.number_format = NUM
    wp.cell(row=rT, column=1).fill = TOT_FILL
    wp.cell(row=rT + 1, column=1, value="Check vs ledger total (should be 0)").font = _f(italic=True, color="C00000")
    x = wp.cell(row=rT + 1, column=4, value=f'=ROUND(D{rT}+SUM({LR("I")}),2)'); x.number_format = NUM2; x.font = _f(True, "C00000")

    ra = rT + 4
    wp.cell(row=ra - 1, column=1, value="2. Ageing of OPEN items (by due date, net of returns / GST)").font = _f(True, size=12)
    _hdr(wp, ra, 1, ["Bucket", "Net amount", "% of open"])
    A_ = "$C$1"
    base = f'{LR("J")},{LR("O")},"Pending"'
    buckets = [
        ("Overdue (due on/before as-on date)", f'=SUMIFS({base},{LR("K")},"<="&{A_})'),
        ("Due in 1-7 days", f'=SUMIFS({base},{LR("K")},">"&{A_},{LR("K")},"<="&({A_}+7))'),
        ("Due in 8-15 days", f'=SUMIFS({base},{LR("K")},">"&({A_}+7),{LR("K")},"<="&({A_}+15))'),
        ("Due in 16-30 days", f'=SUMIFS({base},{LR("K")},">"&({A_}+15),{LR("K")},"<="&({A_}+30))'),
        ("Due after 30 days", f'=SUMIFS({base},{LR("K")},">"&({A_}+30))'),
    ]
    for k, (lab, fx) in enumerate(buckets):
        r = ra + 1 + k
        wp.cell(row=r, column=1, value=lab).font = _f()
        x = wp.cell(row=r, column=2, value=fx); x.number_format = NUM; x.font = _f()
        y = wp.cell(row=r, column=3, value=f"=IFERROR(B{r}/B${ra + 1 + len(buckets)},0)"); y.number_format = PCT; y.font = _f()
    r = ra + 1 + len(buckets)
    wp.cell(row=r, column=1, value="TOTAL OPEN").font = _f(True)
    x = wp.cell(row=r, column=2, value=f"=SUM(B{ra + 1}:B{r - 1})"); x.font = _f(True); x.number_format = NUM; x.fill = TOT_FILL
    wp.cell(row=r, column=1).fill = TOT_FILL

    rb = r + 3
    wp.cell(row=rb - 1, column=1, value="3. Open items - ledger due status / payment block").font = _f(True, size=12)
    _hdr(wp, rb, 1, ["Status", "Net amount"])
    for k, (lab, fx) in enumerate([
        ("OVER_DUE (as flagged in ledger)", f'=SUMIFS({base},{LR("L")},"OVER_DUE")'),
        ("DUE_LATER", f'=SUMIFS({base},{LR("L")},"DUE_LATER")'),
        ("of which: payment-blocked (GST hold, block 'G')", f'=SUMIFS({base},{LR("Q")},"G")'),
    ]):
        wp.cell(row=rb + 1 + k, column=1, value=lab).font = _f()
        x = wp.cell(row=rb + 1 + k, column=2, value=fx); x.number_format = NUM; x.font = _f()

    # =============================================================== helper refs
    OSR = lambda col: f"Order_Settlement!${col}$6:${col}${nI + 5}"
    SKR = lambda col: f"SKU_Analysis!${col}$6:${col}${nS + 5}"
    ASOF = "Pending_Payments!$C$1"
    skus = P["sku"]            # pandas sku table (sorted by order lines desc)
    nS = len(skus)
    pool_mkt = (f'SUMIFS({LR("J")},{LR("C")},"Charge - Marketing (TOT)")+SUMIFS({LR("J")},{LR("C")},"Charge - Other")')
    pool_rvp = f'SUMIFS({LR("J")},{LR("C")},"Charge - RVP Slab")'
    pool_can = f'SUMIFS({LR("J")},{LR("C")},"Charge - Order Cancel")'

    # =============================================================== Order_Settlement
    wz = wb.create_sheet("Order_Settlement")
    wz.sheet_view.showGridLines = False
    wz["A1"] = "ORDER-WISE SETTLEMENT - har invoice/order me kya kata aur final kya mila"
    wz["A1"].font = _f(True, size=14)
    wz["A2"] = "AJIO charge pools (ledger):"; wz["A2"].font = _f(True)
    wz["B2"] = "Mkt/TOT + other"; wz["C2"] = "=" + pool_mkt
    wz["D2"] = "RVP slab"; wz["E2"] = "=" + pool_rvp
    wz["F2"] = "Order cancel"; wz["G2"] = "=" + pool_can
    wz["A3"] = "Allocation base (denominator):"; wz["A3"].font = _f(True)
    wz["B3"] = "Total invoice amt"; wz["C3"] = f"=SUM(H6:H{nI + 5})"
    wz["D3"] = "Total return value"; wz["E3"] = f"=-SUM(I6:I{nI + 5})"
    wz["F3"] = "Return value (Cancelled grp)"; wz["G3"] = f'=-SUMIFS(I6:I{nI + 5},Z6:Z{nI + 5},"Cancelled")'
    for a in ["C2", "E2", "G2", "C3", "E3", "G3"]:
        wz[a].number_format = NUM; wz[a].font = _f(True)
    for a in ["B2", "D2", "F2", "B3", "D3", "F3"]:
        wz[a].font = _f(italic=True, color="595959", size=9)
    wz["I2"] = ("Note: ZK charges AJIO order-wise nahi deta. L/M/N columns = pool ko invoice value / return value ke hisaab se "
                "baant kar ESTIMATE (total ledger se tally karta hai).")
    wz["I2"].font = _f(italic=True, color="C00000", size=9)
    oh = [("Order Date", 12), ("Invoice No", 12), ("Channel Order Id", 16), ("SKU", 22), ("Units", 7),
          ("Order Status", 20), ("Invoice Date", 12), ("Invoice Amount (AJIO ne diya)", 14),
          ("Return / Cancel credit (kata)", 14), ("GST retention net (hold - release)", 14),
          ("Net after returns & GST hold", 14), ("Est. Marketing/TOT charge", 13), ("Est. RVP slab charge", 13),
          ("Est. Cancel charge", 13), ("FINAL NET (sab deduction ke baad)", 15), ("Received so far (cleared)", 14),
          ("Pending (open)", 13), ("In process (clearing after as-on)", 14), ("Settlement Status", 24),
          ("Days since invoice (pending)", 11), ("Next due date", 12), ("Days overdue", 9),
          ("Net revenue ex-GST", 13), ("COGS (net units)", 12), ("Est. NET PROFIT", 13), ("Status Group", 11)]
    _hdr(wz, 5, 1, [h for h, _ in oh], [w for _, w in oh])
    wz.row_dimensions[5].height = 58
    for i in range(nI):
        r = 6 + i; d = 2 + i
        F = {
            "A": f'=IF(Data_Invoices!O{d}="","",Data_Invoices!O{d})',
            "B": f"=Data_Invoices!A{d}", "C": f"=Data_Invoices!P{d}", "D": f"=Data_Invoices!Q{d}",
            "E": f"=Data_Invoices!R{d}", "F": f"=Data_Invoices!S{d}",
            "G": f'=IF(Data_Invoices!T{d}="","",Data_Invoices!T{d})',
            "H": f"=Data_Invoices!F{d}", "I": f"=Data_Invoices!G{d}", "J": f"=Data_Invoices!H{d}",
            "K": f"=H{r}+I{r}+J{r}",
            "L": f"=IFERROR($C$2*H{r}/$C$3,0)",
            "M": f"=IFERROR($E$2*(-I{r})/$E$3,0)",
            "N": f'=IFERROR($G$2*IF(Z{r}="Cancelled",-I{r},0)/$G$3,0)',
            "O": f"=K{r}+L{r}+M{r}+N{r}",
            "P": f"=Data_Invoices!J{d}", "Q": f"=Data_Invoices!K{d}", "R": f"=Data_Invoices!L{d}",
            "S": (f'=IF(Q{r}>0.5,"Payment Pending",IF(Q{r}<-0.5,"Return deduction pending",'
                  f'IF(ABS(R{r})>0.5,"Settlement in process",IF(H{r}+I{r}<0.5,"Returned / Nil","Paid / Settled"))))'),
            "T": f'=IF(AND(Q{r}>0.5,G{r}<>""),{ASOF}-G{r},"")',
            "U": f'=IF(Data_Invoices!U{d}="","",Data_Invoices!U{d})',
            "V": f'=IF(AND(Q{r}>0.5,U{r}<>""),MAX(0,{ASOF}-U{r}),"")',
            "W": f"=(H{r}+I{r})*(1-Data_Invoices!V{d})",
            "X": f"=IFERROR(Data_Invoices!N{d}*(H{r}+I{r})/H{r},0)",
            "Y": f"=W{r}-X{r}+L{r}+M{r}+N{r}",
            "Z": f"=Data_Invoices!E{d}",
        }
        for col, fx in F.items():
            c_ = wz[f"{col}{r}"]; c_.value = fx; c_.font = _f(col in "O")
            if col in "AGU": c_.number_format = DATEF
            elif col in "HIJKLMNOPQRWXY": c_.number_format = NUM2
            elif col in "TV": c_.number_format = "0"
    wz.freeze_panes = "E6"
    wz.auto_filter.ref = f"A5:Z{nI + 5}"
    tr = nI + 6
    wz.cell(row=tr, column=1, value="TOTAL").font = _f(True)
    for col in "EHIJKLMNOPQRWXY":
        c_ = wz[f"{col}{tr}"]; c_.value = f"=SUM({col}6:{col}{nI + 5})"; c_.font = _f(True); c_.fill = TOT_FILL
        c_.number_format = NUM
    wz.cell(row=tr + 1, column=1, value="Check: Est. net profit vs Monthly_PnL (other expenses ke bina)").font = _f(italic=True, color="C00000")
    wz[f"Y{tr + 1}"] = f"=ROUND(Y{tr}-(Monthly_PnL!{cl(tot_c)}{R['gp']}+Monthly_PnL!{cl(tot_c)}{R['chT']}),0)"
    wz[f"Y{tr + 1}"].font = _f(True, "C00000")

    # =============================================================== SKU_Analysis
    wk = wb.create_sheet("SKU_Analysis")
    wk.sheet_view.showGridLines = False
    wk["A1"] = "SKU ANALYSIS - kaun sa SKU kitna order, return aur profit de raha hai"; wk["A1"].font = _f(True, size=14)
    wk["A2"] = "AJIO charge pools:"; wk["A2"].font = _f(True)
    wk["B2"] = "Mkt/TOT + other"; wk["C2"] = "=" + pool_mkt
    wk["D2"] = "RVP slab"; wk["E2"] = "=" + pool_rvp
    wk["F2"] = "Order cancel"; wk["G2"] = "=" + pool_can
    wk["A3"] = "Allocation base:"; wk["A3"].font = _f(True)
    wk["B3"] = "Total gross billed"; wk["C3"] = f"=SUM(I6:I{nS + 5})"
    wk["D3"] = "Total returned value"; wk["E3"] = f"=SUM(J6:J{nS + 5})"
    wk["F3"] = "Returned value (Cancelled grp)"; wk["G3"] = f'=SUMIFS({OR("W")},{OR("K")},"Cancelled")'
    for a in ["C2", "E2", "G2", "C3", "E3", "G3"]:
        wk[a].number_format = NUM; wk[a].font = _f(True)
    for a in ["B2", "D2", "F2", "B3", "D3", "F3"]:
        wk[a].font = _f(italic=True, color="595959", size=9)
    wk["I2"] = "Charges SKU me estimate se baante gaye hain (TOT = billed value, RVP/Cancel = returned value ke hisaab se)."
    wk["I2"].font = _f(italic=True, color="C00000", size=9)
    kh = [("SKU", 22), ("Category", 16), ("Order lines (#)", 9), ("Units", 7), ("Delivered (#)", 9), ("Returned (#)", 9),
          ("Cancelled / RTO (#)", 10), ("In process (#)", 9), ("Gross billed", 13), ("Returned value", 13),
          ("Net sales incl GST", 13), ("Net revenue ex-GST", 13), ("COGS", 12), ("Gross profit", 12),
          ("Est. AJIO charges", 12), ("NET PROFIT", 13), ("Net margin %", 9), ("Return % (value)", 9),
          ("Avg price / unit", 10), ("Rank by orders", 8), ("Rank by profit", 8), ("Verdict", 14)]
    _hdr(wk, 5, 1, [h for h, _ in kh], [w for _, w in kh])
    wk.row_dimensions[5].height = 45
    e5 = nS + 5
    for i, row in enumerate(skus.itertuples(index=False)):
        r = 6 + i
        sk = wk[f"A{r}"]; sk.value = row.sku; sk.font = _f(True)
        wk[f"B{r}"] = row.category
        F = {
            "C": f'=COUNTIFS({OR("E")},$A{r})', "D": f'=SUMIFS({OR("G")},{OR("E")},$A{r})',
            "E": f'=COUNTIFS({OR("E")},$A{r},{OR("K")},"Delivered")',
            "F": f'=COUNTIFS({OR("E")},$A{r},{OR("K")},"Returned")',
            "G": f'=COUNTIFS({OR("E")},$A{r},{OR("K")},"Cancelled")',
            "H": f'=COUNTIFS({OR("E")},$A{r},{OR("K")},"In Process")',
            "I": f'=SUMIFS({OR("V")},{OR("E")},$A{r})', "J": f'=SUMIFS({OR("W")},{OR("E")},$A{r})',
            "K": f'=SUMIFS({OR("X")},{OR("E")},$A{r})', "L": f'=SUMIFS({OR("Y")},{OR("E")},$A{r})',
            "M": f'=SUMIFS({OR("Z")},{OR("E")},$A{r})', "N": f"=L{r}-M{r}",
            "O": (f'=IFERROR($C$2*I{r}/$C$3,0)+IFERROR($E$2*J{r}/$E$3,0)'
                  f'+IFERROR($G$2*SUMIFS({OR("W")},{OR("E")},$A{r},{OR("K")},"Cancelled")/$G$3,0)'),
            "P": f"=N{r}+O{r}", "Q": f"=IFERROR(P{r}/L{r},0)", "R": f"=IFERROR(J{r}/I{r},0)",
            "S": f'=IFERROR(SUMIFS({OR("H")},{OR("E")},$A{r})/D{r},0)',
            "T": f"=RANK(C{r},$C$6:$C${e5})", "U": f"=RANK(P{r},$P$6:$P${e5})",
            "V": (f'=IF(C{r}<Action_Plan!$C$4,"Low data",IF(P{r}<0,"LOSS",IF(R{r}>=Action_Plan!$C$5,"HIGH RETURN",'
                  f'IF(AND(R{r}<=Action_Plan!$C$6,Q{r}>=Action_Plan!$C$7),"SCALE","MONITOR"))))'),
        }
        for col, fx in F.items():
            c_ = wk[f"{col}{r}"]; c_.value = fx; c_.font = _f(col == "P")
            c_.number_format = PCT if col in "QR" else ("0" if col in "TU" else NUM)
        wk[f"B{r}"].font = _f()
    wk.freeze_panes = "B6"
    wk.auto_filter.ref = f"A5:V{e5}"
    tr = e5 + 1
    wk.cell(row=tr, column=1, value="TOTAL").font = _f(True)
    for col in "CDEFGHIJKLMNOP":
        c_ = wk[f"{col}{tr}"]; c_.value = f"=SUM({col}6:{col}{e5})"; c_.font = _f(True); c_.fill = TOT_FILL; c_.number_format = NUM
    wk.cell(row=tr + 1, column=1, value="Check: net profit vs Monthly_PnL (should be ~0)").font = _f(italic=True, color="C00000")
    wk[f"P{tr + 1}"] = f"=ROUND(P{tr}-(Monthly_PnL!{cl(tot_c)}{R['gp']}+Monthly_PnL!{cl(tot_c)}{R['chT']}),0)"
    wk[f"P{tr + 1}"].font = _f(True, "C00000")

    # =============================================================== Action_Plan
    wa = wb.create_sheet("Action_Plan")
    wa.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJ", [6, 22, 22, 62, 68, 16, 14, 14, 14, 14]):
        wa.column_dimensions[col].width = w
    wa["A1"] = "ACTION PLAN - abhi kya karna hai (live numbers)"; wa["A1"].font = _f(True, size=14)
    wa["A2"] = "Saare numbers workbook ke data se formula se aate hain. Yellow settings badlo to verdict / alerts badal jayenge."
    wa["A2"].font = _f(italic=True, color="595959")
    sets = [(4, "Minimum order lines (SKU judge karne ke liye)", 10, "0"),
            (5, "HIGH RETURN threshold (value %)", 0.5, "0%"),
            (6, "SCALE: maximum return %", 0.4, "0%"),
            (7, "SCALE: minimum net margin %", 0.15, "0%"),
            (8, "Purana pending alert (days since invoice)", 30, "0")]
    wa["A3"] = "SETTINGS"; wa["A3"].font = _f(True)
    for rr_, lab, val, fm in sets:
        wa.cell(row=rr_, column=1, value=lab).font = _f()
        c_ = wa.cell(row=rr_, column=3, value=val); c_.fill = INP_FILL; c_.font = _f(True, "0000FF"); c_.number_format = fm
    wa["A9"] = "As-on date"; wa["A9"].font = _f()
    wa["C9"] = f"={ASOF}"; wa["C9"].number_format = DATEF; wa["C9"].font = _f(True)

    def sec(row, title):
        for c_ in range(1, 11):
            wa.cell(row=row, column=c_).fill = SEC_FILL
        wa.cell(row=row, column=1, value=title).font = _f(True, size=12)

    def wrap(cell):
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    # ---------- 1. checklist
    sec(11, "1.  IMMEDIATE ACTION CHECKLIST (priority wise)")
    _hdr(wa, 12, 1, ["#", "Priority", "Area", "Kya mila (live)", "Kya karna hai", "₹ at stake"])
    PT = f"Monthly_PnL!${cl(tot_c)}$"
    ov_cell = f"Pending_Payments!$B${ra + 1}"
    blk_cell = f"Pending_Payments!$B${rb + 3}"
    inproc_cell = f"Pending_Payments!$C${rT}"
    T = lambda x, f="#,##0": f'TEXT({x},"{f}")'
    rts_val = f'SUMIFS({OR("H")},{OR("J")},"Ready to ship")'
    gst_net = (f'(SUMIFS({LR("J")},{LR("C")},"GST Held by AJIO")'
               f'+SUMIFS({LR("J")},{LR("C")},"GST Released by AJIO"))')
    tot_chg = f'SUMIFS({LR("J")},{LR("C")},"Charge - Marketing (TOT)")'
    can_chg = f'SUMIFS({LR("J")},{LR("C")},"Charge - Order Cancel")'
    items = [
        ("HIGH", "Dispatch pending (RTS)",
         f'=COUNTIFS({OR("J")},"Ready to ship")&" order lines Ready-to-ship me pade hain (dispatch baaki), value ₹"&{T(rts_val)}&", sabse purana order "&TEXT(_xlfn.MINIFS({OR("A")},{OR("J")},"Ready to ship"),"dd-mmm")',
         "Aaj hi pack karke dispatch karo. Stock nahi hai to turant cancel karo - late dispatch/cancel par AJIO charge lagata hai. Inventory Updater roz chalao.",
         f"={rts_val}"),
        ("HIGH", "Overdue payment",
         f'="Due date nikal chuka payment ₹"&{T(ov_cell)}&" (ledger as-on date ke hisaab se)"',
         "AJIO vendor portal / KAM ko invoice-wise mail karo (list Section 2 me hai). Payment advice aur UTR maango.",
         f"={ov_cell}"),
        ("HIGH", "Purane pending invoices",
         f'=COUNTIFS({OSR("S")},"Payment Pending",{OSR("T")},">="&$C$8)&" invoices "&$C$8&"+ din se payment pending hain"',
         "Section 2 ki oldest-first list AJIO ko bhejo aur escalate karo. Settlement na aaye to invoice-wise dispute raise karo.",
         f'=SUMIFS({OSR("Q")},{OSR("S")},"Payment Pending",{OSR("T")},">="&$C$8)'),
        ("HIGH", "Return deductions pending",
         f'=COUNTIFS({OSR("S")},"Return deduction pending")&" invoices me return/cancel credit abhi adjust hona baaki hai (payment ke baad return aaya)"',
         "Ye paisa agle payment se katega - cash flow me pehle se minus rakho. Galat/damaged return ho to AJIO se claim lagao.",
         f'=-SUMIFS({OSR("Q")},{OSR("S")},"Return deduction pending")'),
        ("HIGH", "Return rate",
         f'="Sales ka "&{T(PT + str(R["retp"]), "0%")}&" value wapas aa raha hai. Total returns ₹"&{T("-" + PT + str(R["ret"]))}',
         "Section 4 ke high-return SKUs ka size chart, photo, color, fabric description sahi karo. QC aur packing check karo. Kharab SKU ki listing band karo.",
         f"=-{PT}{R['ret']}"),
        ("MED", "GST AJIO ke paas hold",
         f'="AJIO ne net ₹"&{T("-" + gst_net)}&" GST hold kiya hua hai, payment-blocked ₹"&{T(blk_cell)}',
         "GSTR-1 / 3B time par file karo, portal me invoices match karao, phir release ke liye AJIO ko request bhejo.",
         f"=-{gst_net}"),
        ("MED", "TOT marketing contribution",
         f'="TOT/marketing charge ₹"&{T("-" + tot_chg)}&" = "&{T("IFERROR(-" + tot_chg + "/" + PT + str(R["gross"]) + ",0)", "0.0%")}&" of gross sales"',
         "Kaun si scheme/discount opt-in hai check karo. Loss-making SKUs ko scheme se hatao ya price badhao.",
         f"=-{tot_chg}"),
        ("MED", "Order cancel charges",
         f'="Cancel charge ₹"&{T("-" + can_chg)}&" laga hai"',
         "Stock-out se cancel kam karo: inventory roz sync karo, low-stock SKU ko out-of-stock mark karo, packing time 24 ghante me rakho.",
         f"=-{can_chg}"),
        ("HIGH", "Loss-making SKUs",
         f'=IF(COUNTIF({SKR("V")},"LOSS")=0,"Koi SKU (min lines ke saath) loss me nahi - Section 3 me sabse kam profit wale SKUs hain",COUNTIF({SKR("V")},"LOSS")&" SKUs loss me chal rahe hain (charges ke baad)")',
         "Section 3 ke SKUs: price badhao (Pricing Calculator), cost negotiate karo, return kam karo, ya listing band karo.",
         f'=-SUMIFS({SKR("P")},{SKR("V")},"LOSS")'),
        ("MED", "SCALE SKUs",
         f'=COUNTIF({SKR("V")},"SCALE")&" SKUs SCALE zone me hain (kam return + achha margin)"',
         "Section 5 / 6 ke SKUs par ads chalao, rating-review improve karo (packing, thank-you card), stock ready rakho.",
         f'=SUMIFS({SKR("P")},{SKR("V")},"SCALE")'),
        ("LOW", "Estimated cost",
         f'=COUNTIF({OR("M")},"Estimated*")&" order lines ka purchase price system me 0 tha (SKU median lagaya)"',
         "Purchase price inventory/purchase system me bharo taaki profit exact aaye.",
         f'=SUMIFS({OR("N")},{OR("M")},"Estimated*")'),
        ("LOW", "Settlement in process",
         f'="₹"&{T(inproc_cell)}&" ka clearing document as-on date ke baad ka hai (payment run process me)"',
         "Agle ledger me KP (bank payment) entry check karo aur bank credit se reconcile karo.",
         f"={inproc_cell}"),
    ]
    for k, (pri, area, find, act, amt) in enumerate(items):
        r = 13 + k
        wa.cell(row=r, column=1, value=k + 1).font = _f()
        pc = wa.cell(row=r, column=2, value=pri)
        pc.font = _f(True, "C00000" if pri == "HIGH" else ("ED7D31" if pri == "MED" else "548235"))
        wa.cell(row=r, column=3, value=area).font = _f(True)
        wa.cell(row=r, column=4, value=find).font = _f()
        wa.cell(row=r, column=5, value=act).font = _f()
        ac = wa.cell(row=r, column=6, value=amt); ac.font = _f(True); ac.number_format = NUM
        for c_ in (3, 4, 5): wrap(wa.cell(row=r, column=c_))
        wa.row_dimensions[r].height = 48
    r = 13 + len(items) + 1

    # ---------- 2. payment follow-up
    sec(r, "2.  PAYMENT FOLLOW-UP - pending invoices ka ageing (invoice date se kitne din)"); r += 1
    _hdr(wa, r, 1, ["", "Bucket", "", "", "", "Pending ₹", "Invoices (#)"]); r += 1
    b0 = r
    for lab, lo, hi in [("0 - 7 din", 0, 7), ("8 - 15 din", 8, 15), ("16 - 30 din", 16, 30),
                        ("31 - 45 din", 31, 45), ("46+ din", 46, None)]:
        wa.cell(row=r, column=2, value=lab).font = _f()
        cond = f'{OSR("S")},"Payment Pending",{OSR("T")},">={lo}"' + (f',{OSR("T")},"<={hi}"' if hi is not None else "")
        c1_ = wa.cell(row=r, column=6, value=f"=SUMIFS({OSR('Q')},{cond})"); c1_.number_format = NUM; c1_.font = _f()
        c2_ = wa.cell(row=r, column=7, value=f"=COUNTIFS({cond})"); c2_.number_format = NUM; c2_.font = _f()
        r += 1
    wa.cell(row=r, column=2, value="TOTAL").font = _f(True)
    for col in (6, 7):
        c_ = wa.cell(row=r, column=col, value=f"=SUM({cl(col)}{b0}:{cl(col)}{r - 1})")
        c_.font = _f(True); c_.fill = TOT_FILL; c_.number_format = NUM
    r += 2
    wa.cell(row=r, column=1, value="Top 25 pending invoices (8+ din purane, amount ke hisaab se) - AJIO ko ye list bhejo").font = _f(True)
    r += 1
    _hdr(wa, r, 1, ["Rank", "Invoice No", "Order Id", "SKU", "Action", "Pending ₹", "Days since invoice",
                    "Next due date", "Days overdue", "Order date"]); r += 1
    old = P["oldest_pending"]
    for k, i in enumerate(old):
        s_ = 6 + i
        vals = [k + 1, f"=Order_Settlement!B{s_}", f"=Order_Settlement!C{s_}", f"=Order_Settlement!D{s_}",
                f'=IF(Order_Settlement!V{s_}>0,"OVERDUE - AJIO se turant follow-up","Due date ke baad follow-up; advice maango")',
                f"=Order_Settlement!Q{s_}", f"=Order_Settlement!T{s_}", f"=Order_Settlement!U{s_}",
                f"=Order_Settlement!V{s_}", f"=Order_Settlement!A{s_}"]
        for j, v in enumerate(vals, start=1):
            c_ = wa.cell(row=r, column=j, value=v); c_.font = _f()
            if j == 6: c_.number_format = NUM2
            if j in (8, 10): c_.number_format = DATEF
        r += 1
    r += 1

    # ---------- SKU lists
    def sku_list(title, idxs, kind):
        nonlocal r
        sec(r, title); r += 1
        _hdr(wa, r, 1, ["Rank", "SKU", "Category", "Kya mila (live)", "Kya karna hai", "Net profit ₹",
                        "Order lines", "Return %", "Net margin %", "Verdict"]); r += 1
        for k, i in enumerate(idxs):
            s_ = 6 + i
            if kind == "loss":
                act = (f'=IF(H{r}>=$C$5,"Return "&TEXT(H{r},"0%")&" bahut high: size chart/photo/QC check, ads band karo",'
                       f'IF(SKU_Analysis!N{s_}<0,"Selling price cost se kam: price badhao ya listing band karo",'
                       f'IF(F{r}<0,"Charges ke baad loss: discount/TOT scheme hatao, price review karo",'
                       f'"Margin patla ("&TEXT(I{r},"0%")&"): price badhao ya cost negotiate karo")))')
            elif kind == "ret":
                act = (f'=IF(J{r}="LOSS","Loss + high return: fix hone tak listing/ads pause karo",'
                       f'"Return "&TEXT(H{r},"0%")&": size chart/photo/fabric/QC theek karo, ads band rakho")')
            elif kind == "orders":
                act = (f'=IF(J{r}="LOSS","Pehle loss theek karo (price/cost) - ab ads mat chalao",'
                       f'IF(H{r}>=$C$5,"Pehle return kam karo (size/photo/quality), phir ads",'
                       f'"Ads badhao + rating/review improve karo + stock ready rakho"))')
            else:
                act = (f'=IF(J{r}="HIGH RETURN","Profit achha par return "&TEXT(H{r},"0%")&" high: pehle size/photo/QC fix karo, phir ads",'
                       f'"Profit machine: ads budget badhao, price hold karo, 15-20 din ka stock rakho, listing quality maintain karo")')
            vals = [k + 1, f"=SKU_Analysis!A{s_}", f"=SKU_Analysis!B{s_}",
                    f'=SKU_Analysis!C{s_}&" order lines, "&SKU_Analysis!D{s_}&" units, avg price ₹"&TEXT(SKU_Analysis!S{s_},"#,##0")',
                    act, f"=SKU_Analysis!P{s_}", f"=SKU_Analysis!C{s_}", f"=SKU_Analysis!R{s_}",
                    f"=SKU_Analysis!Q{s_}", f"=SKU_Analysis!V{s_}"]
            for j, v in enumerate(vals, start=1):
                c_ = wa.cell(row=r, column=j, value=v); c_.font = _f(j == 2)
                if j == 6: c_.number_format = NUM
                if j in (8, 9): c_.number_format = PCT
                if j in (4, 5): wrap(c_)
            wa.row_dimensions[r].height = 30
            r += 1
        r += 1

    sku_list("3.  LOSS / LOWEST-PROFIT SKUs (bottom 20, min lines ke saath) - pehle inhe theek karo", P["loss_idx"], "loss")
    sku_list("4.  HIGHEST RETURN SKUs (top 20, kam se kam min lines ke saath) - listing/quality fix", P["highret_idx"], "ret")
    sku_list("5.  TOP 20 SKUs by ORDERS - ads + rating se aur sale badhao", P["top_orders_idx"], "orders")
    sku_list("6.  TOP 20 SKUs by NET PROFIT - inhe scale karo", P["top_profit_idx"], "profit")

    sec(r, "7.  ROZ / HAFTE / MAHINE KA ROUTINE"); r += 1
    routine = [
        "ROZ: Ready-to-ship orders dispatch (cut-off se pehle) | stock update (Inventory Updater) | naye cancel/return ka reason note karo.",
        "HAFTE ME: Section 2 ki pending list AJIO ko bhejo | top-20 SKUs ka stock aur ads check | loss SKUs ka price/cost review.",
        "HAR MAHINE: naya ledger + order CSV upload karke ye workbook banao | GST hold release request | TOT/RVP charges ka audit.",
        "RATING: delivered orders par packing quality, size insert card, QC photo - low rating wale SKU ki wajah dekho (size/fit/colour).",
        "ADS: sirf SCALE verdict wale SKUs par; HIGH RETURN / LOSS par ads band; budget profit/order ke hisaab se.",
        "PRICE: Pricing Calculator me cost + return% + charges jodke selling price nikalo; loss SKU ka price badhao ya hatao.",
    ]
    for t in routine:
        c_ = wa.cell(row=r, column=1, value=t); c_.font = _f()
        r += 1
    wa.freeze_panes = "A4"

    # =============================================================== Notes
    wn = wb.create_sheet("Notes", 3)
    wn.column_dimensions["A"].width = 140
    notes = [
        ("HOW THIS WORKBOOK IS BUILT", True),
        ("Monthly_PnL / Order_Summary / Pending_Payments are 100% formulas (SUMIFS/COUNTIFS) on Data_Ledger, Data_Invoices, Data_Orders.", False),
        ("Data_* sheets are the cleaned uploads. Only helper columns (month, category, invoice link, cost, GST ratio) are prepared by the Python engine.", False),
        ("", False),
        ("LEDGER DOCUMENT TYPES", True),
        ("G4 = AJIO invoice to us (sale, GST-inclusive).  IC = credit note (return / cancellation).  KG = GST retention: positive = held, negative = released.", False),
        ("ZK = marketplace charges (order cancel, RVP slab, TOT marketing).  KP = outgoing bank payment to us.  AB = clearing entries that net to zero.", False),
        ("", False),
        ("KEY ASSUMPTIONS (please verify)", True),
        ("1. Revenue = invoice value less credit notes less GST. GST ratio = (CGST+SGST+IGST)/Total per invoice from order file.", False),
        ("2. COGS uses 'Calc Last Purchase Price' x Qty. Lines with cost 0 use the SKU median cost (marked 'Estimated' in Data_Orders). Returned units are assumed restocked at full cost (no damage write-off) - use the yellow Other-expenses row for write-offs.", False),
        ("3. GST held by AJIO (KG) is treated as a timing item (recoverable), NOT an expense. It sits inside payment pending.", False),
        ("4. Payment RECEIVED (cash view) = KP documents. Order_Summary 'Received' = items AJIO has already settled/cleared against each order (netted with returns).", False),
        ("5. 'In process' = items whose clearing document date is after the as-on date (payment run not yet visible as a KP in this file).", False),
        ("6. Opening balance before the first ledger date is assumed 0.", False),
        ("7. Orders without an invoice number (cancelled before shipping / ready-to-ship not yet invoiced) have no ledger impact.", False),
        ("8. Shipping, packaging, salary, ads, income tax are not in the source files - add them in the yellow Other-expenses row.", False),
        ("", False),
        ("NEW SHEETS", True),
        ("Order_Settlement: har invoice ke saamne invoice amount, return credit, GST hold, est. AJIO charges, FINAL NET, received/pending, days pending. AJIO ke ZK charges order-wise nahi aate - unhe invoice value / return value ke hisaab se baanta gaya hai (estimate, total ledger se tally).", False),
        ("SKU_Analysis: SKU-wise orders, return %, revenue, COGS, charges, net profit, verdict (LOSS / HIGH RETURN / SCALE / MONITOR). Return ratio invoice-level se line par lagaya gaya hai (multi-SKU invoice me approximate).", False),
        ("Action_Plan: live checklist + payment ageing + top/bottom SKU lists. Lists (kaun si row) build time par rank hoti hain; numbers live formulas hain. Thresholds yellow cells se badlo.", False),
        ("Data_Orders ka Order Date ab sirf date hai (time hata diya gaya).", False),
    ]
    for k, (t, b) in enumerate(notes, start=1):
        c = wn.cell(row=k, column=1, value=t); c.font = _f(b, size=11 if b else 10)
        c.alignment = Alignment(wrap_text=True, vertical="top")

    order = ["Monthly_PnL", "Action_Plan", "Order_Summary", "Order_Settlement", "SKU_Analysis",
             "Pending_Payments", "Notes", "Data_Orders", "Data_Invoices", "Data_Ledger"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 4:
        print("usage: python pnl_engine.py LEDGER.xlsx ORDERS.csv OUT.xlsx"); raise SystemExit
    led = read_ledger(sys.argv[1]); ords = read_orders(sys.argv[2])
    with open(sys.argv[3], "wb") as fh:
        fh.write(build_workbook(led, ords))
    print("saved", sys.argv[3])
