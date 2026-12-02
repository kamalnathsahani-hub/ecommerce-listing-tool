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
    for c in ["Delivery Date", "Return Date"]:
        O[c] = pd.to_datetime(O[c], format="%B %d, %Y %I:%M:%S %p", errors="coerce")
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
        tot=("Total", "sum"), gst=("GST Amt", "sum"), cost=("LineCost", "sum"))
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
    inv = inv.sort_values(["Invoice Month", "Invoice No"]).reset_index(drop=True)

    months = sorted(set(L["Doc Month"].dropna()) | set(O["Order Month"].dropna()))
    return dict(O=O, L=L, inv=inv, months=months, as_of=as_of)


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
                ("Invoice Cost (COGS)", 14)]
    di = pd.DataFrame({
        "a": inv["Invoice No"], "b": inv["Ledger DocNo"], "c": inv["Order Month"], "d": inv["Invoice Month"],
        "e": inv["Status Group"], "f": inv["Invoice Amount"], "g": inv["Return Credit"], "h": inv["GST Net"],
        "i": None, "j": inv["Cleared"], "k": inv["Pending"], "l": inv["In Process"], "m": None, "n": inv["Invoice Cost"]})
    _write_df(wi, di, inv_cols, {6: NUM2, 7: NUM2, 8: NUM2, 9: NUM2, 10: NUM2, 11: NUM2, 12: NUM2, 13: NUM2, 14: NUM2},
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
                ("Return Date", 14), ("Invoice in Ledger?", 11)]
    do = pd.DataFrame({
        "a": O["Order Date"], "b": O["Order Month"], "c": O["Channel Order Id"], "d": O["Invoice Number"],
        "e": O["Product Sku Code"], "f": O.get("Category Name"), "g": O["Qty"], "h": O["Total"], "i": O["GST Amt"],
        "j": O["Order Status"], "k": O["Status Group"], "l": O["Cost Used"], "m": O["Cost Source"], "n": None,
        "o": O.get("Order Type"), "p": O.get("Shipping Company"), "q": O["Delivery Date"], "r": O["Return Date"],
        "s": np.where(O["Invoice Number"].isin(inv_set), "Yes", "No")})
    _write_df(wo, do, ord_cols, {1: "dd-mmm-yyyy hh:mm", 8: NUM2, 9: NUM2, 12: NUM2, 14: NUM2, 17: DATEF, 18: DATEF},
              [w for _, w in ord_cols])
    for r in range(2, nO + 2):
        wo[f"N{r}"] = f"=G{r}*L{r}"; wo[f"N{r}"].font = _f(); wo[f"N{r}"].number_format = NUM2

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
    ]
    for k, (t, b) in enumerate(notes, start=1):
        c = wn.cell(row=k, column=1, value=t); c.font = _f(b, size=11 if b else 10)
        c.alignment = Alignment(wrap_text=True, vertical="top")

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
