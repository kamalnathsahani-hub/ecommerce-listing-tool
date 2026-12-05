import io
import re
import zipfile
import pandas as pd
from openpyxl.utils import get_column_letter

CHANNEL_DISPLAY_MAP = {
    "JBFASHION_MYNTRA": "Myntra (JB Fashion)",
    "FLIPKART_POSHAX": "Flipkart (Poshax)",
    "AJIO_VRATI_FASHION_PX": "Ajio PX (Vrati)",
    "AJIO_LERIYA_FASHION_AT": "Ajio AT (Leriya)",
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
    if "Meesho" in s:
        return "Meesho"
    if "Snapdeal" in s:
        return "Snapdeal"
    return s.strip() if s.strip() else "Other"


def clean_sku_val(val):
    s = str(val).strip().strip('"').strip("'").strip("`")
    s = re.sub(r'^"+|"+$', "", s)
    s = re.sub(r"^SKU:\s*", "", s, flags=re.IGNORECASE)
    return s.strip() if s.strip() and s.lower() != "nan" else "UNKNOWN_SKU"


def clean_order_item_id(val):
    s = str(val).strip().strip('"').strip("'").strip("`")
    s = re.sub(r"^OI:\s*", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\.0$", "", s)
    return s.strip()


def get_parent_style(sku):
    return re.sub(
        r"-(28|30|32|34|36|38|40|42|XS|S|M|L|XL|XXL|2XL|3XL|4XL)$",
        "",
        str(sku),
        flags=re.IGNORECASE,
    )


def norm_col_key(c):
    return re.sub(r"\s+", " ", str(c).replace("\n", " ").replace("\r", " ")).strip().lower()


def find_col(cols_norm, candidates):
    for cand in candidates:
        if cand in cols_norm:
            return cols_norm[cand]
    for cand in candidates:
        for k, orig in cols_norm.items():
            if cand in k:
                return orig
    return None


def get_return_action_plan(reason_str, ret_rate_pct):
    r = str(reason_str).lower()
    if any(k in r for k in ["small", "tight"]):
        return "Size Too Small: Size chart me +1 inch chest/waist update karein & 'Order 1 Size Up' likhein"
    if any(k in r for k in ["large", "loose", "big"]):
        return "Size Too Large: Garment measurements verify karein & Relaxed/Loose Fit mention karein"
    if any(k in r for k in ["different", "wrong", "incorrect"]):
        return "Wrong Product Sent: Warehouse barcode/SKU sticker mapping check karein & pack-scan mandatory karein"
    if any(k in r for k in ["quality", "fabric", "material", "stitch", "tear", "damage", "defect"]):
        return "Quality / Defect Issue: Supplier lot ka GSM/stitching QC check karein & damaged returns par SPF claim dalein"
    if any(k in r for k in ["color", "colour", "shade", "image", "look", "description"]):
        return "Color / Image Mismatch: True-color studio photos upload karein & fabric finish clear likhein"
    if any(k in r for k in ["mind", "longer needed", "better price", "late"]):
        return "Impulse / Late Delivery: Same-day dispatch (SLA) maintain karein taaki buyer cancellation/return kam ho"
    if "dispute" in r or "overdue" in r:
        return "Payment Disputed/Overdue: Seller portal par ticket raise karke POD/return proof attach karein"
    if ret_rate_pct >= 40:
        return "High Return Audit: Top return remarks check karke listing title, size chart aur packaging improve karein"
    return "Monitor: Return comments/settlement status track karein aur size chart accurate rakhein"


def safe_read_csv(raw_bytes):
    for enc in ["utf-8-sig", "utf-8", "cp1252", "latin1"]:
        try:
            text = raw_bytes.decode(enc)
            lines = text.splitlines()
            hdr_idx = 0
            for i, ln in enumerate(lines[:15]):
                low = ln.lower()
                if any(
                    k in low
                    for k in [
                        "order id",
                        "order item id",
                        "channel order id",
                        "channel code",
                        "sku",
                        "ad spend",
                        "campaign",
                        "bank settlement",
                    ]
                ):
                    hdr_idx = i
                    break
            return pd.read_csv(io.StringIO("\n".join(lines[hdr_idx:])), low_memory=False)
        except Exception:
            continue
    return pd.read_csv(io.BytesIO(raw_bytes), encoding_errors="replace", low_memory=False)


def parse_excel_smart(xl, sh_name):
    df0 = xl.parse(sh_name)
    cols_str = " ".join(str(c).lower() for c in df0.columns)
    if "unnamed" in cols_str and len(df0) > 0:
        for r in range(min(5, len(df0))):
            row_vals = [str(v).strip().lower() for v in df0.iloc[r].tolist()]
            if any(
                k in " ".join(row_vals)
                for k in ["order", "sku", "settlement", "seller", "campaign", "ad spend"]
            ):
                return xl.parse(sh_name, header=r + 1)
    return df0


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
                    raw_b = f.read()
                    if ilower.endswith(".csv"):
                        tables.append((inner, safe_read_csv(raw_b)))
                    elif ilower.endswith((".xlsx", ".xls")):
                        xl = pd.ExcelFile(io.BytesIO(raw_b))
                        for sh in xl.sheet_names:
                            tables.append((f"{inner}::{sh}", parse_excel_smart(xl, sh)))
    elif lower.endswith(".csv"):
        tables.append((fname, safe_read_csv(file_obj.getvalue())))
    elif lower.endswith((".xlsx", ".xls")):
        xl = pd.ExcelFile(io.BytesIO(file_obj.getvalue()))
        for sh in xl.sheet_names:
            tables.append((f"{fname}::{sh}", parse_excel_smart(xl, sh)))
    return tables


def add_month_columns(df):
    """Attach Order_Month_Key (YYYY-MM) and Order_Month_Label (Mon-YY) for side-by-side comparison."""
    df = df.copy()
    parsed = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    for col in ["Order_Date", "Delivery_Date", "Return_Date"]:
        if col in df.columns:
            cand = pd.to_datetime(df[col], errors="coerce", dayfirst=True)
            parsed = parsed.fillna(cand)
    df["Order_Month_Key"] = parsed.dt.strftime("%Y-%m").fillna("9999-99")
    df["Order_Month_Label"] = parsed.dt.strftime("%b-%y").fillna("Unspecified")
    return df


def detect_month_tag(df):
    if "Order_Date" not in df.columns:
        return "Report"
    parsed = pd.to_datetime(df["Order_Date"], errors="coerce", dayfirst=True).dropna()
    if parsed.empty:
        return "Report"
    months = parsed.dt.strftime("%b-%y").unique()
    if len(months) == 1:
        return months[0]
    return f"{parsed.min().strftime('%b-%y')}_to_{parsed.max().strftime('%b-%y')}"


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
