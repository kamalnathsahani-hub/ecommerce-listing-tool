import json
import os
from datetime import datetime
import numpy as np
import pandas as pd
import requests
import streamlit as st
from reco_engine.common import clean_sku_val, get_parent_style

_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
COST_MASTER_PATH = os.path.join(_ROOT_DIR, "data", "sku_cost_master.json")

APPS_SCRIPT_TEMPLATE = """// Google Sheet -> Extensions -> Apps Script me paste karein -> Deploy as Web App (Anyone)
function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SKU_Cost_Master") || SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return ContentService.createTextOutput(JSON.stringify({rows: []})).setMimeType(ContentService.MimeType.JSON);
  var hdr = data[0];
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    var obj = {};
    for (var j = 0; j < hdr.length; j++) obj[hdr[j]] = data[i][j];
    rows.push(obj);
  }
  return ContentService.createTextOutput(JSON.stringify({rows: rows})).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SKU_Cost_Master") || SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var data = sheet.getDataRange().getValues();
  if (data.length === 0) {
    sheet.appendRow(["SKU_Code", "Master_SKU", "Unit_Cost", "Marketplace", "Source", "Updated_At"]);
    data = sheet.getDataRange().getValues();
  }
  var rowMap = {};
  for (var i = 1; i < data.length; i++) {
    var k = String(data[i][0] || "").trim().toUpperCase();
    if (k) rowMap[k] = i + 1;
  }
  var items = body.rows || [];
  for (var m = 0; m < items.length; m++) {
    var it = items[m];
    var sku = String(it.SKU_Code || "").trim();
    if (!sku) continue;
    var vals = [sku, it.Master_SKU || "", Number(it.Unit_Cost || 0), it.Marketplace || "", it.Source || "", it.Updated_At || ""];
    var idx = rowMap[sku.toUpperCase()];
    if (idx) sheet.getRange(idx, 1, 1, 6).setValues([vals]);
    else {
      sheet.appendRow(vals);
      rowMap[sku.toUpperCase()] = sheet.getLastRow();
    }
  }
  return ContentService.createTextOutput(JSON.stringify({ok: true, count: items.length})).setMimeType(ContentService.MimeType.JSON);
}"""


def _get_gsheet_config() -> dict:
    webhook = st.session_state.get("gsheet_webhook_override", "").strip()
    sheet_url = st.session_state.get("gsheet_url_override", "").strip()
    sa_info = None
    try:
        if not webhook and "COST_SHEET_WEBHOOK_URL" in st.secrets:
            webhook = str(st.secrets["COST_SHEET_WEBHOOK_URL"]).strip()
        if not sheet_url and "COST_SHEET_URL" in st.secrets:
            sheet_url = str(st.secrets["COST_SHEET_URL"]).strip()
        if "gcp_service_account" in st.secrets:
            sa_info = dict(st.secrets["gcp_service_account"])
    except Exception:
        pass
    return {"webhook_url": webhook, "sheet_url": sheet_url, "sa_info": sa_info}


def get_gsheet_status() -> tuple[str, str]:
    cfg = _get_gsheet_config()
    if cfg["webhook_url"]:
        return "webhook", "🟢 Google Sheet Connected (Apps Script)"
    if cfg["sa_info"] and cfg["sheet_url"]:
        return "gspread", "🟢 Google Sheet Connected (Service Account)"
    return "local", "🟡 Local Mode (Google Sheet Not Connected)"


def _load_local_records() -> dict:
    if not os.path.exists(COST_MASTER_PATH):
        return {}
    try:
        with open(COST_MASTER_PATH, "r", encoding="utf-8") as f:
            raw = json.load(f)
        out = {}
        if isinstance(raw, dict):
            for k, v in raw.items():
                ck = clean_sku_val(k)
                if isinstance(v, dict):
                    uc = float(v.get("Unit_Cost", 0) or 0)
                    if uc > 0:
                        out[ck] = {
                            "SKU_Code": ck,
                            "Master_SKU": str(v.get("Master_SKU") or get_parent_style(ck)),
                            "Unit_Cost": round(uc, 2),
                            "Marketplace": str(v.get("Marketplace") or ""),
                            "Source": str(v.get("Source") or ""),
                            "Updated_At": str(v.get("Updated_At") or ""),
                        }
                else:
                    uc = float(v or 0)
                    if uc > 0:
                        out[ck] = {
                            "SKU_Code": ck,
                            "Master_SKU": get_parent_style(ck),
                            "Unit_Cost": round(uc, 2),
                            "Marketplace": "",
                            "Source": "LOCAL",
                            "Updated_At": "",
                        }
        return out
    except Exception:
        return {}


def _save_local_records(records: dict) -> None:
    os.makedirs(os.path.dirname(COST_MASTER_PATH), exist_ok=True)
    with open(COST_MASTER_PATH, "w", encoding="utf-8") as f:
        json.dump(dict(sorted(records.items())), f, indent=2)


def _fetch_gsheet_records() -> dict:
    cfg = _get_gsheet_config()
    out = {}
    if cfg["webhook_url"]:
        try:
            r = requests.get(cfg["webhook_url"], timeout=15)
            if r.ok:
                data = r.json()
                for row in data.get("rows", []):
                    ck = clean_sku_val(row.get("SKU_Code", ""))
                    try:
                        uc = float(row.get("Unit_Cost", 0) or 0)
                    except (TypeError, ValueError):
                        uc = 0.0
                    if ck and ck != "UNKNOWN_SKU" and uc > 0:
                        out[ck] = {
                            "SKU_Code": ck,
                            "Master_SKU": str(row.get("Master_SKU") or get_parent_style(ck)),
                            "Unit_Cost": round(uc, 2),
                            "Marketplace": str(row.get("Marketplace") or ""),
                            "Source": str(row.get("Source") or "GSHEET"),
                            "Updated_At": str(row.get("Updated_At") or ""),
                        }
        except Exception:
            pass
    elif cfg["sa_info"] and cfg["sheet_url"]:
        try:
            import gspread
            from google.oauth2.service_account import Credentials

            scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
            creds = Credentials.from_service_account_info(cfg["sa_info"], scopes=scopes)
            gc = gspread.authorize(creds)
            sh = gc.open_by_url(cfg["sheet_url"])
            ws = sh.worksheet("SKU_Cost_Master") if "SKU_Cost_Master" in [w.title for w in sh.worksheets()] else sh.get_worksheet(0)
            for row in ws.get_all_records():
                ck = clean_sku_val(row.get("SKU_Code", ""))
                try:
                    uc = float(row.get("Unit_Cost", 0) or 0)
                except (TypeError, ValueError):
                    uc = 0.0
                if ck and ck != "UNKNOWN_SKU" and uc > 0:
                    out[ck] = {
                        "SKU_Code": ck,
                        "Master_SKU": str(row.get("Master_SKU") or get_parent_style(ck)),
                        "Unit_Cost": round(uc, 2),
                        "Marketplace": str(row.get("Marketplace") or ""),
                        "Source": str(row.get("Source") or "GSHEET"),
                        "Updated_At": str(row.get("Updated_At") or ""),
                    }
        except Exception:
            pass
    return out


def _push_gsheet_records(items: list[dict]) -> tuple[bool, str]:
    if not items:
        return True, "No new items"
    cfg = _get_gsheet_config()
    if cfg["webhook_url"]:
        try:
            r = requests.post(cfg["webhook_url"], json={"rows": items}, timeout=25)
            if r.ok:
                return True, f"Synced {len(items)} SKUs to Google Sheet"
            return False, f"Webhook HTTP {r.status_code}"
        except Exception as e:
            return False, f"Webhook error: {e}"
    elif cfg["sa_info"] and cfg["sheet_url"]:
        try:
            import gspread
            from google.oauth2.service_account import Credentials

            scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
            creds = Credentials.from_service_account_info(cfg["sa_info"], scopes=scopes)
            gc = gspread.authorize(creds)
            sh = gc.open_by_url(cfg["sheet_url"])
            titles = [w.title for w in sh.worksheets()]
            ws = sh.worksheet("SKU_Cost_Master") if "SKU_Cost_Master" in titles else sh.add_worksheet("SKU_Cost_Master", rows=2000, cols=6)
            existing_vals = ws.get_all_values()
            if not existing_vals:
                ws.append_row(["SKU_Code", "Master_SKU", "Unit_Cost", "Marketplace", "Source", "Updated_At"])
                existing_vals = ws.get_all_values()
            row_map = {str(r[0]).strip().upper(): idx for idx, r in enumerate(existing_vals[1:], start=2) if r and str(r[0]).strip()}
            new_rows = []
            for it in items:
                sku = str(it["SKU_Code"]).strip()
                vals = [sku, it.get("Master_SKU", ""), float(it.get("Unit_Cost", 0)), it.get("Marketplace", ""), it.get("Source", ""), it.get("Updated_At", "")]
                if sku.upper() in row_map:
                    ws.update(f"A{row_map[sku.upper()]}:F{row_map[sku.upper()]}", [vals])
                else:
                    new_rows.append(vals)
            if new_rows:
                ws.append_rows(new_rows)
            return True, f"Synced {len(items)} SKUs to Google Sheet"
        except Exception as e:
            return False, f"gspread error: {e}"
    return False, "Google Sheet not configured"


def load_cost_master(force_remote: bool = False) -> dict:
    """Load merged SKU cost records (Local + Google Sheet)."""
    records = _load_local_records()
    mode, _ = get_gsheet_status()
    if mode != "local":
        if force_remote or "gsheet_cost_cache" not in st.session_state:
            st.session_state["gsheet_cost_cache"] = _fetch_gsheet_records()
        remote = st.session_state.get("gsheet_cost_cache", {})
        records.update(remote)
    return records


def save_cost_master(new_costs: dict, source: str = "MANUAL") -> tuple[int, str]:
    """Save dict of {SKU_Code: cost_or_record} to Local + Google Sheet."""
    existing = _load_local_records()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    to_sync = []
    for k, v in (new_costs or {}).items():
        ck = clean_sku_val(k)
        if not ck or ck == "UNKNOWN_SKU":
            continue
        if isinstance(v, dict):
            try:
                fv = float(v.get("Unit_Cost", 0) or 0)
            except (TypeError, ValueError):
                continue
            if fv <= 0:
                continue
            rec = {
                "SKU_Code": ck,
                "Master_SKU": str(v.get("Master_SKU") or get_parent_style(ck)),
                "Unit_Cost": round(fv, 2),
                "Marketplace": str(v.get("Marketplace") or ""),
                "Source": str(v.get("Source") or source),
                "Updated_At": now_str,
            }
        else:
            try:
                fv = float(v)
            except (TypeError, ValueError):
                continue
            if fv <= 0:
                continue
            rec = {
                "SKU_Code": ck,
                "Master_SKU": get_parent_style(ck),
                "Unit_Cost": round(fv, 2),
                "Marketplace": "",
                "Source": source,
                "Updated_At": now_str,
            }
        existing[ck] = rec
        to_sync.append(rec)

    _save_local_records(existing)
    if "gsheet_cost_cache" in st.session_state:
        st.session_state["gsheet_cost_cache"].update({r["SKU_Code"]: r for r in to_sync})
    ok, msg = _push_gsheet_records(to_sync)
    return len(to_sync), (msg if ok else f"Saved locally ({msg})")


def harvest_and_sync_costs_from_df(df: pd.DataFrame) -> tuple[int, str]:
    """Extract non-zero SKU/Master-SKU costs from processed P&L dataframe and sync to Master & Google Sheet."""
    if df.empty or "Unit_COGS" not in df.columns:
        return 0, ""
    valid = df[(df["Unit_COGS"] > 0) & (df["SKU_Code"].astype(str) != "UNKNOWN_SKU")].copy()
    if valid.empty:
        return 0, ""
    grp = valid.groupby("SKU_Code", as_index=False).agg(
        Unit_Cost=("Unit_COGS", "max"),
        Master_SKU=("Parent_Style", "first"),
        Marketplace=("Marketplace", "first"),
        Source=("Source_Format", "first"),
    )
    payload = {}
    for _, r in grp.iterrows():
        payload[r["SKU_Code"]] = {
            "Master_SKU": r["Master_SKU"],
            "Unit_Cost": float(r["Unit_Cost"]),
            "Marketplace": r["Marketplace"],
            "Source": r["Source"],
        }
    return save_cost_master(payload)


def apply_cost_master_to_df(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Auto-fill missing Unit_COGS from Google Sheet / Master Cost Library (by SKU_Code, fallback to Master_SKU)."""
    records = load_cost_master()
    if not records or df.empty:
        return df, 0
    sku_cost_map = {k: v["Unit_Cost"] for k, v in records.items()}
    master_cost_map = {}
    for v in records.values():
        ms = str(v.get("Master_SKU") or "").strip()
        if ms and ms not in master_cost_map:
            master_cost_map[ms] = v["Unit_Cost"]

    df = df.copy()
    mapped = df["SKU_Code"].map(sku_cost_map)
    if "Parent_Style" in df.columns:
        mapped = mapped.fillna(df["Parent_Style"].map(master_cost_map))

    needs_fill = (df["Unit_COGS"] <= 0) & mapped.notna() & (mapped > 0)
    filled_count = int(needs_fill.sum())
    if filled_count > 0:
        df.loc[needs_fill, "Unit_COGS"] = mapped[needs_fill]
        df["Effective_COGS"] = df["Unit_COGS"] * df["Qty"]
        df["Delivered_Profit"] = np.where(
            df["Status_Bucket"] == "Delivered (Success)",
            np.where(df["Actual_Settlement"] != 0, df["Actual_Settlement"], df["Expected_Settlement"]) - df["Effective_COGS"],
            0.0,
        )
    return df, filled_count
