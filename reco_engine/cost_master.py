import json
import os
import numpy as np
import pandas as pd
from reco_engine.common import clean_sku_val

_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
COST_MASTER_PATH = os.path.join(_ROOT_DIR, "data", "sku_cost_master.json")


def load_cost_master() -> dict:
    """Load saved SKU -> Unit Cost mapping from local JSON store."""
    if not os.path.exists(COST_MASTER_PATH):
        return {}
    try:
        with open(COST_MASTER_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return {clean_sku_val(k): float(v) for k, v in data.items() if float(v) > 0}
    except Exception:
        pass
    return {}


def save_cost_master(new_costs: dict) -> int:
    """Merge and persist non-zero SKU costs into the Master Cost Library."""
    existing = load_cost_master()
    added_or_updated = 0
    for k, v in (new_costs or {}).items():
        ck = clean_sku_val(k)
        try:
            fv = float(v)
        except (TypeError, ValueError):
            continue
        if ck and ck != "UNKNOWN_SKU" and fv > 0:
            existing[ck] = round(fv, 2)
            added_or_updated += 1
    os.makedirs(os.path.dirname(COST_MASTER_PATH), exist_ok=True)
    with open(COST_MASTER_PATH, "w", encoding="utf-8") as f:
        json.dump(dict(sorted(existing.items())), f, indent=2)
    return added_or_updated


def apply_cost_master_to_df(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Auto-fill missing Unit_COGS from saved Master Cost Library."""
    master = load_cost_master()
    if not master or df.empty:
        return df, 0
    df = df.copy()
    mapped = df["SKU_Code"].map(master)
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
