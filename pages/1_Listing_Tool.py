import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill, Font
import io, os, re, json, time, zipfile, base64, hashlib, difflib, traceback, requests, colorsys, threading, concurrent.futures, xlrd
import pandas as pd
from datetime import datetime, timedelta
from PIL import Image

import importlib, importlib.util

def _load_api_keys_module():
    # Load pages/api_keys.py reliably regardless of Streamlit working directory or sys.path
    candidates = []
    if "__file__" in globals():
        p_dir = os.path.dirname(os.path.abspath(__file__))
        candidates.append(os.path.join(p_dir, "api_keys.py"))
        candidates.append(os.path.join(os.path.dirname(p_dir), "api_keys.py"))
        candidates.append(os.path.join(os.path.dirname(p_dir), ".streamlit", "api_keys.py"))
    candidates.extend([
        os.path.join(os.getcwd(), "api_keys.py"),
        os.path.join(os.getcwd(), ".streamlit", "api_keys.py"),
        os.path.join(os.getcwd(), "pages", "api_keys.py"),
    ])
    for cand in candidates:
        if cand and os.path.isfile(cand):
            try:
                spec = importlib.util.spec_from_file_location("api_keys", cand)
                if spec and spec.loader:
                    mod = importlib.util.module_from_spec(spec)
                    spec.loader.exec_module(mod)
                    return mod
            except Exception:
                pass
    for mod_name in ("pages.api_keys", "api_keys"):
        try:
            return importlib.import_module(mod_name)
        except Exception:
            pass
    return None

_API_KEYS_MOD = _load_api_keys_module()

# Multi-key pool for ImgBB loaded dynamically from pages/api_keys.py and st.secrets
_DEFAULT_IMGBB_KEYS = [
    str(k).strip()
    for k in (getattr(_API_KEYS_MOD, "IMGBB_KEYS_LIST", []) if _API_KEYS_MOD else [])
    if str(k).strip()
]
_EXHAUSTED_IMGBB_KEYS = set()
_KEY_EXHAUSTION_DATA = {}
_GLOBAL_IMG_CACHE = {}
_IMG_UPLOAD_LOCK = threading.Lock()
_THREAD_SAFE_ERRORS = []

def _get_all_imgbb_keys():
    keys = []
    # 1. UI Overrides (Sidebar / Quick Setup)
    try:
        if "st" in globals() and hasattr(st, "session_state"):
            for k_ui in ("ui_set_imgbb", "ui_set_imgbb_sidebar"):
                val = st.session_state.get(k_ui)
                if val and str(val).strip() not in keys:
                    keys.append(str(val).strip())
            overrides = st.session_state.get("api_keys_override", {})
            if overrides.get("IMGBB_API_KEY") and str(overrides["IMGBB_API_KEY"]).strip() not in keys:
                keys.append(str(overrides["IMGBB_API_KEY"]).strip())
    except Exception:
        pass

    # 2. st.secrets se IMGBB_KEYS, IMGBB_KEYS_LIST ya IMGBB_API_KEY_1..15 check karein
    try:
        for list_key in ("IMGBB_KEYS", "IMGBB_KEYS_LIST"):
            if list_key in st.secrets:
                raw_list = st.secrets[list_key]
                if isinstance(raw_list, str):
                    raw_list = [x.strip() for x in raw_list.replace("\n", ",").split(",") if x.strip()]
                for k in raw_list:
                    k_clean = str(k).strip()
                    if k_clean and k_clean not in keys:
                        keys.append(k_clean)
        for i in range(1, 15):
            for prefix in ("IMGBB_API_KEY_", "IMGBB_KEY_"):
                k_name = f"{prefix}{i}"
                if k_name in st.secrets:
                    k_clean = str(st.secrets[k_name]).strip()
                    if k_clean and k_clean not in keys:
                        keys.append(k_clean)
    except Exception:
        pass

    # 3. Single global keys aur pages/api_keys.py ki list
    for k in [globals().get("IMGBB_API_KEY"), globals().get("IMGBB_PERMANENT_KEY")] + _DEFAULT_IMGBB_KEYS:
        k_clean = str(k or "").strip()
        if k_clean and k_clean not in keys:
            keys.append(k_clean)

    return keys

def get_imgbb_quota_status():
    all_keys = _get_all_imgbb_keys()
    now = datetime.now()
    # Auto-release keys whose 60-minute window has passed
    for k in list(_EXHAUSTED_IMGBB_KEYS):
        info = _KEY_EXHAUSTION_DATA.get(k)
        if info and now >= info.get("reset_at", now):
            _EXHAUSTED_IMGBB_KEYS.discard(k)

    active_keys = [k for k in all_keys if k not in _EXHAUSTED_IMGBB_KEYS]

    if not active_keys and all_keys:
        resets = [_KEY_EXHAUSTION_DATA[k]["reset_at"] for k in all_keys if k in _KEY_EXHAUSTION_DATA]
        earliest_reset = min(resets) if resets else (now + timedelta(minutes=60))
        remaining_sec = max(0, int((earliest_reset - now).total_seconds()))
        remaining_min = max(1, remaining_sec // 60)
        reset_time_str = earliest_reset.strftime("%I:%M %p")
        return {
            "all_exhausted": True,
            "total_keys": len(all_keys),
            "active_keys_count": 0,
            "exhausted_keys_count": len(all_keys),
            "reset_time_str": reset_time_str,
            "remaining_min": remaining_min,
        }
    else:
        return {
            "all_exhausted": False,
            "total_keys": len(all_keys),
            "active_keys_count": len(active_keys),
            "exhausted_keys_count": len(all_keys) - len(active_keys),
            "reset_time_str": None,
            "remaining_min": 0,
        }


st.set_page_config(page_title="Multi-Marketplace Auto Listing Generator", layout="wide")
st.title("📦 Multi-Marketplace Auto Listing Generator")
st.caption("Ajio | Amazon VC | VC➜SC | Amazon SC | Flipkart | Meesho | Myntra + 🤖 AI Vision, Smart Size Chart & HSN Auto-Highlight")

def _load_local_secrets_fallback():
    sec_map = {}
    candidate_paths = [
        os.path.join(os.getcwd(), ".streamlit", "secrets.toml"),
        os.path.join(os.getcwd(), "secrets.toml"),
        os.path.expanduser("~/.streamlit/secrets.toml"),
    ]
    curr_dir = os.path.abspath(os.path.dirname(__file__)) if "__file__" in globals() else os.getcwd()
    for _ in range(5):
        candidate_paths.append(os.path.join(curr_dir, ".streamlit", "secrets.toml"))
        candidate_paths.append(os.path.join(curr_dir, "secrets.toml"))
        p_dir = os.path.dirname(curr_dir)
        if p_dir == curr_dir:
            break
        curr_dir = p_dir

    for p in candidate_paths:
        if p and os.path.isfile(p):
            try:
                try:
                    import tomllib
                    with open(p, "rb") as f:
                        sec_map.update(tomllib.load(f))
                except Exception:
                    with open(p, "r", encoding="utf-8") as f:
                        for line in f:
                            if "=" in line and not line.strip().startswith("#"):
                                k, _, v = line.partition("=")
                                sec_map[k.strip()] = v.strip().strip('"').strip("'")
                if sec_map:
                    break
            except Exception:
                pass
    return sec_map

def _get_secret(name, default=""):
    overrides = st.session_state.get("api_keys_override", {})
    if name in overrides and overrides[name]:
        return str(overrides[name]).strip()
    for k, v in overrides.items():
        if str(k).strip().upper() == name.strip().upper() and v:
            return str(v).strip()

    try:
        if name in st.secrets:
            val = st.secrets[name]
            if val not in (None, ""):
                return str(val).strip()
        for k in st.secrets:
            if str(k).strip().upper() == name.strip().upper():
                val = st.secrets[k]
                if val not in (None, ""):
                    return str(val).strip()
    except Exception:
        pass

    for env_k in [name, name.upper(), name.lower()]:
        env_val = os.environ.get(env_k)
        if env_val not in (None, ""):
            return str(env_val).strip()

    try:
        fallback_map = _load_local_secrets_fallback()
        if name in fallback_map and fallback_map[name]:
            return str(fallback_map[name]).strip()
        for k, v in fallback_map.items():
            if str(k).strip().upper() == name.strip().upper() and v:
                return str(v).strip()
    except Exception:
        pass

    return str(default or "").strip()

# Initialize API keys
_ALL_INIT_IMGBB = _get_all_imgbb_keys()
IMGBB_API_KEY = _get_secret("IMGBB_API_KEY", _ALL_INIT_IMGBB[0] if _ALL_INIT_IMGBB else "")
IMGBB_PERMANENT_KEY = IMGBB_API_KEY
GEMINI_API_KEY = _get_secret("GEMINI_API_KEY", getattr(_API_KEYS_MOD, "GEMINI_API_KEY", "") if _API_KEYS_MOD else "")
GEMINI_VISION_MODEL = _get_secret("GEMINI_VISION_MODEL", getattr(_API_KEYS_MOD, "GEMINI_VISION_MODEL", "gemini-3.8-flash") if _API_KEYS_MOD else "gemini-3.8-flash")
NVIDIA_API_KEY = _get_secret("NVIDIA_API_KEY", getattr(_API_KEYS_MOD, "NVIDIA_API_KEY", "") if _API_KEYS_MOD else "")
NVIDIA_MODEL = _get_secret("NVIDIA_MODEL", getattr(_API_KEYS_MOD, "NVIDIA_MODEL", "nvidia/nemotron-3-nano-omni-30b-a3b-reasoning") if _API_KEYS_MOD else "nvidia/nemotron-3-nano-omni-30b-a3b-reasoning")
GROQ_API_KEY = _get_secret("GROQ_API_KEY", getattr(_API_KEYS_MOD, "GROQ_API_KEY", "") if _API_KEYS_MOD else "")
GROQ_VISION_MODEL = _get_secret("GROQ_VISION_MODEL", getattr(_API_KEYS_MOD, "GROQ_VISION_MODEL", "llama-3.2-11b-vision-preview") if _API_KEYS_MOD else "llama-3.2-11b-vision-preview")

MP_LIST = ["Ajio", "Amazon - Vendor Central", "Convert: Vendor Central ➜ Seller Central", "Amazon - Seller Central", "Flipkart", "Meesho", "Myntra"]
if st.session_state.get("pl_mp_sel", "Ajio") == "Ajio":
    col_m1, col_m2 = st.columns([2, 1])
    with col_m1: marketplace = st.selectbox("Marketplace Chunein:", MP_LIST, key="pl_mp_sel")
    with col_m2: default_td = st.number_input("TD / Default Margin (%) [Ajio ke liye]:", min_value=0, max_value=100, value=50)
else:
    marketplace = st.selectbox("Marketplace Chunein:", MP_LIST, key="pl_mp_sel")
    default_td = 50
    if marketplace == "Ajio": st.rerun()

st.divider()
CONVERT_MODE = marketplace.startswith("Convert:")

with st.sidebar:
    st.write("### ⚙️ ImgBB CDN & Quota Monitor")
    q_status = get_imgbb_quota_status()
    if q_status["total_keys"] == 0:
        st.error("🚨 **Koi ImgBB Key Nahi Mili!** `secrets.toml` me `IMGBB_KEYS` dalein ya niche paste karein.")
    elif q_status["all_exhausted"]:
        st.error(f"🚨 **ImgBB Upload Limit Reached!**\n* **Agla Upload Time:** Lagbhag **{q_status['reset_time_str']}** ({q_status['remaining_min']} min baad)\n* **Solution:** Niche nayi free ImgBB key dalein.")
    elif q_status["exhausted_keys_count"] > 0:
        st.warning(f"ℹ️ {q_status['exhausted_keys_count']} key rate-limited hai, lekin **{q_status['active_keys_count']}/{q_status['total_keys']} backup key(s)** active hain.")
    else:
        st.success(f"🟢 **ImgBB Active:** Sabhi {q_status['total_keys']} keys available hain.")

    st.caption("🔑 **Instant Key Override (Bina Wait Kiye Upload Ke Liye):**")
    sb_imgbb = st.text_input("Nayi ImgBB Key paste karein:", value="", placeholder="Paste new API key here...", key="ui_set_imgbb_sidebar")
    if sb_imgbb.strip():
        st.session_state["ui_set_imgbb"] = sb_imgbb.strip()
        _EXHAUSTED_IMGBB_KEYS.discard(sb_imgbb.strip())
        st.success("✅ Nayi ImgBB key active hai!")
    if st.button("🔄 Check & Reset Quota Now"):
        _EXHAUSTED_IMGBB_KEYS.clear()
        _KEY_EXHAUSTION_DATA.clear()
        _THREAD_SAFE_ERRORS.clear()
        st.rerun()

_api_errors = st.session_state.setdefault("api_errors", {})
if _THREAD_SAFE_ERRORS:
    _api_errors["ImgBB_Last"] = " | ".join(_THREAD_SAFE_ERRORS[-3:])

_has_any_imgbb = len(_get_all_imgbb_keys()) > 0
_missing_keys = [
    n for n, v in [
        ("IMGBB_KEYS / IMGBB_API_KEY", _has_any_imgbb),
        ("GEMINI_API_KEY", globals().get("GEMINI_API_KEY")),
        ("NVIDIA_API_KEY", globals().get("NVIDIA_API_KEY")),
        ("GROQ_API_KEY", globals().get("GROQ_API_KEY")),
    ] if not v
]

if _missing_keys and not CONVERT_MODE:
    st.warning("⚠️ Ye keys `secrets.toml` / environment me nahi mili: **" + ", ".join(_missing_keys) + "**. Missing provider skip hogi.")
    with st.expander("🔑 Quick API Keys Setup (Yahan direct paste karein ya Streamlit Cloud Secrets me dalein)", expanded=False):
        st.info("💡 **Streamlit Cloud par Permanent Setup:** Dashboard me App Settings (⚙️) ➔ **Secrets** me jaakar keys paste karein.")
        st.markdown("**Ya fir temporary session ke liye yahan paste karke save karein:**")
        col_k1, col_k2 = st.columns(2)
        with col_k1:
            ui_imgbb = st.text_input("IMGBB_API_KEY:", value=IMGBB_API_KEY, type="password", key="ui_set_imgbb")
            ui_gemini = st.text_input("GEMINI_API_KEY:", value=GEMINI_API_KEY, type="password", key="ui_set_gemini")
        with col_k2:
            ui_nvidia = st.text_input("NVIDIA_API_KEY:", value=NVIDIA_API_KEY, type="password", key="ui_set_nvidia")
            ui_groq = st.text_input("GROQ_API_KEY:", value=GROQ_API_KEY, type="password", key="ui_set_groq")
        if st.button("💾 Save Keys for this Session"):
            ov = st.session_state.setdefault("api_keys_override", {})
            if ui_imgbb: ov["IMGBB_API_KEY"] = ui_imgbb.strip()
            if ui_gemini: ov["GEMINI_API_KEY"] = ui_gemini.strip()
            if ui_nvidia: ov["NVIDIA_API_KEY"] = ui_nvidia.strip()
            if ui_groq: ov["GROQ_API_KEY"] = ui_groq.strip()
            st.success("✅ Keys saved in session! Reloading...")
            st.rerun()

if _api_errors:
    with st.expander("🔧 API diagnostics (last request errors)", expanded=False):
        for _provider, _err in _api_errors.items():
            st.error(f"{_provider}: {_err}")

HIGHLIGHT_FILL = PatternFill(start_color="FFF200", end_color="FFF200", fill_type="solid")
HIGHLIGHT_FONT = Font(bold=True)
SET_FILLS = [PatternFill(start_color=h, end_color=h, fill_type="solid") for h in ["FFF200", "B3E5FC", "C8E6C9", "FFE0B2", "E1BEE7", "F8BBD0", "B2DFDB", "FFCCBC", "DCEDC8", "D1C4E9"]]
DESC_MAX_LEN = 200

for _k in ('img_cache', 'category_overrides', 'gender_overrides', 'vision_results', 'size_chart_cache'):
    if _k not in st.session_state: st.session_state[_k] = {}
img_cache = st.session_state['img_cache']

def clean_sku_name(name): return re.sub(r'-+', '-', re.sub(r'[\s_]+', '-', str(name).strip())).strip('-')
def _norm_h(s): return re.sub(r'[\s_\-*]+', '', str(s or '')).strip().lower()

def is_size_chart_file(filename):
    low = os.path.basename(filename).lower()
    patterns = ['size_chart', 'size-chart', 'sizechart', 'size_guide', 'sizeguide', 'size chart', 'size guide', 'chart', 'measurement', 'measurements', 'sizing', 'meas']
    return any(p in low for p in patterns) and low.endswith(('.jpg', '.jpeg', '.png', '.webp'))

def _visual_is_size_chart(image_bytes):
    if not image_bytes: return False
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGB')
        w, h = img.size
        if w < 120 or h < 120: return False
        small = img.resize((84, 84))
        pixels = list(small.getdata())
        total = len(pixels)
        light_bg, dark_ink, vivid = 0, 0, 0
        for r, g, b in pixels:
            mx, mn = max(r, g, b), min(r, g, b)
            sat, val = ((mx - mn) / float(mx) if mx > 0 else 0.0), mx / 255.0
            if sat < 0.14 and val > 0.80: light_bg += 1
            elif sat < 0.25 and val < 0.28: dark_ink += 1
            elif sat > 0.35 and 0.25 < val < 0.90: vivid += 1
        bg_r, ink_r, viv_r = light_bg / total, dark_ink / total, vivid / total
        if bg_r < 0.56 or ink_r < 0.025 or ink_r > 0.38 or viv_r > 0.18: return False
        gray = small.convert('L')
        gw, gh = gray.size
        h_lines = sum(1 for y in range(5, gh - 5) if sum(1 for x in range(5, gw - 5) if gray.getpixel((x, y)) < 110) > gw * 0.45)
        v_lines = sum(1 for x in range(5, gw - 5) if sum(1 for y in range(5, gh - 5) if gray.getpixel((x, y)) < 110) > gh * 0.35)
        return (h_lines >= 2 and v_lines >= 1) or (bg_r > 0.68 and 0.035 <= ink_r <= 0.25 and viv_r < 0.08)
    except Exception: return False

def parse_product_zip(zip_file):
    IMG_EXT = ('.jpg', '.jpeg', '.png', '.webp')
    folder_to_imgs, size_charts, global_chart, root_loose = {}, {}, None, []
    with zipfile.ZipFile(zip_file, 'r') as z:
        entries = []
        for info in z.infolist():
            if info.is_dir(): continue
            parts = [p for p in info.filename.replace('\\', '/').strip('/').split('/') if p]
            if not parts or parts[0] == '__MACOSX' or any(p.startswith('.') for p in parts): continue
            fname = parts[-1]
            if fname.lower() == 'thumbs.db' or not fname.lower().endswith(IMG_EXT): continue
            if len(parts) == 1:
                raw_b = z.read(info)
                if is_size_chart_file(fname) or _visual_is_size_chart(raw_b):
                    if global_chart is None: global_chart = {'filename': fname, 'bytes': raw_b}
                else: root_loose.append((fname, raw_b))
                continue
            entries.append((parts[:-1], fname, info))
        while entries and len({d[0] for d, _, _ in entries if d}) == 1 and all(len(d) >= 1 for d, _, _ in entries) and any(len(d) >= 2 for d, _, _ in entries):
            entries = [(d[1:], f, i) for d, f, i in entries]
        wrap_loose = []
        for dir_parts, fname, info in entries:
            data = z.read(info)
            if not dir_parts:
                if is_size_chart_file(fname) or _visual_is_size_chart(data):
                    if global_chart is None: global_chart = {'filename': fname, 'bytes': data}
                else: wrap_loose.append((fname, data))
                continue
            fld = dir_parts[0]
            if is_size_chart_file(fname): size_charts[fld] = {'filename': fname, 'bytes': data}
            else: folder_to_imgs.setdefault(fld, []).append((fname, data))
        if global_chart is None and len(wrap_loose) == 1 and folder_to_imgs: global_chart = {'filename': wrap_loose[0][0], 'bytes': wrap_loose[0][1]}
        elif global_chart is None and len(root_loose) == 1 and folder_to_imgs: global_chart = {'filename': root_loose[0][0], 'bytes': root_loose[0][1]}
        if not folder_to_imgs and (wrap_loose or root_loose):
            loose_all = wrap_loose if wrap_loose else root_loose
            for fn_l, b_l in loose_all:
                stem = os.path.splitext(fn_l)[0]
                m_grp = re.match(r'^(.+?)[_\-\s]+(?:\d+|front|back|side|look|detail|main)$', stem, flags=re.IGNORECASE)
                grp_name = m_grp.group(1).strip() if m_grp else stem.strip()
                folder_to_imgs.setdefault(grp_name, []).append((fn_l, b_l))

    for fld in list(folder_to_imgs.keys()):
        folder_to_imgs[fld].sort(key=lambda item: int(re.findall(r'\d+', item[0])[0]) if re.findall(r'\d+', item[0]) else 999)
        if fld not in size_charts and len(folder_to_imgs[fld]) >= 2:
            for idx in range(len(folder_to_imgs[fld]) - 1, 0, -1):
                fn_c, b_c = folder_to_imgs[fld][idx]
                if _visual_is_size_chart(b_c):
                    size_charts[fld] = {'filename': fn_c, 'bytes': b_c}; folder_to_imgs[fld].pop(idx); break
    if global_chart is None and len(size_charts) >= 1: global_chart = next(iter(size_charts.values()))
    if global_chart:
        for fld in folder_to_imgs: size_charts.setdefault(fld, global_chart)
    return folder_to_imgs, {k: v for k, v in size_charts.items() if k in folder_to_imgs}

CATEGORY_OPTIONS = ['co-ord set', 'hoodie', 'sweatshirt', 'cargo', 'jeans', 'tshirt', 'polo tshirt', 'shirt', 'trousers', 'joggers', 'shorts', 'jacket', 'raincoat', 'kurta', 'kurti', 'gown', 'dress', 'women night dress', 'under garments', 'socks', 'top', 'skirt', 'apparel']

def detect_product_category(folder_name, user_keywords="", sheet_name=""):
    combined = f"{folder_name} {user_keywords} {sheet_name}".lower()
    for cat, keys in [("women night dress", ["night dress", "nightdress", "night suit", "nightsuit", "nighty", "sleepwear", "lounge wear", "loungewear", "pajama set"]), ("under garments", ["under garment", "undergarment", "innerwear", "brief", "trunk", "bra", "panty", "lingerie", "vest"]), ("socks", ["sock", "anklet", "stocking"]), ("raincoat", ["raincoat", "rain coat", "rain wear", "rainwear", "windcheater"]), ("co-ord set", ["co-ord", "coord", "cord set", "cord-set", "two piece", "suit set", "apparel set", "clothing set"]), ("hoodie", ["hoodie", "hoody", "hooded"]), ("sweatshirt", ["sweatshirt", "sweater", "pullover", "cardigan"]), ("cargo", ["cargo"]), ("jeans", ["jean", "denim"]), ("polo tshirt", ["polo t-shirt", "polo tshirt", "polo tee", "polo"]), ("tshirt", ["t-shirt", "tshirt", "tee", "tshirts"]), ("kurti", ["kurti", "tunic"]), ("kurta", ["kurta", "ethnic", "salwar"]), ("gown", ["gown", "grown", "maxi dress"]), ("dress", ["dress", "frock", "jumpsuit"]), ("top", ["top", "blouse", "camisole"]), ("shirt", ["shirt"]), ("joggers", ["track pant", "trackpant", "track", "jogger", "sweatpant", "pyjama", "pajama"]), ("trousers", ["trouser", "touser", "chinos", "pant", "bottom", "legging", "palazzo"]), ("jacket", ["jacket", "coat", "blazer", "shrug"]), ("shorts", ["short", "boxer"]), ("skirt", ["skirt"])]:
        if any(k in combined for k in keys): return cat
    return "apparel"

def detect_gender(text):
    t = str(text).lower()
    if any(w in t for w in ["women", "woman", "woomen", "female", "girl", "ladies", "kurti", "co-ord", "coord", "cord set", "dress", "gown", "grown", "night dress", "top", "skirt"]): return "Women"
    return "Men" if any(w in t for w in ["men", "man", "male", "boy", "gents"]) else "Women"

def resolve_category(clean_style, ctx, sheet_name=""):
    ov = st.session_state.get('category_overrides', {})
    if clean_style in ov and ov[clean_style]: return ov[clean_style]
    vr = ctx.get('vision_results') or {}
    if (vr.get(clean_style) or {}).get('category'): return vr[clean_style]['category']
    cat = detect_product_category(clean_style, ctx.get('keywords', ''), sheet_name)
    return ctx['default_category'] if (cat == 'apparel' and ctx.get('default_category')) else cat

def resolve_gender(clean_style, ctx):
    ov = st.session_state.get('gender_overrides', {})
    if clean_style in ov and ov[clean_style]: return ov[clean_style]
    vr = ctx.get('vision_results') or {}
    if (vr.get(clean_style) or {}).get('gender'): return vr[clean_style]['gender']
    return detect_gender(f"{clean_style} {ctx.get('keywords', '')}")

DEFAULT_CATEGORY_FABRICS = {'jeans': 'Denim', 'hoodie': 'Fleece', 'sweatshirt': 'Fleece', 'tshirt': 'Cotton', 'polo tshirt': 'Cotton', 'shirt': 'Cotton', 'cargo': 'Cotton', 'trousers': 'Cotton Blend', 'joggers': 'Cotton Blend', 'shorts': 'Cotton', 'co-ord set': 'Cotton Blend', 'women night dress': 'Cotton', 'under garments': 'Cotton', 'socks': 'Cotton', 'kurti': 'Rayon', 'kurta': 'Cotton', 'gown': 'Crepe', 'dress': 'Crepe', 'top': 'Cotton Blend', 'jacket': 'Polyester', 'raincoat': 'Polyester', 'skirt': 'Cotton Blend', 'apparel': 'Cotton Blend'}

def resolve_fabric(clean_style, cat, ctx):
    ai_mat = ((ctx.get('vision_results') or {}).get(clean_style) or {}).get('material')
    if ai_mat and ai_mat.strip() and (ai_mat.strip().lower() != 'denim' or cat == 'jeans'): return ai_mat.strip().title()
    return "Denim" if cat == 'jeans' else DEFAULT_CATEGORY_FABRICS.get(cat, "Cotton Blend")

def resolve_sleeve_length(clean_style, cat, ctx):
    ai_sl = ((ctx.get('vision_results') or {}).get(clean_style) or {}).get('sleeve_length')
    if ai_sl and ai_sl.strip(): return ai_sl.strip().title()
    return "Long Sleeve" if cat in ['hoodie', 'sweatshirt', 'jacket', 'raincoat'] else ("Short Sleeve" if cat in ['tshirt', 'polo tshirt', 'shirt', 'kurti', 'dress', 'gown', 'women night dress', 'top'] else "Sleeveless")

def resolve_fit_type(clean_style, cat, ctx):
    ai_fit = ((ctx.get('vision_results') or {}).get(clean_style) or {}).get('fit_type')
    if ai_fit and ai_fit.strip(): return ai_fit.strip().title()
    return "Relaxed" if cat in ('cargo', 'hoodie', 'sweatshirt', 'joggers', 'co-ord set', 'women night dress') else "Regular"

def resolve_occasion(clean_style, cat, ctx):
    ai_occ = ((ctx.get('vision_results') or {}).get(clean_style) or {}).get('occasion')
    if ai_occ and ai_occ.strip(): return ai_occ.strip().title()
    return "Ethnic" if cat in ('kurta', 'kurti', 'saree') else ("Evening" if cat == 'gown' else ("Loungewear" if cat == 'women night dress' else "Casual"))

def resolve_season(clean_style, cat, ctx):
    ai_sea = ((ctx.get('vision_results') or {}).get(clean_style) or {}).get('season')
    if ai_sea and ai_sea.strip(): return ai_sea.strip().title()
    return "Winter" if cat in ('hoodie', 'sweatshirt', 'jacket') else ("Summer" if cat in ('shorts', 'tshirt', 'polo tshirt', 'women night dress', 'top') else "Core")

def resolve_product_group(clean_style, cat, ctx):
    ai_pg = ((ctx.get('vision_results') or {}).get(clean_style) or {}).get('product_group')
    if ai_pg and ai_pg.strip(): return ai_pg.strip().title()
    return "Ethnic" if cat in ('kurta', 'kurti', 'saree') else ("Evening" if cat in ('gown', 'dress') else "Casual")

def get_smart_weight_and_dims(category):
    cat = str(category or '').lower()
    if any(k in cat for k in ['jean', 'denim', 'cargo', 'hoodie', 'sweatshirt', 'jacket', 'raincoat']):
        return {'item_wt': 420, 'pkg_wt': 450, 'cm_l': 26, 'cm_w': 20, 'cm_h': 4.1, 'in_l': 11, 'in_w': 8, 'in_h': 1.5}
    if any(k in cat for k in ['kurta', 'kurti', 'dress', 'gown', 'co-ord', 'coord', 'trouser', 'jogger', 'skirt']):
        return {'item_wt': 380, 'pkg_wt': 410, 'cm_l': 25, 'cm_w': 20, 'cm_h': 3.9, 'in_l': 10, 'in_w': 8, 'in_h': 1.5}
    return {'item_wt': 350, 'pkg_wt': 380, 'cm_l': 24, 'cm_w': 20, 'cm_h': 3.8, 'in_l': 10, 'in_w': 8, 'in_h': 1.4}

COMMON_COLORS = ["Beige", "LightGrey", "Grey", "DarkGrey", "Black", "Navy", "Blue", "LightBlue", "DarkBlue", "SkyBlue", "IceBlue", "White", "Off White", "Green", "Olive", "Pista", "Sea Green", "Brown", "Coffee", "Charcoal", "Khaki", "Cream", "Tan", "Camel", "Mustard", "Rust", "Red", "Maroon", "Yellow", "Orange", "Pink", "Purple", "Lavender", "Wine", "Peach", "Teal"]
STANDARD_COLOR_MAPS = ['Beige', 'Black', 'Blue', 'Bronze', 'Brown', 'Clear', 'Gold', 'Green', 'Grey', 'Metallic', 'Multicolor', 'Off White', 'Orange', 'Pink', 'Purple', 'Red', 'Silver', 'Turquoise', 'White', 'Yellow']
COLOR_MISSPELLINGS = {'maron': 'Maroon', 'marron': 'Maroon', 'marun': 'Maroon', 'mahroon': 'Maroon', 'mehroon': 'Maroon', 'meroon': 'Maroon', 'mrn': 'Maroon', 'greay': 'Grey', 'gray': 'Grey', 'gery': 'Grey', 'grrey': 'Grey', 'gry': 'Grey', 'begie': 'Beige', 'baige': 'Beige', 'beigh': 'Beige', 'biege': 'Beige', 'bieg': 'Beige', 'beig': 'Beige', 'beg': 'Beige', 'badami': 'Beige', 'chiku': 'Beige', 'chikoo': 'Beige', 'blak': 'Black', 'blackk': 'Black', 'blk': 'Black', 'blck': 'Black', 'wite': 'White', 'whit': 'White', 'whiet': 'White', 'wht': 'White', 'offwhite': 'Off White', 'ofwhite': 'Off White', 'crm': 'Cream', 'blu': 'Blue', 'bleu': 'Blue', 'bule': 'Blue', 'bluu': 'Blue', 'lblu': 'LightBlue', 'dblu': 'DarkBlue', 'sblu': 'SkyBlue', 'iblu': 'IceBlue', 'navi': 'Navy', 'nvy': 'Navy', 'navyblue': 'Navy', 'chochlate': 'Brown', 'cofee': 'Coffee', 'brn': 'Brown', 'cfe': 'Coffee', 'yello': 'Yellow', 'ylw': 'Yellow', 'orenge': 'Orange', 'orang': 'Orange', 'orn': 'Orange', 'pinke': 'Pink', 'pnk': 'Pink', 'gren': 'Green', 'grn': 'Green', 'pista': 'Pista', 'pistachio': 'Pista', 'mint': 'Pista', 'mintgreen': 'Pista', 'sage': 'Pista', 'sagegreen': 'Pista', 'oliv': 'Olive', 'olv': 'Olive', 'khakhi': 'Khaki', 'khk': 'Khaki', 'lavendar': 'Lavender', 'lav': 'Lavender', 'prp': 'Purple', 'chr': 'Charcoal'}

def extract_explicit_color_from_text(text):
    if not text: return None
    text_clean = re.sub(r'[^a-zA-Z\s]', ' ', str(text)).lower()
    words, joined = [w for w in text_clean.split() if w], ''.join(text_clean.split())
    for col in sorted(COMMON_COLORS, key=len, reverse=True):
        cl = col.lower()
        if (' ' in cl and cl in text_clean) or cl in words or cl.replace(' ', '') in words: return col
    for key in sorted(COLOR_MISSPELLINGS, key=len, reverse=True):
        if key in words: return COLOR_MISSPELLINGS[key]
    for col in sorted(COMMON_COLORS, key=len, reverse=True):
        cl_ns = col.lower().replace(' ', '')
        if len(cl_ns) >= 4 and cl_ns in joined: return col
    for key in sorted(COLOR_MISSPELLINGS, key=len, reverse=True):
        if len(key) >= 4 and key in joined: return COLOR_MISSPELLINGS[key]
    color_lowers = [c.lower() for c in COMMON_COLORS]
    for w in words:
        if len(w) >= 4:
            close = difflib.get_close_matches(w, color_lowers, n=1, cutoff=0.84)
            if close: return next(c for c in COMMON_COLORS if c.lower() == close[0])
    return None

def analyze_image_dominant_color(image_bytes_or_list):
    if not image_bytes_or_list: return None
    img_list = [image_bytes_or_list] if isinstance(image_bytes_or_list, (bytes, bytearray)) else [(x[1] if isinstance(x, (tuple, list)) and len(x) > 1 else x) for x in (image_bytes_or_list[:3] if isinstance(image_bytes_or_list, list) else [])]
    img_list = [b for b in img_list if isinstance(b, (bytes, bytearray))]
    if not img_list: return None
    votes = {}
    for ibytes in img_list:
        try:
            img = Image.open(io.BytesIO(ibytes)).convert('RGB')
            w, h = img.size
            corners = [img.getpixel((max(1, int(w*0.03)), max(1, int(h*0.03)))), img.getpixel((min(w-2, int(w*0.97)), max(1, int(h*0.03)))), img.getpixel((max(1, int(w*0.03)), min(h-2, int(h*0.97)))), img.getpixel((min(w-2, int(w*0.97)), min(h-2, int(h*0.97))))]
            bg_r, bg_g, bg_b = sum(c[0] for c in corners)/4.0, sum(c[1] for c in corners)/4.0, sum(c[2] for c in corners)/4.0
            bg_m = (bg_r + bg_g + bg_b) / 3.0
            has_light_bg = (bg_r > 165 and bg_g > 155 and bg_b > 140)
            wb_r = max(0.85, min(1.15, bg_m / bg_r)) if has_light_bg else 1.0
            wb_g = max(0.85, min(1.15, bg_m / bg_g)) if has_light_bg else 1.0
            wb_b = max(0.85, min(1.18, bg_m / bg_b)) if has_light_bg else 1.0
            cropped = img.crop((int(w * 0.28), int(h * 0.24), int(w * 0.72), int(h * 0.73))).resize((60, 60))
            for rr, rg, rb in cropped.getdata():
                if abs(rr - bg_r) + abs(rg - bg_g) + abs(rb - bg_b) < 34 and (rr > 205 and rg > 205 and rb > 195): continue
                r, g, b = min(255, int(rr * wb_r)), min(255, int(rg * wb_g)), min(255, int(rb * wb_b))
                hue, sat, val = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
                h_deg = hue * 360.0
                if 11 <= h_deg <= 36 and 0.20 <= sat <= 0.58 and 0.42 <= val <= 0.92 and r > g > b and (r - g) > 16 and (g - b) > 10: continue
                if val < 0.18: cname = "Black"
                elif sat < 0.11: cname = "White" if val > 0.84 else ("LightGrey" if val > 0.58 else ("Grey" if val > 0.32 else "Black"))
                elif g >= r * 0.96 and g > b + 10 and 50 <= h_deg <= 165:
                    cname = "Olive" if (h_deg < 102 and val < 0.62) else ("Pista" if (val >= 0.72 and sat < 0.46) else ("Sea Green" if h_deg >= 150 else "Green"))
                elif 165 < h_deg < 188: cname = "Teal" if val < 0.70 else "Sea Green"
                elif 188 <= h_deg <= 255: cname = "Navy" if val < 0.38 else ("SkyBlue" if (val > 0.75 and sat >= 0.35) else ("LightBlue" if (val > 0.76 and sat < 0.35) else "Blue"))
                elif 22 <= h_deg <= 56 and sat < 0.38 and val >= 0.62: cname = "Cream" if val > 0.84 else "Beige"
                elif 50 <= h_deg < 66 and r > g * 1.07 and sat >= 0.32: cname = "Mustard" if val < 0.72 else "Yellow"
                elif 50 <= h_deg < 66: cname = "Pista" if g >= r else "Beige"
                elif 15 <= h_deg < 46 and val < 0.62: cname = "Coffee" if val < 0.35 else "Brown"
                elif 15 <= h_deg < 24 and sat >= 0.45: cname = "Rust" if val < 0.60 else "Orange"
                elif 255 < h_deg <= 295: cname = "Lavender" if val > 0.72 else "Purple"
                elif h_deg > 295 or h_deg < 15: cname = "Maroon" if val < 0.48 else ("Red" if (sat > 0.60 and (h_deg < 12 or h_deg > 345)) else "Pink")
                else: cname = "Black"
                votes[cname] = votes.get(cname, 0) + 1
        except Exception: continue
    return max(votes.items(), key=lambda x: x[1])[0] if votes else None

def detect_color(text, image_bytes=None):
    return extract_explicit_color_from_text(text) or (analyze_image_dominant_color(image_bytes) if image_bytes else None) or "Black"

def _canonicalize_color(name):
    if not name: return name
    explicit = extract_explicit_color_from_text(name)
    if explicit: return explicit
    raw = str(name).strip().lower().replace('-', ' ').replace('_', ' ')
    words, joined = raw.split(), ''.join(raw.split())
    for key in sorted(COLOR_MISSPELLINGS, key=len, reverse=True):
        if key == joined or key in words: return COLOR_MISSPELLINGS[key]
    for w in words:
        if len(w) >= 4:
            close = difflib.get_close_matches(w, [c.lower() for c in COMMON_COLORS], n=1, cutoff=0.80)
            if close: return next(c for c in COMMON_COLORS if c.lower() == close[0])
    return name

def canonicalize_ai_color(col_str, folder_name="", image_bytes=None):
    explicit_fld = extract_explicit_color_from_text(folder_name)
    if explicit_fld: return explicit_fld
    px_col = analyze_image_dominant_color(image_bytes) if image_bytes else None
    col = str(col_str or '').strip()
    if col:
        canon = str(_canonicalize_color(col))
        joined = canon.lower().replace(' ', '')
        matched = next((c for c in COMMON_COLORS if c.lower().replace(' ', '') == joined), None) or ' '.join(w.capitalize() for w in re.split(r'[\s\-]+', canon) if w)
        m_low = matched.lower()
        if px_col and m_low in ('yellow', 'mustard', 'gold', 'lemon') and px_col.lower() in ('green', 'pista', 'olive', 'sea green', 'teal', 'beige', 'cream', 'khaki', 'white', 'lightgrey'): return px_col
        if px_col and m_low in ('pink', 'lightpink', 'rose', 'peach') and px_col.lower() not in ('pink', 'red', 'maroon', 'peach', 'wine'): return px_col
        if px_col and m_low in ('beige', 'cream', 'off white', 'yellow') and px_col.lower() in ('pista', 'green', 'olive', 'sea green'): return px_col
        return matched
    return px_col or "Black"

def resolve_color(raw_fld, clean_style, ctx, image_bytes=None):
    explicit = extract_explicit_color_from_text(raw_fld) or extract_explicit_color_from_text(clean_style)
    if explicit: return explicit
    if image_bytes is None and ctx.get('zip_images_data') and raw_fld in ctx['zip_images_data']: image_bytes = ctx['zip_images_data'][raw_fld]
    ai_col = ((ctx.get('vision_results') or {}).get(clean_style) or {}).get('color')
    return canonicalize_ai_color(ai_col, folder_name=raw_fld, image_bytes=image_bytes) if ai_col else detect_color(raw_fld, image_bytes=image_bytes)

COLOR_FAMILY_MAP = {'maroon': 'Red', 'mehroon': 'Red', 'red': 'Red', 'wine': 'Red', 'burgundy': 'Red', 'rust': 'Red', 'crimson': 'Red', 'cherry': 'Red', 'darkred': 'Red', 'navy': 'Blue', 'navyblue': 'Blue', 'blue': 'Blue', 'lightblue': 'Blue', 'darkblue': 'Blue', 'iceblue': 'Blue', 'skyblue': 'Blue', 'royalblue': 'Blue', 'teal': 'Blue', 'turquoise': 'Turquoise', 'black': 'Black', 'charcoal': 'Grey', 'grey': 'Grey', 'gray': 'Grey', 'lightgrey': 'Grey', 'darkgrey': 'Grey', 'smoke': 'Grey', 'silver': 'Silver', 'white': 'White', 'offwhite': 'Off White', 'cream': 'White', 'ivory': 'White', 'green': 'Green', 'olive': 'Green', 'mint': 'Green', 'darkgreen': 'Green', 'lightgreen': 'Green', 'parrotgreen': 'Green', 'pista': 'Green', 'seagreen': 'Green', 'brown': 'Brown', 'coffee': 'Brown', 'tan': 'Brown', 'chocolate': 'Brown', 'camel': 'Brown', 'darkbrown': 'Brown', 'lightbrown': 'Brown', 'beige': 'Beige', 'khaki': 'Beige', 'sand': 'Beige', 'yellow': 'Yellow', 'mustard': 'Yellow', 'orange': 'Orange', 'peach': 'Orange', 'pink': 'Pink', 'rose': 'Pink', 'lightpink': 'Pink', 'purple': 'Purple', 'lavender': 'Purple', 'violet': 'Purple', 'gold': 'Gold', 'bronze': 'Bronze', 'metallic': 'Metallic'}

def map_to_standard_color_map(det_col):
    if not det_col: return "Black"
    raw = str(_canonicalize_color(det_col)).strip().lower().replace('-', ' ').replace('_', ' ')
    words, joined = raw.split(), ''.join(raw.split())
    for sc in STANDARD_COLOR_MAPS:
        if sc.lower().replace(' ', '') == joined: return sc
    for key in sorted(COLOR_FAMILY_MAP, key=len, reverse=True):
        if key == joined or key in words: return COLOR_FAMILY_MAP[key]
    return "Multicolor"

ALPHA_ORDER = ['XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL', 'XXXL', '4XL', '5XL']
SIZE_SYNONYM_MAP = {'2XL': 'XXL', '3XL': 'XXXL', 'XXXXL': '4XL', 'XXXXXL': '5XL', 'FREE': 'L', 'FREESIZE': 'L', 'FREE SIZE': 'L'}
NUMERIC_TO_ALPHA_MAP = {'24': 'XXS', '26': 'XS', '28': 'S', '30': 'M', '32': 'L', '34': 'XL', '36': 'XXL', '38': 'XXXL', '40': '4XL', '42': '5XL'}
BASE_ALPHA_GARMENT_CHART = {sz: {'chest': 36 + 2*i, 'bust': 35 + 2*i, 'front_length': round(26.5 + 0.6*i, 1), 'shoulder': round(16.0 + 0.65*i, 1), 'sleeve_in': round(8.0 + 0.5*i, 1), 'waist': 26 + 2*i, 'hip': 36 + 2*i, 'bottom_length': round(38.0 + 0.5*i, 1), 'inseam': round(27.5 + 0.35*i, 1)} for i, sz in enumerate(ALPHA_ORDER)}

def _to_num(v):
    if v in (None, ''): return None
    try:
        m = re.search(r'(\d+(?:\.\d+)?)', str(v))
        if not m: return None
        f = float(m.group(1))
        return int(f) if abs(f - round(f)) < 1e-6 else round(f, 1)
    except Exception: return None

def _norm_size_key(sz):
    s = str(sz or '').strip().upper()
    return SIZE_SYNONYM_MAP.get(s, s)

def resolve_complete_measurements_for_size(sz, cat="shirt", sc_data=None, gender="Men"):
    raw_sz = str(sz or 'M').strip().upper()
    norm_sz = _norm_size_key(raw_sz)
    is_women = str(gender or '').lower().startswith('w')
    cat_low = str(cat or 'apparel').lower()
    if norm_sz in BASE_ALPHA_GARMENT_CHART:
        base, alpha_idx = dict(BASE_ALPHA_GARMENT_CHART[norm_sz]), ALPHA_ORDER.index(norm_sz)
    else:
        num_w = _to_num(norm_sz)
        mapped_a = NUMERIC_TO_ALPHA_MAP.get(str(num_w), 'L')
        alpha_idx = ALPHA_ORDER.index(mapped_a) if mapped_a in ALPHA_ORDER else 4
        base = dict(BASE_ALPHA_GARMENT_CHART.get(mapped_a, BASE_ALPHA_GARMENT_CHART['L']))
        if num_w and 20 <= num_w <= 56:
            base['waist'], base['hip'] = num_w, num_w + (10 if is_women else 8)
            base['bottom_length'] = 38 if num_w <= 26 else (39 if num_w <= 30 else (40 if num_w <= 34 else (41 if num_w <= 38 else 42)))
            base['inseam'] = round(base['bottom_length'] - 11, 1)
    if is_women and cat_low in ('co-ord set', 'top', 'kurti', 'dress', 'gown', 'women night dress'):
        base['front_length'] = round(base['front_length'] - 2.5, 1) if cat_low in ('co-ord set', 'top', 'women night dress') else (38.0 if cat_low in ('kurti', 'dress', 'gown') else base['front_length'])
        base['waist'], base['hip'] = max(22, base['bust'] - 15), base['bust'] + 1

    chart_map = (sc_data or {}).get('measurements') if isinstance(sc_data, dict) else None
    extracted = {}
    if isinstance(chart_map, dict) and chart_map:
        norm_chart = {}
        for k, v in chart_map.items():
            if isinstance(v, dict): norm_chart[_norm_size_key(k)] = v; norm_chart[str(k).strip().upper()] = v
        if norm_sz in norm_chart: extracted = dict(norm_chart[norm_sz])
        elif raw_sz in norm_chart: extracted = dict(norm_chart[raw_sz])
        else:
            for c_idx, c_alpha in enumerate(ALPHA_ORDER):
                if c_alpha in norm_chart:
                    diff = alpha_idx - c_idx
                    for mk, mv in norm_chart[c_alpha].items():
                        nv = _to_num(mv)
                        if nv is not None:
                            step = 2.0 if any(x in str(mk).lower() for x in ('chest', 'bust', 'waist', 'hip')) else 0.5
                            extracted[mk] = round(nv + diff * step, 1)
                    break

    def _g(keys):
        for k in keys:
            for ek, ev in extracted.items():
                if _norm_h(ek) == _norm_h(k):
                    nv = _to_num(ev)
                    if nv is not None and nv > 0: return nv
        return None

    chest, bust = _g(['chest', 'chest_size', 'garment_chest', 'to_fit_chest']), _g(['bust', 'bust_size', 'to_fit_bust'])
    front_len, shoulder = _g(['front_length', 'length', 'top_length', 'shirt_length']), _g(['shoulder', 'shoulder_size', 'across_shoulder'])
    sleeve_in, waist = _g(['sleeve', 'sleeve_length', 'sleeve_in']), _g(['waist', 'waist_size', 'to_fit_waist'])
    hip, bottom_len, inseam = _g(['hip', 'hips', 'hip_size', 'to_fit_hip']), _g(['bottom_length', 'outseam', 'trouser_length']), _g(['inseam', 'inseam_length'])

    if front_len and front_len >= 35 and cat_low in ('trousers', 'cargo', 'joggers', 'jeans', 'pants'):
        if not bottom_len: bottom_len = front_len
        front_len = None
    if chest and not bust: bust = chest
    elif bust and not chest: chest = bust
    if chest and not shoulder: shoulder = round(max(14.0, min(23.0, 17.0 + (chest - 40.0) * 0.25)), 1)
    if chest and not front_len: front_len = round((25.0 + (chest - 39.0) * 0.25) if (is_women and cat_low in ('co-ord set', 'top')) else (28.0 + (chest - 40.0) * 0.25), 1)
    if waist and not hip: hip = round(waist + (10 if is_women else 8), 1)
    elif hip and not waist: waist = round(max(22, hip - (10 if is_women else 8)), 1)
    if waist and not bottom_len: bottom_len = 38 if waist <= 26 else (39 if waist <= 30 else (40 if waist <= 34 else (41 if waist <= 38 else 42)))
    if bottom_len and not inseam: inseam = round(max(24.0, bottom_len - 11.0), 1)
    elif inseam and not bottom_len: bottom_len = round(inseam + 11.0, 1)

    fc, fb, ffl, fsh, fsl, fw, fh, fbl, fin = chest or base['chest'], bust or base['bust'], front_len or base['front_length'], shoulder or base['shoulder'], sleeve_in or base['sleeve_in'], waist or base['waist'], hip or base['hip'], bottom_len or base['bottom_length'], inseam or base['inseam']
    fmt = lambda x: int(round(x)) if abs(x - round(x)) < 1e-6 else round(float(x), 1)
    return {'chest': fmt(fc), 'bust': fmt(fb), 'to_fit_bust': fmt(fb), 'front_length': fmt(ffl), 'shoulder': fmt(fsh), 'sleeve_in': fmt(fsl), 'waist': fmt(fw), 'to_fit_waist': fmt(fw + (2 if is_women else 0)), 'hip': fmt(fh), 'to_fit_hip': fmt(fh), 'bottom_length': fmt(fbl), 'length': fmt(fbl if cat_low in ('trousers', 'cargo', 'joggers', 'jeans', 'pants') else ffl), 'inseam': fmt(fin)}

POCKET_BY_CATEGORY = {'hoodie': 'Kangaroo Pocket', 'sweatshirt': 'Kangaroo Pocket', 'cargo': 'Cargo Pocket', 'jeans': 'Five Pocket', 'trousers': 'Slash Pocket', 'pants': 'Slash Pocket', 'joggers': 'Side Pocket', 'shorts': 'Side Pocket', 'jacket': 'Welt Pocket', 'raincoat': 'Side Pocket', 'shirt': 'Chest Pocket', 'tshirt': 'No Pocket', 'polo tshirt': 'No Pocket', 'kurta': 'Side Pocket', 'kurti': 'No Pocket', 'co-ord set': 'Side Pocket', 'women night dress': 'Side Pocket', 'gown': 'No Pocket', 'dress': 'No Pocket', 'under garments': 'No Pocket', 'socks': 'No Pocket', 'top': 'No Pocket', 'skirt': 'No Pocket', 'apparel': 'Side Pocket'}
def get_pocket_for_cat(cat): return POCKET_BY_CATEGORY.get(cat, 'Side Pocket')
def resolve_pocket(clean_style, cat, ctx):
    vr = ctx.get('vision_results') or {}
    return vr[clean_style]['pocket'] if (vr.get(clean_style) or {}).get('pocket') else get_pocket_for_cat(cat)

CATEGORY_LABELS = {'co-ord set': 'Co-ord Set', 'kurti': 'Kurti', 'kurta': 'Kurta', 'gown': 'Gown', 'dress': 'Dress', 'women night dress': 'Night Dress', 'under garments': 'Under Garments', 'socks': 'Socks', 'top': 'Top', 'hoodie': 'Hoodie', 'sweatshirt': 'Sweatshirt', 'cargo': 'Cargo Pants', 'jeans': 'Jeans', 'tshirt': 'T-Shirt', 'polo tshirt': 'Polo T-Shirt', 'shirt': 'Shirt', 'trousers': 'Trousers', 'jacket': 'Jacket', 'raincoat': 'Raincoat', 'joggers': 'Track Pants', 'shorts': 'Shorts', 'pants': 'Pants', 'skirt': 'Skirt', 'apparel': 'Casual Wear'}
HSN_CODE_MAP = {'cargo': '62034200', 'joggers': '62034200', 'track pants': '62034200', 'trousers': '62034200', 'tousers': '62034200', 'pants': '62034200', 'jeans': '62034200', 'shorts': '62034200', 'tshirt': '61091000', 'tshirts': '61091000', 'polo tshirt': '61091000', 'shirt': '62052000', 'raincoat': '62011210', 'hoodie': '61101120', 'sweatshirt': '61101120', 'jacket': '62011210', 'women night dress': '61081110', 'night suit': '61081110', 'lounge wear': '61081110', 'under garments': '61081110', 'socks': '61151100', 'co-ord set': '61081110', 'cord set': '61081110', 'gown': '61081110', 'grown': '61081110', 'dress': '61081110', 'kurta': '61081110', 'kurti': '61081110', 'top': '61081110', 'skirt': '62045200', 'apparel': '62034200'}

def get_hsn_code(cat, text_hint=""):
    combined = f"{cat or ''} {text_hint or ''}".lower()
    for key, code in [('cargo', '62034200'), ('track', '62034200'), ('jogger', '62034200'), ('trouser', '62034200'), ('touser', '62034200'), ('jean', '62034200'), ('short', '62034200'), ('polo', '61091000'), ('tshirt', '61091000'), ('t-shirt', '61091000'), ('tee', '61091000'), ('raincoat', '62011210'), ('hoodie', '61101120'), ('sweatshirt', '61101120'), ('jacket', '62011210'), ('night', '61081110'), ('under', '61081110'), ('sock', '61151100'), ('co-ord', '61081110'), ('coord', '61081110'), ('cord', '61081110'), ('gown', '61081110'), ('grown', '61081110'), ('dress', '61081110'), ('kurta', '61081110'), ('kurti', '61081110'), ('shirt', '62052000'), ('pant', '62034200')]:
        if key in combined: return code
    return HSN_CODE_MAP.get(str(cat or '').lower(), '62034200')

def resolve_hsn_with_flag(user_hsn, cat, text_hint=""):
    u = str(user_hsn or '').strip()
    return (u, False) if u else (get_hsn_code(cat, text_hint), True)

def get_item_type_name_from_dropdown(cat):
    return {'co-ord set': 'Outfit Set', 'women night dress': 'Nightgown', 'under garments': 'Underpants', 'socks': 'Socks', 'kurti': 'Tunic', 'gown': 'Dress', 'dress': 'Dress', 'top': 'Top', 'hoodie': 'Hooded Sweatshirt', 'sweatshirt': 'Sweatshirt', 'joggers': 'Sweatpants', 'jeans': 'Jeans', 'cargo': 'Cargo Pants', 'trousers': 'Casual Pants', 'pants': 'Casual Pants', 'shorts': 'Shorts', 'tshirt': 'T-Shirt', 'polo tshirt': 'T-Shirt', 'shirt': 'Casual Shirt', 'kurta': 'Kurta', 'jacket': 'Jacket', 'raincoat': 'Raincoat', 'skirt': 'Skirt', 'apparel': 'Casual Pants'}.get(cat, 'Casual Pants')

def get_style_from_dropdown(cat):
    return {'co-ord set': 'Co-ords', 'kurti': 'A-Line', 'gown': 'Fit & Flare', 'dress': 'Fit & Flare', 'top': 'Regular', 'hoodie': 'Pullover', 'sweatshirt': 'Pullover', 'joggers': 'Jogger', 'cargo': 'Cargo', 'trousers': 'Chino', 'jeans': 'Classic'}.get(cat, 'Modern')

SC_PRODUCT_TYPE = {'co-ord set': 'SUIT', 'women night dress': 'NIGHTGOWN', 'under garments': 'UNDERPANTS', 'socks': 'SOCKS', 'kurti': 'KURTA', 'gown': 'DRESS', 'dress': 'DRESS', 'top': 'SHIRT', 'hoodie': 'SWEATSHIRT', 'sweatshirt': 'SWEATSHIRT', 'jacket': 'COAT', 'raincoat': 'COAT', 'jeans': 'PANTS', 'cargo': 'PANTS', 'trousers': 'PANTS', 'pants': 'PANTS', 'joggers': 'PANTS', 'shorts': 'SHORTS', 'tshirt': 'SHIRT', 'polo tshirt': 'SHIRT', 'shirt': 'SHIRT', 'kurta': 'KURTA', 'skirt': 'SKIRT', 'apparel': 'SHIRT'}
SC_PRODUCT_TYPE_CANDIDATES = {'co-ord set': ['SUIT', 'APPAREL_SET', 'COORDINATED_OUTFIT', 'OUTFIT_SET', 'SALWAR_SUIT_SET', 'TRACK_SUIT', 'DRESS', 'KURTA', 'SHIRT', 'TOP'], 'women night dress': ['NIGHTGOWN', 'PAJAMAS', 'SLEEPWEAR', 'DRESS', 'SUIT'], 'under garments': ['UNDERPANTS', 'UNDERGARMENT_SLIP', 'BRASSIERE', 'SHORTS'], 'socks': ['SOCKS', 'HOSIERY', 'APPAREL'], 'kurti': ['KURTA', 'TUNIC', 'SHIRT', 'TOP', 'DRESS', 'SALWAR_SUIT_SET'], 'kurta': ['KURTA', 'TUNIC', 'SALWAR_SUIT_SET', 'SHIRT'], 'gown': ['DRESS', 'GOWN', 'ONE_PIECE_OUTFIT', 'TUNIC', 'SUIT'], 'dress': ['DRESS', 'ONE_PIECE_OUTFIT', 'JUMPSUIT', 'OVERALLS', 'TUNIC', 'SUIT', 'GOWN'], 'top': ['SHIRT', 'TOP', 'TUNIC', 'BLOUSE', 'SWEATSHIRT', 'KURTA'], 'tshirt': ['SHIRT', 'T_SHIRT', 'TSHIRT', 'TOP', 'SWEATSHIRT'], 'polo tshirt': ['SHIRT', 'T_SHIRT', 'TSHIRT', 'TOP'], 'shirt': ['SHIRT', 'TOP', 'TUNIC', 'KURTA'], 'hoodie': ['SWEATSHIRT', 'HOODIE', 'SWEATER', 'PULLOVER', 'COAT', 'JACKET', 'SHIRT'], 'sweatshirt': ['SWEATSHIRT', 'SWEATER', 'PULLOVER', 'HOODIE', 'COAT', 'SHIRT'], 'jacket': ['COAT', 'JACKET', 'BLAZER', 'OUTERWEAR', 'SWEATSHIRT', 'VEST'], 'raincoat': ['COAT', 'RAINCOAT', 'JACKET', 'OUTERWEAR'], 'jeans': ['PANTS', 'JEANS', 'TROUSERS', 'BOTTOMS', 'OVERALLS', 'SHORTS'], 'cargo': ['PANTS', 'TROUSERS', 'CARGO_PANTS', 'BOTTOMS', 'JEANS', 'SHORTS'], 'trousers': ['PANTS', 'TROUSERS', 'BOTTOMS', 'LEGGINGS', 'JEANS', 'SUIT'], 'pants': ['PANTS', 'TROUSERS', 'BOTTOMS', 'LEGGINGS', 'JEANS'], 'joggers': ['PANTS', 'SWEATPANTS', 'TRACK_PANTS', 'JOGGERS', 'TROUSERS', 'TRACK_SUIT', 'PAJAMAS', 'SHORTS'], 'shorts': ['SHORTS', 'PANTS', 'BOTTOMS', 'UNDERPANTS'], 'skirt': ['SKIRT', 'DRESS', 'PANTS', 'BOTTOMS'], 'apparel': ['SHIRT', 'PANTS', 'SWEATSHIRT', 'KURTA', 'DRESS', 'SUIT', 'COAT', 'SHORTS', 'TUNIC', 'TOP']}

def _prepare_jpeg_for_imgbb(image_bytes):
    if not image_bytes:
        return image_bytes
    try:
        from PIL import ImageOps
        img = Image.open(io.BytesIO(image_bytes))
        if getattr(img, 'format', None) == 'JPEG' and len(image_bytes) <= 350 * 1024 and max(img.size) <= 1800:
            return image_bytes
        try:
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass
        if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
            rgba = img.convert('RGBA')
            bg = Image.new('RGB', rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.split()[3])
            img = bg
        elif img.mode != 'RGB':
            img = img.convert('RGB')
        max_dim = 1600
        if max(img.size) > max_dim:
            resample_filter = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.BICUBIC)
            img.thumbnail((max_dim, max_dim), resample_filter)
        buf = io.BytesIO()
        img.save(buf, format='JPEG', quality=84, optimize=True)
        return buf.getvalue()
    except Exception:
        return image_bytes

def _is_synthetic_hash_url(url, md5_hex=""):
    if not url:
        return True
    s = str(url).strip()
    if 'dropbox.com' in s.lower() or 'ibb.co/' not in s.lower():
        return True
    m = re.search(r'ibb\.co/([A-Za-z0-9]+)/([0-9a-f]{12})\.jpg$', s)
    if m:
        dir_p, file_p = m.group(1), m.group(2)
        if md5_hex and (dir_p.lower() + file_p.lower() == md5_hex[:20].lower()):
            return True
        if re.fullmatch(r'[0-9a-fA-F]{8}', dir_p) and re.fullmatch(r'[0-9a-f]{12}', file_p):
            return True
    return False


def upload_to_imgbb(image_bytes, api_key=None, return_err=False):
    if not image_bytes:
        return (None, "Empty image bytes") if return_err else None
    h = hashlib.md5(image_bytes).hexdigest()
    with _IMG_UPLOAD_LOCK:
        if h in _GLOBAL_IMG_CACHE and _GLOBAL_IMG_CACHE[h] and not _is_synthetic_hash_url(_GLOBAL_IMG_CACHE[h], h):
            return (_GLOBAL_IMG_CACHE[h], None) if return_err else _GLOBAL_IMG_CACHE[h]

    all_candidate_keys = _get_all_imgbb_keys()
    if api_key and str(api_key).strip() and str(api_key).strip() not in all_candidate_keys:
        all_candidate_keys.insert(0, str(api_key).strip())

    now = datetime.now()
    with _IMG_UPLOAD_LOCK:
        for ek in list(_EXHAUSTED_IMGBB_KEYS):
            info = _KEY_EXHAUSTION_DATA.get(ek)
            if info and now >= info.get("reset_at", now):
                _EXHAUSTED_IMGBB_KEYS.discard(ek)
        keys_to_try = [k for k in all_candidate_keys if k not in _EXHAUSTED_IMGBB_KEYS]

    if not keys_to_try:
        err_msg = f"Sabhi {len(all_candidate_keys)} ImgBB API keys ki hourly limit khatam ho chuki hai (ya 0 keys configured hain)."
        return (None, err_msg) if return_err else None

    jpeg_bytes = _prepare_jpeg_for_imgbb(image_bytes)
    b64_str = base64.b64encode(jpeg_bytes).decode('utf-8')
    attempt_logs = []

    for idx, key_use in enumerate(keys_to_try, 1):
        with _IMG_UPLOAD_LOCK:
            if key_use in _EXHAUSTED_IMGBB_KEYS:
                continue
        try:
            res = requests.post(
                "https://api.imgbb.com/1/upload",
                data={"key": key_use, "image": b64_str},
                timeout=(8, 25),
            )
            if res.status_code == 200:
                body = res.json()
                data = body.get('data') or {}
                img_obj = data.get('image') if isinstance(data.get('image'), dict) else {}
                real_url = img_obj.get('url') or data.get('url') or data.get('display_url')
                if real_url:
                    clean_url = str(real_url).strip()
                    with _IMG_UPLOAD_LOCK:
                        _GLOBAL_IMG_CACHE[h] = clean_url
                    return (clean_url, None) if return_err else clean_url
                err_msg = str((body.get('error') or {}).get('message') if isinstance(body.get('error'), dict) else body.get('error') or body)[:150]
            else:
                try:
                    err_body = res.json()
                    err_msg = (err_body.get('error') or {}).get('message') if isinstance(err_body.get('error'), dict) else str(err_body.get('error') or res.text[:150])
                except Exception:
                    err_msg = f"HTTP {res.status_code}: {res.text[:120]}"

            # Key par limit ya error aate hi use 60 min ke liye block karke agli key try karein
            with _IMG_UPLOAD_LOCK:
                _EXHAUSTED_IMGBB_KEYS.add(key_use)
                _KEY_EXHAUSTION_DATA[key_use] = {
                    "exhausted_at": datetime.now(),
                    "reset_at": datetime.now() + timedelta(minutes=60),
                    "error": err_msg
                }
            attempt_logs.append(f"Key #{idx} (...{key_use[-4:]}): {err_msg}")
        except Exception as e:
            attempt_logs.append(f"Key #{idx} (...{key_use[-4:]}): Network/Timeout ({str(e)[:80]})")
            time.sleep(0.3)

    final_err = " | ".join(attempt_logs[-3:]) if attempt_logs else "Unknown ImgBB error"
    with _IMG_UPLOAD_LOCK:
        _THREAD_SAFE_ERRORS.append(final_err)
    return (None, final_err) if return_err else None

def upload_to_imgbb_cached(image_bytes, api_key=None, cache=None, sku_hint="", img_idx=1, return_err=False):
    if not image_bytes:
        return (None, "Empty image") if return_err else None
    h = hashlib.md5(image_bytes).hexdigest()
    cache_key = f"real_imgbb_{h}"
    if cache is not None:
        if cache_key in cache and cache[cache_key] and not _is_synthetic_hash_url(cache[cache_key], h):
            return (cache[cache_key], None) if return_err else cache[cache_key]
        if h in cache and cache[h] and not _is_synthetic_hash_url(cache[h], h):
            cache[cache_key] = cache[h]
            return (cache[h], None) if return_err else cache[h]
    with _IMG_UPLOAD_LOCK:
        if h in _GLOBAL_IMG_CACHE and _GLOBAL_IMG_CACHE[h] and not _is_synthetic_hash_url(_GLOBAL_IMG_CACHE[h], h):
            val = _GLOBAL_IMG_CACHE[h]
            if cache is not None:
                cache[cache_key] = val
                cache[h] = val
            return (val, None) if return_err else val
    url, err = upload_to_imgbb(image_bytes, api_key, return_err=True)
    if url:
        with _IMG_UPLOAD_LOCK:
            _GLOBAL_IMG_CACHE[h] = url
        if cache is not None:
            cache[cache_key] = url
            cache[h] = url
        return (url, None) if return_err else url
    return (None, err) if return_err else None

def batch_upload_listing_images(pl_zip_images, pl_size_charts, ctx, img_cache, pbar=None, status_box=None):
    """
    High-speed parallel upload of all ZIP images & size charts across all backup ImgBB keys.
    Records exact failure reasons in ctx['upload_failures'] if any image fails after checking all keys.
    """
    tasks = []
    for fld, sc_info in (pl_size_charts or {}).items():
        if isinstance(sc_info, dict) and sc_info.get('bytes'):
            tasks.append(('sc', fld, 0, sc_info.get('filename', 'size_chart.jpg'), sc_info['bytes']))

    for fld, img_tuples in (pl_zip_images or {}).items():
        for idx_im, (iname, ibytes) in enumerate(img_tuples, start=1):
            tasks.append(('img', fld, idx_im, iname, ibytes))

    total_tasks = len(tasks)
    if total_tasks == 0:
        return

    ctx.setdefault('live_links_cache', {})
    ctx.setdefault('size_chart_urls', {})
    ctx.setdefault('upload_failures', [])

    def _do_upload(item):
        t_type, fld, idx, iname, ibytes = item
        url, err = upload_to_imgbb_cached(ibytes, None, img_cache, sku_hint=fld, img_idx=idx, return_err=True)
        return (t_type, fld, idx, iname, url, err)

    completed = 0
    folder_results = {}
    for fld in (pl_zip_images or {}):
        folder_results[fld] = []

    with concurrent.futures.ThreadPoolExecutor(max_workers=5) as executor:
        futures = {executor.submit(_do_upload, item): item for item in tasks}
        for fut in concurrent.futures.as_completed(futures):
            completed += 1
            if pbar:
                try: pbar.progress(completed / total_tasks)
                except Exception: pass
            if status_box:
                try: status_box.text(f"⚡ Live uploading images to ImgBB CDN: {completed}/{total_tasks} completed...")
                except Exception: pass
            try:
                t_type, fld, idx, iname, url, err = fut.result()
                if not url:
                    ctx['upload_failures'].append({
                        "Folder / SKU": str(fld),
                        "Image File": f"{iname} ({'Size Chart' if t_type == 'sc' else f'Image {idx}'})",
                        "Issue / Reason": str(err or "All ImgBB keys failed")
                    })
                elif t_type == 'sc':
                    for k in [fld, clean_sku_name(fld), str(fld).strip(), str(fld).lower(), clean_sku_name(fld).lower()]:
                        ctx['size_chart_urls'][k] = url
                    if not ctx.get('size_chart_cdn_url'):
                        ctx['size_chart_cdn_url'] = url
                elif t_type == 'img':
                    folder_results.setdefault(fld, []).append((idx, url))
            except Exception as e:
                ctx['upload_failures'].append({
                    "Folder / SKU": "Batch Worker",
                    "Image File": "-",
                    "Issue / Reason": str(e)
                })

    for fld, items in folder_results.items():
        sorted_urls = [u for idx, u in sorted(items, key=lambda x: x[0]) if u]
        if sorted_urls:
            for k in [fld, str(fld).strip(), clean_sku_name(fld), pl_clean_sku_name(fld), pl_extract_style_code(fld), str(fld).lower(), clean_sku_name(fld).lower(), pl_clean_sku_name(fld).lower(), pl_extract_style_code(fld).lower()]:
                ctx['live_links_cache'][k] = sorted_urls

@st.dialog("⚠️ Kuch Images Upload Nahi Ho Saki (ImgBB Issue)", width="large")
def show_upload_issue_popup(failures, file_bytes, file_name):
    total_k = len(_get_all_imgbb_keys())
    st.error(f"Sabhi **{total_k}** ImgBB API keys check karne ke baad bhi **{len(failures)}** image(s) ka link nahi ban paya. Isliye un cells ko blank chhoda gaya hai.")
    st.write("**Kya problem aayi (Exact Error Details):**")
    st.dataframe(failures, use_container_width=True)
    st.info("💡 **Aapke paas 2 options hain:**\n1. Niche button se ye file **abhi download** kar lein (baki saara data 100% bhara hua hai).\n2. Ya fir Sidebar me nayi ImgBB API key paste karke dubara Generate karein.")
    st.download_button(
        label=f"📥 Fir Bhi File Download Karein ({file_name})",
        data=file_bytes,
        file_name=file_name,
        mime=_mime_for(file_name),
        type="primary",
        key=f"popup_force_dl_{hashlib.md5(file_bytes[:512]).hexdigest()}"
    )

def _resolve_validation_formula(ws, f1):
    f1 = str(f1 or '').strip()
    if f1.startswith('"') and f1.endswith('"'): return [o.strip() for o in f1[1:-1].split(',') if o.strip()]
    if ',' in f1 and '!' not in f1 and ':' not in f1: return [o.strip() for o in f1.split(',') if o.strip()]
    ref = f1[1:] if f1.startswith('=') else f1
    if '!' not in ref and ':' not in ref:
        dn = None
        try:
            dns = ws.parent.defined_names
            try: dn = dns.get(ref)
            except Exception: dn = dns[ref] if ref in dns else None
        except Exception: dn = None
        if dn is not None: ref = (getattr(dn, 'attr_text', '') or getattr(dn, 'value', '') or '').split(',')[0].strip().lstrip('=')
    if '!' in ref:
        try:
            sheet_part, rng = ref.rsplit('!', 1)
            target = ws.parent[sheet_part.strip("'")]
        except Exception: return []
    else: target, rng = ws, ref
    rng = rng.replace('$', '')
    if ':' not in rng: return []
    try:
        vals = []
        for row in target[rng]:
            if not isinstance(row, tuple): row = (row,)
            for c in row:
                if c.value not in (None, ''): vals.append(str(c.value).strip())
        return vals
    except Exception: return []

def build_sheet_dropdown_map(ws):
    wb = getattr(ws, 'parent', None)
    if not wb: return {}
    defined_ranges = {}
    if hasattr(wb, 'defined_names'):
        for name, dn in wb.defined_names.items():
            ref = getattr(dn, 'attr_text', '') or getattr(dn, 'value', '') or ''
            defined_ranges[name.lower()] = ref.split(',')[0].strip().lstrip('=')

    def resolve_ref(ref_str, pt=''):
        ref = str(ref_str or '').strip().lstrip('=')
        if not ref: return []
        if ref.startswith('"') and ref.endswith('"'):
            return [x.strip() for x in ref[1:-1].split(',') if x.strip()]
        if ',' in ref and not any(ch in ref for ch in '()&[]$=<>!'):
            return [x.strip() for x in ref.split(',') if x.strip()]
        if '(' in ref:
            m = re.findall(r'"([a-zA-Z0-9_.#-]+)"', ref)
            candidates = []
            for cand in m:
                if len(cand) > 3 and not cand.startswith('_'):
                    if pt: candidates.append((pt.lower() + cand.lower()))
                    candidates.append(cand.lower())
            resolved = None
            for c in candidates:
                if c in defined_ranges:
                    resolved = defined_ranges[c]; break
                for dn_name in defined_ranges:
                    if dn_name.endswith(c):
                        resolved = defined_ranges[dn_name]; break
                if resolved: break
            if resolved: ref = resolved
            else: return []

        if ref.lower() in defined_ranges:
            ref = defined_ranges[ref.lower()]
        target_ws = ws
        if '!' in ref:
            try:
                s_part, rng_part = ref.rsplit('!', 1)
                s_clean = s_part.strip("'")
                if s_clean in wb.sheetnames:
                    target_ws = wb[s_clean]
                    ref = rng_part
            except Exception: pass
        rng_clean = ref.replace('$', '')
        if ':' in rng_clean:
            try:
                vals = []
                for row in target_ws[rng_clean]:
                    if not isinstance(row, tuple): row = (row,)
                    for cell in row:
                        if cell.value not in (None, ''):
                            vals.append(str(cell.value).strip())
                return vals
            except Exception: pass
        return []

    dd_map = {}
    r1_val = str(ws.cell(1, 1).value or '')
    m_pt = re.search(r'producttype[=":\s]+([a-zA-Z0-9_-]+)', r1_val, re.IGNORECASE)
    primary_pt = m_pt.group(1).upper() if m_pt else ''
    if not primary_pt:
        for r in (5, 6, 7):
            val = str(ws.cell(r, 2).value or '').strip()
            if val and val.isupper() and len(val) >= 3:
                primary_pt = val; break

    try: dvs = ws.data_validations.dataValidation
    except Exception: dvs = []
    for dv in dvs:
        if dv.formula1:
            opts = resolve_ref(dv.formula1, pt=primary_pt)
            if opts:
                opts = [o for o in opts if str(o).strip().lower() not in {'', 'select', 'select one', 'choose', 'choose one', 'dropdown'}]
                for rng in dv.sqref.ranges:
                    for c in range(rng.min_col, rng.max_col + 1):
                        dd_map.setdefault(c, []).extend(opts)

    if 'Dropdown Lists' in wb.sheetnames:
        ws_dd = wb['Dropdown Lists']
        for c in range(1, ws.max_column + 1):
            attr = str(ws.cell(5, c).value or '').strip()
            k_norm = _norm_amazon_key(attr)
            collected = []
            for dd_c in range(1, ws_dd.max_column + 1):
                dd_attr = str(ws_dd.cell(3, dd_c).value or '').strip()
                dd_norm = _norm_amazon_key(dd_attr)
                if (attr and dd_attr and attr.lower() == dd_attr.lower()) or (k_norm and dd_norm and k_norm == dd_norm):
                    vals = [ws_dd.cell(r, dd_c).value for r in range(4, ws_dd.max_row + 1) if ws_dd.cell(r, dd_c).value not in (None, '')]
                    vals = [str(v).strip() for v in vals if str(v).strip() != '']
                    if vals: collected.extend(vals)
            if collected:
                combined = list(dict.fromkeys(collected))
                if c not in dd_map:
                    dd_map[c] = combined
                else:
                    dd_map[c] = list(dict.fromkeys(dd_map[c] + combined))

    return dd_map

def get_dropdown_options_for_column(ws, col_idx):
    if not hasattr(ws, '_cached_dd_map'):
        ws._cached_dd_map = build_sheet_dropdown_map(ws)
    return ws._cached_dd_map.get(col_idx)

def smart_pick_dropdown_value(options, desired=None, header_name="", cat="apparel", gender="Women", ai_data=None, fallback=None):
    if not options:
        return desired if desired is not None else fallback
    ai_data = ai_data or {}
    str_opts = [str(o).strip() for o in options if o not in (None, '') and str(o).strip()]
    if not str_opts:
        return desired if desired is not None else fallback

    d_str = str(desired).strip() if desired not in (None, '') else ''
    d_low = d_str.lower()
    lower_opts = {o.lower(): o for o in str_opts}
    if d_low and d_low in lower_opts: return lower_opts[d_low]

    if d_low:
        norm_size = {'xxl': '2xl', 'xxxl': '3xl', 'xxxxl': '4xl', 'xxxxxl': '5xl'}.get(d_low, d_low)
        if d_low in ('xxl', '2xl'):
            opt_2xl = next((o for o in str_opts if '2xl (2x_l)' in o.lower()), None)
            if opt_2xl: return opt_2xl
        for o in str_opts:
            clean_o = re.sub(r'\s*\([^)]*\)', '', o).strip().lower()
            if clean_o in (d_low, norm_size):
                if 'jaspo' not in o.lower():
                    return o
            if o.lower().startswith(f"{d_low} (") or o.lower().startswith(f"{norm_size} ("):
                if 'jaspo' not in o.lower():
                    return o

        d_norm = re.sub(r'[^a-z0-9]+', '', d_low)
        norm_opts = {re.sub(r'[^a-z0-9]+', '', o.lower()): o for o in str_opts}
        if d_norm in norm_opts: return norm_opts[d_norm]
        for o in str_opts:
            if len(d_low) >= 4 and (d_low in o.lower() or o.lower() in d_low):
                return o

    h_low = str(header_name or '').lower()
    cat_low = str(cat or 'apparel').lower()

    if 'length' in h_low and not any(k in h_low for k in ['uom', 'unit', 'dimension', 'sleeve', 'package', 'article', 'front', 'inseam', 'outseam']):
        d_num = None
        if desired not in (None, ''):
            m = re.search(r'(\d+(?:\.\d+)?)', str(desired))
            if m: d_num = float(m.group(1))
        has_full = next((o for o in str_opts if 'full' in o.lower()), None)
        has_ankle = next((o for o in str_opts if 'ankle' in o.lower()), None)
        has_calf = next((o for o in str_opts if any(w in o.lower() for w in ['calf', 'knee', 'capri', 'short'])), None)
        if d_num is not None:
            if d_num >= 37.5 and has_full: return has_full
            if 33.0 <= d_num < 37.5 and has_ankle: return has_ankle
            if d_num < 33.0 and has_calf: return has_calf
        ai_len = ai_data.get('length_type', '')
        if ai_len:
            for o in str_opts:
                if ai_len.lower() in o.lower() or o.lower() in ai_len.lower(): return o
        if has_full and cat_low in ('jeans', 'trousers', 'cargo', 'joggers', 'pants'):
            return has_full
        if has_ankle and cat_low in ('jeans', 'trousers', 'cargo'):
            return has_ankle

    if 'distress' in h_low:
        ai_dist = ai_data.get('distress', '')
        for o in str_opts:
            if ai_dist and (ai_dist.lower() in o.lower() or o.lower() in ai_dist.lower()): return o
        has_clean = next((o for o in str_opts if any(k in o.lower() for k in ['clean', 'no', 'none', 'regular'])), None)
        if has_clean: return has_clean

    if 'wash' in h_low and 'care' not in h_low:
        ai_wash = ai_data.get('wash', '')
        for o in str_opts:
            if ai_wash and (ai_wash.lower() in o.lower() or o.lower() in ai_wash.lower()): return o
        has_sc = next((o for o in str_opts if 'solid clean' in o.lower() or 'clean' in o.lower() or 'light wash' in o.lower()), None)
        if has_sc: return has_sc

    if 'rise' in h_low:
        ai_rise = ai_data.get('waist_rise', 'Mid Rise')
        for o in str_opts:
            if ai_rise and (ai_rise.lower() in o.lower() or o.lower() in ai_rise.lower()): return o
        has_mid = next((o for o in str_opts if 'mid' in o.lower()), None)
        if has_mid: return has_mid

    if 'waist type' in h_low:
        ai_wt = ai_data.get('waist_type', '')
        for o in str_opts:
            if ai_wt and (ai_wt.lower() in o.lower() or o.lower() in ai_wt.lower()): return o
        if cat_low in ('jeans', 'trousers', 'cargo', 'pants'):
            has_fly = next((o for o in str_opts if any(w in o.lower() for w in ['button', 'fly', 'fixed', 'flexi'])), None)
            if has_fly: return has_fly
        elif cat_low == 'joggers':
            has_drw = next((o for o in str_opts if any(w in o.lower() for w in ['drawstring', 'elastic'])), None)
            if has_drw: return has_drw

    if 'stretch' in h_low:
        ai_str = ai_data.get('stretch', '')
        for o in str_opts:
            if ai_str and (ai_str.lower() in o.lower() or o.lower() in ai_str.lower()): return o
        if 'jegg' in cat_low or cat_low == 'jeans':
            has_str = next((o for o in str_opts if any(w in o.lower() for w in ['stretch', 'moderate'])), None)
            if has_str: return has_str
        has_non = next((o for o in str_opts if 'non' in o.lower()), None)
        if has_non: return has_non

    if 'product name' in h_low or 'item name' in h_low:
        tokens = [cat_low] + cat_low.split()
        for o in str_opts:
            if any(t in o.lower() for t in tokens): return o

    if 'style type' in h_low or 'fit' in h_low:
        ai_fit = ai_data.get('fit_type', '')
        if ai_fit:
            for o in str_opts:
                if ai_fit.lower() in o.lower() or o.lower() in ai_fit.lower(): return o

    if any(k in h_low for k in ['fabric', 'material']):
        ai_mat = ai_data.get('material', '')
        if ai_mat:
            for o in str_opts:
                if ai_mat.lower() in o.lower() or o.lower() in ai_mat.lower(): return o

    if 'pattern' in h_low:
        ai_pat = ai_data.get('pattern', 'Solid')
        for o in str_opts:
            if ai_pat.lower() in o.lower() or o.lower() in ai_pat.lower(): return o

    if any(k in h_low for k in ['color', 'colour']):
        col_cand = ai_data.get('color', '')
        if col_cand:
            for o in str_opts:
                if col_cand.lower() in o.lower() or o.lower() in col_cand.lower(): return o

    if 'sleeve' in h_low:
        ai_slv = ai_data.get('sleeve_length', '')
        if ai_slv:
            for o in str_opts:
                if any(w in o.lower() for w in ['full', 'long']) and any(w in ai_slv.lower() for w in ['full', 'long']): return o
                if 'short' in o.lower() and 'short' in ai_slv.lower(): return o
                if 'sleeveless' in o.lower() and 'sleeveless' in ai_slv.lower(): return o

    if 'pocket' in h_low:
        poc = get_pocket_for_cat(cat_low)
        for o in str_opts:
            if poc.lower() in o.lower() or o.lower() in poc.lower(): return o

    if 'country' in h_low:
        has_ind = next((o for o in str_opts if 'india' in o.lower()), None)
        if has_ind: return has_ind

    cand = str(desired if desired not in (None, '') else (fallback or '')).strip()
    if cand:
        close = difflib.get_close_matches(cand, str_opts, n=1, cutoff=0.7)
        if close: return close[0]
        if desired not in (None, ''): return desired

    return str_opts[0]

def pick_dropdown_value(ws, col_idx, desired, fallback=None):
    opts = get_dropdown_options_for_column(ws, col_idx) if col_idx else None
    if not opts: return desired if desired is not None else fallback
    return smart_pick_dropdown_value(opts, desired=desired, fallback=fallback)

def pick_vc_dropship_vendor_code(ws, col_idx):
    options = get_dropdown_options_for_column(ws, col_idx) if col_idx else None
    if options:
        for o in options:
            if 'dropship' in str(o).lower(): return o
        return options[0]
    return "J B fashion -- Surat -- Dropship, in_pd-ravi_apparel, JBZ54"

def resolve_sc_product_type_for_row(ws_sc, sc_prod_type_col, raw_prod_type="", sheet_name="", item_type="", model_name="", item_name=""):
    options = get_dropdown_options_for_column(ws_sc, sc_prod_type_col) if sc_prod_type_col else None
    norm_opts = {}
    if options:
        for o in options:
            no = re.sub(r'[\s_\-]+', '', str(o).strip().upper())
            if no and no not in norm_opts: norm_opts[no] = o
    if raw_prod_type and str(raw_prod_type).strip():
        rp = str(raw_prod_type).strip()
        if not options: return rp
        nrp = re.sub(r'[\s_\-]+', '', rp.upper())
        if nrp in norm_opts: return norm_opts[nrp]
    cat = detect_product_category(f"{sheet_name} {item_type} {model_name}", str(item_name or ""), str(sheet_name or ""))
    candidates = list(SC_PRODUCT_TYPE_CANDIDATES.get(cat, SC_PRODUCT_TYPE_CANDIDATES['apparel']))
    default_pt = SC_PRODUCT_TYPE.get(cat, 'SHIRT')
    if default_pt not in candidates: candidates.insert(0, default_pt)
    sheet_base = re.sub(r'^template[\s_\-]*', '', str(sheet_name or '').strip(), flags=re.IGNORECASE)
    sheet_clean = re.sub(r'[\s_\-]+', '', sheet_base.upper())
    if options:
        if sheet_clean:
            for sc_try in (sheet_clean, sheet_clean.rstrip('S'), sheet_clean + 'S'):
                if sc_try in norm_opts: return norm_opts[sc_try]
        for cand in candidates:
            nc = re.sub(r'[\s_\-]+', '', cand.upper())
            if nc in norm_opts: return norm_opts[nc]
            for no, orig_o in norm_opts.items():
                if nc in no or no in nc: return orig_o
        return pick_dropdown_value(ws_sc, sc_prod_type_col, default_pt, options[0])
    return default_pt

KNOWN_POCKETS = ['Kangaroo Pocket', 'Cargo Pocket', 'Five Pocket', 'Side Pocket', 'No Pocket', 'Welt Pocket', 'Chest Pocket', 'Slash Pocket', 'Flap Pocket', 'Utility Pocket']
AI_CAT_MAP = {'co-ord': 'co-ord set', 'coord': 'co-ord set', 'cord set': 'co-ord set', 'two piece': 'co-ord set', 'hooded sweatshirt': 'hoodie', 'hooded': 'hoodie', 'hood': 'hoodie', 'pullover': 'hoodie', 'sweat shirt': 'sweatshirt', 'sweater': 'sweatshirt', 'crewneck': 'sweatshirt', 't-shirt': 'tshirt', 'tshirt': 'tshirt', 'tee': 'tshirt', 'polo': 'polo tshirt', 'polo t-shirt': 'polo tshirt', 'denim': 'jeans', 'denim jeans': 'jeans', 'denim pants': 'jeans', 'pants': 'trousers', 'tousers': 'trousers', 'chinos': 'trousers', 'formal pants': 'trousers', 'track pants': 'joggers', 'trackpants': 'joggers', 'sweatpants': 'joggers', 'kurtis': 'kurti', 'kurtha': 'kurta', 'gown': 'gown', 'grown': 'gown', 'dresses': 'dress', 'night dress': 'women night dress', 'woomen night dress': 'women night dress', 'undergarments': 'under garments', 'sock': 'socks', 'tops': 'top'}

def guess_mime(filename):
    low = str(filename or '').lower()
    return 'image/png' if low.endswith('.png') else ('image/webp' if low.endswith('.webp') else 'image/jpeg')

def extract_json_from_text(text):
    if not text: return None
    try:
        m = re.search(r'\{[\s\S]*\}', text)
        if m: return json.loads(m.group(0))
    except Exception: pass
    return None

def get_vision_prompt(folder_hint=""):
    cats = ", ".join(CATEGORY_OPTIONS)
    hint_line = f'Folder/SKU name hint: "{folder_hint}". If the folder name explicitly mentions a color, prioritize that exact color.\n' if folder_hint else ""
    return (
        "You are an expert e-commerce fashion cataloger. Visually inspect ONLY the MAIN GARMENT fabric worn by the model (ignore background, props, skin tone, shoes, or inner tee).\n"
        "CRITICAL COLOR ACCURACY RULES:\n"
        "1. Compensate for warm/yellow studio lighting! Do NOT confuse Green, Pista (mint/pastel green), Sage, Olive, or Sea Green garments with Yellow, Mustard, or Beige.\n"
        "2. Check the true fabric color in shaded folds: if it has a green/mint/sage/olive hue, output Green, Pista, Olive, or Sea Green. Only output Yellow or Mustard if the garment is genuinely bright yellow/golden.\n"
        + hint_line +
        'Output ONLY a valid JSON object:\n'
        '{"category": "<One of: ' + cats + '>", "gender": "<Women or Men>", "color": "<Black, Blue, Navy, LightBlue, DarkBlue, SkyBlue, Beige, Grey, LightGrey, DarkGrey, White, Off White, Olive, Green, Pista, Sea Green, Brown, Coffee, Khaki, Cream, Maroon, Red, Yellow, Mustard, Orange, Lavender, Purple, Teal, Wine, Peach, Pink>", "pocket": "<Kangaroo Pocket / Cargo Pocket / Five Pocket / Side Pocket / Welt Pocket / Chest Pocket / Slash Pocket / No Pocket>", "material": "<Cotton, Cotton Blend, Polycotton, Polyester, Fleece, Rayon, Denim, Crepe, Georgette, Silk, Linen, Knit>", "fabric_detail": "<100% Cotton, Cotton Blend, Polycotton, Soft Fleece, Polyester, Rayon>", "sleeve_length": "<Full Sleeve / Long Sleeve / Short Sleeve / 3/4 Sleeve / Sleeveless>", "pattern": "<Solid / Printed / Striped / Checked / Embroidered / Washed / Floral / Self Design>", "print_type": "<Solid / Botanical / Floral / Striped / Checked / Embroidered>", "neck_collar": "<Cuban Collar / Slim Collar / Mandarin / Spread Collar / Round Neck / Polo Neck / Hood>", "fit_type": "<Relaxed / Regular / Slim / Loose>", "occasion": "<Casual / Ethnic / Formal / Evening / Sports / Loungewear>", "season": "<Summer / Winter / Core / All Season>", "season_code": "<Summer / Winter / AW / SS / Core>", "product_group": "<Casual / Western / Ethnic / Evening / Loungewear>", "bottomwear_type": "<Capris / Pyjamas / Shorts / Trousers/Pants / Jeans>", "length_type": "<Full length / Ankle length / Mid-Calf length / Knee length / Crop / Regular>", "waist_rise": "<Mid Rise / High Rise / Low Rise>", "waist_type": "<Fly with button closure / Elasticated waist / Drawstring waist / Flexi waist / Fixed waist>", "stretch": "<Stretch / Non-stretch / Moderate Stretchability / High Stretchability>", "distress": "<Clean / Light Distress / Mid Distress / Heavy Distress>", "wash": "<Solid Clean / Light Wash / Mid Wash / Dark Wash / Stone Wash / Acid Wash>"}'
    )

def _record_api_error(provider, message):
    _api_errors[provider] = str(message)[:1200]

def _response_error(res):
    try:
        body = res.json()
        detail = body.get("error", body) if isinstance(body, dict) else body
        return f"HTTP {res.status_code}: {json.dumps(detail, ensure_ascii=False)[:1000]}"
    except Exception:
        return f"HTTP {res.status_code}: {res.text[:1000]}"

def pl_call_gemini_api(prompt, image_bytes, img_name):
    if not GEMINI_API_KEY or not image_bytes: return None
    b64 = base64.b64encode(image_bytes).decode("utf-8")
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_VISION_MODEL}:generateContent"
    payload = {
        "contents": [{"parts": [
            {"text": prompt},
            {"inline_data": {"mime_type": guess_mime(img_name), "data": b64}},
        ]}],
        "generationConfig": {"temperature": 0.0, "maxOutputTokens": 1500, "responseMimeType": "application/json"},
    }
    try:
        res = requests.post(url, params={"key": GEMINI_API_KEY}, json=payload, timeout=(10, 60))
        if not res.ok:
            _record_api_error("Gemini", _response_error(res)); return None
        candidates = res.json().get("candidates") or []
        if not candidates:
            _record_api_error("Gemini", "No candidates returned"); return None
        text = "".join(str(x.get("text", "")) for x in (candidates[0].get("content") or {}).get("parts") or [])
        result = extract_json_from_text(text)
        if result is None: _record_api_error("Gemini", "Model returned non-JSON output")
        return result
    except requests.RequestException as e: _record_api_error("Gemini", f"Network/timeout error: {e}")
    except Exception as e: _record_api_error("Gemini", f"Unexpected error: {e}")
    return None

def pl_call_nvidia_api(prompt, image_bytes, img_name):
    if not NVIDIA_API_KEY or not image_bytes or not NVIDIA_MODEL: return None
    data_url = f"data:{guess_mime(img_name)};base64,{base64.b64encode(image_bytes).decode('utf-8')}"
    payload = {"model": NVIDIA_MODEL, "messages": [{"role": "user", "content": [
        {"type": "text", "text": prompt}, {"type": "image_url", "image_url": {"url": data_url}}
    ]}], "temperature": 0.1, "max_tokens": 1500, "stream": False, "chat_template_kwargs": {"enable_thinking": False}}
    try:
        res = requests.post("https://integrate.api.nvidia.com/v1/chat/completions", headers={"Authorization": f"Bearer {NVIDIA_API_KEY}", "Content-Type": "application/json"}, json=payload, timeout=(10, 90))
        if not res.ok:
            _record_api_error("NVIDIA", _response_error(res)); return None
        choices = res.json().get("choices") or []
        if not choices:
            _record_api_error("NVIDIA", "No choices returned"); return None
        text = choices[0].get("message", {}).get("content", "")
        result = extract_json_from_text(text)
        if result is None: _record_api_error("NVIDIA", "Model returned non-JSON output")
        return result
    except requests.RequestException as e: _record_api_error("NVIDIA", f"Network/timeout error: {e}")
    except Exception as e: _record_api_error("NVIDIA", f"Unexpected error: {e}")
    return None

def pl_call_groq_api(prompt, image_bytes, img_name):
    if not GROQ_API_KEY or not image_bytes: return None
    data_url = f"data:{guess_mime(img_name)};base64,{base64.b64encode(image_bytes).decode('utf-8')}"
    payload = {"model": GROQ_VISION_MODEL, "messages": [{"role": "user", "content": [
        {"type": "text", "text": prompt}, {"type": "image_url", "image_url": {"url": data_url}}
    ]}], "temperature": 0.1, "max_completion_tokens": 1500, "response_format": {"type": "json_object"}}
    try:
        res = requests.post("https://api.groq.com/openai/v1/chat/completions", headers={"Authorization": f"Bearer {GROQ_API_KEY}", "Content-Type": "application/json"}, json=payload, timeout=(10, 60))
        if not res.ok:
            _record_api_error("Groq", _response_error(res)); return None
        choices = res.json().get("choices") or []
        if not choices:
            _record_api_error("Groq", "No choices returned"); return None
        text = choices[0].get("message", {}).get("content", "")
        result = extract_json_from_text(text)
        if result is None: _record_api_error("Groq", "Model returned non-JSON output")
        return result
    except requests.RequestException as e: _record_api_error("Groq", f"Network/timeout error: {e}")
    except Exception as e: _record_api_error("Groq", f"Unexpected error: {e}")
    return None

def multi_ai_vision_detect(image_bytes, img_name, folder_hint="", all_img_tuples=None):
    prompt = get_vision_prompt(folder_hint)
    px_src = all_img_tuples if all_img_tuples else image_bytes
    for fn, p in [(pl_call_gemini_api, "Gemini"), (pl_call_nvidia_api, "NVIDIA"), (pl_call_groq_api, "Groq")]:
        res = fn(prompt, image_bytes, img_name)
        if res and isinstance(res, dict) and (res.get('category') or res.get('color')):
            res['color'] = canonicalize_ai_color(res.get('color'), folder_name=folder_hint, image_bytes=px_src)
            return res, p
    return {'color': detect_color(folder_hint, image_bytes=px_src)}, "Pixel/Folder-Fallback"

def canonicalize_ai_category(cat_str):
    cat = AI_CAT_MAP.get(str(cat_str or '').strip().lower().replace('-', ' ').strip(), str(cat_str or '').strip().lower().replace('-', ' ').strip())
    if cat in CATEGORY_OPTIONS: return cat
    close = difflib.get_close_matches(cat, CATEGORY_OPTIONS, n=1, cutoff=0.6)
    return close[0] if close else 'apparel'

def canonicalize_ai_pocket(p_str):
    p = str(p_str or '').strip()
    if not p: return None
    for k in KNOWN_POCKETS:
        if k.lower() == p.lower(): return k
    close = difflib.get_close_matches(p, KNOWN_POCKETS, n=1, cutoff=0.5)
    return close[0] if close else p.title()

def run_vision_detection(zip_images_data):
    results, failed = {}, []
    folders = [f for f in zip_images_data.keys() if zip_images_data.get(f)]
    if not folders: return results, failed
    progress, status = st.progress(0.0), st.empty()
    for i, fld in enumerate(folders):
        cs = clean_sku_name(fld)
        img_tuples = zip_images_data[fld]
        img_name, img_bytes = img_tuples[0]
        status.info(f"🤖 AI analyzing garment image & attributes: **{cs}** ({i+1}/{len(folders)})...")
        data, provider = multi_ai_vision_detect(img_bytes, img_name, folder_hint=fld, all_img_tuples=img_tuples)
        if data and data.get('category'):
            cat = canonicalize_ai_category(data.get('category'))
            col = canonicalize_ai_color(data.get('color'), folder_name=fld, image_bytes=img_tuples)
            poc = canonicalize_ai_pocket(data.get('pocket'))
            gen = "Women" if str(data.get('gender')).lower().startswith('w') else "Men"
            mat = str(data.get('material') or '').strip().title()
            if not mat or (mat.lower() == 'denim' and cat != 'jeans'): mat = DEFAULT_CATEGORY_FABRICS.get(cat, 'Cotton Blend')
            fab_det = str(data.get('fabric_detail') or f"100% {mat}").title()
            sleeve = str(data.get('sleeve_length') or ('Long Sleeve' if cat in ['hoodie', 'sweatshirt'] else 'Short Sleeve')).title()
            pattern = str(data.get('pattern') or 'Solid').title()
            results[cs] = {'category': cat, 'color': col, 'pocket': poc, 'gender': gen, 'material': mat, 'fabric_detail': fab_det, 'sleeve_length': sleeve, 'pattern': pattern, 'print_type': str(data.get('print_type') or pattern).title(), 'neck_collar': str(data.get('neck_collar') or '').title(), 'fit_type': str(data.get('fit_type') or 'Relaxed').title(), 'occasion': str(data.get('occasion') or 'Casual').title(), 'season': str(data.get('season') or 'Core').title(), 'season_code': str(data.get('season_code') or data.get('season') or 'Core').title(), 'product_group': str(data.get('product_group') or 'Casual').title(), 'bottomwear_type': str(data.get('bottomwear_type') or 'Pyjamas').title(), 'length_type': str(data.get('length_type') or 'Full length').title(), 'waist_rise': str(data.get('waist_rise') or 'Mid Rise').title(), 'waist_type': str(data.get('waist_type') or 'Fly with button closure').title(), 'stretch': str(data.get('stretch') or 'Stretch').title(), 'distress': str(data.get('distress') or 'Clean').title(), 'wash': str(data.get('wash') or 'Solid Clean').title(), 'ai_source': provider}
        else:
            results[cs] = {'color': detect_color(fld, image_bytes=img_tuples), 'ai_source': 'Pixel/Folder-Fallback'}
            failed.append(cs)
        time.sleep(0.2)
        progress.progress(min((i + 1) / len(folders), 1.0))
    progress.empty(); status.empty()
    return results, failed

def _limit_desc_200(text):
    s = re.sub(r'\s+', ' ', str(text or '')).strip()
    if len(s) <= DESC_MAX_LEN: return s
    cut = s[:DESC_MAX_LEN].rsplit(' ', 1)[0].rstrip('.,;:- ')
    return (cut + '.') if len(cut) < DESC_MAX_LEN else s[:DESC_MAX_LEN]

def _user_kw_list(user_kw): return [k.strip() for k in user_kw.replace(';', ',').split(',') if k.strip()] if user_kw else []

def build_vendor_title(brand, category, full_sku, user_kw="", limit=75, gender="Women"):
    b = f"{brand} " if brand else ""
    cat_str, sku_part = CATEGORY_LABELS.get(category, category.title()), f"({full_sku})"
    kws = _user_kw_list(user_kw)
    kw_candidate = kws[0] if kws else ""
    target_str = "for women" if gender == "Women" else "for men"
    if kw_candidate:
        opt1 = f"{b}{cat_str} {target_str} | {kw_candidate} {sku_part}".strip()
        if len(opt1) <= limit: title = opt1
        else:
            opt2 = f"{b}{kw_candidate} {sku_part}".strip()
            title = opt2 if len(opt2) <= limit else f"{b}{cat_str} {sku_part}".strip()
    else: title = f"{b}{cat_str} {target_str} | casual wear {sku_part}".strip()
    return title[:limit].rstrip()

def build_sc_title(brand, cat, full_sku, user_kw="", limit=150, gender="Women"):
    b = f"{brand} " if brand else ""
    label = CATEGORY_LABELS.get(cat, str(cat).title() if cat else "Casual Wear")
    kws = _user_kw_list(user_kw)
    g_prefix = "Women's" if gender == "Women" else "Men's"
    base = f"{b}{g_prefix} {label} for Casual Wear"
    for n in range(min(3, len(kws)), -1, -1):
        t = f"{base} | {', '.join(kws[:n])} ({full_sku})" if n else f"{base} ({full_sku})"
        if len(t) <= limit: return t
    return t[:limit]

def generate_generic_keywords_200(cat, det_col, user_kw, gender="Women"):
    if user_kw:
        kws, unique = _user_kw_list(user_kw), []
        for k in kws:
            if k.lower() not in [x.lower() for x in unique]: unique.append(k)
        return "; ".join(unique)[:200]
    g_str = "women" if gender == "Women" else "men"
    cat_label = CATEGORY_LABELS.get(cat, cat)
    return "; ".join([f"{g_str} {cat_label}", f"{det_col} {cat_label}", f"casual wear for {g_str}", "comfortable fit", "daily wear", "stylish modern wear", "breathable fabric"])[:200]

def build_freehand_bullets_and_desc(cat, brand, gender="Women", det_mat="Cotton Blend"):
    b_prefix = f"{brand} " if brand else ""
    cat_label = CATEGORY_LABELS.get(cat, str(cat).title() if cat else "Casual Wear")
    g_str = "Women's" if gender == "Women" else "Men's"
    if cat == 'co-ord set':
        bullets = [f"PREMIUM SOFT FABRIC: Crafted from high-grade, breathable {det_mat} ensuring all-day comfort and a soft skin feel.", "ELEGANT 2-PIECE CO-ORD SET: Features a coordinated matching silhouette designed for effortlessly chic casual styling.", "VERSATILE EVERYDAY WEAR: Perfect for outings, travel, lounge sessions, brunches, and relaxed casual gatherings.", "COMFORTABLE ERGONOMIC FIT: Tailored cut provides ease of movement and all-day flattering drape.", "WASH & CARE: Easy gentle machine wash cold with similar colors. Do not bleach. Warm iron if required."]
        desc = f"Upgrade your wardrobe with this stylish {b_prefix}{g_str} {cat_label}. Crafted from breathable {det_mat} for modern style and all-day comfort."
    elif cat in ['hoodie', 'sweatshirt']:
        bullets = [f"PREMIUM SOFT FLEECE FABRIC: Made from high-grade, breathable {det_mat} that keeps you warm, cozy, and comfortable throughout the day.", "URBAN STREETWEAR DESIGN: Features an on-trend silhouette with a functional hood and durable drawstrings.", "SPACIOUS KANGAROO POCKET: Front pocket provides convenient storage for daily essentials while keeping hands warm.", "VERSATILE EVERYDAY WEAR: Effortlessly pairs with jeans, cargo pants, joggers, and sneakers for casual outings and winter styling.", "WASH & CARE: Easy machine wash cold with similar colors inside out. Do not bleach. Warm iron if required."]
        desc = f"Upgrade your wardrobe with this stylish {b_prefix}{g_str} {cat_label}. Crafted from soft {det_mat} for modern style and cozy daily comfort."
    elif cat == 'cargo':
        bullets = [f"DURABLE UTILITY FABRIC: Tailored from rugged, breathable {det_mat} designed for active mobility and long-lasting durability.", "MULTI-POCKET FUNCTIONALITY: Equipped with deep tactical flap cargo pockets and side pockets for maximum utility.", "COMFORTABLE RELAXED FIT: Features an ergonomic waistband and relaxed leg cut for easy everyday movement.", "IDEAL FOR CASUAL & OUTDOOR WEAR: Perfect for travel, hangouts, and pairing with oversized tees, hoodies, or boots.", "WASH & CARE: Machine wash cold inside out. Tumble dry low. Do not bleach. Warm iron if needed."]
        desc = f"Experience comfort and utility with {b_prefix}{g_str} {cat_label}. Made from durable {det_mat} with multi-pocket styling for everyday wear."
    elif cat == 'jeans':
        bullets = [f"COMFORT STRETCH DENIM: Crafted from premium stretchable {det_mat} denim for flexible mobility and all-day ease.", "AUTHENTIC WASHED FINISH: Features a contemporary wash with subtle fading and durable contrast stitching.", "CLASSIC 5-POCKET DESIGN: Practical 5-pocket layout with sturdy rivets, heavy-duty zip fly, and button closure.", "TIMELESS RELAXED CUT: Sits comfortably at the waist with an authentic silhouette suitable for daily college and office casuals.", "WASH & CARE: Machine wash cold inside out with similar colors. Do not bleach. Warm iron if required."]
        desc = f"Step out in style with {b_prefix}{g_str} {cat_label}. Crafted from stretchable {det_mat} for all-day flexibility and a classic casual look."
    else:
        bullets = [f"HIGH-QUALITY COMFORT FABRIC: Crafted from premium {det_mat} engineered for soft skin feel and long-lasting daily wear.", "CONTEMPORARY STYLING: Features an on-trend silhouette with neat, durable seam construction and a comfortable fit.", "FUNCTIONAL & ERGONOMIC DESIGN: Tailored cut provides comfortable mobility and effortless wearability throughout the day.", "VERSATILE CASUAL PAIRING: Complements casual sneakers and daily wardrobe essentials for an easy, elevated style statement.", "WASH & CARE: Machine wash cold with like colors inside out. Do not bleach. Warm iron if required."]
        desc = f"Upgrade your daily rotation with {b_prefix}{g_str} {cat_label}. Crafted from premium {det_mat} for lasting durability and everyday comfort."
    return bullets, _limit_desc_200(desc)

def ungroup_worksheet(ws):
    for col_dim in ws.column_dimensions.values(): col_dim.outline_level = 0; col_dim.collapsed = False; col_dim.hidden = False
    for r_dim in ws.row_dimensions.values(): r_dim.outline_level = 0; r_dim.collapsed = False; r_dim.hidden = False
    if hasattr(ws, 'sheet_properties') and hasattr(ws.sheet_properties, 'outlinePr'):
        ws.sheet_properties.outlinePr.summaryBelow = True; ws.sheet_properties.outlinePr.summaryRight = True

def _parse_spreadsheetml_to_wb(raw_bytes):
    try:
        head = raw_bytes[:4096].decode("utf-8-sig", errors="ignore")
        if "<Workbook" not in head and "<ss:Workbook" not in head and "schemas-microsoft-com:office:spreadsheet" not in head:
            return None
        import xml.etree.ElementTree as ET
        text = raw_bytes.decode("utf-8-sig", errors="replace").strip()
        root = ET.fromstring(text)
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        def _local(tag):
            return tag.split("}", 1)[-1] if "}" in tag else tag

        def _attr(elem, key):
            for k, v in elem.attrib.items():
                if _local(k) == key:
                    return v
            return None

        sheet_count = 0
        for child in root:
            if _local(child.tag) != "Worksheet":
                continue
            sheet_count += 1
            sname = _attr(child, "Name") or f"Sheet{sheet_count}"
            sname_clean = re.sub(r'[\[\]:*?/\\]', '_', sname)[:31] or f"Sheet{sheet_count}"
            ws = wb.create_sheet(title=sname_clean)
            for tnode in child:
                if _local(tnode.tag) != "Table":
                    continue
                r_idx = 1
                for rnode in tnode:
                    if _local(rnode.tag) != "Row":
                        continue
                    r_attr = _attr(rnode, "Index")
                    if r_attr and str(r_attr).isdigit():
                        r_idx = int(r_attr)
                    c_idx = 1
                    for cnode in rnode:
                        if _local(cnode.tag) != "Cell":
                            continue
                        c_attr = _attr(cnode, "Index")
                        if c_attr and str(c_attr).isdigit():
                            c_idx = int(c_attr)
                        val = None
                        for dnode in cnode:
                            if _local(dnode.tag) == "Data":
                                txt = "".join(dnode.itertext())
                                dtype = _attr(dnode, "Type") or ""
                                if dtype == "Number" and txt:
                                    try:
                                        f = float(txt)
                                        val = int(f) if f.is_integer() else f
                                    except Exception:
                                        val = txt
                                else:
                                    val = txt
                                break
                        if val is None:
                            txt = "".join(cnode.itertext()).strip()
                            if txt:
                                val = txt
                        if val not in (None, ""):
                            ws.cell(row=r_idx, column=c_idx, value=val)
                        merge_across = _attr(cnode, "MergeAcross")
                        c_idx += 1 + (int(merge_across) if merge_across and str(merge_across).isdigit() else 0)
                    r_idx += 1
        return wb if sheet_count > 0 else None
    except Exception:
        return None

def _parse_html_tables_stdlib_to_wb(raw_bytes):
    try:
        head = raw_bytes[:4096].decode("utf-8-sig", errors="ignore").lower()
        if "<table" not in head and "<html" not in head and "<tr" not in head:
            return None
        from html.parser import HTMLParser
        class _TblParser(HTMLParser):
            def __init__(self):
                super().__init__()
                self.tables, self.cur_table, self.cur_row, self.cur_cell = [], None, None, None
            def handle_starttag(self, tag, attrs):
                t = tag.lower()
                if t == "table": self.cur_table = []
                elif t == "tr" and self.cur_table is not None: self.cur_row = []
                elif t in ("td", "th") and self.cur_row is not None: self.cur_cell = []
            def handle_data(self, data):
                if self.cur_cell is not None: self.cur_cell.append(data)
            def handle_endtag(self, tag):
                t = tag.lower()
                if t in ("td", "th") and self.cur_cell is not None:
                    self.cur_row.append("".join(self.cur_cell).strip())
                    self.cur_cell = None
                elif t == "tr" and self.cur_row is not None:
                    if any(x != "" for x in self.cur_row):
                        self.cur_table.append(self.cur_row)
                    self.cur_row = None
                elif t == "table" and self.cur_table is not None:
                    if self.cur_table:
                        self.tables.append(self.cur_table)
                    self.cur_table = None
        p = _TblParser()
        p.feed(raw_bytes.decode("utf-8-sig", errors="replace"))
        if not p.tables:
            return None
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for idx, tbl in enumerate(p.tables, 1):
            ws = wb.create_sheet(title=f"Sheet{idx}")
            for r_i, row_vals in enumerate(tbl, 1):
                for c_i, val in enumerate(row_vals, 1):
                    if val not in (None, ""):
                        ws.cell(row=r_i, column=c_i, value=val)
        return wb
    except Exception:
        return None

def load_workbook_clean(uploaded_file_or_bytes, name=""):
    raw_bytes = None
    fname = str(name or "")
    if hasattr(uploaded_file_or_bytes, "getvalue"):
        raw_bytes = uploaded_file_or_bytes.getvalue()
        fname = getattr(uploaded_file_or_bytes, "name", fname)
    elif hasattr(uploaded_file_or_bytes, "read"):
        try: uploaded_file_or_bytes.seek(0)
        except Exception: pass
        raw_bytes = uploaded_file_or_bytes.read()
        try: uploaded_file_or_bytes.seek(0)
        except Exception: pass
        fname = getattr(uploaded_file_or_bytes, "name", fname)
    elif isinstance(uploaded_file_or_bytes, (bytes, bytearray)):
        raw_bytes = bytes(uploaded_file_or_bytes)
    elif isinstance(uploaded_file_or_bytes, str) and len(uploaded_file_or_bytes) < 1000:
        if os.path.isfile(uploaded_file_or_bytes):
            with open(uploaded_file_or_bytes, "rb") as f:
                raw_bytes = f.read()
            fname = os.path.basename(uploaded_file_or_bytes)

    if not raw_bytes:
        raise ValueError(f"Uploaded file '{fname}' empty hai (0 bytes). Kripya valid Excel template upload karein.")

    errors = []

    if len(raw_bytes) > 4 and raw_bytes[:4] == b"PK\x03\x04" and zipfile.is_zipfile(io.BytesIO(raw_bytes)):
        try:
            wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), keep_vba=fname.lower().endswith('.xlsm'))
            for s in wb.sheetnames:
                wb[s].protection.sheet = False
                try: wb[s].protection.disable()
                except Exception: pass
            return wb
        except Exception as e:
            errors.append(f"openpyxl: {e}")

    wb_xml = _parse_spreadsheetml_to_wb(raw_bytes)
    if wb_xml is not None:
        return wb_xml

    def _clean_xl_val(v):
        if isinstance(v, str):
            return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', v)
        if isinstance(v, float) and v.is_integer():
            return int(v)
        return v

    xlrd_attempts = [
        {"formatting_info": True},
        {"formatting_info": False},
        {"formatting_info": False, "ignore_workbook_corruption": True},
        {"formatting_info": False, "encoding_override": "cp1252"},
        {"formatting_info": False, "encoding_override": "utf-8"},
    ]
    for kwargs in xlrd_attempts:
        try:
            rd_book = xlrd.open_workbook(file_contents=raw_bytes, **kwargs)
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            for idx_s, sheet_name in enumerate(rd_book.sheet_names(), 1):
                rd_sheet = rd_book.sheet_by_name(sheet_name)
                safe_title = re.sub(r'[\[\]:*?/\\\x00-\x1f]', '_', str(sheet_name)).strip()[:31] or f"Sheet{idx_s}"
                ws = wb.create_sheet(title=safe_title)
                vis = getattr(rd_sheet, 'visibility', 0)
                if vis == 1:
                    ws.sheet_state = 'hidden'
                elif vis == 2:
                    ws.sheet_state = 'veryHidden'
                if getattr(rd_sheet, 'panes_are_frozen', 0):
                    hr = int(getattr(rd_sheet, 'horz_split_pos', 0) or 0)
                    vr = int(getattr(rd_sheet, 'vert_split_pos', 0) or 0)
                    if hr > 0 or vr > 0:
                        ws.freeze_panes = ws.cell(hr + 1, vr + 1).coordinate
                for rlo, rhi, clo, chi in getattr(rd_sheet, 'merged_cells', []):
                    try:
                        ws.merge_cells(start_row=rlo + 1, start_column=clo + 1, end_row=rhi, end_column=chi)
                    except Exception:
                        pass
                for c_idx, c_info in getattr(rd_sheet, 'colinfo_map', {}).items():
                    try:
                        w_chars = max(8, min(60, (c_info.width / 256.0)))
                        ws.column_dimensions[openpyxl.utils.get_column_letter(c_idx + 1)].width = w_chars
                    except Exception:
                        pass
                for r in range(rd_sheet.nrows):
                    row_vals = rd_sheet.row_values(r)
                    for c, val in enumerate(row_vals):
                        if val not in (None, ""):
                            val = _clean_xl_val(val)
                            if val not in (None, ""):
                                ws.cell(row=r + 1, column=c + 1, value=val)
            return wb
        except TypeError:
            continue
        except Exception as e:
            errors.append(f"xlrd({kwargs}): {e}")

    try:
        dfs = pd.read_html(io.BytesIO(raw_bytes))
        if dfs:
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            for idx, df in enumerate(dfs):
                ws = wb.create_sheet(title=f"Sheet{idx+1}")
                for c, col_name in enumerate(df.columns):
                    ws.cell(row=1, column=c + 1, value=_clean_xl_val(str(col_name)))
                for r, row in df.iterrows():
                    for c, val in enumerate(row):
                        if pd.notna(val):
                            ws.cell(row=r + 2, column=c + 1, value=_clean_xl_val(val))
            return wb
    except Exception as e:
        errors.append(f"pd.read_html: {e}")

    wb_html = _parse_html_tables_stdlib_to_wb(raw_bytes)
    if wb_html is not None:
        return wb_html

    if b"\x00" not in raw_bytes[:1024]:
        try:
            df_csv = pd.read_csv(io.BytesIO(raw_bytes), sep=None, engine="python")
            if not df_csv.empty and len(df_csv.columns) > 1:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Sheet1"
                for c, col_name in enumerate(df_csv.columns):
                    ws.cell(row=1, column=c + 1, value=_clean_xl_val(str(col_name)))
                for r, row in df_csv.iterrows():
                    for c, val in enumerate(row):
                        if pd.notna(val):
                            ws.cell(row=r + 2, column=c + 1, value=_clean_xl_val(val))
                return wb
        except Exception as e:
            errors.append(f"csv: {e}")

    if raw_bytes[:2] == b"PK":
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        for s in wb.sheetnames:
            wb[s].protection.sheet = False
            try: wb[s].protection.disable()
            except Exception: pass
        return wb

    sig = raw_bytes[:16].hex()
    err_detail = " | ".join(errors[-2:]) if errors else "Unknown format"
    raise ValueError(
        f"Template file '{fname}' ko read nahi kiya ja saka (sig={sig}). "
        f"Agar ye password-protected ya old encrypted .xls file hai, toh ise MS Excel me open karke 'Save As -> Excel Workbook (.xlsx)' me save karke upload karein. Details: {err_detail}"
    )

def pick_template_sheet(wb):
    for sname in wb.sheetnames:
        if sname.strip().lower() == 'template': return wb[sname]
    for sname in wb.sheetnames:
        if sname.strip().lower().startswith('template'): return wb[sname]
    for sname in wb.sheetnames:
        if 'template' in sname.lower() and 'change' not in sname.lower(): return wb[sname]
    return wb.worksheets[0]

def get_sku_img_urls(raw_fld, ctx, clean_style):
    cand_keys = [raw_fld, clean_style, clean_sku_name(raw_fld), str(raw_fld).strip(), str(clean_style).strip()]
    cand_keys += [k.lower() for k in list(cand_keys)]

    urls = []
    cache_dict = ctx.get('live_links_cache') or {}
    for k in cand_keys:
        if k in cache_dict and cache_dict[k]:
            clean_cached = [u for u in cache_dict[k] if u and not _is_synthetic_hash_url(u)]
            if clean_cached:
                urls = list(clean_cached)
                break

    if not urls and ctx.get('zip_images_data'):
        z_data = ctx['zip_images_data']
        matched_tuples = None
        for k in cand_keys:
            if k in z_data and z_data[k]:
                matched_tuples = z_data[k]
                break
        if not matched_tuples:
            for zk, zval in z_data.items():
                if clean_sku_name(zk).lower() == clean_style.lower() and zval:
                    matched_tuples = zval
                    break
        if matched_tuples:
            for idx_im, (iname, ibytes) in enumerate(matched_tuples, start=1):
                u, err = upload_to_imgbb_cached(ibytes, None, img_cache, sku_hint=clean_style, img_idx=idx_im, return_err=True)
                if u:
                    urls.append(u)
                else:
                    ctx.setdefault('upload_failures', []).append({
                        "Folder / SKU": str(raw_fld),
                        "Image File": str(iname),
                        "Issue / Reason": str(err or "Upload failed")
                    })
            if urls:
                for k in cand_keys:
                    ctx.setdefault('live_links_cache', {})[k] = urls

    sc_dict = ctx.get('size_chart_urls') or {}
    sc_url = None
    for k in cand_keys:
        if k in sc_dict and sc_dict[k]:
            sc_url = sc_dict[k]
            break
    if not sc_url:
        sc_url = ctx.get('size_chart_cdn_url')
    if sc_url and sc_url not in urls and not _is_synthetic_hash_url(sc_url):
        urls.append(sc_url)

    return urls

def run_vendor_central(uploaded_file, ctx):
    wb = load_workbook_clean(uploaded_file, uploaded_file.name)
    ws = pick_template_sheet(wb)
    ungroup_worksheet(ws)
    col_by_label, col_by_key = {}, {}
    for c in range(1, ws.max_column + 1):
        lbl, key = str(ws.cell(3, c).value or '').strip().lower(), str(ws.cell(4, c).value or '').strip().lower()
        if lbl and lbl not in col_by_label: col_by_label[lbl] = c
        if key and key not in col_by_key: col_by_key[key] = c

    def get_vc_col(labels, keys=()):
        for k in keys:
            if k.lower() in col_by_key: return col_by_key[k.lower()]
        for l in labels:
            if l.lower() in col_by_label: return col_by_label[l.lower()]
        return None

    curr_r = 7
    sku_col_idx = get_vc_col(['vendor sku'], ['vendor_sku#1.value']) or 2
    while ws.cell(curr_r, sku_col_idx).value is not None: curr_r += 1

    today_str, today_shipping = datetime.now().strftime("%Y-%m-%d"), datetime.now().strftime("%Y%m%d")
    mrp_fill, mrp_font = HIGHLIGHT_FILL, HIGHLIGHT_FONT
    material_fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
    added, preview = 0, []
    sc_meas_all = ctx.get('size_chart_measurements') or {}
    c_vcode = get_vc_col(['vendor code'], ['rtip_vendor_code#1.value'])
    dropship_vendor_code = pick_vc_dropship_vendor_code(ws, c_vcode)

    def vset(col, value, highlight=None, bold=False):
        if not col: return
        cell = ws.cell(curr_r, col)
        if value not in (None, ''):
            opts = get_dropdown_options_for_column(ws, col)
            if opts:
                cell.value = smart_pick_dropdown_value(opts, desired=value, header_name=str(ws.cell(3, col).value or ''), cat=cat, gender=det_gen, ai_data=ai_data)
            else:
                cell.value = value
        if highlight: cell.fill = highlight
        if bold: cell.font = mrp_font

    for raw_fld in ctx['folders']:
        clean_style = clean_sku_name(raw_fld)
        det_col = resolve_color(raw_fld, clean_style, ctx)
        cat = resolve_category(clean_style, ctx, ws.title)
        det_gen = resolve_gender(clean_style, ctx)
        cat_label = CATEGORY_LABELS.get(cat, cat.title() if cat else "Casual Wear")
        sku_img_urls = get_sku_img_urls(raw_fld, ctx, clean_style)
        mat_val, sleeve_val = resolve_fabric(clean_style, cat, ctx), resolve_sleeve_length(clean_style, cat, ctx)
        fit_val = resolve_fit_type(clean_style, cat, ctx)
        w_dims = get_smart_weight_and_dims(cat)
        bullets_list, desc_text = build_freehand_bullets_and_desc(cat, ctx['brand'], det_gen, mat_val)
        gen_keywords_200 = generate_generic_keywords_200(cat, det_col, ctx['keywords'], det_gen)
        style_val, item_type_val = get_style_from_dropdown(cat), get_item_type_name_from_dropdown(cat)
        color_map_val, pocket_val = map_to_standard_color_map(det_col), resolve_pocket(clean_style, cat, ctx)
        dept_val, gender_val = ("Womens", "Female") if det_gen == "Women" else ("Mens", "Male")
        sc_data = sc_meas_all.get(raw_fld) or sc_meas_all.get('default') or {}
        hsn_val, hsn_is_auto = resolve_hsn_with_flag(ctx.get('hsn'), cat, raw_fld)
        ai_data = ctx.get('vision_results', {}).get(clean_style, {})

        preview.append({'SKU': clean_style, 'Category': cat, 'Gender': det_gen, 'Color': det_col, 'Fit': fit_val, 'HSN': f"{hsn_val} (Auto-Highlighted)" if hsn_is_auto else hsn_val, 'Weight (g)': f"{w_dims['item_wt']}/{w_dims['pkg_wt']}", 'Material': mat_val})

        for sz in ctx['sizes']:
            clean_sz = clean_sku_name(sz)
            full_sku, is_num_sz = f"{clean_style}-{clean_sz}", clean_sz.isdigit()
            meas = resolve_complete_measurements_for_size(clean_sz, cat, sc_data, det_gen)
            vendor_title = build_vendor_title(ctx['brand'], cat, full_sku, ctx['keywords'], 75, det_gen)

            vset(c_vcode, dropship_vendor_code)
            vset(get_vc_col(['vendor sku'], ['vendor_sku#1.value']), full_sku)
            for p_lbl, p_key in [(['parentage level'], ['parentage_level#1.value']), (['child relationship type'], ['child_parent_sku_relationship#1.child_relationship_type']), (['parent sku'], ['child_parent_sku_relationship#1.parent_sku']), (['variation theme name'], ['variation_theme#1.name'])]:
                cp = get_vc_col(p_lbl, p_key)
                if cp: ws.cell(curr_r, cp).value = None
            vset(get_vc_col(['item name'], ['item_name#1.value']), vendor_title)
            vset(get_vc_col(['item highlight'], ['title_differentiation#1.value']), f"Premium quality {cat_label} with comfortable durable fit")
            vset(get_vc_col(['brand name'], ['brand#1.value']), ctx['brand'] or None)
            vset(get_vc_col(['model number'], ['model_number#1.value']), full_sku); vset(get_vc_col(['part number'], ['part_number#1.value']), full_sku)
            vset(get_vc_col(['model name'], ['model_name#1.value']), f"{cat.capitalize()} {clean_style}", highlight=HIGHLIGHT_FILL, bold=True)
            vset(get_vc_col(['manufacturer'], ['manufacturer#1.value']), ctx['mfg'] or None, highlight=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            vset(get_vc_col(['manufacturer contact information'], ['rtip_manufacturer_contact_information#1.value']), ctx['mfg'] or None, highlight=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))

            c_main_img = get_vc_col(['main image url'], ['main_product_image_locator#1.media_location'])
            if c_main_img and sku_img_urls: ws.cell(curr_r, c_main_img).value = sku_img_urls[0]
            for img_num in range(1, 9):
                c_oth = get_vc_col(['other image url'], [f'other_product_image_locator_{img_num}#1.media_location'])
                if c_oth and img_num < len(sku_img_urls): ws.cell(curr_r, c_oth).value = sku_img_urls[img_num]
            for b_i, b_val in enumerate(bullets_list[:5]):
                vset(get_vc_col(['bullet point'], [f'bullet_point#{b_i+1}.value']), b_val)

            vset(get_vc_col(['generic keywords'], ['generic_keyword#1.value']), gen_keywords_200)
            vset(get_vc_col(['style'], ['style#1.value']), style_val)
            for ls_idx, ls_val in enumerate(["Casual", "Work Utility", "Comfort", "Athletic", "Formal"], 1):
                vset(get_vc_col(['lifestyle'], [f'lifestyle#{ls_idx}.value']), ls_val)
            vset(get_vc_col(['department name'], ['department#1.value']), dept_val)
            vset(get_vc_col(['target gender'], ['target_gender#1.value']), gender_val)
            vset(get_vc_col(['age range description'], ['age_range_description#1.value']), "Adult")
            vset(get_vc_col(['apparel size system', 'bottoms size system', 'size system'], ['bottoms_size#1.size_system', 'apparel_size#1.size_system']), "IN")
            vset(get_vc_col(['apparel size class', 'bottoms size class', 'size class'], ['bottoms_size#1.size_class', 'apparel_size#1.size_class']), "Numeric" if is_num_sz else "Alpha")
            vset(get_vc_col(['apparel size value', 'bottoms size value', 'size value'], ['bottoms_size#1.size', 'apparel_size#1.size']), clean_sz)
            vset(get_vc_col(['material'], ['material#1.value']), mat_val, highlight=material_fill)
            vset(get_vc_col(['fabric type'], ['fabric_type#1.value']), f"100% {mat_val}")
            vset(get_vc_col(['number of items'], ['number_of_items#1.value']), 1)
            vset(get_vc_col(['item type name'], ['item_type_name#1.value']), item_type_val)
            vset(get_vc_col(['special size'], ['special_size_type#1.value']), "Standard")
            vset(get_vc_col(['product description'], ['rtip_product_description#1.value']), _limit_desc_200(desc_text))
            vset(get_vc_col(['color map'], ['color#1.standardized_values#1']), color_map_val)
            vset(get_vc_col(['color'], ['color#1.value']), det_col)
            c_thm = get_vc_col(['theme'], ['theme#1.value'])
            if c_thm: ws.cell(curr_r, c_thm).value = None
            vset(get_vc_col(['fit type'], ['fit_type#1.value']), fit_val)
            vset(get_vc_col(['pocket description'], ['pocket_description#1.value']), pocket_val)
            vset(get_vc_col(['care instructions'], ['care_instructions#1.value']), "Machine Wash")
            vset(get_vc_col(['pattern'], ['pattern#1.value']), "Solid")
            vset(get_vc_col(['unit count'], ['unit_count#1.value']), 1); vset(get_vc_col(['unit count type'], ['unit_count#1.type.value']), "count")
            vset(get_vc_col(['product site launch date'], ['product_site_launch_date#1.value']), today_str)
            vset(get_vc_col(['external product information entity'], ['external_product_information#1.entity']), "HSN Code")
            vset(get_vc_col(['external product information'], ['external_product_information#1.value']), hsn_val, highlight=(HIGHLIGHT_FILL if hsn_is_auto else None), bold=hsn_is_auto)
            vset(get_vc_col(['waist size'], ['waist#1.size#1.value']), meas['waist']); vset(get_vc_col(['waist size unit'], ['waist#1.size#1.unit']), "inches")
            vset(get_vc_col(['chest size'], ['chest#1.size#1.value']), meas['chest']); vset(get_vc_col(['chest size unit'], ['chest#1.size#1.unit']), "inches")
            vset(get_vc_col(['inseam length'], ['inseam#1.length#1.value']), meas['inseam']); vset(get_vc_col(['inseam length unit'], ['inseam#1.length#1.unit']), "inches")
            vset(get_vc_col(['product lifecycle supply type'], ['lifecycle_supply_type#1.value']), "Year Round Replenishable")
            vset(get_vc_col(['seasons'], ['seasons#1.value']), "All")
            vset(get_vc_col(['sleeve length description', 'sleeve length']), sleeve_val); vset(get_vc_col(['sleeve type']), "Regular Sleeve")
            vset(get_vc_col(['packer contact information'], ['packer_contact_information#1.value']), ctx['mfg'] or None, highlight=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            vset(get_vc_col(['item weight'], ['item_weight#1.value']), w_dims['item_wt']); vset(get_vc_col(['item weight unit'], ['item_weight#1.unit']), "Grams")
            c_mrp = get_vc_col(['maximum retail price (mrp)'], ['list_price#1.value_with_tax'])
            if c_mrp:
                if ctx['mrp']: ws.cell(curr_r, c_mrp).value = int(ctx['mrp']) if str(ctx['mrp']).isdigit() else ctx['mrp']
                else: ws.cell(curr_r, c_mrp).fill = mrp_fill; ws.cell(curr_r, c_mrp).font = mrp_font
            vset(get_vc_col(['earliest shipping date'], ['rtip_earliest_shipping_date#1.value']), today_shipping)
            for ld, kd, vd in [(['item length'], ['item_dimensions#1.length.value'], w_dims['in_l']), (['item width'], ['item_dimensions#1.width.value'], w_dims['in_w']), (['item height'], ['item_dimensions#1.height.value'], w_dims['in_h']), (['item package length'], ['item_package_dimensions#1.length.value'], w_dims['in_l']), (['item package width'], ['item_package_dimensions#1.width.value'], w_dims['in_w']), (['item package height'], ['item_package_dimensions#1.height.value'], w_dims['in_h'])]:
                vset(get_vc_col(ld, kd), vd)
            for lu, ku in [(['item length unit'], ['item_dimensions#1.length.unit']), (['item width unit'], ['item_dimensions#1.width.unit']), (['item height unit'], ['item_dimensions#1.height.unit']), (['package length unit'], ['item_package_dimensions#1.length.unit']), (['package width unit'], ['item_package_dimensions#1.width.unit']), (['package height unit'], ['item_package_dimensions#1.height.unit'])]:
                vset(get_vc_col(lu, ku), "inches")
            vset(get_vc_col(['package weight'], ['item_package_weight#1.value']), w_dims['pkg_wt']); vset(get_vc_col(['package weight unit'], ['item_package_weight#1.unit']), "Grams")
            vset(get_vc_col(['order aggregate type'], ['rtip_order_aggregate_type#1.value']), "Each"); vset(get_vc_col(['items per inner pack'], ['rtip_items_per_inner_pack#1.value']), 1)
            vset(get_vc_col(['country of origin'], ['country_of_origin#1.value']), "India")
            vset(get_vc_col(['dangerous goods regulations', 'dangerous goods', 'hazmat']), "Not Applicable")
            curr_r += 1; added += 1

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return output.getvalue(), preview, added

def _norm_amazon_key(k):
    if not k: return ""
    s = re.sub(r'\[(marketplace_id|language_tag|content_language|content_type)=[^\]]*\]', '', str(k).strip().lower()).replace('[audience=all]', '')
    return s[5:] if s.startswith('rtip_') else s

VC_TO_SC_KEY_ALIASES = {'vendor_sku#1.value': 'contribution_sku#1.value', 'external_product_id#1.type': 'amzn1.volt.ca.product_id_type', 'external_product_id#1.value': 'amzn1.volt.ca.product_id_value', 'merchant_suggested_asin#1.value': 'amzn1.volt.ca.product_id_value', 'list_price#1.value_with_tax': 'purchasable_offer#1.maximum_retail_price#1.schedule#1.value_with_tax'}
VC_TO_SC_KEY_FALLBACK_GROUPS = [['apparel_size#1.size_system', 'bottoms_size#1.size_system', 'shirt_size#1.size_system', 'shapewear_size#1.size_system'], ['apparel_size#1.size_class', 'bottoms_size#1.size_class', 'shirt_size#1.size_class', 'shapewear_size#1.size_class'], ['apparel_size#1.size', 'bottoms_size#1.size', 'shirt_size#1.size', 'shapewear_size#1.size'], ['apparel_size#1.size_to', 'bottoms_size#1.size_to', 'shirt_size#1.size_to', 'shapewear_size#1.size_to'], ['apparel_size#1.body_type', 'bottoms_size#1.body_type', 'shirt_size#1.body_type', 'shapewear_size#1.body_type'], ['apparel_size#1.height_type', 'bottoms_size#1.height_type', 'shirt_size#1.height_type', 'shapewear_size#1.height_type']]
VC_TO_SC_LABEL_ALIASES = {'vendor sku': 'sku', 'maximum retail price (mrp)': 'maximum retail price (sell on amazon, in)', 'external product id type': 'product id type', 'external product id': 'product id', 'merchant suggested asin': 'product id'}
PARENT_INHERITED_LABELS = {'product type', 'brand name', 'product description', 'bullet point', 'generic keywords', 'fabric type', 'care instructions', 'manufacturer contact information', 'external product information entity', 'external product information', 'seasons', 'packer contact information', 'item weight', 'item weight unit', 'item length', 'item length unit', 'item width', 'item width unit', 'item height', 'item height unit', 'country of origin', 'are batteries required?', 'dangerous goods regulations'}

def _build_parent_title_from_child(child_title, parent_sku):
    if not child_title: return f"({parent_sku})" if parent_sku else ""
    t = str(child_title).strip()
    if not parent_sku: return t
    return re.sub(r'\([^()]*\)\s*$', f'({parent_sku})', t) if re.search(r'\([^()]*\)\s*$', t) else f"{t} ({parent_sku})"

def _detect_amz_sheet_rows(ws, default_lbl=3, default_key=4, default_data=7):
    r1_str = " ".join(str(ws.cell(1, c).value or '') for c in range(1, min(15, ws.max_column + 1)))
    lbl_m, key_m, dat_m = re.search(r'labelRow=(\d+)', r1_str), re.search(r'attributeRow=(\d+)', r1_str), re.search(r'dataRow=(\d+)', r1_str)
    if lbl_m and key_m and dat_m: return int(lbl_m.group(1)), int(key_m.group(1)), int(dat_m.group(1))
    for r in range(1, min(10, ws.max_row + 1)):
        vals = [str(ws.cell(r, c).value or '').strip().lower() for c in range(1, min(40, ws.max_column + 1))]
        if any(v in ('vendor sku', 'sku', 'seller sku') for v in vals) and any(v in ('item name', 'product type', 'brand name') for v in vals):
            next_vals = [str(ws.cell(r + 1, c).value or '').strip().lower() for c in range(1, min(20, ws.max_column + 1))]
            key_row = r + 1 if any(('#' in v or '::' in v or '_sku' in v) for v in next_vals if v) else None
            return r, key_row, max(default_data, (key_row or r) + 1)
    return default_lbl, default_key, default_data

def _build_sc_ai_parent_groups(folders, ctx):
    sig_to_idx, folder_to_parent, parent_to_fill, counter = {}, {}, {}, 0
    for raw_fld in folders:
        cs = clean_sku_name(raw_fld)
        prefix = _extract_meesho_group_prefix(raw_fld)
        vr = (ctx.get('vision_results') or {}).get(cs) or {}
        cat, gen = resolve_category(cs, ctx), resolve_gender(cs, ctx)
        pat, slv = str(vr.get('pattern') or 'Solid').lower(), str(vr.get('sleeve_length') or '').lower()
        key = prefix if (prefix and prefix != cs.lower()) else f"{cat}|{gen}|{pat}|{slv}|{prefix}"
        if key not in sig_to_idx:
            counter += 1
            p_name = f"Parent {counter}"
            sig_to_idx[key] = p_name
            parent_to_fill[p_name] = SET_FILLS[(counter - 1) % len(SET_FILLS)]
        folder_to_parent[raw_fld] = sig_to_idx[key]
    return folder_to_parent, parent_to_fill

def run_seller_central(uploaded_file, ctx):
    wb = load_workbook_clean(uploaded_file, uploaded_file.name)
    ws = next((wb[s] for s in wb.sheetnames if s.strip().lower() == 'template'), None) or pick_template_sheet(wb)
    try: ungroup_worksheet(ws)
    except Exception: pass

    sc_lbl_r, sc_key_r, sc_data_r = _detect_amz_sheet_rows(ws, 4, 5, 7)
    sc_key_to_col, sc_lbl_occ_to_col, sc_lbl_counts, sc_col_to_lbl = {}, {}, {}, {}
    for c in range(1, ws.max_column + 1):
        lbl = str(ws.cell(sc_lbl_r, c).value or '').strip().lower()
        key = str(ws.cell(sc_key_r, c).value or '').strip() if sc_key_r else ''
        nk = _norm_amazon_key(key)
        sc_col_to_lbl[c] = lbl
        if nk and nk not in sc_key_to_col: sc_key_to_col[nk] = c
        if lbl:
            occ = sc_lbl_counts.get(lbl, 0) + 1; sc_lbl_counts[lbl] = occ; sc_lbl_occ_to_col[(lbl, occ)] = c

    def get_sc_col(labels=(), keys=(), occ=1):
        for k in keys:
            nk = _norm_amazon_key(k)
            if nk in sc_key_to_col: return sc_key_to_col[nk]
        for l in labels:
            ll = l.strip().lower()
            if (ll, occ) in sc_lbl_occ_to_col: return sc_lbl_occ_to_col[(ll, occ)]
        return None

    c_sku = get_sc_col(['sku', 'seller sku'], ['contribution_sku#1.value']) or 1
    c_prod_type = get_sc_col(['product type', 'feed product type'], ['product_type#1.value'])
    c_action, c_parentage = get_sc_col(['listing action'], ['::record_action']), get_sc_col(['parentage level'], ['parentage_level#1.value'])
    c_parent_sku, c_var_theme = get_sc_col(['parent sku'], ['child_parent_sku_relationship#1.parent_sku']), get_sc_col(['variation theme name'], ['variation_theme#1.name'])
    c_title, c_brand = get_sc_col(['item name', 'product name', 'title'], ['item_name#1.value']), get_sc_col(['brand name', 'brand'], ['brand#1.value'])
    c_prod_id_type, c_mod_num = get_sc_col(['product id type', 'external product id type'], ['amzn1.volt.ca.product_id_type']), get_sc_col(['model number'], ['model_number#1.value'])
    c_mod_name, c_mfg = get_sc_col(['model name'], ['model_name#1.value']), get_sc_col(['manufacturer'], ['manufacturer#1.value'])
    c_main_img = get_sc_col(['main image url'], ['main_product_image_locator#1.media_location'])
    c_other_imgs = [get_sc_col(['other image url'], [f'other_product_image_locator_{i}#1.media_location'], occ=i) for i in range(1, 9)]
    c_desc = get_sc_col(['product description', 'description'], ['product_description#1.value'])
    c_bullets = [get_sc_col(['bullet point'], [f'bullet_point#{i}.value'], occ=i) for i in range(1, 6)]
    c_gkw, c_lifestyle = get_sc_col(['generic keywords', 'search terms'], ['generic_keyword#1.value']), get_sc_col(['lifestyle'], ['lifestyle#1.value'])
    c_style, c_dept = get_sc_col(['style', 'style name'], ['style#1.value']), get_sc_col(['department name', 'department'], ['department#1.value'])
    c_gender, c_age = get_sc_col(['target gender', 'gender'], ['target_gender#1.value']), get_sc_col(['age range description', 'age range'], ['age_range_description#1.value'])
    c_ssys = get_sc_col(['apparel size system', 'bottoms size system', 'size system'], ['apparel_size#1.size_system', 'bottoms_size#1.size_system'])
    c_scls = get_sc_col(['apparel size class', 'bottoms size class', 'size class'], ['apparel_size#1.size_class', 'bottoms_size#1.size_class'])
    c_sval = get_sc_col(['apparel size value', 'bottoms size value', 'size value', 'size name', 'size'], ['apparel_size#1.size', 'bottoms_size#1.size'])
    c_waist_val, c_waist_unit = get_sc_col(['waist size'], ['waist#1.size#1.value']), get_sc_col(['waist size unit'], ['waist#1.size#1.unit'])
    c_chest_val, c_chest_unit = get_sc_col(['chest size'], ['chest#1.size#1.value']), get_sc_col(['chest size unit'], ['chest#1.size#1.unit'])
    c_inseam_val, c_inseam_unit = get_sc_col(['inseam length'], ['inseam#1.length#1.value']), get_sc_col(['inseam length unit'], ['inseam#1.length#1.unit'])
    c_mat, c_fab = get_sc_col(['material', 'outer material type'], ['material#1.value']), get_sc_col(['fabric type'], ['fabric_type#1.value'])
    c_noi, c_itn = get_sc_col(['number of items'], ['number_of_items#1.value']), get_sc_col(['item type name'], ['item_type_name#1.value'])
    c_spec_sz, c_cmap = get_sc_col(['special size', 'special size type'], ['special_size_type#1.value']), get_sc_col(['color map'], ['color#1.standardized_values#1'])
    c_color, c_part = get_sc_col(['color', 'color name'], ['color#1.value']), get_sc_col(['part number'], ['part_number#1.value'])
    c_fit, c_poc = get_sc_col(['fit type'], ['fit_type#1.value']), get_sc_col(['pocket description'], ['pocket_description#1.value'])
    c_care = get_sc_col(['care instructions'], ['care_instructions#1.value'])
    c_mfg_cnt = get_sc_col(['manufacturer contact information'], ['manufacturer_contact_information#1.value', 'rtip_manufacturer_contact_information#1.value'])
    c_pat, c_uc = get_sc_col(['pattern', 'pattern type'], ['pattern#1.value']), get_sc_col(['unit count'], ['unit_count#1.value'])
    c_uct, c_pld = get_sc_col(['unit count type'], ['unit_count#1.type.value']), get_sc_col(['product site launch date'], ['product_site_launch_date#1.value'])
    c_hsn_ent = get_sc_col(['external product information entity'], ['external_product_information#1.entity'])
    c_hsn_val = get_sc_col(['external product information', 'hsn code'], ['external_product_information#1.value'])
    c_sea, c_pkr = get_sc_col(['seasons'], ['seasons#1.value']), get_sc_col(['packer contact information'], ['packer_contact_information#1.value'])
    c_sld, c_st = get_sc_col(['sleeve length description', 'sleeve length'], ['sleeve#1.length_description#1.value']), get_sc_col(['sleeve type'], ['sleeve#1.type#1.value'])
    c_iwt, c_iwtu = get_sc_col(['item weight'], ['item_weight#1.value']), get_sc_col(['item weight unit', 'item weight unit of measure'], ['item_weight#1.unit'])
    c_cond, c_fulfill = get_sc_col(['item condition'], ['condition_type#1.value']), get_sc_col(['fulfillment channel code (in)'], ['fulfillment_availability#1.fulfillment_channel_code'])
    c_qty = get_sc_col(['quantity (in)', 'quantity'], ['fulfillment_availability#1.quantity'])
    c_price = get_sc_col(['your price inr (sell on amazon, in)', 'standard price', 'selling price'], ['purchasable_offer#1.our_price#1.schedule#1.value_with_tax'])
    c_mrp = get_sc_col(['maximum retail price (sell on amazon, in)', 'list price', 'mrp'], ['purchasable_offer#1.maximum_retail_price#1.schedule#1.value_with_tax'])
    c_ship_tpl = get_sc_col(['shipping template (in)'], ['merchant_shipping_group#1.value'])
    c_il, c_ilu = get_sc_col(['item length'], ['item_dimensions#1.length.value']), get_sc_col(['item length unit'], ['item_dimensions#1.length.unit'])
    c_iw, c_iwu = get_sc_col(['item width'], ['item_dimensions#1.width.value']), get_sc_col(['item width unit'], ['item_dimensions#1.width.unit'])
    c_ih, c_ihu = get_sc_col(['item height'], ['item_dimensions#1.height.value']), get_sc_col(['item height unit'], ['item_dimensions#1.height.unit'])
    c_pl, c_plu = get_sc_col(['item package length'], ['item_package_dimensions#1.length.value']), get_sc_col(['package length unit'], ['item_package_dimensions#1.length.unit'])
    c_pw, c_pwu = get_sc_col(['item package width'], ['item_package_dimensions#1.width.value']), get_sc_col(['package width unit'], ['item_package_dimensions#1.width.unit'])
    c_ph, c_phu = get_sc_col(['item package height'], ['item_package_dimensions#1.height.value']), get_sc_col(['package height unit'], ['item_package_dimensions#1.height.unit'])
    c_pwt, c_pwtu = get_sc_col(['package weight'], ['item_package_weight#1.value']), get_sc_col(['package weight unit'], ['item_package_weight#1.unit'])
    c_coo, c_dg = get_sc_col(['country of origin'], ['country_of_origin#1.value']), get_sc_col(['dangerous goods regulations'], ['supplier_declared_dg_hz_regulation#1.value'])

    parent_inherited_sc_cols = {c for c, lbl in sc_col_to_lbl.items() if lbl in PARENT_INHERITED_LABELS}
    curr_r = sc_data_r
    while curr_r <= ws.max_row and ws.cell(curr_r, c_sku).value not in (None, ''): curr_r += 1

    today_str = datetime.now().strftime("%Y-%m-%d")
    mrp_fill, mrp_font = HIGHLIGHT_FILL, HIGHLIGHT_FONT
    material_fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
    action_val, var_theme_val, cond_new_val, asin_type_val = "Create or Replace (Full Update)", "SIZE/COLOR", "New", "ASIN"
    parent_val = pick_dropdown_value(ws, c_parentage, "Parent", "Parent") if c_parentage else "Parent"
    child_val = pick_dropdown_value(ws, c_parentage, "Child", "Child") if c_parentage else "Child"
    fulfillment_default_val = "Fulfillment by Merchant (Default)"
    qty_zero_val = int(ctx.get('quantity', 0))
    ship_tpl_val = str(ctx.get('sc_ship_template') or "Migrated Template").strip() or "Migrated Template"
    folder_to_parent, parent_to_fill = _build_sc_ai_parent_groups(ctx['folders'], ctx)
    generated_rows, model_first_child_cells = [], {}
    sc_meas_all = ctx.get('size_chart_measurements') or {}
    hsn_auto_flag = not bool(str(ctx.get('hsn') or '').strip())

    for raw_fld in ctx['folders']:
        clean_style = clean_sku_name(raw_fld)
        det_col = resolve_color(raw_fld, clean_style, ctx)
        cat = resolve_category(clean_style, ctx, ws.title)
        det_gen = resolve_gender(clean_style, ctx)
        model_str = folder_to_parent.get(raw_fld, "Parent 1")
        urls = get_sku_img_urls(raw_fld, ctx, clean_style)
        mat_val, sleeve_val = resolve_fabric(clean_style, cat, ctx), resolve_sleeve_length(clean_style, cat, ctx)
        fit_val = resolve_fit_type(clean_style, cat, ctx)
        w_dims = get_smart_weight_and_dims(cat)
        bullets_list, desc_text = build_freehand_bullets_and_desc(cat, ctx['brand'], det_gen, mat_val)
        gen_kw = generate_generic_keywords_200(cat, det_col, ctx['keywords'], det_gen)
        style_val, item_type_val = get_style_from_dropdown(cat), get_item_type_name_from_dropdown(cat)
        color_map_val, pocket_val = map_to_standard_color_map(det_col), resolve_pocket(clean_style, cat, ctx)
        fab_val = f"100% {mat_val}"
        prod_type_val = resolve_sc_product_type_for_row(ws, c_prod_type, raw_prod_type=SC_PRODUCT_TYPE.get(cat, ''), sheet_name=cat, item_type=item_type_val, model_name=model_str, item_name=clean_style)
        dept_val, gender_val = ("Womens", "Female") if det_gen == "Women" else ("Mens", "Male")
        sc_data = sc_meas_all.get(raw_fld) or sc_meas_all.get('default') or {}
        hsn_val, _ = resolve_hsn_with_flag(ctx.get('hsn'), cat, raw_fld)
        ai_data = ctx.get('vision_results', {}).get(clean_style, {})

        for sz in ctx['sizes']:
            clean_sz = clean_sku_name(sz)
            full_sku = f"{clean_style}-{clean_sz}"
            size_class_val = "Numeric" if clean_sz.isdigit() else "Alpha"
            meas = resolve_complete_measurements_for_size(clean_sz, cat, sc_data, det_gen)
            child_title = build_vendor_title(ctx['brand'], cat, full_sku, ctx['keywords'], 150, det_gen)
            cells = {}
            def s_col(col_idx, val):
                if not col_idx or val in (None, ''): return
                opts = get_dropdown_options_for_column(ws, col_idx)
                if opts:
                    cells[col_idx] = smart_pick_dropdown_value(opts, desired=val, header_name=sc_col_to_lbl.get(col_idx, ''), cat=cat, gender=det_gen, ai_data=ai_data)
                else:
                    cells[col_idx] = val

            s_col(c_sku, full_sku); s_col(c_prod_type, prod_type_val); s_col(c_title, child_title)
            s_col(c_brand, ctx['brand']); s_col(c_mod_num, full_sku); s_col(c_mod_name, model_str); s_col(c_mfg, ctx['mfg'])
            if c_main_img and urls: s_col(c_main_img, urls[0])
            for idx_img, c_oi in enumerate(c_other_imgs):
                if c_oi and idx_img + 1 < len(urls): s_col(c_oi, urls[idx_img + 1])
            s_col(c_desc, _limit_desc_200(desc_text))
            for idx_b, c_bp in enumerate(c_bullets):
                if c_bp and idx_b < len(bullets_list): s_col(c_bp, bullets_list[idx_b])
            s_col(c_gkw, gen_kw); s_col(c_lifestyle, "Casual"); s_col(c_style, style_val)
            s_col(c_dept, dept_val); s_col(c_gender, gender_val); s_col(c_age, "Adult")
            s_col(c_ssys, "IN"); s_col(c_scls, size_class_val); s_col(c_sval, clean_sz)
            s_col(c_waist_val, meas['waist']); s_col(c_waist_unit, "Inches")
            s_col(c_chest_val, meas['chest']); s_col(c_chest_unit, "Inches")
            s_col(c_inseam_val, meas['inseam']); s_col(c_inseam_unit, "Inches")
            s_col(c_mat, mat_val); s_col(c_fab, fab_val); s_col(c_noi, 1)
            s_col(c_itn, item_type_val); s_col(c_spec_sz, "Standard")
            s_col(c_cmap, color_map_val); s_col(c_color, det_col); s_col(c_part, full_sku)
            s_col(c_fit, fit_val); s_col(c_poc, pocket_val); s_col(c_care, "Machine Wash")
            s_col(c_mfg_cnt, ctx['mfg']); s_col(c_pat, "Solid"); s_col(c_uc, 1); s_col(c_uct, "count")
            s_col(c_pld, today_str); s_col(c_hsn_ent, "HSN Code"); s_col(c_hsn_val, hsn_val)
            s_col(c_sea, "All"); s_col(c_pkr, ctx['mfg']); s_col(c_sld, sleeve_val)
            s_col(c_st, "Regular Sleeve"); s_col(c_iwt, w_dims['item_wt']); s_col(c_iwtu, "Grams")
            if ctx.get('selling_price'): s_col(c_price, ctx['selling_price'])
            if ctx.get('mrp'): s_col(c_mrp, int(ctx['mrp']) if str(ctx['mrp']).isdigit() else ctx['mrp'])
            s_col(c_il, w_dims['in_l']); s_col(c_ilu, "Inches"); s_col(c_iw, w_dims['in_w']); s_col(c_iwu, "Inches")
            s_col(c_ih, w_dims['in_h']); s_col(c_ihu, "Inches"); s_col(c_pl, w_dims['in_l']); s_col(c_plu, "Inches")
            s_col(c_pw, w_dims['in_w']); s_col(c_pwu, "Inches"); s_col(c_ph, w_dims['in_h']); s_col(c_phu, "Inches")
            s_col(c_pwt, w_dims['pkg_wt']); s_col(c_pwtu, "Grams"); s_col(c_coo, "India"); s_col(c_dg, "Not Applicable")
            if model_str not in model_first_child_cells: model_first_child_cells[model_str] = cells
            generated_rows.append((full_sku, model_str, cells))

    preview, total_written = [], 0
    def apply_common_fixed_fields(row_idx, set_fill):
        if c_action: ws.cell(row_idx, c_action).value = action_val
        if c_var_theme: ws.cell(row_idx, c_var_theme).value = var_theme_val
        if c_cond: ws.cell(row_idx, c_cond).value = cond_new_val
        if c_fulfill: ws.cell(row_idx, c_fulfill).value = fulfillment_default_val
        if c_qty: ws.cell(row_idx, c_qty).value = qty_zero_val
        if c_hsn_val and hsn_auto_flag: ws.cell(row_idx, c_hsn_val).fill = HIGHLIGHT_FILL; ws.cell(row_idx, c_hsn_val).font = HIGHLIGHT_FONT
        for col_s in (c_sku, c_parent_sku, c_mod_name):
            if col_s: ws.cell(row_idx, col_s).fill = set_fill; ws.cell(row_idx, col_s).font = HIGHLIGHT_FONT

    def write_parent_row(model_sku):
        nonlocal curr_r, total_written
        set_fill = parent_to_fill.get(model_sku, HIGHLIGHT_FILL)
        ref_cells = model_first_child_cells.get(model_sku) or (generated_rows[0][2] if generated_rows else {})
        for sc_c in parent_inherited_sc_cols:
            if sc_c in ref_cells and ref_cells[sc_c] not in (None, ''): ws.cell(curr_r, sc_c).value = ref_cells[sc_c]
        ws.cell(curr_r, c_sku).value = model_sku
        if c_prod_type and c_prod_type in ref_cells: ws.cell(curr_r, c_prod_type).value = ref_cells[c_prod_type]
        if c_parentage: ws.cell(curr_r, c_parentage).value = parent_val
        if c_mod_name: ws.cell(curr_r, c_mod_name).value = model_sku
        parent_title = _build_parent_title_from_child(ref_cells.get(c_title, ''), model_sku) if c_title else ""
        if c_title: ws.cell(curr_r, c_title).value = parent_title
        apply_common_fixed_fields(curr_r, set_fill)
        preview.append({'Row': curr_r, 'Set Group': model_sku, 'SKU': model_sku, 'Product Type': ref_cells.get(c_prod_type, '') if c_prod_type else '', 'HSN': ref_cells.get(c_hsn_val, '') if c_hsn_val else '', 'Parentage Level': parent_val, 'Parent SKU': '', 'Item Name': parent_title})
        curr_r += 1; total_written += 1

    def write_child_row(child_sku, model_str, mapped_cells):
        nonlocal curr_r, total_written
        set_fill = parent_to_fill.get(model_str, HIGHLIGHT_FILL)
        for sc_c, val in mapped_cells.items(): ws.cell(curr_r, sc_c).value = val
        if c_mat and c_mat in mapped_cells: ws.cell(curr_r, c_mat).fill = material_fill
        if c_mrp and not ctx.get('mrp'): ws.cell(curr_r, c_mrp).fill = mrp_fill; ws.cell(curr_r, c_mrp).font = mrp_font
        ws.cell(curr_r, c_sku).value = child_sku
        if c_parentage: ws.cell(curr_r, c_parentage).value = child_val
        if c_parent_sku and model_str: ws.cell(curr_r, c_parent_sku).value = model_str
        if c_mod_name and model_str: ws.cell(curr_r, c_mod_name).value = model_str
        if c_prod_id_type: ws.cell(curr_r, c_prod_id_type).value = asin_type_val
        if c_ship_tpl: ws.cell(curr_r, c_ship_tpl).value = ship_tpl_val
        apply_common_fixed_fields(curr_r, set_fill)
        preview.append({'Row': curr_r, 'Set Group': model_str, 'SKU': child_sku, 'Product Type': mapped_cells.get(c_prod_type, '') if c_prod_type else '', 'HSN': mapped_cells.get(c_hsn_val, '') if c_hsn_val else '', 'Parentage Level': child_val, 'Parent SKU': model_str, 'Item Name': mapped_cells.get(c_title, '') if c_title else ''})
        curr_r += 1; total_written += 1

    grouped_order = []
    for item in generated_rows:
        if item[1] not in grouped_order: grouped_order.append(item[1])
    for m_str in grouped_order:
        write_parent_row(m_str)
        for c_sku_val, m_s, m_cells in generated_rows:
            if m_s == m_str: write_child_row(c_sku_val, m_s, m_cells)

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return output.getvalue(), preview, total_written

MEESHO_COLOR_SYNONYMS = {'pista': 'Mint Green', 'pistachio': 'Mint Green', 'sea green': 'Mint Green', 'seagreen': 'Mint Green', 'lightgreen': 'Mint Green', 'light green': 'Mint Green', 'lightgrey': 'Grey Melange', 'light grey': 'Grey Melange', 'lightgray': 'Grey Melange', 'light gray': 'Grey Melange', 'darkgrey': 'Charcoal', 'dark grey': 'Charcoal', 'navy': 'Navy Blue', 'navyblue': 'Navy Blue', 'navy blue': 'Navy Blue', 'darkblue': 'Navy Blue', 'dark blue': 'Navy Blue', 'skyblue': 'Blue', 'sky blue': 'Blue', 'lightblue': 'Blue', 'light blue': 'Blue', 'iceblue': 'Aqua Blue', 'ice blue': 'Aqua Blue', 'chiku': 'Cream', 'chikoo': 'Cream', 'badami': 'Beige', 'khakhi': 'Khaki', 'biege': 'Beige', 'coffee': 'Brown', 'chocolate': 'Brown', 'camel': 'Brown', 'tan': 'Brown', 'wine': 'Maroon', 'burgundy': 'Maroon', 'off white': 'Off-White', 'offwhite': 'Off-White', 'lavender': 'Lavendar', 'lavendar': 'Lavendar'}
MEESHO_VARIATION_SYNONYMS = {'2xl': 'XXL', 'xxl': 'XXL', '3xl': 'XXXL', 'xxxl': 'XXXL', '4xl': '4XL', 'xxxxl': 'XXXXL', '5xl': '5XL', 'xs': 'XS', 'xxs': 'XXS', 's': 'S', 'm': 'M', 'l': 'L', 'xl': 'XL', 'free': 'Free Size', 'freesize': 'Free Size', 'free size': 'Free Size'}

def _extract_meesho_col_header(cell_val):
    if cell_val in (None, ''): return ""
    lines = [ln.strip() for ln in str(cell_val).splitlines() if ln.strip()]
    return lines[0] if lines else ""

def analyze_meesho_template(wb):
    main_ws, val_ws = None, None
    for sname in wb.sheetnames:
        ws_try = wb[sname]
        r1_c1, r2_c1, r3_c1 = str(ws_try.cell(1, 1).value or '').strip().lower(), str(ws_try.cell(2, 1).value or '').strip().lower(), str(ws_try.cell(3, 1).value or '').strip().lower()
        if 'field type' in r1_c1 or 'validation' in sname.lower():
            if val_ws is None: val_ws = ws_try
            continue
        if ('field names' in r2_c1 or 'fields + description' in r3_c1) and main_ws is None:
            if not any(ign in sname.lower() for ign in ('sample', 'example', 'reference', 'instruction', 'return')): main_ws = ws_try
    if main_ws is None: main_ws = next((wb[s] for s in wb.sheetnames if 'fields + description' in str(wb[s].cell(3, 1).value or '').strip().lower()), None)
    if main_ws is None: return None

    banner = str(main_ws.cell(1, 1).value or main_ws.cell(1, 5).value or main_ws.title).strip()
    headers, compulsory_cols, rec_return_diff = {}, [], 28
    for c in range(1, main_ws.max_column + 1):
        r2_val, r3_raw = str(main_ws.cell(2, c).value or '').strip(), str(main_ws.cell(3, c).value or '')
        h_name = _extract_meesho_col_header(r3_raw)
        if h_name: headers[c] = h_name
        if 'compulsory' in r2_val.lower(): compulsory_cols.append(c)
        if h_name.lower() == 'wrong/defective returns price':
            m_diff = re.search(r'Rs\.?\s*(\d+)\s*lower', r3_raw, flags=re.IGNORECASE)
            if m_diff: rec_return_diff = int(m_diff.group(1))

    dropdown_map = {}
    if val_ws is not None:
        val_headers = {_norm_h(val_ws.cell(1, vc).value): vc for vc in range(1, val_ws.max_column + 1) if str(val_ws.cell(1, vc).value or '').strip()}
        for c, h_name in headers.items():
            nh = _norm_h(h_name)
            vc = val_headers.get(nh) or (c if (c <= val_ws.max_column and _norm_h(val_ws.cell(1, c).value) == nh) else None)
            if vc is not None:
                opts = [val_ws.cell(r, vc).value for r in range(3, val_ws.max_row + 1) if val_ws.cell(r, vc).value not in (None, '') and str(val_ws.cell(r, vc).value).strip() and not str(val_ws.cell(r, vc).value).strip().lower().startswith('not available]')]
                if opts: dropdown_map[c] = opts
    for c in headers:
        if c not in dropdown_map:
            dv_opts = get_dropdown_options_for_column(main_ws, c)
            if dv_opts: dropdown_map[c] = dv_opts

    det_gender = "Men" if any(w in banner.lower() for w in ['men ', 'mens', '/men']) and 'women' not in banner.lower() else detect_gender(banner)
    return {'main_ws': main_ws, 'val_ws': val_ws, 'sheet_name': main_ws.title, 'banner': banner, 'headers': headers, 'compulsory_cols': compulsory_cols, 'dropdown_map': dropdown_map, 'rec_return_diff': rec_return_diff, 'detected_gender': det_gender, 'detected_category': detect_product_category(banner, "", main_ws.title)}

def _parse_meesho_mfg_details(mfg_raw):
    raw = str(mfg_raw or '').strip()
    if not raw: return "", "", ""
    m_pin = re.search(r'\b(\d{6})\b', raw)
    pin = m_pin.group(1) if m_pin else ""
    addr_wo_pin = re.sub(r'[\s,\-]*\b' + re.escape(pin) + r'\b[\s,\-]*$', '', raw).strip().strip(',') if pin else raw
    lines = [ln.strip() for ln in addr_wo_pin.splitlines() if ln.strip()]
    if len(lines) >= 2: name, addr = lines[0].rstrip(',:-'), ", ".join(lines[1:])
    elif ',' in addr_wo_pin:
        parts = [p.strip() for p in addr_wo_pin.split(',') if p.strip()]
        name, addr = parts[0], ", ".join(parts[1:]) if len(parts) > 1 else addr_wo_pin
    else: name, addr = addr_wo_pin, addr_wo_pin
    return name, addr, (int(pin) if str(pin).isdigit() else pin)

def _extract_meesho_group_prefix(folder_name):
    base = pl_extract_style_code(clean_sku_name(folder_name))
    base_no_num = re.sub(r'-\d+$', '', base)
    return base_no_num.lower() if base_no_num else base.lower()

def _infer_meesho_garment_attributes(raw_fld, clean_style, cat, det_gen, det_col, ctx):
    fld_low = f"{raw_fld} {clean_style}".lower()
    vr = (ctx.get('vision_results') or {}).get(clean_style) or {}
    col_key = str(extract_explicit_color_from_text(raw_fld) or det_col or 'Black').strip().lower()
    for tok in ('pista', 'chiku', 'chikoo', 'light grey', 'lightgrey', 'sky blue', 'sky-blue', 'skyblue', 'navyblue', 'navy blue', 'navy', 'khakhi', 'off white', 'offwhite', 'lavender'):
        if tok in fld_low: col_key = tok; break
    meesho_color_desired = MEESHO_COLOR_SYNONYMS.get(col_key, det_col)

    ai_sleeve = str(vr.get('sleeve_length') or '').lower()
    if any(w in fld_low for w in ['full-shirt', 'full_shirt', 'full sleeve', 'fullsleeve', 'crush-lining', 'rib-shirt', 'utility-shirt']): meesho_sleeve, title_sleeve = "Long Sleeves", "Full Sleeve"
    elif any(w in fld_low for w in ['half-shirt', 'half_shirt', 'half sleeve', 'short-kurta', 'aloha', 'crush-', 'embro-', 'insta-', 'lilen-strip', 'linen-e-', 'oxford-lining', 'resort-', 'sunrise-lining', 'turkys']): meesho_sleeve, title_sleeve = "Short Sleeves", "Short Sleeve"
    elif 'long' in ai_sleeve or 'full' in ai_sleeve: meesho_sleeve, title_sleeve = "Long Sleeves", "Full Sleeve"
    elif 'three' in ai_sleeve or '3/4' in ai_sleeve: meesho_sleeve, title_sleeve = "Three-Quarter Sleeves", "3/4 Sleeve"
    elif 'sleeveless' in ai_sleeve: meesho_sleeve, title_sleeve = "Sleeveless", "Sleeveless"
    else: meesho_sleeve, title_sleeve = "Short Sleeves", "Short Sleeve"

    if any(w in fld_low for w in ['mandarin', 'short-kurta', 'crazy-half-shirt', 'kurta']): meesho_neck = "Mandarin"
    elif any(w in fld_low for w in ['cuban', 'aloha']) or re.match(r'^shirt-\d+', clean_style.lower()): meesho_neck = "Cuban Collar"
    elif any(w in fld_low for w in ['linen-e-', 'spread']): meesho_neck = "Spread Collar"
    else: meesho_neck = "Slim Collar"

    ai_pat, ai_mat = str(vr.get('pattern') or '').strip(), str(vr.get('material') or '').strip()
    if any(w in fld_low for w in ['aloha', 'leaf', 'botanical']): meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Printed", "Botanical", "Polycotton", "Leaf Print Casual"
    elif 'embro-flower' in fld_low or ('embro' in fld_low and 'flower' in fld_low): meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Embroidered", "Embroidered", "Cotton", "Floral Embriodered Casual"
    elif 'linen-e-' in fld_low: meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Embroidered", "Embroidered", "Cotton", "Embriodered Print Double-Breasted Casual"
    elif 'embro' in fld_low or 'embroidered' in ai_pat.lower(): meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Embroidered", "Embroidered", "Cotton", "Embriodered Casual"
    elif any(w in fld_low for w in ['check', 'chacks', 'turkys']) or 'check' in ai_pat.lower(): meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Checked", "Checked", "Cotton Blend", "Chacks print Casual"
    elif any(w in fld_low for w in ['strip', 'lining', 'crazy-full', 'crazy-half']) or 'strip' in ai_pat.lower():
        meesho_pattern, meesho_print_type = "Striped", "Striped"
        meesho_fabric = "Cotton" if 'oxford' in fld_low else ("Polycotton" if any(w in fld_low for w in ['crush-lining', 'lilen-strip', 'sunrise-lining']) else (ai_mat if ai_mat in ('Cotton', 'Polycotton', 'Cotton Blend', 'Polyester') else "Polyester"))
        title_desc = "Striped Mandarin Collar" if meesho_neck == "Mandarin" else "Striped Casual"
    elif 'rib-shirt' in fld_low or 'corduroy' in fld_low: meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Solid", "Solid", "Polyester", "Corduroy Casual"
    elif 'short-kurta' in fld_low: meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Solid", "Solid", "Polyester", "Mandarin Collar"
    elif 'utility' in fld_low: meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Solid", "Solid", "Polycotton", "Solid Casual"
    elif 'resort' in fld_low: meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Solid", "Solid", "Cotton Blend", "Solid Casual"
    elif 'crush' in fld_low: meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Solid", "Solid", "Polyester", "Solid Casual"
    elif 'insta' in fld_low or re.match(r'^shirt-\d+', clean_style.lower()): meesho_pattern, meesho_print_type, meesho_fabric, title_desc = "Solid", "Solid", "Polyester", "Textured Casual"
    else:
        meesho_pattern = ai_pat if ai_pat else "Solid"
        meesho_print_type, meesho_fabric = meesho_pattern, (ai_mat if ai_mat else DEFAULT_CATEGORY_FABRICS.get(cat, "Cotton Blend"))
        title_desc = "Solid Casual" if meesho_pattern.lower() == 'solid' else f"{meesho_pattern} Casual"

    brand_str = f"{ctx['brand']} " if ctx.get('brand') else ""
    g_title, cat_label = ("Women's" if det_gen == "Women" else "Men's"), CATEGORY_LABELS.get(cat, "Casual Wear")
    if cat == 'shirt':
        product_name = f"{brand_str}{g_title} {title_desc} Shirt".strip() if 'Double-Breasted' in title_desc else f"{brand_str}{g_title} {title_desc} {title_sleeve} Shirt".strip()
    elif cat == 'cargo':
        product_name = f"{brand_str}{g_title} {meesho_pattern} Cargo Pants".strip()
    elif cat == 'joggers':
        product_name = f"{brand_str}{g_title} {meesho_pattern} Jogger Pants".strip()
    elif cat == 'jeans':
        product_name = f"{brand_str}{g_title} {meesho_pattern} Relaxed Fit Jeans".strip()
    elif cat == 'shorts':
        product_name = f"{brand_str}{g_title} {meesho_pattern} Casual Shorts".strip()
    elif cat in ('trousers', 'pants'):
        product_name = f"{brand_str}{g_title} {meesho_pattern} Casual Trousers".strip()
    else:
        product_name = f"{brand_str}{g_title} {title_desc} {cat_label}".strip()
    return {'product_name': re.sub(r'\s+', ' ', product_name).strip(), 'color': meesho_color_desired, 'fabric': meesho_fabric, 'pattern': meesho_pattern, 'print_type': meesho_print_type, 'neck': meesho_neck, 'sleeve_length': meesho_sleeve}

def run_meesho(uploaded_file, ctx, size_charts_data=None):
    wb = load_workbook_clean(uploaded_file, uploaded_file.name)
    m_info = analyze_meesho_template(wb)
    if not m_info: raise ValueError("Meesho template sheet ('Fields + Description:') nahi mili. Kripya valid Meesho template upload karein.")
    ws = m_info['main_ws']
    try: ungroup_worksheet(ws)
    except Exception: pass

    headers, dropdown_map, rec_diff, tpl_cat, tpl_gen = m_info['headers'], m_info['dropdown_map'], m_info['rec_return_diff'], m_info['detected_category'], m_info['detected_gender']
    norm_to_col = {}
    for c, h_name in headers.items():
        nh = _norm_h(h_name)
        if nh and nh not in norm_to_col: norm_to_col[nh] = c

    def get_mcol(candidates):
        for cand in candidates:
            nc = _norm_h(cand)
            if nc in norm_to_col: return norm_to_col[nc]
        return None

    c_prod_name, c_variation, c_meesho_price, c_return_price, c_mrp = get_mcol(['Product Name']), get_mcol(['Variation']), get_mcol(['Meesho Price']), get_mcol(['Wrong/Defective Returns Price']), get_mcol(['MRP'])
    c_gst, c_hsn, c_weight, c_inventory, c_country = get_mcol(['GST %', 'GST']), get_mcol(['HSN ID', 'HSN', 'HSN Code']), get_mcol(['Net Weight (gms)', 'Net Weight']), get_mcol(['Inventory']), get_mcol(['Country of Origin'])
    c_mfg_name, c_mfg_addr, c_mfg_pin = get_mcol(['Manufacturer Name']), get_mcol(['Manufacturer Address']), get_mcol(['Manufacturer Pincode'])
    c_pkr_name, c_pkr_addr, c_pkr_pin = get_mcol(['Packer Name']), get_mcol(['Packer Address']), get_mcol(['Packer Pincode'])
    c_imp_name, c_imp_addr, c_imp_pin = get_mcol(['Importer Name']), get_mcol(['Importer Address']), get_mcol(['Importer Pincode'])
    c_color, c_fabric, c_fit, c_generic = get_mcol(['Color', 'Colour']), get_mcol(['Fabric']), get_mcol(['Fit/Shape', 'Fit/ Shape', 'Fit']), get_mcol(['Generic Name'])
    c_neck, c_net_qty, c_occasion, c_pattern, c_print_type, c_sleeve_len = get_mcol(['Neck', 'Collar']), get_mcol(['Net Quantity (N)', 'Net Quantity']), get_mcol(['Occasion']), get_mcol(['Pattern']), get_mcol(['Print Or Pattern Type', 'Print or Pattern Type']), get_mcol(['Sleeve Length'])
    c_chest, c_length_sz, c_shoulder = get_mcol(['Chest Size', 'Bust Size']), get_mcol(['Length Size']), get_mcol(['Shoulder Size'])
    c_stretch, c_type, c_waist_rise, c_hip, c_waist_sz, c_inseam_sz = get_mcol(['Stretchability']), get_mcol(['Type']), get_mcol(['Waist Rise']), get_mcol(['Hip Size']), get_mcol(['Waist Size']), get_mcol(['Inseam Length', 'Inseam Size'])
    dynamic_img_cols = []
    for c, h_name in headers.items():
        if re.search(r'\bimage\s*\d*\b', h_name, flags=re.IGNORECASE):
            dynamic_img_cols.append(c)
    if not dynamic_img_cols:
        dynamic_img_cols = [get_mcol(['Image 1 (Front)', 'Image 1', 'Image1']), get_mcol(['Image 2', 'Image2']), get_mcol(['Image 3', 'Image3']), get_mcol(['Image 4', 'Image4'])]
    c_imgs = [c for c in dynamic_img_cols if c]
    c_style_id, c_sku_id, c_brand_name, c_group_id = get_mcol(['Product ID / Style ID', 'Style ID', 'Product ID']), get_mcol(['SKU ID', 'Seller SKU', 'SKU']), get_mcol(['Brand Name']), get_mcol(['Group ID'])
    c_desc = get_mcol(['Product Description', 'Description'])
    c_brand_dd = get_mcol(['Brand'])
    c_distress, c_hemline, c_length_opt, c_pockets, c_sleeve_style, c_waist_closure = get_mcol(['Distress']), get_mcol(['Hemline']), get_mcol(['Length']), get_mcol(['Number of Pockets']), get_mcol(['Sleeve Styling']), get_mcol(['Waist closure', 'Waist Closure'])
    c_style_opt = get_mcol(['Style'])

    def mset(row_idx, col_idx, val, fill=None, font=None):
        if not col_idx: return
        cell = ws.cell(row_idx, col_idx)
        if val not in (None, ''):
            opts = dropdown_map.get(col_idx)
            if opts:
                cell.value = smart_pick_dropdown_value(opts, desired=val, header_name=headers.get(col_idx, ''), cat=cat, gender=det_gen, ai_data=ctx.get('vision_results', {}).get(clean_style, {}))
            else:
                cell.value = val
        if fill: cell.fill = fill
        if font: cell.font = font

    curr_r = 5
    check_col = c_prod_name or c_sku_id or 4
    while curr_r <= ws.max_row and ws.cell(curr_r, check_col).value not in (None, ''): curr_r += 1

    mfg_name, mfg_addr, mfg_pin = _parse_meesho_mfg_details(ctx.get('mfg', ''))
    raw_meesho_price, raw_return_price, raw_mrp = str(ctx.get('selling_price') or '').strip(), str(ctx.get('meesho_return_price') or '').strip(), str(ctx.get('mrp') or '').strip()
    meesho_price_val = int(raw_meesho_price) if raw_meesho_price.isdigit() else (raw_meesho_price or None)
    mrp_val = int(raw_mrp) if raw_mrp.isdigit() else (raw_mrp or None)
    return_price_val = (int(raw_return_price) if raw_return_price.isdigit() else raw_return_price) if raw_return_price else ((meesho_price_val - rec_diff) if (isinstance(meesho_price_val, int) and meesho_price_val > rec_diff) else None)
    gst_val, inv_val = int(ctx.get('meesho_gst', 5)), int(ctx.get('quantity', 0))

    total_added, preview = 0, []
    sc_meas_all = ctx.get('size_chart_measurements') or {}

    for raw_fld in ctx['folders']:
        clean_style = clean_sku_name(raw_fld)
        cat = resolve_category(clean_style, ctx, ws.title)
        if cat == 'apparel' and tpl_cat and tpl_cat != 'apparel': cat = tpl_cat
        det_gen = tpl_gen if tpl_gen in ('Men', 'Women') else resolve_gender(clean_style, ctx)
        det_col = resolve_color(raw_fld, clean_style, ctx)
        sc_data = sc_meas_all.get(raw_fld) or sc_meas_all.get('default') or {}

        attrs = _infer_meesho_garment_attributes(raw_fld, clean_style, cat, det_gen, det_col, ctx)
        if sc_data.get('sleeve_length') and not any(w in raw_fld.lower() for w in ['full', 'half', 'short']):
            if 'long' in str(sc_data['sleeve_length']).lower() or 'full' in str(sc_data['sleeve_length']).lower(): attrs['sleeve_length'] = "Long Sleeves"
            elif 'short' in str(sc_data['sleeve_length']).lower(): attrs['sleeve_length'] = "Short Sleeves"

        sku_img_urls = get_sku_img_urls(raw_fld, ctx, clean_style)
        weight_val = get_smart_weight_and_dims(cat)['item_wt']
        hsn_desired, hsn_is_auto = resolve_hsn_with_flag(ctx.get('hsn'), cat, raw_fld)
        generic_desired = "Bottom Wear" if (c_waist_sz or cat in ('trousers', 'cargo', 'joggers', 'jeans', 'pants')) else ("Shirts" if cat == 'shirt' else CATEGORY_LABELS.get(cat, "Shirts"))
        bullets_list, desc_text = build_freehand_bullets_and_desc(cat, ctx.get('brand', ''), det_gen, attrs['fabric'])

        preview.append({'Sheet': ws.title, 'Product ID / Style ID': clean_style, 'Group ID': 'Blank (Highlighted - Manual Pending)', 'Product Name': attrs['product_name'], 'Color': smart_pick_dropdown_value(dropdown_map.get(c_color), attrs['color'], "Black"), 'HSN': f"{hsn_desired} (Auto-Highlighted)" if hsn_is_auto else hsn_desired, 'Weight (g)': weight_val, 'Size Chart Used': 'Yes (ZIP)' if sc_data else 'Smart Auto', 'Meesho Price': meesho_price_val or 'Highlight'})

        for sz in ctx['sizes']:
            clean_sz = clean_sku_name(sz)
            full_sku = f"{clean_style}-{clean_sz}"
            var_desired = MEESHO_VARIATION_SYNONYMS.get(clean_sz.lower(), clean_sz)
            meas = resolve_complete_measurements_for_size(clean_sz, cat, sc_data, det_gen)

            mset(curr_r, c_prod_name, attrs['product_name'])
            mset(curr_r, c_variation, var_desired)
            if c_meesho_price:
                if meesho_price_val is not None: ws.cell(curr_r, c_meesho_price).value = meesho_price_val
                else: ws.cell(curr_r, c_meesho_price).fill = HIGHLIGHT_FILL; ws.cell(curr_r, c_meesho_price).font = HIGHLIGHT_FONT
            if c_return_price:
                if return_price_val is not None: ws.cell(curr_r, c_return_price).value = return_price_val
                elif meesho_price_val is None: ws.cell(curr_r, c_return_price).fill = HIGHLIGHT_FILL; ws.cell(curr_r, c_return_price).font = HIGHLIGHT_FONT
            if c_mrp:
                if mrp_val is not None: ws.cell(curr_r, c_mrp).value = mrp_val
                else: ws.cell(curr_r, c_mrp).fill = HIGHLIGHT_FILL; ws.cell(curr_r, c_mrp).font = HIGHLIGHT_FONT

            mset(curr_r, c_gst, gst_val)
            mset(curr_r, c_hsn, hsn_desired, fill=(HIGHLIGHT_FILL if hsn_is_auto else None), font=(HIGHLIGHT_FONT if hsn_is_auto else None))
            mset(curr_r, c_weight, weight_val); mset(curr_r, c_inventory, inv_val); mset(curr_r, c_country, "India")
            mset(curr_r, c_mfg_name, mfg_name or None, fill=(HIGHLIGHT_FILL if not mfg_name else None))
            mset(curr_r, c_mfg_addr, mfg_addr or None, fill=(HIGHLIGHT_FILL if not mfg_addr else None))
            mset(curr_r, c_mfg_pin, mfg_pin or None, fill=(HIGHLIGHT_FILL if not mfg_pin else None))
            mset(curr_r, c_pkr_name, mfg_name or None, fill=(HIGHLIGHT_FILL if not mfg_name else None))
            mset(curr_r, c_pkr_addr, mfg_addr or None, fill=(HIGHLIGHT_FILL if not mfg_addr else None))
            mset(curr_r, c_pkr_pin, mfg_pin or None, fill=(HIGHLIGHT_FILL if not mfg_pin else None))
            mset(curr_r, c_imp_name, "Not Required"); mset(curr_r, c_imp_addr, "Not Required"); mset(curr_r, c_imp_pin, "Not Required")
            mset(curr_r, c_color, attrs['color']); mset(curr_r, c_fabric, attrs['fabric'])
            mset(curr_r, c_fit, "Cargo" if cat == 'cargo' else ("Jogger Pants" if cat == 'joggers' else resolve_fit_type(clean_style, cat, ctx)))
            mset(curr_r, c_generic, generic_desired); mset(curr_r, c_net_qty, 1)
            mset(curr_r, c_occasion, resolve_occasion(clean_style, cat, ctx)); mset(curr_r, c_pattern, attrs['pattern']); mset(curr_r, c_print_type, attrs['print_type'])
            if c_neck: mset(curr_r, c_neck, attrs['neck'])
            if c_sleeve_len: mset(curr_r, c_sleeve_len, attrs['sleeve_length'])

            is_bottom_sheet = bool(c_waist_sz or cat in ('trousers', 'cargo', 'joggers', 'jeans', 'pants'))
            if c_chest: mset(curr_r, c_chest, meas['chest'])
            if c_shoulder: mset(curr_r, c_shoulder, meas['shoulder'])
            if c_waist_sz: mset(curr_r, c_waist_sz, meas['waist'])
            if c_hip: mset(curr_r, c_hip, meas['hip'])
            if c_inseam_sz: mset(curr_r, c_inseam_sz, meas['inseam'])
            if c_length_sz: mset(curr_r, c_length_sz, meas['bottom_length'] if is_bottom_sheet else meas['front_length'])
            if c_type: mset(curr_r, c_type, "Cargos" if cat == 'cargo' else ("Joggers" if cat == 'joggers' else "Regular"))
            if c_waist_rise: mset(curr_r, c_waist_rise, "Mid Rise")

            for img_i, c_im in enumerate(c_imgs):
                if c_im and img_i < len(sku_img_urls):
                    ws.cell(curr_r, c_im).value = sku_img_urls[img_i]
            mset(curr_r, c_style_id, clean_style); mset(curr_r, c_sku_id, full_sku); mset(curr_r, c_brand_name, ctx.get('brand', ''))

            if c_group_id:
                ws.cell(curr_r, c_group_id).value = None
                ws.cell(curr_r, c_group_id).fill = HIGHLIGHT_FILL
                ws.cell(curr_r, c_group_id).font = HIGHLIGHT_FONT

            if c_desc: mset(curr_r, c_desc, desc_text)
            if c_brand_dd and ctx.get('brand'):
                b_opts = dropdown_map.get(c_brand_dd, [])
                matched_b = next((o for o in b_opts if str(o).strip().lower() == ctx['brand'].strip().lower()), None)
                if matched_b: ws.cell(curr_r, c_brand_dd).value = matched_b

            if c_hemline: mset(curr_r, c_hemline, "Straight")
            if c_length_opt: mset(curr_r, c_length_opt, "Full Length" if is_bottom_sheet else "Regular")
            if c_pockets:
                fld_low = f"{raw_fld} {clean_style}".lower()
                if cat == 'cargo':
                    p_cnt = '6' if any(k in fld_low for k in ['6-pocket', '6pocket', '6 pocket', 'six', '6p']) else '4'
                elif cat == 'jeans':
                    p_cnt = '5'
                elif cat in ('trousers', 'pants'):
                    p_cnt = '4'
                elif cat == 'joggers':
                    p_cnt = '2'
                elif cat == 'shirt':
                    p_cnt = '1'
                else:
                    p_cnt = '2' if is_bottom_sheet else '1'
                mset(curr_r, c_pockets, p_cnt)
            if c_sleeve_style: mset(curr_r, c_sleeve_style, "Regular")
            if c_stretch: mset(curr_r, c_stretch, "No")
            if c_distress: mset(curr_r, c_distress, "Not Applicable")
            if c_waist_closure:
                mset(curr_r, c_waist_closure, "Drawstring" if cat in ('cargo', 'joggers') else "Button")
            if c_style_opt:
                fld_low = f"{raw_fld} {clean_style}".lower()
                if 'korean' in fld_low: mset(curr_r, c_style_opt, "Korean")
                elif 'japanese' in fld_low: mset(curr_r, c_style_opt, "Japanese")
            curr_r += 1; total_added += 1

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return output.getvalue(), preview, total_added, ws.title

MP_FIELD_CANDIDATES = {
    'Flipkart': {'sku': ['seller sku id', 'listing sku', 'seller sku', 'seller sku code', 'sku id', 'sku', 'style code'], 'group_id': ['group id', 'groupid'], 'style_code': ['style code', 'stylecode'], 'listing_status': ['listing status'], 'title': ['product title', 'listing title', 'title', 'product name', 'model name'], 'brand': ['brand', 'brand name'], 'type': ['type', 'neck type'], 'pack_of': ['pack of'], 'suitable_for': ['suitable for'], 'description': ['description', 'product description', 'long description'], 'mrp': ['mrp (inr)', 'mrp', 'maximum retail price', 'list price', 'mrp inr'], 'price': ['your selling price (inr)', 'your selling price', 'selling price', 'flipkart selling price', 'price', 'your price'], 'hsn': ['hsn', 'hsn code'], 'gst': ['tax code', 'gst', 'gst %', 'tax', 'luxury cess'], 'inventory': ['stock', 'stock count', 'inventory', 'quantity'], 'color': ['color', 'color family', 'colour', 'base color'], 'brand_color': ['brand color', 'brand colour'], 'size': ['brand size', 'size', 'size value', 'variant size'], 'fabric': ['fabric', 'fabric type', 'material', 'primary fabric'], 'pattern': ['pattern', 'pattern type'], 'fit': ['fit', 'fit type'], 'occasion': ['occasion', 'usage'], 'country': ['country of origin', 'origin country', 'country'], 'generic_kw': ['search keywords', 'keywords', 'search terms'], 'gender': ['ideal for', 'gender'], 'care': ['fabric care', 'wash care', 'care instructions'], 'sleeve': ['sleeve', 'sleeve length'], 'manufacturer': ['manufacturer details', 'manufactured by', 'manufacturer'], 'packer': ['packer details', 'packed by', 'packer', 'marketed by', 'importer details'], 'img1': ['main image url', 'image url 1', 'image 1', 'image1', 'primary image url'], 'chest': ['chest', 'chest size', 'bust', 'bust size'], 'waist': ['waist', 'waist size'], 'hip': ['hip', 'hip size'], 'shoulder': ['shoulder', 'shoulder size', 'across shoulder'], 'length': ['length', 'length size', 'front length'], 'inseam': ['inseam', 'inseam length'], 'weight': ['weight (kg)', 'package weight (kg)', 'package weight', 'weight', 'net weight', 'volumetric weight', 'weight (g)'], 'pkg_l': ['length (cm)', 'package length', 'volumetric length', 'package length (cm)'], 'pkg_w': ['breadth (cm)', 'package breadth', 'package width', 'width (cm)', 'package breadth (cm)'], 'pkg_h': ['height (cm)', 'package height', 'package height (cm)']},
    'Myntra': {'sku': ['seller sku', 'sku', 'sku id', 'style code', 'vendor article number'], 'title': ['style name', 'product name', 'title', 'item name', 'vendor article name'], 'brand': ['brand', 'brand name', 'vendor brand'], 'description': ['style description', 'description', 'product description'], 'mrp': ['mrp', 'maximum retail price', 'list price'], 'price': ['selling price', 'price', 'wholesale price', 'article price'], 'hsn': ['hsn', 'hsn code'], 'season': ['season', 'season code'], 'year': ['year', 'season year'], 'occasion': ['occasion', 'usage'], 'color': ['color', 'colour', 'primary color', 'prominent colour'], 'size': ['size', 'variant size', 'standard size'], 'fabric': ['fabric', 'material', 'composition'], 'pattern': ['pattern', 'print', 'print or pattern type'], 'fit': ['fit', 'fit type'], 'country': ['country of origin', 'country'], 'generic_kw': ['keywords', 'search keywords'], 'gender': ['gender', 'customer gender', 'age group'], 'care': ['wash care', 'care instructions'], 'sleeve': ['sleeve length', 'sleeve styling'], 'manufacturer': ['manufactured by', 'manufacturer', 'manufacturer details'], 'packer': ['marketed by', 'packer details', 'packed by', 'importer'], 'img1': ['image 1', 'image1', 'images1', 'main image url', 'primary image url', 'front image'], 'chest': ['chest', 'chest size', 'bust', 'bust size', 'garment chest'], 'waist': ['waist', 'waist size', 'garment waist'], 'hip': ['hip', 'hip size', 'garment hip'], 'shoulder': ['shoulder', 'shoulder size', 'across shoulder'], 'length': ['length', 'front length', 'garment length'], 'inseam': ['inseam', 'inseam length'], 'weight': ['weight', 'net weight', 'package weight', 'article weight'], 'pkg_l': ['package length', 'length (cm)'], 'pkg_w': ['package width', 'package breadth', 'width (cm)'], 'pkg_h': ['package height', 'height (cm)']},
}

def run_generic_marketplace(uploaded_file, ctx, mp):
    raw_bytes = None
    try:
        if hasattr(uploaded_file, "getvalue"):
            raw_bytes = uploaded_file.getvalue()
        elif hasattr(uploaded_file, "read"):
            uploaded_file.seek(0)
            raw_bytes = uploaded_file.read()
            uploaded_file.seek(0)
    except Exception:
        raw_bytes = None
    wb = load_workbook_clean(uploaded_file, uploaded_file.name)
    fields = MP_FIELD_CANDIDATES.get(mp, MP_FIELD_CANDIDATES['Flipkart'])
    mrp_fill, mrp_font = HIGHLIGHT_FILL, HIGHLIGHT_FONT
    best_ws, best_row, best_score = None, None, 0
    sku_cands = [_norm_h(x) for x in fields['sku']]
    all_field_cands = {_norm_h(x) for cand_list in fields.values() for x in cand_list}
    skip_sheets = {'index', 'help', 'instructions', 'instruction', 'guidelines', 'guideline', 'overview', 'summary', 'dropdown', 'master', 'masterdata'}
    sheet_order = [s for s in wb.sheetnames if _norm_h(s) not in skip_sheets] + [s for s in wb.sheetnames if _norm_h(s) in skip_sheets]
    for sname in sheet_order:
        ws_try = wb[sname]
        for r in range(1, min(ws_try.max_row, 20) + 1):
            vals = [_norm_h(ws_try.cell(r, c).value) for c in range(1, min(ws_try.max_column, 120) + 1)]
            sku_hits = sum(2 for v in vals if v in sku_cands)
            if sku_hits == 0:
                sku_hits = sum(1 for v in vals if v and ('sellersku' in v or 'skuid' in v or 'listingsku' in v))
            if sku_hits > 0:
                total_hits = sku_hits * 10 + sum(1 for v in vals if v in all_field_cands)
                if total_hits > best_score:
                    best_score, best_ws, best_row = total_hits, ws_try, r
    if best_ws is None or best_score <= 0:
        raise ValueError(f"{mp} template me 'sku' header wali sheet nahi mili.")
    ws, header_row = best_ws, best_row
    try: ungroup_worksheet(ws)
    except Exception: pass

    cols = {}
    for c in range(1, ws.max_column + 1):
        h = _norm_h(ws.cell(header_row, c).value)
        if h and h not in cols: cols[h] = c

    def find(cands):
        for cd in cands:
            n = _norm_h(cd)
            if n in cols: return cols[n]
        for cd in cands:
            n = _norm_h(cd)
            if len(n) >= 5:
                for h_key, col_idx in cols.items():
                    if n in h_key:
                        return col_idx
        return None

    fcol = {k: find(v) for k, v in fields.items()}
    sku_col = fcol['sku'] or (find(['sku']) or 1)
    img_cols = []
    for c in range(1, ws.max_column + 1):
        hn = _norm_h(ws.cell(header_row, c).value) or ''
        if re.match(r'^(main|other|primary|secondary|additional)?(image|img|images|model)(url)?\d*$', hn) and 'swatch' not in hn:
            img_cols.append(c)
    if fcol.get('img1'):
        if fcol['img1'] in img_cols:
            img_cols.remove(fcol['img1'])
        img_cols.insert(0, fcol['img1'])
    bullet_cols = sorted({c for c in range(1, ws.max_column + 1) if re.match(r'(bulletpoint|keyfeature|highlight)\d*$', _norm_h(ws.cell(header_row, c).value) or '')})

    start_row = header_row + 1
    meta_tokens = {'mandatory', 'optional', 'conditional', 'free text', 'dropdown', 'example', 'valid values', 'recommended'}
    for _ in range(5):
        if start_row > ws.max_row:
            break
        sku_v = ws.cell(start_row, sku_col).value
        row_sample = [str(ws.cell(start_row, c).value or '').strip().lower() for c in range(1, min(ws.max_column, 30) + 1)]
        meta_hits = sum(1 for rv in row_sample if any(mt in rv for mt in meta_tokens))
        if sku_v not in (None, '') or meta_hits >= 3:
            start_row += 1
        else:
            break

    index_allowed = {}
    if mp == 'Flipkart' and 'Index' in wb.sheetnames:
        ws_idx = wb['Index']
        for ic in range(1, min(ws_idx.max_column, 80) + 1):
            ih = _norm_h(ws_idx.cell(2, ic).value)
            if not ih:
                continue
            vals_list = []
            for ir in range(3, min(ws_idx.max_row, 300) + 1):
                iv = ws_idx.cell(ir, ic).value
                if iv not in (None, '') and str(iv).strip() not in vals_list:
                    vals_list.append(str(iv).strip())
            if vals_list:
                index_allowed[ih] = vals_list

    xls_writes = []

    def W(row, key, value, fill=None, font=None):
        c = fcol.get(key)
        if not c: return
        cell = ws.cell(row, c)
        final_val = None
        if value not in (None, ''):
            hdr_txt = str(ws.cell(header_row, c).value or '')
            opts = get_dropdown_options_for_column(ws, c)
            if not opts and index_allowed:
                opts = index_allowed.get(_norm_h(hdr_txt), [])
            if opts:
                final_val = smart_pick_dropdown_value(opts, desired=value, header_name=hdr_txt, cat=cat, gender=det_gen, ai_data=ctx.get('vision_results', {}).get(clean_style, {}))
            else:
                final_val = value
            cell.value = final_val
        if fill: cell.fill = fill
        if font: cell.font = font
        if final_val not in (None, '') or fill is not None:
            xls_writes.append((row, c, final_val, fill is not None))

    count, preview = 0, []
    sc_meas_all = ctx.get('size_chart_measurements') or {}
    year_desired = str(datetime.now().year)

    for raw_fld in ctx['folders']:
        clean_style = clean_sku_name(raw_fld)
        det_col = resolve_color(raw_fld, clean_style, ctx)
        cat, det_gen = resolve_category(clean_style, ctx, ws.title), resolve_gender(clean_style, ctx)
        color_family_val = map_to_standard_color_map(det_col)
        mat_val, sleeve_val = resolve_fabric(clean_style, cat, ctx), resolve_sleeve_length(clean_style, cat, ctx)
        if mp == 'Flipkart' and str(sleeve_val).lower() in ('short sleeve', 'half'):
            sleeve_val = 'Half Sleeve'
        fit_desired, occ_desired, season_desired = resolve_fit_type(clean_style, cat, ctx), resolve_occasion(clean_style, cat, ctx), resolve_season(clean_style, cat, ctx)
        w_dims = get_smart_weight_and_dims(cat)
        bullets_list, desc_text = build_freehand_bullets_and_desc(cat, ctx['brand'], det_gen, mat_val)
        if mp == 'Flipkart':
            kw_parts = [p.strip() for p in [f"{det_gen} {cat}".strip(), f"{det_col} {cat}".strip(), f"{ctx.get('brand', '')} {cat}".strip(), ctx.get('keywords', '').split(',')[0].strip() if ctx.get('keywords') else '', f"Casual {cat}".strip()] if p.strip()]
            gen_kw = "::".join(dict.fromkeys(kw_parts))[:200]
        else:
            gen_kw = re.sub(r'\s+', ' ', str(generate_generic_keywords_200(cat, det_col, ctx['keywords'], det_gen)).replace(';', ' ')).strip()
        urls = get_sku_img_urls(raw_fld, ctx, clean_style)
        sc_data = sc_meas_all.get(raw_fld) or sc_meas_all.get('default') or {}
        hsn_val, hsn_is_auto = resolve_hsn_with_flag(ctx.get('hsn'), cat, raw_fld)
        wt_col_hdr = str(ws.cell(header_row, fcol['weight']).value or '').lower() if fcol.get('weight') else ''
        wt_val = round(w_dims['item_wt'] / 1000.0, 3) if 'kg' in wt_col_hdr else w_dims['item_wt']
        gst_val = f"GST_{ctx['mp_gst']}" if (mp == 'Flipkart' and ctx.get('mp_gst') is not None) else ctx.get('mp_gst')
        fk_type_val = 'Polo Neck' if ('polo' in cat.lower() or 'polo' in clean_style.lower()) else 'Round Neck'
        fk_care_val = 'Regular Machine Wash' if mp == 'Flipkart' else 'Machine Wash'
        preview.append({'SKU': clean_style, 'Category': cat, 'Gender': det_gen, 'Color': det_col, 'Fit': fit_desired, 'Occasion': occ_desired, 'Season': f"{season_desired} ({year_desired})", 'HSN': f"{hsn_val} (Auto-Highlighted)" if hsn_is_auto else hsn_val, 'Weight (g)': w_dims['item_wt']})

        for sz in ctx['sizes']:
            clean_sz = clean_sku_name(sz)
            full_sku = f"{clean_style}-{clean_sz}"
            meas = resolve_complete_measurements_for_size(clean_sz, cat, sc_data, det_gen)
            r = start_row + count
            W(r, 'sku', full_sku)
            W(r, 'group_id', clean_style)
            W(r, 'style_code', clean_style)
            W(r, 'listing_status', 'ACTIVE')
            W(r, 'title', build_sc_title(ctx['brand'], cat, full_sku, ctx['keywords'], 150, det_gen))
            W(r, 'brand', ctx['brand'])
            W(r, 'type', fk_type_val)
            W(r, 'pack_of', 1)
            W(r, 'suitable_for', 'Western Wear')
            W(r, 'description', _limit_desc_200(desc_text))
            W(r, 'color', color_family_val)
            W(r, 'brand_color', det_col)
            W(r, 'size', clean_sz); W(r, 'fabric', mat_val); W(r, 'pattern', 'Solid')
            W(r, 'fit', fit_desired); W(r, 'occasion', occ_desired); W(r, 'country', 'India')
            W(r, 'season', season_desired); W(r, 'year', year_desired)
            if gst_val is not None: W(r, 'gst', gst_val)
            if ctx.get('quantity') is not None: W(r, 'inventory', ctx['quantity'])
            W(r, 'generic_kw', gen_kw); W(r, 'gender', det_gen); W(r, 'care', fk_care_val)
            W(r, 'sleeve', sleeve_val)
            W(r, 'hsn', hsn_val, fill=(HIGHLIGHT_FILL if hsn_is_auto else None), font=(HIGHLIGHT_FONT if hsn_is_auto else None))
            W(r, 'manufacturer', ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            W(r, 'packer', ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            W(r, 'chest', meas['chest']); W(r, 'waist', meas['waist'])
            W(r, 'hip', meas['hip']); W(r, 'shoulder', meas['shoulder'])
            W(r, 'length', meas['length']); W(r, 'inseam', meas['inseam'])
            W(r, 'weight', wt_val); W(r, 'pkg_l', w_dims['cm_l']); W(r, 'pkg_w', w_dims['cm_w']); W(r, 'pkg_h', w_dims['cm_h'])
            for bi, bc in enumerate(bullet_cols):
                if bi < len(bullets_list):
                    ws.cell(r, bc).value = bullets_list[bi]
                    xls_writes.append((r, bc, bullets_list[bi], False))
            for ii, ic in enumerate(img_cols):
                if ii < len(urls):
                    ws.cell(r, ic).value = urls[ii]
                    xls_writes.append((r, ic, urls[ii], False))
            if fcol.get('mrp'):
                cell = ws.cell(r, fcol['mrp'])
                if ctx['mrp']:
                    cell.value = ctx['mrp']
                    xls_writes.append((r, fcol['mrp'], ctx['mrp'], False))
                else:
                    cell.fill = mrp_fill; cell.font = mrp_font
                    xls_writes.append((r, fcol['mrp'], None, True))
            W(r, 'price', ctx['selling_price'] or None)
            count += 1

    if raw_bytes and raw_bytes[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        try:
            import xlutils.copy
            import xlwt
            rb = xlrd.open_workbook(file_contents=raw_bytes, formatting_info=True)
            wb_wt = xlutils.copy.copy(rb)
            sheet_idx = rb.sheet_names().index(ws.title)
            ws_wt = wb_wt.get_sheet(sheet_idx)
            normal_style = xlwt.easyxf("font: name Calibri, height 220;")
            yellow_style = xlwt.easyxf("pattern: pattern solid, fore_colour yellow; font: name Calibri, height 220;")
            for r_i, c_i, v_i, is_y in xls_writes:
                if v_i is not None or is_y:
                    ws_wt.write(r_i - 1, c_i - 1, "" if v_i is None else v_i, yellow_style if is_y else normal_style)
            output_xls = io.BytesIO()
            wb_wt.save(output_xls)
            output_xls.seek(0)
            return output_xls.getvalue(), preview, count
        except Exception:
            pass

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return output.getvalue(), preview, count

def run_myntra(uploaded_file, ctx):
    wb = load_workbook_clean(uploaded_file, uploaded_file.name)
    data_sheets = [s for s in wb.sheetnames if not s.startswith('__') and s.lower() != 'masterdata']
    if not data_sheets: raise ValueError("Myntra template me valid data sheet nahi mili (e.g. Shirts, Jeans, Shorts, Skirts, etc.).")
    ws = wb[data_sheets[0]]
    try: ungroup_worksheet(ws)
    except Exception: pass

    header_row = 3
    headers = {c: str(ws.cell(header_row, c).value or '').strip() for c in range(1, ws.max_column + 1)}
    norm_to_col = {_norm_h(h): c for c, h in headers.items() if h}

    def find_mcol(candidates):
        for cand in candidates:
            nc = _norm_h(cand)
            if nc in norm_to_col: return norm_to_col[nc]
        return None

    c_style_group = find_mcol(['styleGroupId', 'stylegroup'])
    c_vendor_sku = find_mcol(['vendorSkuCode', 'vendor_sku', 'sku'])
    c_vendor_art_num = find_mcol(['vendorArticleNumber', 'stylecode', 'vendorarticlenumber'])
    c_vendor_art_name = find_mcol(['vendorArticleName', 'stylename', 'vendorarticlename'])
    c_brand = find_mcol(['brand'])
    c_mfg = find_mcol(['Manufacturer Name and Address with Pincode', 'manufacturer'])
    c_packer = find_mcol(['Packer Name and Address with Pincode', 'packer'])
    c_importer = find_mcol(['Importer Name and Address with Pincode', 'importer'])
    c_coo = find_mcol(['Country Of Origin'])
    c_coo2 = find_mcol(['Country Of Origin2'])
    c_coo3 = find_mcol(['Country Of Origin3'])
    c_coo4 = find_mcol(['Country Of Origin4'])
    c_coo5 = find_mcol(['Country Of Origin5'])
    c_art_type = find_mcol(['articleType'])
    c_brand_size = find_mcol(['Brand Size'])
    c_std_size = find_mcol(['Standard Size'])
    c_is_std_label = find_mcol(['is Standard Size present on Label'])
    c_brand_color = find_mcol(['Brand Colour (Remarks)', 'Brand Colour'])
    c_hsn = find_mcol(['HSN'])
    c_sku_code = find_mcol(['SKUCode'])
    c_mrp = find_mcol(['MRP'])
    c_isp = find_mcol(['ISP', 'Selling Price', 'Price'])
    c_age_group = find_mcol(['AgeGroup', 'Age Group'])
    c_prom_color = find_mcol(['Prominent Colour', 'Prominent Color'])
    c_sec_color = find_mcol(['Second Prominent Colour', 'Second Prominent Color'])
    c_third_color = find_mcol(['Third Prominent Colour', 'Third Prominent Color'])
    c_fashion_type = find_mcol(['FashionType', 'Fashion Type'])
    c_usage = find_mcol(['Usage'])
    c_year = find_mcol(['Year'])
    c_season = find_mcol(['season', 'Season'])
    c_ai_label = find_mcol(['AI Label'])
    c_product_details = find_mcol(['Product Details', 'description'])
    c_mat_care_desc = find_mcol(['materialCareDescription'])
    c_size_fit_desc = find_mcol(['sizeAndFitDescription'])
    c_disp_name = find_mcol(['productDisplayName', 'title'])
    c_fabric = find_mcol(['Fabric'])
    c_collar = find_mcol(['Collar', 'Neck'])
    c_sleeve_len = find_mcol(['Sleeve Length'])
    c_sleeve_style = find_mcol(['Sleeve Styling'])
    c_pattern = find_mcol(['Pattern'])
    c_fit = find_mcol(['Fit'])
    c_occasion = find_mcol(['Occasion'])
    c_weave = find_mcol(['Weave Pattern', 'Knit or Woven'])
    c_brand_fit_name = find_mcol(['Brand Fit Name'])
    c_surface_styling = find_mcol(['Surface Styling'])
    c_length = find_mcol(['Length'])
    c_hemline = find_mcol(['Hemline'])
    c_print_type = find_mcol(['Print or Pattern Type'])
    c_wash_care = find_mcol(['Wash Care'])
    c_pocket_type = find_mcol(['Pocket Type'])
    c_num_pockets = find_mcol(['Number of Pockets'])
    c_stitch = find_mcol(['Stitch'])
    c_add_ons = find_mcol(['Add-Ons'])
    c_sustainable = find_mcol(['Sustainable'])
    c_num_items = find_mcol(['Number of Items'])
    c_features = find_mcol(['Features'])
    c_net_qty_unit = find_mcol(['Net Quantity Unit'])
    c_theme = find_mcol(['Theme'])
    c_pkg_contains = find_mcol(['Package Contains'])
    c_net_qty = find_mcol(['Net Quantity'])
    c_waist_rise = find_mcol(['Waist Rise'])
    c_waistband = find_mcol(['Waistband'])
    c_closure = find_mcol(['Closure'])
    c_body_garment_sz = find_mcol(['Body or Garment Size'])
    c_reversible = find_mcol(['Reversible'])
    c_type = find_mcol(['Type'])
    c_fabric_type = find_mcol(['Fabric Type'])
    c_main_trend = find_mcol(['Main Trend'])
    c_img_front = find_mcol(['Front Image', 'Image 1', 'Image1'])
    c_img_side = find_mcol(['Side Image', 'Image 2', 'Image2'])
    c_img_back = find_mcol(['Back Image', 'Image 3', 'Image3'])
    c_img_detail = find_mcol(['Detail Angle', 'Image 4', 'Image4'])
    c_img_look = find_mcol(['Look Shot Image', 'Image 5', 'Image5'])
    c_img_add1 = find_mcol(['Additional Image 1', 'Image 6', 'Image6'])
    c_img_add2 = find_mcol(['Additional Image 2', 'Image 7', 'Image7'])
    c_across_shoulder = find_mcol(['Across Shoulder ( Inches )', 'Shoulder ( Inches )'])
    c_bust = find_mcol(['Bust ( Inches )', 'Garment Bust ( Inches )'])
    c_to_fit_bust = find_mcol(['To Fit Bust ( Inches )'])
    c_chest = find_mcol(['Chest ( Inches )', 'Garment Chest ( Inches )'])
    c_to_fit_chest = find_mcol(['To Fit Chest ( Inches )'])
    c_front_len = find_mcol(['Front Length ( Inches )', 'Skirt Length ( Inches )', 'Length ( Inches )'])
    c_sleeve_len_in = find_mcol(['Sleeve-Length ( Inches )'])
    c_waist = find_mcol(['Garment Waist ( Inches )', 'Waist ( Inches )'])
    c_to_fit_waist = find_mcol(['To Fit Waist ( Inches )'])
    c_inseam = find_mcol(['Inseam Length ( Inches )'])
    c_hips = find_mcol(['Hips ( Inches )', 'To Fit Hip ( Inches )'])

    curr_r = 4
    check_col = c_vendor_sku or c_style_group or c_vendor_art_num or c_vendor_art_name or 3
    while curr_r <= ws.max_row and ws.cell(curr_r, check_col).value not in (None, ''):
        curr_r += 1

    mrp_fill, mrp_font = HIGHLIGHT_FILL, HIGHLIGHT_FONT
    added, preview = 0, []
    sc_meas_all = ctx.get('size_chart_measurements') or {}
    year_desired = str(datetime.now().year)

    raw_mrp = str(ctx.get('mrp') or '').strip()
    mrp_val = int(raw_mrp) if raw_mrp.isdigit() else (raw_mrp or None)
    raw_isp = str(ctx.get('selling_price') or '').strip()
    isp_val = int(raw_isp) if raw_isp.isdigit() else (raw_isp or (mrp_val or None))

    style_group_counter = 0

    for raw_fld in ctx['folders']:
        style_group_counter += 1
        clean_style = clean_sku_name(raw_fld)
        style_code = pl_extract_style_code(raw_fld)
        det_col = resolve_color(raw_fld, clean_style, ctx)
        cat = resolve_category(clean_style, ctx, ws.title)
        det_gen = resolve_gender(clean_style, ctx)
        cat_label = CATEGORY_LABELS.get(cat, cat.title() if cat else "Casual Wear")
        color_family_val = map_to_standard_color_map(det_col)
        mat_val = resolve_fabric(clean_style, cat, ctx)
        sleeve_val = resolve_sleeve_length(clean_style, cat, ctx)
        fit_val = resolve_fit_type(clean_style, cat, ctx)
        fit_desired = f"{fit_val} Fit" if not fit_val.endswith('Fit') else fit_val
        occ_desired = resolve_occasion(clean_style, cat, ctx)
        season_desired = resolve_season(clean_style, cat, ctx)
        bullets_list, desc_text = build_freehand_bullets_and_desc(cat, ctx.get('brand', ''), det_gen, mat_val)
        product_details_text = "\n".join(bullets_list) if bullets_list else desc_text
        urls = get_sku_img_urls(raw_fld, ctx, clean_style)
        sc_data = sc_meas_all.get(raw_fld) or sc_meas_all.get('default') or {}
        hsn_val, hsn_is_auto = resolve_hsn_with_flag(ctx.get('hsn'), cat, raw_fld)
        ai_data = ctx.get('vision_results', {}).get(clean_style, {})

        age_group_val = 'Adults-Women' if det_gen == 'Women' else 'Adults-Men'
        package_contains_val = f"1 {ws.title.rstrip('s')}" if ws.title else f"1 {cat.title() if cat else 'Apparel'}"
        if 'pant' in cat.lower() or cat.lower() in ('jeans', 'trousers', 'cargo'): package_contains_val = f"1 {cat_label}"
        elif ws.title.lower() == 'shirts': package_contains_val = '1 Shirt'
        elif ws.title.lower() == 'shorts': package_contains_val = '1 Shorts'
        elif ws.title.lower() == 'skirts': package_contains_val = '1 Skirt'
        elif ws.title.lower() == 'jeans': package_contains_val = '1 Jeans Pant'

        preview.append({
            'Style Group': style_group_counter,
            'Base Style': style_code,
            'SKU': clean_style,
            'Sheet': ws.title,
            'Category': cat,
            'Gender': det_gen,
            'Color': det_col,
            'Fit': fit_desired,
            'Season': f"{season_desired} ({year_desired})",
            'HSN': f"{hsn_val} (Auto-Highlighted)" if hsn_is_auto else hsn_val,
            'MRP': mrp_val or 'Highlight',
            'ISP': isp_val or 'Highlight'
        })

        def M(col, val, fill=None, font=None):
            if not col: return
            cell = ws.cell(curr_r, col)
            if val not in (None, ''): cell.value = val
            if fill: cell.fill = fill
            if font: cell.font = font

        for sz in ctx['sizes']:
            clean_sz = clean_sku_name(sz)
            full_sku = f"{clean_style}-{clean_sz}"
            meas = resolve_complete_measurements_for_size(clean_sz, cat, sc_data, det_gen)
            myntra_title = build_sc_title(ctx.get('brand', ''), cat, full_sku, ctx.get('keywords', ''), 150, det_gen)

            M(c_style_group, style_group_counter)
            M(c_vendor_sku, full_sku)
            M(c_vendor_art_num, style_code)
            M(c_vendor_art_name, full_sku)
            M(c_brand, ctx.get('brand') or None)
            M(c_mfg, ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            M(c_packer, ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            if c_importer: M(c_importer, '')
            M(c_coo, 'India')
            for c_coo_extra in (c_coo2, c_coo3, c_coo4, c_coo5):
                if c_coo_extra: M(c_coo_extra, '')
            M(c_art_type, ws.title)
            M(c_brand_size, clean_sz)
            M(c_std_size, clean_sz)
            M(c_is_std_label, 'Yes')
            M(c_brand_color, det_col)
            if c_prom_color: M(c_prom_color, color_family_val)
            if c_sec_color: M(c_sec_color, '')
            if c_third_color: M(c_third_color, '')
            if c_sku_code: M(c_sku_code, full_sku)
            M(c_hsn, hsn_val, fill=(HIGHLIGHT_FILL if hsn_is_auto else None), font=(HIGHLIGHT_FONT if hsn_is_auto else None))

            if c_mrp:
                if mrp_val is not None: ws.cell(curr_r, c_mrp).value = mrp_val
                else: ws.cell(curr_r, c_mrp).fill = mrp_fill; ws.cell(curr_r, c_mrp).font = mrp_font

            if c_isp:
                if isp_val is not None: ws.cell(curr_r, c_isp).value = isp_val
                elif mrp_val is not None: ws.cell(curr_r, c_isp).value = mrp_val
                else: ws.cell(curr_r, c_isp).fill = mrp_fill; ws.cell(curr_r, c_isp).font = mrp_font

            M(c_age_group, age_group_val)
            M(c_fashion_type, 'Fashion')
            M(c_usage, 'Casual')
            M(c_year, year_desired)
            M(c_season, season_desired)
            if c_ai_label: M(c_ai_label, '')
            M(c_product_details, product_details_text)
            M(c_mat_care_desc, 'Machine Wash')
            if c_size_fit_desc: M(c_size_fit_desc, fit_desired)
            M(c_disp_name, myntra_title)
            M(c_fabric, mat_val)
            if c_fabric_type: M(c_fabric_type, mat_val)
            if c_pattern: M(c_pattern, ai_data.get('pattern') or 'Solid')
            if c_print_type: M(c_print_type, ai_data.get('print_type') or 'Solid')
            if c_fit: M(c_fit, fit_desired)
            if c_occasion: M(c_occasion, occ_desired)
            if c_collar: M(c_collar, ai_data.get('neck_collar') or 'Band Collar')
            if c_sleeve_len: M(c_sleeve_len, sleeve_val)
            if c_sleeve_style: M(c_sleeve_style, 'Regular Sleeves')
            if c_weave: M(c_weave, 'Regular')
            if c_brand_fit_name: M(c_brand_fit_name, 'Standard')
            if c_length: M(c_length, 'Regular' if cat in ('shirt', 'tshirt', 'jeans') else ('Knee Length' if cat == 'shorts' else 'Regular'))
            if c_hemline: M(c_hemline, 'Straight')
            if c_wash_care: M(c_wash_care, 'Machine Wash')
            if c_surface_styling: M(c_surface_styling, 'Chest Pocket' if cat == 'shirt' else 'NA')
            if c_pocket_type: M(c_pocket_type, 'NA')
            if c_num_pockets: M(c_num_pockets, '1' if cat == 'shirt' else ('2' if cat in ('jeans', 'trousers') else '4'))
            if c_stitch: M(c_stitch, 'Ready to Wear')
            if c_add_ons: M(c_add_ons, 'NA')
            if c_sustainable: M(c_sustainable, 'Regular')
            if c_num_items: M(c_num_items, '1')
            if c_features: M(c_features, 'NA')
            if c_net_qty_unit: M(c_net_qty_unit, 'Piece')
            if c_theme: M(c_theme, 'NA')
            if c_pkg_contains: M(c_pkg_contains, package_contains_val)
            if c_net_qty: M(c_net_qty, 1)
            if c_waist_rise: M(c_waist_rise, ai_data.get('waist_rise') or 'Mid-Rise')
            if c_waistband: M(c_waistband, 'Elasticated' if cat in ('joggers', 'co-ord set') else 'Button')
            if c_closure: M(c_closure, 'Button' if cat != 'joggers' else 'Drawstring')
            if c_body_garment_sz: M(c_body_garment_sz, 'Garment Measurements in')
            if c_reversible: M(c_reversible, 'No')
            if c_type: M(c_type, 'Denim Shorts' if cat == 'shorts' else ('Straight' if cat == 'skirt' else 'Regular'))
            if c_main_trend: M(c_main_trend, 'New Basics')

            if c_img_front and len(urls) > 0: ws.cell(curr_r, c_img_front).value = urls[0]
            if c_img_side and len(urls) > 1: ws.cell(curr_r, c_img_side).value = urls[1]
            if c_img_back and len(urls) > 2: ws.cell(curr_r, c_img_back).value = urls[2]
            if c_img_detail and len(urls) > 3: ws.cell(curr_r, c_img_detail).value = urls[3]
            if c_img_look and len(urls) > 4: ws.cell(curr_r, c_img_look).value = urls[4]
            if c_img_add1 and len(urls) > 5: ws.cell(curr_r, c_img_add1).value = urls[5]
            if c_img_add2 and len(urls) > 6: ws.cell(curr_r, c_img_add2).value = urls[6]

            if c_waist: M(c_waist, meas['waist'])
            if c_to_fit_waist: M(c_to_fit_waist, meas['to_fit_waist'])
            if c_inseam: M(c_inseam, meas['inseam'])
            if c_chest: M(c_chest, meas['chest'])
            if c_to_fit_chest: M(c_to_fit_chest, meas['chest'])
            if c_bust: M(c_bust, meas['bust'])
            if c_to_fit_bust: M(c_to_fit_bust, meas['to_fit_bust'])
            if c_front_len: M(c_front_len, meas['bottom_length'] if cat in ('jeans', 'shorts', 'skirt', 'trousers', 'cargo') else meas['front_length'])
            if c_across_shoulder: M(c_across_shoulder, meas['shoulder'])
            if c_hips: M(c_hips, meas['hip'])
            if c_sleeve_len_in: M(c_sleeve_len_in, meas['sleeve_in'])

            curr_r += 1; added += 1

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return output.getvalue(), preview, added, ws.title

IGNORED_AMZ_SHEET_KEYWORDS = ('instruction', 'guideline', 'image', 'browse data', 'dropdown', 'valid value', 'data definition', 'definition', 'example', 'change log', 'changelog', 'readme', 'help', 'hidden', 'lookup')

def _is_valid_vc_listing_sheet(ws):
    sname_low = str(ws.title or '').strip().lower()
    if any(k in sname_low for k in IGNORED_AMZ_SHEET_KEYWORDS) or ws.max_row < 4 or ws.max_column < 3: return False
    lbl_r, key_r, _ = _detect_amz_sheet_rows(ws, 3, 4, 7)
    has_sku_header, has_item_header = False, False
    for c in range(1, min(ws.max_column, 80) + 1):
        lbl = str(ws.cell(lbl_r, c).value or '').strip().lower()
        key = _norm_amazon_key(ws.cell(key_r, c).value) if key_r else ''
        if key in ('vendor_sku#1.value', 'contribution_sku#1.value') or lbl in ('vendor sku', 'sku', 'seller sku'): has_sku_header = True
        if key in ('item_name#1.value', 'brand#1.value', 'product_type#1.value') or lbl in ('item name', 'brand name', 'product type', 'model name'): has_item_header = True
    return has_sku_header and has_item_header

def _derive_parent_model_from_sku(sku_str, fallback_prefix=""):
    s = str(sku_str or '').strip()
    if not s: return fallback_prefix or "PARENT-SKU"
    stripped = re.sub(r'[-_](XXS|XS|S|M|L|XL|XXL|2XL|3XL|4XL|5XL|FREE|FREESIZE|\d{2})$', '', s, flags=re.IGNORECASE)
    return stripped if stripped else s

def _merge_vc_duplicate_cell_maps(existing_cells, new_cells, existing_score, new_score):
    primary, secondary = (new_cells, existing_cells) if new_score > existing_score else (existing_cells, new_cells)
    merged = dict(secondary)
    for k, v in primary.items():
        if v not in (None, ''): merged[k] = v
    return merged

def convert_vc_to_sc(vc_file, sc_file, ctx):
    wb_vc = load_workbook_clean(vc_file, getattr(vc_file, 'name', 'vc_file.xlsx'))
    wb_sc = load_workbook_clean(sc_file, getattr(sc_file, 'name', 'sc_file.xlsx'))
    ws_sc = next((wb_sc[s] for s in wb_sc.sheetnames if s.strip().lower() == 'template'), None) or pick_template_sheet(wb_sc)
    try: ungroup_worksheet(ws_sc)
    except Exception: pass

    sc_lbl_r, sc_key_r, sc_data_r = _detect_amz_sheet_rows(ws_sc, 4, 5, 7)
    sc_key_to_col, sc_lbl_occ_to_col, sc_lbl_counts, sc_col_to_lbl = {}, {}, {}, {}
    for c in range(1, ws_sc.max_column + 1):
        lbl = str(ws_sc.cell(sc_lbl_r, c).value or '').strip().lower()
        key = str(ws_sc.cell(sc_key_r, c).value or '').strip() if sc_key_r else ''
        nk = _norm_amazon_key(key)
        sc_col_to_lbl[c] = lbl
        if nk and nk not in sc_key_to_col: sc_key_to_col[nk] = c
        if lbl:
            occ = sc_lbl_counts.get(lbl, 0) + 1; sc_lbl_counts[lbl] = occ; sc_lbl_occ_to_col[(lbl, occ)] = c

    sc_sku_col = sc_key_to_col.get('contribution_sku#1.value') or sc_lbl_occ_to_col.get(('sku', 1)) or sc_lbl_occ_to_col.get(('seller sku', 1)) or 1
    sc_prod_type_col = sc_key_to_col.get('product_type#1.value') or sc_lbl_occ_to_col.get(('product type', 1)) or sc_lbl_occ_to_col.get(('feed product type', 1))
    sc_action_col = sc_key_to_col.get('::record_action') or sc_lbl_occ_to_col.get(('listing action', 1))
    sc_parentage_col = sc_key_to_col.get('parentage_level#1.value') or sc_lbl_occ_to_col.get(('parentage level', 1))
    sc_parent_sku_col = sc_key_to_col.get('child_parent_sku_relationship#1.parent_sku') or sc_lbl_occ_to_col.get(('parent sku', 1))
    sc_var_theme_col = sc_key_to_col.get('variation_theme#1.name') or sc_lbl_occ_to_col.get(('variation theme name', 1))
    sc_title_col = sc_key_to_col.get('item_name#1.value') or sc_lbl_occ_to_col.get(('item name', 1))
    sc_desc_col = sc_key_to_col.get('product_description#1.value') or sc_lbl_occ_to_col.get(('product description', 1)) or sc_lbl_occ_to_col.get(('description', 1))
    sc_prod_id_type_col = sc_key_to_col.get('amzn1.volt.ca.product_id_type') or sc_lbl_occ_to_col.get(('product id type', 1))
    sc_prod_id_val_col = sc_key_to_col.get('amzn1.volt.ca.product_id_value') or sc_lbl_occ_to_col.get(('product id', 1))
    sc_model_num_col = sc_key_to_col.get('model_number#1.value') or sc_lbl_occ_to_col.get(('model number', 1))
    sc_model_name_col = sc_key_to_col.get('model_name#1.value') or sc_lbl_occ_to_col.get(('model name', 1))
    sc_condition_col = sc_key_to_col.get('condition_type#1.value') or sc_lbl_occ_to_col.get(('item condition', 1))
    sc_fulfillment_col = sc_key_to_col.get('fulfillment_availability#1.fulfillment_channel_code') or sc_lbl_occ_to_col.get(('fulfillment channel code (in)', 1))
    sc_quantity_col = sc_key_to_col.get('fulfillment_availability#1.quantity') or sc_lbl_occ_to_col.get(('quantity (in)', 1)) or sc_lbl_occ_to_col.get(('quantity', 1))
    sc_shipping_tpl_col = sc_key_to_col.get('merchant_shipping_group#1.value') or sc_lbl_occ_to_col.get(('shipping template (in)', 1))
    sc_color_map_col = sc_key_to_col.get('color#1.standardized_values#1') or sc_lbl_occ_to_col.get(('color map', 1))
    sc_batt_req_col = sc_key_to_col.get('batteries_required#1.value') or sc_lbl_occ_to_col.get(('are batteries required?', 1))

    parent_inherited_sc_cols = {c for c, lbl in sc_col_to_lbl.items() if lbl in PARENT_INHERITED_LABELS}

    # Blank Seller Central template ki data start row (Row 8 / sc_data_r) aur niche ka prefilled example data clear karein
    # (cell.value = None use kiya hai taaki template ka format, macros aur dropdown validations 100% safe rahein)
    for r_clr in range(sc_data_r, ws_sc.max_row + 1):
        for c_clr in range(1, ws_sc.max_column + 1):
            ws_sc.cell(r_clr, c_clr).value = None
    curr_r = sc_data_r

    vc_listing_sheets = [wb_vc[s] for s in wb_vc.sheetnames if _is_valid_vc_listing_sheet(wb_vc[s])] or [pick_template_sheet(wb_vc)]
    deduped_sku_order, deduped_sku_store, sheets_summary = [], {}, []

    for ws_vc in vc_listing_sheets:
        vc_lbl_r, vc_key_r, vc_data_r = _detect_amz_sheet_rows(ws_vc, 3, 4, 7)
        vc_to_sc_col, vc_lbl_counts = {}, {}
        vc_sku_col = vc_model_name_col = vc_asin_col = vc_prod_type_col = vc_item_type_col = vc_title_col = vc_color_col = vc_color_map_col = None
        for c in range(1, ws_vc.max_column + 1):
            lbl = str(ws_vc.cell(vc_lbl_r, c).value or '').strip().lower()
            key = str(ws_vc.cell(vc_key_r, c).value or '').strip() if vc_key_r else ''
            nk = _norm_amazon_key(key)
            if vc_sku_col is None and (nk in ('vendor_sku#1.value', 'contribution_sku#1.value') or lbl in ('vendor sku', 'sku', 'seller sku')): vc_sku_col = c
            if vc_model_name_col is None and (nk == 'model_name#1.value' or lbl == 'model name'): vc_model_name_col = c
            if vc_asin_col is None and (nk in ('merchant_suggested_asin#1.value', 'external_product_id#1.value') or lbl in ('merchant suggested asin', 'external product id')): vc_asin_col = c
            if vc_prod_type_col is None and (nk == 'product_type#1.value' or lbl in ('product type', 'feed product type')): vc_prod_type_col = c
            if vc_item_type_col is None and (nk == 'item_type_name#1.value' or lbl in ('item type name', 'item type keyword')): vc_item_type_col = c
            if vc_title_col is None and (nk == 'item_name#1.value' or lbl in ('item name', 'title', 'product name')): vc_title_col = c
            if vc_color_col is None and (nk == 'color#1.value' or lbl == 'color'): vc_color_col = c
            if vc_color_map_col is None and (nk == 'color#1.standardized_values#1' or lbl == 'color map'): vc_color_map_col = c
            nk_target = VC_TO_SC_KEY_ALIASES.get(nk, nk)
            occ = 1
            if lbl: occ = vc_lbl_counts.get(lbl, 0) + 1; vc_lbl_counts[lbl] = occ
            sc_c = sc_key_to_col.get(nk_target) if nk_target else None
            if not sc_c:
                for grp in VC_TO_SC_KEY_FALLBACK_GROUPS:
                    if nk_target in grp:
                        sc_c = next((sc_key_to_col[alt_k] for alt_k in grp if alt_k in sc_key_to_col), None)
                        if sc_c: break
            if not sc_c:
                lbl_target = VC_TO_SC_LABEL_ALIASES.get(lbl, lbl)
                sc_c = sc_lbl_occ_to_col.get((lbl_target, occ)) or (sc_lbl_occ_to_col.get((lbl_target, 1)) if occ == 1 else None)
            if sc_c: vc_to_sc_col.setdefault(c, []).append(sc_c)

        if vc_sku_col is None: vc_sku_col = 2
        sheet_raw_rows, sheet_unique_skus, sheet_duplicates_merged = 0, set(), 0
        for r_vc in range(vc_data_r, ws_vc.max_row + 1):
            sku_val = ws_vc.cell(r_vc, vc_sku_col).value
            if sku_val in (None, ''): continue
            sku_str = str(sku_val).strip()
            if sku_str.lower() in ('vendor sku', 'sku', 'seller sku', 'example'): continue
            sheet_raw_rows += 1
            sku_norm_key = sku_str.lower()
            non_empty_vc_cells = sum(1 for c_chk in range(1, ws_vc.max_column + 1) if ws_vc.cell(r_vc, c_chk).value not in (None, ''))
            mapped_cells = {}
            for vc_c, sc_cols_list in vc_to_sc_col.items():
                val = ws_vc.cell(r_vc, vc_c).value
                if val not in (None, ''):
                    for sc_c in sc_cols_list: mapped_cells[sc_c] = _limit_desc_200(val) if sc_c == sc_desc_col else val
            if vc_asin_col and sc_prod_id_val_col:
                asin_val = ws_vc.cell(r_vc, vc_asin_col).value
                if asin_val not in (None, ''): mapped_cells[sc_prod_id_val_col] = str(asin_val).strip()
            if sc_color_map_col:
                cur_cm = mapped_cells.get(sc_color_map_col)
                raw_c = ws_vc.cell(r_vc, vc_color_col).value if vc_color_col else None
                if cur_cm not in (None, ''):
                    mapped_cells[sc_color_map_col] = map_to_standard_color_map(cur_cm)
                elif raw_c not in (None, ''):
                    mapped_cells[sc_color_map_col] = map_to_standard_color_map(raw_c)
            raw_pt_val = ws_vc.cell(r_vc, vc_prod_type_col).value if vc_prod_type_col else ''
            raw_itn_val = ws_vc.cell(r_vc, vc_item_type_col).value if vc_item_type_col else ''
            raw_title_val = ws_vc.cell(r_vc, vc_title_col).value if vc_title_col else ''
            model_name_val = ws_vc.cell(r_vc, vc_model_name_col).value if vc_model_name_col else None
            has_explicit_model = model_name_val not in (None, '') and str(model_name_val).strip() != ''
            model_str = str(model_name_val).strip() if has_explicit_model else _derive_parent_model_from_sku(sku_str, ws_vc.title)

            if sku_norm_key not in deduped_sku_store:
                deduped_sku_order.append(sku_norm_key); sheet_unique_skus.add(sku_norm_key)
                deduped_sku_store[sku_norm_key] = {'sku_str': sku_str, 'model_str': model_str, 'has_explicit_model': has_explicit_model, 'mapped_cells': mapped_cells, 'sheet_title': ws_vc.title, 'raw_pt_val': raw_pt_val or '', 'raw_itn_val': raw_itn_val or '', 'raw_title_val': raw_title_val or '', 'fill_score': non_empty_vc_cells}
            else:
                sheet_duplicates_merged += 1
                existing = deduped_sku_store[sku_norm_key]
                existing['mapped_cells'] = _merge_vc_duplicate_cell_maps(existing['mapped_cells'], mapped_cells, existing['fill_score'], non_empty_vc_cells)
                if has_explicit_model and (not existing['has_explicit_model'] or non_empty_vc_cells > existing['fill_score']): existing['model_str'] = model_str; existing['has_explicit_model'] = True
                if raw_pt_val not in (None, '') and (not existing['raw_pt_val'] or non_empty_vc_cells > existing['fill_score']): existing['raw_pt_val'] = raw_pt_val
                if raw_itn_val not in (None, '') and (not existing['raw_itn_val'] or non_empty_vc_cells > existing['fill_score']): existing['raw_itn_val'] = raw_itn_val
                if raw_title_val not in (None, '') and (not existing['raw_title_val'] or non_empty_vc_cells > existing['fill_score']): existing['raw_title_val'] = raw_title_val
                if non_empty_vc_cells > existing['fill_score']: existing['fill_score'] = non_empty_vc_cells; existing['sheet_title'] = ws_vc.title; existing['sku_str'] = sku_str

        if sheet_raw_rows > 0:
            sheets_summary.append({'VC Sheet': ws_vc.title, 'Total Rows Scanned': sheet_raw_rows, 'Unique SKUs Kept': len(sheet_unique_skus), 'Duplicate/Blank Rows Merged': sheet_duplicates_merged, 'SC Product Type(s)': "Auto"})

    vc_rows_data, model_first_child_cells, sheet_pts_map = [], {}, {}
    for sku_norm_key in deduped_sku_order:
        entry = deduped_sku_store[sku_norm_key]
        sku_str, model_str, mapped_cells, sh_title = entry['sku_str'], entry['model_str'], entry['mapped_cells'], entry['sheet_title']
        if sc_desc_col and sc_desc_col in mapped_cells: mapped_cells[sc_desc_col] = _limit_desc_200(mapped_cells[sc_desc_col])
        resolved_pt = resolve_sc_product_type_for_row(ws_sc, sc_prod_type_col, raw_prod_type=entry['raw_pt_val'], sheet_name=sh_title, item_type=entry['raw_itn_val'], model_name=model_str, item_name=entry['raw_title_val'] or sku_str)
        if sc_prod_type_col and resolved_pt:
            mapped_cells[sc_prod_type_col] = resolved_pt
            sheet_pts_map.setdefault(sh_title, set()).add(str(resolved_pt))
        if model_str and (model_str not in model_first_child_cells or len(mapped_cells) > len(model_first_child_cells[model_str])): model_first_child_cells[model_str] = mapped_cells
        vc_rows_data.append((sku_str, model_str, mapped_cells, sh_title))

    for s_item in sheets_summary:
        pts = sheet_pts_map.get(s_item['VC Sheet'])
        if pts: s_item['SC Product Type(s)'] = ", ".join(sorted(pts))
    if not vc_rows_data: return None, [], 0, []

    action_val = "Create or Replace (Full Update)"
    parent_val = pick_dropdown_value(ws_sc, sc_parentage_col, "Parent", "Parent") if sc_parentage_col else "Parent"
    child_val = pick_dropdown_value(ws_sc, sc_parentage_col, "Child", "Child") if sc_parentage_col else "Child"
    var_theme_val, asin_type_val, cond_new_val, fulfillment_default_val, qty_zero_val, shipping_tpl_val = "SIZE/COLOR", "ASIN", "New", "Fulfillment by Merchant (Default)", 0, "Migrated Template"
    parent_position = ctx.get('parent_position', 'before_group')
    seen_models, unique_models_ordered, model_to_sheet = set(), [], {}
    for _, m_str, _, sh_title in vc_rows_data:
        if m_str and m_str not in seen_models: seen_models.add(m_str); unique_models_ordered.append(m_str); model_to_sheet[m_str] = sh_title

    preview, total_written = [], 0
    def write_parent_row(model_sku):
        nonlocal curr_r, total_written
        ref_cells = model_first_child_cells.get(model_sku) or (vc_rows_data[0][2] if vc_rows_data else {})
        for sc_c in parent_inherited_sc_cols:
            if sc_c in ref_cells and ref_cells[sc_c] not in (None, ''):
                val = ref_cells[sc_c]
                opts = get_dropdown_options_for_column(ws_sc, sc_c)
                if opts: val = smart_pick_dropdown_value(opts, desired=val, header_name=sc_col_to_lbl.get(sc_c, ''))
                ws_sc.cell(curr_r, sc_c).value = val
        ws_sc.cell(curr_r, sc_sku_col).value = model_sku
        if sc_prod_type_col and sc_prod_type_col in ref_cells: ws_sc.cell(curr_r, sc_prod_type_col).value = ref_cells[sc_prod_type_col]
        if sc_action_col: ws_sc.cell(curr_r, sc_action_col).value = action_val
        if sc_parentage_col: ws_sc.cell(curr_r, sc_parentage_col).value = parent_val
        if sc_var_theme_col: ws_sc.cell(curr_r, sc_var_theme_col).value = var_theme_val
        parent_title = _build_parent_title_from_child(ref_cells.get(sc_title_col, ''), model_sku) if sc_title_col else ""
        if sc_title_col: ws_sc.cell(curr_r, sc_title_col).value = parent_title
        preview.append({'Row': curr_r, 'Source VC Sheet': model_to_sheet.get(model_sku, ''), 'SKU': model_sku, 'Product Type': ref_cells.get(sc_prod_type_col, '') if sc_prod_type_col else '', 'Listing Action': action_val, 'Parentage Level': parent_val, 'Parent SKU': '', 'Variation Theme': var_theme_val, 'Product Id Type': '', 'Product Id': '', 'Shipping Template': '', 'Model Name': '', 'Item Name': parent_title})
        curr_r += 1; total_written += 1

    def write_child_row(child_sku, model_str, mapped_cells, src_sheet_name=""):
        nonlocal curr_r, total_written
        for sc_c, val in mapped_cells.items():
            # Category-agnostic cleanup:
            # 1) Are batteries required? parent row par inherit hota hai, child par blank rakhein
            if sc_batt_req_col and sc_c == sc_batt_req_col:
                continue
            # 2) Agar VC ka Model Number child SKU se alag hai (mismatch), toh child par blank rakhein
            if sc_model_num_col and sc_c == sc_model_num_col and str(val).strip().lower() != str(child_sku).strip().lower():
                continue
            opts = get_dropdown_options_for_column(ws_sc, sc_c)
            if opts: val = smart_pick_dropdown_value(opts, desired=val, header_name=sc_col_to_lbl.get(sc_c, ''))
            ws_sc.cell(curr_r, sc_c).value = val
        ws_sc.cell(curr_r, sc_sku_col).value = child_sku
        if sc_action_col: ws_sc.cell(curr_r, sc_action_col).value = action_val
        if sc_parentage_col: ws_sc.cell(curr_r, sc_parentage_col).value = child_val
        if sc_parent_sku_col and model_str: ws_sc.cell(curr_r, sc_parent_sku_col).value = model_str
        if sc_var_theme_col: ws_sc.cell(curr_r, sc_var_theme_col).value = var_theme_val
        if sc_model_name_col:
            if model_str: ws_sc.cell(curr_r, sc_model_name_col).value = model_str
            ws_sc.cell(curr_r, sc_model_name_col).fill = HIGHLIGHT_FILL; ws_sc.cell(curr_r, sc_model_name_col).font = HIGHLIGHT_FONT
        if sc_prod_id_type_col: ws_sc.cell(curr_r, sc_prod_id_type_col).value = asin_type_val
        if sc_condition_col: ws_sc.cell(curr_r, sc_condition_col).value = cond_new_val
        if sc_fulfillment_col: ws_sc.cell(curr_r, sc_fulfillment_col).value = fulfillment_default_val
        if sc_quantity_col: ws_sc.cell(curr_r, sc_quantity_col).value = qty_zero_val
        if sc_shipping_tpl_col: ws_sc.cell(curr_r, sc_shipping_tpl_col).value = shipping_tpl_val
        preview.append({'Row': curr_r, 'Source VC Sheet': src_sheet_name, 'SKU': child_sku, 'Product Type': mapped_cells.get(sc_prod_type_col, '') if sc_prod_type_col else '', 'Listing Action': action_val, 'Parentage Level': child_val, 'Parent SKU': model_str, 'Variation Theme': var_theme_val, 'Product Id Type': asin_type_val, 'Product Id': mapped_cells.get(sc_prod_id_val_col, '') if sc_prod_id_val_col else '', 'Shipping Template': shipping_tpl_val, 'Model Name': model_str, 'Item Name': mapped_cells.get(sc_title_col, '') if sc_title_col else ''})
        curr_r += 1; total_written += 1

    if parent_position == 'top':
        for m_sku in unique_models_ordered: write_parent_row(m_sku)
        for c_sku, m_str, m_cells, sh_title in vc_rows_data: write_child_row(c_sku, m_str, m_cells, sh_title)
    elif parent_position == 'bottom':
        for c_sku, m_str, m_cells, sh_title in vc_rows_data: write_child_row(c_sku, m_str, m_cells, sh_title)
        for m_sku in unique_models_ordered: write_parent_row(m_sku)
    else:
        # Har Parent ke turant niche uske saare Child rows ek saath group karke likhein (category-agnostic)
        for m_sku in unique_models_ordered:
            write_parent_row(m_sku)
            for c_sku, m_str, m_cells, sh_title in vc_rows_data:
                if m_str == m_sku:
                    write_child_row(c_sku, m_str, m_cells, sh_title)
        for c_sku, m_str, m_cells, sh_title in vc_rows_data:
            if not m_str:
                write_child_row(c_sku, m_str, m_cells, sh_title)

    output = io.BytesIO()
    wb_sc.save(output); output.seek(0)
    return output.getvalue(), preview, total_written, sheets_summary

PL_COLOR_TOKENS = {'black', 'white', 'blue', 'lightblue', 'darkblue', 'skyblue', 'iceblue', 'navy', 'navyblue', 'green', 'olive', 'pista', 'sea-green', 'purple', 'lavender', 'pink', 'red', 'maroon', 'beige', 'biege', 'brown', 'coffee', 'khaki', 'grey', 'gray', 'charcoal', 'yellow', 'orange', 'peach', 'teal', 'wine', 'cream', 'rust', 'gold', 'silver'}
PL_COLOR_ABBR = {'black': 'Blk', 'white': 'Wht', 'blue': 'Blu', 'lightblue': 'LBlu', 'darkblue': 'DBlu', 'skyblue': 'SBlu', 'iceblue': 'IBlu', 'navy': 'Nvy', 'green': 'Grn', 'olive': 'Olv', 'pista': 'Pst', 'sea-green': 'SGrn', 'purple': 'Prp', 'lavender': 'Lav', 'pink': 'Pnk', 'red': 'Red', 'maroon': 'Mrn', 'beige': 'Beg', 'biege': 'Beg', 'brown': 'Brn', 'coffee': 'Cfe', 'khaki': 'Khk', 'grey': 'Gry', 'gray': 'Gry', 'charcoal': 'Chr', 'yellow': 'Ylw', 'orange': 'Orn', 'peach': 'Pch', 'teal': 'Tel', 'wine': 'Win', 'cream': 'Crm', 'ribbin': 'Rbn', 'teddy': 'Tdy'}

def pl_clean_sku_name(name): return clean_sku_name(name)
def pl_norm_h(s): return _norm_h(s)

def pl_extract_style_code(folder_name):
    clean = pl_clean_sku_name(folder_name)
    parts = clean.split('-')
    for i in range(len(parts) - 1, 0, -1):
        low_p = parts[i].lower()
        if low_p in PL_COLOR_TOKENS or low_p in COLOR_MISSPELLINGS: return '-'.join(parts[:i])
    return '-'.join(parts[:-1]) if (len(parts) >= 2 and not parts[-1].isdigit()) else clean

def pl_generate_safe_ean(clean_style, clean_sz):
    sz_suffix = f"-{clean_sz}"
    candidate = f"{clean_style}{sz_suffix}"
    if len(candidate) <= 18: return candidate
    new_parts = [PL_COLOR_ABBR[p.lower()] if p.lower() in PL_COLOR_ABBR else (str(int(p)) if p.isdigit() else p) for p in clean_style.split('-')]
    for sep in ("-", ""):
        cand = sep.join(new_parts) + sz_suffix
        if len(cand) <= 18: return cand
    return ("".join(new_parts))[:18 - len(sz_suffix)] + sz_suffix

PL_COLOR_FAMILY_MAP = {'maroon': 'Red', 'red': 'Red', 'wine': 'Red', 'darkred': 'Red', 'navy': 'Navy', 'navyblue': 'Navy', 'blue': 'Blue', 'lightblue': 'Blue', 'darkblue': 'Blue', 'iceblue': 'Blue', 'skyblue': 'Blue', 'teal': 'Teal', 'black': 'Black', 'charcoal': 'Grey', 'grey': 'Grey', 'gray': 'Grey', 'lightgrey': 'Grey', 'darkgrey': 'Grey', 'white': 'White', 'offwhite': 'Off White', 'green': 'Green', 'olive': 'Olive', 'pista': 'Sea Green', 'sea green': 'Sea Green', 'brown': 'Brown', 'coffee': 'Brown', 'beige': 'Beige', 'biege': 'Beige', 'khaki': 'Khaki', 'yellow': 'Yellow', 'mustard': 'Yellow', 'orange': 'Orange', 'peach': 'Peach', 'pink': 'Pink', 'purple': 'Purple', 'lavender': 'Purple'}

def pl_detect_color_from_name(text, image_bytes=None): return detect_color(text, image_bytes=image_bytes)
def pl_map_color_to_family(col_name):
    canon = _canonicalize_color(col_name)
    return PL_COLOR_FAMILY_MAP.get(str(canon or '').strip().lower(), canon or "Black")

def pl_get_dimensions_and_weight(category):
    d = get_smart_weight_and_dims(category)
    return {'art_l': d['cm_l'], 'art_w': d['cm_w'], 'art_h': d['cm_h'], 'art_luom': 'CM', 'art_wt': d['item_wt'], 'art_wtuom': 'GRAM', 'pkg_l': d['cm_l'], 'pkg_w': d['cm_w'], 'pkg_h': d['cm_h'], 'pkg_luom': 'CM', 'pkg_wt': d['pkg_wt'], 'pkg_wtuom': 'GRAM'}

def pl_resolve_hsn_code(user_hsn, category, text_hint=""): return resolve_hsn_with_flag(user_hsn, category, text_hint)

def pl_get_size_chart_prompt():
    return (
        'Read this garment size chart image carefully and extract all available measurements in INCHES (convert cm to inches by dividing by 2.54 if in cm). '
        'Include every size shown (XS, S, M, L, XL, XXL/2XL, XXXL/3XL, or numeric waist sizes 28, 30, 32, 34, 36, 38, 40). '
        'Use standard keys: "chest", "bust", "front_length", "shoulder", "sleeve_in", "waist", "hip", "bottom_length", "inseam". '
        'Output ONLY valid JSON: {"bottomwear_type": "<Capris or Pyjamas or Trousers>", "sleeve_length": "<Short sleeve or Full-length sleeve>", "measurements": {"S": {"chest": 40, "bust": 39, "front_length": 28, "shoulder": 17, "waist": 30, "hip": 40, "bottom_length": 39, "inseam": 28}}}'
    )

def pl_fallback_ocr_size_chart(image_bytes):
    return {'bottomwear_type': 'Pyjamas', 'sleeve_length': 'Short sleeve', 'measurements': dict(BASE_ALPHA_GARMENT_CHART)}

def pl_multi_ai_vision_detect(image_bytes, img_name, folder_hint="", all_img_tuples=None):
    return multi_ai_vision_detect(image_bytes, img_name, folder_hint=folder_hint, all_img_tuples=all_img_tuples)

def pl_multi_ai_size_chart_detect(image_bytes, img_name):
    if not image_bytes: return pl_fallback_ocr_size_chart(None), "Smart-Default"
    sc_cache = st.session_state.setdefault('size_chart_cache', {})
    h = hashlib.md5(image_bytes).hexdigest()
    if h in sc_cache: return sc_cache[h], "Cached-AI"
    prompt = pl_get_size_chart_prompt()
    for fn, provider in [(pl_call_gemini_api, "Gemini"), (pl_call_nvidia_api, "NVIDIA"), (pl_call_groq_api, "Groq")]:
        res = fn(prompt, image_bytes, img_name)
        if res and isinstance(res, dict) and res.get('measurements'):
            sc_cache[h] = res; return res, provider
    return pl_fallback_ocr_size_chart(image_bytes), "Smart-Fallback"

def extract_all_size_charts_universal(pl_size_charts):
    size_chart_measurements = {}
    if not pl_size_charts: return size_chart_measurements
    for fld, sc_info in pl_size_charts.items():
        sc_res, _ = pl_multi_ai_size_chart_detect(sc_info['bytes'], sc_info['filename'])
        if sc_res:
            size_chart_measurements[fld] = sc_res
            if 'default' not in size_chart_measurements: size_chart_measurements['default'] = sc_res
    return size_chart_measurements

def pl_read_and_analyze_template(wb):
    info = {'sheets': wb.sheetnames, 'styles_sheet': None, 'category_breadcrumb': '', 'detected_gender': 'Women', 'detected_category': 'Apparel', 'col_to_dropdowns': {}, 'headers': {}, 'mandatory_cols': []}
    if 'Seller Information Sheet' in wb.sheetnames:
        target = wb['Seller Information Sheet'].cell(2, 1).value
        if target:
            target_str = str(target)
            if target_str in wb.sheetnames: info['styles_sheet'] = target_str
            elif target_str.strip() in wb.sheetnames: info['styles_sheet'] = target_str.strip()
            else:
                matched_s = next((s for s in wb.sheetnames if s.strip().lower() == target_str.strip().lower()), None)
                if matched_s: info['styles_sheet'] = matched_s
    if not info['styles_sheet']:
        info['styles_sheet'] = next((s for s in wb.sheetnames if 'styles' in s.lower() and 'instruction' not in s.lower()), wb.sheetnames[0])
    ws_styles = wb[info['styles_sheet']]
    breadcrumb_val = ws_styles.cell(1, 1).value
    if breadcrumb_val:
        info['category_breadcrumb'] = str(breadcrumb_val).strip()
        parts = [p.strip() for p in info['category_breadcrumb'].split('->')]
        if len(parts) > 0: info['detected_gender'] = parts[0]
        if len(parts) > 1: info['detected_category'] = parts[-1]
    header_row = 3
    keywords = ['style', 'sku', 'mrp', 'price', 'size', 'image', 'brand', 'description']
    for r in range(1, min(7, ws_styles.max_row + 1)):
        vals = [str(ws_styles.cell(r, c).value or '').lower() for c in range(1, ws_styles.max_column + 1)]
        if sum(1 for v in vals if any(k in v for k in keywords)) > 3: header_row = r; break
    info['header_row'] = header_row
    info['headers'] = {c: str(ws_styles.cell(header_row, c).value or '').strip() for c in range(1, ws_styles.max_column + 1)}
    info['mandatory_cols'] = [c for c, h in info['headers'].items() if h.startswith('*')]
    info['col_to_dropdowns'] = build_sheet_dropdown_map(ws_styles)
    return info

def pl_pick_dropdown_value_safe(info, col_idx, desired, fallback=None):
    if not col_idx: return desired or fallback
    options = info.get('col_to_dropdowns', {}).get(col_idx)
    if not options: return desired if desired is not None else fallback
    return smart_pick_dropdown_value(options, desired=desired, fallback=fallback)

def pl_upload_to_imgbb_cached(image_bytes, api_key, cache, *args, **kwargs): return upload_to_imgbb_cached(image_bytes, api_key, cache, *args, **kwargs)

def pl_build_dynamic_seo_content(category, gender, brand, fabric, pattern, keywords=""):
    g_title = "Women's" if str(gender).lower().startswith('w') else ("Men's" if str(gender).lower().startswith('m') else "Unisex")
    b_prefix = f"{brand} " if brand else ""
    cat_label = category.title() if category else "Apparel"
    kw_str = keywords if keywords else "relaxed fit and all-day comfort"
    desc = f"{b_prefix}{g_title} {cat_label} in breathable {fabric} fabric with an elegant {pattern.lower()} pattern. Designed for {kw_str} and effortless daily wear."
    highlight = f"Premium breathable {fabric} fabric | Comfortable {g_title.lower()} fit | Elegant {pattern.lower()} design | Durable stitching | Easy machine wash"
    add_info = "Wash Care: Machine wash cold with similar colors. Do not bleach. Warm iron if needed."
    return _limit_desc_200(desc), highlight[:500], add_info[:500]

def pl_run_perfect_ajio_listing(template_file_or_bytes, zip_images_data, detected_size_charts, ctx):
    name = getattr(template_file_or_bytes, 'name', 'template.xlsx')
    wb = load_workbook_clean(template_file_or_bytes, name)
    info = pl_read_and_analyze_template(wb)
    ws = wb[info['styles_sheet']]
    headers, header_row = info['headers'], info['header_row']
    col_to_dropdowns = info['col_to_dropdowns']

    def find_col(candidates):
        for cand in candidates:
            c_norm = pl_norm_h(cand)
            for c, h in headers.items():
                if pl_norm_h(h) == c_norm: return c
        return None

    cat_detected, gender_detected = info['detected_category'], info['detected_gender']
    col_style, col_desc, col_sku, col_brand, col_ean, col_td, col_mrp, col_hsn = find_col(['*Style Code', 'Style Code']), find_col(['*Style Description', 'Style Description']), find_col(['*Item SKU', 'Item SKU', 'SKU']), find_col(['*Brand', 'Brand']), find_col(['*EAN', 'EAN', 'Barcode']), find_col(['*TD', 'TD']), find_col(['*MRP', 'MRP', 'Maximum Retail Price']), find_col(['*HSN', 'HSN', 'HSN Code'])
    col_prod_grp, col_fash_grp, col_season_cd, col_season_yr, col_size, col_std_size = find_col(['*Product Groups', 'Product Groups']), find_col(['*Fashion Groups', 'Fashion Groups']), find_col(['*Season Code', 'Season Code']), find_col(['*Season Year', 'Season Year']), find_col(['*Size', 'Size']), find_col(['*StandardSize', 'StandardSize', 'Standard Size'])
    col_art_h, col_art_l, col_art_w, col_art_luom, col_art_wt, col_art_wtuom = find_col(['*articleDimensionsUnitHeight']), find_col(['*articleDimensionsUnitLength']), find_col(['*articleDimensionsUnitWidth']), find_col(['*articleDimensionsUnitLengthUOM']), find_col(['*articleDimensionsUnitWeight']), find_col(['*articleDimensionsUnitWeightUOM'])
    col_pkg_h, col_pkg_l, col_pkg_w, col_pkg_luom, col_pkg_wt, col_pkg_wtuom = find_col(['*packageDimensionsHeight']), find_col(['*packageDimensionsLength']), find_col(['*packageDimensionsWidth']), find_col(['*packageDimensionsLengthUOM']), find_col(['*packageDimensionsWeight']), find_col(['*packageDimensionsWeightUOM'])
    col_add_info1, col_comp_count, col_country, col_highlight, col_mfg_by, col_mkt_by, col_net_qty, col_pkg_contains = find_col(['Additional Information 1']), find_col(['*Component Count']), find_col(['*Country of Origin']), find_col(['Highlight']), find_col(['Manufactured By']), find_col(['*Marketed By']), find_col(['*Net Quantity']), find_col(['*Package Contains'])
    col_color_fam, col_color_shade, col_fab_detail, col_fab_type, col_pattern, col_pri_color, col_size_format, col_size_group, col_wash_care, col_plus_size, col_prod_name, col_sleeve_len, col_waist_type, col_top_type, col_bottom_type, col_style_type = find_col(['*Color Family']), find_col(['*Color Shade']), find_col(['Fabric Detail']), find_col(['*Fabric Type']), find_col(['*Pattern']), find_col(['*Primary Color']), find_col(['*Size Format']), find_col(['*Size Group']), find_col(['*Wash Care']), find_col(['*Plus Size Store']), find_col(['*Product Name']), find_col(['Sleeve Length']), find_col(['Waist Type', '*Waist Type']), find_col(['*Topwear Type']), find_col(['Bottomwear Type']), find_col(['*Style Type'])
    col_distress, col_length_attr, col_waist_rise, col_wash, col_stretch, col_pocket_desc = find_col(['Distress']), find_col(['Length', 'Bottom Length Type']), find_col(['Waist Rise', '*Waist Rise']), find_col(['Wash', '*Wash']), find_col(['Stretch', '*Stretch']), find_col(['Pocket Description'])
    col_meas_type, col_to_fit_bust, col_bust, col_front_len, col_to_fit_waist, col_waist, col_to_fit_hip, col_hip, col_inseam = find_col(['*Measurement Type']), find_col(['*To Fit Bust']), find_col(['*Bust']), find_col(['*Front Length']), find_col(['*To Fit Waist']), find_col(['*Waist']), find_col(['*To Fit Hip']), find_col(['*Hips', 'Hips', '*Hip']), find_col(['*Inseam', 'Inseam', '*Inseam Length'])
    col_chest, col_shoulder, col_outseam = find_col(['*Chest', 'Chest', '*To Fit Chest']), find_col(['*Shoulder', 'Shoulder', '*Across Shoulder']), find_col(['*Outseam Length', 'Outseam Length'])

    img_cols = []
    for i in range(1, 16):
        cands = [
            "*MODEL" if i == 1 else f"MODEL{i}",
            "MODEL" if i == 1 else f"MODEL{i}",
            f"*MODEL{i}", f"MODEL{i}", f"MODEL {i}", f"*MODEL {i}",
            f"Images.MODEL" if i == 1 else f"Images.MODEL{i}",
            f"Images.MODEL{i}"
        ]
        matched_c = find_col(cands)
        if matched_c and matched_c not in img_cols:
            img_cols.append(matched_c)
    if not img_cols:
        for c, h in headers.items():
            nh = pl_norm_h(h)
            if re.match(r"^(\*?images?\.?)?model\d*$", nh) and "height" not in nh and "worn" not in nh and "chest" not in nh:
                img_cols.append(c)
    col_swatch = find_col(["SWATCH", "*SWATCH", "Images.SWATCH"])

    curr_r = header_row + 1
    while ws.cell(curr_r, col_style or 1).value is not None: curr_r += 1
    total_added, preview, sizes = 0, [], (ctx.get('sizes') or ['S', 'M', 'L', 'XL', '2XL'])
    season_year = str(datetime.now().year)

    def set_val(r, c, val, fill=None, font=None):
        if not c: return
        cell = ws.cell(r, c)
        if val not in (None, ''):
            if c in col_to_dropdowns:
                cell.value = smart_pick_dropdown_value(col_to_dropdowns[c], desired=val, header_name=headers.get(c, ''), cat=sku_cat, gender=gender_detected, ai_data=ai_data)
            else:
                cell.value = val
        if fill: cell.fill = fill
        if font: cell.font = font

    for fld, img_tuples in zip_images_data.items():
        base_sku, style_code = pl_clean_sku_name(fld), pl_extract_style_code(fld)
        ai_data = ctx.get('vision_results', {}).get(base_sku, {})
        sku_cat = ai_data.get('category') or cat_detected
        dims_data = pl_get_dimensions_and_weight(sku_cat)
        det_col = canonicalize_ai_color(extract_explicit_color_from_text(fld) or ai_data.get('color') or pl_detect_color_from_name(fld, image_bytes=img_tuples), folder_name=fld, image_bytes=img_tuples)
        col_fam = pl_map_color_to_family(det_col)
        mat_val = ai_data.get('material') or "Cotton"
        fab_detail = ai_data.get('fabric_detail') or f"100% {mat_val}"
        pattern_val = ai_data.get('pattern') or ("Quilted" if "quilt" in fld.lower() else "Solid")
        ai_season_cd = ai_data.get('season_code') or resolve_season(base_sku, sku_cat, ctx)
        ai_prod_grp = ai_data.get('product_group') or resolve_product_group(base_sku, sku_cat, ctx)
        sc_data = detected_size_charts.get(fld) or detected_size_charts.get('default') or {}
        sleeve_val = sc_data.get('sleeve_length') or ai_data.get('sleeve_length') or "Short sleeve"
        bottom_val = sc_data.get('bottomwear_type') or ("Capris" if "capri" in fld.lower() else "Pyjamas")
        desc_text, high_text, add_text = pl_build_dynamic_seo_content(cat_detected, gender_detected, ctx.get('brand', ''), mat_val, pattern_val, ctx.get('keywords', ''))
        img_urls = get_sku_img_urls(fld, ctx, base_sku)
        hsn_val, hsn_is_auto = pl_resolve_hsn_code(ctx.get('hsn'), sku_cat, fld)

        preview.append({'Style Code': style_code, 'Base SKU': base_sku, 'Category': cat_detected, 'Color': det_col, 'HSN': f"{hsn_val} (Auto-Highlighted)" if hsn_is_auto else hsn_val, 'Season': f"{ai_season_cd} ({season_year})", 'Product Group': ai_prod_grp, 'Weight (g)': f"{dims_data['art_wt']}/{dims_data['pkg_wt']}"})

        for sz in sizes:
            clean_sz = pl_clean_sku_name(sz)
            full_sku, ean_val = f"{base_sku}-{clean_sz}", pl_generate_safe_ean(base_sku, clean_sz)
            meas = resolve_complete_measurements_for_size(clean_sz, cat_detected, sc_data, gender_detected)

            set_val(curr_r, col_style, style_code, fill=HIGHLIGHT_FILL, font=HIGHLIGHT_FONT)
            set_val(curr_r, col_desc, desc_text); set_val(curr_r, col_sku, full_sku)
            set_val(curr_r, col_brand, ctx.get('brand', '')); set_val(curr_r, col_ean, ean_val); set_val(curr_r, col_td, ctx.get('td', 50))
            if col_mrp:
                if ctx.get('mrp'): ws.cell(curr_r, col_mrp).value = int(ctx['mrp']) if str(ctx['mrp']).isdigit() else ctx['mrp']
                else: ws.cell(curr_r, col_mrp).fill = HIGHLIGHT_FILL; ws.cell(curr_r, col_mrp).font = HIGHLIGHT_FONT
            set_val(curr_r, col_hsn, hsn_val, fill=(HIGHLIGHT_FILL if hsn_is_auto else None), font=(HIGHLIGHT_FONT if hsn_is_auto else None))
            set_val(curr_r, col_prod_grp, ai_prod_grp); set_val(curr_r, col_fash_grp, "Fashion")
            set_val(curr_r, col_season_cd, ai_season_cd); set_val(curr_r, col_season_yr, season_year)
            set_val(curr_r, col_size, clean_sz); set_val(curr_r, col_std_size, clean_sz)
            set_val(curr_r, col_art_h, dims_data['art_h']); set_val(curr_r, col_art_l, dims_data['art_l']); set_val(curr_r, col_art_w, dims_data['art_w']); set_val(curr_r, col_art_luom, dims_data['art_luom']); set_val(curr_r, col_art_wt, dims_data['art_wt']); set_val(curr_r, col_art_wtuom, dims_data['art_wtuom'])
            set_val(curr_r, col_pkg_h, dims_data['pkg_h']); set_val(curr_r, col_pkg_l, dims_data['pkg_l']); set_val(curr_r, col_pkg_w, dims_data['pkg_w']); set_val(curr_r, col_pkg_luom, dims_data['pkg_luom']); set_val(curr_r, col_pkg_wt, dims_data['pkg_wt']); set_val(curr_r, col_pkg_wtuom, dims_data['pkg_wtuom'])
            set_val(curr_r, col_add_info1, add_text); set_val(curr_r, col_comp_count, 1); set_val(curr_r, col_country, "India"); set_val(curr_r, col_highlight, high_text)
            set_val(curr_r, col_mfg_by, ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            set_val(curr_r, col_mkt_by, ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            set_val(curr_r, col_net_qty, 1); set_val(curr_r, col_pkg_contains, "1")
            set_val(curr_r, col_color_fam, col_fam); set_val(curr_r, col_color_shade, "Light"); set_val(curr_r, col_fab_detail, fab_detail); set_val(curr_r, col_fab_type, mat_val)
            set_val(curr_r, col_pattern, pattern_val); set_val(curr_r, col_pri_color, det_col); set_val(curr_r, col_size_format, "UNI"); set_val(curr_r, col_size_group, "Regular")
            set_val(curr_r, col_wash_care, "Machine wash"); set_val(curr_r, col_plus_size, "No")
            set_val(curr_r, col_prod_name, CATEGORY_LABELS.get(sku_cat, "Casual Wear"))
            set_val(curr_r, col_style_type, ai_data.get('fit_type') or "Regular")
            set_val(curr_r, col_distress, ai_data.get('distress') or "Clean")
            set_val(curr_r, col_length_attr, meas.get('bottom_length') or ai_data.get('length_type') or "Full length")
            set_val(curr_r, col_waist_rise, ai_data.get('waist_rise') or "Mid Rise")
            set_val(curr_r, col_wash, ai_data.get('wash') or "Solid Clean")
            set_val(curr_r, col_waist_type, ai_data.get('waist_type') or ("Flexi waist" if "jegg" in sku_cat else "Fly with button closure"))
            set_val(curr_r, col_stretch, ai_data.get('stretch') or ("Stretch" if "jegg" in sku_cat else "Moderate Stretchability"))
            set_val(curr_r, col_pocket_desc, resolve_pocket(base_sku, sku_cat, ctx))
            set_val(curr_r, col_sleeve_len, sleeve_val); set_val(curr_r, col_top_type, "Top"); set_val(curr_r, col_bottom_type, bottom_val)
            set_val(curr_r, col_meas_type, "Garment Measurement")
            set_val(curr_r, col_to_fit_bust, meas['to_fit_bust']); set_val(curr_r, col_bust, meas['bust']); set_val(curr_r, col_front_len, meas['front_length'])
            set_val(curr_r, col_to_fit_waist, meas['to_fit_waist']); set_val(curr_r, col_waist, meas['waist']); set_val(curr_r, col_to_fit_hip, meas['to_fit_hip']); set_val(curr_r, col_hip, meas['hip']); set_val(curr_r, col_inseam, meas['inseam'])
            set_val(curr_r, col_chest, meas['chest']); set_val(curr_r, col_shoulder, meas['shoulder'])
            if col_outseam: set_val(curr_r, col_outseam, meas['bottom_length'])
            for idx_img, url in enumerate(img_urls):
                if idx_img < len(img_cols): ws.cell(curr_r, img_cols[idx_img]).value = url
            if col_swatch and img_urls:
                ws.cell(curr_r, col_swatch).value = img_urls[0]
            curr_r += 1; total_added += 1

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return output.getvalue(), preview, total_added, info['styles_sheet']

def _mime_for(name):
    return "application/vnd.ms-excel.sheet.macroEnabled.12" if str(name).lower().endswith('.xlsm') else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

def render_convert_ui():
    st.subheader("🔄 Convert: Amazon Vendor Central ➜ Amazon Seller Central")
    c1, c2 = st.columns(2)
    with c1: vc_file = st.file_uploader("1️⃣ Filled Vendor Central File (.xlsx / .xlsm / .xls):", type=["xlsx", "xlsm", "xls"], key="vc_src")
    with c2: sc_file = st.file_uploader("2️⃣ Blank Seller Central Template (.xlsx / .xlsm / .xls):", type=["xlsx", "xlsm", "xls"], key="sc_dst")
    parent_pos_choice = st.radio("Parent Row Position:", options=["Har Model Group ke Pehle (Recommended)", "Sabse Upar (Top Rows me)", "Sabse Niche (Bottom Rows me)"], index=0, horizontal=True)
    pos_map = {"Har Model Group ke Pehle (Recommended)": "before_group", "Sabse Upar (Top Rows me)": "top", "Sabse Niche (Bottom Rows me)": "bottom"}

    if st.button("🔄 Convert VC ➜ SC & Generate File", type="primary"):
        if not vc_file or not sc_file: st.error("Dono files upload karein!")
        else:
            try:
                ctx = {'quantity': 0, 'selling_price': '', 'mrp': '', 'sc_parent_model': '', 'parent_position': pos_map[parent_pos_choice]}
                with st.spinner("Converting Vendor Central rows to Seller Central `Template` sheet..."):
                    out, preview, count, sheets_summary = convert_vc_to_sc(vc_file, sc_file, ctx)
                if not count or out is None: st.warning("⚠️ VC file me koi data row nahi mili.")
                else:
                    st.success(f"🎉 Converted **{count}** total rows into Seller Central `Template` sheet!")
                    if sheets_summary: st.dataframe(sheets_summary, use_container_width=True)
                    if preview: st.dataframe(preview, use_container_width=True)
                    base, ext = os.path.splitext(sc_file.name)
                    dl_name = f"{base}_from_VC{ext}"
                    st.download_button(f"📥 Download Converted Seller Central File ({dl_name})", data=out, file_name=dl_name, mime=_mime_for(dl_name))
            except Exception as e:
                st.error(f"Error: {e}")
                with st.expander("Technical details"): st.code(traceback.format_exc())

def render_listing_ui():
    is_ajio, is_meesho = (marketplace == "Ajio"), (marketplace == "Meesho")
    if 'pl_vision_results' not in st.session_state: st.session_state['pl_vision_results'] = {}
    st.success(f"✨ **{marketplace} Listing Engine Active** — AI Dynamic Dropdown Matcher | White-Balanced Pixel Guard | Universal Size Chart | Auto-HSN Catch & Highlight")

    pl_folders, pl_zip_images, pl_size_charts = [], {}, {}
    st.subheader("1. Product Images, SKUs & Size Chart (ZIP Upload)")
    col_in1, col_in2 = st.columns(2)
    with col_in1:
        st.write("##### 📁 Product Folders Ka ZIP Upload")
        zip_file = st.file_uploader("Product Folders (.zip):", type=["zip"], key="pl_zip_in")
        if zip_file:
            try:
                folder_to_imgs, found_charts = parse_product_zip(zip_file)
                pl_size_charts.update(found_charts)
                pl_folders = sorted(folder_to_imgs.keys())
                for fld in pl_folders: pl_zip_images[fld] = folder_to_imgs[fld]
                if not pl_folders: st.warning("⚠️ ZIP me koi product folder nahi mila.")
                else:
                    st.success(f"✅ ZIP ke andar Total **{len(pl_folders)}** Product Folders (SKUs) Detect Hue:")
                    st.code(", ".join([clean_sku_name(f) for f in pl_folders]))
                if pl_size_charts:
                    unique_sc_names = sorted(set(v['filename'] for v in pl_size_charts.values()))
                    st.info(f"📐 **Size Chart Detected & Applied to {len(pl_size_charts)} SKUs:** `{', '.join(unique_sc_names)}`")
                elif pl_folders:
                    st.caption("📐 ZIP me alag se size chart image nahi mili — Smart Garment Measurement Intelligence automatically use hogi.")
            except Exception as e: st.error(f"ZIP error: {e}")
    with col_in2:
        st.write("##### 🌐 Live CDN & Cloud Hosting")
        auto_cdn = st.checkbox("Images ko auto CDN links (ImgBB) me convert karein", value=True, key="pl_auto_cdn")
        q_stat = get_imgbb_quota_status()
        if q_stat["total_keys"] == 0:
            st.error("⚠️ **0 ImgBB Keys Detected:** `st.secrets['IMGBB_KEYS']` me keys dalein.")
        elif q_stat["all_exhausted"]:
            st.error(f"⏰ **ImgBB Upload Limit Reached:** Agla upload lagbhag **{q_stat['reset_time_str']}** ({q_stat['remaining_min']} min baad) start ho payega. Ya sidebar me nayi key dalein.")
        elif q_stat["exhausted_keys_count"] > 0:
            st.info(f"⚡ Multi-Key Active: {q_stat['active_keys_count']}/{q_stat['total_keys']} backup keys running.")
        else:
            st.caption(f"⚡ Direct CDN Link Active: Sabhi {q_stat['total_keys']} ImgBB API keys auto-rotation ke liye ready hain.")

    dropbox_url, manual_skus = "", ""
    if not is_ajio:
        with st.expander("📎 Optional: Dropbox Link / Manual SKUs (ZIP na ho to)"):
            dropbox_url = st.text_input("Dropbox Shared Folder Link (Optional):", key="pl_dropbox", placeholder="https://www.dropbox.com/scl/fo/xyz/...")
            manual_skus = st.text_area("Manual SKUs List (Agar ZIP nahi hai):", key="pl_manual_skus", placeholder="SKU-1\nSKU-2", height=90)

    st.divider()
    st.subheader("2. Marketplace Template Upload")
    tpl_file = st.file_uploader(f"{marketplace} Template (.xlsx / .xlsm / .xls):", type=["xlsx", "xlsm", "xls"], key="pl_tpl_in")

    if tpl_file and is_ajio:
        try:
            wb_check = load_workbook_clean(tpl_file, tpl_file.name)
            t_info = pl_read_and_analyze_template(wb_check)
            try: tpl_file.seek(0)
            except Exception: pass
            c_t1, c_t2, c_t3 = st.columns(3)
            with c_t1: st.metric("Target Styles Sheet", t_info['styles_sheet'])
            with c_t2: st.metric("Template Columns", len(t_info['headers']))
            with c_t3: st.metric("Mandatory Columns (*)", len(t_info['mandatory_cols']))
            if t_info['category_breadcrumb']: st.info(f"📌 **Category Breadcrumb:** `{t_info['category_breadcrumb']}`")
        except Exception as e: st.warning(f"Template parsing warning: {e}")

    if tpl_file and is_meesho:
        try:
            wb_mcheck = load_workbook_clean(tpl_file, tpl_file.name)
            m_info = analyze_meesho_template(wb_mcheck)
            try: tpl_file.seek(0)
            except Exception: pass
            if m_info:
                c_m1, c_m2, c_m3 = st.columns(3)
                with c_m1: st.metric("Meesho Template Sheet", m_info['sheet_name'])
                with c_m2: st.metric("Total Columns", len(m_info['headers']))
                with c_m3: st.metric("Compulsory Fields (*)", len(m_info['compulsory_cols']))
                st.info(f"📌 **Detected Template:** `{m_info['banner']}` | **Recommended Wrong/Defective Return Price:** `Meesho Price - Rs.{m_info['rec_return_diff']}`")
        except Exception as e: st.warning(f"Meesho template check warning: {e}")

    st.divider()
    st.subheader("3. Brand, MRP, Legal & Sizes")
    c_b1, c_b2 = st.columns([1, 2])
    with c_b1:
        size_preset = st.radio("Sizes Preset Chunein (Choose Size Format):", ["Alpha Sizes (S, M, L, XL, 2XL)", "Numeric / Waist Sizes (28, 30, 32, 34, 36, 38)"], index=0, key="pl_size_preset")
        preset_val = "S, M, L, XL, 2XL" if size_preset.startswith("Alpha") else "28, 30, 32, 34, 36, 38"
        sizes_input = st.text_input("Sizes (comma-separated): Apne mutabiq add ya kam karein", value=preset_val, key=f"pl_sizes_{size_preset}")
        brand_name = st.text_input("Brand Name:", value="", key="pl_brand", placeholder="e.g. Poshax / PUMA")
        mrp_value = st.text_input("MRP (optional):", value="", key="pl_mrp", placeholder="e.g. 999 (Khali chhodne par Yellow Highlight hoga)")
        hsn_code = st.text_input("HSN Code (optional):", value="", key="pl_hsn", placeholder="e.g. 62034200 (Khali chhodne par Auto-Catch + Yellow Highlight hoga)")
    with c_b2:
        mfg_address = st.text_area("Manufactured By & Marketed By (Complete Address with Pincode):", value="", key="pl_mfg", placeholder="e.g. JB Fashion, PLOT NO 41, DEVAM AMB, RING ROAD -300FTRO PARK, NEAR VEDANT EMBRO PARK, Kosad, Surat - 394107", height=130)
        custom_keywords = st.text_area("SEO & Trending Keywords (Optional):", value="", key="pl_kw", placeholder="e.g. casual streetwear, relaxed fit, durable quality", height=70)

    sc_quantity, sc_selling_price, sc_ship_template = 0, "", ""
    meesho_return_price, meesho_gst, mp_gst = "", 5, 5

    if marketplace == "Amazon - Seller Central":
        with st.expander("🛒 Amazon Seller Central Specific Fields (AI Auto-Groups Similar Images into Color-Coded Parent 1, Parent 2...)", expanded=True):
            c_sc1, c_sc2, c_sc3 = st.columns(3)
            with c_sc1: sc_selling_price = st.text_input("Selling Price INR (optional):", value="", key="pl_sc_price", placeholder="e.g. 899")
            with c_sc2: sc_quantity = st.number_input("Default Stock Quantity:", min_value=0, value=0, key="pl_sc_qty")
            with c_sc3: sc_ship_template = st.text_input("Shipping Template:", value="", key="pl_sc_ship", placeholder="e.g. Migrated Template")
    elif is_meesho:
        with st.expander("🛍️ Meesho Specific Pricing & GST Fields", expanded=True):
            cm1, cm2, cm3, cm4 = st.columns(4)
            with cm1: sc_selling_price = st.text_input("Meesho Price (Selling Price):", value="", key="pl_meesho_price", placeholder="e.g. 499 (Blank = Yellow Highlight)")
            with cm2: meesho_return_price = st.text_input("Wrong/Defective Return Price (Blank = Auto):", value="", key="pl_meesho_ret_price", placeholder="e.g. Auto (Meesho Price - 28/34)")
            with cm3: meesho_gst = st.selectbox("GST %:", [5, 12, 18], index=0, key="pl_meesho_gst")
            with cm4: sc_quantity = st.number_input("Inventory (Stock):", min_value=0, value=0, key="pl_meesho_inv")
    elif marketplace == "Flipkart":
        with st.expander("🟡 Flipkart Specific Pricing & Tax Fields", expanded=True):
            cf1, cf2, cf3 = st.columns(3)
            with cf1: sc_selling_price = st.text_input("Selling Price INR (optional):", value="", key="pl_fk_price", placeholder="e.g. 699")
            with cf2: sc_quantity = st.number_input("Stock / Inventory Count:", min_value=0, value=0, key="pl_fk_inv")
            with cf3: mp_gst = st.selectbox("GST %:", [5, 12, 18], index=0, key="pl_fk_gst")
    elif marketplace == "Myntra":
        with st.expander("🌸 Myntra Specific Pricing Field (Season, Year, Occasion & Fit Auto-Selected by AI)", expanded=True):
            sc_selling_price = st.text_input("Article / Selling Price (optional):", value="", key="pl_my_price", placeholder="e.g. 799")

    st.divider()

    q_btn_check = get_imgbb_quota_status()
    if q_btn_check["all_exhausted"]:
        st.warning(f"⚠️ **ImgBB Limit Alert:** Sabhi keys ki hourly upload limit reach ho chuki hai. Agla upload lagbhag **{q_btn_check['reset_time_str']}** ({q_btn_check['remaining_min']} minutes baad) shuru hoga. Agar abhi bina wait kiye file generate karni hai, toh sidebar me nayi free ImgBB key paste karein.")

    if st.button("🚀 Perfect Listing File Generate Karein", type="primary", key="pl_generate"):
        manual_list = [s.strip() for s in manual_skus.split('\n') if s.strip()] if not is_ajio else []
        if not tpl_file: st.error("Kripya Marketplace Template Excel file upload karein!")
        elif not pl_folders and not manual_list: st.error("Kripya Product ZIP file upload karein!")
        else:
            sizes_list = [s.strip() for s in sizes_input.split(',') if s.strip()]
            try:
                tpl_file.seek(0)
                size_chart_measurements = extract_all_size_charts_universal(pl_size_charts) if pl_size_charts else {}
                if is_ajio:
                    ctx = {'folders': pl_folders, 'sizes': sizes_list, 'brand': brand_name.strip(), 'mrp': mrp_value.strip(), 'mfg': mfg_address.strip(), 'hsn': hsn_code.strip(), 'keywords': custom_keywords.strip(), 'td': int(default_td), 'live_links_cache': {}, 'size_chart_urls': {}, 'size_chart_cdn_url': None, 'zip_images_data': pl_zip_images, 'size_chart_measurements': size_chart_measurements, 'vision_results': st.session_state['pl_vision_results'], 'upload_failures': []}
                    with st.spinner("🤖 AI Vision + White-Balance Pixel Check chal raha hai..."):
                        for fld in pl_folders:
                            base_sku = pl_clean_sku_name(fld)
                            if base_sku not in ctx['vision_results'] and pl_zip_images.get(fld):
                                v_res, provider = pl_multi_ai_vision_detect(pl_zip_images[fld][0][1], pl_zip_images[fld][0][0], folder_hint=fld, all_img_tuples=pl_zip_images[fld])
                                if v_res: v_res['ai_source'] = provider; ctx['vision_results'][base_sku] = v_res
                    if auto_cdn and (pl_zip_images or pl_size_charts):
                        with st.spinner("⚡ Images ko ImgBB CDN par high-speed parallel upload kiya ja raha hai (10-Key Auto-Rotation)..."):
                            batch_upload_listing_images(pl_zip_images, pl_size_charts, ctx, img_cache)
                    out_bytes, preview_data, total_added, target_sheet = pl_run_perfect_ajio_listing(tpl_file, pl_zip_images, size_chart_measurements, ctx)
                    st.success(f"🎉 Listing complete! Total **{total_added}** variants add hue (`{target_sheet}`).")
                    if preview_data: st.dataframe(preview_data, use_container_width=True)
                    base_name, ext = os.path.splitext(tpl_file.name)
                    out_ext = ext if ext.lower() in ['.xlsm', '.xlsx'] else '.xlsx'
                    out_name = f"{base_name}_PERFECT_LISTED{out_ext}"
                    st.download_button("📥 Download Filled Marketplace File", data=out_bytes, file_name=out_name, mime=_mime_for(out_name), type="primary")
                    if ctx.get('upload_failures'):
                        show_upload_issue_popup(ctx['upload_failures'], out_bytes, out_name)
                else:
                    folders = pl_folders if pl_folders else manual_list
                    valid_keys = {clean_sku_name(f) for f in folders}
                    vr = {k: v for k, v in st.session_state.get('vision_results', {}).items() if k in valid_keys}
                    missing = {f: pl_zip_images[f] for f in pl_folders if clean_sku_name(f) not in vr and pl_zip_images.get(f)}
                    if missing:
                        with st.spinner("🤖 AI Vision + White-Balance Pixel Check scan ho raha hai..."):
                            new_res, failed = run_vision_detection(missing)
                            vr.update(new_res)
                    st.session_state['vision_results'] = vr

                    ctx = {'folders': folders, 'sizes': sizes_list, 'brand': brand_name.strip(), 'mrp': mrp_value.strip(), 'mfg': mfg_address.strip(), 'hsn': hsn_code.strip(), 'keywords': custom_keywords.strip(), 'dropbox': dropbox_url.strip(), 'live_links_cache': {}, 'size_chart_urls': {}, 'folder_images_count': {f: (len(pl_zip_images[f]) if f in pl_zip_images else 4) for f in folders}, 'size_chart_cdn_url': None, 'zip_images_data': pl_zip_images, 'size_chart_measurements': size_chart_measurements, 'quantity': int(sc_quantity), 'selling_price': str(sc_selling_price).strip(), 'sc_ship_template': str(sc_ship_template).strip(), 'meesho_return_price': str(meesho_return_price).strip(), 'meesho_gst': int(meesho_gst), 'mp_gst': int(mp_gst), 'td': int(default_td), 'default_category': None, 'vision_results': vr, 'upload_failures': []}

                    if auto_cdn and (pl_zip_images or pl_size_charts):
                        with st.spinner("⚡ ZIP folders ki images ko ImgBB API ke thru high-speed parallel upload kiya ja raha hai (10-Key Auto-Rotation)..."):
                            batch_upload_listing_images(pl_zip_images, pl_size_charts, ctx, img_cache)

                    out, preview, added = None, [], 0
                    if marketplace == "Amazon - Vendor Central":
                        out, preview, added = run_vendor_central(tpl_file, ctx)
                        st.success(f"🎉 Amazon Vendor Central template filled! Total {added} variants.")
                    elif marketplace == "Amazon - Seller Central":
                        out, preview, added = run_seller_central(tpl_file, ctx)
                        st.success(f"🎉 Amazon Seller Central template (`Template` sheet) filled! Total {added} rows.")
                    elif marketplace == "Meesho":
                        out, preview, added, m_sheet = run_meesho(tpl_file, ctx, pl_size_charts)
                        st.success(f"🎉 Meesho template (`{m_sheet}`) filled! Total **{added}** variants add hue.")
                    elif marketplace == "Myntra":
                        out, preview, added, m_sheet = run_myntra(tpl_file, ctx)
                        st.success(f"🎉 Myntra template (`{m_sheet}`) filled! Total **{added}** variants add hue.")
                    else:
                        out, preview, added = run_generic_marketplace(tpl_file, ctx, marketplace)
                        st.success(f"🎉 {marketplace} template filled! Total {added} variants.")

                    if out:
                        if preview: st.dataframe(preview, use_container_width=True)
                        base_name, ext = os.path.splitext(tpl_file.name)
                        if isinstance(out, (bytes, bytearray)) and out[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
                            out_ext = '.xls'
                        else:
                            out_ext = ext if ext.lower() in ['.xlsm', '.xlsx'] else '.xlsx'
                        dl_name = f"{base_name}_FILLED{out_ext}"
                        st.download_button("📥 Download Filled File", data=out, file_name=dl_name, mime=_mime_for(dl_name), type="primary")
                        if ctx.get('upload_failures'):
                            show_upload_issue_popup(ctx['upload_failures'], out, dl_name)
            except ValueError as ve: st.error(str(ve))
            except Exception as e:
                st.error(f"Error: {e}")
                with st.expander("Technical details"): st.code(traceback.format_exc())

if CONVERT_MODE:
    render_convert_ui()
else:
    render_listing_ui()
