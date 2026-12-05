import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill, Font
import io, os, re, json, time, zipfile, base64, hashlib, difflib, traceback, requests, colorsys, threading, concurrent.futures, xlrd
import pandas as pd
from datetime import datetime, timedelta
from PIL import Image

import importlib, importlib.util


def get_api_errors():
    try:
        return st.session_state.setdefault("api_errors", {})
    except Exception:
        return {}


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


def get_runtime_keys():
    all_imgbb = _get_all_imgbb_keys()
    return {
        "IMGBB_API_KEY": _get_secret("IMGBB_API_KEY", all_imgbb[0] if all_imgbb else ""),
        "GEMINI_API_KEY": _get_secret("GEMINI_API_KEY", getattr(_API_KEYS_MOD, "GEMINI_API_KEY", "") if _API_KEYS_MOD else ""),
        "GEMINI_VISION_MODEL": _get_secret("GEMINI_VISION_MODEL", getattr(_API_KEYS_MOD, "GEMINI_VISION_MODEL", "gemini-3.8-flash") if _API_KEYS_MOD else "gemini-3.8-flash"),
        "NVIDIA_API_KEY": _get_secret("NVIDIA_API_KEY", getattr(_API_KEYS_MOD, "NVIDIA_API_KEY", "") if _API_KEYS_MOD else ""),
        "NVIDIA_MODEL": _get_secret("NVIDIA_MODEL", getattr(_API_KEYS_MOD, "NVIDIA_MODEL", "nvidia/nemotron-3-nano-omni-30b-a3b-reasoning") if _API_KEYS_MOD else "nvidia/nemotron-3-nano-omni-30b-a3b-reasoning"),
        "GROQ_API_KEY": _get_secret("GROQ_API_KEY", getattr(_API_KEYS_MOD, "GROQ_API_KEY", "") if _API_KEYS_MOD else ""),
        "GROQ_VISION_MODEL": _get_secret("GROQ_VISION_MODEL", getattr(_API_KEYS_MOD, "GROQ_VISION_MODEL", "llama-3.2-11b-vision-preview") if _API_KEYS_MOD else "llama-3.2-11b-vision-preview"),
    }

def get_img_cache():
    for _k in ('img_cache', 'category_overrides', 'gender_overrides', 'vision_results', 'size_chart_cache'):
        if _k not in st.session_state:
            st.session_state[_k] = {}
    return st.session_state['img_cache']

def sync_thread_errors():
    errs = get_api_errors()
    if _THREAD_SAFE_ERRORS:
        errs["ImgBB_Last"] = " | ".join(_THREAD_SAFE_ERRORS[-3:])
    return errs

def clear_imgbb_exhaustion():
    _EXHAUSTED_IMGBB_KEYS.clear()
    _KEY_EXHAUSTION_DATA.clear()
    _THREAD_SAFE_ERRORS.clear()

def mark_imgbb_key_active(key_str):
    if key_str:
        _EXHAUSTED_IMGBB_KEYS.discard(key_str.strip())


HIGHLIGHT_FILL = PatternFill(start_color="FFF200", end_color="FFF200", fill_type="solid")
HIGHLIGHT_FONT = Font(bold=True)
SET_FILLS = [PatternFill(start_color=h, end_color=h, fill_type="solid") for h in ["FFF200", "B3E5FC", "C8E6C9", "FFE0B2", "E1BEE7", "F8BBD0", "B2DFDB", "FFCCBC", "DCEDC8", "D1C4E9"]]
DESC_MAX_LEN = 200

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

def _norm_amazon_key(k):
    if not k: return ""
    s = re.sub(r'\[(marketplace_id|language_tag|content_language|content_type)=[^\]]*\]', '', str(k).strip().lower()).replace('[audience=all]', '')
    return s[5:] if s.startswith('rtip_') else s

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
    get_api_errors()[provider] = str(message)[:1200]


def _response_error(res):
    try:
        body = res.json()
        detail = body.get("error", body) if isinstance(body, dict) else body
        return f"HTTP {res.status_code}: {json.dumps(detail, ensure_ascii=False)[:1000]}"
    except Exception:
        return f"HTTP {res.status_code}: {res.text[:1000]}"


def pl_call_gemini_api(prompt, image_bytes, img_name):
    cfg = get_runtime_keys()
    gem_key, gem_model = cfg["GEMINI_API_KEY"], cfg["GEMINI_VISION_MODEL"]
    if not gem_key or not image_bytes: return None
    b64 = base64.b64encode(image_bytes).decode("utf-8")
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{gem_model}:generateContent"
    payload = {
        "contents": [{"parts": [
            {"text": prompt},
            {"inline_data": {"mime_type": guess_mime(img_name), "data": b64}},
        ]}],
        "generationConfig": {"temperature": 0.0, "maxOutputTokens": 1500, "responseMimeType": "application/json"},
    }
    try:
        res = requests.post(url, params={"key": gem_key}, json=payload, timeout=(8, 25))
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
    cfg = get_runtime_keys()
    nv_key, nv_model = cfg["NVIDIA_API_KEY"], cfg["NVIDIA_MODEL"]
    if not nv_key or not image_bytes or not nv_model: return None
    data_url = f"data:{guess_mime(img_name)};base64,{base64.b64encode(image_bytes).decode('utf-8')}"
    payload = {"model": nv_model, "messages": [{"role": "user", "content": [
        {"type": "text", "text": prompt}, {"type": "image_url", "image_url": {"url": data_url}}
    ]}], "temperature": 0.1, "max_tokens": 1500, "stream": False, "chat_template_kwargs": {"enable_thinking": False}}
    try:
        res = requests.post("https://integrate.api.nvidia.com/v1/chat/completions", headers={"Authorization": f"Bearer {nv_key}", "Content-Type": "application/json"}, json=payload, timeout=(8, 25))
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
    cfg = get_runtime_keys()
    gq_key, gq_model = cfg["GROQ_API_KEY"], cfg["GROQ_VISION_MODEL"]
    if not gq_key or not image_bytes: return None
    data_url = f"data:{guess_mime(img_name)};base64,{base64.b64encode(image_bytes).decode('utf-8')}"
    payload = {"model": gq_model, "messages": [{"role": "user", "content": [
        {"type": "text", "text": prompt}, {"type": "image_url", "image_url": {"url": data_url}}
    ]}], "temperature": 0.1, "max_completion_tokens": 1500, "response_format": {"type": "json_object"}}
    try:
        res = requests.post("https://api.groq.com/openai/v1/chat/completions", headers={"Authorization": f"Bearer {gq_key}", "Content-Type": "application/json"}, json=payload, timeout=(8, 25))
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


def multi_ai_vision_detect(image_bytes, img_name, folder_hint="", all_img_tuples=None, disabled_providers=None):
    prompt = get_vision_prompt(folder_hint)
    px_src = all_img_tuples if all_img_tuples else image_bytes
    errs = get_api_errors()
    for fn, p in [(pl_call_gemini_api, "Gemini"), (pl_call_nvidia_api, "NVIDIA"), (pl_call_groq_api, "Groq")]:
        if disabled_providers is not None and p in disabled_providers:
            continue
        res = fn(prompt, image_bytes, img_name)
        if res and isinstance(res, dict) and (res.get('category') or res.get('color')):
            res['color'] = canonicalize_ai_color(res.get('color'), folder_name=folder_hint, image_bytes=px_src)
            return res, p
        if disabled_providers is not None and p in errs:
            err_msg = errs[p]
            if any(code in err_msg for code in ("HTTP 400", "HTTP 401", "HTTP 403", "HTTP 404", "HTTP 429")):
                disabled_providers.add(p)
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
    disabled_providers = set()
    progress, status = st.progress(0.0), st.empty()
    for i, fld in enumerate(folders):
        cs = clean_sku_name(fld)
        img_tuples = zip_images_data[fld]
        img_name, img_bytes = img_tuples[0]
        status.info(f"🤖 AI analyzing garment image & attributes: **{cs}** ({i+1}/{len(folders)})...")
        data, provider = multi_ai_vision_detect(img_bytes, img_name, folder_hint=fld, all_img_tuples=img_tuples, disabled_providers=disabled_providers)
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
    img_cache = get_img_cache()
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

def _extract_meesho_group_prefix(folder_name):
    base = pl_extract_style_code(clean_sku_name(folder_name))
    base_no_num = re.sub(r'-\d+$', '', base)
    return base_no_num.lower() if base_no_num else base.lower()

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

def _mime_for(name):
    return "application/vnd.ms-excel.sheet.macroEnabled.12" if str(name).lower().endswith('.xlsm') else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
