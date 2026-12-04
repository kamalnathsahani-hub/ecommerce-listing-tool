import streamlit as st
import openpyxl
import io, os, re, json, time, zipfile, base64, hashlib, difflib, traceback, requests, threading, concurrent.futures
from datetime import datetime, timedelta
from PIL import Image

st.set_page_config(page_title="AI Universal Listing Trial", layout="wide")
st.title("🤖 AI Universal Marketplace Listing Generator (Trial)")
st.caption("Koi bhi Marketplace Template upload karein — AI khud headers & dropdowns read karke product images ke hisab se file fill karega.")

# ==========================================
# 1. API KEYS & 10-KEY IMGBB AUTO-ROTATION
# ==========================================
_EXHAUSTED_IMGBB_KEYS = set()
_KEY_EXHAUSTION_DATA = {}
_GLOBAL_IMG_CACHE = {}
_IMG_UPLOAD_LOCK = threading.Lock()

def _get_all_imgbb_keys():
    keys = []
    for ui_k in ("sb_imgbb_key",):
        v = st.session_state.get(ui_k)
        if v and str(v).strip() not in keys:
            keys.append(str(v).strip())
    try:
        for list_k in ("IMGBB_KEYS", "IMGBB_KEYS_LIST"):
            if list_k in st.secrets:
                raw = st.secrets[list_k]
                if isinstance(raw, str):
                    raw = [x.strip() for x in raw.replace("\n", ",").split(",") if x.strip()]
                for k in raw:
                    if str(k).strip() and str(k).strip() not in keys:
                        keys.append(str(k).strip())
        for i in range(1, 15):
            for pfx in ("IMGBB_API_KEY_", "IMGBB_KEY_"):
                if f"{pfx}{i}" in st.secrets:
                    val = str(st.secrets[f"{pfx}{i}"]).strip()
                    if val and val not in keys:
                        keys.append(val)
        if "IMGBB_API_KEY" in st.secrets and str(st.secrets["IMGBB_API_KEY"]).strip() not in keys:
            keys.append(str(st.secrets["IMGBB_API_KEY"]).strip())
    except Exception:
        pass
    return keys

def _get_gemini_key():
    try:
        return str(st.session_state.get("sb_gemini_key") or st.secrets.get("GEMINI_API_KEY", "")).strip()
    except Exception:
        return str(st.session_state.get("sb_gemini_key", "")).strip()

with st.sidebar:
    st.header("🔑 API Status & Override")
    all_k = _get_all_imgbb_keys()
    active_k = [k for k in all_k if k not in _EXHAUSTED_IMGBB_KEYS]
    st.info(f"**ImgBB Keys:** {len(active_k)}/{len(all_k)} Active")
    st.text_input("Extra ImgBB Key (Optional):", key="sb_imgbb_key", type="password")
    st.text_input("Gemini API Key Override (Optional):", key="sb_gemini_key", type="password")
    if st.button("🔄 Reset Quota Cache"):
        _EXHAUSTED_IMGBB_KEYS.clear()
        _KEY_EXHAUSTION_DATA.clear()
        st.rerun()

def upload_to_imgbb(image_bytes):
    if not image_bytes:
        return None, "Empty image"
    h = hashlib.md5(image_bytes).hexdigest()
    with _IMG_UPLOAD_LOCK:
        if h in _GLOBAL_IMG_CACHE:
            return _GLOBAL_IMG_CACHE[h], None

    now = datetime.now()
    with _IMG_UPLOAD_LOCK:
        for ek in list(_EXHAUSTED_IMGBB_KEYS):
            if now >= _KEY_EXHAUSTION_DATA.get(ek, {}).get("reset_at", now):
                _EXHAUSTED_IMGBB_KEYS.discard(ek)
        keys_to_try = [k for k in _get_all_imgbb_keys() if k not in _EXHAUSTED_IMGBB_KEYS]

    if not keys_to_try:
        return None, "Sabhi ImgBB API keys ki hourly limit khatam ho chuki hai."

    try:
        img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
        img.thumbnail((1600, 1600))
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=85)
        b64_str = base64.b64encode(buf.getvalue()).decode("utf-8")
    except Exception:
        b64_str = base64.b64encode(image_bytes).decode("utf-8")

    logs = []
    for idx, key_use in enumerate(keys_to_try, 1):
        try:
            res = requests.post("https://api.imgbb.com/1/upload", data={"key": key_use, "image": b64_str}, timeout=(8, 25))
            if res.status_code == 200:
                data = res.json().get("data") or {}
                url = (data.get("image") or {}).get("url") or data.get("url") or data.get("display_url")
                if url:
                    with _IMG_UPLOAD_LOCK:
                        _GLOBAL_IMG_CACHE[h] = url
                    return url, None
            err = f"HTTP {res.status_code}: {res.text[:100]}"
            with _IMG_UPLOAD_LOCK:
                _EXHAUSTED_IMGBB_KEYS.add(key_use)
                _KEY_EXHAUSTION_DATA[key_use] = {"reset_at": datetime.now() + timedelta(minutes=60)}
            logs.append(f"Key #{idx} (...{key_use[-4:]}): {err}")
        except Exception as e:
            logs.append(f"Key #{idx}: {str(e)[:60]}")
    return None, " | ".join(logs[-3:])

# ==========================================
# 2. UNIVERSAL TEMPLATE & DROPDOWN PARSER
# ==========================================
def extract_template_schema(wb):
    """Kisi bhi marketplace Excel sheet se asli data sheet, headers aur dropdowns detect karta hai."""
    skip_words = (
        'instruction', 'guideline', 'help', 'index', 'dropdown', 'valid value',
        'masterdata', 'definition', 'example', 'overview', 'summary', 'seller information', 'change log'
    )

    # 1. Agar 'Seller Information Sheet' (Ajio) hai to usme likhi target sheet uthayein
    target_ws = None
    if 'Seller Information Sheet' in wb.sheetnames:
        t_val = str(wb['Seller Information Sheet'].cell(2, 1).value or '').strip()
        if t_val in wb.sheetnames:
            target_ws = wb[t_val]

    # 2. Best sheet score karein (jisme sabse zyada columns aur SKU/Brand/MRP headers hon)
    if target_ws is None:
        best_sheet, best_score = None, -1
        for sname in wb.sheetnames:
            s_low = sname.strip().lower()
            if any(w in s_low for w in skip_words):
                continue
            ws_try = wb[sname]
            if ws_try.max_column < 6:
                continue
            score = ws_try.max_column
            if s_low == 'template' or 'styles' in s_low:
                score += 500
            for r in range(1, min(10, ws_try.max_row + 1)):
                row_vals = [str(ws_try.cell(r, c).value or '').strip().lower() for c in range(1, min(40, ws_try.max_column + 1))]
                hits = sum(1 for v in row_vals if any(k in v for k in ['sku', 'style', 'brand', 'title', 'mrp', 'price', 'size', 'hsn']))
                if hits >= 3:
                    score += hits * 50
            if score > best_score:
                best_score, best_sheet = score, ws_try
        target_ws = best_sheet or wb.worksheets[0]

    # Header row dhundhein
    header_row = 1
    best_hits = 0
    for r in range(1, min(12, target_ws.max_row + 1)):
        vals = [str(target_ws.cell(r, c).value or '').strip().lower() for c in range(1, min(80, target_ws.max_column + 1))]
        hits = sum(1 for v in vals if any(w in v for w in ['sku', 'style', 'brand', 'title', 'mrp', 'price', 'color', 'size', 'image', 'hsn']))
        if hits > best_hits:
            best_hits = hits
            header_row = r

    # Excel Defined Names & Data Validations se Dropdowns nikalna
    defined_ranges = {}
    if hasattr(wb, 'defined_names'):
        for name, dn in wb.defined_names.items():
            ref = getattr(dn, 'attr_text', '') or getattr(dn, 'value', '') or ''
            defined_ranges[name.lower()] = ref.split(',')[0].strip().lstrip('=')

    def _resolve_dv(formula):
        f = str(formula or '').strip().lstrip('=')
        if not f: return []
        if f.startswith('"') and f.endswith('"'):
            return [x.strip() for x in f[1:-1].split(',') if x.strip()]
        if f.lower() in defined_ranges:
            f = defined_ranges[f.lower()]
        ws_ref = target_ws
        if '!' in f:
            sp, rp = f.rsplit('!', 1)
            sp = sp.strip("'")
            if sp in wb.sheetnames:
                ws_ref = wb[sp]
                f = rp
        rng = f.replace('$', '')
        if ':' in rng:
            try:
                vals = []
                for row in ws_ref[rng]:
                    if not isinstance(row, tuple): row = (row,)
                    for cell in row:
                        if cell.value not in (None, ''):
                            vals.append(str(cell.value).strip())
                return list(dict.fromkeys(vals))
            except Exception:
                pass
        return []

    col_dropdowns = {}
    try:
        for dv in target_ws.data_validations.dataValidation:
            if dv.formula1:
                opts = _resolve_dv(dv.formula1)
                if opts:
                    for rng in dv.sqref.ranges:
                        for c in range(rng.min_col, rng.max_col + 1):
                            col_dropdowns.setdefault(c, []).extend(opts)
    except Exception:
        pass

    for sname in wb.sheetnames:
        if 'validation' in sname.lower() or 'dropdown' in sname.lower():
            vws = wb[sname]
            for vc in range(1, vws.max_column + 1):
                vh = str(vws.cell(1, vc).value or vws.cell(3, vc).value or '').strip().lower()
                if vh:
                    opts = [str(vws.cell(vr, vc).value).strip() for vr in range(2, min(vws.max_row + 1, 300)) if vws.cell(vr, vc).value not in (None, '')]
                    for c in range(1, target_ws.max_column + 1):
                        th = str(target_ws.cell(header_row, c).value or '').splitlines()[0].strip().lower()
                        if th and (th == vh or th.lstrip('*') == vh.lstrip('*')):
                            col_dropdowns.setdefault(c, []).extend(opts)

    headers = {}
    for c in range(1, target_ws.max_column + 1):
        raw_h = str(target_ws.cell(header_row, c).value or '').strip()
        if raw_h:
            clean_h = raw_h.splitlines()[0].strip()
            headers[c] = clean_h
            if c in col_dropdowns:
                col_dropdowns[c] = list(dict.fromkeys(col_dropdowns[c]))

    start_row = header_row + 1
    while start_row <= target_ws.max_row:
        row_txt = " ".join(str(target_ws.cell(start_row, c).value or '').lower() for c in range(1, min(15, target_ws.max_column + 1)))
        if any(k in row_txt for k in ['mandatory', 'optional', 'free text', 'dropdown', 'example', 'fields + description']):
            start_row += 1
        elif any(target_ws.cell(start_row, c).value not in (None, '') for c in range(1, 5)):
            start_row += 1
        else:
            break

    return target_ws, header_row, start_row, headers, col_dropdowns

def enforce_strict_dropdown(val, options):
    if not options:
        return val
    str_opts = [str(o).strip() for o in options if str(o).strip()]
    if not str_opts:
        return val
    v_str = str(val or '').strip()
    if not v_str:
        return str_opts[0]
    for o in str_opts:
        if o.lower() == v_str.lower():
            return o
    for o in str_opts:
        if o.lower().startswith(f"{v_str.lower()} (") or re.sub(r'\s*\([^)]*\)', '', o).strip().lower() == v_str.lower():
            return o
    close = difflib.get_close_matches(v_str, str_opts, n=1, cutoff=0.55)
    return close[0] if close else str_opts[0]

# ==========================================
# 3. AI VISION + TEMPLATE AUTO-FILL ENGINE
# ==========================================
def ask_gemini_to_fill_template(image_bytes, folder_name, headers, col_dropdowns, user_ctx):
    api_key = _get_gemini_key()
    if not api_key:
        raise ValueError("Gemini API Key missing hai! Secrets ya Sidebar me GEMINI_API_KEY dalein.")

    schema_lines = []
    for c, h_name in headers.items():
        if any(w in h_name.lower() for w in ['image', 'model1', 'model2', 'model3', 'swatch', 'media_location']):
            continue
        opts = col_dropdowns.get(c, [])
        if opts:
            sample_opts = opts[:60]
            schema_lines.append(f'- "{h_name}": STRICTLY CHOOSE ONE FROM {json.dumps(sample_opts, ensure_ascii=False)}')
        else:
            schema_lines.append(f'- "{h_name}": Free text / number')

    prompt = f"""
You are an expert Indian e-commerce cataloger. Analyze this product image and folder name "{folder_name}".
User Global Details:
- Brand: "{user_ctx['brand']}"
- MRP: "{user_ctx['mrp']}"
- Selling Price: "{user_ctx['price']}"
- HSN Code: "{user_ctx['hsn']}"
- Manufacturer/Packer: "{user_ctx['mfg']}"
- Keywords: "{user_ctx['keywords']}"
- Sample Size for reference: "{user_ctx['sizes'][0]}"

Fill ALL the template columns listed below based on the garment visible in the image (color, fabric, sleeve, pattern, neck, fit, gender, category, measurements in inches, weight in grams, etc.).
RULES:
1. If a column says "STRICTLY CHOOSE ONE FROM [...]", your value MUST be an exact string from that list.
2. For SKU / Style Code / Model Number, use clean folder name "{folder_name}".
3. Return ONLY a valid JSON object mapping exact column header names to their values.

Template Columns:
{chr(10).join(schema_lines)}
"""
    b64 = base64.b64encode(image_bytes).decode("utf-8")
    payload = {
        "contents": [{"parts": [{"text": prompt}, {"inline_data": {"mime_type": "image/jpeg", "data": b64}}]}],
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"}
    }

    last_err = ""
    for model_name in ("gemini-3.8-flash", "gemini-3.8-flash"):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
        res = requests.post(url, params={"key": api_key}, json=payload, timeout=(15, 60))
        if res.ok:
            text = res.json()["candidates"][0]["content"]["parts"][0]["text"]
            return json.loads(re.search(r'\{[\s\S]*\}', text).group(0))
        last_err = f"Gemini API Error ({res.status_code} on {model_name}): {res.text[:300]}"

    raise RuntimeError(last_err)

@st.dialog("⚠️ Kuch Images Upload Nahi Ho Saki (ImgBB Issue)", width="large")
def show_upload_issue_popup(failures, file_bytes, file_name):
    st.error(f"Sabhi **{len(_get_all_imgbb_keys())}** ImgBB keys check karne ke baad bhi **{len(failures)}** image(s) upload nahi ho sakin.")
    st.dataframe(failures, use_container_width=True)
    st.info("Aap chahein to ye file abhi download kar sakte hain (baaki saara AI data fill ho chuka hai).")
    st.download_button("📥 Fir Bhi File Download Karein", data=file_bytes, file_name=file_name, type="primary")

# ==========================================
# 4. STREAMLIT UI & EXECUTION
# ==========================================
c1, c2 = st.columns(2)
with c1:
    zip_file = st.file_uploader("1️⃣ Product Images ZIP Upload Karein (Folder-wise):", type=["zip"])
with c2:
    tpl_file = st.file_uploader("2️⃣ Koi Bhi Marketplace Template (.xlsx / .xlsm):", type=["xlsx", "xlsm"])

c3, c4, c5 = st.columns(3)
with c3:
    brand = st.text_input("Brand Name:", placeholder="e.g. Lymio / Almeda")
    sizes_str = st.text_input("Sizes (comma-separated):", value="S, M, L, XL, 2XL")
with c4:
    mrp = st.text_input("MRP (Optional):", placeholder="e.g. 999")
    price = st.text_input("Selling Price (Optional):", placeholder="e.g. 499")
with c5:
    hsn = st.text_input("HSN Code (Optional - Blank par AI auto-detect karega):", placeholder="e.g. 62034200")
    keywords = st.text_input("SEO Keywords (Optional):", placeholder="e.g. casual wear, cotton")

mfg = st.text_area("Manufacturer & Packer Address with Pincode:", height=70)

if st.button("🚀 AI Se Template Read Karwayein & File Fill Karein", type="primary"):
    if not zip_file or not tpl_file:
        st.error("Kripya ZIP aur Marketplace Template dono upload karein!")
    else:
        try:
            folders = {}
            with zipfile.ZipFile(zip_file, 'r') as z:
                for info in z.infolist():
                    if info.is_dir(): continue
                    parts = [p for p in info.filename.replace('\\', '/').split('/') if p and not p.startswith('.') and p != '__MACOSX']
                    if len(parts) >= 2 and parts[-1].lower().endswith(('.jpg', '.jpeg', '.png', '.webp')):
                        fld = parts[-2]
                        folders.setdefault(fld, []).append((parts[-1], z.read(info)))
            for fld in folders:
                folders[fld].sort(key=lambda x: x[0])

            wb = openpyxl.load_workbook(io.BytesIO(tpl_file.getvalue()), keep_vba=tpl_file.name.lower().endswith('.xlsm'))
            ws, header_row, start_row, headers, col_dropdowns = extract_template_schema(wb)
            st.info(f"📑 Detected Sheet: **`{ws.title}`** | Columns: **{len(headers)}** | Dropdown Columns Found: **{len(col_dropdowns)}**")

            sizes = [s.strip() for s in sizes_str.split(',') if s.strip()]
            user_ctx = {'brand': brand, 'mrp': mrp, 'price': price, 'hsn': hsn, 'mfg': mfg, 'keywords': keywords, 'sizes': sizes}
            upload_failures = []
            curr_r = start_row
            progress = st.progress(0.0)
            total_steps = len(folders)

            img_cols = [c for c, h in headers.items() if any(k in h.lower() for k in ['image', 'model1', 'model2', 'model3', 'model4', 'model5', 'media_location']) and 'swatch' not in h.lower()]

            for idx_f, (fld, img_list) in enumerate(folders.items(), 1):
                clean_fld = re.sub(r'[\s_]+', '-', fld.strip())
                st.write(f"⏳ Processing **{clean_fld}** ({idx_f}/{total_steps}): Uploading images & running AI Vision...")

                urls = []
                with concurrent.futures.ThreadPoolExecutor(max_workers=5) as ex:
                    futs = {ex.submit(upload_to_imgbb, b): fname for fname, b in img_list}
                    for fut in concurrent.futures.as_completed(futs):
                        u, err = fut.result()
                        if u:
                            urls.append(u)
                        else:
                            upload_failures.append({"Folder": fld, "Image": futs[fut], "Reason": err})

                ai_row_data = ask_gemini_to_fill_template(img_list[0][1], clean_fld, headers, col_dropdowns, user_ctx)

                for sz in sizes:
                    full_sku = f"{clean_fld}-{sz}"
                    for c, h_name in headers.items():
                        h_low = h_name.lower()
                        val = ai_row_data.get(h_name, "")

                        if any(k in h_low for k in ['sku', 'item sku', 'seller sku', 'vendor sku']) and 'parent' not in h_low:
                            val = full_sku
                        elif h_low.lstrip('*') in ('size', 'brand size', 'standard size', 'standardsize', 'variation', 'size value', 'apparel size value', 'bottoms size value'):
                            val = sz

                        if c in col_dropdowns and val not in (None, ''):
                            val = enforce_strict_dropdown(val, col_dropdowns[c])

                        if val not in (None, ''):
                            ws.cell(curr_r, c).value = val

                    for i_u, u in enumerate(urls):
                        if i_u < len(img_cols):
                            ws.cell(curr_r, img_cols[i_u]).value = u

                    curr_r += 1
                progress.progress(idx_f / total_steps)

            out = io.BytesIO()
            wb.save(out)
            out_bytes = out.getvalue()
            dl_name = f"{os.path.splitext(tpl_file.name)[0]}_AI_FILLED.xlsx"

            st.success(f"🎉 Complete! {curr_r - start_row} rows successfully generated.")
            st.download_button("📥 Download AI Filled File", data=out_bytes, file_name=dl_name, type="primary")

            if upload_failures:
                show_upload_issue_popup(upload_failures, out_bytes, dl_name)

        except Exception as e:
            st.error(f"Error: {e}")
            with st.expander("Technical Details"):
                st.code(traceback.format_exc())
