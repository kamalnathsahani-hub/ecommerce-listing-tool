import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
from datetime import datetime
import io, os, re, json, base64, difflib, requests, urllib.parse
from listing_engine.common_utils import (
    load_workbook_clean, pick_template_sheet, ungroup_worksheet,
    get_dropdown_options_for_column, smart_pick_dropdown_value,
    HIGHLIGHT_FILL, HIGHLIGHT_FONT, SET_FILLS
)

# Red highlight for manual check/update columns
RED_CHECK_FILL = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
RED_CHECK_FONT = Font(color="FFFFFFFF", bold=True)
SOFT_BLUE_ACCENT_FILL = PatternFill(start_color="FFB3E5FC", end_color="FFB3E5FC", fill_type="solid")

def _get_gemini_key():
    try:
        ov = st.session_state.get("api_keys_override", {})
        if ov.get("GEMINI_API_KEY"):
            return str(ov["GEMINI_API_KEY"]).strip()
        if st.session_state.get("ui_set_gemini"):
            return str(st.session_state["ui_set_gemini"]).strip()
        return str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    except Exception:
        return ""

def _call_gemini_generate(api_key, payload):
    """Latest available Gemini flash models par request bhejta hai, aur auto-discover fallback rakhta hai."""
    candidate_models = [
        "gemini-3.5-flash-lite",
        "gemini-3.5-flash",
        "gemini-3.0-flash",
        "gemini-2.5-flash-lite",
        "gemini-2.5-pro",
    ]
    errors = []

    def _try_model(m_name):
        clean_m = m_name.replace("models/", "")
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{clean_m}:generateContent"
        try:
            res = requests.post(url, params={"key": api_key}, json=payload, timeout=(15, 60))
            if res.ok:
                text = res.json()["candidates"][0]["content"]["parts"][0]["text"]
                m_json = re.search(r'\{[\s\S]*\}', text)
                if m_json:
                    return json.loads(m_json.group(0)), None
                return None, f"{clean_m} (Invalid JSON): {text[:150]}"
            return None, f"{clean_m} ({res.status_code}): {res.text[:180]}"
        except Exception as e:
            return None, f"{clean_m} (Exception): {str(e)[:120]}"

    for m in candidate_models:
        data, err = _try_model(m)
        if data is not None:
            return data
        errors.append(err)

    try:
        list_res = requests.get(
            "https://generativelanguage.googleapis.com/v1beta/models",
            params={"key": api_key},
            timeout=(10, 20)
        )
        if list_res.ok:
            for item in list_res.json().get("models", []):
                m_id = item.get("name", "").replace("models/", "")
                methods = item.get("supportedGenerationMethods", [])
                if "generateContent" in methods and "flash" in m_id.lower() and m_id not in candidate_models:
                    data, err = _try_model(m_id)
                    if data is not None:
                        return data
                    errors.append(err)
    except Exception:
        pass

    raise RuntimeError("Gemini API Error across models:\n" + "\n".join(errors))

def _detect_amz_rows(ws):
    """Row 1 metadata (labelRow=3&attributeRow=4&dataRow=7) ya header keywords se exact rows nikalta hai."""
    r1_str = " ".join(str(ws.cell(1, c).value or '') for c in range(1, min(15, ws.max_column + 1)))
    m_lbl = re.search(r'labelRow=(\d+)', r1_str)
    m_attr = re.search(r'attributeRow=(\d+)', r1_str)
    m_data = re.search(r'dataRow=(\d+)', r1_str)
    if m_lbl and m_data:
        return int(m_lbl.group(1)), (int(m_attr.group(1)) if m_attr else None), int(m_data.group(1))

    best_r, best_hits = 1, 0
    for r in range(1, min(12, ws.max_row + 1)):
        vals = [str(ws.cell(r, c).value or '').strip().lower() for c in range(1, min(60, ws.max_column + 1))]
        hits = sum(1 for v in vals if any(k in v for k in ['vendor sku', 'sku', 'seller sku', 'product type', 'item name', 'brand name', 'title', 'mrp', 'size']))
        if hits > best_hits:
            best_hits = hits
            best_r = r

    start_r = best_r + 1
    while start_r <= ws.max_row:
        row_txt = " ".join(str(ws.cell(start_r, c).value or '').lower() for c in range(1, min(15, ws.max_column + 1)))
        if any(k in row_txt for k in ['mandatory', 'optional', 'required', 'free text', 'dropdown', 'example', 'rtip_vendor_code', 'vendor_sku', 'product_type#']):
            start_r += 1
        else:
            break
    return best_r, None, start_r

def _extract_row1_injected_options(ws):
    """Row 1 settings (injectedEnumerations & vendorCodes) se hidden dropdown options decode karta hai."""
    extra_opts = {}
    r1_str = " ".join(str(ws.cell(1, c).value or '') for c in range(1, min(15, ws.max_column + 1)))
    try:
        m_inj = re.search(r'injectedEnumerations=([^&\s]+)', r1_str)
        if m_inj:
            raw_b64 = urllib.parse.unquote(m_inj.group(1))
            inj_data = json.loads(base64.b64decode(raw_b64).decode('utf-8', errors='ignore'))
            for k, v in inj_data.items():
                if isinstance(v, dict) and v.get('allowedValues'):
                    vals = [x.strip() for x in str(v['allowedValues']).split(',') if x.strip()]
                    if vals:
                        extra_opts[k.lower()] = vals
    except Exception:
        pass

    try:
        m_vc = re.search(r'vendorCodes=([^&\s]+)', r1_str)
        if m_vc:
            raw_b64 = urllib.parse.unquote(m_vc.group(1))
            vc_list = json.loads(base64.b64decode(raw_b64).decode('utf-8', errors='ignore'))
            if isinstance(vc_list, list):
                codes = [str(item.get('vendorCode', '')).strip() for item in vc_list if item.get('vendorCode')]
                if codes:
                    extra_opts.setdefault('rtip_vendor_code.value', codes)
    except Exception:
        pass
    return extra_opts

def extract_template_schema(wb):
    """Amazon Dynamic Template (Template-SHIRT) ya kisi bhi marketplace template se sahi sheet, headers aur dropdowns nikalta hai."""
    target_ws = None
    for sname in wb.sheetnames:
        s_low = sname.strip().lower()
        if s_low.startswith('template') and 'instruction' not in s_low:
            target_ws = wb[sname]
            break
    if target_ws is None:
        target_ws = pick_template_sheet(wb)

    try:
        ungroup_worksheet(target_ws)
    except Exception:
        pass

    header_row, attr_row, start_row = _detect_amz_rows(target_ws)
    injected_opts = _extract_row1_injected_options(target_ws)

    dropdown_lookup = {}
    for sname in wb.sheetnames:
        if any(k in sname.lower() for k in ['dropdown', 'validation', 'valid value', 'master']):
            vws = wb[sname]
            for vc in range(1, vws.max_column + 1):
                ptd_prefix = str(vws.cell(2, vc).value or '').strip()
                attr_key = str(vws.cell(3, vc).value or vws.cell(1, vc).value or '').strip()
                if not attr_key:
                    continue
                opts = [
                    str(vws.cell(vr, vc).value).strip()
                    for vr in range(4, vws.max_row + 1)
                    if vws.cell(vr, vc).value not in (None, '')
                ]
                if not opts:
                    opts = [
                        str(vws.cell(vr, vc).value).strip()
                        for vr in range(2, vws.max_row + 1)
                        if vws.cell(vr, vc).value not in (None, '') and str(vws.cell(vr, vc).value).strip() != attr_key
                    ]
                if opts:
                    k_clean = attr_key.lower().replace('#', '')
                    dropdown_lookup[k_clean] = opts
                    if ptd_prefix:
                        dropdown_lookup[f"{ptd_prefix.lower()}{k_clean}"] = opts

    headers = {}
    col_dropdowns = {}
    for c in range(1, target_ws.max_column + 1):
        raw_h = str(target_ws.cell(header_row, c).value or '').strip()
        if not raw_h:
            continue
        clean_h = raw_h.splitlines()[0].strip()
        headers[c] = clean_h

        opts = get_dropdown_options_for_column(target_ws, c) or []

        if not opts and attr_row:
            a_raw = str(target_ws.cell(attr_row, c).value or '').strip().lower()
            a_val = a_raw.replace('#', '')
            a_no_num = re.sub(r'#?\d+', '', a_raw)
            if a_val in dropdown_lookup:
                opts = list(dropdown_lookup[a_val])
            else:
                ptd = re.sub(r'^template[\s_\-]*', '', target_ws.title.strip(), flags=re.I).lower()
                if f"{ptd}{a_val}" in dropdown_lookup:
                    opts = list(dropdown_lookup[f"{ptd}{a_val}"])
                elif a_no_num in injected_opts:
                    opts = list(injected_opts[a_no_num])

        if opts:
            col_dropdowns[c] = list(dict.fromkeys(opts))

    return target_ws, header_row, attr_row, start_row, headers, col_dropdowns

def enforce_strict_dropdown(val, options):
    if not options:
        return val
    str_opts = [str(o).strip() for o in options if str(o).strip()]
    if not str_opts:
        return val
    v_str = str(val or '').strip()
    if not v_str:
        return ""
    for o in str_opts:
        if o.lower() == v_str.lower():
            return o
    for o in str_opts:
        if v_str.lower() in o.lower() or o.lower().startswith(f"{v_str.lower()} (") or re.sub(r'\s*\([^)]*\)', '', o).strip().lower() == v_str.lower():
            return o
    close = difflib.get_close_matches(v_str, str_opts, n=1, cutoff=0.45)
    return close[0] if close else ""

def derive_model_group(sku_str, d_no=""):
    """Similar SKUs jinka sirf color/size alag hai unka common Model Name nikalta hai."""
    clean = re.sub(r'-(XXS|XS|S|M|L|XL|XXL|2XL|3XL|4XL|5XL|FREE\s*SIZE)$', '', sku_str.strip(), flags=re.I)
    parts = clean.split('-')
    if len(parts) >= 3:
        return "-".join(parts[:-1])
    elif len(parts) == 2:
        return parts[0]
    if d_no:
        return str(d_no).strip()
    return clean

def parse_master_listing_excel(master_bytes):
    """Master sheet (e.g., Z17 RC Clothing_New listing...) se SKUs, attributes aur embedded images extract karta hai."""
    wb = openpyxl.load_workbook(io.BytesIO(master_bytes), data_only=True)
    ws = wb.active

    row_images = {}
    for img in getattr(ws, '_images', []):
        try:
            r_idx = img.anchor._from.row + 1
            row_images[r_idx] = img._data()
        except Exception:
            pass

    hdr_row = 1
    col_map = {}
    for r in range(1, min(15, ws.max_row + 1)):
        row_vals = {c: str(ws.cell(r, c).value or '').strip().lower() for c in range(1, ws.max_column + 1)}
        if any('sku' in v for v in row_vals.values()):
            hdr_row = r
            for c, v in row_vals.items():
                if v:
                    col_map[v] = c
            break

    def _get_col(*keys):
        for k in keys:
            for h_txt, c_idx in col_map.items():
                if k == h_txt or k in h_txt:
                    return c_idx
        return None

    c_dno = _get_col('d. no', 'd.no', 'design', 'model')
    c_sku = _get_col('sku')
    c_size = _get_col('size')
    c_cat = _get_col('category', 'product type')
    c_color = _get_col('color', 'colour')
    c_fabric = _get_col('fabric', 'material')
    c_pattern = _get_col('pattern')
    c_sleeve = _get_col('sleeve')
    c_items_cnt = _get_col('number of item', 'no of item', 'pack')
    c_tp = _get_col('tp', 'transfer price', 'cost')
    c_asp = _get_col('asp', 'selling price', 'mrp', 'price')

    items = []
    last_base_sku = ""
    last_img_bytes = None
    last_meta = {}

    known_sizes = {'XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL', '2XL', '3XL', '4XL', '5XL', 'FREE SIZE', 'FS'}

    for r in range(hdr_row + 1, ws.max_row + 1):
        raw_sku = str(ws.cell(r, c_sku).value or '').strip() if c_sku else ''
        raw_size = str(ws.cell(r, c_size).value or '').strip() if c_size else ''

        if not raw_sku and not raw_size:
            continue

        if r in row_images:
            last_img_bytes = row_images[r]

        for key_name, c_idx in [('d_no', c_dno), ('category', c_cat), ('color', c_color),
                                ('fabric', c_fabric), ('pattern', c_pattern), ('sleeve', c_sleeve),
                                ('num_items', c_items_cnt), ('tp', c_tp), ('asp', c_asp)]:
            if c_idx:
                val = ws.cell(r, c_idx).value
                if val not in (None, ''):
                    last_meta[key_name] = str(val).strip()

        if raw_sku:
            parts = raw_sku.split('-')
            if len(parts) > 1 and parts[-1].upper() in known_sizes:
                full_sku = raw_sku
                size_val = raw_size or parts[-1].upper()
                last_base_sku = "-".join(parts[:-1])
            else:
                last_base_sku = raw_sku
                size_val = raw_size or "Free Size"
                full_sku = f"{last_base_sku}-{size_val}" if raw_size else last_base_sku
        else:
            if not last_base_sku:
                continue
            size_val = raw_size
            full_sku = f"{last_base_sku}-{size_val}"

        model_group = derive_model_group(full_sku, last_meta.get('d_no', ''))

        items.append({
            "sku": full_sku,
            "base_sku": last_base_sku,
            "size": size_val,
            "model_group": model_group,
            "image_bytes": last_img_bytes,
            "meta": dict(last_meta)
        })

    return items

def _is_ignored_column(col_let, h_name, attr_code=""):
    """User instructions ke mutabik jin columns ko ignore/blank rakhna hai unhe filter karta hai."""
    hl = h_name.lower()
    al = attr_code.lower()
    # Explicitly ignored columns from user feedback:
    # 4. Shirt Size To Range (BG)
    # 7. Theme (BV..BZ)
    # 10. Back Style (CR..CV)
    # 11. Embellishment Feature (CW..DA)
    # 16. Animal Theme (EI)
    if col_let in ('BG', 'BV', 'BW', 'BX', 'BY', 'BZ', 'CR', 'CS', 'CT', 'CU', 'CV', 'CW', 'CX', 'CY', 'CZ', 'DA', 'EI'):
        return True
    skip_terms = [
        'image', 'media_location', 'swatch', 'existing asin', 'suggested_asin',
        'external product id', 'external_product_id', 'parentage', 'parent sku',
        'relationship', 'variation theme', 'compliance', 'regulation', 'ghs',
        'gpsr', 'league', 'athlete', 'team name', 'sport type', 'decade',
        'ultraviolet', 'buyer age', 'ships globally', 'customizable',
        'animal_theme', 'animal theme', 'subject_character', 'subject character',
        'size_to', 'size to range', 'collection_item', 'collection item',
        'import_designation', 'import designation',
        'back#1.style', 'back style', 'embellishment_feature', 'embellishment feature',
        'theme#', 'theme'
    ]
    return any(t in hl or t in al for t in skip_terms)

def ask_gemini_for_master_item(item, headers, attr_codes, col_dropdowns, user_ctx, single_brand_val):
    api_key = _get_gemini_key()
    if not api_key:
        raise ValueError("Gemini API Key missing hai! Secrets ya Quick API Keys Setup me GEMINI_API_KEY dalein.")

    schema_lines = []
    for c, h_name in headers.items():
        col_let = get_column_letter(c)
        a_code = attr_codes.get(c, "")
        # Fixed/hardcoded columns ko AI se skip karein
        if col_let in ('A', 'B', 'J', 'W', 'X', 'Y', 'BU', 'CD', 'DQ', 'DV', 'FE', 'FF', 'FG', 'FH', 'FI', 'FJ', 'FK', 'FL', 'FM', 'FN', 'FO', 'FP', 'FQ', 'FT', 'FU', 'FV'):
            continue
        if _is_ignored_column(col_let, h_name, a_code):
            continue
        if any(f"#{i}." in a_code or f"{i}.value" in a_code for i in range(2, 10)) and "bullet_point" not in a_code:
            continue

        key_id = f"Col_{col_let}"
        opts = col_dropdowns.get(c, [])
        if opts:
            sample_opts = opts[:100]
            schema_lines.append(f'- "{key_id}" ({h_name}): STRICTLY CHOOSE ONE FROM {json.dumps(sample_opts, ensure_ascii=False)}')
        else:
            if col_let in ('H', 'I', 'O', 'P', 'BL', 'BM', 'BN', 'BQ', 'BS', 'CG', 'DC', 'DP', 'ES', 'EZ', 'FC', 'FR') or any(k in h_name.lower() for k in ['item name', 'title', 'highlight', 'description', 'bullet', 'keyword', 'color', 'fabric', 'material', 'subcategory', 'browse', 'weight', 'length', 'mrp', 'price', 'hsn', 'number of items', 'unit count', 'pocket']):
                schema_lines.append(f'- "{key_id}" ({h_name}): Free text / number')

    brand_for_title = single_brand_val or user_ctx.get('brand') or "Asmeriyo"
    meta = item.get("meta", {})

    prompt = f"""
You are an expert Indian e-commerce cataloger. Analyze the attached product image and details to fill the template columns accurately.

Item Details:
- Full SKU: "{item['sku']}"
- Size: "{item['size']}"
- Model Name / Group: "{item['model_group']}"
- Master Sheet Hints: Category="{meta.get('category', '')}", Color="{meta.get('color', '')}", Fabric="{meta.get('fabric', '')}", Pattern="{meta.get('pattern', '')}", Sleeve="{meta.get('sleeve', '')}", MasterItems="{meta.get('num_items', '')}", ASP/Price="{meta.get('asp', user_ctx.get('selling_price', ''))}"
- Brand Name for Title: "{brand_for_title}"
- User Inputs -> MRP: "{user_ctx.get('mrp', '')}", HSN: "{user_ctx.get('hsn', '')}"

CRITICAL RULES:
1. Return a JSON object where keys are the exact `"Col_X"` identifiers listed below.
2. **Col_C (Product Type)**: Pick the MOST RELEVANT product type from Col_C's dropdown list based on the image (e.g. `"SHIRT"`).
3. **Col_H (Item Name / Title)**: Write the product title based on the garment visible in the image, strictly following this exact structure:
   `{brand_for_title} Shirt for Women | Dyed Button Down Shirt | Full Sleeve Flared Cuffs Tailored Fit | Collared Neck Formal Casual Office Wear Western Blouse Tops for Ladies ({item['sku']})`
   (Adjust pattern, sleeve style, cuff/fit, neck/collar to accurately match the image, and always end with `({item['sku']})`).
4. **Col_N (Product Category), Col_O (Product Subcategory), Col_P (Recommended Browse Nodes)**:
   - Inspect the product image carefully and choose the MOST RELEVANT category/subcategory/browse node from dropdowns (e.g., `"2700 Women's Tops"`, `"2720 Women's Shirts"`, `"Women's Blouses & Shirts"`).
5. **Col_BM (Number of Items) & Col_CG (Unit Count)**:
   - Look at the image: if it shows a single garment, set BOTH `Col_BM` and `Col_CG` to `"1"`. If the image clearly shows a combo/pack of 2 or 3 garments, set BOTH to `"2"` or `"3"`.
6. **Col_DP (Number of Pockets)**:
   - Fill pocket count (e.g. `"1"` or `"2"`) ONLY if pockets are applicable and clearly visible on the garment in the image; otherwise return `""` (empty string).
7. **Col_DC (External Product Information / HSN)**:
   - Provide the appropriate 8-digit Indian GST HSN code for this garment (e.g. `"62041200"` or `"62063000"`).
8. **Col_BL (Fabric Type), Col_BN (Item Type Name), Col_DN (Product Supply Type)**:
   - `Col_BL`: Exact fabric matching master sheet/image (e.g. `"Lycra"`).
   - `Col_BN`: Exact item type matching image (e.g. `"Button Down Shirt"` or `"Shirt"`).
   - `Col_DN`: Choose `"Year Round Replenishable"` from dropdown.
9. **Weights (`Col_EZ` Item Weight & `Col_FR` Item Package Weight)**:
   - Must NEVER exceed `450` grams! Keep Item Weight `250`–`350` and Item Package Weight `300`–`350` (numeric grams only).
10. **All Other Dropdown Columns**: Inspect the image carefully (Collar Style, Neck Style, Top Style, Sleeve Cuff Style, Sleeve Length, Sleeve Type, Fit Type, Pattern, Color Map, Color, Closure Type, Hemline Form, Formality Level, Department, Target Gender, Age Range, Fabric Stretch) and pick the MOST RELEVANT exact option from each dropdown list.

Columns to Fill:
{chr(10).join(schema_lines)}
"""
    parts = [{"text": prompt}]
    if item.get("image_bytes"):
        b64 = base64.b64encode(item["image_bytes"]).decode("utf-8")
        parts.append({"inline_data": {"mime_type": "image/jpeg", "data": b64}})

    payload = {
        "contents": [{"parts": parts}],
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"}
    }

    return _call_gemini_generate(api_key, payload)

def ask_gemini_to_fill_template(image_bytes, folder_name, headers, col_dropdowns, user_ctx):
    """Existing folder-based flow (unchanged)."""
    api_key = _get_gemini_key()
    if not api_key:
        raise ValueError("Gemini API Key missing hai! Secrets ya Quick API Keys Setup me GEMINI_API_KEY dalein.")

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

    sample_sz = user_ctx['sizes'][0] if user_ctx.get('sizes') else "M"
    prompt = f"""
You are an expert Indian e-commerce cataloger. Analyze this product image and folder name "{folder_name}".
User Global Details:
- Brand: "{user_ctx.get('brand', '')}"
- MRP: "{user_ctx.get('mrp', '')}"
- Selling Price: "{user_ctx.get('selling_price', '')}"
- Stock Quantity: "{user_ctx.get('quantity', 0)}"
- GST %: "{user_ctx.get('mp_gst', 5)}"
- HSN Code: "{user_ctx.get('hsn', '')}"
- Manufacturer/Packer: "{user_ctx.get('mfg', '')}"
- Keywords: "{user_ctx.get('keywords', '')}"
- Sample Size for reference: "{sample_sz}"

Fill ALL the template columns listed below based on the garment visible in the image (color, fabric, sleeve, pattern, neck, fit, gender, category, measurements in inches, weight in grams, etc.).
RULES:
1. If a column says "STRICTLY CHOOSE ONE FROM [...]", your value MUST be an exact string from that list.
2. For SKU / Style Code / Model Number, use clean folder name "{folder_name}".
3. Return ONLY a valid JSON object mapping exact column header names to their values.

Template Columns:
{chr(10).join(schema_lines)}
"""
    parts = [{"text": prompt}]
    if image_bytes:
        b64 = base64.b64encode(image_bytes).decode("utf-8")
        parts.append({"inline_data": {"mime_type": "image/jpeg", "data": b64}})

    payload = {
        "contents": [{"parts": parts}],
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"}
    }

    return _call_gemini_generate(api_key, payload)

def _clamp_weight_max_450(val, default_w="300"):
    """Weight ko hamesha maximum 450 grams tak hi limit rakhta hai."""
    nums = re.findall(r'\d+(?:\.\d+)?', str(val or ''))
    if not nums:
        return default_w
    w = float(nums[0])
    if w <= 0:
        return default_w
    if w > 450:
        w = 450
    return str(int(w)) if w == int(w) else str(round(w, 2))

def _parse_item_count(val, fallback="1"):
    nums = re.findall(r'\d+', str(val or ''))
    if not nums:
        return int(fallback) if str(fallback).isdigit() else 1
    n = int(nums[0])
    return n if 1 <= n <= 20 else 1

def run_universal(tpl_file, ctx):
    """Main entry point called by 1_Listing_Tool.py when 'Universal' is selected."""
    wb = load_workbook_clean(tpl_file, tpl_file.name)
    ws, header_row, attr_row, start_row, headers, col_dropdowns = extract_template_schema(wb)

    attr_codes = {}
    if attr_row:
        for c in headers:
            attr_codes[c] = str(ws.cell(attr_row, c).value or '').strip()

    master_file = ctx.get('master_excel_file')

    # =========================================================================
    # MODE 1: NAYA MASTER EXCEL + TEMPLATE MODE (e.g. Z17 RC Clothing -> Template-SHIRT)
    # =========================================================================
    if master_file is not None:
        master_file.seek(0)
        items = parse_master_listing_excel(master_file.getvalue())
        if not items:
            raise ValueError("Master Excel file me koi valid SKU ya Size data nahi mila.")

        max_col_idx = max(headers.keys()) if headers else ws.max_column
        no_fill = PatternFill(fill_type=None)
        if ws.max_row >= start_row:
            for old_r in range(start_row, ws.max_row + 1):
                for old_c in range(1, max_col_idx + 1):
                    cell = ws.cell(old_r, old_c)
                    cell.value = None
                    cell.fill = no_fill

        # Column A (1): Dropdown me se jisme "Dropship" ya "RCCLU" likha ho wahi select karna
        col_a_opts = col_dropdowns.get(1, [])
        dropship_val = col_a_opts[0] if col_a_opts else "Dropship"
        for opt in col_a_opts:
            if "dropship" in opt.lower() or "rcclu" in opt.lower():
                dropship_val = opt
                break

        # Column J (10): Brand dropdown check
        col_j_opts = [o for o in col_dropdowns.get(10, []) if o.strip()]
        unique_brand_names = {}
        for b in col_j_opts:
            unique_brand_names.setdefault(b.strip().lower(), b.strip())
        single_brand_val = list(unique_brand_names.values())[0] if len(unique_brand_names) == 1 else None

        unique_models = list(dict.fromkeys(it["model_group"] for it in items))
        highlight_groups = len(unique_models) > 1
        model_fill_map = {m: SET_FILLS[idx % len(SET_FILLS)] for idx, m in enumerate(unique_models)}

        today_yyyymmdd = datetime.now().strftime("%Y%m%d")
        mfg_info_val = str(ctx.get('mfg') or '').strip() or "R C Clothing_Surat-395004"

        ai_cache = {}
        curr_r = start_row
        preview_rows = []

        for it in items:
            cache_key = it["base_sku"]
            if cache_key not in ai_cache:
                ai_cache[cache_key] = ask_gemini_for_master_item(it, headers, attr_codes, col_dropdowns, ctx, single_brand_val)

            ai_data = ai_cache[cache_key]
            row_preview = {"Sheet": ws.title, "SKU": it["sku"], "Model": it["model_group"], "Size": it["size"]}
            red_highlight_cols = set()
            soft_blue_cols = set()

            # Sync Number of Items (Point 5) & Unit Count (Point 9) from image/AI
            raw_items_cnt = ai_data.get("Col_BM") or ai_data.get("Col_CG") or it["meta"].get("num_items") or "1"
            synced_item_count = _parse_item_count(raw_items_cnt, "1")

            for c, h_name in headers.items():
                col_let = get_column_letter(c)
                h_low = h_name.lower()
                a_low = attr_codes.get(c, "").lower()
                key_id = f"Col_{col_let}"

                # Skip explicitly ignored columns (Points 4, 7, 10, 11, 16)
                if _is_ignored_column(col_let, h_name, a_low):
                    continue

                if col_let == 'A':
                    val = dropship_val
                elif col_let == 'B':
                    val = it["sku"]
                elif col_let == 'J':
                    val = single_brand_val if single_brand_val else ""
                # Point 2 & 6: Model Number & Part Number = same as Vendor SKU
                elif col_let in ('W', 'BU') or 'model_number' in a_low or 'part_number' in a_low:
                    val = it["sku"]
                # Model Name = group model name + Red highlight
                elif col_let == 'X' or 'model_name' in a_low:
                    val = it["model_group"]
                    red_highlight_cols.add(c)
                # Point 3, 8, 14, 15: Manufacturer & Contact Info + Red highlight for user check/update
                elif col_let in ('Y', 'CD', 'DQ', 'DV') or any(k in a_low for k in ['manufacturer', 'importer_contact', 'packer_contact']):
                    val = mfg_info_val
                    red_highlight_cols.add(c)
                # Point 5 & 9: Number of Items & Unit Count synced from image
                elif col_let in ('BM', 'CG') or 'number_of_items' in a_low or a_low == 'unit_count#1.value':
                    val = synced_item_count
                # Point 18: Earliest Shipping Date = today's date (YYYYMMDD) + Red highlight
                elif col_let == 'FE' or 'earliest_shipping_date' in a_low:
                    val = today_yyyymmdd
                    red_highlight_cols.add(c)
                # Point 19: Item & Package Dimensions always in Inches, volumetric < 450g (10 x 8 x 1.3 in => ~350g)
                elif col_let in ('FF', 'FL') or a_low.endswith('dimensions#1.length.value'):
                    val = "10"
                elif col_let in ('FH', 'FN') or a_low.endswith('dimensions#1.width.value'):
                    val = "8"
                elif col_let in ('FJ', 'FP') or a_low.endswith('dimensions#1.height.value'):
                    val = "1.3"
                elif col_let in ('FG', 'FI', 'FK', 'FM', 'FO', 'FQ') or (
                    'dimensions#1.' in a_low and a_low.endswith('.unit')
                ):
                    val = "Inches"
                # Point 20, 21, 22: Order Aggregate Type = Each, Items per Inner Pack = 1, Country of Origin = India
                elif col_let == 'FT' or 'order_aggregate_type' in a_low:
                    val = "Each"
                elif col_let == 'FU' or 'items_per_inner_pack' in a_low:
                    val = 1
                elif col_let == 'FV' or 'country_of_origin' in a_low:
                    val = "India"
                else:
                    val = ai_data.get(key_id, ai_data.get(h_name, ""))

                    if col_let == 'H' or any(k in h_low for k in ['item name', 'title']):
                        if val:
                            val = re.sub(r'\([^)]+\)\s*$', f"({it['sku']})", str(val).strip())
                            if f"({it['sku']})" not in val:
                                val = f"{val} ({it['sku']})"

                    if h_low.lstrip('*') in ('size', 'brand size', 'standard size', 'variation', 'size value', 'apparel size value', 'shirt size', 'shirt size value') or a_low.endswith('shirt_size#1.size'):
                        val = it["size"]

                    if col_let == 'BL' or 'fabric_type' in a_low:
                        if it["meta"].get("fabric"):
                            val = it["meta"]["fabric"]
                        soft_blue_cols.add(c)

                    if col_let == 'BN' or 'item_type_name' in a_low:
                        soft_blue_cols.add(c)

                    # Point 12: External Product Information (HSN) + Red highlight for user to check
                    if col_let == 'DC' or 'external_product_information#1.value' in a_low:
                        if ctx.get('hsn'):
                            val = str(ctx['hsn']).strip()
                        if val not in (None, ''):
                            red_highlight_cols.add(c)

                    # Point 13: Number of Pockets only if applicable & visible in image
                    if col_let == 'DP' or 'number_of_pockets' in a_low:
                        p_nums = re.findall(r'\d+', str(val or ''))
                        val = int(p_nums[0]) if (p_nums and int(p_nums[0]) > 0) else ""

                    # Point 17: Maximum Retail Price (MRP) + Red highlight for user to check
                    if col_let == 'FC' or 'maximum_retail_price' in a_low or 'list_price' in a_low:
                        if ctx.get('mrp'):
                            val = str(ctx['mrp']).strip()
                        elif not val and it["meta"].get("asp"):
                            val = it["meta"]["asp"]
                        red_highlight_cols.add(c)

                    # Weight cap: Maximum 450 Grams
                    if col_let == 'EZ' or 'item_weight#1.value' in a_low:
                        val = _clamp_weight_max_450(val, "250")
                    elif col_let == 'FR' or 'item_package_weight#1.value' in a_low:
                        val = _clamp_weight_max_450(val, "300")
                    elif col_let in ('FA', 'FS') or a_low.endswith('weight#1.unit'):
                        val = "Grams"

                # Dropdown validation jahan dropdown available hai
                if c in col_dropdowns and val not in (None, ''):
                    picked = smart_pick_dropdown_value(col_dropdowns[c], desired=val, header_name=h_name)
                    val = picked if picked else enforce_strict_dropdown(val, col_dropdowns[c])

                if val not in (None, ''):
                    ws.cell(curr_r, c).value = val
                    if len(row_preview) < 9:
                        row_preview[f"{col_let}:{h_name}"] = str(val)[:55]

            # Row-level Model Group Highlight (soft pastel)
            if highlight_groups:
                grp_fill = model_fill_map[it["model_group"]]
                for c_idx in range(1, max_col_idx + 1):
                    ws.cell(curr_r, c_idx).fill = grp_fill

            # Soft Blue Accent for Fabric Type (BL) & Item Type Name (BN)
            for sb_c in soft_blue_cols:
                if sb_c <= max_col_idx:
                    ws.cell(curr_r, sb_c).fill = SOFT_BLUE_ACCENT_FILL

            # Red Highlight for Manual Check Columns (X, Y, CD, DC, DQ, DV, FC, FE)
            for rc in red_highlight_cols:
                if rc <= max_col_idx:
                    ws.cell(curr_r, rc).fill = RED_CHECK_FILL
                    ws.cell(curr_r, rc).font = RED_CHECK_FONT

            # Column J (Brand) multiple options hone par blank + Yellow Highlight
            if not single_brand_val and 10 <= max_col_idx:
                ws.cell(curr_r, 10).value = None
                ws.cell(curr_r, 10).fill = HIGHLIGHT_FILL

            preview_rows.append(row_preview)
            curr_r += 1

        out = io.BytesIO()
        wb.save(out)
        total_added = curr_r - start_row
        return out.getvalue(), preview_rows, total_added, ws.title

    # =========================================================================
    # MODE 2: EXISTING ZIP/FOLDER + IMAGES MODE (100% Unchanged)
    # =========================================================================
    folders = ctx.get('folders', [])
    zip_images_data = ctx.get('zip_images_data', {})
    live_links_cache = ctx.get('live_links_cache', {})
    sizes = ctx.get('sizes') or ["Free Size"]

    img_cols = [
        c for c, h in headers.items()
        if any(k in h.lower() for k in ['image', 'model1', 'model2', 'model3', 'model4', 'model5', 'media_location'])
        and 'swatch' not in h.lower()
    ]

    curr_r = start_row
    preview_rows = []

    for fld in folders:
        clean_fld = re.sub(r'[\s_]+', '-', fld.strip())
        img_list = zip_images_data.get(fld, [])
        first_img_bytes = img_list[0][1] if img_list else None

        urls = []
        if fld in live_links_cache:
            cached = live_links_cache[fld]
            if isinstance(cached, list):
                urls = [u for u in cached if u]
            elif isinstance(cached, dict):
                urls = [u for u in cached.values() if u]
        if not urls and img_list:
            for fname, _ in img_list:
                u = live_links_cache.get(f"{fld}/{fname}") or live_links_cache.get(fname)
                if u:
                    urls.append(u)

        ai_row_data = ask_gemini_to_fill_template(first_img_bytes, clean_fld, headers, col_dropdowns, ctx)

        for sz in sizes:
            full_sku = f"{clean_fld}-{sz}"
            row_preview = {"SKU": full_sku, "Size": sz}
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
                    if len(row_preview) < 7:
                        row_preview[h_name] = str(val)[:60]

            for i_u, u in enumerate(urls):
                if i_u < len(img_cols):
                    ws.cell(curr_r, img_cols[i_u]).value = u

            preview_rows.append(row_preview)
            curr_r += 1

    out = io.BytesIO()
    wb.save(out)
    total_added = curr_r - start_row
    return out.getvalue(), preview_rows, total_added, ws.title
