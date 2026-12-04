import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import io, os, re, json, base64, difflib, requests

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

def extract_template_schema(wb):
    """Kisi bhi marketplace Excel sheet se asli data sheet, headers aur dropdowns detect karta hai."""
    skip_words = (
        'instruction', 'guideline', 'help', 'index', 'dropdown', 'valid value',
        'masterdata', 'definition', 'example', 'overview', 'summary', 'seller information', 'change log'
    )

    target_ws = None
    if 'Seller Information Sheet' in wb.sheetnames:
        t_val = str(wb['Seller Information Sheet'].cell(2, 1).value or '').strip()
        if t_val in wb.sheetnames:
            target_ws = wb[t_val]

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
                hits = sum(1 for v in row_vals if any(k in v for k in ['sku', 'style', 'brand', 'title', 'mrp', 'price', 'size', 'hsn', 'dropship', 'fulfillment']))
                if hits >= 2:
                    score += hits * 50
            if score > best_score:
                best_score, best_sheet = score, ws_try
        target_ws = best_sheet or wb.worksheets[0]

    header_row = 1
    best_hits = 0
    for r in range(1, min(12, target_ws.max_row + 1)):
        vals = [str(target_ws.cell(r, c).value or '').strip().lower() for c in range(1, min(80, target_ws.max_column + 1))]
        hits = sum(1 for v in vals if any(w in v for w in ['sku', 'style', 'brand', 'title', 'mrp', 'price', 'color', 'size', 'image', 'hsn', 'product type']))
        if hits > best_hits:
            best_hits = hits
            header_row = r

    defined_ranges = {}
    if hasattr(wb, 'defined_names'):
        for name, dn in wb.defined_names.items():
            ref = getattr(dn, 'attr_text', '') or getattr(dn, 'value', '') or ''
            defined_ranges[name.lower()] = ref.split(',')[0].strip().lstrip('=')

    def _resolve_dv(formula):
        f = str(formula or '').strip().lstrip('=')
        if not f:
            return []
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
                    if not isinstance(row, tuple):
                        row = (row,)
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
        if any(k in sname.lower() for k in ['validation', 'dropdown', 'valid value', 'master']):
            vws = wb[sname]
            for vc in range(1, vws.max_column + 1):
                vh = str(vws.cell(1, vc).value or vws.cell(3, vc).value or '').strip().lower()
                if vh:
                    opts = [str(vws.cell(vr, vc).value).strip() for vr in range(2, min(vws.max_row + 1, 400)) if vws.cell(vr, vc).value not in (None, '')]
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
        if v_str.lower() in o.lower() or o.lower().startswith(f"{v_str.lower()} (") or re.sub(r'\s*\([^)]*\)', '', o).strip().lower() == v_str.lower():
            return o
    close = difflib.get_close_matches(v_str, str_opts, n=1, cutoff=0.50)
    return close[0] if close else str_opts[0]

def derive_model_group(sku_str, d_no=""):
    """Similar SKUs jinka sirf color/size alag hai unka common Model Name nikalta hai."""
    clean = re.sub(r'-(XS|S|M|L|XL|XXL|2XL|3XL|4XL|5XL|FREE\s*SIZE)$', '', sku_str.strip(), flags=re.I)
    parts = clean.split('-')
    # Agar format '123-D-Maroon' hai toh '123-D' model base banega; agar '123-Maroon' hai toh '123'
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

    # 1. Embedded images ko row number ke saath map karna
    row_images = {}
    for img in getattr(ws, '_images', []):
        try:
            r_idx = img.anchor._from.row + 1
            row_images[r_idx] = img._data()
        except Exception:
            pass

    # 2. Header row detect karna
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
    c_tp = _get_col('tp', 'transfer price', 'cost')
    c_asp = _get_col('asp', 'selling price', 'mrp', 'price')

    items = []
    last_base_sku = ""
    last_img_bytes = None
    last_meta = {}

    known_sizes = {'XS', 'S', 'M', 'L', 'XL', 'XXL', '2XL', '3XL', '4XL', '5XL', 'FREE SIZE', 'FS'}

    for r in range(hdr_row + 1, ws.max_row + 1):
        raw_sku = str(ws.cell(r, c_sku).value or '').strip() if c_sku else ''
        raw_size = str(ws.cell(r, c_size).value or '').strip() if c_size else ''

        # Empty separator row skip
        if not raw_sku and not raw_size:
            continue

        # Agar is row par image anchor hai toh update karein, warna upar wale variant ki image carry forward karein
        if r in row_images:
            last_img_bytes = row_images[r]

        # Metadata carry forward (jab niche ke sizes me Category/Color/Fabric blank ho)
        for key_name, c_idx in [('d_no', c_dno), ('category', c_cat), ('color', c_color),
                                ('fabric', c_fabric), ('pattern', c_pattern), ('sleeve', c_sleeve),
                                ('tp', c_tp), ('asp', c_asp)]:
            if c_idx:
                val = ws.cell(r, c_idx).value
                if val not in (None, ''):
                    last_meta[key_name] = str(val).strip()

        # Case A: SKU column me full SKU hai (e.g., 123-D-Maroon-S)
        # Case B: SKU column me base SKU hai (123-D-Maroon) aur Size me S, phir niche SKU blank aur Size M, L, XL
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
            # raw_sku blank hai par raw_size present hai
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

def ask_gemini_for_master_item(item, headers, col_dropdowns, user_ctx, single_brand_val):
    api_key = _get_gemini_key()
    if not api_key:
        raise ValueError("Gemini API Key missing hai! Secrets ya Quick API Keys Setup me GEMINI_API_KEY dalein.")

    schema_lines = []
    for c, h_name in headers.items():
        col_let = get_column_letter(c)
        if col_let in ('A', 'B', 'J') or any(w in h_name.lower() for w in ['image', 'media_location', 'swatch']):
            continue
        opts = col_dropdowns.get(c, [])
        if opts:
            sample_opts = opts[:100]
            schema_lines.append(f'- Col {col_let} ("{h_name}"): STRICTLY CHOOSE ONE FROM {json.dumps(sample_opts, ensure_ascii=False)}')
        else:
            schema_lines.append(f'- Col {col_let} ("{h_name}"): Free text / number')

    brand_for_title = single_brand_val or user_ctx.get('brand') or "Asmeriyo"
    meta = item.get("meta", {})

    prompt = f"""
You are an expert Indian e-commerce cataloger. Analyze the attached product image and item details to fill the marketplace template row accurately.

Item Details:
- Full SKU: "{item['sku']}"
- Size: "{item['size']}"
- Model Name / Group: "{item['model_group']}"
- Master Sheet Hints: Category="{meta.get('category', '')}", Color="{meta.get('color', '')}", Fabric="{meta.get('fabric', '')}", Pattern="{meta.get('pattern', '')}", Sleeve="{meta.get('sleeve', '')}", ASP/Price="{meta.get('asp', user_ctx.get('selling_price', ''))}", TP/Cost="{meta.get('tp', '')}"
- Brand Name for Title: "{brand_for_title}"
- Global Fallbacks -> MRP: "{user_ctx.get('mrp', '')}", Selling Price: "{user_ctx.get('selling_price', '')}", Stock: "{user_ctx.get('quantity', 10)}", GST%: "{user_ctx.get('mp_gst', 5)}", HSN: "{user_ctx.get('hsn', '')}"

CRITICAL RULES:
1. **Column C (Product Type)**: Look closely at the garment in the image and pick the MOST RELEVANT product type from Column C's dropdown list.
2. **Column H (Title)**: Generate the product title based on the garment visible in the image, strictly following this exact structure and style:
   `{brand_for_title} Shirt for Women | Striped Button Down Shirt | Full Sleeve Flared Cuffs Tailored Fit | Collared Neck Formal Casual Office Wear Western Blouse Tops for Ladies ({item['sku']})`
   (Replace garment attributes like Striped/Solid/Dyed, Sleeve style, Cuff/Fit, Neck type to accurately match the actual image, and always end with `({item['sku']})`).
3. **Columns N, O, P and ALL other attribute columns**: Inspect the image carefully (collar/neck, sleeve type, cuff style, fit, pattern, fabric texture, color, closure, length, occasion) and select the MOST RELEVANT exact option from each column's dropdown list.
4. **Model Name / Style Code**: Use "{item['model_group']}" whenever a column asks for Model Name, Model Number, or Style Code so all color/size variants of the same design share the exact same Model Name.
5. Return ONLY a valid JSON object mapping the exact column header names to their chosen values.

Template Columns to Fill:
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

    last_err = ""
    for model_name in ("gemini-3.8-flash", "gemini-2.5-flash"):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
        res = requests.post(url, params={"key": api_key}, json=payload, timeout=(15, 60))
        if res.ok:
            text = res.json()["candidates"][0]["content"]["parts"][0]["text"]
            return json.loads(re.search(r'\{[\s\S]*\}', text).group(0))
        last_err = f"Gemini API Error ({res.status_code} on {model_name}): {res.text[:300]}"

    raise RuntimeError(last_err)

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

    last_err = ""
    for model_name in ("gemini-3.8-flash", "gemini-2.5-flash"):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
        res = requests.post(url, params={"key": api_key}, json=payload, timeout=(15, 60))
        if res.ok:
            text = res.json()["candidates"][0]["content"]["parts"][0]["text"]
            return json.loads(re.search(r'\{[\s\S]*\}', text).group(0))
        last_err = f"Gemini API Error ({res.status_code} on {model_name}): {res.text[:300]}"

    raise RuntimeError(last_err)

def run_universal(tpl_file, ctx):
    """Main entry point called by 1_Listing_Tool.py when 'Universal' is selected."""
    tpl_file.seek(0)
    wb = openpyxl.load_workbook(io.BytesIO(tpl_file.getvalue()), keep_vba=tpl_file.name.lower().endswith('.xlsm'))
    ws, header_row, start_row, headers, col_dropdowns = extract_template_schema(wb)

    master_file = ctx.get('master_excel_file')

    # =========================================================================
    # MODE 1: NAYA MASTER EXCEL + TEMPLATE MODE (e.g. Z17 RC Clothing -> Other_Shirts)
    # =========================================================================
    if master_file is not None:
        master_file.seek(0)
        items = parse_master_listing_excel(master_file.getvalue())
        if not items:
            raise ValueError("Master Excel file me koi valid SKU ya Size data nahi mila.")

        # Column A (1): Dropship select karna
        col_a_opts = col_dropdowns.get(1, [])
        dropship_val = "Dropship"
        for opt in col_a_opts:
            if "dropship" in opt.lower():
                dropship_val = opt
                break

        # Column J (10): Brand dropdown check (1 brand -> auto-fill, multiple -> blank + highlight)
        col_j_opts = [o for o in col_dropdowns.get(10, []) if o.strip()]
        single_brand_val = col_j_opts[0] if len(col_j_opts) == 1 else None
        warn_yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

        # Model Name grouping aur group highlight palette
        unique_models = list(dict.fromkeys(it["model_group"] for it in items))
        highlight_groups = len(unique_models) > 1
        group_palette = [
            PatternFill(start_color="E8F4FD", end_color="E8F4FD", fill_type="solid"),  # Soft Blue
            PatternFill(start_color="EBF7EE", end_color="EBF7EE", fill_type="solid"),  # Soft Green
            PatternFill(start_color="F5EEFA", end_color="F5EEFA", fill_type="solid"),  # Soft Lavender
            PatternFill(start_color="FFF3E6", end_color="FFF3E6", fill_type="solid"),  # Soft Peach
            PatternFill(start_color="E6F7F5", end_color="E6F7F5", fill_type="solid"),  # Soft Mint
        ]
        model_fill_map = {m: group_palette[idx % len(group_palette)] for idx, m in enumerate(unique_models)}

        # Image-level AI caching: ek hi base_sku (same photo) ke S, M, L, XL ke liye baar-baar API call nahi hogi
        ai_cache = {}
        curr_r = start_row
        preview_rows = []
        max_col_idx = max(headers.keys()) if headers else ws.max_column

        for it in items:
            cache_key = it["base_sku"]
            if cache_key not in ai_cache:
                ai_cache[cache_key] = ask_gemini_for_master_item(it, headers, col_dropdowns, ctx, single_brand_val)

            ai_data = ai_cache[cache_key]
            row_preview = {"SKU": it["sku"], "Model": it["model_group"], "Size": it["size"]}

            for c, h_name in headers.items():
                col_let = get_column_letter(c)
                h_low = h_name.lower()

                if col_let == 'A':
                    val = dropship_val
                elif col_let == 'B':
                    val = it["sku"]
                elif col_let == 'J':
                    val = single_brand_val if single_brand_val else ""
                else:
                    val = ai_data.get(h_name, "")

                    # Title me current row ka exact SKU inject karna (agar base SKU cached tha)
                    if col_let == 'H' or 'title' in h_low:
                        if val:
                            val = re.sub(r'\([^)]+\)\s*$', f"({it['sku']})", str(val).strip())
                            if f"({it['sku']})" not in val:
                                val = f"{val} ({it['sku']})"

                    # Size override
                    if h_low.lstrip('*') in ('size', 'brand size', 'standard size', 'variation', 'size value', 'apparel size value'):
                        val = it["size"]

                    # Model Name override
                    if any(k in h_low for k in ['model name', 'model number', 'style code', 'model_name']):
                        val = it["model_group"]

                    # Price / Cost from master sheet agar AI ne blank chhoda ho
                    if not val and any(k in h_low for k in ['selling price', 'asp', 'offer price', 'your price']):
                        val = it["meta"].get("asp", "")
                    if not val and any(k in h_low for k in ['cost', 'tp', 'transfer price']):
                        val = it["meta"].get("tp", "")

                # Strict dropdown enforcement jahan dropdown available hai
                if c in col_dropdowns and val not in (None, ''):
                    val = enforce_strict_dropdown(val, col_dropdowns[c])

                if val not in (None, ''):
                    ws.cell(curr_r, c).value = val
                    if len(row_preview) < 8:
                        row_preview[f"{col_let}:{h_name}"] = str(val)[:55]

            # Model group color highlight (jab multiple product/model groups hon)
            if highlight_groups:
                grp_fill = model_fill_map[it["model_group"]]
                for c_idx in range(1, max_col_idx + 1):
                    ws.cell(curr_r, c_idx).fill = grp_fill

            # Column J (Brand) multiple options hone par blank + highlight
            if not single_brand_val and 10 <= max_col_idx:
                ws.cell(curr_r, 10).value = None
                ws.cell(curr_r, 10).fill = warn_yellow_fill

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
