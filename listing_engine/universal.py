import streamlit as st
import openpyxl
import io, os, re, json, base64, difflib, requests, concurrent.futures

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
                hits = sum(1 for v in row_vals if any(k in v for k in ['sku', 'style', 'brand', 'title', 'mrp', 'price', 'size', 'hsn']))
                if hits >= 3:
                    score += hits * 50
            if score > best_score:
                best_score, best_sheet = score, ws_try
        target_ws = best_sheet or wb.worksheets[0]

    header_row = 1
    best_hits = 0
    for r in range(1, min(12, target_ws.max_row + 1)):
        vals = [str(target_ws.cell(r, c).value or '').strip().lower() for c in range(1, min(80, target_ws.max_column + 1))]
        hits = sum(1 for v in vals if any(w in v for w in ['sku', 'style', 'brand', 'title', 'mrp', 'price', 'color', 'size', 'image', 'hsn']))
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

def ask_gemini_to_fill_template(image_bytes, folder_name, headers, col_dropdowns, user_ctx):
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
    for model_name in ("gemini-2.5-flash", "gemini-2.0-flash"):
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

        # 1_Listing_Tool.py ne batch_upload_listing_images se jo URLs upload kiye hain unhe nikalna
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
