# ==============================================================================
# MEESHO MARKETPLACE LISTING ENGINE
# ==============================================================================
import io, re
from listing_engine.common_utils import (
    HIGHLIGHT_FILL, HIGHLIGHT_FONT, DEFAULT_CATEGORY_FABRICS, CATEGORY_LABELS,
    clean_sku_name, _norm_h, detect_gender, detect_product_category,
    extract_explicit_color_from_text, resolve_category, resolve_gender,
    resolve_color, get_sku_img_urls, get_smart_weight_and_dims,
    resolve_hsn_with_flag, build_freehand_bullets_and_desc,
    smart_pick_dropdown_value, resolve_complete_measurements_for_size,
    resolve_fit_type, resolve_occasion, load_workbook_clean,
    ungroup_worksheet, get_dropdown_options_for_column
)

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
