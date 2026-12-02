# ==============================================================================
# AJIO MARKETPLACE LISTING ENGINE
# ==============================================================================
import io, re
from datetime import datetime
from listing_engine.common_utils import (
    HIGHLIGHT_FILL, HIGHLIGHT_FONT, PL_COLOR_ABBR,
    pl_clean_sku_name, pl_norm_h, pl_extract_style_code,
    _canonicalize_color, detect_color, get_smart_weight_and_dims,
    resolve_hsn_with_flag, load_workbook_clean, build_sheet_dropdown_map,
    smart_pick_dropdown_value, upload_to_imgbb_cached, _limit_desc_200,
    canonicalize_ai_color, extract_explicit_color_from_text,
    resolve_season, resolve_product_group, get_sku_img_urls,
    resolve_complete_measurements_for_size, CATEGORY_LABELS, resolve_pocket
)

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
