# ==============================================================================
# AMAZON SELLER CENTRAL (SC) + VC -> SC CONVERTER ENGINE
# ==============================================================================
import io, re
from datetime import datetime
from openpyxl.styles import PatternFill
from listing_engine.common_utils import (
    HIGHLIGHT_FILL, HIGHLIGHT_FONT, SET_FILLS,
    SC_PRODUCT_TYPE, SC_PRODUCT_TYPE_CANDIDATES,
    clean_sku_name, load_workbook_clean, pick_template_sheet,
    ungroup_worksheet, get_dropdown_options_for_column,
    smart_pick_dropdown_value, pick_dropdown_value,
    detect_product_category, resolve_category, resolve_gender,
    resolve_color, get_sku_img_urls, resolve_fabric,
    resolve_sleeve_length, resolve_fit_type, get_smart_weight_and_dims,
    build_freehand_bullets_and_desc, generate_generic_keywords_200,
    get_style_from_dropdown, get_item_type_name_from_dropdown,
    map_to_standard_color_map, resolve_pocket, resolve_hsn_with_flag,
    resolve_complete_measurements_for_size, build_vendor_title,
    _limit_desc_200, _norm_amazon_key, _extract_meesho_group_prefix
)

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
