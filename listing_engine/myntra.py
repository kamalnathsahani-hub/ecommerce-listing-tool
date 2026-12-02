# ==============================================================================
# MYNTRA MARKETPLACE LISTING ENGINE
# ==============================================================================
import io
from datetime import datetime
from listing_engine.common_utils import (
    HIGHLIGHT_FILL, HIGHLIGHT_FONT, CATEGORY_LABELS,
    clean_sku_name, _norm_h, pl_extract_style_code,
    load_workbook_clean, ungroup_worksheet, resolve_color,
    resolve_category, resolve_gender, map_to_standard_color_map,
    resolve_fabric, resolve_sleeve_length, resolve_fit_type,
    resolve_occasion, resolve_season, build_freehand_bullets_and_desc,
    get_sku_img_urls, resolve_hsn_with_flag,
    resolve_complete_measurements_for_size, build_sc_title
)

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
