# ==============================================================================
# AMAZON VENDOR CENTRAL (VC) LISTING ENGINE
# ==============================================================================
import io
from datetime import datetime
from openpyxl.styles import PatternFill
from listing_engine.common_utils import (
    HIGHLIGHT_FILL, HIGHLIGHT_FONT, CATEGORY_LABELS,
    clean_sku_name, load_workbook_clean, pick_template_sheet,
    ungroup_worksheet, get_dropdown_options_for_column,
    smart_pick_dropdown_value, resolve_color, resolve_category,
    resolve_gender, get_sku_img_urls, resolve_fabric,
    resolve_sleeve_length, resolve_fit_type, get_smart_weight_and_dims,
    build_freehand_bullets_and_desc, generate_generic_keywords_200,
    get_style_from_dropdown, get_item_type_name_from_dropdown,
    map_to_standard_color_map, resolve_pocket, resolve_hsn_with_flag,
    resolve_complete_measurements_for_size, build_vendor_title,
    _limit_desc_200
)

def pick_vc_dropship_vendor_code(ws, col_idx):
    options = get_dropdown_options_for_column(ws, col_idx) if col_idx else None
    if options:
        for o in options:
            if 'dropship' in str(o).lower(): return o
        return options[0]
    return "J B fashion -- Surat -- Dropship, in_pd-ravi_apparel, JBZ54"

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
