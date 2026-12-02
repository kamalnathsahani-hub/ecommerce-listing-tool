# ==============================================================================
# FLIPKART (AND GENERIC MARKETPLACE) LISTING ENGINE
# ==============================================================================
import io, re, xlrd
from datetime import datetime
from listing_engine.common_utils import (
    HIGHLIGHT_FILL, HIGHLIGHT_FONT,
    clean_sku_name, _norm_h, load_workbook_clean, ungroup_worksheet,
    get_dropdown_options_for_column, smart_pick_dropdown_value,
    resolve_color, resolve_category, resolve_gender,
    map_to_standard_color_map, resolve_fabric, resolve_sleeve_length,
    resolve_fit_type, resolve_occasion, resolve_season,
    get_smart_weight_and_dims, build_freehand_bullets_and_desc,
    generate_generic_keywords_200, get_sku_img_urls,
    resolve_hsn_with_flag, resolve_complete_measurements_for_size,
    build_sc_title, _limit_desc_200
)

MP_FIELD_CANDIDATES = {
    'Flipkart': {'sku': ['seller sku id', 'listing sku', 'seller sku', 'seller sku code', 'sku id', 'sku', 'style code'], 'group_id': ['group id', 'groupid'], 'style_code': ['style code', 'stylecode'], 'listing_status': ['listing status'], 'title': ['product title', 'listing title', 'title', 'product name', 'model name'], 'brand': ['brand', 'brand name'], 'type': ['type', 'neck type'], 'pack_of': ['pack of'], 'suitable_for': ['suitable for'], 'description': ['description', 'product description', 'long description'], 'mrp': ['mrp (inr)', 'mrp', 'maximum retail price', 'list price', 'mrp inr'], 'price': ['your selling price (inr)', 'your selling price', 'selling price', 'flipkart selling price', 'price', 'your price'], 'hsn': ['hsn', 'hsn code'], 'gst': ['tax code', 'gst', 'gst %', 'tax', 'luxury cess'], 'inventory': ['stock', 'stock count', 'inventory', 'quantity'], 'color': ['color', 'color family', 'colour', 'base color'], 'brand_color': ['brand color', 'brand colour'], 'size': ['brand size', 'size', 'size value', 'variant size'], 'fabric': ['fabric', 'fabric type', 'material', 'primary fabric'], 'pattern': ['pattern', 'pattern type'], 'fit': ['fit', 'fit type'], 'occasion': ['occasion', 'usage'], 'country': ['country of origin', 'origin country', 'country'], 'generic_kw': ['search keywords', 'keywords', 'search terms'], 'gender': ['ideal for', 'gender'], 'care': ['fabric care', 'wash care', 'care instructions'], 'sleeve': ['sleeve', 'sleeve length'], 'manufacturer': ['manufacturer details', 'manufactured by', 'manufacturer'], 'packer': ['packer details', 'packed by', 'packer', 'marketed by', 'importer details'], 'img1': ['main image url', 'image url 1', 'image 1', 'image1', 'primary image url'], 'chest': ['chest', 'chest size', 'bust', 'bust size'], 'waist': ['waist', 'waist size'], 'hip': ['hip', 'hip size'], 'shoulder': ['shoulder', 'shoulder size', 'across shoulder'], 'length': ['length', 'length size', 'front length'], 'inseam': ['inseam', 'inseam length'], 'weight': ['weight (kg)', 'package weight (kg)', 'package weight', 'weight', 'net weight', 'volumetric weight', 'weight (g)'], 'pkg_l': ['length (cm)', 'package length', 'volumetric length', 'package length (cm)'], 'pkg_w': ['breadth (cm)', 'package breadth', 'package width', 'width (cm)', 'package breadth (cm)'], 'pkg_h': ['height (cm)', 'package height', 'package height (cm)']},
    'Myntra': {'sku': ['seller sku', 'sku', 'sku id', 'style code', 'vendor article number'], 'title': ['style name', 'product name', 'title', 'item name', 'vendor article name'], 'brand': ['brand', 'brand name', 'vendor brand'], 'description': ['style description', 'description', 'product description'], 'mrp': ['mrp', 'maximum retail price', 'list price'], 'price': ['selling price', 'price', 'wholesale price', 'article price'], 'hsn': ['hsn', 'hsn code'], 'season': ['season', 'season code'], 'year': ['year', 'season year'], 'occasion': ['occasion', 'usage'], 'color': ['color', 'colour', 'primary color', 'prominent colour'], 'size': ['size', 'variant size', 'standard size'], 'fabric': ['fabric', 'material', 'composition'], 'pattern': ['pattern', 'print', 'print or pattern type'], 'fit': ['fit', 'fit type'], 'country': ['country of origin', 'country'], 'generic_kw': ['keywords', 'search keywords'], 'gender': ['gender', 'customer gender', 'age group'], 'care': ['wash care', 'care instructions'], 'sleeve': ['sleeve length', 'sleeve styling'], 'manufacturer': ['manufactured by', 'manufacturer', 'manufacturer details'], 'packer': ['marketed by', 'packer details', 'packed by', 'importer'], 'img1': ['image 1', 'image1', 'images1', 'main image url', 'primary image url', 'front image'], 'chest': ['chest', 'chest size', 'bust', 'bust size', 'garment chest'], 'waist': ['waist', 'waist size', 'garment waist'], 'hip': ['hip', 'hip size', 'garment hip'], 'shoulder': ['shoulder', 'shoulder size', 'across shoulder'], 'length': ['length', 'front length', 'garment length'], 'inseam': ['inseam', 'inseam length'], 'weight': ['weight', 'net weight', 'package weight', 'article weight'], 'pkg_l': ['package length', 'length (cm)'], 'pkg_w': ['package width', 'package breadth', 'width (cm)'], 'pkg_h': ['package height', 'height (cm)']},
}

def run_generic_marketplace(uploaded_file, ctx, mp):
    raw_bytes = None
    try:
        if hasattr(uploaded_file, "getvalue"):
            raw_bytes = uploaded_file.getvalue()
        elif hasattr(uploaded_file, "read"):
            uploaded_file.seek(0)
            raw_bytes = uploaded_file.read()
            uploaded_file.seek(0)
    except Exception:
        raw_bytes = None
    wb = load_workbook_clean(uploaded_file, uploaded_file.name)
    fields = MP_FIELD_CANDIDATES.get(mp, MP_FIELD_CANDIDATES['Flipkart'])
    mrp_fill, mrp_font = HIGHLIGHT_FILL, HIGHLIGHT_FONT
    best_ws, best_row, best_score = None, None, 0
    sku_cands = [_norm_h(x) for x in fields['sku']]
    all_field_cands = {_norm_h(x) for cand_list in fields.values() for x in cand_list}
    skip_sheets = {'index', 'help', 'instructions', 'instruction', 'guidelines', 'guideline', 'overview', 'summary', 'dropdown', 'master', 'masterdata'}
    sheet_order = [s for s in wb.sheetnames if _norm_h(s) not in skip_sheets] + [s for s in wb.sheetnames if _norm_h(s) in skip_sheets]
    for sname in sheet_order:
        ws_try = wb[sname]
        for r in range(1, min(ws_try.max_row, 20) + 1):
            vals = [_norm_h(ws_try.cell(r, c).value) for c in range(1, min(ws_try.max_column, 120) + 1)]
            sku_hits = sum(2 for v in vals if v in sku_cands)
            if sku_hits == 0:
                sku_hits = sum(1 for v in vals if v and ('sellersku' in v or 'skuid' in v or 'listingsku' in v))
            if sku_hits > 0:
                total_hits = sku_hits * 10 + sum(1 for v in vals if v in all_field_cands)
                if total_hits > best_score:
                    best_score, best_ws, best_row = total_hits, ws_try, r
    if best_ws is None or best_score <= 0:
        raise ValueError(f"{mp} template me 'sku' header wali sheet nahi mili.")
    ws, header_row = best_ws, best_row
    try: ungroup_worksheet(ws)
    except Exception: pass

    cols = {}
    for c in range(1, ws.max_column + 1):
        h = _norm_h(ws.cell(header_row, c).value)
        if h and h not in cols: cols[h] = c

    def find(cands):
        for cd in cands:
            n = _norm_h(cd)
            if n in cols: return cols[n]
        for cd in cands:
            n = _norm_h(cd)
            if len(n) >= 5:
                for h_key, col_idx in cols.items():
                    if n in h_key:
                        return col_idx
        return None

    fcol = {k: find(v) for k, v in fields.items()}
    sku_col = fcol['sku'] or (find(['sku']) or 1)
    img_cols = []
    for c in range(1, ws.max_column + 1):
        hn = _norm_h(ws.cell(header_row, c).value) or ''
        if re.match(r'^(main|other|primary|secondary|additional)?(image|img|images|model)(url)?\d*$', hn) and 'swatch' not in hn:
            img_cols.append(c)
    if fcol.get('img1'):
        if fcol['img1'] in img_cols:
            img_cols.remove(fcol['img1'])
        img_cols.insert(0, fcol['img1'])
    bullet_cols = sorted({c for c in range(1, ws.max_column + 1) if re.match(r'(bulletpoint|keyfeature|highlight)\d*$', _norm_h(ws.cell(header_row, c).value) or '')})

    start_row = header_row + 1
    meta_tokens = {'mandatory', 'optional', 'conditional', 'free text', 'dropdown', 'example', 'valid values', 'recommended'}
    for _ in range(5):
        if start_row > ws.max_row:
            break
        sku_v = ws.cell(start_row, sku_col).value
        row_sample = [str(ws.cell(start_row, c).value or '').strip().lower() for c in range(1, min(ws.max_column, 30) + 1)]
        meta_hits = sum(1 for rv in row_sample if any(mt in rv for mt in meta_tokens))
        if sku_v not in (None, '') or meta_hits >= 3:
            start_row += 1
        else:
            break

    index_allowed = {}
    if mp == 'Flipkart' and 'Index' in wb.sheetnames:
        ws_idx = wb['Index']
        for ic in range(1, min(ws_idx.max_column, 80) + 1):
            ih = _norm_h(ws_idx.cell(2, ic).value)
            if not ih:
                continue
            vals_list = []
            for ir in range(3, min(ws_idx.max_row, 300) + 1):
                iv = ws_idx.cell(ir, ic).value
                if iv not in (None, '') and str(iv).strip() not in vals_list:
                    vals_list.append(str(iv).strip())
            if vals_list:
                index_allowed[ih] = vals_list

    xls_writes = []

    def W(row, key, value, fill=None, font=None):
        c = fcol.get(key)
        if not c: return
        cell = ws.cell(row, c)
        final_val = None
        if value not in (None, ''):
            hdr_txt = str(ws.cell(header_row, c).value or '')
            opts = get_dropdown_options_for_column(ws, c)
            if not opts and index_allowed:
                opts = index_allowed.get(_norm_h(hdr_txt), [])
            if opts:
                final_val = smart_pick_dropdown_value(opts, desired=value, header_name=hdr_txt, cat=cat, gender=det_gen, ai_data=ctx.get('vision_results', {}).get(clean_style, {}))
            else:
                final_val = value
            cell.value = final_val
        if fill: cell.fill = fill
        if font: cell.font = font
        if final_val not in (None, '') or fill is not None:
            xls_writes.append((row, c, final_val, fill is not None))

    count, preview = 0, []
    sc_meas_all = ctx.get('size_chart_measurements') or {}
    year_desired = str(datetime.now().year)

    for raw_fld in ctx['folders']:
        clean_style = clean_sku_name(raw_fld)
        det_col = resolve_color(raw_fld, clean_style, ctx)
        cat, det_gen = resolve_category(clean_style, ctx, ws.title), resolve_gender(clean_style, ctx)
        color_family_val = map_to_standard_color_map(det_col)
        mat_val, sleeve_val = resolve_fabric(clean_style, cat, ctx), resolve_sleeve_length(clean_style, cat, ctx)
        if mp == 'Flipkart' and str(sleeve_val).lower() in ('short sleeve', 'half'):
            sleeve_val = 'Half Sleeve'
        fit_desired, occ_desired, season_desired = resolve_fit_type(clean_style, cat, ctx), resolve_occasion(clean_style, cat, ctx), resolve_season(clean_style, cat, ctx)
        w_dims = get_smart_weight_and_dims(cat)
        bullets_list, desc_text = build_freehand_bullets_and_desc(cat, ctx['brand'], det_gen, mat_val)
        if mp == 'Flipkart':
            kw_parts = [p.strip() for p in [f"{det_gen} {cat}".strip(), f"{det_col} {cat}".strip(), f"{ctx.get('brand', '')} {cat}".strip(), ctx.get('keywords', '').split(',')[0].strip() if ctx.get('keywords') else '', f"Casual {cat}".strip()] if p.strip()]
            gen_kw = "::".join(dict.fromkeys(kw_parts))[:200]
        else:
            gen_kw = re.sub(r'\s+', ' ', str(generate_generic_keywords_200(cat, det_col, ctx['keywords'], det_gen)).replace(';', ' ')).strip()
        urls = get_sku_img_urls(raw_fld, ctx, clean_style)
        sc_data = sc_meas_all.get(raw_fld) or sc_meas_all.get('default') or {}
        hsn_val, hsn_is_auto = resolve_hsn_with_flag(ctx.get('hsn'), cat, raw_fld)
        wt_col_hdr = str(ws.cell(header_row, fcol['weight']).value or '').lower() if fcol.get('weight') else ''
        wt_val = round(w_dims['item_wt'] / 1000.0, 3) if 'kg' in wt_col_hdr else w_dims['item_wt']
        gst_val = f"GST_{ctx['mp_gst']}" if (mp == 'Flipkart' and ctx.get('mp_gst') is not None) else ctx.get('mp_gst')
        fk_type_val = 'Polo Neck' if ('polo' in cat.lower() or 'polo' in clean_style.lower()) else 'Round Neck'
        fk_care_val = 'Regular Machine Wash' if mp == 'Flipkart' else 'Machine Wash'
        preview.append({'SKU': clean_style, 'Category': cat, 'Gender': det_gen, 'Color': det_col, 'Fit': fit_desired, 'Occasion': occ_desired, 'Season': f"{season_desired} ({year_desired})", 'HSN': f"{hsn_val} (Auto-Highlighted)" if hsn_is_auto else hsn_val, 'Weight (g)': w_dims['item_wt']})

        for sz in ctx['sizes']:
            clean_sz = clean_sku_name(sz)
            full_sku = f"{clean_style}-{clean_sz}"
            meas = resolve_complete_measurements_for_size(clean_sz, cat, sc_data, det_gen)
            r = start_row + count
            W(r, 'sku', full_sku)
            W(r, 'group_id', clean_style)
            W(r, 'style_code', clean_style)
            W(r, 'listing_status', 'ACTIVE')
            W(r, 'title', build_sc_title(ctx['brand'], cat, full_sku, ctx['keywords'], 150, det_gen))
            W(r, 'brand', ctx['brand'])
            W(r, 'type', fk_type_val)
            W(r, 'pack_of', 1)
            W(r, 'suitable_for', 'Western Wear')
            W(r, 'description', _limit_desc_200(desc_text))
            W(r, 'color', color_family_val)
            W(r, 'brand_color', det_col)
            W(r, 'size', clean_sz); W(r, 'fabric', mat_val); W(r, 'pattern', 'Solid')
            W(r, 'fit', fit_desired); W(r, 'occasion', occ_desired); W(r, 'country', 'India')
            W(r, 'season', season_desired); W(r, 'year', year_desired)
            if gst_val is not None: W(r, 'gst', gst_val)
            if ctx.get('quantity') is not None: W(r, 'inventory', ctx['quantity'])
            W(r, 'generic_kw', gen_kw); W(r, 'gender', det_gen); W(r, 'care', fk_care_val)
            W(r, 'sleeve', sleeve_val)
            W(r, 'hsn', hsn_val, fill=(HIGHLIGHT_FILL if hsn_is_auto else None), font=(HIGHLIGHT_FONT if hsn_is_auto else None))
            W(r, 'manufacturer', ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            W(r, 'packer', ctx.get('mfg') or None, fill=(HIGHLIGHT_FILL if not ctx.get('mfg') else None))
            W(r, 'chest', meas['chest']); W(r, 'waist', meas['waist'])
            W(r, 'hip', meas['hip']); W(r, 'shoulder', meas['shoulder'])
            W(r, 'length', meas['length']); W(r, 'inseam', meas['inseam'])
            W(r, 'weight', wt_val); W(r, 'pkg_l', w_dims['cm_l']); W(r, 'pkg_w', w_dims['cm_w']); W(r, 'pkg_h', w_dims['cm_h'])
            for bi, bc in enumerate(bullet_cols):
                if bi < len(bullets_list):
                    ws.cell(r, bc).value = bullets_list[bi]
                    xls_writes.append((r, bc, bullets_list[bi], False))
            for ii, ic in enumerate(img_cols):
                if ii < len(urls):
                    ws.cell(r, ic).value = urls[ii]
                    xls_writes.append((r, ic, urls[ii], False))
            if fcol.get('mrp'):
                cell = ws.cell(r, fcol['mrp'])
                if ctx['mrp']:
                    cell.value = ctx['mrp']
                    xls_writes.append((r, fcol['mrp'], ctx['mrp'], False))
                else:
                    cell.fill = mrp_fill; cell.font = mrp_font
                    xls_writes.append((r, fcol['mrp'], None, True))
            W(r, 'price', ctx['selling_price'] or None)
            count += 1

    if raw_bytes and raw_bytes[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        try:
            import xlutils.copy
            import xlwt
            rb = xlrd.open_workbook(file_contents=raw_bytes, formatting_info=True)
            wb_wt = xlutils.copy.copy(rb)
            sheet_idx = rb.sheet_names().index(ws.title)
            ws_wt = wb_wt.get_sheet(sheet_idx)
            normal_style = xlwt.easyxf("font: name Calibri, height 220;")
            yellow_style = xlwt.easyxf("pattern: pattern solid, fore_colour yellow; font: name Calibri, height 220;")
            for r_i, c_i, v_i, is_y in xls_writes:
                if v_i is not None or is_y:
                    ws_wt.write(r_i - 1, c_i - 1, "" if v_i is None else v_i, yellow_style if is_y else normal_style)
            output_xls = io.BytesIO()
            wb_wt.save(output_xls)
            output_xls.seek(0)
            return output_xls.getvalue(), preview, count
        except Exception:
            pass

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return output.getvalue(), preview, count
