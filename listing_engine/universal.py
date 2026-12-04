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


def _norm_attr(attr_str):
    """Attribute code ko normalize karta hai (e.g. 'product_type#1.value' -> 'product_type1.value')."""
    return re.sub(r'#', '', str(attr_str or '').strip().lower())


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
        hits = sum(1 for v in vals if any(k in v for k in [
            'vendor sku', 'sku', 'seller sku', 'product type', 'item name', 'brand name', 'title', 'mrp', 'size'
        ]))
        if hits > best_hits:
            best_hits = hits
            best_r = r

    attr_r = None
    if best_r + 1 <= ws.max_row:
        nxt_vals = [str(ws.cell(best_r + 1, c).value or '').strip().lower() for c in range(1, min(30, ws.max_column + 1))]
        if any('#' in v or '.value' in v for v in nxt_vals):
            attr_r = best_r + 1

    start_r = (attr_r or best_r) + 1
    while start_r <= ws.max_row:
        row_txt = " ".join(str(ws.cell(start_r, c).value or '').lower() for c in range(1, min(20, ws.max_column + 1)))
        if any(k in row_txt for k in [
            'mandatory', 'optional', 'required', 'conditionally required', 'free text', 'dropdown',
            'example', 'rtip_vendor_code', 'vendor_sku', 'product_type#', 'amzn4', 'cr0970004'
        ]):
            start_r += 1
        else:
            break
    return best_r, attr_r, start_r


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
                        extra_opts[_norm_attr(k)] = vals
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
                    extra_opts.setdefault('rtip_vendor_code1.value', codes)
    except Exception:
        pass
    return extra_opts


def extract_template_schema(wb):
    """Kisi bhi marketplace template (Dress, Shirt, Kurta, Saree, Electronics, etc.) se headers, attribute codes aur dropdowns dynamically nikalta hai."""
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

    # Row 5 / Requirement row detect karna (REQUIRED / CONDITIONALLY REQUIRED / OPTIONAL)
    req_row = None
    for rr in range(header_row + 1, start_row):
        r_vals = [str(target_ws.cell(rr, c).value or '').strip().upper() for c in range(1, min(30, target_ws.max_column + 1))]
        if any(x in r_vals for x in ('REQUIRED', 'OPTIONAL', 'CONDITIONALLY REQUIRED')):
            req_row = rr
            break

    # 'Dropdown Lists' / validation sheet se direct + multi-level cascading/nested lists map karna
    dropdown_lookup = {}
    nested_terminal_lookup = {}
    cascading_rules = []  # [(full_key_lower, opts)]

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
                    k_clean = _norm_attr(attr_key)
                    dropdown_lookup.setdefault(k_clean, []).extend(opts)
                    if ptd_prefix:
                        dropdown_lookup.setdefault(f"{ptd_prefix.lower()}{k_clean}", []).extend(opts)

                    # Multi-level cascading header (e.g. product_category1.value.19302200.product_subcategory1.value.19302220.recommended_browse_nodes1.value)
                    parts = k_clean.split('.')
                    if len(parts) >= 3:
                        cascading_rules.append((k_clean, opts))
                        term_2 = ".".join(parts[-2:])
                        nested_terminal_lookup.setdefault(term_2, []).extend(opts)
                        term_3 = ".".join(parts[-3:])
                        nested_terminal_lookup.setdefault(term_3, []).extend(opts)

    headers = {}
    attr_codes = {}
    req_status = {}
    col_dropdowns = {}

    for c in range(1, target_ws.max_column + 1):
        raw_h = str(target_ws.cell(header_row, c).value or '').strip()
        if not raw_h:
            continue
        clean_h = raw_h.splitlines()[0].strip()
        headers[c] = clean_h

        a_raw = str(target_ws.cell(attr_row, c).value or '').strip() if attr_row else ''
        attr_codes[c] = a_raw
        req_status[c] = str(target_ws.cell(req_row, c).value or '').strip().upper() if req_row else ''

        opts = get_dropdown_options_for_column(target_ws, c) or []
        if not opts and a_raw:
            a_norm = _norm_attr(a_raw)
            a_no_num = re.sub(r'\d+', '', a_norm)
            ptd = re.sub(r'^template[\s_\-]*', '', target_ws.title.strip(), flags=re.I).lower()

            if a_norm in dropdown_lookup:
                opts = list(dropdown_lookup[a_norm])
            elif f"{ptd}{a_norm}" in dropdown_lookup:
                opts = list(dropdown_lookup[f"{ptd}{a_norm}"])
            elif a_norm in nested_terminal_lookup:
                opts = list(nested_terminal_lookup[a_norm])
            elif a_no_num in injected_opts:
                opts = list(injected_opts[a_no_num])

        if opts:
            col_dropdowns[c] = list(dict.fromkeys(opts))

    return target_ws, header_row, attr_row, start_row, headers, attr_codes, req_status, col_dropdowns, cascading_rules


def _pick_dropship_from_dropdown(wb, target_ws, col_dropdowns, vendor_col_idx):
    """Template ke dropdown options me se hamesha 'Dropship' word wala exact option select karta hai."""
    candidates = list(col_dropdowns.get(vendor_col_idx, [])) if vendor_col_idx else []

    if not any("dropship" in str(x).lower() for x in candidates):
        for sname in wb.sheetnames:
            if sname == target_ws.title:
                continue
            ws_try = wb[sname]
            for vc in range(1, min(ws_try.max_column + 1, 260)):
                hdr_txt = " ".join(str(ws_try.cell(hr, vc).value or '').lower() for hr in range(1, min(5, ws_try.max_row + 1)))
                if 'vendor_code' in hdr_txt or 'vendor code' in hdr_txt:
                    for vr in range(2, min(ws_try.max_row + 1, 50)):
                        val = str(ws_try.cell(vr, vc).value or '').strip()
                        if val and 'vendor_code' not in val.lower() and val not in candidates:
                            candidates.append(val)

    for opt in candidates:
        if "dropship" in str(opt).lower():
            return str(opt).strip(), True
    for opt in candidates:
        if "rcclu" in str(opt).lower():
            return str(opt).strip(), True
    return "", False


def enforce_strict_dropdown(val, options):
    """Strict dropdown matcher: kisi bhi cell me agar dropdown hai to sirf exact dropdown value hi return karega."""
    if not options:
        return val
    str_opts = [str(o).strip() for o in options if str(o).strip()]
    if not str_opts:
        return ""
    v_str = str(val or '').strip()
    if not v_str:
        return ""
    for o in str_opts:
        if o.lower() == v_str.lower():
            return o
    v_low = v_str.lower()
    for o in str_opts:
        o_low = o.lower()
        o_no_code = re.sub(r'^\d+\s+', '', o_low).strip()
        o_no_paren = re.sub(r'\s*\([^)]*\)', '', o_low).strip()
        if v_low == o_no_code or v_low == o_no_paren or v_low in o_low or o_low in v_low:
            return o
    close = difflib.get_close_matches(v_str, str_opts, n=1, cutoff=0.45)
    if close:
        return close[0]
    if len(str_opts) == 1:
        return str_opts[0]
    return ""


def _pick_strict_from_dropdown(val, options, header_name=""):
    if not options:
        return val
    exact_or_strict = enforce_strict_dropdown(val, options)
    if exact_or_strict and exact_or_strict in options:
        return exact_or_strict
    picked = smart_pick_dropdown_value(options, desired=val, header_name=header_name)
    if picked and picked in options:
        return picked
    return exact_or_strict


def derive_model_group(sku_str, d_no="", color_str=""):
    """Agar source sheet me D. No. / Design No. hai to seedha wahi le, warna SKU se size aur color hata kar model group banaye."""
    if d_no and str(d_no).strip():
        return str(d_no).strip()
    clean = re.sub(r'-(XXS|XS|S|M|L|XL|XXL|2XL|3XL|4XL|5XL|FREE\s*SIZE|\d{2})$', '', sku_str.strip(), flags=re.I)
    if color_str and str(color_str).strip():
        c_esc = re.escape(str(color_str).strip())
        clean = re.sub(rf'[-_\s]+{c_esc}$', '', clean, flags=re.I).strip('-_ ')
    return clean or sku_str.strip()


def parse_master_listing_excel(master_bytes):
    """Kisi bhi format ki source/master Excel sheet (chahe headers kisi bhi row/column me ho) se SKUs, saari available details aur embedded photos extract karta hai."""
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
    for r in range(1, min(20, ws.max_row + 1)):
        row_vals = {c: str(ws.cell(r, c).value or '').strip().lower() for c in range(1, ws.max_column + 1)}
        if any(k in v for v in row_vals.values() for k in ('sku', 'style code', 'design', 'd. no', 'product name')):
            hdr_row = r
            for c, v in row_vals.items():
                if v:
                    col_map[c] = v
            break

    # Har source column ka header name store karein taaki koi bhi extra column (neck, length, occasion, fit, etc.) miss na ho
    def _find_col(*keys):
        for k in keys:
            for c_idx, h_txt in col_map.items():
                if k == h_txt or k in h_txt:
                    return c_idx
        return None

    c_dno = _find_col('d. no', 'd.no', 'design', 'model', 'style code')
    c_sku = _find_col('sku', 'seller sku', 'vendor sku')
    c_size = _find_col('size')

    items = []
    last_base_sku = ""
    last_img_bytes = None
    last_meta = {}
    last_raw_row = {}

    known_sizes = {'XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL', '2XL', '3XL', '4XL', '5XL', 'FREE SIZE', 'FS'}

    for r in range(hdr_row + 1, ws.max_row + 1):
        raw_sku = str(ws.cell(r, c_sku).value or '').strip() if c_sku else ''
        raw_size = str(ws.cell(r, c_size).value or '').strip() if c_size else ''

        # Check if row has any meaningful data at all
        row_non_empty = {c: ws.cell(r, c).value for c in col_map if ws.cell(r, c).value not in (None, '')}
        if not row_non_empty and r not in row_images:
            continue

        # Naya product block start hone par (jab D. No. ya naya SKU aaye) purana image/meta reset/update karein
        is_new_group = False
        if c_dno and ws.cell(r, c_dno).value not in (None, ''):
            is_new_group = True
        elif raw_sku:
            parts = raw_sku.split('-')
            base_cand = "-".join(parts[:-1]) if (len(parts) > 1 and parts[-1].upper() in known_sizes) else raw_sku
            if base_cand != last_base_sku:
                is_new_group = True

        if is_new_group:
            if r in row_images:
                last_img_bytes = row_images[r]
            else:
                # Check nearby rows (+/- 1) for anchored image
                last_img_bytes = row_images.get(r + 1) or row_images.get(r - 1)
            last_raw_row = {}
        elif r in row_images:
            last_img_bytes = row_images[r]

        # Har source column ki value carry-forward karein (kyunki master sheet me merged/grouped rows me sirf pehli row me fabric/color/category likha hota hai)
        for c_idx, h_txt in col_map.items():
            if c_idx in (c_sku, c_size):
                continue
            val = ws.cell(r, c_idx).value
            if val not in (None, ''):
                last_raw_row[h_txt] = str(val).strip()

        def _meta_val(*keys):
            for k in keys:
                for h_txt, v in last_raw_row.items():
                    if k == h_txt or k in h_txt:
                        return v
            return ""

        last_meta = {
            "d_no": _meta_val('d. no', 'd.no', 'design', 'model', 'style code'),
            "category": _meta_val('category', 'product type', 'sub category'),
            "color": _meta_val('color', 'colour'),
            "fabric": _meta_val('fabric', 'material'),
            "pattern": _meta_val('pattern', 'print'),
            "sleeve": _meta_val('sleeve'),
            "neck": _meta_val('neck', 'collar'),
            "length": _meta_val('length'),
            "occasion": _meta_val('occasion'),
            "fit": _meta_val('fit', 'silhouette'),
            "num_items": _meta_val('number of item', 'no of item', 'pack', 'qty'),
            "tp": _meta_val('tp', 'transfer price', 'cost'),
            "asp": _meta_val('asp', 'selling price', 'mrp', 'price'),
            "all_fields": dict(last_raw_row)
        }

        if not raw_sku and not raw_size:
            continue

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

        model_group = derive_model_group(full_sku, last_meta.get('d_no', ''), last_meta.get('color', ''))

        items.append({
            "sku": full_sku,
            "base_sku": last_base_sku,
            "size": size_val,
            "model_group": model_group,
            "image_bytes": last_img_bytes,
            "meta": dict(last_meta)
        })

    return items


def _is_ignored_attribute(h_name, attr_code=""):
    """Attribute code aur header label ke basis par un columns ko filter karta hai jinhe blank rakhna chahiye."""
    hl = h_name.lower()
    al = _norm_attr(attr_code)

    # Multi-value secondary slots (#2, #3, #4, #5...) ko skip karein (bullet_point ko chhodkar)
    if any(f"{i}.value" in al or f".style{i}." in al or f".neck_style{i}." in al or f".type{i}." in al for i in range(2, 10)):
        if "bullet_point" not in al:
            return True

    skip_terms = [
        'title_differentiation', 'item highlight',
        'media_location', 'image url', 'swatch',
        'merchant_suggested_asin', 'suggested_asin',
        'external_product_id', 'external product id',
        'parentage_level', 'parentage', 'parent_sku', 'parent sku',
        'child_relationship_type', 'variation_theme',
        'regulatory_compliance', 'compliance_', 'ghs_chemical', 'gpsr_', 'dsa_responsible',
        'league_name', 'team_name', 'athlete', 'sport_type', 'decade',
        'ultraviolet_protection', 'buyer_age_restriction', 'ships_globally', 'customizable',
        'animal_theme', 'subject_character', 'size_to', 'collection_item',
        'import_designation', 'back1.style', 'back_style', 'embellishment_feature',
        'theme1.value', 'holiday_type', 'life_event', 'product_site_launch_date',
        'included_components', 'lining_description', 'strap_type',
        'chest1.size', 'waist1.size', 'shoulder_to_bottom_hem_length'
    ]
    return any(t in hl or t in al for t in skip_terms)


def _is_battery_attribute(h_name, attr_code=""):
    hl = h_name.lower()
    al = _norm_attr(attr_code)
    battery_terms = [
        'battery', 'batteries', 'lithium', 'num_batteries', 'contains_battery',
        'is_battery_', 'has_replaceable_battery', 'has_less_than_30_percent',
        'has_multiple_battery', 'battery_installation'
    ]
    return any(t in hl or t in al for t in battery_terms)


def _classify_column_role(h_name, attr_code):
    """Kisi bhi marketplace template ke column ka exact semantic role detect karta hai (zero column-letter hardcoding)."""
    hl = h_name.lower().strip()
    al = _norm_attr(attr_code)

    if 'rtip_vendor_code' in al or hl == 'vendor code':
        return 'VENDOR_CODE'
    if 'vendor_sku' in al or 'seller_sku' in al or hl in ('vendor sku', 'seller sku', 'sku'):
        return 'SKU'
    if 'product_type' in al or hl == 'product type':
        return 'PRODUCT_TYPE'
    if 'item_name' in al or hl in ('item name', 'product title', 'title'):
        return 'ITEM_NAME'
    if al == 'brand1.value' or hl == 'brand name':
        return 'BRAND'
    if 'model_number' in al or 'part_number' in al or hl in ('model number', 'part number'):
        return 'MODEL_OR_PART_NUMBER'
    if 'model_name' in al or hl == 'model name':
        return 'MODEL_NAME'
    if any(k in al for k in ('manufacturer1.value', 'manufacturer_contact_information', 'importer_contact_information', 'packer_contact_information')):
        return 'MFG_CONTACT'
    if 'number_of_items' in al or al == 'unit_count1.value':
        return 'ITEM_COUNT'
    if al == 'unit_count1.type.value':
        return 'UNIT_COUNT_TYPE'
    if 'earliest_shipping_date' in al:
        return 'SHIPPING_DATE'
    if al.endswith('dimensions1.length.value') and ('item_dimensions' in al or 'item_package_dimensions' in al):
        return 'DIM_LENGTH'
    if al.endswith('dimensions1.width.value') and ('item_dimensions' in al or 'item_package_dimensions' in al):
        return 'DIM_WIDTH'
    if al.endswith('dimensions1.height.value') and ('item_dimensions' in al or 'item_package_dimensions' in al):
        return 'DIM_HEIGHT'
    if ('item_dimensions1.' in al or 'item_package_dimensions1.' in al) and al.endswith('.unit'):
        return 'DIM_UNIT'
    if 'order_aggregate_type' in al:
        return 'ORDER_AGGREGATE'
    if 'items_per_inner_pack' in al:
        return 'INNER_PACK'
    if 'country_of_origin' in al:
        return 'COUNTRY_OF_ORIGIN'
    if al.endswith('.size') and 'size_to' not in al:
        return 'SIZE_VALUE'
    if 'size_system' in al:
        return 'SIZE_SYSTEM'
    if 'size_class' in al:
        return 'SIZE_CLASS'
    if 'body_type' in al:
        return 'SIZE_BODY_TYPE'
    if 'fabric_type' in al or hl == 'fabric type':
        return 'FABRIC_TYPE'
    if 'item_type_name' in al or hl == 'item type name':
        return 'ITEM_TYPE_NAME'
    if al == 'color1.value' or hl == 'color':
        return 'COLOR_VALUE'
    if 'color1.standardized_values' in al or hl == 'color map':
        return 'COLOR_MAP'
    if 'external_product_information1.entity' in al:
        return 'HSN_ENTITY'
    if 'external_product_information1.value' in al:
        return 'HSN_VALUE'
    if 'number_of_pockets' in al or 'pocket_description' in al:
        return 'POCKET_FIELD'
    if 'maximum_retail_price' in al or 'list_price1.value_with_tax' in al or 'mrp' in hl:
        return 'MRP'
    if 'item_weight1.value' in al:
        return 'ITEM_WEIGHT'
    if 'item_package_weight1.value' in al:
        return 'PKG_WEIGHT'
    if 'item_weight1.unit' in al or 'item_package_weight1.unit' in al:
        return 'WEIGHT_UNIT'
    if 'batteries_required' in al or 'batteries_included' in al:
        return 'BATTERIES_BOOL'
    return 'AI_DYNAMIC'


def ask_gemini_for_master_item(item, headers, attr_codes, req_status, col_dropdowns, user_ctx, single_brand_val, template_ptd):
    api_key = _get_gemini_key()
    if not api_key:
        raise ValueError("Gemini API Key missing hai! Secrets ya Quick API Keys Setup me GEMINI_API_KEY dalein.")

    # Sirf AI_DYNAMIC aur PRODUCT_TYPE columns Gemini ko bhejein (har column ko uske exact Attribute Code / Header se identify karein)
    schema_lines = []
    prompt_key_to_col = {}

    for c, h_name in headers.items():
        a_code = attr_codes.get(c, "")
        if _is_ignored_attribute(h_name, a_code) or _is_battery_attribute(h_name, a_code):
            continue

        role = _classify_column_role(h_name, a_code)
        if role not in ('AI_DYNAMIC', 'PRODUCT_TYPE', 'ITEM_NAME', 'FABRIC_TYPE', 'ITEM_TYPE_NAME',
                        'COLOR_MAP', 'HSN_VALUE', 'POCKET_FIELD', 'ITEM_WEIGHT', 'PKG_WEIGHT', 'ITEM_COUNT'):
            continue

        # Unique semantic key (Attribute code preferred, fallback header name)
        sem_key = a_code if a_code else f"{h_name}_{c}"
        prompt_key_to_col[sem_key] = c

        req_tag = f" [{req_status.get(c)}]" if req_status.get(c) in ('REQUIRED', 'CONDITIONALLY REQUIRED') else ""
        opts = col_dropdowns.get(c, [])
        if opts:
            sample_opts = opts[:120]
            schema_lines.append(f'- "{sem_key}" ({h_name}{req_tag}): STRICTLY CHOOSE ONE FROM {json.dumps(sample_opts, ensure_ascii=False)}')
        else:
            schema_lines.append(f'- "{sem_key}" ({h_name}{req_tag}): Free text / number')

    brand_for_title = single_brand_val or user_ctx.get('brand') or "Asmeriyo"
    meta = item.get("meta", {})
    all_src_fields = json.dumps(meta.get("all_fields", {}), ensure_ascii=False)

    prompt = f"""
You are an expert Indian e-commerce cataloger. Inspect the attached product image and all source sheet details to fill the marketplace template attributes accurately.

Target Template Product Type Hint: "{template_ptd}"
Source Sheet Product Details:
- Full SKU: "{item['sku']}"
- Size: "{item['size']}"
- Model / Design Group: "{item['model_group']}"
- All Source Columns: {all_src_fields}
- Brand Name for Title: "{brand_for_title}"
- User Inputs -> MRP: "{user_ctx.get('mrp', '')}", HSN: "{user_ctx.get('hsn', '')}"

CRITICAL RULES:
1. Return ONLY a valid JSON object where keys are the exact attribute keys (`"..."`) listed below.
2. **CATEGORY & PRODUCT TYPE ACCURACY**:
   - Identify the exact garment/product shown in the image and template (`"{template_ptd}"`, e.g., Dress, Shirt, Kurta, Saree, Top, Jeans, etc.).
   - NEVER assume "Shirt" unless the product is actually a shirt! For example, if it is a Dress, every field (`product_type`, `item_name`, `product_category`, `product_subcategory`, `recommended_browse_nodes`, `item_type_name`, `style`, `bullet_point`, `rtip_product_description`, `generic_keyword`) MUST describe that exact Dress!
3. **STRICT DROPDOWN RULE**:
   - Whenever a field says `STRICTLY CHOOSE ONE FROM [...]`, return an EXACT string copied character-for-character from that list (including leading numeric codes like `"2200 Women's Dresses & Jumpsuits"` or `"2220 Women's Dresses"`).
4. **TITLE (`item_name#1.value`)**:
   - Write a clean, SEO-rich Indian e-commerce title matching the ACTUAL product in the image (e.g. `{brand_for_title} Women's Sky Blue Solid Polo Collar Half Sleeve Bodycon Mini Dress | Casual Western Wear ({item['sku']})`), adapting color, pattern, neck/collar, sleeve, silhouette/fit, length, and actual product category to match the image, and ALWAYS ending with `({item['sku']})`.
5. **POCKETS (`pocket_description`, `number_of_pockets`)**:
   - ONLY fill pocket fields if pockets are clearly visible and applicable on the garment in the image. If no pockets are visible, return `""`.
6. **ITEM COUNT (`number_of_items`, `unit_count`)**:
   - Set to `"1"` for a single item, or the exact pack count if the image/source shows a multi-pack.
7. **WEIGHTS (`item_weight`, `item_package_weight`)**:
   - Numeric grams only, NEVER exceeding `450` (keep between `220` and `380`).
8. **HSN CODE (`external_product_information#1.value`)**:
   - Provide the accurate 8-digit Indian GST HSN code for the actual garment (e.g., `62044390` / `62044290` for women's dresses, `62063000` for shirts/blouses).

Template Fields to Fill:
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

    raw_resp = _call_gemini_generate(api_key, payload)
    # Map semantic keys back to column indices
    col_values = {}
    for sem_k, val in raw_resp.items():
        if sem_k in prompt_key_to_col:
            col_values[prompt_key_to_col[sem_k]] = val
    return col_values


def _clamp_weight_max_450(val, default_w="300"):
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


def _resolve_cascading_dropdown(col_idx, attr_code, filled_attrs, cascading_rules, default_opts):
    """Agar kisi column (jaise recommended_browse_nodes#1.value) ka dropdown selected product_category aur product_subcategory par depend karta hai to exact cascading option pick karta hai."""
    a_norm = _norm_attr(attr_code)
    if not a_norm or not cascading_rules:
        return default_opts

    # Extract selected numeric category/subcategory codes (e.g. '2200' -> '19302200', '2220' -> '19302220')
    selected_codes = []
    for k_attr, v_val in filled_attrs.items():
        if any(x in k_attr for x in ('product_category', 'product_subcategory')) and v_val:
            m_num = re.match(r'^(\d{4})\b', str(v_val).strip())
            if m_num:
                selected_codes.append(m_num.group(1))

    matched_opts = []
    for rule_key, opts in cascading_rules:
        if rule_key.endswith(a_norm):
            if selected_codes and all(code in rule_key for code in selected_codes):
                matched_opts.extend(opts)

    if matched_opts:
        return list(dict.fromkeys(matched_opts))
    return default_opts


def run_universal(tpl_file, ctx):
    """Main entry point called by 1_Listing_Tool.py when 'Universal' is selected."""
    wb = load_workbook_clean(tpl_file, tpl_file.name)
    ws, header_row, attr_row, start_row, headers, attr_codes, req_status, col_dropdowns, cascading_rules = extract_template_schema(wb)

    template_ptd = re.sub(r'^template[\s_\-]*', '', ws.title.strip(), flags=re.I).strip() or "GARMENT"
    master_file = ctx.get('master_excel_file')

    # =========================================================================
    # MODE 1: MASTER EXCEL + ANY MARKETPLACE TEMPLATE (100% Attribute-Driven)
    # =========================================================================
    if master_file is not None:
        master_file.seek(0)
        items = parse_master_listing_excel(master_file.getvalue())
        if not items:
            raise ValueError("Source Excel file me koi valid SKU ya Size data nahi mila.")

        max_col_idx = max(headers.keys()) if headers else ws.max_column
        no_fill = PatternFill(fill_type=None)
        if ws.max_row >= start_row:
            for old_r in range(start_row, ws.max_row + 1):
                for old_c in range(1, max_col_idx + 1):
                    cell = ws.cell(old_r, old_c)
                    cell.value = None
                    cell.fill = no_fill

        # Dynamically locate Vendor Code & Brand columns by attribute/header
        vendor_col_idx = None
        brand_col_idx = None
        for c_idx, h_txt in headers.items():
            role = _classify_column_role(h_txt, attr_codes.get(c_idx, ""))
            if role == 'VENDOR_CODE':
                vendor_col_idx = c_idx
            elif role == 'BRAND':
                brand_col_idx = c_idx

        dropship_val, dropship_found = _pick_dropship_from_dropdown(wb, ws, col_dropdowns, vendor_col_idx)

        brand_opts = [o for o in col_dropdowns.get(brand_col_idx, []) if o.strip()] if brand_col_idx else []
        unique_brand_names = {}
        for b in brand_opts:
            unique_brand_names.setdefault(b.strip().lower(), b.strip())
        single_brand_val = list(unique_brand_names.values())[0] if len(unique_brand_names) == 1 else (
            str(ctx.get('brand') or '').strip() or None
        )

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
                ai_cache[cache_key] = ask_gemini_for_master_item(
                    it, headers, attr_codes, req_status, col_dropdowns, ctx, single_brand_val, template_ptd
                )

            ai_col_data = ai_cache[cache_key]
            row_preview = {"Sheet": ws.title, "SKU": it["sku"], "Model": it["model_group"], "Size": it["size"]}
            red_highlight_cols = set()
            soft_blue_cols = set()

            # Synced item count across number_of_items & unit_count
            raw_items_cnt = it["meta"].get("num_items") or "1"
            for c_idx, v_ai in ai_col_data.items():
                if _classify_column_role(headers[c_idx], attr_codes.get(c_idx, "")) == 'ITEM_COUNT' and v_ai:
                    raw_items_cnt = v_ai
                    break
            synced_item_count = _parse_item_count(raw_items_cnt, "1")

            # First pass: compute raw values per column
            row_vals = {}
            for c, h_name in headers.items():
                a_code = attr_codes.get(c, "")
                if _is_ignored_attribute(h_name, a_code) or _is_battery_attribute(h_name, a_code):
                    continue

                role = _classify_column_role(h_name, a_code)
                val = ""

                if role == 'VENDOR_CODE':
                    val = dropship_val
                    if not dropship_found:
                        red_highlight_cols.add(c)
                elif role == 'SKU':
                    val = it["sku"]
                elif role == 'BRAND':
                    val = single_brand_val or ""
                elif role == 'MODEL_OR_PART_NUMBER':
                    val = it["sku"]
                elif role == 'MODEL_NAME':
                    val = it["model_group"]
                    red_highlight_cols.add(c)
                elif role == 'MFG_CONTACT':
                    val = mfg_info_val
                    red_highlight_cols.add(c)
                elif role == 'ITEM_COUNT':
                    val = synced_item_count
                elif role == 'UNIT_COUNT_TYPE':
                    val = "count"
                elif role == 'SHIPPING_DATE':
                    val = today_yyyymmdd
                    red_highlight_cols.add(c)
                elif role == 'DIM_LENGTH':
                    val = "10"
                elif role == 'DIM_WIDTH':
                    val = "8"
                elif role == 'DIM_HEIGHT':
                    val = "1.3"
                elif role == 'DIM_UNIT':
                    val = "Inches"
                elif role == 'ORDER_AGGREGATE':
                    val = "Each"
                elif role == 'INNER_PACK':
                    val = 1
                elif role == 'COUNTRY_OF_ORIGIN':
                    val = "India"
                elif role == 'SIZE_VALUE':
                    val = it["size"]
                elif role == 'SIZE_SYSTEM':
                    val = "IN"
                elif role == 'SIZE_CLASS':
                    val = "Numeric" if str(it["size"]).strip().isdigit() else "Alpha"
                elif role == 'SIZE_BODY_TYPE':
                    val = "Regular"
                elif role == 'COLOR_VALUE':
                    val = it["meta"].get("color") or ai_col_data.get(c, "")
                elif role == 'COLOR_MAP':
                    val = ai_col_data.get(c, "") or it["meta"].get("color", "")
                elif role == 'HSN_ENTITY':
                    val = "HSN Code"
                elif role == 'HSN_VALUE':
                    val = str(ctx.get('hsn') or '').strip() or str(ai_col_data.get(c, "")).strip()
                    if val:
                        red_highlight_cols.add(c)
                elif role == 'MRP':
                    val = str(ctx.get('mrp') or '').strip() or str(it["meta"].get("asp") or ai_col_data.get(c, "")).strip()
                    if val:
                        red_highlight_cols.add(c)
                elif role == 'ITEM_WEIGHT':
                    val = _clamp_weight_max_450(ai_col_data.get(c, ""), "260")
                elif role == 'PKG_WEIGHT':
                    val = _clamp_weight_max_450(ai_col_data.get(c, ""), "320")
                elif role == 'WEIGHT_UNIT':
                    val = "Grams"
                else:
                    val = ai_col_data.get(c, "")

                    if role == 'ITEM_NAME' and val:
                        val = re.sub(r'\([^)]+\)\s*$', f"({it['sku']})", str(val).strip())
                        if f"({it['sku']})" not in val:
                            val = f"{val} ({it['sku']})"
                    elif role == 'FABRIC_TYPE':
                        if it["meta"].get("fabric"):
                            val = it["meta"]["fabric"]
                        soft_blue_cols.add(c)
                    elif role == 'ITEM_TYPE_NAME':
                        soft_blue_cols.add(c)
                    elif role == 'POCKET_FIELD':
                        if 'number_of_pockets' in _norm_attr(a_code):
                            p_nums = re.findall(r'\d+', str(val or ''))
                            val = int(p_nums[0]) if (p_nums and int(p_nums[0]) > 0) else ""
                        else:
                            val = str(val or '').strip()

                row_vals[c] = val

            # Second pass: Strict dropdown matching (including cascading category -> subcategory -> browse_node resolution)
            filled_attrs = {_norm_attr(attr_codes.get(c, "")): v for c, v in row_vals.items() if v not in (None, '')}
            for c, val in list(row_vals.items()):
                if c == vendor_col_idx or val in (None, ''):
                    continue
                if c in col_dropdowns:
                    opts = _resolve_cascading_dropdown(
                        c, attr_codes.get(c, ""), filled_attrs, cascading_rules, col_dropdowns[c]
                    )
                    matched = _pick_strict_from_dropdown(val, opts, header_name=headers[c])
                    row_vals[c] = matched
                    filled_attrs[_norm_attr(attr_codes.get(c, ""))] = matched

            # Third pass: Clean orphan *.unit / *.entity fields if their paired *.value is blank
            for c, val in list(row_vals.items()):
                a_norm = _norm_attr(attr_codes.get(c, ""))
                if a_norm.endswith('.unit') or a_norm.endswith('.entity'):
                    base_prefix = a_norm.rsplit('.', 1)[0]
                    paired_val = filled_attrs.get(f"{base_prefix}.value", "")
                    if paired_val in (None, ''):
                        row_vals[c] = ""

            # Write to worksheet
            for c, val in row_vals.items():
                if val not in (None, ''):
                    ws.cell(curr_r, c).value = val
                    if len(row_preview) < 9:
                        col_let = get_column_letter(c)
                        row_preview[f"{col_let}:{headers[c]}"] = str(val)[:55]

            if highlight_groups:
                grp_fill = model_fill_map[it["model_group"]]
                for c_idx in range(1, max_col_idx + 1):
                    ws.cell(curr_r, c_idx).fill = grp_fill

            for sb_c in soft_blue_cols:
                if sb_c <= max_col_idx and row_vals.get(sb_c) not in (None, ''):
                    ws.cell(curr_r, sb_c).fill = SOFT_BLUE_ACCENT_FILL

            for rc in red_highlight_cols:
                if rc <= max_col_idx:
                    ws.cell(curr_r, rc).fill = RED_CHECK_FILL
                    ws.cell(curr_r, rc).font = RED_CHECK_FONT

            if not single_brand_val and brand_col_idx and brand_col_idx <= max_col_idx:
                ws.cell(curr_r, brand_col_idx).value = None
                ws.cell(curr_r, brand_col_idx).fill = HIGHLIGHT_FILL

            preview_rows.append(row_preview)
            curr_r += 1

        out = io.BytesIO()
        wb.save(out)
        total_added = curr_r - start_row
        return out.getvalue(), preview_rows, total_added, ws.title

    # =========================================================================
    # MODE 2: EXISTING ZIP/FOLDER + IMAGES MODE (Attribute & Dropdown Safe)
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

        dummy_item = {
            "sku": clean_fld,
            "base_sku": clean_fld,
            "size": sizes[0],
            "model_group": clean_fld,
            "image_bytes": first_img_bytes,
            "meta": {"all_fields": {"Folder": fld, "Keywords": ctx.get('keywords', '')}}
        }
        ai_col_data = ask_gemini_for_master_item(
            dummy_item, headers, attr_codes, req_status, col_dropdowns, ctx, ctx.get('brand'), template_ptd
        )

        for sz in sizes:
            full_sku = f"{clean_fld}-{sz}"
            row_preview = {"SKU": full_sku, "Size": sz}
            for c, h_name in headers.items():
                a_code = attr_codes.get(c, "")
                if _is_ignored_attribute(h_name, a_code) or _is_battery_attribute(h_name, a_code):
                    continue
                role = _classify_column_role(h_name, a_code)
                val = ai_col_data.get(c, "")
                if role == 'SKU':
                    val = full_sku
                elif role == 'SIZE_VALUE':
                    val = sz

                if c in col_dropdowns and val not in (None, ''):
                    val = _pick_strict_from_dropdown(val, col_dropdowns[c], header_name=h_name)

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
