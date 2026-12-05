import streamlit as st
import os, sys, traceback

# Ensure root folder is in sys.path so `listing_engine` imports reliably from `pages/`
_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

from listing_engine.common_utils import (
    _get_all_imgbb_keys, get_imgbb_quota_status, get_runtime_keys,
    get_img_cache, sync_thread_errors, clear_imgbb_exhaustion,
    mark_imgbb_key_active, parse_product_zip, clean_sku_name,
    batch_upload_listing_images, show_upload_issue_popup,
    run_vision_detection, load_workbook_clean,
    pl_clean_sku_name, pl_multi_ai_vision_detect,
    extract_all_size_charts_universal, _mime_for
)
from listing_engine.ajio import (
    pl_read_and_analyze_template, pl_run_perfect_ajio_listing
)
from listing_engine.amazon_vc import run_vendor_central
from listing_engine.amazon_sc import run_seller_central, convert_vc_to_sc
from listing_engine.meesho import analyze_meesho_template, run_meesho
from listing_engine.myntra import run_myntra
from listing_engine.flipkart import run_generic_marketplace
from listing_engine.universal import run_universal

st.set_page_config(page_title="Multi-Marketplace Auto Listing Generator", layout="wide")
st.title("📦 Multi-Marketplace Auto Listing Generator")
st.caption("Ajio | Amazon VC | VC➜SC | Amazon SC | Flipkart | Meesho | Myntra | Universal + 🤖 AI Vision, Smart Size Chart & HSN Auto-Highlight")

_keys_cfg = get_runtime_keys()
IMGBB_API_KEY = _keys_cfg["IMGBB_API_KEY"]
GEMINI_API_KEY = _keys_cfg["GEMINI_API_KEY"]
NVIDIA_API_KEY = _keys_cfg["NVIDIA_API_KEY"]
GROQ_API_KEY = _keys_cfg["GROQ_API_KEY"]

MP_LIST = ["Ajio", "Amazon - Vendor Central", "Convert: Vendor Central ➜ Seller Central", "Amazon - Seller Central", "Flipkart", "Meesho", "Myntra", "Universal"]
if st.session_state.get("pl_mp_sel", "Ajio") == "Ajio":
    col_m1, col_m2 = st.columns([2, 1])
    with col_m1: marketplace = st.selectbox("Marketplace Chunein:", MP_LIST, key="pl_mp_sel")
    with col_m2: default_td = st.number_input("TD / Default Margin (%) [Ajio ke liye]:", min_value=0, max_value=100, value=50)
else:
    marketplace = st.selectbox("Marketplace Chunein:", MP_LIST, key="pl_mp_sel")
    default_td = 50
    if marketplace == "Ajio": st.rerun()

st.divider()
CONVERT_MODE = marketplace.startswith("Convert:")

with st.sidebar:
    st.write("### ⚙️ ImgBB CDN & Quota Monitor")
    q_status = get_imgbb_quota_status()
    if q_status["total_keys"] == 0:
        st.error("🚨 **Koi ImgBB Key Nahi Mili!** `secrets.toml` me `IMGBB_KEYS` dalein ya niche paste karein.")
    elif q_status["all_exhausted"]:
        st.error(f"🚨 **ImgBB Upload Limit Reached!**\n* **Agla Upload Time:** Lagbhag **{q_status['reset_time_str']}** ({q_status['remaining_min']} min baad)\n* **Solution:** Niche nayi free ImgBB key dalein.")
    elif q_status["exhausted_keys_count"] > 0:
        st.warning(f"ℹ️ {q_status['exhausted_keys_count']} key rate-limited hai, lekin **{q_status['active_keys_count']}/{q_status['total_keys']} backup key(s)** active hain.")
    else:
        st.success(f"🟢 **ImgBB Active:** Sabhi {q_status['total_keys']} keys available hain.")

    st.caption("🔑 **Instant Key Override (Bina Wait Kiye Upload Ke Liye):**")
    sb_imgbb = st.text_input("Nayi ImgBB Key paste karein:", value="", placeholder="Paste new API key here...", key="ui_set_imgbb_sidebar")
    if sb_imgbb.strip():
        st.session_state["ui_set_imgbb"] = sb_imgbb.strip()
        mark_imgbb_key_active(sb_imgbb.strip())
        st.success("✅ Nayi ImgBB key active hai!")
    if st.button("🔄 Check & Reset Quota Now"):
        clear_imgbb_exhaustion()
        st.rerun()

_api_errors = sync_thread_errors()

_has_any_imgbb = len(_get_all_imgbb_keys()) > 0
_missing_keys = [
    n for n, v in [
        ("IMGBB_KEYS / IMGBB_API_KEY", _has_any_imgbb),
        ("GEMINI_API_KEY", GEMINI_API_KEY),
        ("NVIDIA_API_KEY", NVIDIA_API_KEY),
        ("GROQ_API_KEY", GROQ_API_KEY),
    ] if not v
]

if _missing_keys and not CONVERT_MODE:
    st.warning("⚠️ Ye keys `secrets.toml` / environment me nahi mili: **" + ", ".join(_missing_keys) + "**. Missing provider skip hogi.")
    with st.expander("🔑 Quick API Keys Setup (Yahan direct paste karein ya Streamlit Cloud Secrets me dalein)", expanded=False):
        st.info("💡 **Streamlit Cloud par Permanent Setup:** Dashboard me App Settings (⚙️) ➔ **Secrets** me jaakar keys paste karein.")
        st.markdown("**Ya fir temporary session ke liye yahan paste karke save karein:**")
        col_k1, col_k2 = st.columns(2)
        with col_k1:
            ui_imgbb = st.text_input("IMGBB_API_KEY:", value=IMGBB_API_KEY, type="password", key="ui_set_imgbb")
            ui_gemini = st.text_input("GEMINI_API_KEY:", value=GEMINI_API_KEY, type="password", key="ui_set_gemini")
        with col_k2:
            ui_nvidia = st.text_input("NVIDIA_API_KEY:", value=NVIDIA_API_KEY, type="password", key="ui_set_nvidia")
            ui_groq = st.text_input("GROQ_API_KEY:", value=GROQ_API_KEY, type="password", key="ui_set_groq")
        if st.button("💾 Save Keys for this Session"):
            ov = st.session_state.setdefault("api_keys_override", {})
            if ui_imgbb: ov["IMGBB_API_KEY"] = ui_imgbb.strip()
            if ui_gemini: ov["GEMINI_API_KEY"] = ui_gemini.strip()
            if ui_nvidia: ov["NVIDIA_API_KEY"] = ui_nvidia.strip()
            if ui_groq: ov["GROQ_API_KEY"] = ui_groq.strip()
            st.success("✅ Keys saved in session! Reloading...")
            st.rerun()

if _api_errors:
    with st.expander("🔧 API diagnostics (last request errors)", expanded=False):
        for _provider, _err in _api_errors.items():
            st.error(f"{_provider}: {_err}")

img_cache = get_img_cache()

def render_convert_ui():
    st.subheader("🔄 Convert: Amazon Vendor Central ➜ Amazon Seller Central")
    c1, c2 = st.columns(2)
    with c1: vc_file = st.file_uploader("1️⃣ Filled Vendor Central File (.xlsx / .xlsm / .xls):", type=["xlsx", "xlsm", "xls"], key="vc_src")
    with c2: sc_file = st.file_uploader("2️⃣ Blank Seller Central Template (.xlsx / .xlsm / .xls):", type=["xlsx", "xlsm", "xls"], key="sc_dst")
    parent_pos_choice = st.radio("Parent Row Position:", options=["Har Model Group ke Pehle (Recommended)", "Sabse Upar (Top Rows me)", "Sabse Niche (Bottom Rows me)"], index=0, horizontal=True)
    pos_map = {"Har Model Group ke Pehle (Recommended)": "before_group", "Sabse Upar (Top Rows me)": "top", "Sabse Niche (Bottom Rows me)": "bottom"}

    if st.button("🔄 Convert VC ➜ SC & Generate File", type="primary"):
        if not vc_file or not sc_file: st.error("Dono files upload karein!")
        else:
            try:
                ctx = {'quantity': 0, 'selling_price': '', 'mrp': '', 'sc_parent_model': '', 'parent_position': pos_map[parent_pos_choice]}
                with st.spinner("Converting Vendor Central rows to Seller Central `Template` sheet..."):
                    out, preview, count, sheets_summary = convert_vc_to_sc(vc_file, sc_file, ctx)
                if not count or out is None:
                    st.warning("⚠️ VC file me koi data row nahi mili.")
                    st.session_state.pop("vc_sc_last_result", None)
                else:
                    base, ext = os.path.splitext(sc_file.name)
                    dl_name = f"{base}_from_VC{ext}"
                    st.session_state["vc_sc_last_result"] = {
                        "out": out, "preview": preview, "count": count,
                        "sheets_summary": sheets_summary, "dl_name": dl_name
                    }
            except Exception as e:
                st.error(f"Error: {e}")
                with st.expander("Technical details"): st.code(traceback.format_exc())

    vc_res = st.session_state.get("vc_sc_last_result")
    if vc_res:
        st.success(f"🎉 Converted **{vc_res['count']}** total rows into Seller Central `Template` sheet!")
        if vc_res["sheets_summary"]: st.dataframe(vc_res["sheets_summary"], use_container_width=True)
        if vc_res["preview"]: st.dataframe(vc_res["preview"], use_container_width=True)
        st.download_button(f"📥 Download Converted Seller Central File ({vc_res['dl_name']})", data=vc_res["out"], file_name=vc_res["dl_name"], mime=_mime_for(vc_res["dl_name"]), type="primary")

def render_listing_ui():
    is_ajio, is_meesho, is_universal = (marketplace == "Ajio"), (marketplace == "Meesho"), (marketplace == "Universal")
    if 'pl_vision_results' not in st.session_state: st.session_state['pl_vision_results'] = {}
    st.success(f"✨ **{marketplace} Listing Engine Active** — AI Dynamic Dropdown Matcher | White-Balanced Pixel Guard | Universal Size Chart | Auto-HSN Catch & Highlight")

    pl_folders, pl_zip_images, pl_size_charts = [], {}, {}
    master_excel = None

    st.subheader("1. Product Images, SKUs & Size Chart (ZIP Upload)")
    col_in1, col_in2 = st.columns(2)
    with col_in1:
        st.write("##### 📁 Product Folders Ka ZIP Upload")
        zip_file = st.file_uploader("Product Folders (.zip):", type=["zip"], key="pl_zip_in")
        if zip_file:
            try:
                folder_to_imgs, found_charts = parse_product_zip(zip_file)
                pl_size_charts.update(found_charts)
                pl_folders = sorted(folder_to_imgs.keys())
                for fld in pl_folders: pl_zip_images[fld] = folder_to_imgs[fld]
                if not pl_folders: st.warning("⚠️ ZIP me koi product folder nahi mila.")
                else:
                    st.success(f"✅ ZIP ke andar Total **{len(pl_folders)}** Product Folders (SKUs) Detect Hue:")
                    st.code(", ".join([clean_sku_name(f) for f in pl_folders]))
                if pl_size_charts:
                    unique_sc_names = sorted(set(v['filename'] for v in pl_size_charts.values()))
                    st.info(f"📐 **Size Chart Detected & Applied to {len(pl_size_charts)} SKUs:** `{', '.join(unique_sc_names)}`")
                elif pl_folders:
                    st.caption("📐 ZIP me alag se size chart image nahi mili — Smart Garment Measurement Intelligence automatically use hogi.")
            except Exception as e: st.error(f"ZIP error: {e}")

        if is_universal:
            st.write("##### 📊 Ya Master Product Excel Upload Karein (Optional — ZIP ke bina)")
            master_excel = st.file_uploader(
                "Master Product Sheet (.xlsx) — e.g. Z17 RC Clothing:",
                type=["xlsx"],
                key="universal_master_excel"
            )
            if master_excel:
                st.success(f"✅ Master Excel Attached: `{master_excel.name}` (SKUs, Sizes & Embedded Images yahin se liye jayenge)")

    with col_in2:
        st.write("##### 🌐 Live CDN & Cloud Hosting")
        auto_cdn = st.checkbox("Images ko auto CDN links (ImgBB) me convert karein", value=True, key="pl_auto_cdn")
        q_stat = get_imgbb_quota_status()
        if q_stat["total_keys"] == 0:
            st.error("⚠️ **0 ImgBB Keys Detected:** `st.secrets['IMGBB_KEYS']` me keys dalein.")
        elif q_stat["all_exhausted"]:
            st.error(f"⏰ **ImgBB Upload Limit Reached:** Agla upload lagbhag **{q_stat['reset_time_str']}** ({q_stat['remaining_min']} min baad) start ho payega. Ya sidebar me nayi key dalein.")
        elif q_stat["exhausted_keys_count"] > 0:
            st.info(f"⚡ Multi-Key Active: {q_stat['active_keys_count']}/{q_stat['total_keys']} backup keys running.")
        else:
            st.caption(f"⚡ Direct CDN Link Active: Sabhi {q_stat['total_keys']} ImgBB API keys auto-rotation ke liye ready hain.")

    dropbox_url, manual_skus = "", ""
    if not is_ajio:
        with st.expander("📎 Optional: Dropbox Link / Manual SKUs (ZIP na ho to)"):
            dropbox_url = st.text_input("Dropbox Shared Folder Link (Optional):", key="pl_dropbox", placeholder="https://www.dropbox.com/scl/fo/xyz/...")
            manual_skus = st.text_area("Manual SKUs List (Agar ZIP nahi hai):", key="pl_manual_skus", placeholder="SKU-1\nSKU-2", height=90)

    st.divider()
    st.subheader("2. Marketplace Template Upload")
    tpl_file = st.file_uploader(f"{marketplace} Template (.xlsx / .xlsm / .xls):", type=["xlsx", "xlsm", "xls"], key="pl_tpl_in")

    if tpl_file and is_ajio:
        try:
            wb_check = load_workbook_clean(tpl_file, tpl_file.name)
            t_info = pl_read_and_analyze_template(wb_check)
            try: tpl_file.seek(0)
            except Exception: pass
            c_t1, c_t2, c_t3 = st.columns(3)
            with c_t1: st.metric("Target Styles Sheet", t_info['styles_sheet'])
            with c_t2: st.metric("Template Columns", len(t_info['headers']))
            with c_t3: st.metric("Mandatory Columns (*)", len(t_info['mandatory_cols']))
            if t_info['category_breadcrumb']: st.info(f"📌 **Category Breadcrumb:** `{t_info['category_breadcrumb']}`")
        except Exception as e: st.warning(f"Template parsing warning: {e}")

    if tpl_file and is_meesho:
        try:
            wb_mcheck = load_workbook_clean(tpl_file, tpl_file.name)
            m_info = analyze_meesho_template(wb_mcheck)
            try: tpl_file.seek(0)
            except Exception: pass
            if m_info:
                c_m1, c_m2, c_m3 = st.columns(3)
                with c_m1: st.metric("Meesho Template Sheet", m_info['sheet_name'])
                with c_m2: st.metric("Total Columns", len(m_info['headers']))
                with c_m3: st.metric("Compulsory Fields (*)", len(m_info['compulsory_cols']))
                st.info(f"📌 **Detected Template:** `{m_info['banner']}` | **Recommended Wrong/Defective Return Price:** `Meesho Price - Rs.{m_info['rec_return_diff']}`")
        except Exception as e: st.warning(f"Meesho template check warning: {e}")

    st.divider()
    st.subheader("3. Brand, MRP, Legal & Sizes")
    c_b1, c_b2 = st.columns([1, 2])
    with c_b1:
        size_preset = st.radio("Sizes Preset Chunein (Choose Size Format):", ["Alpha Sizes (S, M, L, XL, 2XL)", "Numeric / Waist Sizes (28, 30, 32, 34, 36, 38)"], index=0, key="pl_size_preset")
        preset_val = "S, M, L, XL, 2XL" if size_preset.startswith("Alpha") else "28, 30, 32, 34, 36, 38"
        sizes_input = st.text_input("Sizes (comma-separated): Apne mutabiq add ya kam karein", value=preset_val, key=f"pl_sizes_{size_preset}")
        brand_name = st.text_input("Brand Name:", value="", key="pl_brand", placeholder="e.g. Poshax / PUMA")
        mrp_value = st.text_input("MRP (optional):", value="", key="pl_mrp", placeholder="e.g. 999 (Khali chhodne par Yellow Highlight hoga)")
        hsn_code = st.text_input("HSN Code (optional):", value="", key="pl_hsn", placeholder="e.g. 62034200 (Khali chhodne par Auto-Catch + Yellow Highlight hoga)")
    with c_b2:
        mfg_address = st.text_area("Manufactured By & Marketed By (Complete Address with Pincode):", value="", key="pl_mfg", placeholder="e.g. JB Fashion, PLOT NO 41, DEVAM AMB, RING ROAD -300FTRO PARK, NEAR VEDANT EMBRO PARK, Kosad, Surat - 394107", height=130)
        custom_keywords = st.text_area("SEO & Trending Keywords (Optional):", value="", key="pl_kw", placeholder="e.g. casual streetwear, relaxed fit, durable quality", height=70)

    sc_quantity, sc_selling_price, sc_ship_template = 0, "", ""
    meesho_return_price, meesho_gst, mp_gst = "", 5, 5

    if marketplace == "Amazon - Seller Central":
        with st.expander("🛒 Amazon Seller Central Specific Fields (AI Auto-Groups Similar Images into Color-Coded Parent 1, Parent 2...)", expanded=True):
            c_sc1, c_sc2, c_sc3 = st.columns(3)
            with c_sc1: sc_selling_price = st.text_input("Selling Price INR (optional):", value="", key="pl_sc_price", placeholder="e.g. 899")
            with c_sc2: sc_quantity = st.number_input("Default Stock Quantity:", min_value=0, value=0, key="pl_sc_qty")
            with c_sc3: sc_ship_template = st.text_input("Shipping Template:", value="", key="pl_sc_ship", placeholder="e.g. Migrated Template")
    elif is_meesho:
        with st.expander("🛍️ Meesho Specific Pricing & GST Fields", expanded=True):
            cm1, cm2, cm3, cm4 = st.columns(4)
            with cm1: sc_selling_price = st.text_input("Meesho Price (Selling Price):", value="", key="pl_meesho_price", placeholder="e.g. 499 (Blank = Yellow Highlight)")
            with cm2: meesho_return_price = st.text_input("Wrong/Defective Return Price (Blank = Auto):", value="", key="pl_meesho_ret_price", placeholder="e.g. Auto (Meesho Price - 28/34)")
            with cm3: meesho_gst = st.selectbox("GST %:", [5, 12, 18], index=0, key="pl_meesho_gst")
            with cm4: sc_quantity = st.number_input("Inventory (Stock):", min_value=0, value=0, key="pl_meesho_inv")
    elif marketplace == "Flipkart":
        with st.expander("🟡 Flipkart Specific Pricing & Tax Fields", expanded=True):
            cf1, cf2, cf3 = st.columns(3)
            with cf1: sc_selling_price = st.text_input("Selling Price INR (optional):", value="", key="pl_fk_price", placeholder="e.g. 699")
            with cf2: sc_quantity = st.number_input("Stock / Inventory Count:", min_value=0, value=0, key="pl_fk_inv")
            with cf3: mp_gst = st.selectbox("GST %:", [5, 12, 18], index=0, key="pl_fk_gst")
    elif marketplace == "Myntra":
        with st.expander("🌸 Myntra Specific Pricing Field (Season, Year, Occasion & Fit Auto-Selected by AI)", expanded=True):
            sc_selling_price = st.text_input("Article / Selling Price (optional):", value="", key="pl_my_price", placeholder="e.g. 799")
    elif is_universal:
        with st.expander("🤖 Universal AI Template Fields (Kisi bhi Marketplace Template ko AI khud read karke fill karega)", expanded=True):
            cu1, cu2, cu3 = st.columns(3)
            with cu1: sc_selling_price = st.text_input("Selling Price INR (optional):", value="", key="pl_uni_price", placeholder="e.g. 499")
            with cu2: sc_quantity = st.number_input("Stock / Inventory Count:", min_value=0, value=0, key="pl_uni_inv")
            with cu3: mp_gst = st.selectbox("GST %:", [5, 12, 18], index=0, key="pl_uni_gst")

    st.divider()

    q_btn_check = get_imgbb_quota_status()
    if q_btn_check["all_exhausted"]:
        st.warning(f"⚠️ **ImgBB Limit Alert:** Sabhi keys ki hourly upload limit reach ho chuki hai. Agla upload lagbhag **{q_btn_check['reset_time_str']}** ({q_btn_check['remaining_min']} minutes baad) shuru hoga. Agar abhi bina wait kiye file generate karni hai, toh sidebar me nayi free ImgBB key paste karein.")

    if st.button("🚀 Perfect Listing File Generate Karein", type="primary", key="pl_generate"):
        manual_list = [s.strip() for s in manual_skus.split('\n') if s.strip()] if not is_ajio else []
        has_master_excel = (is_universal and master_excel is not None)
        if not tpl_file:
            st.error("Kripya Marketplace Template Excel file upload karein!")
        elif not pl_folders and not manual_list and not has_master_excel:
            st.error("Kripya Product ZIP file (ya Universal me Master Product Excel) upload karein!")
        else:
            sizes_list = [s.strip() for s in sizes_input.split(',') if s.strip()]
            st.session_state.pop("pl_last_result", None)
            with st.status(f"🚀 {marketplace} Listing File Generate Ho Rahi Hai...", expanded=True) as run_status:
                try:
                    tpl_file.seek(0)
                    st.write("📐 **Step 1/4:** Size charts aur input files analyze ho rahe hain...")
                    size_chart_measurements = extract_all_size_charts_universal(pl_size_charts) if pl_size_charts else {}

                    if is_ajio:
                        ctx = {'folders': pl_folders, 'sizes': sizes_list, 'brand': brand_name.strip(), 'mrp': mrp_value.strip(), 'mfg': mfg_address.strip(), 'hsn': hsn_code.strip(), 'keywords': custom_keywords.strip(), 'td': int(default_td), 'live_links_cache': {}, 'size_chart_urls': {}, 'size_chart_cdn_url': None, 'zip_images_data': pl_zip_images, 'size_chart_measurements': size_chart_measurements, 'vision_results': st.session_state['pl_vision_results'], 'upload_failures': []}
                        st.write("🤖 **Step 2/4:** AI Vision + White-Balance Pixel Check chal raha hai...")
                        ajio_pbar = st.progress(0.0)
                        ajio_disabled = set()
                        for idx_f, fld in enumerate(pl_folders):
                            base_sku = pl_clean_sku_name(fld)
                            if base_sku not in ctx['vision_results'] and pl_zip_images.get(fld):
                                v_res, provider = pl_multi_ai_vision_detect(pl_zip_images[fld][0][1], pl_zip_images[fld][0][0], folder_hint=fld, all_img_tuples=pl_zip_images[fld], disabled_providers=ajio_disabled)
                                if v_res: v_res['ai_source'] = provider; ctx['vision_results'][base_sku] = v_res
                            ajio_pbar.progress((idx_f + 1) / max(len(pl_folders), 1))
                        ajio_pbar.empty()

                        if auto_cdn and (pl_zip_images or pl_size_charts):
                            st.write("⚡ **Step 3/4:** Images ko ImgBB CDN par upload kiya ja raha hai...")
                            cdn_status = st.empty()
                            cdn_pbar = st.progress(0.0)
                            batch_upload_listing_images(pl_zip_images, pl_size_charts, ctx, img_cache, pbar=cdn_pbar, status_box=cdn_status)
                            cdn_pbar.empty(); cdn_status.empty()
                        else:
                            st.write("⏭️ **Step 3/4:** ImgBB CDN upload skipped.")

                        st.write("📝 **Step 4/4:** Ajio template fill aur verify ho raha hai...")
                        out_bytes, preview_data, total_added, target_sheet = pl_run_perfect_ajio_listing(tpl_file, pl_zip_images, size_chart_measurements, ctx)
                        if not out_bytes:
                            run_status.update(label="❌ Listing file generate nahi ho saki", state="error")
                            st.error("Ajio template se output generate nahi hua. Kripya template format check karein.")
                        else:
                            base_name, ext = os.path.splitext(tpl_file.name)
                            out_ext = ext if ext.lower() in ['.xlsm', '.xlsx'] else '.xlsx'
                            out_name = f"{base_name}_PERFECT_LISTED{out_ext}"
                            st.session_state["pl_last_result"] = {
                                "marketplace": marketplace,
                                "out": out_bytes,
                                "dl_name": out_name,
                                "preview": preview_data,
                                "msg": f"🎉 Listing complete! Total **{total_added}** variants add hue (`{target_sheet}`).",
                                "upload_failures": ctx.get("upload_failures", []),
                            }
                            run_status.update(label=f"✅ Ajio Listing Ready ({total_added} variants)", state="complete", expanded=False)
                    else:
                        folders = pl_folders if pl_folders else manual_list
                        valid_keys = {clean_sku_name(f) for f in folders}
                        vr = {k: v for k, v in st.session_state.get('pl_vision_results', {}).items() if k in valid_keys}
                        missing = {f: pl_zip_images[f] for f in pl_folders if clean_sku_name(f) not in vr and pl_zip_images.get(f)}
                        if missing:
                            st.write(f"🤖 **Step 2/4:** AI Vision + Pixel Check ({len(missing)} SKUs)...")
                            new_res, failed = run_vision_detection(missing)
                            vr.update(new_res)
                        else:
                            st.write("🤖 **Step 2/4:** Cached AI Vision results use ho rahe hain.")
                        st.session_state['pl_vision_results'] = vr

                        ctx = {'folders': folders, 'sizes': sizes_list, 'brand': brand_name.strip(), 'mrp': mrp_value.strip(), 'mfg': mfg_address.strip(), 'hsn': hsn_code.strip(), 'keywords': custom_keywords.strip(), 'dropbox': dropbox_url.strip(), 'live_links_cache': {}, 'size_chart_urls': {}, 'folder_images_count': {f: (len(pl_zip_images[f]) if f in pl_zip_images else 4) for f in folders}, 'size_chart_cdn_url': None, 'zip_images_data': pl_zip_images, 'size_chart_measurements': size_chart_measurements, 'quantity': int(sc_quantity), 'selling_price': str(sc_selling_price).strip(), 'sc_ship_template': str(sc_ship_template).strip(), 'meesho_return_price': str(meesho_return_price).strip(), 'meesho_gst': int(meesho_gst), 'mp_gst': int(mp_gst), 'td': int(default_td), 'default_category': None, 'vision_results': vr, 'upload_failures': [], 'master_excel_file': master_excel}

                        if auto_cdn and (pl_zip_images or pl_size_charts):
                            st.write("⚡ **Step 3/4:** Images ko ImgBB CDN par upload kiya ja raha hai...")
                            cdn_status = st.empty()
                            cdn_pbar = st.progress(0.0)
                            batch_upload_listing_images(pl_zip_images, pl_size_charts, ctx, img_cache, pbar=cdn_pbar, status_box=cdn_status)
                            cdn_pbar.empty(); cdn_status.empty()
                        else:
                            st.write("⏭️ **Step 3/4:** ImgBB CDN upload skipped.")

                        st.write(f"📝 **Step 4/4:** {marketplace} template headers aur dropdowns fill ho rahe hain...")
                        out, preview, added, success_msg = None, [], 0, ""
                        if marketplace == "Amazon - Vendor Central":
                            out, preview, added = run_vendor_central(tpl_file, ctx)
                            success_msg = f"🎉 Amazon Vendor Central template filled! Total **{added}** variants."
                        elif marketplace == "Amazon - Seller Central":
                            out, preview, added = run_seller_central(tpl_file, ctx)
                            success_msg = f"🎉 Amazon Seller Central template (`Template` sheet) filled! Total **{added}** rows."
                        elif marketplace == "Meesho":
                            out, preview, added, m_sheet = run_meesho(tpl_file, ctx, pl_size_charts)
                            success_msg = f"🎉 Meesho template (`{m_sheet}`) filled! Total **{added}** variants add hue."
                        elif marketplace == "Myntra":
                            out, preview, added, m_sheet = run_myntra(tpl_file, ctx)
                            success_msg = f"🎉 Myntra template (`{m_sheet}`) filled! Total **{added}** variants add hue."
                        elif is_universal:
                            out, preview, added, u_sheet = run_universal(tpl_file, ctx)
                            success_msg = f"🎉 Universal AI template (`{u_sheet}`) filled! Total **{added}** variants add hue."
                        else:
                            out, preview, added = run_generic_marketplace(tpl_file, ctx, marketplace)
                            success_msg = f"🎉 {marketplace} template filled! Total **{added}** variants."

                        if not out:
                            run_status.update(label=f"❌ {marketplace} output generate nahi hua", state="error")
                            st.error(f"⚠️ {marketplace} template se koi output file generate nahi hui (0 variants). Kripya template sheet aur ZIP folders check karein.")
                        else:
                            base_name, ext = os.path.splitext(tpl_file.name)
                            if isinstance(out, (bytes, bytearray)) and out[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
                                out_ext = '.xls'
                            else:
                                out_ext = ext if ext.lower() in ['.xlsm', '.xlsx'] else '.xlsx'
                            dl_name = f"{base_name}_FILLED{out_ext}"
                            st.session_state["pl_last_result"] = {
                                "marketplace": marketplace,
                                "out": out,
                                "dl_name": dl_name,
                                "preview": preview,
                                "msg": success_msg,
                                "upload_failures": ctx.get("upload_failures", []),
                            }
                            run_status.update(label=f"✅ {marketplace} Listing Ready ({added} variants)", state="complete", expanded=False)
                except ValueError as ve:
                    run_status.update(label="❌ Validation Error", state="error")
                    st.error(str(ve))
                except Exception as e:
                    run_status.update(label="❌ Unexpected Error", state="error")
                    st.error(f"Error: {e}")
                    with st.expander("Technical details"): st.code(traceback.format_exc())

    pl_res = st.session_state.get("pl_last_result")
    if pl_res and pl_res.get("marketplace") == marketplace and pl_res.get("out"):
        st.success(pl_res["msg"])
        if pl_res.get("preview"):
            st.dataframe(pl_res["preview"], use_container_width=True)
        st.download_button(
            "📥 Download Filled Marketplace File",
            data=pl_res["out"],
            file_name=pl_res["dl_name"],
            mime=_mime_for(pl_res["dl_name"]),
            type="primary",
            key="pl_dl_btn"
        )
        if pl_res.get("upload_failures"):
            show_upload_issue_popup(pl_res["upload_failures"], pl_res["out"], pl_res["dl_name"])

if CONVERT_MODE:
    render_convert_ui()
else:
    render_listing_ui()
