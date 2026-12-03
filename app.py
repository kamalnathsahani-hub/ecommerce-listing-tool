import streamlit as st
import os
import re

st.set_page_config(page_title="E-commerce Multi-Tool Dashboard", page_icon="🛍️", layout="wide")

st.title("🛍️ E-commerce Multi-Tool Dashboard")
st.write("Apna manpasand tool select karein:")

# Optional: Har tool ke liye custom icon aur description (Naya tool add karne par yahan add kar sakte hain, nahi toh default dikhega)
TOOL_DETAILS = {
    "1_Listing_Tool.py": {
        "icon": "📋",
        "desc": "Multi-marketplace auto listing generator (Ajio, Amazon VC/SC, Flipkart, Meesho, Myntra)."
    },
    "2_Pricing_Calculator.py": {
        "icon": "💰",
        "desc": "Calculate marketplace fees, margins, and selling prices."
    },
    "3_Unlock_AJIO_File.py": {
        "icon": "🔓",
        "desc": "Unlock and process protected AJIO sheets quickly."
    },
    "4_Inventory_Updater.py": {
        "icon": "📦",
        "desc": "Bulk update stock and inventory across portals."
    },
    "5_Daily_Sale_Report.py": {
        "icon": "📊",
        "desc": "Generate and analyze daily marketplace sales reports."
    },
    "6_Payment_Reco.py": {
        "icon": "🧾",
        "desc": "Reconcile marketplace settlements and payment payouts."
    },
    "9_Monthly_PnL.py": {
        "icon": "📈",
        "desc": "Track monthly profit & loss, expenses, and net margins."
    }
}

pages_dir = "pages"

if os.path.exists(pages_dir):
    # pages folder ki saari .py files ko sort karke nikalna
    page_files = sorted([f for f in os.listdir(pages_dir) if f.endswith(".py")])
    
    # 2 columns ka grid banana (aap 2 ki jagah 3 bhi kar sakte hain)
    cols = st.columns(2)
    
    for index, filename in enumerate(page_files):
        # File name se number aur underscore hatakar clean title banana (e.g., "3_Unlock_AJIO_File.py" -> "Unlock AJIO File")
        clean_name = re.sub(r'^\d+_', '', filename).replace('.py', '').replace('_', ' ').replace('-', ' ')
        
        # Dictionary se icon aur description lena (agar nahi hai toh default use hoga)
        info = TOOL_DETAILS.get(filename, {})
        icon = info.get("icon", "🛠️")
        desc = info.get("desc", f"Open {clean_name} utility tool.")
        
        # Alternate columns mein card dikhana
        with cols[index % 2]:
            with st.container(border=True):
                st.subheader(f"{icon} {clean_name}")
                st.write(desc)
                st.page_link(f"pages/{filename}", label=f"Open {clean_name}", icon=icon)
else:
    st.warning("Pages folder nahi mila.")
