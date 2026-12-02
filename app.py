import os
import sys
import streamlit as st

# Ensure root folder is in sys.path so `listing_engine` is always discoverable
_ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

st.set_page_config(page_title="E-commerce Seller Suite", page_icon="🛍️", layout="wide")

st.title("🛍️ E-commerce Multi-Tool Dashboard")
st.write("Apna manpasand tool select karein:")

# 3-Column Tool Cards Layout on Home Page
col1, col2, col3 = st.columns(3)

with col1:
    with st.container(border=True):
        st.markdown("### 📋 Listing Tool")
        st.write("Multi-marketplace auto listing generator (Ajio, Amazon VC/SC, Flipkart, Meesho, Myntra).")
        st.page_link("pages/1_Listing_Tool.py", label="Open Listing Tool", icon="📋")

with col2:
    with st.container(border=True):
        st.markdown("### 💰 Pricing Calculator")
        st.write("Calculate marketplace fees, margins, and selling prices.")
        st.page_link("pages/2_Pricing_Calculator.py", label="Open Calculator", icon="💰")
