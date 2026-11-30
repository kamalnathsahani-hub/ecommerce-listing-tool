# api_keys.py
import streamlit as st

try:
    # Streamlit Secrets se automatic saari real keys load karega
    IMGBB_KEYS_LIST = list(st.secrets["IMGBB_KEYS"])
    GEMINI_API_KEY = st.secrets["GEMINI_API_KEY"]
    NVIDIA_API_KEY = st.secrets["NVIDIA_API_KEY"]
    GROQ_API_KEY = st.secrets["GROQ_API_KEY"]
except Exception:
    # Fallback agar local laptop par run karein
    IMGBB_KEYS_LIST = []
    GEMINI_API_KEY = ""
    NVIDIA_API_KEY = ""
    GROQ_API_KEY = ""

# Models configuration
GEMINI_VISION_MODEL = "gemini-3.8-flash"
NVIDIA_MODEL = "soning"
GROQ_VISION_MODEL = "llama-3.2-11b-vision-preview"
