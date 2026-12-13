(all agent edits)
"""
Delivery Dispatch & Proof-of-Delivery Manager
Streamlit Frontend Application — Modern Logistics SaaS UI

Modules:
1. Dashboard
2. Customer Management
3. Zone Management
4. Order Management
5. Rider Management
6. Rider Assignment (Fair Workload-Based)
7. Delivery Tracking & Proof-of-Delivery
8. Reports & Excel Export
"""

from __future__ import annotations

from datetime import datetime, time, timedelta
from typing import Optional

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st

import database as db

# ---------------------------------------------------------------------------
# PAGE CONFIG & LOGISTICS SAAS DESIGN SYSTEM
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="Delivery Dispatch & Proof-of-Delivery Manager",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    }

    /* Main Light-Blue & Crisp White Canvas */
    .stApp {
        background: linear-gradient(180deg, #EFF6FF 0%, #F4F7FB 220px, #F8FAFC 100%);
        color: #0F172A;
    }

    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2.5rem;
        max-width: 1380px;
    }
