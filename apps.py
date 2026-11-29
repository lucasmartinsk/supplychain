import base64
import hashlib
import io
import json
import re
import zlib
from datetime import datetime
from html import escape as html_escape
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from sqlalchemy import create_engine, inspect, text
from sqlalchemy.engine import URL

try:
    from openai import OpenAI
except ImportError:
    OpenAI = None



DEFAULT_DATASET_NAME = "TPRM_Risk_Lab_20_Fictional_Vendor_Cases.xlsx"

REQUIRED_SHEETS = {
    "vendors",
    "documents",
    "subcontractors",
    "document_requirements",
    "findings",
}


st.set_page_config(
    page_title="TPRM Risk Lab",
    page_icon=":material/verified_user:",
    layout="wide",
    initial_sidebar_state="expanded",
)


# Brand mark: a shield holding a small vendor network (one organisation linked
# to its third and fourth parties). Inline SVG so it needs no extra file.
LOGO_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="100%" height="100%" '
    'role="img" aria-label="TPRM Risk Lab">'
    '<path d="M16 2.5 27 6.6v8.1c0 7.1-4.7 12.3-11 14.8C9.7 27 5 21.8 5 14.7V6.6Z" '
    'fill="#1d3a8a" stroke="#7fa8ea" stroke-width="1.3" stroke-linejoin="round"/>'
    '<path d="M16 11.2 11 18.6M16 11.2l5 7.4M11 18.6h10" stroke="#a9c2f0" '
    'stroke-width="1.4" stroke-linecap="round" fill="none"/>'
    '<circle cx="16" cy="11.2" r="2.6" fill="#f5b84a"/>'
    '<circle cx="11" cy="18.6" r="2.1" fill="#ffffff"/>'
    '<circle cx="21" cy="18.6" r="2.1" fill="#ffffff"/>'
    '</svg>'
)


def _secret_flag(name, default=False):
    try:
        value = st.secrets.get(name, default)
    except Exception:
        return default
    return str(value).strip().lower() in {"true", "1", "yes", "on"}


# DEMO_MODE = true in Streamlit Secrets lets visitors open a read-only demo
# without signing in. DEMO_ALLOW_AI = true also lets them run the AI Copilot.
DEMO_ENABLED = _secret_flag("DEMO_MODE")
DEMO_ALLOW_AI = _secret_flag("DEMO_ALLOW_AI")


def is_demo():
    return DEMO_ENABLED and bool(st.session_state.get("demo_mode"))


def block_demo_write():
    """Stop a write in demo mode and tell the visitor nothing was saved."""
    if is_demo():
        st.session_state["_demo_write_blocked"] = True
        st.rerun()


SEVERITY_ORDER = ["Critical", "High", "Medium", "Low"]
SEVERITY_COLORS = {"Critical": "#b3261e", "High": "#d9730d", "Medium": "#c9a227", "Low": "#1f7a4d"}
SEVERITY_TINTS = {"Critical": "#fde2e1", "High": "#fdead9", "Medium": "#fbf1cf", "Low": "#dcf3e6"}
# Heatmap cells use stronger fills so Critical/High stand out at a glance;
# the ink colour keeps each count readable on its own fill.
HEATMAP_FILLS = {"Critical": "#c62828", "High": "#ef7d22", "Medium": "#f4cf5d", "Low": "#8fd0aa"}
HEATMAP_INK = {"Critical": "#ffffff", "High": "#1a1205", "Medium": "#1a1a0a", "Low": "#0b2e1c"}



def require_microsoft_login():
    auth_user = getattr(st, "user", None)
    if auth_user is None:
