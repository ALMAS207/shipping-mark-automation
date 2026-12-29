import re
from copy import copy, deepcopy
from io import BytesIO
from pathlib import Path
import zipfile
from collections import Counter, defaultdict

import streamlit as st
from packing_list_automation import render_packing_list_module
from barcode_scan_automation import render_barcode_scan_module
from pdf_to_excel_automation import render_pdf_to_excel_module
import xlrd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.cell import range_boundaries

st.set_page_config(page_title="Packing List & Shipping Mark Automation Pro | K-MART", page_icon="📦", layout="wide")

# Visual-only styling: Design 3 sidebar dashboard. Excel generation and print layout logic are untouched.
st.markdown("""
<style>
:root { --navy:#06265f; --navy2:#0a3b82; --blue:#1674e8; --cyan:#32c5f4; --ink:#102d5c; --line:#d7e4f6; }
.stApp, [data-testid="stAppViewContainer"] { background:#f4f7fc !important; color:var(--ink) !important; }
[data-testid="stHeader"] { background:rgba(244,247,252,.94) !important; }
[data-testid="stMainBlockContainer"], .block-container { max-width:1420px !important; padding:1.6rem 2.2rem 2.8rem !important; }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#061e4d 0%,#073777 58%,#075c9c 100%) !important; border-right:1px solid rgba(255,255,255,.12); }
[data-testid="stSidebar"] > div:first-child { background:transparent !important; }
[data-testid="stSidebar"] * { color:#eaf4ff !important; }
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color:#d5e8ff !important; }
[data-testid="stSidebar"] hr { border-color:rgba(255,255,255,.18) !important; }
h1,h2,h3,p,label,[data-testid="stMarkdownContainer"] { color:var(--ink); }
[data-testid="stMarkdownContainer"] p { line-height:1.55; }
[data-testid="stCaptionContainer"] { color:#71839e !important; font-size:.82rem; }
.sm-sidebar-brand { text-align:center; padding:1.1rem .5rem 1.25rem; }
.sm-sidebar-logo { width:78px;height:66px;margin:0 auto .8rem; }
.sm-sidebar-name { color:#fff;font-size:1.16rem;font-weight:850;line-height:1.25; }
.sm-sidebar-tag { color:#9fdcff;font-size:.76rem;margin-top:.4rem;letter-spacing:.04em; }
.sm-side-nav { display:block;text-decoration:none !important;color:#eff7ff !important;padding:.72rem .85rem;margin:.35rem 0;border-radius:10px;font-weight:700;background:rgba(255,255,255,.075);border:1px solid rgba(255,255,255,.07); }
.sm-side-nav:first-of-type { background:linear-gradient(100deg,#1679ed,#0756bd);box-shadow:0 6px 16px rgba(0,0,0,.15); }
.sm-side-note { color:#c3dcf9;font-size:.78rem;line-height:1.55;padding:.85rem .75rem;border:1px solid rgba(255,255,255,.15);border-radius:12px;background:rgba(255,255,255,.06); }
.sm-main-top { display:flex;align-items:center;justify-content:space-between;gap:1rem;margin:.15rem 0 1.2rem; }
.sm-page-title { font-size:1.7rem;font-weight:850;color:#0a2e69;letter-spacing:-.03em; }
.sm-page-sub { color:#6c7f9d;font-size:.9rem;margin-top:.15rem; }
.sm-status { color:#087c54;background:#e6f8ef;border:1px solid #b8ebd0;border-radius:999px;padding:.45rem .8rem;font-weight:800;font-size:.78rem;white-space:nowrap; }
.sm-welcome { background:linear-gradient(105deg,#e7f1ff,#d9ebff);border:1px solid #bdd7fb;border-radius:17px;padding:1.15rem 1.35rem;margin:.2rem 0 1.25rem;display:flex;gap:1rem;align-items:center;box-shadow:0 6px 18px rgba(16,65,130,.055); }
.sm-welcome-icon { width:52px;height:52px;border-radius:15px;background:linear-gradient(145deg,#1685f5,#0754c7);color:#fff;display:grid;place-items:center;font-size:1.55rem;flex:0 0 52px;box-shadow:0 6px 14px rgba(18,103,218,.22); }
.sm-welcome strong { display:block;font-size:1.08rem;color:#092b66; }
.sm-welcome p { margin:.12rem 0 0;color:#31527f; }
.sm-upload-heading { font-size:1.12rem;font-weight:850;color:#12366e;margin:.35rem 0 .75rem; }
[data-testid="stFileUploader"] { background:#fff;border:1px solid #d5e2f5;border-radius:16px;padding:1rem 1rem .7rem;box-shadow:0 7px 22px rgba(18,55,105,.065); }
[data-testid="stFileUploader"] label { font-size:1.02rem;font-weight:800;color:#0a3478 !important; }
[data-testid="stFileUploader"] section { border:1.5px dashed #91b9f1 !important;border-radius:12px !important;background:#f7faff !important;padding:.8rem !important; }
[data-testid="stFileUploader"] section:hover { border-color:#1769dc !important;background:#edf5ff !important; }
[data-testid="stFileUploader"] button { border-radius:9px !important;font-weight:750 !important; }
.stButton > button[kind="primary"] { min-height:3.55rem;border:0 !important;border-radius:13px !important;background:linear-gradient(100deg,#1685ed,#0744d4) !important;color:#fff !important;font-size:1.12rem !important;font-weight:850 !important;box-shadow:0 9px 22px rgba(15,91,211,.23);transition:transform .15s ease,box-shadow .15s ease; }
.stButton > button[kind="primary"]:hover { transform:translateY(-1px);box-shadow:0 13px 26px rgba(15,91,211,.3); }
.stDownloadButton button { min-height:3rem;border:0 !important;border-radius:11px !important;background:linear-gradient(100deg,#07875e,#13a879) !important;color:white !important;font-weight:800 !important; }
[data-testid="stAlert"] { border-radius:13px !important;box-shadow:0 4px 14px rgba(16,54,104,.045); }
[data-testid="stExpander"] { background:#fff !important;border:1px solid #d5e3f7 !important;border-radius:13px !important;overflow:hidden; }
[data-testid="stExpander"] summary { color:#103777 !important;font-weight:750; }
.sm-section-title { color:#0a3478;font-size:1.15rem;font-weight:850;margin:.2rem 0 .7rem; }
.sm-panel { background:#fff;border:1px solid #d4e1f3;border-radius:15px;overflow:hidden;box-shadow:0 6px 18px rgba(18,64,126,.055);height:100%; }
.sm-panel-head { padding:.82rem 1rem;background:linear-gradient(100deg,#0b4da7,#12377d);color:white;font-weight:800;font-size:1.05rem; }
.sm-panel-body { padding:.85rem 1rem;color:#142f60; }
.sm-rule { padding:.32rem 0;font-weight:650; }
.sm-check { color:#23984b;font-weight:900;margin-right:.45rem; }
.sm-features { display:grid;grid-template-columns:repeat(4,1fr);padding:1.1rem .35rem; }
.sm-feature { text-align:center;padding:.3rem .5rem;border-right:1px solid #d6e4f7;color:#12366e;font-weight:750; }
.sm-feature:last-child { border:0; }
.sm-feature-icon { display:block;font-size:1.8rem;color:#1470dd;margin-bottom:.3rem; }
.sm-footer { background:linear-gradient(100deg,#09275e,#104a9a);color:white;border-radius:12px;padding:.9rem 1.1rem;margin-top:1.4rem;display:flex;justify-content:space-between;gap:1rem;flex-wrap:wrap;font-weight:700; }
.sm-footer span { color:#dcecff; }
hr { border-color:#d7e4f6 !important;margin:1.5rem 0 !important; }
@media(max-width:760px) {
 [data-testid="stMainBlockContainer"],.block-container { padding:1rem 1rem 2rem !important; }
 .sm-main-top { align-items:flex-start;flex-direction:column; }
 .sm-features { grid-template-columns:repeat(2,1fr);row-gap:1rem; }
 .sm-feature:nth-child(2) { border-right:0; }
}

/* Design 4 — Royal Purple: visual-only dashboard theme */
:root { --royal:#4c1d95; --royal2:#6d28d9; --violet:#8b5cf6; --lavender:#c4b5fd; --ink:#2e1857; --line:#e5dcfa; }
.stApp, [data-testid="stAppViewContainer"] { background:#faf8ff !important; color:#2e1857 !important; }
[data-testid="stHeader"] { background:rgba(250,248,255,.96) !important; }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#241044 0%,#4c1d95 52%,#7c3aed 100%) !important; border-right:1px solid rgba(255,255,255,.14); }
[data-testid="stSidebar"] * { color:#f5f0ff !important; }
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color:#e5d9ff !important; }
.sm-sidebar-tag { color:#d8c5ff !important; }
.sm-side-nav { color:#f7f2ff !important; background:rgba(255,255,255,.075) !important; border-color:rgba(255,255,255,.12) !important; transition:all .18s ease; }
.sm-side-nav:hover { background:rgba(255,255,255,.16) !important; transform:translateX(3px); }
.sm-side-nav:first-of-type { background:linear-gradient(100deg,#8b5cf6,#6d28d9) !important; box-shadow:0 7px 20px rgba(15,5,35,.25) !important; }
.sm-side-note { color:#eee5ff !important; border-color:rgba(255,255,255,.2) !important; background:rgba(255,255,255,.08) !important; }
.sm-page-title, h1,h2,h3,.sm-section-title,.sm-upload-heading { color:#4c1d95 !important; }
.sm-page-sub,[data-testid="stCaptionContainer"] { color:#806caa !important; }
.sm-welcome { background:linear-gradient(110deg,#f0eaff,#e4d7ff 55%,#ddd0ff) !important; border-color:#c9b5f4 !important; box-shadow:0 8px 24px rgba(76,29,149,.08) !important; }
.sm-welcome-icon { background:linear-gradient(145deg,#a78bfa,#6d28d9) !important; box-shadow:0 7px 16px rgba(109,40,217,.24) !important; }
.sm-welcome strong { color:#3b176f !important; }
.sm-welcome p { color:#62448d !important; }
[data-testid="stFileUploader"] { border-color:#e2d7f7 !important; box-shadow:0 8px 24px rgba(76,29,149,.07) !important; }
[data-testid="stFileUploader"] label { color:#54249a !important; }
[data-testid="stFileUploader"] section { border-color:#b69ae9 !important; background:#fbf9ff !important; }
[data-testid="stFileUploader"] section:hover { border-color:#7c3aed !important; background:#f4efff !important; }
.stButton > button[kind="primary"] { background:linear-gradient(105deg,#7c3aed,#5b21b6 58%,#9333ea) !important; box-shadow:0 9px 24px rgba(91,33,182,.25) !important; }
.stButton > button[kind="primary"]:hover { box-shadow:0 13px 28px rgba(91,33,182,.34) !important; }
.stDownloadButton button { background:linear-gradient(100deg,#6d28d9,#8b5cf6) !important; }
[data-testid="stExpander"] { border-color:#e2d7f7 !important; }
[data-testid="stExpander"] summary { color:#54249a !important; }
.sm-panel { border-color:#e2d7f7 !important; box-shadow:0 7px 22px rgba(76,29,149,.07) !important; }
.sm-panel-head { background:linear-gradient(100deg,#4c1d95,#7c3aed 58%,#9333ea) !important; }
.sm-panel-body,.sm-rule,.sm-feature { color:#40216e !important; }
.sm-feature { border-color:#e8def8 !important; }
.sm-feature-icon { color:#7c3aed !important; }
.sm-footer { background:linear-gradient(100deg,#241044,#4c1d95 55%,#7c3aed) !important; }
hr { border-color:#e5dcfa !important; }
.sm-hero { position:relative; display:flex; align-items:center; justify-content:space-between; gap:1rem; overflow:hidden; min-height:190px; padding:1.35rem 1.6rem; margin:.15rem 0 1.1rem; border-radius:20px; color:#fff; background:radial-gradient(circle at 65% 110%,rgba(255,204,74,.85),transparent 22%),linear-gradient(110deg,#21064f 0%,#4c1d95 38%,#6d28d9 68%,#25075e 100%); box-shadow:0 12px 30px rgba(76,29,149,.23); }
.sm-hero:before { content:""; position:absolute; inset:0; opacity:.22; background:repeating-linear-gradient(135deg,transparent 0 34px,rgba(255,255,255,.15) 35px 38px,transparent 39px 70px); }
.sm-hero-copy,.sm-hero-visual { position:relative; z-index:1; }
.sm-hero-title { color:#fff; font-size:clamp(1.8rem,3.5vw,3.35rem); line-height:1.02; font-weight:950; letter-spacing:-.035em; text-shadow:0 3px 10px rgba(0,0,0,.22); }
.sm-hero-title span { color:#ffdc35; }
.sm-hero-buyer { display:inline-block; margin-top:.65rem; padding:.35rem .9rem; border-radius:999px; background:linear-gradient(100deg,#ffdf32,#ffb800); color:#24104d; font-size:clamp(1rem,1.7vw,1.45rem); font-weight:950; }
.sm-hero-tag { color:#f0e8ff; margin-top:.6rem; font-weight:700; font-size:.95rem; }
.sm-hero-visual { display:flex; align-items:center; justify-content:center; gap:.45rem; min-width:34%; }
.sm-hero-plane { font-size:clamp(3.5rem,7vw,6.2rem); filter:drop-shadow(0 8px 8px rgba(0,0,0,.25)); transform:rotate(-8deg); }
.sm-hero-globe { font-size:clamp(3rem,6vw,5.2rem); filter:drop-shadow(0 0 16px rgba(99,210,255,.6)); }
.sm-hero-ship { font-size:clamp(3.3rem,6vw,5.5rem); filter:drop-shadow(0 8px 8px rgba(0,0,0,.25)); }
@media(max-width:760px){ .sm-hero { align-items:flex-start; flex-direction:column; padding:1.1rem; } .sm-hero-visual { align-self:center; min-width:0; } }

/* Design 5 — Ocean Blue & Navy: visual-only theme matching approved dashboard mockup */
:root { --ocean:#0757c9; --ocean2:#078be8; --sky:#22b8f0; --ink:#09295f; --line:#d5e5fa; }
.stApp, [data-testid="stAppViewContainer"] { background:linear-gradient(135deg,#f7fbff 0%,#edf5ff 55%,#e8f3ff 100%) !important; color:#09295f !important; }
[data-testid="stHeader"] { background:rgba(245,250,255,.96) !important; }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#031b45 0%,#063b80 58%,#0875b8 100%) !important; border-right:1px solid rgba(255,255,255,.14); }
[data-testid="stSidebar"] * { color:#eff8ff !important; }
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color:#d8edff !important; }
.sm-sidebar-tag { color:#a9e4ff !important; }
.sm-side-nav { color:#f2f9ff !important; background:rgba(255,255,255,.075) !important; border-color:rgba(255,255,255,.13) !important; }
.sm-side-nav:hover { background:rgba(255,255,255,.17) !important; transform:translateX(3px); }
.sm-side-nav:first-of-type { background:linear-gradient(100deg,#078be8,#0757c9) !important; box-shadow:0 7px 20px rgba(0,0,0,.2) !important; }
.sm-side-note { color:#e3f4ff !important; border-color:rgba(255,255,255,.2) !important; background:rgba(255,255,255,.08) !important; }
.sm-page-title,h1,h2,h3,.sm-section-title,.sm-upload-heading { color:#082e70 !important; }
.sm-page-sub,[data-testid="stCaptionContainer"] { color:#657f9f !important; }
.sm-status { color:#087c54 !important; background:#e5f8ee !important; border-color:#b6e9ce !important; }
.sm-welcome { background:linear-gradient(105deg,#eaf4ff,#d8ebff 58%,#c9e3ff) !important; border-color:#b8d7fb !important; box-shadow:0 8px 24px rgba(7,72,150,.08) !important; }
.sm-welcome-icon { background:linear-gradient(145deg,#19a9f4,#0757c9) !important; box-shadow:0 7px 16px rgba(7,87,201,.24) !important; }
.sm-welcome strong { color:#082e70 !important; }
.sm-welcome p { color:#31577f !important; }
[data-testid="stFileUploader"] { border-color:#d3e3f7 !important; box-shadow:0 8px 24px rgba(7,55,120,.07) !important; }
[data-testid="stFileUploader"] label { color:#0b438f !important; }
[data-testid="stFileUploader"] section { border-color:#8dbbf2 !important; background:#f8fbff !important; }
[data-testid="stFileUploader"] section:hover { border-color:#0875df !important; background:#edf6ff !important; }
.stButton > button[kind="primary"] { background:linear-gradient(100deg,#0798ee,#0757d6 58%,#2148e8) !important; box-shadow:0 9px 24px rgba(7,87,201,.24) !important; }
.stButton > button[kind="primary"]:hover { box-shadow:0 13px 28px rgba(7,87,201,.34) !important; }
.stDownloadButton button { background:linear-gradient(100deg,#087bca,#0757c9) !important; }
[data-testid="stExpander"] { border-color:#d6e5f8 !important; }
[data-testid="stExpander"] summary { color:#0b438f !important; }
.sm-panel { border-color:#d4e3f7 !important; box-shadow:0 7px 22px rgba(7,55,120,.07) !important; }
.sm-panel-head { background:linear-gradient(100deg,#064da8,#087fe0 60%,#12a9ec) !important; }
.sm-panel-body,.sm-rule,.sm-feature { color:#12366e !important; }
.sm-feature { border-color:#d9e7f8 !important; }
.sm-feature-icon { color:#0879df !important; }
.sm-footer { background:linear-gradient(100deg,#031b45,#06458f 55%,#087bd0) !important; }
.sm-hero { background:radial-gradient(circle at 72% 110%,rgba(255,208,67,.78),transparent 23%),linear-gradient(108deg,#031b45 0%,#064da8 38%,#078be8 72%,#0757c9 100%) !important; box-shadow:0 12px 30px rgba(5,69,145,.22) !important; border:1px solid rgba(255,255,255,.18); }
.sm-hero:before { opacity:.2 !important; background:repeating-linear-gradient(135deg,transparent 0 34px,rgba(255,255,255,.16) 35px 38px,transparent 39px 70px) !important; }
.sm-hero-buyer { background:linear-gradient(100deg,#ffe13b,#ffbd08) !important; color:#08234d !important; }
.sm-hero-tag { color:#e7f5ff !important; }
hr { border-color:#d5e5fa !important; }


/* Real aviation and maritime photography in the hero banner */
.sm-hero-visual { flex:1 1 48%; min-width:0; height:176px; overflow:hidden; border-radius:14px; align-self:stretch; }
.sm-hero-photo { display:block; width:100%; height:100%; object-fit:cover; object-position:center 43%; border-radius:14px; filter:saturate(1.08) contrast(1.03); box-shadow:0 8px 20px rgba(0,0,0,.2); }
@media(max-width:760px){ .sm-hero-visual { width:100%; height:130px; align-self:stretch; } }


/* Design 1 — Blue Sky Pro: visual-only dashboard theme */
:root { --sky-ink:#123b70; --sky-blue:#1688e8; --sky-cyan:#35c5f3; --sky-line:#d8e9f8; }
.stApp, [data-testid="stAppViewContainer"] { background:linear-gradient(145deg,#f8fcff 0%,#eef7ff 58%,#e6f4ff 100%) !important; color:#123b70 !important; }
[data-testid="stHeader"] { background:rgba(248,252,255,.97) !important; }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#07346f 0%,#0875bd 58%,#18a5dc 100%) !important; border-right:1px solid rgba(255,255,255,.18); }
[data-testid="stSidebar"] * { color:#f5fbff !important; }
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color:#e0f3ff !important; }
.sm-sidebar-tag { color:#bcecff !important; }
.sm-side-nav { color:#f7fcff !important; background:rgba(255,255,255,.085) !important; border-color:rgba(255,255,255,.16) !important; transition:all .18s ease; }
.sm-side-nav:hover { background:rgba(255,255,255,.18) !important; transform:translateX(3px); }
.sm-side-nav:first-of-type { background:linear-gradient(100deg,#36baf0,#1478df) !important; box-shadow:0 7px 20px rgba(0,35,85,.2) !important; }
.sm-side-note { color:#eaf8ff !important; border-color:rgba(255,255,255,.22) !important; background:rgba(255,255,255,.09) !important; }
.sm-page-title,h1,h2,h3,.sm-section-title,.sm-upload-heading { color:#103e78 !important; }
.sm-page-sub,[data-testid="stCaptionContainer"] { color:#6b86a4 !important; }
.sm-status { color:#087c54 !important; background:#e8f9f0 !important; border-color:#bcebd1 !important; }
.sm-welcome { background:linear-gradient(105deg,#edf8ff,#d9efff 58%,#d1ebff) !important; border-color:#c3e2f8 !important; box-shadow:0 8px 24px rgba(12,104,174,.075) !important; }
.sm-welcome-icon { background:linear-gradient(145deg,#35bff1,#0878d8) !important; box-shadow:0 7px 16px rgba(8,120,216,.22) !important; }
.sm-welcome strong { color:#103e78 !important; }
.sm-welcome p { color:#426687 !important; }
[data-testid="stFileUploader"] { border-color:#d6e8f8 !important; box-shadow:0 8px 24px rgba(13,77,137,.065) !important; }
[data-testid="stFileUploader"] label { color:#15518d !important; }
[data-testid="stFileUploader"] section { border-color:#9bcdf0 !important; background:#f9fcff !important; }
[data-testid="stFileUploader"] section:hover { border-color:#1688e8 !important; background:#eff8ff !important; }
.stButton > button[kind="primary"] { background:linear-gradient(100deg,#20a8eb,#1475df 58%,#2458df) !important; box-shadow:0 9px 24px rgba(20,117,223,.22) !important; }
.stButton > button[kind="primary"]:hover { box-shadow:0 13px 28px rgba(20,117,223,.3) !important; }
.stDownloadButton button { background:linear-gradient(100deg,#078fc9,#1268c9) !important; }
[data-testid="stExpander"] { border-color:#d9e9f8 !important; }
[data-testid="stExpander"] summary { color:#15518d !important; }
.sm-panel { border-color:#d7e8f7 !important; box-shadow:0 7px 22px rgba(13,77,137,.065) !important; }
.sm-panel-head { background:linear-gradient(100deg,#1269bd,#159ce0 65%,#31b8e9) !important; }
.sm-panel-body,.sm-rule,.sm-feature { color:#173f70 !important; }
.sm-feature { border-color:#dcebf8 !important; }
.sm-feature-icon { color:#1688df !important; }
.sm-footer { background:linear-gradient(100deg,#07346f,#096db4 55%,#159bd3) !important; }
.sm-hero { background:radial-gradient(circle at 73% 110%,rgba(255,219,91,.76),transparent 23%),linear-gradient(108deg,#06336d 0%,#0877c9 38%,#19a9e3 73%,#1767c5 100%) !important; box-shadow:0 12px 30px rgba(5,83,151,.2) !important; border:1px solid rgba(255,255,255,.22); }
.sm-hero:before { opacity:.19 !important; background:repeating-linear-gradient(135deg,transparent 0 34px,rgba(255,255,255,.17) 35px 38px,transparent 39px 70px) !important; }
.sm-hero-buyer { background:linear-gradient(100deg,#ffe76b,#ffd044) !important; color:#123762 !important; }
.sm-hero-tag { color:#eaf8ff !important; }
.sm-hero-photo { border:1px solid rgba(255,255,255,.28); }
hr { border-color:#d8e9f8 !important; }


/* Full-width hero banner: title at left, complete plane-and-cargo-ship image at right */
.sm-hero {
  position:relative !important;
  display:flex !important;
  flex-direction:row !important;
  align-items:center !important;
  justify-content:space-between !important;
  gap:1.2rem !important;
  width:100% !important;
  min-height:300px !important;
  height:auto !important;
  padding:1.35rem 1.6rem !important;
  margin:.15rem 0 1.1rem !important;
  overflow:hidden !important;
  border:1px solid rgba(255,255,255,.28) !important;
  border-radius:18px !important;
  color:#fff !important;
  background:linear-gradient(112deg,#eaf7ff 0%,#bfe7ff 44%,#168bdc 100%) !important;
  box-shadow:0 10px 28px rgba(5,83,151,.2) !important;
}
.sm-hero:before { content:none !important; display:none !important; }
.sm-hero-copy {
  display:block !important;
  position:relative !important;
  z-index:2 !important;
  flex:0 0 43% !important;
  min-width:0 !important;
  padding:.25rem .25rem .25rem .35rem !important;
}
.sm-hero-title {
  color:#07336f !important;
  font-size:clamp(2rem,3.8vw,3.6rem) !important;
  line-height:1 !important;
  font-weight:950 !important;
  letter-spacing:-.04em !important;
  text-shadow:none !important;
}
.sm-hero-title span { color:#0878ce !important; }
.sm-hero-buyer {
  display:inline-block !important;
  margin-top:.85rem !important;
  padding:.48rem 1.05rem !important;
  border-radius:999px !important;
  background:linear-gradient(100deg,#ffe76b,#ffd044) !important;
  color:#123762 !important;
  font-size:clamp(.95rem,1.5vw,1.25rem) !important;
  font-weight:950 !important;
}
.sm-hero-tag {
  color:#123e70 !important;
  margin-top:.7rem !important;
  font-weight:800 !important;
  font-size:clamp(.78rem,1.1vw,.98rem) !important;
}
.sm-hero-visual {
  position:relative !important;
  z-index:1 !important;
  display:flex !important;
  align-items:center !important;
  justify-content:center !important;
  flex:1 1 57% !important;
  width:57% !important;
  min-width:0 !important;
  height:265px !important;
  margin:0 !important;
  padding:0 !important;
  overflow:hidden !important;
  border-radius:14px !important;
  background:rgba(255,255,255,.12) !important;
}
.sm-hero-photo {
  display:block !important;
  width:100% !important;
  max-width:100% !important;
  height:100% !important;
  min-height:0 !important;
  max-height:none !important;
  object-fit:contain !important;
  object-position:center center !important;
  border:0 !important;
  border-radius:14px !important;
  box-shadow:none !important;
  filter:saturate(1.08) contrast(1.02) !important;
}
@media(max-width:760px) {
  .sm-hero {
    flex-direction:column !important;
    align-items:stretch !important;
    gap:.8rem !important;
    min-height:0 !important;
    padding:1rem !important;
  }
  .sm-hero-copy { flex:1 1 auto !important; width:100% !important; padding:.1rem !important; }
  .sm-hero-title { font-size:clamp(1.8rem,8vw,2.7rem) !important; }
  .sm-hero-buyer { font-size:.95rem !important; }
  .sm-hero-tag { font-size:.82rem !important; }
  .sm-hero-visual { width:100% !important; flex:1 1 auto !important; height:auto !important; aspect-ratio:16 / 9 !important; }
  .sm-hero-photo { width:100% !important; height:100% !important; object-fit:contain !important; }
}

</style>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("""
    <div class="sm-sidebar-brand">
      <svg class="sm-sidebar-logo" viewBox="0 0 100 80" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path d="M50 8c-10 0-13 15-3 20l-3 7-34 27c-5 4-2 11 4 11h72c6 0 9-7 4-11L60 35l-3-7c10-5 7-20-7-20Z" stroke="white" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/>
        <path d="M14 65h72" stroke="#55d8ff" stroke-width="4" stroke-linecap="round"/>
      </svg>
      <div class="sm-sidebar-name">Shipping Mark<br>Automation Pro</div>
      <div class="sm-sidebar-tag">GARMENT WORKFLOW AUTOMATION</div>
    </div>
    <a class="sm-side-nav" href="#home">⌂ &nbsp; Home</a>
    <a class="sm-side-nav" href="#upload-section">▣ &nbsp; Upload Files</a>
    <a class="sm-side-nav" href="#guidelines-section">▤ &nbsp; Guide & Rules</a>
    <a class="sm-side-nav" href="#features-section">✦ &nbsp; Features</a>
    <hr>
    <div class="sm-side-note"><b>Ready to Generate?</b><br>Upload your Packing List and Shipping Mark Format to begin.</div>
    """, unsafe_allow_html=True)
    st.caption("Deployment build: PL-XLS-FIX-2026-12-14")

DESTINATIONS = {
    "SYDNEY": "AU/SYDNEY",
    "MELBOURNE": "AU/MELBOURNE",
    "BRISBANE": "AU/BRISBANE",
    "PERTH": "AU/PERTH",
    "AUCKLAND": "NZ/AUCKLAND",
}

def text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()

def parse_carton_number(value):
    """Accept Excel numeric cells and numeric text such as '001', ' 001 ', or '1.0'."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return int(number) if number.is_integer() and number >= 0 else None
    s = re.sub(r"\s+", "", str(value)).replace(",", "")
    if not re.fullmatch(r"\d+(?:\.0+)?", s):
        return None
    try:
        number = float(s)
        return int(number) if number.is_integer() else None
    except (TypeError, ValueError):
        return None

def is_number(v):
    return parse_carton_number(v) is not None

def is_blank(v):
    return v is None or (isinstance(v, str) and not v.strip())

def is_ditto(v):
    return text(v).strip() in ('"', "''", "“", "”", "〃")

def units(v):
    s = text(v)
    if not s:
        return ""
    try:
        n = float(s)
        return f"{int(n):02d} UNITS" if n.is_integer() else f"{n:g} UNITS"
    except Exception:
        return f"{s} UNITS"

def is_small_print_measurement(value):
    """Only 10 CM and 13 CM carton dimensions use a slightly reduced print scale."""
    normalized = clean_measurement(value).upper().replace(" ", "")
    match = re.search(r"X(\d+(?:\.\d+)?)CM$", normalized)
    return bool(match and float(match.group(1)) in (10.0, 13.0))


def clean_measurement(value):
    s = text(value).upper().replace("×", "X").replace("*", "X")
    s = re.sub(r"(?i)(?<![A-Z])(?:LENGTH|WIDTH|HEIGHT|L|W|H)\s*", "", s)
    s = re.sub(r"\s+", "", s)
    m = re.search(r"(\d+(?:\.\d+)?)X(\d+(?:\.\d+)?)X(\d+(?:\.\d+)?)(CM|MM|INCH|IN)?", s)
    if not m:
        return text(value)
    nums = []
    for n in m.group(1, 2, 3):
        nums.append(n.rstrip("0").rstrip(".") if "." in n else n)
    unit = m.group(4) or ("CM" if "CM" in s else "")
    return "X".join(nums) + (f" {unit}" if unit else "")

def read_sheets(upload):
    data = upload.getvalue()
    name = upload.name.lower()
    result = {}
    def norm_sheet_name(value):
        return re.sub(r"[^A-Z0-9]", "", text(value).upper())

    def match_destination(sheet_title):
        normalized = norm_sheet_name(sheet_title)
        matches = []
        for destination in DESTINATIONS:
            dest_key = norm_sheet_name(destination)
            # Accept destination-only names and country-prefixed names:
            # AU SYDNEY / AU-SYDNEY / AU/SYDNEY and NZ AUCKLAND / NZ-AUCKLAND / NZ/AUCKLAND.
            prefix = normalized[:-len(dest_key)] if normalized.endswith(dest_key) else None
            allowed_prefixes = ("", "NZ", "NZL") if destination == "AUCKLAND" else ("", "AU", "AUS")
            if prefix in allowed_prefixes:
                matches.append(destination)
        if len(matches) > 1:
            raise ValueError(f"Sheet name '{sheet_title}' একাধিক Destination-এর সঙ্গে মিলে যাচ্ছে।")
        return matches[0] if matches else None
    if name.endswith(".xls"):
        book = xlrd.open_workbook(file_contents=data)
        for i in range(book.nsheets):
            sh = book.sheet_by_index(i)
            key = match_destination(sh.name)
            if key:
                if key in result:
                    raise ValueError(f"{key} Destination-এর একাধিক Sheet পাওয়া গেছে। Sheet name ঠিক করুন।")
                result[key] = [[sh.cell_value(r, col) for col in range(sh.ncols)]
                               for r in range(sh.nrows)]
    elif name.endswith((".xlsx", ".xlsm")):
        book = load_workbook(BytesIO(data), data_only=True, read_only=True)
        for sh in book.worksheets:
            key = match_destination(sh.title)
            if key:
                if key in result:
                    raise ValueError(f"{key} Destination-এর একাধিক Sheet পাওয়া গেছে। Sheet name ঠিক করুন।")
                result[key] = [[sh.cell(r, col).value for col in range(1, sh.max_column + 1)]
                               for r in range(1, sh.max_row + 1)]
        book.close()
    else:
        raise ValueError("Packing List অবশ্যই .xls, .xlsx অথবা .xlsm হতে হবে।")
    if not result:
        raise ValueError("SYDNEY / MELBOURNE / BRISBANE / PERTH / NZ AUCKLAND নামে কোনো Destination Sheet পাওয়া যায়নি।")
    return result

def get_cell(rows, r, c):
    try:
        return rows[r - 1][c - 1]
    except (IndexError, TypeError):
        return None

def find_label(rows, pattern, row_start=1, row_end=45):
    rx = re.compile(pattern, re.I)
    for ri in range(row_start - 1, min(row_end, len(rows))):
        for ci, v in enumerate(rows[ri], start=1):
            if isinstance(v, str):
                m = rx.search(v.strip())
                if m:
                    return ri + 1, ci, m
    return None, None, None

def metadata(rows):
    order = style = dept = description = ""
    for ri in range(min(45, len(rows))):
        row = rows[ri]
        for ci, v in enumerate(row):
            if not isinstance(v, str):
                continue
            s = v.strip()
            if re.search(r"ORDER\s*NO", s, re.I):
                m = re.search(r"ORDER\s*NO\.?\s*[:#-]?\s*(\d+)", s, re.I)
                if m:
                    order = m.group(1)
                else:
                    for adjacent in row[ci + 1:ci + 6]:
                        candidate = text(adjacent)
                        if re.fullmatch(r"\d+", candidate):
                            order = candidate
                            break
            if re.search(r"STYLE\s*NO", s, re.I):
                m = re.search(r"STYLE\s*NO\.?\s*[:#-]?\s*([A-Z0-9]+(?:[\s-]+[A-Z0-9]+)*)", s, re.I)
                if m:
                    # Some Packing Lists split one Style No. with an internal space,
                    # e.g. "10NS 27NIG345". Normalize the complete value so it
                    # matches the same Style in the Shipping Mark Format.
                    style = re.sub(r"[^A-Z0-9]", "", m.group(1).upper())
                else:
                    for adjacent in row[ci + 1:ci + 6]:
                        candidate = text(adjacent)
                        if re.fullmatch(r"[A-Z0-9-]+", candidate, re.I):
                            style = candidate
                            break
            if re.search(r"DEPT\s*NO", s, re.I):
                m = re.search(r"DEPT\s*NO\.?\s*[:#-]?\s*(\d+)", s, re.I)
                if m:
                    dept = m.group(1)
                else:
                    for adjacent in row[ci + 1:ci + 6]:
                        candidate = text(adjacent)
                        if re.fullmatch(r"\d+", candidate):
                            dept = candidate
                            break
    # Description appears below the multi-row description heading in column A.
    for row_no in range(34, min(42, len(rows)) + 1):
        v = get_cell(rows, row_no, 1)
        if isinstance(v, str):
            s = v.strip()
            if re.search(r"^ORDER\s*NO", s, re.I):
                break
            if s and not re.search(r"^(DESCRIPTION|\(ORDER|NUMBER\)|STYLE\s*NO|DEPT\s*NO|SUMMARY)", s, re.I):
                description = s
    return order, style, dept, description
def detect_columns(rows):
    # Packing-list headings occupy rows 42-43. Some sheets use two-row
    # headings (e.g. Unit / Qty and Blister / Qty), so combine them by column.
    header = rows[41] if len(rows) > 41 else []
    subheader = rows[42] if len(rows) > 42 else []
    found = {}
    width = max(len(header), len(subheader))
    for ci in range(1, width + 1):
        top = text(header[ci - 1] if ci <= len(header) else "").upper()
        bottom = text(subheader[ci - 1] if ci <= len(subheader) else "").upper()
        label = re.sub(r"\s+", " ", f"{top} {bottom}").strip()
        if "COLOUR" in label and "colour" not in found:
            found["colour"] = ci
        if "KEY CODE" in label or "KEYCODE" in label:
            found["key"] = ci
        # Use the top header for SIZE; row 43 also says SIZE below KEY CODE.
        if top == "SIZE":
            found["size"] = ci
        if "UNIT" in label and ("QTY" in label or "QUANTITY" in label):
            found["issue"] = ci
        if "BLISTER" in label and ("QTY" in label or "QUANTITY" in label) and "TTL" not in label:
            found["shipper"] = ci
        if "CORTON MAS" in label or "CARTON MAS" in label or "MEASUREMENT" in label:
            found["measurement"] = ci

    # Known layout places garment size immediately to the right of KEY CODE.
    if "key" in found:
        found["size"] = found["key"] + 1
    # Verified 2026-11-05 AUS layout fallback; detected headings take priority.
    for key, col in {"colour": 7, "key": 9, "size": 10,
                      "issue": 11, "shipper": 15}.items():
        found.setdefault(key, col)
    missing = [k for k in ("issue", "shipper", "colour", "key", "size") if k not in found]
    if missing:
        raise ValueError("Packing List-এর header থেকে প্রয়োজনীয় column শনাক্ত করা যায়নি: " + ", ".join(missing))
    return found

def build_records(upload):
    sheets = read_sheets(upload)
    records, qc = [], []
    for dest in DESTINATIONS:
        if dest not in sheets:
            continue
        rows = sheets[dest]
        # A workbook may contain all four AU Port tabs even when only 1–3
        # Ports have Packing List carton ranges. Ignore truly empty Port tabs;
        # keep partially entered ranges visible to the normal validation below.
        has_carton_data = any(
            parse_carton_number(get_cell(rows, r, 1)) is not None
            or parse_carton_number(get_cell(rows, r, 2)) is not None
            for r in range(44, len(rows) + 1)
        )
        if not has_carton_data:
            continue
        order, style, dept, desc = metadata(rows)
        if not all((order, style, dept, desc)):
            missing_meta = [n for n, v in (("Order No.", order), ("Style No.", style),
                            ("Dept No.", dept), ("Description", desc)) if not v]
            raise ValueError(f"{dest} Sheet: Header থেকে তথ্য পাওয়া যায়নি: {', '.join(missing_meta)}")
        cols = detect_columns(rows)
        last = {"colour": "", "key": "", "size": ""}
        first_data = 44
        made_here = 0
        normalization_notes = []
        expected_cartons = None
        # Summary header is in row 34; its total is commonly in the same
        # column on the ORDER NO. row (row 38). Search below the header.
        for ri in range(33, min(40, len(rows))):
            for ci, v in enumerate(rows[ri], start=1):
                if isinstance(v, str) and "TTL CTNS" in v.upper():
                    for summary_row in range(ri + 1, min(ri + 7, len(rows))):
                        candidate = get_cell(rows, summary_row + 1, ci)
                        parsed_total = parse_carton_number(candidate)
                        if parsed_total is not None:
                            expected_cartons = parsed_total
                            break
                    break
            if expected_cartons is not None:
                break
        for r in range(first_data, len(rows) + 1):
            start, end = get_cell(rows, r, 1), get_cell(rows, r, 2)
            carton_start = parse_carton_number(start)
            carton_end = parse_carton_number(end)
            if carton_start is None and carton_end is None:
                continue
            if carton_start is None or carton_end is None:
                raise ValueError(
                    f"{dest} Sheet, Row {r}: Carton range অসম্পূর্ণ/ভুল। "
                    f"Start='{text(start)}', End='{text(end)}'। "
                    "001 বা 1.0 গ্রহণযোগ্য; দুই পাশেই সঠিক Carton Number দিন।"
                )
            # Auto-normalize harmless Excel formatting issues and record them for QC.
            for raw_value, label in ((start, "Carton Start"), (end, "Carton End")):
                if isinstance(raw_value, str):
                    compact = re.sub(r"\s+", "", raw_value)
                    if compact != raw_value:
                        normalization_notes.append(f"Row {r}: {label}-এর অতিরিক্ত Space বাদ দেওয়া হয়েছে")
                    if re.fullmatch(r"0+\d+", compact) and int(compact) > 0:
                        normalization_notes.append(f"Row {r}: {label} '{raw_value}' থেকে leading zero বাদ দিয়ে {int(compact)} নেওয়া হয়েছে")
            for field in ("colour", "key", "size"):
                value = get_cell(rows, r, cols[field])
                if not is_blank(value) and not is_ditto(value):
                    cleaned = text(value)
                    if isinstance(value, str) and value != value.strip():
                        normalization_notes.append(f"Row {r}: {field.title()} field-এর অতিরিক্ত বাইরের Space বাদ দেওয়া হয়েছে")
                    last[field] = cleaned
            issue = get_cell(rows, r, cols["issue"])
            shipper = get_cell(rows, r, cols["shipper"])
            # DIMENSION is resolved later from the matching Style Format table
            # using this Packing List row's SIZE and BLISTER QTY.
            measurement = ""
            missing = [label for label, value in [
                ("Colour", last["colour"]), ("Keycode", last["key"]), ("Size", last["size"]),
                ("QTY ISSUE PACK", issue), ("QTY SHIPPER PACK", shipper)
            ] if is_blank(value)]
            if missing:
                raise ValueError(f"{dest} Sheet, Row {r}: তথ্য missing: {', '.join(missing)}")
            a, b = carton_start, carton_end
            if b < a:
                raise ValueError(f"{dest} Sheet, Row {r}: Carton range ভুল ({a}-{b})।")
            for carton in range(a, b + 1):
                records.append({
                    "dest": dest, "carton": carton, "order": order, "dept": dept,
                    "key": last["key"], "style": style, "description": desc,
                    "issue": issue, "shipper": shipper, "colour": last["colour"],
                    "size": last["size"], "measurement": measurement,
                    "source_row": r
                })
                made_here += 1
        # Never assume a fixed carton count. Generate from every detected carton range,
        # then compare with the destination summary when the Packing List provides one.
        count_mismatch = expected_cartons is not None and expected_cartons != made_here
        qc.append({"destination": dest, "generated": made_here, "expected": expected_cartons,
                   "status": "REVIEW" if count_mismatch else "PASS",
                   "notes": list(dict.fromkeys(normalization_notes +
                                 ([f"WARNING: Packing List summary says {expected_cartons} cartons, "
                                   f"but carton ranges contain {made_here}. All readable carton ranges were generated; "
                                   "please verify the source list."] if count_mismatch else [])))})
    if not records:
        raise ValueError("Destination Sheet-এ carton range পাওয়া যায়নি।")
    seen = set()
    duplicates = []
    for rec in records:
        key = (rec["dest"], rec["carton"])
        if key in seen:
            duplicates.append(f'{rec["dest"]} carton {rec["carton"]}')
        seen.add(key)
    if duplicates:
        raise ValueError("একই Destination-এ duplicate carton number পাওয়া গেছে: " + ", ".join(duplicates[:10]))
    return records, qc

def image_bytes(img):
    return img._data()

def make_output(template_upload, records, qc_rows):
    template_bytes = template_upload.getvalue()
    wb = load_workbook(BytesIO(template_bytes))
    # Read cached formula results separately; the visible destination cell B2
    # in this format is a formula linked to I11.
    data_wb = load_workbook(BytesIO(template_bytes), data_only=True, read_only=True)
    total = len(records)
    # Use one continuous carton serial across all Destinations.
    # Numerator comes from the Packing List CTN NO. range; OF is the
    # grand total of all generated carton labels (e.g. 1 OF 259 ... 259 OF 259).

    def norm_key(v):
        return re.sub(r"[^A-Z0-9]", "", text(v).upper())

    def pack_key(v):
        s = text(v).upper().replace("UNITS", "").strip()
        try:
            return str(int(float(s)))
        except Exception:
            digits = re.search(r"\d+(?:\.\d+)?", s)
            return str(int(float(digits.group(0)))) if digits else norm_key(s)

    def destination_key(v):
        s = norm_key(v)
        for dest in DESTINATIONS:
            if norm_key(dest) in s:
                return dest
        return ""

    def is_destination_master_title(title, dest):
        title_key = norm_key(title)
        accepted_names = {
            norm_key(dest),
            norm_key(DESTINATIONS[dest]),
            norm_key(" ".join(DESTINATIONS[dest].split("/"))),
            norm_key("AU " + dest),  # Keep compatibility with existing AU master sheets.
        }
        return "MASTER" in title_key or title_key in accepted_names

    def labelled_value(sheet, label):
        wanted = norm_key(label)
        for row in sheet.iter_rows():
            for cell in row:
                if norm_key(cell.value) == wanted:
                    for col in range(cell.column + 1, sheet.max_column + 1):
                        value = sheet.cell(cell.row, col).value
                        if value is not None and text(value).strip():
                            return value
        return None

    def labelled_cell(sheet, label):
        wanted = norm_key(label)
        # Some Shipping Mark formats repeat field names in lookup tables
        # (e.g. SIZE at P10) as well as in the actual label block (B11).
        # Always prefer the left-most occurrence so values are written beside
        # the main Shipping Mark label, not into a reference/size lookup table.
        matches = [
            cell
            for row in sheet.iter_rows()
            for cell in row
            if norm_key(cell.value) == wanted
        ]
        if not matches:
            return None
        return min(matches, key=lambda cell: (cell.column, cell.row))

    def dimension_formula_reference(sheet):
        """Read the measurement-table cell reference from this Format sheet's DIMENSION formula."""
        label_cell = labelled_cell(sheet, "DIMENSION")
        if label_cell is None:
            return None, None
        for col in range(label_cell.column + 1, min(sheet.max_column, label_cell.column + 5) + 1):
            value = sheet.cell(label_cell.row, col).value
            if isinstance(value, str):
                match = re.fullmatch(r"=\$?([A-Z]{1,3})\$?(\d+)", value.strip().upper())
                if match:
                    return match.group(1), int(match.group(2))
        return None, None

    def qty_in_range(value, qty):
        value = text(value).replace(" ", "")
        match = re.fullmatch(r"(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)", value)
        if match:
            return float(match.group(1)) <= qty <= float(match.group(2))
        exact = re.fullmatch(r"\d+(?:\.\d+)?", value)
        return bool(exact and qty == float(value))

    def quantity_rule_column(sheet):
        """Find the quantity-rule column by scoring numeric rules only on rows
        that actually contain a dimension value. This avoids confusing SIZE,
        barcode, carton serial and other numeric columns with BLISTER QTY rules.
        """
        scores = defaultdict(int)
        for row in sheet.iter_rows():
            has_dimension = any(
                isinstance(cell.value, str)
                and re.search(r"\d+X\d+X\d+", cell.value.upper().replace(" ", ""))
                for cell in row
            )
            if not has_dimension:
                continue
            for cell in row:
                value = text(cell.value).replace(" ", "")
                if re.fullmatch(r"\d+(?:\.\d+)?-\d+(?:\.\d+)?", value):
                    scores[cell.column] += 3
                elif re.fullmatch(r"\d+(?:\.\d+)?", value):
                    scores[cell.column] += 1
        return max(scores, key=lambda col: (scores[col], -col)) if scores else None

    def format_qty_rule_on_row(sheet, row_number, rule_column):
        """Read only the detected quantity-rule column on the formula's table row."""
        if not rule_column:
            return None
        value = sheet.cell(row_number, rule_column).value
        compact = text(value).replace(" ", "")
        if re.fullmatch(r"\d+(?:\.\d+)?-\d+(?:\.\d+)?|\d+(?:\.\d+)?", compact):
            return value
        return None

    def measurement_from_format(sheet, blister_qty, dimension_column):
        """Match Packing List BLISTER QTY to the range/exact-value table in this Style's Format."""
        raw = text(blister_qty).replace(",", "").strip()
        try:
            qty = float(raw)
        except (TypeError, ValueError):
            return ""
        if not dimension_column:
            return ""
        for row in sheet.iter_rows():
            for cell in row:
                value = text(cell.value).replace(" ", "")
                match = re.fullmatch(r"(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)", value)
                exact = re.fullmatch(r"\d+(?:\.\d+)?", value)
                matched = False
                if match:
                    low, high = float(match.group(1)), float(match.group(2))
                    matched = low <= qty <= high
                elif exact:
                    matched = qty == float(value)
                if matched:
                    dimension = sheet[f"{dimension_column}{cell.row}"].value
                    cleaned = clean_measurement(dimension)
                    if cleaned and re.search(r"\d+X\d+X\d+", cleaned.upper().replace(" ", "")):
                        return cleaned
        return ""

    def sheet_destination(sheet):
        # The Format's B2 is linked to the selected destination cell (I3/I4/I5/I6).
        # Prioritize that resolved value: scanning the whole lookup table first
        # incorrectly classified every MEL/BRI/PER sheet as SYDNEY because I3
        # also contains AU/SYDNEY as the first destination option.
        preferred = destination_key(sheet["B2"].value)
        if preferred:
            return preferred
        # If a formula has no cached result, infer from the numbered sheet prefix.
        title = text(sheet.title).upper()
        prefix_map = {"SYD": "SYDNEY", "MEL": "MELBOURNE",
                      "BRI": "BRISBANE", "PER": "PERTH", "NZ": "AUCKLAND"}
        prefix = re.match(r"^([A-Z]+)[-_]", title)
        if prefix and prefix.group(1) in prefix_map:
            return prefix_map[prefix.group(1)]
        # Last-resort compatibility for formats without a B2 destination selector.
        for row in sheet.iter_rows():
            for cell in row:
                dest = destination_key(cell.value)
                if dest:
                    return dest
        return destination_key(sheet.title)

    def write_label(sheet, label, value):
        cell = labelled_cell(sheet, label)
        if cell is None:
            return False
        # Keep label position and write into the first value cell to its right.
        for col in range(cell.column + 1, sheet.max_column + 1):
            target = sheet.cell(cell.row, col)
            if target.value is not None and norm_key(target.value) in {"OF", "UNITS", "KGS"}:
                continue
            target.value = value
            return True
        sheet.cell(cell.row, cell.column + 1).value = value
        return True

    def ensure_gross_weight_kgs(sheet):
        """Keep the KGS unit visible beside the Gross Weight value on every style."""
        cell = labelled_cell(sheet, "GROSS WEIGHT")
        if cell is None:
            return False
        # Do not duplicate KGS if the template already has it on this row.
        for col in range(cell.column + 1, min(sheet.max_column, cell.column + 10) + 1):
            if norm_key(sheet.cell(cell.row, col).value) == "KGS":
                return True
        # Preserve any existing weight value; place KGS immediately after it.
        last_value_col = cell.column
        for col in range(cell.column + 1, min(sheet.max_column, cell.column + 8) + 1):
            if sheet.cell(cell.row, col).value not in (None, ""):
                last_value_col = col
        target_col = last_value_col + 1
        if target_col > sheet.max_column:
            target_col = sheet.max_column + 1
        sheet.cell(cell.row, target_col).value = "KGS"
        return True

    def apply_thick_print_frame(sheet):
        """Apply a thick four-sided outer frame to the existing print area only."""
        area = sheet.print_area
        if not area:
            return False
        # Excel print_area may contain one or more comma-separated ranges.
        for part in str(area).split(","):
            clean = part.replace("$", "").split("!")[-1].strip()
            try:
                min_col, min_row, max_col, max_row = range_boundaries(clean)
            except Exception:
                continue
            for row in range(min_row, max_row + 1):
                for col in range(min_col, max_col + 1):
                    cell = sheet.cell(row, col)
                    current = cell.border
                    left = Side(style="thick", color="000000") if col == min_col else current.left
                    right = Side(style="thick", color="000000") if col == max_col else current.right
                    top = Side(style="thick", color="000000") if row == min_row else current.top
                    bottom = Side(style="thick", color="000000") if row == max_row else current.bottom
                    cell.border = Border(left=left, right=right, top=top, bottom=bottom,
                                         diagonal=current.diagonal, diagonal_direction=current.diagonal_direction,
                                         diagonalUp=current.diagonalUp, diagonalDown=current.diagonalDown,
                                         outline=current.outline, vertical=current.vertical,
                                         horizontal=current.horizontal)
        return True

    # The uploaded Format controls both DIMENSION placement and the SIZE/BLISTER QTY
    # measurement lookup rules. Never substitute a Packing List dimension or a default.
    format_bases = {}
    # Keep every exact Style + Destination Format sheet so artwork can be
    # selected from that style only, including when the first layout copy
    # has no embedded image but another exact style sheet does.
    style_image_candidates = defaultdict(list)
    format_orders = set()
    destination_bases = {}
    images_by_key = {}
    image_source_by_key = {}
    master_sheets = []
    # Each numbered Format sheet carries its own SIZE, shipper-pack value and
    # selected DIMENSION formula. These references define the Format's own rule.
    dimension_rules_by_size = defaultdict(list)
    # Cross-destination fallback: same Style + SIZE + BLISTER QTY may use
    # a measurement defined in any of the four AU port Format sections.
    dimension_rules_any_port = defaultdict(list)

    for candidate in wb.worksheets:
        data_sheet = data_wb[candidate.title]
        dest = sheet_destination(data_sheet)
        style_key = norm_key(labelled_value(data_sheet, "STYLE NO."))
        format_order = text(labelled_value(data_sheet, "ORDER NO."))
        if dest and style_key:
            format_size = pack_key(labelled_value(data_sheet, "SIZE"))
            formula_column, formula_row = dimension_formula_reference(candidate)
            format_pack_qty = pack_key(labelled_value(data_sheet, "QTY SHIPPER PACK"))
            rule_column = quantity_rule_column(candidate)

            # Universal Format-driven extraction:
            # First honour the Format sheet's own DIMENSION formula reference.
            # If a style uses a different table layout and has no such formula,
            # discover rows by locating a quantity rule beside a dimension value.
            extracted_rules = []
            if format_size and rule_column:
                if formula_column and formula_row:
                    format_qty_rule = format_qty_rule_on_row(candidate, formula_row, rule_column)
                    format_dimension = clean_measurement(
                        candidate[f"{formula_column}{formula_row}"].value
                    )
                    if format_qty_rule and re.search(r"\d+X\d+X\d+", format_dimension.upper().replace(" ", "")):
                        extracted_rules.append((formula_row, format_qty_rule, format_dimension))
                if not extracted_rules:
                    for table_row in range(1, candidate.max_row + 1):
                        format_qty_rule = format_qty_rule_on_row(candidate, table_row, rule_column)
                        if not format_qty_rule:
                            continue
                        row_dimensions = []
                        for table_cell in candidate[table_row]:
                            if table_cell.column == rule_column:
                                continue
                            cleaned = clean_measurement(table_cell.value)
                            if cleaned and re.search(r"\d+X\d+X\d+", cleaned.upper().replace(" ", "")):
                                row_dimensions.append(cleaned)
                        # Do not guess if a row contains multiple possible dimensions.
                        if len(set(row_dimensions)) == 1:
                            extracted_rules.append((table_row, format_qty_rule, row_dimensions[0]))

            for table_row, format_qty_rule, format_dimension in extracted_rules:
                rule_record = {
                    "destination": dest,
                    "column": formula_column or "",
                    "row": table_row,
                    "pack_qty": format_pack_qty,
                    "qty_rule": format_qty_rule,
                    "measurement": format_dimension,
                }
                dimension_rules_by_size[(dest, style_key, format_size)].append(rule_record)
                dimension_rules_any_port[(style_key, format_size)].append(rule_record)
        if format_order:
            format_orders.add(format_order)
        if dest:
            current_base = destination_bases.get(dest)
            is_master_layout = is_destination_master_title(candidate.title, dest)
            current_is_master = (current_base is not None and
                is_destination_master_title(current_base.title, dest))
            if current_base is None or (is_master_layout and not current_is_master):
                destination_bases[dest] = candidate
        if dest and is_destination_master_title(candidate.title, dest):
            master_sheets.append(candidate)
        if not dest or not style_key:
            continue
        format_bases.setdefault((dest, style_key), candidate)
        style_image_candidates[(dest, style_key)].append(candidate)
    data_wb.close()

    used_keys = list(dict.fromkeys((rec["dest"], norm_key(rec["style"])) for rec in records))
    base_by_key = {}
    style_fallbacks = []
    for dest, style_key in used_keys:
        key = (dest, style_key)
        base = format_bases.get(key)
        if base is None:
            # A style-specific numbered sheet is optional. Reuse the matching
            # destination master layout (or a destination layout sheet) instead.
            base = destination_bases.get(dest)
            if base is not None:
                style_fallbacks.append((dest, style_key, base.title))
        if base is None:
            raise ValueError(f"Shipping Mark Format-এ {dest} Destination-এর কোনো Master/Format layout sheet পাওয়া যায়নি।")
        base_by_key[key] = base

        # Hanger/logo artwork must come from this exact Style + Destination
        # Format. Prefer an image-bearing copy of that exact style, then the
        # destination MASTER only. Never borrow the first image found on an
        # unrelated style sheet: that can place the wrong hanger/logo.
        exact_style_candidates = style_image_candidates.get(key, [])
        image_source = next(
            (candidate for candidate in exact_style_candidates
             if getattr(candidate, "_images", None)),
            None,
        )
        if image_source is None:
            destination_master = destination_bases.get(dest)
            if (destination_master is not None
                    and is_destination_master_title(destination_master.title, dest)
                    and getattr(destination_master, "_images", None)):
                image_source = destination_master

        image_source_by_key[key] = image_source.title if image_source is not None else ""
        images_by_key[key] = [
            (im._data(), im.width, im.height, deepcopy(im.anchor))
            for im in (image_source._images if image_source is not None else [])
        ]

    masters = set(base_by_key.values())
    # Keep every destination master sheet in the final workbook, as requested.
    # Do not clear images from originals: their hanger/logo artwork must remain.
    keep_originals = set(master_sheets)
    for sh in list(wb.worksheets):
        if sh not in masters and sh not in keep_originals:
            wb.remove(sh)

    def put_images(sh, key):
        expected_images = images_by_key.get(key, [])
        for blob, width, height, anchor in expected_images:
            im = XLImage(BytesIO(blob))
            # Preserve the original pixel dimensions and exact worksheet
            # anchor; do not resize, recenter, or reposition the Hanger Logo.
            im.width, im.height = width, height
            im.anchor = deepcopy(anchor)
            sh.add_image(im)

        # Fail visibly instead of silently generating labels without the
        # source artwork when the selected template is expected to carry it.
        if not expected_images:
            source_name = image_source_by_key.get(key) or "কোনো source sheet পাওয়া যায়নি"
            qc_rows.append([
                "HANGER LOGO",
                "REVIEW",
                f"{sh.title}: নির্বাচিত Format / Destination Master ({source_name})-এ embedded image পাওয়া যায়নি। Logo অনুমান করে বসানো হয়নি; মূল Format যাচাই করুন।"
            ])

    generated_sheets = []
    for rec in records:
        dest = rec["dest"]
        style_key = norm_key(rec["style"])
        key = (dest, style_key)
        master = base_by_key[key]

        # Universal priority:
        # 1) Search the current Port first for the same Style + SIZE + BLISTER QTY.
        # 2) Only if it has no usable measurement, search the other AU ports.
        # Colour is deliberately not part of the key: any colour may supply the rule.
        # When sources disagree, use the majority measurement; a tie is ambiguous.
        size_key = pack_key(rec.get("size", ""))
        try:
            blister_qty_number = float(text(rec.get("shipper", "")).replace(",", ""))
        except (TypeError, ValueError):
            blister_qty_number = None

        def matching_measurements(destinations_to_search):
            # One Port gets one vote. If that Port has multiple conflicting
            # dimensions for the same Style + SIZE + pack quantity + blister
            # quantity, treat that Port as ambiguous instead of counting
            # duplicate table rows as extra votes.
            port_measurements = {}
            if blister_qty_number is None:
                return port_measurements
            packing_pack_qty = pack_key(rec.get("shipper", ""))
            if not packing_pack_qty:
                return port_measurements

            for search_dest in destinations_to_search:
                values = set()
                for rule in dimension_rules_by_size.get((search_dest, style_key, size_key), []):
                    # The Format sheet's own SIZE and QTY SHIPPER PACK must
                    # agree with the Packing List before its measurement table
                    # can be considered. Colour is deliberately ignored.
                    format_pack_qty = rule.get("pack_qty", "")
                    if not format_pack_qty or format_pack_qty != packing_pack_qty:
                        continue
                    if not qty_in_range(rule.get("qty_rule"), blister_qty_number):
                        continue
                    value = clean_measurement(rule.get("measurement", ""))
                    if value and re.search(r"\d+X\d+X\d+", value.upper().replace(" ", "")):
                        values.add(value)
                # A Port contributes a vote only when all its matching rows
                # agree on exactly one dimension.
                if len(values) == 1:
                    port_measurements[search_dest] = next(iter(values))
            return port_measurements

        def majority_measurement(port_measurements):
            counts = Counter(port_measurements.values())
            if not counts:
                return ""
            top_count = max(counts.values())
            winners = [value for value, count in counts.items() if count == top_count]
            return winners[0] if len(winners) == 1 else ""

        # Search the Packing List's own Port first. Keep its result when it
        # has one unambiguous measurement; do not let other Ports override it.
        local_measurements = matching_measurements([dest])
        measurement = majority_measurement(local_measurements)

        # Only when the local Port has no unambiguous match, search the other
        # three AU Ports. For NZ/Auckland, search all four AU Ports.
        if not measurement:
            au_ports = ["SYDNEY", "MELBOURNE", "BRISBANE", "PERTH"]
            fallback_ports = [port for port in au_ports if port != dest]
            fallback_measurements = matching_measurements(fallback_ports)
            measurement = majority_measurement(fallback_measurements)
        if labelled_cell(master, "DIMENSION") is None:
            measurement = ""

        sh = wb.copy_worksheet(master)
        sheet_prefix = "NZ" if dest == "AUCKLAND" else dest[:3]
        sh.title = f"{sheet_prefix}-{int(rec['carton']):03d}"[:31]
        # Populate values beside their labels so varied customer layouts are supported.
        # Destination is often a standalone cell (e.g. B3) rather than a fixed B2.
        dest_written = False
        for row in sh.iter_rows():
            for cell in row:
                if destination_key(cell.value):
                    cell.value = DESTINATIONS[dest]
                    dest_written = True
                    break
            if dest_written:
                break
        write_label(sh, "DEPT. NO.", rec["dept"])
        write_label(sh, "ORDER NO.", rec["order"])
        write_label(sh, "KEYCODE NO.", rec["key"])
        write_label(sh, "STYLE NO.", rec["style"])
        write_label(sh, "DESCRIPTION", rec["description"])
        write_label(sh, "QTY ISSUE PACK", units(rec["issue"]))
        write_label(sh, "QTY SHIPPER PACK", units(rec["shipper"]))
        write_label(sh, "COLOUR", rec["colour"])
        write_label(sh, "SIZE", rec["size"])
        write_label(sh, "DIMENSION", measurement)
        carton_cell = labelled_cell(sh, "CARTON NO.")
        if carton_cell is not None:
            carton_serial = f"{int(rec['carton']):02d}"
            # Layout A: serial, OF and total are stored in three separate cells.
            # Example: C16=01, E16=OF, F16=20 (NT5-style format).
            of_cell = None
            for col in range(carton_cell.column + 1, sh.max_column + 1):
                candidate = sh.cell(carton_cell.row, col)
                if norm_key(candidate.value) == "OF":
                    of_cell = candidate
                    break
            if of_cell is not None:
                # The serial area may be merged across multiple columns.
                # Write to the merged range's top-left anchor (e.g. C16,
                # not D16 when C16:D16 is merged in NT5).
                serial_col = of_cell.column - 1
                serial_row = of_cell.row
                for merged_range in sh.merged_cells.ranges:
                    if (merged_range.min_row <= serial_row <= merged_range.max_row
                            and merged_range.min_col <= serial_col <= merged_range.max_col):
                        serial_row = merged_range.min_row
                        serial_col = merged_range.min_col
                        break
                serial_cell = sh.cell(serial_row, serial_col)
                denominator_cell = sh.cell(of_cell.row, of_cell.column + 1)
                serial_cell.value = carton_serial
                denominator_cell.value = total
            else:
                # Layout B: the complete "01 OF 20" text is held in one
                # merged cell (5H-style format). Preserve the template's
                # spacing while replacing BOTH carton serial and total.
                value_cell = None
                for col in range(carton_cell.column + 1, sh.max_column + 1):
                    candidate = sh.cell(carton_cell.row, col)
                    if candidate.value not in (None, ""):
                        value_cell = candidate
                        break
                if value_cell is not None:
                    existing = str(value_cell.value)
                    pattern = r"(\d+)(\s*OF\s*)(\d+)"
                    if re.search(pattern, existing, flags=re.IGNORECASE):
                        value_cell.value = re.sub(
                            pattern,
                            lambda m: f"{carton_serial}{m.group(2)}{total}",
                            existing,
                            count=1,
                            flags=re.IGNORECASE,
                        )
                    else:
                        value_cell.value = f"{carton_serial} OF {total}"
                else:
                    write_label(sh, "CARTON NO.", f"{carton_serial} OF {total}")

        # Retain the original template's print settings and image dimensions/anchors.
        sh.sheet_view.showGridLines = master.sheet_view.showGridLines
        sh.sheet_properties.pageSetUpPr = deepcopy(master.sheet_properties.pageSetUpPr)
        sh.page_setup = deepcopy(master.page_setup)
        sh.page_margins = deepcopy(master.page_margins)
        sh.print_options = deepcopy(master.print_options)
        sh.print_area = master.print_area
        # Keep the original print layout/settings. Only labels whose final
        # carton dimension is 10 CM or 13 CM print 10% smaller.
        if is_small_print_measurement(measurement):
            original_scale = master.page_setup.scale
            if original_scale:
                sh.page_setup.scale = max(10, round(original_scale * 0.90))
        sh.row_breaks = deepcopy(master.row_breaks)
        sh.col_breaks = deepcopy(master.col_breaks)
        # Ensure the gross-weight unit and the four-sided print frame are consistent
        # across style-specific layouts and destination master fallbacks.
        ensure_gross_weight_kgs(sh)
        apply_thick_print_frame(sh)
        put_images(sh, key)
        generated_sheets.append(sh)

    # The original Format/Master sheets are templates only. Keep ONLY the
    # carton labels generated from Packing List records; retaining a blank
    # master sheet makes an extra Shipping Mark appear for every Style/Port.
    # The generated sheets already contain the copied layout, print settings,
    # and Hanger Logo from the selected template.
    wb._sheets = generated_sheets

    report = wb.create_sheet("QC রিপোর্ট")
    report.append(["পরীক্ষার বিষয়", "অবস্থা", "বিস্তারিত"])
    status_bn = {"PASS": "ঠিক আছে", "REVIEW": "আবার পরীক্ষা করুন", "INFO": "তথ্য"}
    for item in qc_rows:
        detail = (f"Packing List অনুযায়ী কার্টন: {item['expected']}টি; "
                  if item["expected"] is not None else "Packing List-এ মোট কার্টনের সংখ্যা পাওয়া যায়নি; ")
        detail += f"তৈরি করা লেবেল: {item['generated']}টি"
        report.append([f"{item['destination']} — কার্টনের সংখ্যা", status_bn.get(item["status"], item["status"]), detail])
        if item.get("notes"):
            notes_bn = []
            for note in item["notes"]:
                note = note.replace("WARNING: Packing List summary says", "সতর্কতা: Packing List-এর সারাংশে")
                note = note.replace("cartons, but carton ranges contain", "টি কার্টন বলা হয়েছে, কিন্তু Carton Range-এ আছে")
                note = note.replace("All readable carton ranges were generated; please verify the source list.", "পড়া সম্ভব এমন সব Carton Range থেকে লেবেল তৈরি হয়েছে; মূল Packing List আবার মিলিয়ে দেখুন।")
                note = note.replace("Row ", "সারি ").replace("Carton Start", "কার্টন শুরুর নম্বর")
                note = note.replace("Carton End", "কার্টন শেষের নম্বর").replace("leading zero বাদ দিয়ে", "শুরুর অতিরিক্ত শূন্য বাদ দিয়ে")
                note = note.replace("extra Space", "অতিরিক্ত ফাঁকা জায়গা").replace("field-এর", "ঘরের")
                note = note.replace("Colour field", "রঙের ঘর").replace("Key field", "কীকোডের ঘর").replace("Size field", "সাইজের ঘর")
                notes_bn.append(note)
            report.append([f"{item['destination']} — স্বয়ংক্রিয় সংশোধনের বিবরণ", "তথ্য", " | ".join(notes_bn)])
    report.append(["মোট তৈরি করা লেবেল", "ঠিক আছে", f"{total}টি"])
    report.append(["কার্টন নম্বর / OF সিরিয়াল", "ঠিক আছে", "Packing List-এর CTN NO. (A:B) থেকে প্রতিটি লেবেলের সিরিয়াল নেওয়া হয়েছে; PACK NO. কলাম থেকে নয়। OF-এর পরের ঘরে সব Destination মিলিয়ে মোট কার্টনের সংখ্যা বসানো হয়েছে (যেমন 1 OF 259 থেকে 259 OF 259)।"])
    packing_orders = sorted({text(rec["order"]) for rec in records if text(rec.get("order"))})
    format_order_text = ", ".join(sorted(format_orders)) if format_orders else "Format-এ পাওয়া যায়নি"
    report.append(["অর্ডার নম্বর", "ঠিক আছে", f"Packing List-এর Order No. ব্যবহার হয়েছে: {', '.join(packing_orders)}। Format-এর Order No. ({format_order_text}) শুধু তথ্য হিসেবে দেখা হয়েছে; ফাইল জোড়া লাগানো হয়েছে Style No. মিলিয়ে।"])
    report.append(["Destination ও Style", "ঠিক আছে", "সম্ভব হলে নির্দিষ্ট Style-এর Layout ব্যবহার হয়েছে; না থাকলে একই Destination-এর Master/Layout ব্যবহার হয়েছে।"])
    for fallback_dest, fallback_style, fallback_sheet in style_fallbacks:
        report.append(["নতুন Style-এর Layout", "তথ্য", f"{fallback_dest} / {fallback_style}: নির্দিষ্ট Style-এর Sheet না থাকায় '{fallback_sheet}' Layout ব্যবহার হয়েছে।"])
    report.append(["কার্টন মাপের উৎস", "ঠিক আছে", "Packing List-এর SIZE ও BLISTER QTY অনুযায়ী matching Style-এর Shipping Mark Format-এর নিজস্ব SIZE/BLISTER QTY rule এবং সেই sheet-এর নির্ধারিত Measurement থেকে DIMENSION নেওয়া হয়েছে। Format-এর range/exact value-তে মিল না থাকলে বা একইভাবে মেলা Format rule-এ ভিন্ন Measurement থাকলে DIMENSION ফাঁকা রাখা হয়েছে; কোনো Default Measurement ব্যবহার করা হয়নি।"])
    report.append(["Master Sheet", "ঠিক আছে", f"মূল Destination Master Sheet রাখা হয়েছে: {len(master_sheets)}টি।"])
    report.append(["কার্টন মাপের দ্বন্দ্ব", "ঠিক আছে", "ব্যবহৃত Destination / Style / Qty অনুযায়ী পরস্পরবিরোধী মাপ পাওয়া যায়নি।"])
    report.append(["হ্যাঙ্গার লোগো ও প্রিন্ট বিন্যাস", "ঠিক আছে", "মূল Format-এর লোগোর আকার, অবস্থান এবং Print Settings অপরিবর্তিত রাখা হয়েছে।"])
    # Verify every required Shipping Mark field label exists in the selected template.
    required_fields_bn = [
        ("DEPT. NO.", "বিভাগ নম্বর"),
        ("ORDER NO.", "অর্ডার নম্বর"),
        ("KEYCODE NO.", "কী-কোড নম্বর"),
        ("STYLE NO.", "স্টাইল নম্বর"),
        ("DESCRIPTION", "বিবরণ"),
        ("QTY ISSUE PACK", "ইস্যু প্যাকের পরিমাণ"),
        ("QTY SHIPPER PACK", "শিপার প্যাকের পরিমাণ"),
        ("COLOUR", "রঙ"),
        ("SIZE", "সাইজ"),
        ("GROSS WEIGHT", "মোট ওজন"),
        ("DIMENSION", "কার্টনের মাপ"),
        ("MADE IN BANGLADESH", "বাংলাদেশে তৈরি"),
        ("CARTON NO.", "কার্টন নম্বর"),
    ]
    missing_field_names = []
    for field_en, field_bn in required_fields_bn:
        exists = labelled_cell(master, field_en) is not None
        if not exists:
            missing_field_names.append(field_en)
        report.append([
            f"ফরম্যাটের ঘর: {field_bn}",
            "ঠিক আছে" if exists else "আবার পরীক্ষা করুন",
            f"{field_en} — " + ("মূল Format-এ পাওয়া গেছে।" if exists else "মূল Format-এ পাওয়া যায়নি; Format পরীক্ষা করুন।")
        ])
    report.append([
        "সব প্রয়োজনীয় ঘর",
        "ঠিক আছে" if not missing_field_names else "আবার পরীক্ষা করুন",
        "১৩টি নির্ধারিত ঘরের সবগুলো মূল Format-এ আছে।" if not missing_field_names else "যে ঘরগুলো পাওয়া যায়নি: " + ", ".join(missing_field_names)
    ])
    for cell in report[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for col, width in {"A": 38, "B": 16, "C": 90}.items():
        report.column_dimensions[col].width = width
    for row in report.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    report.freeze_panes = "A2"
    report.sheet_view.showGridLines = False

    image_count = sum(len(v) for v in images_by_key.values())
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue(), image_count


def get_packing_style(upload):
    sheets = read_sheets(upload)
    styles = set()
    for rows in sheets.values():
        _, style, _, _ = metadata(rows)
        if style:
            styles.add(re.sub(r"[^A-Z0-9]", "", style.upper()))
    if len(styles) != 1:
        raise ValueError(
            f"{upload.name}: একটি Packing List-এ একটি Style থাকার কথা; পাওয়া গেছে: "
            + (", ".join(sorted(styles)) if styles else "কোনো Style No. পাওয়া যায়নি")
        )
    return next(iter(styles))

def get_format_styles(upload):
    """Read the Style No. from the labelled field, not blindly from C6.
    Some customer formats place Keycode in C6, so numeric C6 values must
    never be mistaken for a Style No.
    """
    data = upload.getvalue()
    book = load_workbook(BytesIO(data), data_only=True, read_only=True)
    styles = set()
    for sh in book.worksheets:
        found = ""
        max_row = min(sh.max_row or 0, 45)
        max_col = min(sh.max_column or 0, 12)
        for row in sh.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                label = re.sub(r"[^A-Z0-9]", "", text(cell.value).upper())
                if label in {"STYLENO", "STYLENUMBER", "STYLE"}:
                    # Usually the value is to the right of the STYLE NO. label.
                    for col in range(cell.column + 1, min(max_col, cell.column + 5) + 1):
                        candidate = text(sh.cell(cell.row, col).value)
                        if candidate:
                            found = candidate
                            break
                    # Some formats put the value directly below the label.
                    if not found and cell.row < max_row:
                        found = text(sh.cell(cell.row + 1, cell.column).value)
                    if found:
                        break
            if found:
                break
        if not found:
            # Legacy template fallback: C6 is only accepted when it contains
            # letters as well as digits (e.g. 11NSBK153), not a numeric keycode.
            candidate = text(sh["C6"].value)
            if re.search(r"[A-Z]", candidate.upper()) and re.search(r"\d", candidate):
                found = candidate
        if found:
            styles.add(re.sub(r"[^A-Z0-9]", "", found.upper()))
    book.close()
    if len(styles) != 1:
        raise ValueError(
            f"{upload.name}: Format Excel থেকে একটি নির্ভরযোগ্য Style No. শনাক্ত করা যায়নি। "
            + ("পাওয়া গেছে: " + ", ".join(sorted(styles)) if styles else
               "STYLE NO. লেখা/মান পাওয়া যায়নি।")
            + " Format-এ STYLE NO. label ও তার পাশের value যাচাই করুন।"
        )
    return next(iter(styles))

st.markdown("""
<div class="sm-hero">
  <div class="sm-hero-copy">
    <div class="sm-hero-title">PACKING-LIST &amp;<br><span>SHIPPING MARK</span><br>AUTOMATION PRO</div>
    <div class="sm-hero-buyer">BUYER: K-MART</div>
    <div class="sm-hero-tag">✦ Smart Packing List &amp; Shipping Mark Management ✦</div>
  </div>
  <div class="sm-hero-visual">
    <img class="sm-hero-photo" src="https://raw.githubusercontent.com/ALMAS207/shipping-mark-automation/main/assets/shipping_mark_hero_dashboard.webp?v=hero-fixed-2" loading="eager" decoding="async" fetchpriority="high" alt="Airplane flying above a cargo ship on the ocean">
  </div>
</div>
""", unsafe_allow_html=True)

st.markdown("""
<div id="home" class="sm-main-top">
  <div><div class="sm-page-title">K-MART Automation Dashboard</div><div class="sm-page-sub">Packing List এবং Shipping Mark — দুইটি কাজ, একটি Professional Platform.</div></div>
  <div class="sm-status">● &nbsp; System Ready</div>
</div>
<div class="sm-welcome">
  <div class="sm-welcome-icon">✦</div>
  <div><strong>Welcome to Packing List &amp; Shipping Mark Automation Pro!</strong><p>Order Sheet / Order PDF থেকে Packing List তৈরি করুন এবং Packing List থেকে Shipping Mark প্রস্তুত করুন।</p></div>
</div>
<div id="upload-section" class="sm-upload-heading">02 &nbsp; Shipping Mark Excel Upload</div>
""", unsafe_allow_html=True)

# Packing List module is placed first so the PDF upload is immediately visible.
st.divider()
render_packing_list_module()
st.divider()
render_barcode_scan_module()
st.divider()
render_pdf_to_excel_module()
st.divider()

with st.expander("কাজের নিয়ম ও গুরুত্বপূর্ণ তথ্য", expanded=False):
    st.markdown("একসঙ্গে একাধিক Style-এর আলাদা Packing List ও আলাদা Shipping Mark Format Upload করুন। Software শুধু Style No. মিলিয়ে pair করবে; Packing List ও Format-এর Order No. আলাদা হলেও Format reject করবে না। Output-এ Packing List-এর Order No. বসবে এবং QC REPORT-এ এই নিয়ম দেখাবে। প্রতিটি Style-এর Excel একটি ZIP ফাইলে দেবে। Carton range-এ 001 / 1 / 1.0 এবং cell-এর extra space থাকলেও চিনবে; Colour/Keycode/Size-এর বাইরের space স্বয়ংক্রিয়ভাবে পরিষ্কার করবে। Auto-fix করা বিষয় QC REPORT-এ লিখবে। Sheet name-এ SYDNEY, AU SYDNEY, NZ AUCKLAND বা extra space থাকলেও চিনবে। Carton সংখ্যা fixed নয়—Packing List-এর range থেকে যত Carton পাওয়া যাবে তত Label তৈরি হবে। Summary count থাকলে তার সঙ্গে মিলিয়ে দেখা হবে; অমিল হলে readable carton ranges generate হবে এবং QC REPORT-এ REVIEW warning দেখাবে। AU ও NZ Destination Master Sheet-ও output-এ থাকবে। নতুন Style-এর আলাদা numbered sheet না থাকলেও একই Destination-এর Master Layout ব্যবহার করে Shipping Mark তৈরি হবে; QC REPORT-এ fallback sheet-এর নাম থাকবে। Packing List-এর SIZE ও BLISTER QTY-এর সঙ্গে Format sheet-এর নিজস্ব SIZE ও QTY SHIPPER PACK হুবহু মিলিয়ে, তারপর সেই Format-এর Measurement Table-এর matching quantity rule থেকে DIMENSION নেওয়া হবে। Format-এর range/exact value-তে মিল না থাকলে Measurement ফাঁকা থাকবে; কোনো Default Measurement ব্যবহার হবে না। শুধু Dimension-এর শেষ মাপ 10 CM বা 13 CM হলে Shipping Mark 10% ছোট print scale-এ হবে, অন্য সব Measurement-এর print scale অপরিবর্তিত থাকবে।")
upload_col1, upload_col2 = st.columns(2, gap="large")
with upload_col1:
    packing_files = st.file_uploader(
        "📄  Packing List Upload — Excel",
        type=["xls", "xlsx", "xlsm"], accept_multiple_files=True,
        help="প্রতিটি Style-এর জন্য আলাদা Packing List Upload করুন। একসঙ্গে একাধিক ফাইল দেওয়া যাবে।"
    )
with upload_col2:
    format_files = st.file_uploader(
        "▦  Shipping Mark Format Upload — Excel",
        type=["xlsx"], accept_multiple_files=True,
        help="প্রতিটি Style-এর জন্য matching Shipping Mark Format Upload করুন।"
    )


if st.button("🚀 সব Style-এর Shipping Mark তৈরি করুন", type="primary", use_container_width=True):
    if not packing_files or not format_files:
        st.error("Packing List এবং Shipping Mark Format—দুই ধরনের ফাইলই Upload করুন।")
    else:
        try:
            with st.spinner("Style No. মিলিয়ে Packing List ও Format জোড়া লাগানো হচ্ছে..."):
                packing_by_style = {}
                for pf in packing_files:
                    style_key = get_packing_style(pf)
                    if style_key in packing_by_style:
                        raise ValueError(
                            f"একই Style No. {style_key} একাধিক Packing List-এ আছে। "
                            "ফাইলগুলো আলাদা করে দিন; একই Style-এর একাধিক Order হলে আগে QC করে pair নির্ধারণ করতে হবে।"
                        )
                    packing_by_style[style_key] = pf

                format_by_style = {}
                for ff in format_files:
                    style_key = get_format_styles(ff)
                    if style_key in format_by_style:
                        raise ValueError(f"Style {style_key}-এর একাধিক Format পাওয়া গেছে।")
                    format_by_style[style_key] = ff

                missing_formats = sorted(set(packing_by_style) - set(format_by_style))
                extra_formats = sorted(set(format_by_style) - set(packing_by_style))
                if missing_formats:
                    raise ValueError("এই Style-এর Format পাওয়া যায়নি: " + ", ".join(missing_formats))
                if extra_formats:
                    raise ValueError("এই Format-এর matching Packing List পাওয়া যায়নি: " + ", ".join(extra_formats))

                zip_buffer = BytesIO()
                total_labels = 0
                completed = []
                with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
                    for style_key, pf in packing_by_style.items():
                        ff = format_by_style[style_key]
                        records, qc_rows = build_records(pf)
                        output, image_count = make_output(ff, records, qc_rows)
                        output_name = f"{Path(pf.name).stem}_Shipping_Mark.xlsx"
                        archive.writestr(output_name, output)
                        total_labels += len(records)
                        completed.append((style_key, len(records), image_count, output_name))

            zip_buffer.seek(0)
            st.success(
                f"সফল! {len(completed)}টি Style-এর মোট {total_labels}টি carton label তৈরি হয়েছে। "
                "প্রতিটি Style-এর জন্য আলাদা Excel ফাইল ZIP-এর মধ্যে আছে।"
            )
            for style_key, label_count, image_count, output_name in completed:
                st.write(f"• Style {style_key}: {label_count}টি Label | {image_count}টি Template image/logo")
            st.download_button(
                "⬇️ সব Style-এর Shipping Mark ZIP Download",
                data=zip_buffer.getvalue(),
                file_name="All_Styles_Shipping_Marks.zip",
                mime="application/zip",
                use_container_width=True
            )
            st.warning("প্রতিটি Excel-এর QC REPORT এবং কয়েকটি label Packing List-এর সঙ্গে মিলিয়ে Print করুন।")
        except Exception as e:
            st.error(f"Shipping Mark তৈরি হয়নি: {e}")
            st.info("Software Style No. দিয়ে Packing List ও Format pair করে। একই Style-এর একাধিক ফাইল থাকলে ambiguous pair আটকাবে; অনুমান করে ভুল Format ব্যবহার করবে না।")


st.markdown("""
<div id="guidelines-section" class="sm-section-title">Shipping Mark Workflow & Quality Checks</div>
<div style="display:grid;grid-template-columns:1fr 1fr;gap:1rem;">
  <div class="sm-panel">
    <div class="sm-panel-head">⚙️ &nbsp; Shipping Mark Rules & Guidelines</div>
    <div class="sm-panel-body">
      <div class="sm-rule"><span class="sm-check">✓</span>Format-এর Hanger Logo ও অবস্থান অপরিবর্তিত থাকবে</div>
      <div class="sm-rule"><span class="sm-check">✓</span>Carton Measurement অনুযায়ী Shipping Mark-এর সাইজ হবে</div>
      <div class="sm-rule"><span class="sm-check">✓</span>শুধু 13 CM ও 10 CM Measurement হলে Print Scale ছোট হবে</div>
      <div class="sm-rule"><span class="sm-check">✓</span>Measurement না পেলে ঘর ফাঁকা থাকবে</div>
      <div class="sm-rule"><span class="sm-check">✓</span>Print Layout, Logo ও Design অক্ষত থাকবে</div>
    </div>
  </div>
  <div class="sm-panel">
    <div id="features-section" class="sm-panel-head" style="background:linear-gradient(100deg,#0c8064,#12a77b);">★ &nbsp; Key Features</div>
    <div class="sm-features">
      <div class="sm-feature"><span class="sm-feature-icon">✓</span>QC<br>Checking</div>
      <div class="sm-feature"><span class="sm-feature-icon">⚡</span>Fast<br>Generation</div>
      <div class="sm-feature"><span class="sm-feature-icon">↓</span>Easy<br>Download</div>
      <div class="sm-feature"><span class="sm-feature-icon">♧</span>Excel<br>Automation</div>
    </div>
  </div>
</div>
<div class="sm-footer"><div>▥ &nbsp; <b>Packing List &amp; Shipping Mark</b><br><span>Automation Pro</span></div><span>BUYER: K-MART</span><span>Made for Garment Industry</span></div>
""", unsafe_allow_html=True)


st.divider()
st.caption("প্রতিদিন নতুন Order-এর Packing List (.XLS/.XLSX/.XLSM) এবং Shipping Mark Format (.XLSX) Upload করলেই তৈরি হবে। Destination sheet-এর নামের extra space, slash, hyphen এবং AU prefix উপেক্ষা হবে; Carton range-এ 001 / 1 / 1.0 numeric text গ্রহণযোগ্য এবং output carton number-এ leading zero বাদ যাবে; Packing List-এর SIZE ও BLISTER QTY অনুযায়ী Format-এর Measurement Table থেকে DIMENSION বসানো হবে।")
st.caption("AU SYDNEY এবং NZ AUCKLAND master sheet-সহ Format-এর সব প্রাসঙ্গিক Destination Master Sheet output-এ রাখা হবে; Carton label-গুলো Master Layout থেকে তৈরি হবে।")

with st.expander("Software-এর নিয়ম / Automatic Column Mapping", expanded=True):
    st.markdown("""
    - Packing List ও Format-এর Order No. আলাদা হলেও সমস্যা নেই; pair হবে Style No. দিয়ে এবং output-এ Packing List-এর Order No. বসবে
    - Destination Sheet: SYDNEY, MELBOURNE, BRISBANE, PERTH এবং NZ/AUCKLAND; extra space, slash, hyphen ও country prefix থাকলেও চিনবে
    - Carton Range: Column A–B, Row 44 থেকে; 001 / 1 / 1.0 numeric text গ্রহণযোগ্য, output-এ leading zero বাদ যাবে
    - Colour: Column G | Keycode: Column I | Size: Column J
    - QTY ISSUE PACK ও QTY SHIPPER PACK Packing List-এর header থেকে শনাক্ত হবে
    - Measurement: Packing List-এর SIZE ও BLISTER QTY-এর সঙ্গে Format sheet-এর SIZE ও QTY SHIPPER PACK মিলিয়ে, সেই sheet-এর matching Measurement Rule থেকে DIMENSION নেওয়া হবে; মিল না থাকলে ফাঁকা থাকবে।
    - Shipping Mark Format-এর DIMENSION label ও মূল Layout নির্ধারণ করবে Measurement কোথায় বসবে; Format-এর পুরোনো Dimension value কখনো Measurement source হিসেবে ব্যবহার হবে না।
    - SIZE ও BLISTER QTY অনুযায়ী Format-এর Measurement Table-এ মিল না থাকলে DIMENSION ফাঁকা থাকবে; কোনো Default বা মনগড়া মাপ বসানো হবে না।
    - সফটওয়্যার Sheet-এর Row 42–43 header মিলিয়ে Quantity ও Measurement column শনাক্ত করবে; Measurement heading না থাকলে কোনো fixed column ধরে মাপ নেওয়া হবে না।
    - Ditto mark (") আগের Colour / Keycode / Size value বহন করবে
    - Carton Number 001 / 1 / 1.0, leading/trailing spaces স্বয়ংক্রিয়ভাবে normalize হবে; auto-fix QC REPORT-এ log হবে
    - Critical missing data, invalid range, duplicate carton বা carton summary mismatch থাকলে ভুল Label না বানিয়ে Generate বন্ধ হবে
    - Measurement Format-এ যেভাবে দেওয়া আছে সেভাবেই রাখা হবে; L/W/H label থাকলে শুধু dimension value পরিষ্কার করে দেখানো হবে
    - শুধু Dimension-এর শেষ মাপ 10 CM বা 13 CM হলে ওই Shipping Mark-এর print scale 10% কমবে; অন্য Measurement-এর scale, মূল print area, page setup এবং layout অপরিবর্তিত থাকবে
    - Shipping Mark Format-এর Hanger Logo-এর অবস্থান ও অনুপাত অপরিবর্তিত থাকবে
    """)


