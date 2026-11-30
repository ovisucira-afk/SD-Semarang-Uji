import glob
import json
import math
import os
import re
import threading
import time
import urllib.error
import urllib.request

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
_cari = sorted(glob.glob(os.path.join(BASE_DIR, "Dataset_Persebaran_SD_Semarang_Revisi*.xlsx")))
DATA_PATH = _cari[0] if _cari else os.path.join(BASE_DIR, "Dataset_Persebaran_SD_Semarang_Revisi.xlsx")
GEO_PATH = os.path.join(BASE_DIR, "semarang_kecamatan.geojson")
FILE_HASIL = os.path.join(BASE_DIR, "hasil_pengujian.csv")

RENAME = {
    "Jumlah Sekolah SD (Negeri)": "sekolah_negeri",
    "Jumlah Sekolah SD (Swasta)": "sekolah_swasta",
    "Jumlah Sekolah SD (Negeri+Swasta)": "sekolah",
    "Jumlah Guru SD (Negeri)": "guru_negeri",
    "Jumlah Guru SD (Swasta)": "guru_swasta",
    "Jumlah Guru SD (Negeri+Swasta)": "guru",
    "Jumlah Murid SD (Negeri)": "murid_negeri",
    "Jumlah Murid SD (Swasta)": "murid_swasta",
    "Jumlah Murid SD (Negeri+Swasta)": "murid",
}
COL_KODE = "Kode Kecamatan"
COL_KUNCI = "Kunci Kecamatan"
COL_TAHUN = "Tahun_Ajaran"
COL_KEC = "Kecamatan"
COL_STATUS = "K1_Status"
COL_RASIO = "K5_Rasio_Murid_per_Guru"
COL_STATUS_RASIO = "K5_Status"
COL_PRIORITAS = "CBQ4_Jumlah_Indikator_Evaluasi"
COL_PERINGKAT = "CBQ4_Peringkat_Prioritas"
PRIORITAS_MAX = 3

C_KURANG = "#B98A2E"
C_NORMAL = "#2F7D5B"
C_PADAT = "#B5524A"
C_MERAH = "#B5524A"
C_ABU = "#C9C9C9"
C_TEKS = "#1F1F1F"
C_REDUP = "#6B6B6B"
C_GARIS = "#E6E6E6"
STATUS_COLOR = {"Kurang": C_KURANG, "Normal": C_NORMAL, "Padat": C_PADAT}
STATUS_HURUF = {"Kurang": "K", "Normal": "N", "Padat": "P"}
STATUS_SKALA = {
    "Kurang": ("#F3E4BE", "#A87414"),
    "Normal": ("#D9EADF", "#1F6B4A"),
    "Padat": ("#F6CFCB", "#A63A32"),
}
COL_K1 = "K1_Rata_Murid_per_Sekolah"
C_NEGERI = "#1F3A5F"
C_SWASTA = "#B85C00"


def _is_mobile():
    """Deteksi HP dari User-Agent (Streamlit >= 1.37); jika tidak tersedia dianggap desktop."""
    try:
        ua = (st.context.headers.get("User-Agent") or "").lower()
    except Exception:
        return False
    return any(k in ua for k in ("mobi", "android", "iphone", "ipad"))


MOBILE = _is_mobile()

st.set_page_config(
    page_title="Distribusi Sekolah Dasar - Kota Semarang",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

:root {{
    --bg-page: #FAFAFA;
    --bg-input: #FFFFFF;
    --border-input: #E6E6E6;
    --text-outer: #1F1F1F;
    --text-outer-muted: #6B6B6B;
    --badge-bg: #F0F0F0;
    --badge-border: #E2E2E2;
    --badge-text: #6B6B6B;
}}

@media (prefers-color-scheme: dark) {{
    :root {{
        --bg-page: #0E1117;
        --bg-input: #1A1F2B;
        --border-input: #2E3646;
        --text-outer: #F3F4F6;
        --text-outer-muted: #9CA3AF;
        --badge-bg: #1F2937;
        --badge-border: #374151;
        --badge-text: #D1D5DB;
    }}
}}

html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
    font-family: 'Inter', sans-serif !important;
    background-color: var(--bg-page) !important;
    color: var(--text-outer) !important;
}}
.block-container {{ padding-top: 1.25rem; padding-bottom: 1.6rem; max-width: 1440px; }}
header[data-testid="stHeader"] {{ background: transparent !important; }}
#MainMenu, footer, [data-testid="stToolbar"] {{ visibility: hidden; }}

/* Judul & teks luar kotak: mengikuti tema terang/gelap perangkat */
.crumb {{ font-size: 11px; letter-spacing: .06em; color: var(--text-outer-muted) !important; font-weight: 500; text-transform: uppercase; }}
.title-row {{ display: flex; align-items: center; gap: 14px; flex-wrap: wrap; margin: 4px 0 3px 0; }}
.page-title {{ font-size: 28px; font-weight: 700; line-height: 1.15; margin: 0; color: var(--text-outer) !important; }}
.badge-contoh {{
    display: inline-block;
    font-size: 10px;
    font-weight: 600;
    letter-spacing: .05em;
    color: var(--badge-text) !important;
    background: var(--badge-bg) !important;
    border: 1px solid var(--badge-border) !important;
    border-radius: 6px;
    padding: 3px 9px;
    text-transform: uppercase;
}}
.page-sub {{ font-size: 12.5px; color: var(--text-outer-muted) !important; margin: 0; }}

/* Selectbox mengikuti tema perangkat */
div[data-testid="stSelectbox"] label p {{
    font-size: 12px !important;
    color: var(--text-outer-muted) !important;
    font-weight: 500 !important;
}}
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div {{
    background-color: var(--bg-input) !important;
    color: var(--text-outer) !important;
    border: 1px solid var(--border-input) !important;
    border-radius: 8px !important;
    min-height: 38px !important;
}}
div[data-testid="stSelectbox"] div[data-baseweb="select"] span,
div[data-testid="stSelectbox"] div[data-baseweb="select"] div {{
    color: var(--text-outer) !important;
}}
div[data-testid="stSelectbox"] svg {{
    fill: var(--text-outer-muted) !important;
}}

.foot {{
    display: flex;
    justify-content: space-between;
    align-items: flex-end;
    gap: 24px;
    font-size: 11px;
    color: var(--text-outer-muted) !important;
    margin-top: 10px;
    line-height: 1.45;
}}
.foot-right {{ text-align: right; }}

/* Kotak diagram & KPI: selalu putih bersih agar visual & kontras grafik tetap jelas */
div[class*="st-key-card-"] {{
    background: #FFFFFF !important;
    color: {C_TEKS} !important;
    border: 1px solid {C_GARIS} !important;
    border-radius: 12px !important;
}}
div[class*="st-key-card-"] p,
div[class*="st-key-card-"] span,
div[class*="st-key-card-"] div {{
    color: inherit;
}}
.kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 0.85rem; margin: 6px 0 10px 0; }}
.kpi {{
    border: 1px solid {C_GARIS};
    border-radius: 12px;
    padding: 13px 18px;
    background: #FFFFFF;
    color: {C_TEKS};
    min-height: 98px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
}}
.kpi-label {{ font-size: 12.5px; color: {C_REDUP} !important; }}
.kpi-value {{ font-size: 29px; font-weight: 600; line-height: 1.15; margin: 3px 0 4px 0; color: {C_TEKS} !important; }}
.kpi-unit {{ font-size: 13px; font-weight: 400; color: {C_REDUP} !important; margin-left: 6px; }}
.kpi-sub {{ font-size: 11.5px; color: {C_REDUP} !important; line-height: 1.35; }}
.dot {{ display: inline-block; width: 6px; height: 6px; border-radius: 50%; margin-right: 5px; vertical-align: middle; }}
.kpi-status {{ display: flex; flex-wrap: wrap; gap: 4px 14px; }}
.kpi-status span {{ font-size: 11.5px; font-weight: 500; white-space: nowrap; }}

.card-head-row {{
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 10px;
    margin-bottom: 4px;
}}
.card-title {{ font-size: 16.5px; font-weight: 600; margin: 0; color: {C_TEKS} !important; }}
.card-sub {{ font-size: 11.5px; color: {C_REDUP} !important; margin: 2px 0 0 0; }}
.card-tag-merah {{
    font-size: 11.5px;
    font-weight: 500;
    color: {C_MERAH} !important;
    white-space: nowrap;
    padding-top: 2px;
    flex-shrink: 0;
}}
.card-foot {{
    display: flex;
    justify-content: space-between;
    gap: 12px;
    border-top: 1px solid #EEEEEE;
    margin-top: 4px;
    padding-top: 7px;
    font-size: 11px;
    color: {C_REDUP} !important;
}}
.card-foot .merah {{ color: {C_MERAH} !important; }}

/* Legenda & kartu detail di sebelah kanan peta */
.peta-side-wrap {{ padding-top: 2px; }}
.peta-side-title {{ font-size: 13px; font-weight: 600; color: {C_TEKS} !important; margin: 0 0 1px 0; }}
.peta-side-sub {{ font-size: 11px; color: {C_REDUP} !important; margin: 0 0 11px 0; }}
.legend-list {{ display: flex; flex-direction: column; gap: 8px; margin-bottom: 14px; }}
.legend-row {{ display: flex; align-items: center; justify-content: space-between; gap: 10px; }}
.legend-left {{ display: flex; align-items: center; gap: 7px; font-size: 11.5px; font-weight: 500; white-space: nowrap; }}
.legend-swatch {{ width: 11px; height: 11px; border-radius: 2px; display: inline-block; flex-shrink: 0; }}
.legend-grad {{ height: 8px; width: 52%; border-radius: 2px; }}

/* Kartu informasi kecamatan terpilih / kosong */
.tooltip-card {{
    border: 1px solid {C_GARIS} !important;
    border-radius: 10px !important;
    padding: 13px 15px !important;
    background: #FFFFFF !important;
    color: {C_TEKS} !important;
}}
.tooltip-tag {{
    font-size: 9.5px;
    font-weight: 600;
    letter-spacing: .04em;
    color: {C_REDUP} !important;
    text-transform: uppercase;
    margin-bottom: 3px;
}}
.tooltip-kec {{ font-size: 15px; font-weight: 600; color: {C_TEKS} !important; margin: 0 0 5px 0; }}
.pill {{ display: inline-block; font-size: 10.5px; font-weight: 500; padding: 2px 9px; border-radius: 999px; margin-bottom: 10px; }}
.tt-row {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 3.5px 0;
    font-size: 11.5px;
    color: {C_REDUP} !important;
    border: none !important;
}}
.tt-row b {{
    font-weight: 600;
    color: {C_TEKS} !important;
}}
.tt-row.tt-sep {{
    border-top: 1px solid #EFEFEF !important;
    margin-top: 5px;
    padding-top: 8px;
}}

.legend-tren {{ display: flex; gap: 20px; font-size: 11.5px; font-weight: 500; margin: 2px 0 0 0; }}

/* Kotak misi / pengujian */
.misi-quiz-box {{
    background: #1E3A8A;
    border: 2px solid #60A5FA;
    border-radius: 14px;
    padding: 18px 22px;
    margin: 12px 0 8px 0;
    color: #FFFFFF;
    box-shadow: 0 6px 18px rgba(0, 0, 0, 0.18);
}}
.misi-quiz-badge {{
    display: inline-block;
    background: #DBEAFE;
    color: #1E3A8A;
    font-size: 11px;
    font-weight: 700;
    letter-spacing: .05em;
    text-transform: uppercase;
    padding: 3px 10px;
    border-radius: 999px;
    margin-bottom: 8px;
}}
.misi-quiz-title {{ font-size: 18px; font-weight: 700; color: #FFFFFF; margin: 0 0 6px 0; }}
.misi-quiz-sub {{ font-size: 13px; color: #E0F2FE; margin: 0; line-height: 1.55; }}
.misi-steps {{ margin: 10px 0 0 0; padding-left: 20px; color: #FFFFFF; font-size: 13px; line-height: 1.65; }}
.misi-steps li {{ margin-bottom: 4px; }}
.misi-steps b {{ color: #FDE68A; }}
div[data-testid="stApp"][data-test-script-state="running"] [data-testid="stMain"],
div[data-testid="stApp"][data-test-script-state="running"] section.main {{ pointer-events: none; }}
.welcome-box {{
    background: #EFF6FF;
    border: 1px solid #93C5FD;
    border-radius: 14px;
    padding: 18px 22px;
    margin: 10px 0 14px 0;
    color: #1E293B;
}}
.welcome-title {{ font-size: 17px; font-weight: 700; margin: 0 0 8px 0; color: #1E3A8A; }}
.welcome-text {{ font-size: 14px; line-height: 1.6; margin: 0 0 10px 0; color: #1E293B; }}
div[class*="st-key-box-consent"] {{
    background: #FFFFFF !important;
    color: {C_TEKS} !important;
    border: 1px solid {C_GARIS} !important;
    border-radius: 12px !important;
    margin: 10px 0 14px 0;
}}
div[class*="st-key-box-consent"] label p,
div[class*="st-key-box-consent"] label span {{ color: {C_TEKS} !important; }}
.consent-text {{ font-size: 13px; line-height: 1.55; color: {C_TEKS}; margin-bottom: 8px; }}
.consent-box {{
    background: #FFFFFF;
    border: 1px solid {C_GARIS};
    border-radius: 12px;
    padding: 14px 18px;
    margin: 10px 0 14px 0;
    font-size: 13px;
    line-height: 1.55;
    color: {C_TEKS};
}}
@media (max-width: 1050px) {{
  .kpi-grid {{ grid-template-columns: repeat(2, 1fr); gap: .7rem; }}
}}
@media (max-width: 640px) {{
  .block-container {{ padding: 1rem .75rem 1.5rem .75rem; }}
  .page-title {{ font-size: 22px; }}
  .page-sub {{ font-size: 12px; }}
  .kpi {{ min-height: 88px; padding: 11px 14px; }}
  .kpi-label {{ font-size: 12px; }}
  .kpi-value {{ font-size: 24px; margin: 2px 0 4px 0; }}
  .kpi-unit {{ font-size: 12px; }}
  .kpi-sub {{ font-size: 11px; }}
  .kpi-status span {{ font-size: 11px; }}
  .card-title {{ font-size: 15px; }}
  .card-foot {{ flex-direction: column; gap: 2px; }}
  .foot {{ flex-direction: column; gap: 4px; align-items: flex-start; }}
  .foot-right {{ text-align: left; }}
  div[data-testid="stHorizontalBlock"]:has(div[data-testid="stSelectbox"]) {{ flex-wrap: wrap; gap: .5rem; }}
  div[data-testid="stHorizontalBlock"]:has(div[data-testid="stSelectbox"]) > div:first-child {{ flex: 1 1 100% !important; min-width: 100% !important; }}
  div[data-testid="stHorizontalBlock"]:has(div[data-testid="stSelectbox"]) > div:not(:first-child) {{ flex: 1 1 28% !important; min-width: 28% !important; }}
}}
</style>
""",
    unsafe_allow_html=True,
)


def fmt_int(n):
    return f"{int(round(n)):,}".replace(",", ".")


def fmt_dec(x, digits=1):
    return f"{x:,.{digits}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _short_tahun(th):
    s = str(th)
    return s[:5] + s[7:] if re.fullmatch(r"\d{4}/\d{4}", s) else s


@st.cache_data
def load_data(path):
    fakta = pd.read_excel(path, sheet_name="Fakta_Tahunan").rename(columns=RENAME)
    ringkas = pd.read_excel(path, sheet_name="Ringkasan_Periode")
    dim = pd.read_excel(path, sheet_name="Dim_Kecamatan")
    for t in (fakta, ringkas, dim):
        t[COL_KEC] = t[COL_KEC].astype(str).str.strip()
    fakta = fakta.merge(dim[[COL_KODE, COL_KUNCI]], on=COL_KODE, how="left")
    return fakta, ringkas


def card_header(title, sub="", kanan_html=""):
    kanan = f'<div class="card-tag-merah">{kanan_html}</div>' if kanan_html else ""
    st.markdown(
        f'<div class="card-head-row">'
        f'<div><p class="card-title">{title}</p><p class="card-sub">{sub}</p></div>'
        f"{kanan}</div>",
        unsafe_allow_html=True,
    )


def card_foot(kiri, kanan, merah=True):
    kelas = ' class="merah"' if merah else ""
    return f'<div class="card-foot"><span{kelas}>{kiri}</span><span>{kanan}</span></div>'


def kpi_card(label, value_html, sub_html):
    return (
        f'<div class="kpi"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value_html}</div>'
        f'<div class="kpi-sub">{sub_html}</div></div>'
    )


def base_layout(fig, height):
    fig.update_layout(
        height=height,
        margin=dict(l=0, r=10, t=28, b=6),
        font=dict(family="Inter, sans-serif", size=11, color=C_TEKS),
        paper_bgcolor="white",
        plot_bgcolor="white",
        hoverlabel=dict(bgcolor="white", bordercolor=C_GARIS, font=dict(family="Inter, sans-serif", size=12, color=C_TEKS)),
        showlegend=False,
        bargap=0.38,
        dragmode=False,
        clickmode="event+select",
    )
    return fig


def fig_rasio(d_filter, d_tahun, sorot=None):
    d = d_filter.sort_values(COL_RASIO, ascending=False).reset_index(drop=True)
    ambang = float(d_tahun[COL_RASIO].quantile(0.75))
    tinggi = (d[COL_STATUS_RASIO] == "Tinggi").tolist()
    opasitas = [1 if (sorot is None or k == sorot) else 0.3 for k in d[COL_KEC]]
    cdata = [[nama, i] for i, nama in enumerate(d[COL_KEC])]

    warna_teks_bar = [C_MERAH if t else C_TEKS for t in tinggi]
    warna_batang = [C_MERAH if t else C_ABU for t in tinggi]

    fig = go.Figure(
        go.Bar(
            x=d[COL_RASIO],
            y=d[COL_KEC],
            customdata=cdata,
            orientation="h",
            marker=dict(color=warna_batang, opacity=opasitas),
            text=[fmt_dec(v) + (" · Tinggi" if t else "") for v, t in zip(d[COL_RASIO], tinggi)],
            textposition="outside",
            textfont=dict(size=10, color=warna_teks_bar),
            cliponaxis=False,
            hovertemplate="<b>%{customdata[0]}</b><br>Murid per guru: %{x:.1f}<extra></extra>",
        )
    )
    fig.add_vline(x=ambang, line_dash="dot", line_color="#8A8A8A", line_width=1)
    xmax = max(float(d_tahun[COL_RASIO].max()), float(d[COL_RASIO].max() if not d.empty else 0), ambang) * 1.32
    fig.add_annotation(
        x=min(ambang, xmax * 0.68),
        y=1.14,
        xref="x",
        yref="paper",
        text="Ambang: Q3 sebaran kecamatan",
        showarrow=False,
        xanchor="center",
        font=dict(size=9.5, color="#4A4A4A"),
    )
    base_layout(fig, max(260, 22 * len(d) + 96))
    fig.update_layout(margin=dict(l=0, r=68, t=54, b=30))
    fig.update_xaxes(
        side="top",
        range=[0, xmax],
        showgrid=True,
        gridcolor="#F0F0F0",
        zeroline=False,
        tickfont=dict(size=10, color="#333333"),
    )
    fig.add_annotation(
        x=0.5,
        y=-0.06,
        xref="paper",
        yref="paper",
        text="Murid per 1 guru",
        showarrow=False,
        font=dict(size=10.5, color=C_REDUP),
    )
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=10.5, color=C_TEKS))
    return fig, ambang


def fig_prioritas(r_filter, sorot=None):
    d = r_filter.sort_values([COL_PRIORITAS, COL_PERINGKAT], ascending=[False, True]).reset_index(drop=True)
    prioritas = (d[COL_PRIORITAS] >= PRIORITAS_MAX).tolist()
    opasitas = [1 if (sorot is None or k == sorot) else 0.3 for k in d[COL_KEC]]
    cdata = [[nama, i] for i, nama in enumerate(d[COL_KEC])]

    warna_teks_bar = [C_MERAH if p else C_TEKS for p in prioritas]
    warna_batang = [C_MERAH if p else C_ABU for p in prioritas]
    garis_tepi = [C_TEKS if i == 0 and p else "rgba(0,0,0,0)" for i, p in enumerate(prioritas)]
    tebal_tepi = [1.4 if i == 0 and p else 0 for i, p in enumerate(prioritas)]

    fig = go.Figure(
        go.Bar(
            x=d[COL_PRIORITAS],
            y=d[COL_KEC],
            customdata=cdata,
            orientation="h",
            marker=dict(
                color=warna_batang,
                opacity=opasitas,
                line=dict(color=garis_tepi, width=tebal_tepi),
            ),
            text=[f"{int(v)}" + (" · Prioritas" if p else "") for v, p in zip(d[COL_PRIORITAS], prioritas)],
            textposition="outside",
            textfont=dict(size=10, color=warna_teks_bar),
            cliponaxis=False,
            hovertemplate="<b>%{customdata[0]}</b><br>Indikator di luar Normal: %{x}<extra></extra>",
        )
    )
    fig.add_vline(x=PRIORITAS_MAX, line_dash="dot", line_color="#8A8A8A", line_width=1)
    base_layout(fig, max(260, 22 * len(d) + 96))
    fig.update_layout(margin=dict(l=0, r=62, t=54, b=30))
    fig.update_xaxes(
        side="top",
        range=[0, PRIORITAS_MAX + 0.9],
        tickvals=list(range(PRIORITAS_MAX + 1)),
        showgrid=True,
        gridcolor="#F0F0F0",
        zeroline=False,
        tickfont=dict(size=10, color="#333333"),
    )
    fig.add_annotation(
        x=0.5,
        y=-0.06,
        xref="paper",
        yref="paper",
        text=f"Jumlah indikator di luar Normal (0–{PRIORITAS_MAX})",
        showarrow=False,
        font=dict(size=10.5, color=C_REDUP),
    )
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=10.5, color=C_TEKS))
    return fig


@st.cache_data
def load_geo(path):
    """Baca GeoJSON 16 kecamatan + titik label (representative point) dan luas relatif."""
    from shapely.geometry import shape

    with open(path, encoding="utf-8") as f:
        geo = json.load(f)
    titik = {}
    for ft in geo["features"]:
        poly = shape(ft["geometry"])
        p = poly.representative_point()
        titik[ft["id"]] = (p.x, p.y, poly.area)
    return geo, titik


def _hex_ke_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i : i + 2], 16) for i in (0, 2, 4))


def _campur(c1, c2, t):
    a, b = _hex_ke_rgb(c1), _hex_ke_rgb(c2)
    return tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))


def _rgb(c, alpha=1.0):
    return f"rgba({c[0]},{c[1]},{c[2]},{alpha})"


def _intensitas(d):
    hasil = pd.Series(0.5, index=d.index)
    for st_, g in d.groupby(COL_STATUS):
        v = g[COL_K1]
        lo, hi = v.min(), v.max()
        if hi == lo:
            continue
        if st_ == "Kurang":
            x = (hi - v) / (hi - lo)
        elif st_ == "Padat":
            x = (v - lo) / (hi - lo)
        else:
            x = (v - (lo + hi) / 2).abs() / ((hi - lo) / 2)
        hasil[g.index] = 0.15 + 0.85 * x
    return hasil


def _singkat(nama):
    return nama.replace("Semarang ", "Sem. ")


def _misi_aktif():
    """True hanya selama misi berjalan. Setelah jawaban benar/menyerah, semua klik berikutnya diabaikan."""
    return st.session_state.get("tahap_uji") == "misi"


def _salah(jenis_pesan, teks):
    if not _misi_aktif():
        return
    sekarang = time.time()
    if sekarang - st.session_state.get("t_salah", 0) < 1.2:
        return
    st.session_state["t_salah"] = sekarang
    st.session_state["kesalahan"] = st.session_state.get("kesalahan", 0) + 1
    st.session_state["pesan_misi"] = (jenis_pesan, teks)


def _evaluasi_kec():
    """Dipanggil dari callback peta/bar/dropdown (Misi 1)."""
    if not _misi_aktif():
        return
    m = MISI_DEF[st.session_state["misi_index"]]
    if m["jenis"] != "pilih_kecamatan":
        return
    kec = st.session_state.get("kec")
    if kec in (None, "Semua kecamatan"):
        return
    if kec == m["target"] and st.session_state.get("tahun") == TAHUN_MISI:
        catat_hasil_misi("berhasil", kec)
    elif kec != m["target"]:
        _salah("warning", f"Kecamatan **{kec}** belum tepat. Coba periksa kembali peta.")


def _pilih_dari_bar(key):
    if not _misi_aktif():
        return
    sel = st.session_state.get(key) or {}
    pts = (sel.get("selection") or {}).get("points", [])
    nama = None
    if pts:
        p = pts[0]
        cd = p.get("customdata")
        if isinstance(cd, (list, tuple)) and len(cd) > 0:
            nama = cd[0]
        elif isinstance(cd, str):
            nama = cd
        else:
            nama = p.get("y") or p.get("label")
    nama_bersih = str(nama).strip() if nama else None
    st.session_state["kec"] = nama_bersih if nama_bersih else "Semua kecamatan"
    st.session_state["sumber_pilih"] = key if nama_bersih else None
    _evaluasi_kec()


def _pilih_dari_tren():
    if not _misi_aktif():
        return
    m = MISI_DEF[st.session_state["misi_index"]]
    if m["jenis"] != "klik_tren_negeri_turun":
        return
    sel = st.session_state.get("chart_tren") or {}
    pts = (sel.get("selection") or {}).get("points", [])
    if not pts:
        return
    p = pts[0]
    cd = p.get("customdata")
    if isinstance(cd, (list, tuple)) and len(cd) >= 1:
        tahun_klik = cd[0]
    elif isinstance(cd, str):
        tahun_klik = cd
    else:
        tahun_klik = p.get("x")
    if not tahun_klik:
        return
    tahun_klik = str(tahun_klik).strip()
    st.session_state["klik_tren_tahun"] = tahun_klik
    if p.get("curve_number") == 1:
        _salah("warning", "Anda mengeklik titik **Swasta**. Misi ini meminta titik **Negeri** (lingkaran).")
        return
    target = str(st.session_state.get("tahun_negeri_turun_tajam", "")).strip()
    if tahun_klik == target:
        catat_hasil_misi("berhasil", tahun_klik)
    else:
        _salah("warning", f"Tahun **{tahun_klik}** belum tepat. Bandingkan penurunan murid negeri antar-tahun.")


def _pilih_dari_peta():
    if not _misi_aktif():
        return
    sel = st.session_state.get("peta_pilih")
    pts = (sel or {}).get("selection", {}).get("points", []) if sel else []
    if not pts:
        st.session_state["kec"] = "Semua kecamatan"
        st.session_state["sumber_pilih"] = None
        return
    cd = pts[0].get("customdata")
    nama = cd[0] if cd else None
    if nama:
        st.session_state["kec"] = str(nama).strip()
        st.session_state["sumber_pilih"] = "peta"
        _evaluasi_kec()


def _pilih_dari_dropdown():
    st.session_state["sumber_pilih"] = "dropdown"
    _evaluasi_kec()


def render_peta(d_tahun, d_status, sorot):
    geo, titik = load_geo(GEO_PATH)
    d = d_tahun.reset_index(drop=True).copy()
    d["_int"] = _intensitas(d)
    aktif_kode = set(d_status[COL_KODE])

    warna, label_pts = [], []
    luas_urut = sorted(v[2] for v in titik.values())
    ambang_luas = luas_urut[len(luas_urut) // 2]
    for _, r in d.iterrows():
        terang, pekat = STATUS_SKALA[r[COL_STATUS]]
        c = _campur(terang, pekat, r["_int"])
        aktif = r[COL_KODE] in aktif_kode and (sorot is None or r[COL_KEC] == sorot)
        alpha = 1.0 if aktif else 0.28
        warna.append(_rgb(c, alpha))
        lx, ly, luas = titik[r[COL_KUNCI]]
        huruf = STATUS_HURUF[r[COL_STATUS]]
        gelap = (r["_int"] > 0.45 and r[COL_STATUS] != "Kurang") or (r[COL_STATUS] == "Kurang" and r["_int"] > 0.75)
        wt = _rgb((255, 255, 255) if gelap else (31, 31, 31), 1.0 if aktif else 0.45)
        if luas >= ambang_luas:
            label_pts.append((lx, ly + 0.0065, _singkat(r[COL_KEC]), wt, 8.5))
            label_pts.append((lx, ly - 0.0055, huruf, wt, 10.5))
        else:
            label_pts.append((lx, ly, huruf, wt, 9.5))

    n = len(d)
    skala = [[i / (n - 1), warna[i]] for i in range(n)]
    custom = d[[COL_KEC, COL_STATUS, COL_K1, "sekolah", "guru", "murid", COL_RASIO]].values

    fig = go.Figure()
    fig.add_trace(
        go.Choroplethmap(
            geojson=geo,
            locations=d[COL_KUNCI],
            z=list(range(n)),
            zmin=0,
            zmax=n - 1,
            colorscale=skala,
            showscale=False,
            marker=dict(line=dict(color="white", width=1.2)),
            selected=dict(marker=dict(opacity=1)),
            unselected=dict(marker=dict(opacity=1)),
            customdata=custom,
            hovertemplate=(
                "<b>Kecamatan %{customdata[0]}</b><br>"
                "Status: %{customdata[1]}<br>"
                "Rata-rata murid per sekolah: %{customdata[2]:.1f}<br>"
                "Sekolah: %{customdata[3]} · Guru: %{customdata[4]} · Murid: %{customdata[5]}<br>"
                "Murid per guru: %{customdata[6]:.1f}<extra></extra>"
            ),
        )
    )
    if sorot is not None:
        kunci_sorot = d.loc[d[COL_KEC] == sorot, COL_KUNCI]
        fig.add_trace(
            go.Choroplethmap(
                geojson=geo,
                locations=kunci_sorot,
                z=[0] * len(kunci_sorot),
                colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]],
                showscale=False,
                marker=dict(line=dict(color=C_TEKS, width=2.6)),
                hoverinfo="skip",
            )
        )
    for warna_teks, ukuran in dict.fromkeys((p[3], p[4]) for p in label_pts):
        pts = [p for p in label_pts if p[3] == warna_teks and p[4] == ukuran]
        fig.add_trace(
            go.Scattermap(
                lon=[p[0] for p in pts],
                lat=[p[1] for p in pts],
                text=[p[2] for p in pts],
                mode="text",
                textfont=dict(size=ukuran, color=warna_teks),
                hoverinfo="skip",
            )
        )

    lons = [x for ft in geo["features"] for ring in ft["geometry"]["coordinates"] for x, _ in ring]
    lats = [y for ft in geo["features"] for ring in ft["geometry"]["coordinates"] for _, y in ring]
    fig.add_trace(
        go.Scattermap(
            lon=[(min(lons) + max(lons)) / 2],
            lat=[max(lats) + 0.009],
            text=["LAUT JAWA"],
            mode="text",
            textfont=dict(size=9, color="#8C8C8C"),
            hoverinfo="skip",
        )
    )

    pusat = dict(lon=(min(lons) + max(lons)) / 2, lat=(min(lats) + max(lats)) / 2 + 0.004)
    zoom = min(
        math.log2(360 * (300 if MOBILE else 415) / (512 * (max(lons) - min(lons)))),
        math.log2(360 * (310 if MOBILE else 355) / (512 * (max(lats) - min(lats)) * 1.05)),
    ) - 0.07
    base_layout(fig, 315 if MOBILE else 355)
    fig.update_layout(
        map=dict(style="white-bg", center=pusat, zoom=zoom),
        margin=dict(l=0, r=0, t=0, b=0),
        clickmode="event+select",
    )

    kol_map, kol_info = st.columns([1.45, 1], gap="medium")

    with kol_map:
        st.plotly_chart(
            fig,
            width="stretch",
            config={"displayModeBar": False},
            on_select=_pilih_dari_peta,
            selection_mode="points",
            key="peta_pilih",
        )

    with kol_info:
        hitung = d[COL_STATUS].value_counts()
        legenda_rows = "".join(
            f'<div class="legend-row">'
            f'<div class="legend-left" style="color:{STATUS_COLOR[s]}">'
            f'<span class="legend-swatch" style="background:{STATUS_COLOR[s]}"></span>'
            f'{STATUS_HURUF[s]} · {s} ({int(hitung.get(s, 0))})</div>'
            f'<div class="legend-grad" style="background:linear-gradient(90deg,{STATUS_SKALA[s][0]},{STATUS_SKALA[s][1]})"></div>'
            f"</div>"
            for s in ["Kurang", "Normal", "Padat"]
        )

        if sorot is not None and sorot in set(d[COL_KEC]):
            r = d[d[COL_KEC] == sorot].iloc[0]
            warna_s = STATUS_COLOR[r[COL_STATUS]]
            terang = STATUS_SKALA[r[COL_STATUS]][0]
            tinggi = r[COL_STATUS_RASIO] == "Tinggi"
            warna_rasio = C_MERAH if tinggi else C_TEKS
            info_box_html = (
                f'<div class="tooltip-card">'
                f'<div class="tooltip-tag">KECAMATAN TERPILIH</div>'
                f'<div class="tooltip-kec">Kecamatan {r[COL_KEC]}</div>'
                f'<span class="pill" style="background:{terang};color:{warna_s}">'
                f"{STATUS_HURUF[r[COL_STATUS]]} · {r[COL_STATUS]}</span>"
                f'<div class="tt-row"><span>Sekolah</span><b>{fmt_int(r["sekolah"])}</b></div>'
                f'<div class="tt-row"><span>Guru</span><b>{fmt_int(r["guru"])}</b></div>'
                f'<div class="tt-row"><span>Murid</span><b>{fmt_int(r["murid"])}</b></div>'
                f'<div class="tt-row tt-sep"><span>Rasio murid–guru</span><b style="color:{warna_rasio}">{fmt_dec(r[COL_RASIO])} : 1</b></div>'
                f"</div>"
            )
        else:
            info_box_html = (
                '<div class="tooltip-card">'
                '<div class="tooltip-tag">DETAIL KECAMATAN</div>'
                '<div class="tooltip-kec" style="font-size:13.5px;margin-bottom:6px;">Belum ada kecamatan dipilih</div>'
                '<div style="font-size:11.5px;color:#6B6B6B;line-height:1.5;">'
                "Klik salah satu kecamatan pada peta atau grafik, atau pilih dari filter <b>Kecamatan</b> di atas untuk melihat detailnya."
                "</div>"
                "</div>"
            )

        st.markdown(
            f'<div class="peta-side-wrap">'
            f'<div class="peta-side-title">Status distribusi (murid per sekolah)</div>'
            f'<div class="peta-side-sub">makin pekat = makin ekstrem</div>'
            f'<div class="legend-list">{legenda_rows}</div>'
            f"{info_box_html}"
            f"</div>",
            unsafe_allow_html=True,
        )

    st.markdown(
        '<div class="card-foot" style="border-top:none;padding-top:2px;">'
        "<span>K / N / P menunjukkan status distribusi, bukan jumlah murid.</span>"
        "</div>",
        unsafe_allow_html=True,
    )


def _tick_ribuan(ymax):
    langkah = next((k for k in [100, 250, 500, 1000, 2500, 5000, 10000, 25000, 50000] if ymax / k <= 5), 50000)
    vals = list(range(0, int(ymax) + langkah, langkah))

    def f(v):
        return "0" if v == 0 else (f"{v / 1000:g}".replace(".", ",") + " rb" if v >= 1000 else str(v))

    return vals, [f(v) for v in vals]


def render_tren(df_all, kecamatan, tahun=None):
    d = df_all if kecamatan in (None, "Semua kecamatan") else df_all[df_all[COL_KEC] == kecamatan]
    t = d.groupby(COL_TAHUN)[["murid_negeri", "murid_swasta", "murid"]].sum().reset_index().sort_values(COL_TAHUN)
    tahun_penuh = t[COL_TAHUN].astype(str).tolist()
    x = [_short_tahun(s) for s in tahun_penuh]
    ukuran = [8.5 if th == tahun else 6.5 for th in tahun_penuh]

    kota = df_all.groupby(COL_TAHUN)["murid_negeri"].sum().sort_index()
    selisih = kota.diff().dropna()
    if not selisih.empty:
        st.session_state["tahun_negeri_turun_tajam"] = str(selisih.idxmin()).strip()

    if not t.empty:
        idx_max_swasta = int(t["murid_swasta"].idxmax())
        st.session_state["tahun_swasta_tertinggi"] = str(t.loc[idx_max_swasta, COL_TAHUN]).strip()

    fig = go.Figure()
    for kol, nama, warna, simbol in [
        ("murid_negeri", "Negeri", C_NEGERI, "circle-open"),
        ("murid_swasta", "Swasta", C_SWASTA, "square-open"),
    ]:
        if len(t) > 1:
            teks = [fmt_int(t[kol].iloc[0])] + [""] * (len(t) - 2) + [fmt_int(t[kol].iloc[-1])]
            pos = ["top center"] + ["top center"] * (len(t) - 2) + ["top center"]
        else:
            teks = [fmt_int(t[kol].iloc[0])]
            pos = ["top center"]

        fig.add_trace(
            go.Scatter(
                x=x,
                y=t[kol],
                customdata=tahun_penuh,
                name=nama,
                mode="lines+markers+text",
                line=dict(color=warna, width=2.2),
                marker=dict(symbol=simbol, size=ukuran, color=warna, line=dict(width=1.8, color=warna)),
                text=teks,
                textposition=pos,
                textfont=dict(size=10, color=warna),
                cliponaxis=False,
                hovertemplate=f"<b>{nama}</b> · %{{customdata}}<br>Jumlah murid: %{{y:,}}<extra></extra>",
            )
        )
    ymax = max(float(t["murid_negeri"].max()), float(t["murid_swasta"].max())) * 1.24
    tv, tt = _tick_ribuan(ymax)
    base_layout(fig, 280 if MOBILE else 325)
    fig.update_layout(margin=dict(l=0, r=36, t=24, b=6), hovermode="closest")
    fig.update_xaxes(type="category", showgrid=False, tickfont=dict(size=10.5, color=C_REDUP), linecolor=C_GARIS)
    fig.update_yaxes(
        range=[0, tv[-1]],
        tickvals=tv,
        ticktext=tt,
        showgrid=True,
        gridcolor="#F0F0F0",
        zeroline=False,
        tickfont=dict(size=10, color=C_REDUP),
    )
    fig.add_annotation(
        x=0,
        y=1.08,
        xref="paper",
        yref="paper",
        text="Jumlah murid",
        showarrow=False,
        xanchor="left",
        font=dict(size=10, color=C_REDUP),
    )

    st.markdown(
        f'<div class="legend-tren"><span style="color:{C_NEGERI}">○ Negeri</span>'
        f'<span style="color:{C_SWASTA}">□ Swasta</span></div>',
        unsafe_allow_html=True,
    )
    st.plotly_chart(
        fig,
        width="stretch",
        config={"displayModeBar": False},
        on_select=_pilih_dari_tren,
        selection_mode="points",
        key="chart_tren",
    )

    baris = t[t[COL_TAHUN] == tahun].iloc[0] if tahun in set(t[COL_TAHUN]) else t.iloc[-1]
    tahun_label = str(baris[COL_TAHUN]).split("/")[0]
    st.markdown(
        f'<div class="card-foot" style="justify-content:flex-start;gap:14px;">'
        f"<span><b style='color:{C_TEKS}'>{tahun_label}</b></span>"
        f"<span>{fmt_int(baris['murid'])} murid · negeri + swasta</span>"
        f"</div>",
        unsafe_allow_html=True,
    )


try:
    df, ringkas = load_data(DATA_PATH)
except FileNotFoundError:
    st.error(f"File data tidak ditemukan: {DATA_PATH}. Letakkan di folder yang sama dengan app.py.")
    st.stop()

tahun_opsi = sorted(df[COL_TAHUN].unique())
kec_opsi = sorted(df[COL_KEC].unique())


# ----------------------------------------------------------------
# SISTEM PENGUJIAN USABILITY

TAHUN_MISI = "2025/2026"

MISI_DEF = [
    {
        "judul": "Misi 1: Wilayah Terpadat (CBQ 1)",
        "teks": "Dinas Pendidikan perlu menentukan wilayah yang ditangani lebih dulu. Pada Peta Sebaran tahun ajaran 2025/2026, temukan kecamatan dengan rata-rata murid per sekolah tertinggi (paling padat), lalu klik wilayah tersebut pada peta.",
        "target": "Tembalang",
        "jenis": "pilih_kecamatan",
        "pertanyaan": "",
        "opsi": [],
    },
    {
        "judul": "Misi 2: Beban Guru (CBQ 2)",
        "teks": "Dinas Pendidikan merencanakan redistribusi atau rekrutmen guru. Gunakan grafik Rasio murid-guru per kecamatan tahun ajaran 2025/2026 untuk menemukan kecamatan dengan beban guru tertinggi, lalu jawab pada kotak soal.",
        "target": "Genuk",
        "jenis": "pilihan_ganda",
        "pertanyaan": "Kecamatan manakah yang memiliki rasio murid per guru tertinggi (2025/2026), sehingga perlu diprioritaskan untuk redistribusi atau rekrutmen guru?",
        "petunjuk": "Amati grafik batang horizontal Rasio murid-guru per kecamatan di bawah, lalu pilih salah satu opsi jawaban.",
        "opsi": ["Tembalang", "Genuk", "Pedurungan", "Mijen"],
    },
    {
        "judul": "Misi 3: Negeri dan Swasta (CBQ 3)",
        "teks": "Pada Grafik Tren jumlah murid (seluruh kota, biarkan filter Kecamatan pada Semua kecamatan), nilai apakah jumlah murid SD negeri menurun sejak 2022/2023. Temukan tahun ajaran saat penurunan murid negeri dibanding tahun sebelumnya paling besar, lalu klik titik Negeri (lingkaran) pada tahun tersebut.",
        "target": "AUTO_NEGERI_TURUN_TAJAM",
        "jenis": "klik_tren_negeri_turun",
        "pertanyaan": "",
        "opsi": [],
    },
    {
        "judul": "Misi 4: Prioritas Evaluasi (CBQ 4)",
        "teks": "Dinas Pendidikan perlu menetapkan prioritas utama evaluasi dari gabungan seluruh indikator. Gunakan grafik Peringkat prioritas per kecamatan untuk menemukan kecamatan peringkat 1, lalu jawab pada kotak soal.",
        "target": "Semarang Tengah",
        "jenis": "pilihan_ganda",
        "pertanyaan": "Kecamatan manakah yang menjadi prioritas utama evaluasi (peringkat 1, indikator di luar Normal terbanyak)?",
        "petunjuk": "Amati grafik batang horizontal Peringkat prioritas per kecamatan di bawah, lalu pilih salah satu opsi jawaban.",
        "opsi": ["Gunung Pati", "Semarang Tengah", "Genuk", "Tembalang"],
    },
]

KOLOM_HASIL = [
    "aksi", "sid", "nim", "nama",
    "misi", "hasil", "detik", "kesalahan", "jawaban",
    "SUS_1", "SUS_2", "SUS_3", "SUS_4", "SUS_5",
    "SUS_6", "SUS_7", "SUS_8", "SUS_9", "SUS_10",
    "skor_sus",
]


def _post_apps_url(apps_url, payload):
    """Kirim ke Apps Script (jalan di thread latar; coba ulang sekali bila gagal)."""
    for _ in range(2):
        try:
            req = urllib.request.Request(
                apps_url,
                data=json.dumps(payload).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=15) as resp:
                if 200 <= resp.status < 300:
                    return
        except (urllib.error.URLError, TimeoutError, ValueError):
            time.sleep(1)


def _kirim_ke_apps_url(payload):
    """Jadwalkan pengiriman ke APPS_URL (st.secrets) di thread latar, supaya layar tidak menunggu."""
    try:
        apps_url = st.secrets.get("APPS_URL", "").strip()
    except Exception:
        apps_url = ""
    if not apps_url:
        return False
    threading.Thread(target=_post_apps_url, args=(apps_url, dict(payload)), daemon=True).start()
    return True


def simpan_hasil(data):
    row = {col: data.get(col, "") for col in KOLOM_HASIL}
    try:
        pd.DataFrame([row], columns=KOLOM_HASIL).to_csv(
            FILE_HASIL,
            mode="a",
            index=False,
            header=not os.path.exists(FILE_HASIL),
            encoding="utf-8-sig",
        )
    except OSError:
        pass
    st.session_state["last_sheet_sync"] = _kirim_ke_apps_url(row)


# Inisialisasi sesi
st.session_state.setdefault("tahap_uji", "identitas")
st.session_state.setdefault("misi_index", 0)
st.session_state.setdefault("kesalahan", 0)
st.session_state.setdefault("waktu_mulai", time.time())
st.session_state.setdefault("hasil_misi", [])
st.session_state.setdefault("sumber_pilih", None)
st.session_state.setdefault("klik_tren_tahun", None)
st.session_state.setdefault("tahun_swasta_tertinggi", str(tahun_opsi[-1]))
st.session_state.setdefault("last_sheet_sync", False)


# ---------------------------------------------------------------
# TAHAP 1: KATA PENGANTAR, PERNYATAAN SUKARELA & IDENTITAS

if st.session_state["tahap_uji"] == "identitas":
    st.title("Pengujian Usability Dashboard")
    st.caption("Distribusi Sekolah Dasar · Kota Semarang")

    st.markdown(
        """
        <div class="welcome-box">
          <p class="welcome-title">Selamat Datang dan Terima Kasih</p>
          <p class="welcome-text">
            Halo! Terima kasih sudah meluangkan waktu untuk membantu pengujian usability dashboard
            <b>Distribusi Sekolah Dasar di Kota Semarang</b>. Melalui kegiatan singkat ini, kamu akan
            mengerjakan 4 misi eksplorasi data pada dashboard dan mengisi kuesioner
            <i>System Usability Scale</i> (SUS) untuk mengevaluasi kemudahan penggunaan tampilan dan fitur visualisasinya.
          </p>
          <p class="welcome-text" style="margin-bottom:0;">
            Tidak ada penilaian benar atau salah terhadap kemampuan pribadimu—yang kami evaluasi adalah
            seberapa jelas dan mudah dashboard ini digunakan. Jika ada bagian yang terasa sulit, kamu bebas
            mencoba atau menekan tombol menyerah pada misi tersebut.
          </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.container(border=True, key="box-consent"):
        st.markdown(
            """
            <div class="consent-text">
              <b>Pernyataan Kesediaan Sukarela:</b><br>
              Partisipasi dalam pengujian ini bersifat <b>sukarela</b>. Data interaksi misi (status, waktu pengerjaan,
              jumlah percobaan salah, jawaban) dan skor kuesioner SUS yang kamu kirimkan akan dicatat untuk
              keperluan evaluasi akademik/usability dashboard dan direkap secara anonim/terkelola tanpa
              disalahgunakan di luar tujuan pengujian. Kamu dapat menghentikan partisipasi kapan saja.
            </div>
            """,
            unsafe_allow_html=True,
        )
        setuju_sukarela = st.checkbox(
            "Saya menyatakan bersedia mengikuti pengujian ini secara sukarela dan data pengujian saya dapat dicatat untuk keperluan evaluasi.",
            key="setuju_sukarela",
        )

    with st.form("form_identitas"):
        nama = st.text_input("Nama lengkap")
        nim = st.text_input("NIM")
        mulai = st.form_submit_button("Mulai Pengujian", type="primary")

    if mulai:
        if not setuju_sukarela:
            st.error("Silakan centang pernyataan kesediaan sukarela terlebih dahulu sebelum memulai.")
        elif not nama.strip() or not nim.strip():
            st.error("Nama lengkap dan NIM wajib diisi.")
        else:
            bersih_nim = re.sub(r"[^A-Za-z0-9_-]", "", nim.strip()) or "RESP"
            st.session_state["responden"] = {
                "sid": f"{bersih_nim}-{int(time.time())}",
                "nama": nama.strip(),
                "nim": nim.strip(),
            }
            st.session_state["tahap_uji"] = "persiapan"
            st.session_state["waktu_mulai"] = time.time()
            st.rerun()

    st.stop()


# ---------------------------------------------------------------
# FUNGSI MENYIMPAN HASIL MISI

def catat_hasil_misi(status, jawaban=""):
    if st.session_state.get("tahap_uji") != "misi":
        return
    idx = st.session_state["misi_index"]
    m = MISI_DEF[idx]
    responden = st.session_state["responden"]
    detik = round(time.time() - st.session_state["waktu_mulai"], 1)

    hasil = {
        "aksi": "misi",
        "sid": responden["sid"],
        "nim": responden["nim"],
        "nama": responden["nama"],
        "misi": f"M{idx + 1}",
        "judul_misi": m["judul"],
        "hasil": status,
        "detik": detik,
        "kesalahan": st.session_state["kesalahan"],
        "jawaban": jawaban if jawaban else "-",
    }

    st.session_state["hasil_misi"].append(hasil)
    st.session_state["status_misi_terakhir"] = status
    st.session_state["jawaban_misi_terakhir"] = hasil["jawaban"]
    st.session_state["kesalahan"] = 0
    st.session_state["klik_tren_tahun"] = None
    st.session_state["tahap_uji"] = "jeda"
    simpan_hasil(hasil)


def _lanjut_misi():
    if st.session_state.get("tahap_uji") != "jeda":
        return
    st.session_state["misi_index"] += 1
    if st.session_state["misi_index"] >= len(MISI_DEF):
        st.session_state["tahap_uji"] = "sus"
    else:
        st.session_state["tahap_uji"] = "persiapan"


def _kirim_pg():
    if not _misi_aktif():
        return
    idx = st.session_state["misi_index"]
    m = MISI_DEF[idx]
    jawaban = st.session_state.get(f"pg_misi_{idx + 1}")
    if jawaban is None:
        st.session_state["pesan_misi"] = ("warning", "Silakan pilih salah satu jawaban terlebih dahulu.")
    elif jawaban == m["target"]:
        catat_hasil_misi("berhasil", jawaban)
    else:
        _salah("error", f"Jawaban **{jawaban}** belum tepat. Silakan periksa kembali grafik dan coba lagi.")


# ---------------------------------------------------------------
# TAHAP 2: PERSIAPAN MISI

if st.session_state["tahap_uji"] == "persiapan":
    idx = st.session_state["misi_index"]
    m = MISI_DEF[idx]

    st.title(f"Persiapan Soal {idx + 1} dari {len(MISI_DEF)}")
    st.write("Sebelum memulai, silakan baca soal berikut dengan teliti.")
    st.info(f"**SOAL {idx + 1} — {m['judul']}**\n\n“{m['teks']}”")
    st.write(
        "Kamu dapat menggunakan fitur dashboard untuk menemukan jawaban. "
        "Jika mengalami kesulitan, kamu boleh menyerah pada soal ini."
    )

    if st.button("Saya Siap Mengerjakan", type="primary"):
        st.session_state["waktu_mulai"] = time.time()
        st.session_state["kesalahan"] = 0
        st.session_state["sumber_pilih"] = None
        st.session_state["klik_tren_tahun"] = None
        st.session_state["kec"] = "Semua kecamatan"
        st.session_state["status"] = "Semua status"
        st.session_state["tahun"] = TAHUN_MISI
        st.session_state["_prev"] = {
            "kec": "Semua kecamatan",
            "tahun": TAHUN_MISI,
            "status": "Semua status",
        }
        st.session_state["tahap_uji"] = "misi"
        st.rerun()

    st.stop()


# ---------------------------------------------------------------
# TAHAP 3: PENGERJAAN MISI

if st.session_state["tahap_uji"] == "misi":
    idx = st.session_state["misi_index"]
    m = MISI_DEF[idx]
    responden = st.session_state["responden"]

    st.title("Pengujian Dashboard")
    st.caption(f"Responden: {responden['nama']} ({responden['nim']})")

    st.markdown(
        f"""
        <div class="misi-quiz-box">
          <div class="misi-quiz-badge">Misi {idx + 1} dari {len(MISI_DEF)}</div>
          <p class="misi-quiz-title">{m['judul']}</p>
          <p class="misi-quiz-sub">“{m['teks']}”</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.button("Menyerah pada misi ini", on_click=lambda: catat_hasil_misi("menyerah", "Menyerah"))

    pesan = st.session_state.pop("pesan_misi", None)
    if pesan:
        {"error": st.error, "warning": st.warning}.get(pesan[0], st.warning)(pesan[1])

    if m["jenis"] == "pilihan_ganda" and (m.get("bebas_tahun") or st.session_state.get("tahun") == TAHUN_MISI):
        st.markdown(
            f"""
            <div class="misi-quiz-box">
              <div class="misi-quiz-badge">Pertanyaan Pilihan Ganda · {m['judul']}</div>
              <p class="misi-quiz-title">{m['pertanyaan']}</p>
              <p class="misi-quiz-sub">{m.get('petunjuk', 'Amati grafik di bawah lalu pilih salah satu opsi jawaban.')}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        with st.form(key=f"form_pg_misi_{idx + 1}"):
            st.radio(
                "Pilih jawaban:",
                m["opsi"],
                index=None,
                key=f"pg_misi_{idx + 1}",
                horizontal=m.get("horizontal", True),
            )
            st.form_submit_button("Kirim & Periksa Jawaban", type="primary", on_click=_kirim_pg)


# ---------------------------------------------------------------
# TAHAP 4: PEMBERITAHUAN DAN JEDA ANTAR-MISI

if st.session_state["tahap_uji"] == "jeda":
    idx = st.session_state["misi_index"]
    status = st.session_state.get("status_misi_terakhir", "berhasil")
    jawaban_terakhir = st.session_state.get("jawaban_misi_terakhir", "-")

    st.title(f"Hasil Soal {idx + 1}")

    if status == "berhasil":
        st.success(f"Selamat! Kamu berhasil menyelesaikan Soal {idx + 1}.")
        st.write(f"Jawaban tercatat: **{jawaban_terakhir}**.")
    else:
        st.warning(f"Soal {idx + 1} dicatat dengan status MENYERAH.")
        st.write("Tidak masalah, kamu bisa melanjutkan ke soal berikutnya.")

    if idx < len(MISI_DEF) - 1:
        st.info("Silakan beristirahat sejenak sebelum soal berikutnya.")
        tombol = "Lanjut ke Soal Berikutnya"
    else:
        st.info("Seluruh soal sudah selesai. Selanjutnya, isi kuesioner SUS.")
        tombol = "Lanjut ke Kuesioner SUS"

    st.button(tombol, type="primary", on_click=_lanjut_misi)

    st.stop()


def _kirim_sus(pertanyaan_sus):
    if st.session_state.get("tahap_uji") != "sus":
        return
    jawaban_sus = [st.session_state.get(f"nilai_sus_{i}") for i in range(len(pertanyaan_sus))]
    belum_diisi = [i + 1 for i, nilai in enumerate(jawaban_sus) if nilai is None]
    if belum_diisi:
        st.session_state["pesan_sus"] = (
            "Kamu harus mengisi seluruh pernyataan SUS terlebih dahulu! "
            f"Item yang belum diisi: nomor {', '.join(map(str, belum_diisi))}."
        )
        return
    skor = round(
        sum(nilai - 1 if i % 2 == 0 else 5 - nilai for i, nilai in enumerate(jawaban_sus)) * 2.5,
        2,
    )
    responden = st.session_state["responden"]
    data_sus = {
        "aksi": "SUS",
        "sid": responden["sid"],
        "nim": responden["nim"],
        "nama": responden["nama"],
        "skor_sus": skor,
    }
    for i, nilai in enumerate(jawaban_sus):
        data_sus[f"SUS_{i + 1}"] = nilai
    st.session_state["skor_sus_terakhir"] = skor
    st.session_state["jawaban_sus_terakhir"] = list(zip(pertanyaan_sus, jawaban_sus))
    st.session_state["tahap_uji"] = "selesai"
    simpan_hasil(data_sus)


# ---------------------------------------------------------------
# TAHAP 5: KUESIONER SUS

if st.session_state["tahap_uji"] == "sus":
    st.title("Kuesioner System Usability Scale")
    st.write("Berikan penilaian berdasarkan pengalaman menggunakan dashboard. Seluruh 10 pernyataan wajib diisi.")

    pertanyaan_sus = [
        "Saya akan sering menggunakan sistem ini.",
        "Saya merasa sistem ini terlalu rumit.",
        "Saya merasa sistem ini mudah digunakan.",
        "Saya membutuhkan bantuan orang lain untuk menggunakan sistem ini.",
        "Saya merasa fitur-fitur sistem ini berjalan dengan baik.",
        "Saya merasa terdapat banyak ketidakkonsistenan dalam sistem ini.",
        "Saya merasa orang lain akan mudah memahami cara menggunakan sistem ini.",
        "Saya merasa sistem ini membingungkan.",
        "Saya merasa percaya diri menggunakan sistem ini.",
        "Saya perlu belajar banyak hal sebelum dapat menggunakan sistem ini.",
    ]

    opsi_sus = [1, 2, 3, 4, 5]
    label_sus = {
        1: "1 · Sangat tidak setuju",
        2: "2 · Tidak setuju",
        3: "3 · Netral",
        4: "4 · Setuju",
        5: "5 · Sangat setuju",
    }

    pesan_sus = st.session_state.pop("pesan_sus", None)
    if pesan_sus:
        st.error(pesan_sus)

    with st.form("form_sus"):
        for i, pertanyaan in enumerate(pertanyaan_sus):
            st.radio(
                f"{i + 1}. {pertanyaan}",
                opsi_sus,
                index=None,
                format_func=lambda x: label_sus[x],
                horizontal=True,
                key=f"nilai_sus_{i}",
            )
        st.form_submit_button(
            "Kirim jawaban SUS",
            type="primary",
            on_click=lambda: _kirim_sus(pertanyaan_sus),
        )

    st.stop()


# ---------------------------------------------------------------
# TAHAP 6: SELESAI & RINGKASAN HASIL JAWABAN

if st.session_state["tahap_uji"] == "selesai":
    responden = st.session_state.get("responden", {})
    hasil_misi = st.session_state.get("hasil_misi", [])
    skor_sus = st.session_state.get("skor_sus_terakhir", 0.0)
    jawaban_sus_list = st.session_state.get("jawaban_sus_terakhir", [])

    st.success("Pengujian selesai. Terima kasih telah berpartisipasi!")
    st.subheader("Ringkasan Hasil Pengujian")
    st.write(f"**Nama:** {responden.get('nama', '-')} · **NIM:** {responden.get('nim', '-')}")

    total_misi = len(hasil_misi)
    berhasil_count = sum(1 for h in hasil_misi if h.get("hasil") == "berhasil")
    tcr = (berhasil_count / total_misi * 100) if total_misi else 0.0
    total_detik = round(sum(float(h.get("detik", 0)) for h in hasil_misi), 1)
    rata_detik = round(total_detik / total_misi, 1) if total_misi else 0.0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Tingkat Penyelesaian (TCR)", f"{tcr:.1f}%", f"{berhasil_count}/{total_misi} misi")
    c2.metric("Total Waktu", f"{total_detik} dtk")
    c3.metric("Rata-rata Waktu", f"{rata_detik} dtk")
    c4.metric("Skor SUS", f"{skor_sus:.2f}")

    st.markdown("#### Detail Jawaban Misi")
    if hasil_misi:
        df_rekap_misi = pd.DataFrame(
            [
                {
                    "Misi": h.get("misi", ""),
                    "Judul Misi": h.get("judul_misi", ""),
                    "Status": str(h.get("hasil", "")).upper(),
                    "Jawaban": h.get("jawaban", "-"),
                    "Waktu (detik)": h.get("detik", 0),
                    "Percobaan Salah": h.get("kesalahan", 0),
                }
                for h in hasil_misi
            ]
        )
        st.dataframe(df_rekap_misi, hide_index=True, width="stretch")

    if jawaban_sus_list:
        with st.expander("Lihat Detail Jawaban Kuesioner SUS"):
            label_skala = {
                1: "1 (Sangat tidak setuju)",
                2: "2 (Tidak setuju)",
                3: "3 (Netral)",
                4: "4 (Setuju)",
                5: "5 (Sangat setuju)",
            }
            df_sus_rekap = pd.DataFrame(
                [
                    {
                        "No": i + 1,
                        "Pernyataan": p,
                        "Jawaban": label_skala.get(n, str(n)),
                    }
                    for i, (p, n) in enumerate(jawaban_sus_list)
                ]
            )
            st.dataframe(df_sus_rekap, hide_index=True, width="stretch")

    st.stop()


# ---------------------------------------------------------------
# KOMPONEN DASHBOARD UTAMA

h_kiri, h_tahun, h_status, h_kec = st.columns([4.2, 1.3, 1.3, 1.6])

with h_kiri:
    st.markdown(
        '<div class="crumb">Pendidikan Dasar / Kota Semarang</div>'
        '<div class="title-row">'
        '<div class="page-title">Distribusi Sekolah Dasar</div>'
        '<span class="badge-contoh">DATA CONTOH</span>'
        "</div>"
        '<div class="page-sub">Gambaran pemerataan sekolah, guru, dan murid antar-kecamatan</div>',
        unsafe_allow_html=True,
    )

with h_tahun:
    st.session_state.setdefault("tahun", tahun_opsi[-1])
    tahun = st.selectbox("Tahun", tahun_opsi, key="tahun")

with h_status:
    status = st.selectbox("Status", ["Semua status", "Kurang", "Normal", "Padat"], key="status")

with h_kec:
    kec = st.selectbox(
        "Kecamatan",
        ["Semua kecamatan"] + kec_opsi,
        key="kec",
        on_change=_pilih_dari_dropdown,
    )

st.session_state["_prev"] = {"tahun": tahun, "status": status, "kec": kec}

d_tahun = df[df[COL_TAHUN] == tahun]
d_status = d_tahun if status == "Semua status" else d_tahun[d_tahun[COL_STATUS] == status]
r_status = ringkas[ringkas[COL_KODE].isin(d_status[COL_KODE])]
sorot = None if kec == "Semua kecamatan" else kec

n_sekolah = d_tahun["sekolah"].sum()
n_guru = d_tahun["guru"].sum()
n_murid = d_tahun["murid"].sum()
hitung_status = d_tahun[COL_STATUS].value_counts()
dot_abu = '<span class="dot" style="background:#888"></span>'

dots = "".join(
    f'<span style="color:{STATUS_COLOR[s]}"><span class="dot" style="background:{STATUS_COLOR[s]}"></span>'
    f"{int(hitung_status.get(s, 0))} {s}</span>"
    for s in ["Kurang", "Normal", "Padat"]
)
st.markdown(
    '<div class="kpi-grid">'
    + kpi_card(
        "Total sekolah",
        fmt_int(n_sekolah),
        f'{dot_abu}Negeri {fmt_int(d_tahun["sekolah_negeri"].sum())} &nbsp;|&nbsp; Swasta {fmt_int(d_tahun["sekolah_swasta"].sum())}',
    )
    + kpi_card("Total guru", fmt_int(n_guru), f"{dot_abu}{fmt_dec(n_murid / n_guru)} murid per guru")
    + kpi_card("Total murid", fmt_int(n_murid), f"{dot_abu}{fmt_dec(n_murid / n_sekolah)} murid per sekolah")
    + kpi_card(
        "Kecamatan menurut status",
        f'{len(d_tahun)}<span class="kpi-unit">kecamatan</span>',
        f'<div class="kpi-status">{dots}</div>',
    )
    + "</div>",
    unsafe_allow_html=True,
)

t_kiri, t_kanan = st.columns([1.5, 1])
with t_kiri:
    with st.container(border=True, key="card-peta"):
        card_header("Sebaran status per kecamatan", f"{len(d_tahun)} kecamatan · Kota Semarang · {tahun}")
        render_peta(d_tahun, d_status, sorot)
with t_kanan:
    with st.container(border=True, key="card-tren"):
        t_awal = str(tahun_opsi[0]).split("/")[0]
        t_akhir = str(tahun_opsi[-1]).split("/")[0]
        sub_wilayah = "" if kec == "Semua kecamatan" else f" · Kecamatan {kec}"
        card_header(
            "Tren jumlah murid",
            f"Perbandingan SD negeri dan swasta · {t_awal}–{t_akhir}{sub_wilayah}",
        )
        render_tren(df, kec, tahun)

b_kiri, b_kanan = st.columns(2)
with b_kiri:
    with st.container(border=True, key="card-rasio"):
        card_header(
            "Rasio murid-guru per kecamatan",
            "Murid per 1 guru · urutan tertinggi ke terendah",
            kanan_html="■ Merah = melewati ambang",
        )
        fig1, ambang = fig_rasio(d_status, d_tahun, sorot)
        st.plotly_chart(
            fig1,
            width="stretch",
            config={"displayModeBar": False},
            on_select=lambda: _pilih_dari_bar("bar_rasio"),
            selection_mode="points",
            key="bar_rasio",
        )
        st.markdown(
            card_foot(f"Ambang: di atas Q3 sebaran {len(d_tahun)} kecamatan ({fmt_dec(ambang)})", f"{len(d_status)} kecamatan"),
            unsafe_allow_html=True,
        )
with b_kanan:
    with st.container(border=True, key="card-prioritas"):
        card_header(
            "Peringkat prioritas per kecamatan",
            f"Indikator di luar Normal (0–{PRIORITAS_MAX}) · urutan tertinggi ke terendah",
            kanan_html=f"■ Merah = prioritas (≥ {PRIORITAS_MAX})",
        )
        st.plotly_chart(
            fig_prioritas(r_status, sorot),
            width="stretch",
            config={"displayModeBar": False},
            on_select=lambda: _pilih_dari_bar("bar_prioritas"),
            selection_mode="points",
            key="bar_prioritas",
        )
        st.markdown(
            card_foot(f"Ambang: {PRIORITAS_MAX} indikator = Prioritas", f"{len(r_status)} kecamatan"),
            unsafe_allow_html=True,
        )

with st.expander("Lihat data lengkap per kecamatan"):
    kolom_periode = [
        COL_KODE,
        "K4_Lama_Status_Kurang_Padat",
        "K7_Perubahan_Rasio_Murid_per_Guru",
        "K8_CAGR_Murid_Negeri",
        "K8_Status",
        "K10_Pergeseran_Proporsi_Swasta",
        "K11_Perubahan_Jumlah_Sekolah",
        COL_PRIORITAS,
    ]
    tabel = (
        d_status.merge(ringkas[kolom_periode], on=COL_KODE, how="left")
        .sort_values(COL_RASIO, ascending=False)[
            [
                COL_KEC, "sekolah", "guru", "murid", COL_RASIO, COL_STATUS, COL_STATUS_RASIO, COL_PRIORITAS,
                "K4_Lama_Status_Kurang_Padat", "K7_Perubahan_Rasio_Murid_per_Guru", "K8_CAGR_Murid_Negeri",
                "K8_Status", "K10_Pergeseran_Proporsi_Swasta", "K11_Perubahan_Jumlah_Sekolah",
            ]
        ]
        .rename(
            columns={
                COL_KEC: "Kecamatan",
                "sekolah": "Sekolah",
                "guru": "Guru",
                "murid": "Murid",
                COL_RASIO: "Murid per guru",
                COL_STATUS: "Status sebaran",
                COL_STATUS_RASIO: "Status rasio",
                COL_PRIORITAS: "Indikator di luar Normal",
                "K4_Lama_Status_Kurang_Padat": "Tahun Kurang/Padat",
                "K7_Perubahan_Rasio_Murid_per_Guru": "Perubahan murid per guru",
                "K8_CAGR_Murid_Negeri": "Pertumbuhan murid negeri (%/tahun)",
                "K8_Status": "Status tren murid negeri",
                "K10_Pergeseran_Proporsi_Swasta": "Pergeseran proporsi swasta (poin)",
                "K11_Perubahan_Jumlah_Sekolah": "Perubahan jumlah sekolah",
            }
        )
    )
    tabel = tabel.set_index("Kecamatan")
    st.dataframe(
        tabel,
        hide_index=False,
        width="stretch",
        column_config={
            "Murid per guru": st.column_config.NumberColumn(format="%.1f"),
            "Perubahan murid per guru": st.column_config.NumberColumn(format="%.2f"),
            "Pertumbuhan murid negeri (%/tahun)": st.column_config.NumberColumn(format="%.2f"),
            "Pergeseran proporsi swasta (poin)": st.column_config.NumberColumn(format="%.2f"),
        },
    )
    st.caption(
        f"Kolom Tahun Kurang/Padat sampai Perubahan jumlah sekolah, serta Indikator di luar Normal, "
        f"adalah ringkasan seluruh periode {tahun_opsi[0]} sampai {tahun_opsi[-1]}, bukan nilai tahun {tahun}."
    )

st.markdown(
    '<div class="foot">'
    "<div>DATA CONTOH · Angka, status, dan ambang batas bersifat ilustratif; bukan statistik resmi.</div>"
    '<div class="foot-right">'
    "<div>Batas wilayah: OSM / HOT 2018 · disederhanakan</div>"
    "<div>Sumber data: BPS Kota Semarang</div>"
    "</div>"
    "</div>",
    unsafe_allow_html=True,
)