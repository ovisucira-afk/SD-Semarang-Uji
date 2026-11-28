import glob
import json
import math
import os
import re
import time

import pandas as pd
import requests
import plotly.graph_objects as go
import streamlit as st

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# Cari file dataset di folder app.py (tahan terhadap nama "... (1).xlsx" hasil download ulang)
_cari = sorted(glob.glob(os.path.join(BASE_DIR, "Dataset_Persebaran_SD_Semarang_Revisi*.xlsx")))
DATA_PATH = _cari[0] if _cari else os.path.join(BASE_DIR, "Dataset_Persebaran_SD_Semarang_Revisi.xlsx")
GEO_PATH = os.path.join(BASE_DIR, "semarang_kecamatan.geojson")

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
# (warna terang, warna pekat): pekat = nilai K1 makin ekstrem di dalam statusnya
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
.stApp {{ background: #FFFFFF; font-family: 'Inter', sans-serif; color: {C_TEKS}; }}
.block-container {{ padding-top: 1.6rem; padding-bottom: 2rem; max-width: 1440px; }}
header[data-testid="stHeader"] {{ background: transparent; }}
#MainMenu, footer {{ visibility: hidden; }}
.crumb {{ font-size: 11px; letter-spacing: .06em; color: {C_REDUP}; font-weight: 500; text-transform: uppercase; }}
.page-title {{ font-size: 30px; font-weight: 700; line-height: 1.15; margin: 6px 0 4px 0; }}
.page-sub {{ font-size: 13px; color: {C_REDUP}; }}
div[data-testid="stSelectbox"] label p {{ font-size: 12px; color: {C_REDUP}; }}
.kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 1rem; }}
.kpi {{ border: 1px solid {C_GARIS}; border-radius: 12px; padding: 16px 20px; background: #fff; height: 118px; }}
.kpi-label {{ font-size: 13px; color: {C_REDUP}; }}
.kpi-value {{ font-size: 32px; font-weight: 600; line-height: 1.2; margin: 4px 0 6px 0; }}
.kpi-unit {{ font-size: 14px; font-weight: 400; color: {C_REDUP}; margin-left: 6px; }}
.kpi-sub {{ font-size: 12px; color: {C_REDUP}; }}
.dot {{ display: inline-block; width: 7px; height: 7px; border-radius: 50%; margin-right: 5px; vertical-align: middle; }}
.kpi-status span {{ margin-right: 14px; font-size: 12px; font-weight: 500; }}
div[data-testid="stVerticalBlockBorderWrapper"] {{ border-color: {C_GARIS}; border-radius: 12px; }}
.card-title {{ font-size: 17px; font-weight: 600; margin: 0; }}
.card-sub {{ font-size: 12px; color: {C_REDUP}; margin: 2px 0 10px 0; }}
.card-foot {{ display: flex; justify-content: space-between; border-top: 1px solid #EEEEEE; margin-top: 6px; padding-top: 8px; font-size: 11px; color: {C_REDUP}; }}
.card-foot .merah {{ color: {C_MERAH}; }}
.legend-peta {{ display: flex; gap: 22px; margin: 0 0 4px 0; flex-wrap: wrap; }}
.legend-item {{ min-width: 120px; }}
.legend-item .lab {{ font-size: 12px; font-weight: 500; }}
.legend-bar {{ height: 4px; border-radius: 2px; margin-top: 3px; }}
.legend-tren {{ display: flex; gap: 20px; font-size: 12px; font-weight: 500; margin-bottom: 2px; }}
.tip {{ border: 1px solid {C_GARIS}; border-radius: 12px; padding: 14px 18px; background: #fff; box-shadow: 0 1px 4px rgba(0,0,0,.05); }}
.tip-eyebrow {{ font-size: 10px; letter-spacing: .06em; color: {C_REDUP}; text-transform: uppercase; font-weight: 500; }}
.tip-title {{ font-size: 18px; font-weight: 600; margin: 4px 0 8px 0; }}
.pill {{ display: inline-block; font-size: 11px; font-weight: 500; padding: 3px 10px; border-radius: 999px; margin-bottom: 10px; }}
.tip-row {{ display: flex; justify-content: space-between; font-size: 13px; color: {C_REDUP}; padding: 4px 0; }}
.tip-row b {{ color: {C_TEKS}; font-weight: 600; }}
.tip-total {{ display: flex; justify-content: space-between; font-size: 13px; font-weight: 600; border-top: 1px solid #EEEEEE; margin-top: 6px; padding-top: 8px; }}
.tip-hint {{ font-size: 12px; color: {C_REDUP}; border: 1px dashed {C_GARIS}; border-radius: 12px; padding: 14px 18px; }}
.strip {{ display: flex; align-items: center; gap: 28px; flex-wrap: wrap; border: 1px solid {C_GARIS}; border-radius: 12px; padding: 10px 16px; margin-top: 6px; }}
.strip-head {{ display: flex; align-items: center; gap: 10px; }}
.strip-title {{ font-size: 15px; font-weight: 600; }}
.strip .pill {{ margin-bottom: 0; }}
.strip-item {{ display: flex; flex-direction: column; font-size: 11px; color: {C_REDUP}; }}
.strip-item b {{ font-size: 15px; font-weight: 600; }}
.foot {{ display: flex; justify-content: space-between; gap: 24px; font-size: 11px; color: {C_REDUP}; margin-top: 14px; }}
@media (max-width: 900px) {{
  .kpi-grid {{ grid-template-columns: repeat(2, 1fr); gap: .6rem; }}
}}
@media (max-width: 640px) {{
  .block-container {{ padding: 1rem .75rem 1.5rem .75rem; }}
  .page-title {{ font-size: 22px; }}
  .page-sub {{ font-size: 12px; }}
  .kpi {{ height: auto; min-height: 96px; padding: 12px 14px; }}
  .kpi-label {{ font-size: 12px; }}
  .kpi-value {{ font-size: 24px; margin: 2px 0 4px 0; }}
  .kpi-unit {{ font-size: 12px; }}
  .kpi-sub {{ font-size: 11px; line-height: 1.5; }}
  .kpi-status span {{ display: inline-block; margin-right: 8px; font-size: 11px; }}
  .card-title {{ font-size: 15px; }}
  .card-foot {{ flex-direction: column; gap: 2px; }}
  .legend-peta {{ gap: 12px; }}
  .legend-item {{ min-width: 90px; }}
  .strip {{ gap: 12px 18px; }}
  .strip-head {{ width: 100%; }}
  .foot {{ flex-direction: column; gap: 4px; }}
  /* tiga dropdown filter sejajar satu baris */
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


@st.cache_data
def load_data(path):
    fakta = pd.read_excel(path, sheet_name="Fakta_Tahunan").rename(columns=RENAME)
    ringkas = pd.read_excel(path, sheet_name="Ringkasan_Periode")
    dim = pd.read_excel(path, sheet_name="Dim_Kecamatan")
    for t in (fakta, ringkas, dim):
        t[COL_KEC] = t[COL_KEC].astype(str).str.strip()
    fakta = fakta.merge(dim[[COL_KODE, COL_KUNCI]], on=COL_KODE, how="left")
    return fakta, ringkas


def card_header(title, sub=""):
    st.markdown(
        f'<p class="card-title">{title}</p><p class="card-sub">{sub}</p>',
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
        paper_bgcolor="white",
        plot_bgcolor="white",
        font=dict(family="Inter, sans-serif", size=11, color="#444"),
        showlegend=False,
        bargap=0.38,
        dragmode=False,
        clickmode="event+select",
    )
    return fig


def fig_rasio(d_filter, d_tahun, sorot=None):
    d = d_filter.sort_values(COL_RASIO, ascending=False)
    ambang = d_tahun[COL_RASIO].quantile(0.75)
    tinggi = (d[COL_STATUS_RASIO] == "Tinggi").tolist()
    opasitas = [1 if (sorot is None or k == sorot) else 0.3 for k in d[COL_KEC]]

    fig = go.Figure(
        go.Bar(
            x=d[COL_RASIO],
            y=d[COL_KEC],
            orientation="h",
            marker=dict(color=[C_MERAH if t else C_ABU for t in tinggi], opacity=opasitas),
            text=[fmt_dec(v) + (" · Tinggi" if t else "") for v, t in zip(d[COL_RASIO], tinggi)],
            textposition="outside",
            textfont=dict(size=10, color=[C_MERAH if t else "#555" for t in tinggi]),
            cliponaxis=False,
            hovertemplate="<b>%{y}</b><br>Murid per guru: %{x:.1f}<extra></extra>",
        )
    )
    fig.add_vline(x=ambang, line_dash="dot", line_color="#8A8A8A", line_width=1)
    base_layout(fig, max(230, 26 * len(d) + 70))
    fig.update_xaxes(
        side="top",
        range=[0, d_tahun[COL_RASIO].max() * 1.25],
        showgrid=True,
        gridcolor="#F0F0F0",
        zeroline=False,
        tickfont=dict(size=10, color="#888"),
    )
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=11, color="#333"))
    return fig, ambang


def fig_prioritas(r_filter, sorot=None):
    d = r_filter.sort_values([COL_PRIORITAS, COL_PERINGKAT], ascending=[False, True])
    prioritas = (d[COL_PRIORITAS] >= PRIORITAS_MAX).tolist()
    opasitas = [1 if (sorot is None or k == sorot) else 0.3 for k in d[COL_KEC]]

    fig = go.Figure(
        go.Bar(
            x=d[COL_PRIORITAS],
            y=d[COL_KEC],
            orientation="h",
            marker=dict(color=[C_MERAH if p else C_ABU for p in prioritas], opacity=opasitas),
            text=[f"{int(v)}" + (" · Prioritas" if p else "") for v, p in zip(d[COL_PRIORITAS], prioritas)],
            textposition="outside",
            textfont=dict(size=10, color=[C_MERAH if p else "#555" for p in prioritas]),
            cliponaxis=False,
            hovertemplate="<b>%{y}</b><br>Indikator di luar Normal: %{x}<extra></extra>",
        )
    )
    base_layout(fig, max(230, 26 * len(d) + 70))
    fig.update_xaxes(
        side="top",
        range=[0, PRIORITAS_MAX + 0.7],
        tickvals=list(range(PRIORITAS_MAX + 1)),
        showgrid=True,
        gridcolor="#F0F0F0",
        zeroline=False,
        tickfont=dict(size=10, color="#888"),
    )
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=11, color="#333"))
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
    """Skala 0-1 per kecamatan: makin besar = nilai K1 makin ekstrem di dalam statusnya.
    Kurang: makin kecil makin pekat. Padat: makin besar makin pekat.
    Normal: makin jauh dari tengah rentang Normal makin pekat."""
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


def _pilih_dari_bar(key):
    """Klik batang pada grafik rasio/prioritas: set dropdown Kecamatan (klik lagi = batal pilih)."""
    sel = st.session_state.get(key) or {}
    pts = (sel.get("selection") or {}).get("points", [])
    nama = pts[0].get("y") if pts else None
    st.session_state["kec"] = nama if nama else "Semua kecamatan"


def _pilih_dari_peta():
    """Callback klik peta: set dropdown Kecamatan (klik lagi pada yang sama = batal pilih)."""
    sel = st.session_state.get("peta_pilih")
    pts = (sel or {}).get("selection", {}).get("points", []) if sel else []
    if not pts:
        st.session_state["kec"] = "Semua kecamatan"
        return
    nama = None
    p = pts[0]
    cd = p.get("customdata")
    if cd:
        nama = cd[0]
    if nama:
        st.session_state["kec"] = nama


def render_peta(d_tahun, d_status, sorot):
    geo, titik = load_geo(GEO_PATH)
    d = d_tahun.reset_index(drop=True).copy()
    d["_int"] = _intensitas(d)
    aktif_kode = set(d_status[COL_KODE])

    warna, label_pts = [], []
    luas_urut = sorted(v[2] for v in titik.values())
    ambang_luas = luas_urut[len(luas_urut) // 2]  # kecamatan di atas median luas diberi nama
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
        if luas >= ambang_luas:  # kecamatan besar: nama di atas, huruf status di bawah (teks peta tak mendukung baris baru)
            label_pts.append((lx, ly + 0.0065, _singkat(r[COL_KEC]), wt, 9))
            label_pts.append((lx, ly - 0.0055, huruf, wt, 12))
        else:
            label_pts.append((lx, ly, huruf, wt, 11))

    n = len(d)
    skala = [[i / (n - 1), warna[i]] for i in range(n)]
    # Plotly butuh stop yang tidak turun; stop sama persis dengan z = indeks, jadi tiap area punya warna sendiri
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
    if sorot is not None:  # garis tebal pada kecamatan terpilih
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
    # Scattermap tidak mendukung warna/ukuran teks per titik: satu trace per kombinasi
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
    # Basemap putih (tanpa tile/token/CDN); pusat dan zoom dihitung dari batas GeoJSON
    lons = [x for ft in geo["features"] for ring in ft["geometry"]["coordinates"] for x, _ in ring]
    lats = [y for ft in geo["features"] for ring in ft["geometry"]["coordinates"] for _, y in ring]
    pusat = dict(lon=(min(lons) + max(lons)) / 2, lat=(min(lats) + max(lats)) / 2)
    zoom = min(
        math.log2(360 * (330 if MOBILE else 620) / (512 * (max(lons) - min(lons)))),
        math.log2(360 * (340 if MOBILE else 420) / (512 * (max(lats) - min(lats)) * 1.02)),
    ) - 0.05
    base_layout(fig, 360 if MOBILE else 440)
    fig.update_layout(
        map=dict(style="white-bg", center=pusat, zoom=zoom),
        margin=dict(l=0, r=0, t=6, b=0),
        clickmode="event+select",
    )

    # Legenda: gradasi terang ke pekat per status (jumlah kecamatan mengikuti tahun terpilih)
    hitung = d[COL_STATUS].value_counts()
    legenda = "".join(
        f'<div class="legend-item"><div class="lab" style="color:{STATUS_COLOR[s]}">'
        f'{STATUS_HURUF[s]} · {s} ({int(hitung.get(s, 0))})</div>'
        f'<div class="legend-bar" style="background:linear-gradient(90deg,{STATUS_SKALA[s][0]},{STATUS_SKALA[s][1]})"></div></div>'
        for s in ["Kurang", "Normal", "Padat"]
    )
    st.markdown(f'<div class="legend-peta">{legenda}</div>', unsafe_allow_html=True)

    st.plotly_chart(
        fig,
        use_container_width=True,
        config={"displayModeBar": False},
        on_select=_pilih_dari_peta,
        selection_mode="points",
        key="peta_pilih",
    )
    if sorot is not None:  # rincian kecamatan terpilih: satu baris di bawah peta
        r = d[d[COL_KEC] == sorot].iloc[0]
        warna_s = STATUS_COLOR[r[COL_STATUS]]
        terang = STATUS_SKALA[r[COL_STATUS]][0]
        tinggi = r[COL_STATUS_RASIO] == "Tinggi"

        def sel(label, nilai, warna=C_TEKS):
            return f'<div class="strip-item"><span>{label}</span><b style="color:{warna}">{nilai}</b></div>'

        st.markdown(
            f'<div class="strip"><div class="strip-head"><div class="strip-title">Kecamatan {r[COL_KEC]}</div>'
            f'<span class="pill" style="background:{terang};color:{warna_s}">'
            f"{STATUS_HURUF[r[COL_STATUS]]} · {r[COL_STATUS]}</span></div>"
            + sel("Sekolah", fmt_int(r["sekolah"]))
            + sel("Guru", fmt_int(r["guru"]))
            + sel("Murid", fmt_int(r["murid"]))
            + sel("Murid per sekolah", fmt_dec(r[COL_K1]))
            + sel("Rasio murid-guru", f"{fmt_dec(r[COL_RASIO])} : 1", C_MERAH if tinggi else C_TEKS)
            + "</div>",
            unsafe_allow_html=True,
        )
    st.markdown(
        card_foot("K / N / P menunjukkan status distribusi, bukan jumlah murid.", "Makin pekat = makin ekstrem dalam statusnya", merah=False),
        unsafe_allow_html=True,
    )


def _tick_ribuan(ymax):
    """Tick sumbu-y yang rapi dengan satuan 'rb'."""
    langkah = next((k for k in [100, 250, 500, 1000, 2500, 5000, 10000, 25000, 50000] if ymax / k <= 5), 50000)
    vals = list(range(0, int(ymax) + langkah, langkah))

    def f(v):
        return "0" if v == 0 else (f"{v / 1000:g}".replace(".", ",") + " rb" if v >= 1000 else str(v))

    return vals, [f(v) for v in vals]


def render_tren(df_all, kecamatan, tahun=None):
    d = df_all if kecamatan in (None, "Semua kecamatan") else df_all[df_all[COL_KEC] == kecamatan]
    t = d.groupby(COL_TAHUN)[["murid_negeri", "murid_swasta", "murid"]].sum().reset_index().sort_values(COL_TAHUN)
    x = [s[:5] + s[7:] if re.fullmatch(r"\d{4}/\d{4}", s) else s for s in t[COL_TAHUN]]  # 2022/2023 -> 2022/23
    ukuran = [10 if th == tahun else 7 for th in t[COL_TAHUN]]

    fig = go.Figure()
    for kol, nama, warna, simbol in [
        ("murid_negeri", "Negeri", C_NEGERI, "circle-open"),
        ("murid_swasta", "Swasta", C_SWASTA, "square-open"),
    ]:
        teks = [fmt_int(v) for v in t[kol]]  # nilai tiap titik tampil langsung, tanpa perlu hover
        fig.add_trace(
            go.Scatter(
                x=x,
                y=t[kol],
                name=nama,
                mode="lines+markers+text",
                line=dict(color=warna, width=2.4),
                marker=dict(symbol=simbol, size=ukuran, color=warna, line=dict(width=2, color=warna)),
                text=teks,
                textposition="top center",
                textfont=dict(size=10 if MOBILE else 11, color=warna),
                cliponaxis=False,
                hoverinfo="skip",
            )
        )
    ymax = max(t["murid_negeri"].max(), t["murid_swasta"].max()) * 1.18
    tv, tt = _tick_ribuan(ymax)
    base_layout(fig, 280 if MOBILE else 350)
    fig.update_layout(margin=dict(l=0, r=24, t=10, b=6), hovermode=False)
    fig.update_xaxes(type="category", showgrid=False, tickfont=dict(size=11, color="#555"), linecolor=C_GARIS)
    fig.update_yaxes(
        range=[0, tv[-1]],
        tickvals=tv,
        ticktext=tt,
        showgrid=True,
        gridcolor="#F0F0F0",
        zeroline=False,
        tickfont=dict(size=10, color="#888"),
        title=dict(text="Jumlah murid", font=dict(size=10, color="#888")),
    )

    st.markdown(
        f'<div class="legend-tren"><span style="color:{C_NEGERI}">○ Negeri</span>'
        f'<span style="color:{C_SWASTA}">□ Swasta</span></div>',
        unsafe_allow_html=True,
    )
    # staticPlot: grafik tren tidak bisa diketuk/digeser, jadi tidak ada tooltip yang muncul-hilang di HP
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False, "staticPlot": True})

    # Footer: total tahun terpilih + perubahan sejak tahun pertama
    baris = t[t[COL_TAHUN] == tahun].iloc[0] if tahun in set(t[COL_TAHUN]) else t.iloc[-1]
    pertama = t.iloc[0]

    def delta(kol):
        v = (baris[kol] / pertama[kol] - 1) * 100 if pertama[kol] else 0
        return ("+" if v > 0 else "−" if v < 0 else "") + fmt_dec(abs(v)) + "%"

    st.markdown(
        card_foot(
            f"{baris[COL_TAHUN]} · {fmt_int(baris['murid'])} murid (negeri + swasta)",
            f"Sejak {pertama[COL_TAHUN]}: negeri {delta('murid_negeri')} · swasta {delta('murid_swasta')}",
            merah=False,
        ),
        unsafe_allow_html=True,
    )


try:
    df, ringkas = load_data(DATA_PATH)
except FileNotFoundError:
    st.error(f"File data tidak ditemukan: {DATA_PATH}. Letakkan di folder yang sama dengan app.py.")
    st.stop()

tahun_opsi = sorted(df[COL_TAHUN].unique())
kec_opsi = sorted(df[COL_KEC].unique())


# ---------------------------------------------------------------- MODE MISI (uji kinerja)
# Aktif bila link berisi ?misi=M1&sid=<id>. Tanpa parameter itu, dashboard tampil normal.
TAHUN_MISI = "2025/2026"
MISI_DEF = {
    "M1": dict(
        teks="Pada peta, temukan kecamatan dengan rata-rata murid per sekolah tertinggi (terpadat) "
        "pada tahun ajaran 2025/2026, lalu pilih kecamatan tersebut.",
        jenis="pilih", target="Tembalang",
    ),
    "M2": dict(
        teks="Pada grafik rasio murid-guru, temukan kecamatan dengan rasio murid per guru tertinggi "
        "pada tahun ajaran 2025/2026, lalu pilih kecamatan tersebut.",
        jenis="pilih", target="Genuk",
    ),
    "M3": dict(
        teks="Pilih Kecamatan Gunung Pati, lihat grafik tren jumlah murid, lalu jawab: berapa jumlah "
        "murid SD swasta pada tahun ajaran 2025/2026?",
        jenis="jawab", kec="Gunung Pati", opsi=["1.066", "1.192", "1.313", "1.422"], target="1.422",
    ),
}
MISI = st.query_params.get("misi")
SID = st.query_params.get("sid", "")


def _apps_url():
    try:
        return os.environ.get("APPS_URL") or st.secrets["APPS_URL"]
    except Exception:
        return ""


def _kirim_misi(hasil, jawaban=""):
    """Catat hasil misi ke Apps Script (sekali saja per sesi)."""
    if "selesai" in st.session_state:
        return
    jejak = st.session_state.get("jejak", [])
    payload = dict(
        aksi="misi", sid=SID, misi=MISI, hasil=hasil, jawaban=jawaban,
        detik=round(time.time() - st.session_state["t0"], 1),
        klik=len(jejak), jejak=" > ".join(jejak),
    )
    url = _apps_url()
    if url:
        try:
            requests.post(url, json=payload, timeout=10)
        except Exception:
            pass
    st.session_state["selesai"] = hasil


if MISI in MISI_DEF:
    m = MISI_DEF[MISI]
    st.session_state.setdefault("t0", time.time())
    # jejak interaksi: bandingkan nilai filter sekarang dengan snapshot run sebelumnya
    jejak = st.session_state.setdefault("jejak", [])
    for k_ in ("tahun", "status", "kec"):
        sebelum = st.session_state.get("_prev", {}).get(k_)
        sekarang = st.session_state.get(k_)
        if sebelum is not None and sekarang is not None and sebelum != sekarang:
            jejak.append(f"{k_}={sekarang}")

    if m["jenis"] == "pilih" and st.session_state.get("kec") == m["target"] and st.session_state.get("tahun") == TAHUN_MISI:
        _kirim_misi("berhasil")

    if "selesai" in st.session_state:
        ok = st.session_state["selesai"] == "berhasil"
        st.markdown(
            f'<div style="border:1px solid {C_NORMAL if ok else C_REDUP};background:{"#EAF4EE" if ok else "#F3F3F3"};'
            f'border-radius:12px;padding:18px 20px;font-size:15px;font-weight:600;">'
            f'{"✓ Misi selesai." if ok else "Misi dicatat."} Kembali ke halaman kuesioner untuk melanjutkan.</div>',
            unsafe_allow_html=True,
        )
        st.stop()

    st.markdown(
        f'<div style="border:1px solid {C_GARIS};border-left:5px solid {C_NEGERI};border-radius:12px;'
        f'padding:12px 16px;margin-bottom:10px;font-size:14px;"><b>Misi {MISI[1:]} dari 3</b><br>{m["teks"]}</div>',
        unsafe_allow_html=True,
    )
    jawaban = None
    if m["jenis"] == "jawab":
        jawaban = st.radio("Jawaban", m["opsi"], index=None, horizontal=True, key="jawaban_misi")
    bc1, bc2, _ = st.columns([1.2, 1.4, 4])
    with bc1:
        if m["jenis"] == "jawab" and st.button("Kirim jawaban", type="primary", disabled=jawaban is None):
            benar = jawaban == m["target"] and st.session_state.get("kec") == m["kec"]
            _kirim_misi("berhasil" if benar else "salah", jawaban)
            st.rerun()
    with bc2:
        if st.button("Saya tidak menemukan"):
            _kirim_misi("menyerah")
            st.rerun()

h_kiri, h_tahun, h_status, h_kec = st.columns([4.2, 1.3, 1.3, 1.6])
with h_kiri:
    st.markdown(
        '<div class="crumb">Pendidikan Dasar / Kota Semarang</div>'
        '<div class="page-title">Distribusi Sekolah Dasar</div>'
        '<div class="page-sub">Gambaran pemerataan sekolah, guru, dan murid antar-kecamatan</div>',
        unsafe_allow_html=True,
    )
with h_tahun:
    tahun = st.selectbox("Tahun", tahun_opsi, index=len(tahun_opsi) - 1, key="tahun")
with h_status:
    status = st.selectbox("Status", ["Semua status", "Kurang", "Normal", "Padat"], key="status")
with h_kec:
    kec = st.selectbox("Kecamatan", ["Semua kecamatan"] + kec_opsi, key="kec")

st.session_state["_prev"] = {"tahun": tahun, "status": status, "kec": kec}
d_tahun = df[df[COL_TAHUN] == tahun]
d_status = d_tahun if status == "Semua status" else d_tahun[d_tahun[COL_STATUS] == status]
r_status = ringkas[ringkas[COL_KODE].isin(d_status[COL_KODE])]
sorot = None if kec == "Semua kecamatan" else kec

st.write("")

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
        f'{dot_abu}Negeri {fmt_int(d_tahun["sekolah_negeri"].sum())} | Swasta {fmt_int(d_tahun["sekolah_swasta"].sum())}',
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

st.write("")

t_kiri, t_kanan = st.columns([1.45, 1])
with t_kiri:
    with st.container(border=True):
        card_header("Sebaran status per kecamatan", f"{len(d_tahun)} kecamatan · Kota Semarang · {tahun}")
        render_peta(d_tahun, d_status, sorot)
with t_kanan:
    with st.container(border=True):
        card_header(
            "Tren jumlah murid",
            f"Perbandingan SD negeri dan swasta · {tahun_opsi[0]} sampai {tahun_opsi[-1]} · "
            + ("seluruh kota" if kec == "Semua kecamatan" else f"Kecamatan {kec}"),
        )
        render_tren(df, kec, tahun)

st.write("")

b_kiri, b_kanan = st.columns(2)
with b_kiri:
    with st.container(border=True):
        card_header("Rasio murid-guru per kecamatan", "Murid per 1 guru · urutan tertinggi ke terendah")
        fig1, ambang = fig_rasio(d_status, d_tahun, sorot)
        st.plotly_chart(
            fig1,
            use_container_width=True,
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
    with st.container(border=True):
        card_header(
            "Peringkat prioritas per kecamatan",
            f"Jumlah indikator di luar Normal, skala 0-{PRIORITAS_MAX} · urutan tertinggi ke terendah",
        )
        st.plotly_chart(
            fig_prioritas(r_status, sorot),
            use_container_width=True,
            config={"displayModeBar": False},
            on_select=lambda: _pilih_dari_bar("bar_prioritas"),
            selection_mode="points",
            key="bar_prioritas",
        )
        st.markdown(
            card_foot(f"Ambang: {PRIORITAS_MAX} indikator = Prioritas", f"{len(r_status)} kecamatan"),
            unsafe_allow_html=True,
        )

st.write("")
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
    tabel = tabel.set_index("Kecamatan")  # kolom indeks otomatis beku saat tabel digeser ke kanan
    st.dataframe(
        tabel,
        hide_index=False,
        use_container_width=True,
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
    "<span>Status Kurang/Normal/Padat adalah peringkat relatif antar-kecamatan pada tahun yang dipilih.</span>"
    "<span>Sumber data: BPS Kota Semarang</span>"
    "</div>",
    unsafe_allow_html=True,
)