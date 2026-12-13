# -*- coding: utf-8 -*-
"""
JejakWisata — Final Project Analisis Data Statistik 2026
Aplikasi Streamlit satu berkas: jelajah 49.208 ulasan TripAdvisor (Bali, Malang, Jogja).
Sumber analisis: notebook "15_FP ADS K_Syntax & Output.ipynb".
Data: letakkan berkas Excel hasil bagian 10 notebook (sheet Clean_Data, dst.) di folder yang sama dengan app.py.
"""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

st.set_page_config(
    page_title="JejakWisata — Jelajah ulasan TripAdvisor",
    page_icon="🧭",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ───────────────────────────── KONSTANTA ─────────────────────────────
NAVY, BG, ORANGE = "#102D46", "#EDF6FB", "#C2410C"
LOW_C, HIGH_C = "#C2410C", "#2F6B99"
DEST_ORDER = ["Bali", "Malang", "Yogyakarta"]
DEST_COLOR = {"Bali": "#2A9D8F", "Malang": "#E9C46A", "Yogyakarta": "#E76F51"}
DEST_LABEL = {"Bali": "Bali", "Malang": "Malang", "Yogyakarta": "Jogja"}
MODE_ID = {"Couples": "Pasangan", "Family": "Keluarga", "Friends": "Teman", "Solo": "Solo", "Business": "Bisnis"}
MODE_ORDER = ["Couples", "Family", "Friends", "Solo", "Business"]
MONTHS = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
          "September", "Oktober", "November", "Desember"]
MON3 = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
PAGES = ["Beranda", "Dashboard", "Eksplorasi", "Rekomendasi", "Model", "Tentang Data"]
TABS = ["Bandingkan tempat", "Profil pengulas", "Waktu kunjungan"]
SMALL_N = 100

# Nilai berikut disalin dari output notebook (bagian 7.6 dan 9) yang tidak ada di sheet Excel.
CONF = [[4606, 3125], [728, 1351]]          # baris = aktual (4–5, 1–3), kolom = prediksi, ambang 0,50
SEG_NEGARA = {
    1: {"nama": "Pasar dengan tujuan lebih beragam",
        "negara": ["Indonesia", "Singapore", "Malaysia", "Poland", "Philippines", "Georgia"],
        "ciri": "Rata-rata porsi Yogyakarta 38,8% dan mode Friends 28,4%."},
    2: {"nama": "Pasar yang terkonsentrasi di Bali",
        "negara": ["Australia", "United Kingdom", "United States", "India", "New Zealand", "Canada", "Netherlands",
                   "South Africa", "China", "Germany", "United Arab Emirates", "Thailand", "France"],
        "ciri": "Rata-rata porsi Bali 93,8% dan mode Couples 46,6%."},
}
SEG_META = {"min_ulasan": 300, "cakupan": 88.0, "silhouette": 0.253}
SIL_ATRAKSI = 0.374
CLUSTER_FALLBACK = {
    1: ("Malang – wisata bersama teman", "Uji paket kelompok kecil dan pantau rating saat volume naik."),
    2: ("Bali – pasangan dan keluarga", "Pisahkan evaluasi pengalaman pantai dan atraksi keluarga."),
    3: ("Yogyakarta – budaya dan wisata kelompok", "Tinjau informasi kunjungan di Palace dan Malioboro bersama pengelola."),
    4: ("Malang – keluarga dan pasar domestik", "Kumpulkan umpan balik keluarga sebelum memperluas promosi."),
}
QUAD = {
    "Perbaiki": ("Ulasan banyak, rating di bawah median.",
                 "Kumpulkan alasan rating rendah (misalnya survei singkat atau kolom alasan) sebelum merancang perbaikan."),
    "Pertahankan": ("Ulasan banyak, rating di atas median.",
                    "Pertahankan pengalaman yang ada dan pantau rating tiap tahun."),
    "Uji promosi": ("Ulasan lebih sedikit, rating di atas median.",
                    "Uji promosi terbatas, lalu pantau apakah rating bertahan saat volume ulasan naik."),
    "Telusuri": ("Ulasan lebih sedikit, rating di bawah median.",
                 "Kumpulkan lebih banyak ulasan dan umpan balik sebelum mengambil tindakan."),
}
QUAD_COLOR = {"Perbaiki": "#C2410C", "Pertahankan": "#2F6B99", "Uji promosi": "#2A7F62", "Telusuri": "#6B5B95"}


# ───────────────────────────── FORMAT ANGKA ─────────────────────────────
def fi(x) -> str:
    return f"{int(round(float(x))):,}".replace(",", ".")


def fd(x, d: int = 2) -> str:
    return f"{float(x):,.{d}f}".replace(",", "§").replace(".", ",").replace("§", ".")


def fp(x, d: int = 1) -> str:
    return fd(x, d) + "%"


def dn(d: str) -> str:
    return DEST_LABEL.get(d, d)


# ───────────────────────────── PEMBACAAN DATA ─────────────────────────────
BASE = Path(__file__).resolve().parent


def _dirs():
    return [BASE, Path.cwd()]


def find_excel():
    import openpyxl
    seen = set()
    for d in _dirs():
        for p in sorted(d.glob("*.xlsx")):
            if p.name.startswith("~$") or p in seen:
                continue
            seen.add(p)
            try:
                wb = openpyxl.load_workbook(p, read_only=True)
                ok = "Clean_Data" in wb.sheetnames
                wb.close()
                if ok:
                    return p
            except Exception:
                continue
    return None


def find_json():
    for d in _dirs():
        for p in sorted(d.glob("*.json")):
            if "tripadvisor" in p.name.lower() or "ringkasan" in p.name.lower():
                return p
    return None


@st.cache_data(show_spinner="Memuat data ulasan TripAdvisor…")
def load_excel(path: str, mtime: float):
    sheets = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    df = sheets.pop("Clean_Data").copy()
    for c in ["Destination", "VisitMode", "Attraction", "Country"]:
        df[c] = df[c].astype(str).str.strip()
    df["Rating"] = df["Rating"].astype(int)
    df["LowRating"] = (df["Rating"] <= 3).astype(int)
    df["VisitYear"] = df["VisitYear"].astype(int)
    df["VisitMonth"] = df["VisitMonth"].astype(int)
    return df, sheets


@st.cache_data(show_spinner="Memuat ringkasan…")
def load_json(path: str, mtime: float):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


# ───────────────────────────── TABEL TURUNAN ─────────────────────────────
def attr_table(df: pd.DataFrame) -> pd.DataFrame:
    g = (df.groupby(["Destination", "Attraction"])
         .agg(n=("Rating", "size"), rata2_rating=("Rating", "mean"), n_rendah=("LowRating", "sum"))
         .reset_index())
    g["persen_rating_rendah"] = 100 * g["n_rendah"] / g["n"]
    g["sampel_kecil"] = g["n"] < SMALL_N
    return g


def add_priority(att: pd.DataFrame):
    med_n, med_r = float(att["n"].median()), float(att["rata2_rating"].median())

    def f(r):
        big, good = r["n"] >= med_n, r["rata2_rating"] >= med_r
        return "Pertahankan" if big and good else "Perbaiki" if big else "Uji promosi" if good else "Telusuri"

    att = att.copy()
    att["prioritas"] = att.apply(f, axis=1)
    return att, med_n, med_r


def seasonal_index(df: pd.DataFrame) -> pd.DataFrame:
    a = df[df["VisitYear"] <= 2019]
    c = a.groupby(["Destination", "VisitYear", "VisitMonth"]).size().rename("n").reset_index()
    c["p"] = c["n"] / c.groupby(["Destination", "VisitYear"])["n"].transform("sum")
    full = c.pivot_table(index=["Destination", "VisitYear"], columns="VisitMonth", values="p",
                         aggfunc="sum", fill_value=0)
    out = full.groupby(level=0).mean() * 12
    return out.reindex(index=DEST_ORDER, columns=range(1, 13)).fillna(0.0)


def yearly_table(df: pd.DataFrame) -> pd.DataFrame:
    y = df.groupby("VisitYear").agg(jumlah_ulasan=("Rating", "size"), rata2_rating=("Rating", "mean"),
                                    persen_rating_rendah=("LowRating", lambda s: 100 * s.mean()))
    cnt = df.groupby(["VisitYear", "Destination"]).size().unstack(fill_value=0)
    for d in DEST_ORDER:
        y[d] = cnt[d] if d in cnt else 0
    return y.reset_index()


def mode_table(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby(["Destination", "VisitMode"]).size().rename("n").reset_index()
    g["pct"] = 100 * g["n"] / g.groupby("Destination")["n"].transform("sum")
    return g


def country_top3(df: pd.DataFrame, users_by_dest: dict | None = None) -> pd.DataFrame:
    rows = []
    for d in DEST_ORDER:
        x = df[df["Destination"] == d]
        if x.empty:
            continue
        tot = len(x)
        tu = x["UserId"].nunique() if users_by_dest is None else users_by_dest[d]
        g = (x.groupby("Country").agg(ulasan=("Rating", "size"), pengguna=("UserId", "nunique"),
                                      rating=("Rating", "mean"))
             .sort_values("ulasan", ascending=False).head(3).reset_index())
        g["Destination"] = d
        g["pangsa_pct"] = 100 * g["ulasan"] / tot
        g["pangsa_pengguna"] = 100 * g["pengguna"] / tu
        rows.append(g)
    return pd.concat(rows, ignore_index=True) if rows else pd.DataFrame(
        columns=["Destination", "Country", "ulasan", "pengguna", "rating", "pangsa_pct", "pangsa_pengguna"])


def dest_summary(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("Destination").agg(jumlah_ulasan=("Rating", "size"), rata2_rating=("Rating", "mean"),
                                      persen_rating_rendah=("LowRating", lambda s: 100 * s.mean()),
                                      jumlah_pengguna=("UserId", "nunique")).reindex(DEST_ORDER).reset_index()
    g["porsi_ulasan_persen"] = 100 * g["jumlah_ulasan"] / len(df)
    return g


def build_full(df: pd.DataFrame, sheets: dict) -> dict:
    att, med_n, med_r = add_priority(attr_table(df))
    kl = sheets.get("Klaster_Atraksi")
    if kl is not None and "klaster" in kl:
        att = att.merge(kl[["Attraction", "klaster"]], on="Attraction", how="left")
    else:
        att["klaster"] = np.nan
    ds = dest_summary(df)
    users = dict(zip(ds["Destination"], ds["jumlah_pengguna"]))
    stars = (df["Rating"].value_counts(normalize=True).sort_index() * 100).to_dict()
    head = dict(n=len(df), users=df["UserId"].nunique(), n_attr=df["Attraction"].nunique(),
                rating=df["Rating"].mean(), low=100 * df["LowRating"].mean(), stars=stars,
                y0=int(df["VisitYear"].min()), y1=int(df["VisitYear"].max()),
                m1=int(df[df["VisitYear"] == df["VisitYear"].max()]["VisitMonth"].max()),
                raw=int(sheets["DQ_Log"].iloc[0]["jumlah"]) if "DQ_Log" in sheets else 52930,
                dup=int(sheets["DQ_Log"].iloc[1]["jumlah"]) if "DQ_Log" in sheets else 3722)
    model = sheets.get("Metrik_Model")
    return dict(mode="penuh", df=df, dest=ds, att=att, med_n=med_n, med_r=med_r,
                yearly=yearly_table(df), seasonal=seasonal_index(df), modes=mode_table(df),
                c3=country_top3(df, users), users=users, head=head, model=model,
                klaster=kl, dq=sheets.get("DQ_Log"), kamus=sheets.get("Data_Dictionary"),
                conf=CONF, tipe=None)


def build_json(j: dict) -> dict:
    r = j["ringkasan"]
    att, med_n, med_r = add_priority(pd.DataFrame(j["atraksi"]).rename(columns={}))
    att["sampel_kecil"] = att["n"] < SMALL_N
    ds = pd.DataFrame(j["destinasi"])
    ds["Destination"] = pd.Categorical(ds["Destination"], DEST_ORDER, ordered=True)
    ds = ds.sort_values("Destination").reset_index(drop=True)
    ds["Destination"] = ds["Destination"].astype(str)
    users = dict(zip(ds["Destination"], ds["jumlah_pengguna"]))
    seas = pd.DataFrame(j["indeks_musiman_2013_2019"]).set_index("VisitMonth")[DEST_ORDER].T
    seas.columns = range(1, 13)
    m = pd.DataFrame(j["mode_kunjungan_persen"]).melt(id_vars="Destination", var_name="VisitMode", value_name="pct")
    c3 = pd.DataFrame(j["tiga_negara_utama_per_destinasi"]).rename(columns={"Country": "Country"})
    c3["rating"] = c3["rating"]
    c3["pangsa_pengguna"] = c3.apply(lambda x: 100 * x["pengguna"] / users[x["Destination"]], axis=1)
    kl = pd.DataFrame(j["klaster_atraksi"])
    stars = {int(k): v for k, v in r["persen_per_bintang"].items()}
    head = dict(n=r["jumlah_ulasan"], users=r["pengguna_unik"], n_attr=r["jumlah_atraksi"], rating=r["rata2_rating"],
                low=r["persen_rating_rendah"], stars=stars, y0=2013, y1=2022, m1=10, raw=r["transaksi_awal"],
                dup=r["duplikat_dihapus"])
    ev = j.get("evaluasi_gradient_boosting", {})
    return dict(mode="ringkasan", df=None, dest=ds, att=att, med_n=med_n, med_r=med_r,
                yearly=pd.DataFrame(j["tahunan"]), seasonal=seas.reindex(DEST_ORDER), modes=m, c3=c3, users=users,
                head=head, model=pd.DataFrame(j["metrik_model"]), klaster=kl, dq=None, kamus=None,
                conf=ev.get("confusion_matrix", CONF), tipe=pd.DataFrame(j.get("tipe_atraksi_global", [])))


@st.cache_resource(show_spinner=False)
def get_tables():
    xp = find_excel()
    if xp is not None:
        df, sheets = load_excel(str(xp), xp.stat().st_mtime)
        T = build_full(df, sheets)
        T["sumber"] = xp.name
        return T
    jp = find_json()
    if jp is not None:
        T = build_json(load_json(str(jp), jp.stat().st_mtime))
        T["sumber"] = jp.name
        return T
    return None


# ───────────────────────────── ILUSTRASI SVG ORISINAL ─────────────────────────────
def _bez(p, t):
    mt = 1 - t
    return (mt**3 * p[0][0] + 3 * mt**2 * t * p[1][0] + 3 * mt * t**2 * p[2][0] + t**3 * p[3][0],
            mt**3 * p[0][1] + 3 * mt**2 * t * p[1][1] + 3 * mt * t**2 * p[2][1] + t**3 * p[3][1])


SEG1 = ((575, 236), (690, 110), (860, 100), (1012, 226))
SEG2 = ((1012, 226), (1100, 160), (1250, 170), (1325, 268))
ROUTE_D = "M575 236 C690 110 860 100 1012 226 C1100 160 1250 170 1325 268"


def plane_keyframes(n: int = 28) -> str:
    pts = []
    for i in range(n + 1):
        u = i / n * 2
        pts.append(_bez(SEG1, u) if u <= 1 else _bez(SEG2, u - 1))
    out = []
    for i, (x, y) in enumerate(pts):
        a = pts[min(i + 1, n)], pts[max(i - 1, 0)]
        ang = np.degrees(np.arctan2(a[0][1] - a[1][1], a[0][0] - a[1][0]))
        out.append(f"{i / n * 100:.2f}%{{transform:translate({x:.1f}px,{y:.1f}px) rotate({ang:.1f}deg)}}")
    return "@keyframes jw-plane{" + "".join(out) + "}"


def g_tugu(fill="#7A3E2E"):
    return (f'<g fill="{fill}"><rect x="541" y="422" width="68" height="18"/><rect x="551" y="408" width="48" height="14"/>'
            '<rect x="560" y="396" width="30" height="12"/><polygon points="566,396 584,396 580,300 570,300"/>'
            '<rect x="562" y="330" width="26" height="6"/><polygon points="568,300 582,300 579,282 571,282"/>'
            '<circle cx="575" cy="274" r="9"/><polygon points="573,266 577,266 575,244"/></g>')


def g_bromo():
    return ('<path d="M880 440 L960 335 Q990 285 1012 272 Q1034 285 1062 335 L1142 440Z" fill="#D9926B"/>'
            '<path d="M800 440 Q850 345 892 338 Q934 345 986 440Z" fill="#C77D58"/>'
            '<path d="M955 440 L1002 366 Q1015 360 1020 366 Q1030 374 1040 366 Q1048 360 1060 366 L1108 440Z" fill="#B76A4B"/>'
            '<g class="jw-smoke" fill="#fff"><circle cx="1012" cy="262" r="9" opacity=".55"/>'
            '<circle cx="1020" cy="246" r="12" opacity=".4"/><circle cx="1030" cy="226" r="15" opacity=".28"/></g>')


def g_gate(fill="#5B2F25"):
    l = ("M1250 445 L1250 412 L1262 412 L1262 388 L1274 388 L1274 366 L1286 366 L1286 344 L1298 344 "
         "L1298 322 L1306 322 L1306 300 L1315 292 L1315 445Z")
    r = ("M1400 445 L1400 412 L1388 412 L1388 388 L1376 388 L1376 366 L1364 366 L1364 344 L1352 344 "
         "L1352 322 L1344 322 L1344 300 L1335 292 L1335 445Z")
    return (f'<g fill="{fill}"><path d="{l}"/><path d="{r}"/><path d="M1310 292 L1315 278 L1320 292Z"/>'
            '<path d="M1330 292 L1335 278 L1340 292Z"/><rect x="1315" y="430" width="20" height="15" opacity=".8"/></g>')


def hero_svg() -> str:
    return f"""
<svg class="hero-svg" viewBox="0 0 1440 540" preserveAspectRatio="xMaxYMax slice" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="Panorama ilustrasi Tugu Jogja, perbukitan Bromo, dan gapura Bali di tepi laut saat senja">
<defs>
<linearGradient id="hSky" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFF6E3"/><stop offset=".55" stop-color="#FBD9A8"/><stop offset="1" stop-color="#F59E5B"/></linearGradient>
<linearGradient id="hSea" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#58C4B6"/><stop offset=".5" stop-color="#2A9D8F"/><stop offset="1" stop-color="#1B7A70"/></linearGradient>
<radialGradient id="hSun"><stop offset="0" stop-color="#FFE9B8"/><stop offset=".45" stop-color="#FFD58A"/><stop offset="1" stop-color="#FFD58A" stop-opacity="0"/></radialGradient>
<linearGradient id="hMist" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fff" stop-opacity="0"/><stop offset=".6" stop-color="#fff" stop-opacity=".62"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></linearGradient>
</defs>
<rect width="1440" height="540" fill="url(#hSky)"/>
<circle cx="1210" cy="392" r="130" fill="url(#hSun)"/><circle cx="1210" cy="392" r="54" fill="#FFD58A"/>
<g class="jw-cloud c1" fill="#fff" opacity=".78"><ellipse cx="240" cy="96" rx="70" ry="16"/><ellipse cx="290" cy="84" rx="44" ry="15"/></g>
<g class="jw-cloud c2" fill="#fff" opacity=".7"><ellipse cx="760" cy="70" rx="62" ry="13"/><ellipse cx="800" cy="60" rx="38" ry="12"/></g>
<g class="jw-cloud c3" fill="#fff" opacity=".7"><ellipse cx="1150" cy="130" rx="58" ry="12"/><ellipse cx="1186" cy="120" rx="34" ry="11"/></g>
<path d="M0 400 Q120 350 260 385 T520 380 T780 395 L780 445 L0 445Z" fill="#F3B98C"/>
<path d="M0 430 Q180 392 360 424 T700 420 T900 440 V470 H0Z" fill="#D9926B"/>
<g class="lm lm-malang">{g_bromo()}</g>
<rect class="jw-mist" x="740" y="372" width="460" height="76" fill="url(#hMist)"/>
<g class="lm lm-jogja">{g_tugu()}</g>
<path d="M0 470 Q200 432 420 454 T800 448 T1100 456 L1100 540 L0 540Z" fill="#7A3E2E"/>
<path d="M0 500 Q260 470 520 492 T1100 496 V540 H0Z" fill="#5B2F25"/>
<path d="M1040 480 Q1080 432 1130 414 L1440 410 L1440 540 L1040 540Z" fill="url(#hSea)"/>
<g stroke="#fff" stroke-linecap="round" opacity=".4"><path d="M1190 420h40M1198 432h24M1202 446h16M1206 460h8" stroke-width="4"/></g>
<path d="M1210 445 H1440 V458 H1210Z" fill="#E8C89A"/>
<g class="lm lm-bali">{g_gate()}</g>
<g class="jw-wave" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round" opacity=".55">
<path class="w1" d="M1080 486 q14 -9 28 0 t28 0 t28 0 t28 0 t28 0"/><path class="w2" d="M1180 508 q14 -9 28 0 t28 0 t28 0 t28 0 t28 0"/>
<path class="w1" d="M1260 528 q14 -9 28 0 t28 0 t28 0 t28 0"/></g>
<path d="{ROUTE_D}" fill="none" stroke="#102D46" stroke-width="2.6" stroke-dasharray="3 9" stroke-linecap="round" opacity=".8"/>
<g font-family="Plus Jakarta Sans,system-ui,sans-serif" font-size="16" font-weight="700" fill="#102D46">
<g><circle cx="575" cy="236" r="7" fill="#E76F51" stroke="#fff" stroke-width="3"/><rect x="520" y="196" width="76" height="26" rx="13" fill="#fff"/><text x="558" y="214" text-anchor="middle">Jogja</text></g>
<g><circle cx="1012" cy="226" r="7" fill="#E9C46A" stroke="#fff" stroke-width="3"/><rect x="972" y="186" width="80" height="26" rx="13" fill="#fff"/><text x="1012" y="204" text-anchor="middle">Malang</text></g>
<g><circle cx="1325" cy="268" r="7" fill="#2A9D8F" stroke="#fff" stroke-width="3"/><rect x="1290" y="228" width="70" height="26" rx="13" fill="#fff"/><text x="1325" y="246" text-anchor="middle">Bali</text></g></g>
<g class="jw-plane"><polygon points="-15,-4 17,0 -15,6 -8,0" fill="#fff" stroke="#102D46" stroke-width="1.6" stroke-linejoin="round"/><path d="M-8 0 L17 0" stroke="#102D46" stroke-width="1.2"/></g>
</svg>"""


def scene_svg(dest: str) -> str:
    uid = "s" + dest[:2]
    if dest == "Bali":
        return f"""<svg viewBox="0 0 380 170" preserveAspectRatio="xMidYMid slice" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
<defs><linearGradient id="{uid}a" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#D6F3EE"/><stop offset="1" stop-color="#FFE9C2"/></linearGradient><linearGradient id="{uid}b" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#58C4B6"/><stop offset="1" stop-color="#1B7A70"/></linearGradient></defs>
<rect width="380" height="170" fill="url(#{uid}a)"/><circle cx="262" cy="104" r="30" fill="#FFD58A"/>
<rect y="108" width="380" height="62" fill="url(#{uid}b)"/><path d="M0 146 q10 -7 20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0 t20 0" stroke="#fff" stroke-width="2.5" fill="none" opacity=".5"/>
<path d="M150 140 H380 V152 H150Z" fill="#E8C89A"/><g transform="translate(-412 -82) scale(.5)">{g_gate()}</g></svg>"""
    if dest == "Malang":
        return f"""<svg viewBox="0 0 380 170" preserveAspectRatio="xMidYMid slice" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
<defs><linearGradient id="{uid}a" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFF6D6"/><stop offset="1" stop-color="#FFD58A"/></linearGradient><linearGradient id="{uid}m" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fff" stop-opacity="0"/><stop offset=".6" stop-color="#fff" stop-opacity=".7"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></linearGradient></defs>
<rect width="380" height="170" fill="url(#{uid}a)"/><circle cx="318" cy="52" r="22" fill="#FFE9B8"/>
<g transform="translate(-490 -168) scale(.7)">{g_bromo()}</g><rect x="10" y="108" width="360" height="40" fill="url(#{uid}m)"/>
<path d="M0 142 Q90 126 190 140 T380 138 V170 H0Z" fill="#8A5A2B"/></svg>"""
    return f"""<svg viewBox="0 0 380 170" preserveAspectRatio="xMidYMid slice" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
<defs><linearGradient id="{uid}a" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFE3D6"/><stop offset="1" stop-color="#FBC9A8"/></linearGradient></defs>
<rect width="380" height="170" fill="url(#{uid}a)"/><circle cx="90" cy="96" r="26" fill="#FFD9B0"/>
<path d="M0 132 Q100 112 200 130 T380 126 V170 H0Z" fill="#D9926B"/>
<g fill="#7A3E2E"><path d="M255 150 V118 L283 100 L311 118 V150Z"/><path d="M243 120 L283 92 L323 120Z"/><rect x="236" y="150" width="94" height="6"/></g>
<g transform="translate(-183 -136) scale(.65)">{g_tugu()}</g><path d="M0 150 Q190 136 380 150 V170 H0Z" fill="#5B2F25"/></svg>"""


ICON = {
    "ulasan": '<path d="M4 5h16v11H9l-5 4z"/>',
    "pengguna": '<circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.5 2.7-6 6-6s6 2.5 6 6"/><path d="M16 5.2a3 3 0 010 5.6M18 14.4c2 .6 3.5 2.6 3.5 5.6"/>',
    "tempat": '<path d="M12 21s7-6.2 7-11.5A7 7 0 005 9.5C5 14.8 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.5"/>',
    "rating": '<path d="M12 3.5l2.6 5.4 5.9.8-4.3 4.1 1 5.8L12 16.9 6.8 19.6l1-5.8L3.5 9.7l5.9-.8z"/>',
    "bar": '<path d="M5 20V10M12 20V4M19 20v-7"/>',
    "kalender": '<rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M9 3v4M15 3v4"/>',
}


def icon(name: str, size: int = 22) -> str:
    return (f'<svg class="ico" width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" '
            f'stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{ICON[name]}</svg>')


LOGO = ('<svg width="38" height="38" viewBox="0 0 36 36" aria-hidden="true"><rect width="36" height="36" rx="11" fill="#fff"/>'
        '<path d="M8 24 C13 10 21 30 28 12" stroke="#102D46" stroke-width="2" stroke-dasharray="2 3" fill="none" stroke-linecap="round"/>'
        '<circle cx="8" cy="24" r="3.4" fill="#E76F51"/><circle cx="18" cy="17" r="3.4" fill="#E9C46A"/><circle cx="28" cy="12" r="3.4" fill="#2A9D8F"/></svg>')


# ───────────────────────────── CSS ─────────────────────────────
CSS = """
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
:root{--navy:#102D46;--bg:#EDF6FB;--ora:#C2410C;--ora-d:#9A3412;--bali:#2A9D8F;--mlg:#E9C46A;--jog:#E76F51;--line:#D5E5F0}
.stApp,.stApp p,.stApp label,.stApp li,.stApp h1,.stApp h2,.stApp h3,.stApp h4,.stApp button,.stApp input,.stApp td,.stApp th,.stApp textarea{font-family:'Plus Jakarta Sans',system-ui,-apple-system,'Segoe UI',Roboto,sans-serif}
[data-testid="stHeader"],[data-testid="stToolbar"],[data-testid="stDecoration"],#MainMenu,footer,[data-testid="stStatusWidget"]{display:none!important}
.stApp,[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:var(--bg);color:var(--navy);overflow-x:hidden}
[data-testid="stMainBlockContainer"]{max-width:1240px;padding:0 24px 24px!important}
.stApp h1,.stApp h2,.stApp h3,.stApp h4{color:var(--navy);letter-spacing:-.01em}
.stApp a{color:var(--ora)}
.sr{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap}
/* navigasi */
.st-key-nav{background:var(--navy);width:100vw!important;max-width:none!important;flex:none!important;margin-left:calc(50% - 50vw)!important;padding:12px max(24px,calc((100vw - 1240px)/2 + 24px)) 14px!important;gap:0!important;box-sizing:border-box;overflow:visible}
.st-key-nav [data-testid="stHorizontalBlock"]{align-items:center;gap:.35rem;flex-wrap:wrap}
.st-key-nav [data-testid="stColumn"]{min-width:0;flex:0 0 auto!important;width:auto!important}
.st-key-nav [data-testid="stColumn"]:first-child{flex:1 1 auto!important;margin-right:auto}
.st-key-nav [data-testid="stMarkdownContainer"],.st-key-nav [data-testid="stElementContainer"]{overflow:visible}
.stApp .st-key-nav button{background:transparent;color:#fff;border:0;border-radius:999px;padding:.4rem 1rem;min-height:0;font-weight:600;box-shadow:none;white-space:nowrap;width:auto}
.stApp .st-key-nav button p{color:inherit;font-size:.92rem;white-space:nowrap;overflow:visible;text-overflow:clip}
.stApp .st-key-nav button:hover{background:rgba(255,255,255,.15);color:#fff}
.stApp .st-key-nav button[data-testid="stBaseButton-primary"],.stApp .st-key-nav button[data-testid="stBaseButton-primary"]:hover{background:#fff;color:var(--navy);border:0}
.logo{display:flex;align-items:center;gap:10px;color:#fff;font-weight:800;font-size:1.28rem;letter-spacing:-.02em}
.logo{line-height:1.2}.logo small{display:block;font-weight:500;font-size:.7rem;opacity:.8;letter-spacing:0;margin-top:2px;line-height:1.3;white-space:nowrap}
/* tombol umum */
.stApp button:focus-visible,.stApp [role="tab"]:focus-visible{outline:3px solid #F59E0B!important;outline-offset:2px}
.stApp button[data-testid="stBaseButton-primary"]{background:var(--ora);border:1px solid var(--ora);color:#fff;font-weight:700;border-radius:12px}
.stApp button[data-testid="stBaseButton-primary"]:hover{background:var(--ora-d);border-color:var(--ora-d);color:#fff}
.stApp button[data-testid="stBaseButton-secondary"]{background:#fff;border:1.5px solid var(--navy);color:var(--navy);font-weight:700;border-radius:12px}
.stApp button[data-testid="stBaseButton-secondary"]:hover{background:#EAF3F9;color:var(--navy);border-color:var(--navy)}
.stApp button p{font-weight:inherit}
/* hero */
.st-key-hero{position:relative;overflow:hidden;border-radius:0 0 30px 30px;padding:42px 36px 112px;gap:0!important;background:#FBE3BC;min-height:470px}
.st-key-hero>div{position:relative;z-index:2}
.st-key-hero>div:has(.hero-art){position:static;z-index:0}
.hero-art{position:absolute;inset:0;z-index:0;pointer-events:none}
.hero-svg{width:100%;height:100%;display:block}
.hero-text{max-width:46%}
.hero-text h1{font-size:clamp(2rem,3.9vw,3.5rem);line-height:1.08;font-weight:800;margin:0 0 .7rem;padding:0}
.hero-text .acc{position:relative;display:inline-block;white-space:nowrap}
.hero-text .acc svg{position:absolute;left:0;bottom:-11px;width:100%;height:12px}
.hero-text p{font-size:1.05rem;line-height:1.55;max-width:34rem;margin:0 0 .6rem}
.chip{display:inline-flex;align-items:center;gap:.4rem;background:rgba(255,255,255,.82);border-radius:999px;padding:.28rem .8rem;font-size:.82rem;font-weight:700;margin:0 0 1rem}
.st-key-hero [data-testid="stHorizontalBlock"]{max-width:46%}
.jw-cloud{animation:jw-drift 38s ease-in-out infinite alternate}.jw-cloud.c2{animation-duration:46s}.jw-cloud.c3{animation-duration:52s}
@keyframes jw-drift{to{transform:translateX(46px)}}
.jw-wave .w1{animation:jw-wv 5s ease-in-out infinite alternate}.jw-wave .w2{animation:jw-wv 6.5s ease-in-out infinite alternate-reverse}
@keyframes jw-wv{to{transform:translateX(-18px)}}
.jw-mist{animation:jw-drift 30s ease-in-out infinite alternate}
.jw-smoke{animation:jw-puff 6s ease-in-out infinite alternate}
@keyframes jw-puff{to{transform:translate(8px,-10px)}}
.jw-plane{opacity:0}
@media (prefers-reduced-motion:no-preference){
.jw-plane{animation:jw-plane 6.5s cubic-bezier(.45,.05,.4,.95) .5s 1 both,jw-fade 6.5s linear .5s 1 both}
@keyframes jw-fade{0%{opacity:0}4%{opacity:1}93%{opacity:1}100%{opacity:0}}
.cnt{animation:jw-cnt 1.8s cubic-bezier(.2,.7,.2,1) 1 both}}
@keyframes jw-cnt{from{--h:0;--l:0}}
@media (prefers-reduced-motion:reduce){.jw-cloud,.jw-wave path,.jw-mist,.jw-smoke,.jw-plane,.cnt{animation:none!important}}
.lm{transition:filter .35s,transform .35s;transform-box:fill-box;transform-origin:50% 100%}
/* kartu statistik dengan angka naik sekali */
@property --h{syntax:'<integer>';inherits:false;initial-value:0}
@property --l{syntax:'<integer>';inherits:false;initial-value:0}
@counter-style jw-pad3{system:numeric;symbols:"0" "1" "2" "3" "4" "5" "6" "7" "8" "9";pad:3 "0"}
.cnt{--h:var(--hT);--l:var(--lT);counter-reset:h var(--h) l var(--l)}
.cnt.k::before{content:counter(h) "." counter(l,jw-pad3)}
.cnt.s::before{content:counter(h)}
.cnt.d::before{content:counter(h) "," counter(l,decimal-leading-zero)}
.statrow{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-top:-62px;position:relative;z-index:4}
.stat{background:#fff;border-radius:18px;padding:18px 20px;box-shadow:0 10px 28px rgba(16,45,70,.12);display:flex;gap:14px;align-items:center}
.stat .ic{width:46px;height:46px;border-radius:14px;background:#E6F2F9;display:grid;place-items:center;color:var(--navy);flex:none}
.stat b{display:block;font-size:1.85rem;line-height:1.1;font-weight:800;letter-spacing:-.02em}
.stat span.l{font-size:.84rem;font-weight:600;opacity:.8}
/* kartu yang bisa diklik */
[class*="st-key-dc_"],[class*="st-key-tm_"]{position:relative;border-radius:20px;transition:transform .22s ease,box-shadow .22s}
[class*="st-key-dc_"]:hover,[class*="st-key-tm_"]:hover{transform:translateY(-5px)}
[class*="st-key-dc_"] [data-testid="stElementContainer"]:has(button),[class*="st-key-tm_"] [data-testid="stElementContainer"]:has(button){position:absolute;inset:0;z-index:6;margin:0;width:100%!important}
[class*="st-key-dc_"] button,[class*="st-key-tm_"] button{position:absolute;inset:0;width:100%;height:100%;opacity:0;cursor:pointer;border-radius:20px}
[class*="st-key-dc_"]:has(button:focus-visible),[class*="st-key-tm_"]:has(button:focus-visible){outline:3px solid #F59E0B;outline-offset:3px}
.dcard{background:#fff;border-radius:20px;overflow:hidden;box-shadow:0 8px 26px rgba(16,45,70,.09);height:100%}
.dcard .art{height:150px;overflow:hidden;border-bottom:5px solid var(--c)}
.dcard .art svg{width:100%;height:100%;display:block}
.dcard .bd{padding:16px 18px 18px}
.dname{font-size:1.3rem;font-weight:800;display:flex;align-items:center;gap:8px}
.dot{width:12px;height:12px;border-radius:50%;display:inline-block;background:var(--c);border:1.5px solid var(--navy)}
.dm{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin:12px 0 10px}
.dm b{display:block;font-size:1.08rem;font-weight:800}.dm span{font-size:.74rem;font-weight:600;opacity:.75}
.go{font-weight:700;font-size:.88rem;color:var(--ora)}
.tcard{background:#fff;border-radius:18px;padding:18px 20px;box-shadow:0 6px 20px rgba(16,45,70,.07);display:flex;gap:14px;height:100%;border-left:6px solid var(--c,#2F6B99)}
.tcard .ic{color:var(--navy);flex:none}.tcard p{margin:0 0 6px;font-weight:700;line-height:1.4}
/* panel, filter, kartu */
[class*="st-key-panel"]{background:#fff;border-radius:18px;box-shadow:0 6px 22px rgba(16,45,70,.07);padding:18px 20px 12px}
.st-key-fbar{background:#fff;border-radius:0 0 18px 18px;padding:14px 18px 8px;box-shadow:0 8px 22px rgba(16,45,70,.08);margin-top:-8px}
.st-key-fbar label p,[class*="st-key-panel"] label p{font-weight:700;font-size:.8rem}
.qh{font-size:1.15rem;font-weight:800;margin:.2rem 0 .1rem}
.find{background:#F2F8FC;border-left:4px solid var(--navy);border-radius:8px;padding:8px 12px;font-size:.9rem;line-height:1.45;margin:2px 0 6px}
.kpi{background:#fff;border-radius:16px;padding:14px 16px;box-shadow:0 6px 20px rgba(16,45,70,.07);border-top:5px solid var(--c,#102D46)}
.kpi span{font-size:.8rem;font-weight:700;opacity:.8}.kpi b{display:block;font-size:1.65rem;font-weight:800;line-height:1.2}.kpi i{font-style:normal;font-size:.78rem;opacity:.75}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin:12px 0}.kpis.k3{grid-template-columns:repeat(3,1fr)}
.badge{display:inline-block;border-radius:999px;padding:.12rem .6rem;font-size:.74rem;font-weight:700;background:#FDE7D6;color:#7C2D12;margin-left:6px;vertical-align:middle}
.badge.q{color:#fff}
.cmp{background:#fff;border-radius:18px;padding:18px 20px;box-shadow:0 6px 22px rgba(16,45,70,.07);border-top:7px solid var(--c)}
.cmp h4{margin:0 0 2px;font-size:1.15rem}.cmp .sub{font-size:.85rem;opacity:.8;margin-bottom:10px}
.cmp .g{display:grid;grid-template-columns:repeat(2,1fr);gap:10px}.cmp .g b{display:block;font-size:1.4rem}.cmp .g span{font-size:.78rem;font-weight:600;opacity:.8}
.note{background:#FFF6E5;border:1px solid #F3D9A4;border-radius:12px;padding:10px 14px;font-size:.88rem;line-height:1.5}
.ban{background:#E6F2F9;border:1px solid #BFD9EA;border-radius:12px;padding:10px 14px;font-size:.88rem}
.pg-title{font-size:1.7rem;font-weight:800;margin:.4rem 0 0}.pg-sub{opacity:.82;margin:0 0 .4rem}
.sticker{display:inline-flex;gap:6px;align-items:center;font-size:.78rem;font-weight:700;background:#fff;border:1px solid var(--line);border-radius:999px;padding:.2rem .7rem}
.foot{text-align:center;font-size:.8rem;opacity:.8;padding:18px 0 6px}
[data-testid="stDataFrame"]{border-radius:12px;overflow:hidden}
/* ponsel */
@media (max-width:820px){
 [data-testid="stMainBlockContainer"]{padding:0 14px 20px!important}
 .st-key-nav{padding:10px 14px}
 .st-key-nav [data-testid="stColumn"]{flex:1 1 calc(33% - .4rem)!important}
 .st-key-nav [data-testid="stColumn"]:first-child{flex:1 1 100%!important}
 .stApp .st-key-nav button{padding:.35rem .4rem;width:100%}.stApp .st-key-nav button p{font-size:.8rem}
 .st-key-hero{padding:26px 18px 0;min-height:0;border-radius:0 0 24px 24px}
 .hero-text,.st-key-hero [data-testid="stHorizontalBlock"]{max-width:100%}
 .st-key-hero>div:has(.hero-art){position:relative;height:250px;margin:16px -18px 0}
 .hero-art{position:relative;height:100%}
 .statrow{grid-template-columns:repeat(2,1fr);margin-top:-26px;gap:12px}
 .stat{padding:14px;gap:10px}.stat b{font-size:1.35rem}.stat .ic{width:38px;height:38px}
 .kpis,.kpis.k3{grid-template-columns:repeat(2,1fr)}.cmp .g[style]{grid-template-columns:repeat(2,1fr)!important}
 .hero-text .acc{white-space:normal}
}
"""


def lm_css(sel: bool) -> str:
    glow = "filter:drop-shadow(0 0 7px #fff) drop-shadow(0 0 16px #FFD58A) brightness(1.12);transform:translateY(-6px)"
    out = []
    for k, c in (("Bali", "bali"), ("Malang", "malang"), ("Yogyakarta", "jogja")):
        key = {"Bali": "dc_Bali", "Malang": "dc_Malang", "Yogyakarta": "dc_Yogyakarta"}[k]
        out.append(f".stApp:has(.st-key-{key}:hover) .lm-{c},.stApp:has(.st-key-{key} button:focus-visible) .lm-{c}{{{glow}}}")
    return "".join(out)


def inject_css(reduce: bool):
    css = CSS + plane_keyframes() + lm_css(True)
    if reduce:
        css += (".jw-cloud,.jw-wave path,.jw-mist,.jw-smoke,.jw-plane,.cnt,.lm{animation:none!important;transition:none!important}"
                "[class*='st-key-dc_'],[class*='st-key-tm_']{transition:none!important}")
    st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)


# ───────────────────────────── STATE & NAVIGASI ─────────────────────────────
KEEP = ["page", "f_dest", "f_years", "f_modes", "f_attr", "f_months", "f_countries", "xp_tab", "cmp_a", "cmp_b",
        "cmp_scope", "cmp_min100", "pr_a", "pr_b", "pr_metric", "d_metric", "wk_years", "wk_month", "mx_hi",
        "mx_pick", "cl_pick", "md_metric", "reduce_motion", "_mx_sig", "_y"]


def init_state(T):
    ss = st.session_state
    y0, y1 = T["head"]["y0"], T["head"]["y1"]
    names = list(T["att"]["Attraction"])
    a = "Kuta Beach" if "Kuta Beach" in names else names[0]
    b = "Yogyakarta Palace" if "Yogyakarta Palace" in names else names[-1]
    d = {"page": "Beranda", "f_dest": [], "f_years": (y0, y1), "f_modes": [], "f_attr": [], "f_months": [],
         "f_countries": [], "xp_tab": TABS[0], "cmp_a": a, "cmp_b": b, "cmp_scope": "Seluruh data",
         "cmp_min100": True, "pr_a": a, "pr_b": b, "pr_metric": "Jumlah rating rendah",
         "d_metric": "Jumlah ulasan", "wk_years": (y0, y1), "wk_month": 8, "mx_hi": "Semua", "mx_pick": a,
         "cl_pick": 2, "md_metric": "ROC-AUC validasi silang", "reduce_motion": False, "_mx_sig": None, "_y": (y0, y1)}
    for k, v in d.items():
        ss.setdefault(k, v)
    for k in KEEP:           # menjaga pilihan saat widget tidak tampil di halaman lain
        if k in ss:
            ss[k] = ss[k]


def cb_go(page, tab=None, **kw):
    ss = st.session_state
    ss.page = page
    if tab:
        ss.xp_tab = tab
    for k, v in kw.items():
        ss[k] = v


def cb_reset():
    ss = st.session_state
    ss.f_dest, ss.f_modes, ss.f_attr, ss.f_months, ss.f_countries = [], [], [], [], []
    ss.f_years = ss["_y"]


def cb_pick_dest(d):
    cb_reset()
    st.session_state.f_dest = [d]
    st.session_state.page = "Dashboard"


def cb_finding(i):
    ss = st.session_state
    if i == 1:
        cb_reset()
        ss.page = "Dashboard"
    elif i == 2:
        ss.cmp_scope, ss.cmp_min100, ss.page, ss.xp_tab = "Seluruh data", False, "Eksplorasi", TABS[0]
    else:
        ss.wk_month, ss.wk_years, ss.page, ss.xp_tab = 8, ss["_y"], "Eksplorasi", TABS[2]


def cb_compare_from_reco():
    ss = st.session_state
    ss.cmp_a, ss.cmp_b, ss.cmp_scope = ss.pr_a, ss.pr_b, "Seluruh data"
    ss.page, ss.xp_tab = "Eksplorasi", TABS[0]


def render_nav():
    ss = st.session_state
    with st.container(key="nav"):
        cols = st.columns([3, 1, 1, 1, 1, 1, 1], vertical_alignment="center")
        cols[0].markdown(f'<div class="logo">{LOGO}<div>JejakWisata<small>Jelajah ulasan TripAdvisor</small></div></div>',
                         unsafe_allow_html=True)
        for c, p in zip(cols[1:], PAGES):
            c.button(p, key=f"nav_{p}", type="primary" if ss.page == p else "secondary",
                     on_click=cb_go, args=(p,))


def render_footer(T):
    st.markdown('<div class="foot">JejakWisata · Final Project Analisis Data Statistik 2026 · Data ulasan TripAdvisor (Bali, Malang, Jogja). '
                'Istilah “atraksi” di notebook berarti tempat wisata.</div>', unsafe_allow_html=True)
    c = st.columns([3, 1.3, 3])
    c[1].toggle("Kurangi animasi", key="reduce_motion")


# ───────────────────────────── KOMPONEN UMUM ─────────────────────────────
def style(fig, h=340, legend=True):
    fig.update_layout(
        height=h, margin=dict(l=6, r=6, t=26, b=6), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Plus Jakarta Sans, system-ui, sans-serif", color=NAVY, size=13), separators=",.",
        hoverlabel=dict(bgcolor="#fff", font_color=NAVY, bordercolor="#BFD3E2"), showlegend=legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0))
    fig.update_xaxes(gridcolor="#E3EEF5", zeroline=False, linecolor="#C6D7E4")
    fig.update_yaxes(gridcolor="#E3EEF5", zeroline=False, linecolor="#C6D7E4")
    return fig


def show(fig, key):
    st.plotly_chart(fig, width="stretch", key=key, config={"displayModeBar": False, "responsive": True})


def title(q, sub=None):
    st.markdown(f'<div class="qh">{q}</div>' + (f'<div style="opacity:.75;font-size:.85rem">{sub}</div>' if sub else ""),
                unsafe_allow_html=True)


def find(txt):
    st.markdown(f'<div class="find">{txt}</div>', unsafe_allow_html=True)


def cnt(value, kind):
    v = int(round(value))
    if kind == "k":
        h, l, txt = v // 1000, v % 1000, fi(v)
    elif kind == "d":
        h, l, txt = v // 100, v % 100, fd(v / 100)
    else:
        h, l, txt = v, 0, fi(v)
    return f'<span class="cnt {kind}" style="--hT:{h};--lT:{l}" aria-hidden="true"></span><span class="sr">{txt}</span>'


def page_head(t, sub):
    st.markdown(f'<div class="pg-title">{t}</div><div class="pg-sub">{sub}</div>', unsafe_allow_html=True)


def need_full(T, fitur):
    if T["mode"] != "penuh":
        st.markdown(f'<div class="ban"><b>Mode ringkasan.</b> {fitur} memerlukan berkas Excel hasil bagian 10 notebook '
                    '(sheet <i>Clean_Data</i>). Letakkan berkas itu di folder yang sama dengan app.py untuk mengaktifkannya.</div>',
                    unsafe_allow_html=True)


# ───────────────────────────── FILTER ─────────────────────────────
def apply_filters(df):
    ss = st.session_state
    m = pd.Series(True, index=df.index)
    if ss.f_dest:
        m &= df["Destination"].isin(ss.f_dest)
    y0, y1 = ss.f_years
    m &= df["VisitYear"].between(y0, y1)
    if ss.f_modes:
        m &= df["VisitMode"].isin(ss.f_modes)
    if ss.f_attr:
        m &= df["Attraction"].isin(ss.f_attr)
    if ss.f_months:
        m &= df["VisitMonth"].isin(ss.f_months)
    if ss.f_countries:
        m &= df["Country"].isin(ss.f_countries)
    return df[m]


def filter_active() -> bool:
    ss = st.session_state
    return bool(ss.f_dest or ss.f_modes or ss.f_attr or ss.f_months or ss.f_countries or tuple(ss.f_years) != tuple(ss["_y"]))


def filter_bar(T):
    ss = st.session_state
    y0, y1 = ss["_y"]
    att = T["att"]
    opts = sorted(att[att["Destination"].isin(ss.f_dest or DEST_ORDER)]["Attraction"])
    ss.f_attr = [a for a in ss.f_attr if a in opts]
    full = T["mode"] == "penuh"
    with st.container(key="fbar"):
        c = st.columns([1.3, 1.5, 1.25, 1.9], gap="medium")
        c[0].multiselect("Destinasi", DEST_ORDER, key="f_dest", format_func=dn, placeholder="Semua destinasi")
        c[1].slider("Tahun kunjungan", y0, y1, key="f_years")
        if full:
            c[2].multiselect("Mode kunjungan", MODE_ORDER, key="f_modes", format_func=MODE_ID.get, placeholder="Semua mode")
            c[3].multiselect("Tempat wisata", opts, key="f_attr", placeholder="Semua tempat wisata")
            r = st.columns([3.2, 1.2], gap="medium", vertical_alignment="center")
            with r[0].expander("Filter lanjutan: bulan dan negara asal"):
                a, b = st.columns(2)
                a.multiselect("Bulan kunjungan", list(range(1, 13)), key="f_months", format_func=lambda m: MONTHS[m - 1],
                              placeholder="Semua bulan")
                b.multiselect("Negara asal", sorted(T["df"]["Country"].unique()), key="f_countries",
                              placeholder="Semua negara")
            n = len(apply_filters(T["df"]))
            r[1].markdown(f'<span class="sticker">{fi(n)} ulasan cocok</span>', unsafe_allow_html=True)
            r[1].button("Reset", key="reset_f", on_click=cb_reset, width="stretch")
        else:
            c[2].markdown('<div class="ban"><b>Mode ringkasan.</b> Filter mode, tempat, bulan, dan negara memerlukan berkas Excel.</div>',
                          unsafe_allow_html=True)
            c[3].button("Reset", key="reset_f", on_click=cb_reset)


def empty_state(T):
    st.markdown('<div class="note"><b>Belum ada ulasan yang cocok.</b><br>Kombinasi filter ini tidak menghasilkan data. '
                'Longgarkan salah satu filter atau kembalikan semuanya.</div>', unsafe_allow_html=True)
    st.button("Atur ulang filter", key="empty_reset", type="primary", on_click=cb_reset)
    render_footer(T)
    st.stop()


# ───────────────────────────── BERANDA ─────────────────────────────
def findings(T):
    d = T["dest"].set_index("Destination")
    top = d["porsi_ulasan_persen"].idxmax()
    t1 = f"{dn(top)} menyumbang {fp(d.loc[top, 'porsi_ulasan_persen'])} ulasan"
    best = d["rata2_rating"].idxmax()
    small = d["jumlah_ulasan"].idxmin()
    t2 = f"Rating {dn(best)} paling tinggi ({fd(d.loc[best, 'rata2_rating'])})"
    t2 += (", tetapi sampelnya paling kecil" if best == small else "") + f" ({fi(d.loc[best, 'jumlah_ulasan'])} ulasan)"
    seas = T["seasonal"]
    allm = [m for m in range(1, 13) if (seas[m] > 1).all()]
    if 8 in allm:
        t3 = "Sebelum pandemi, Agustus berada di atas rata-rata di ketiga destinasi"
    elif allm:
        t3 = f"Sebelum pandemi, {MONTHS[allm[0] - 1]} berada di atas rata-rata di ketiga destinasi"
    else:
        t3 = "Sebelum pandemi, puncak musiman tiap destinasi jatuh pada bulan yang berbeda"
    return [(t1, "bar"), (t2, "rating"), (t3, "kalender")]


def page_home(T):
    H, ds = T["head"], T["dest"].set_index("Destination")
    month = MONTHS[H["m1"] - 1]
    sq = ('<svg viewBox="0 0 200 12" preserveAspectRatio="none" aria-hidden="true"><path d="M2 8 Q27 0 52 7 T102 7 T152 7 T198 6" '
          'fill="none" stroke="#C2410C" stroke-width="3.5" stroke-linecap="round"/></svg>')
    with st.container(key="hero"):
        st.markdown(
            f'<div class="hero-text"><span class="chip">{icon("kalender", 16)} Periode {H["y0"]}–{month} {H["y1"]}</span>'
            f'<h1>Tempat wisata mana yang <span class="acc">paling disukai?{sq}</span></h1>'
            f'<p>Jelajahi {fi(H["n"])} ulasan TripAdvisor dari Bali, Malang, dan Jogja. Bandingkan rating, kenali pola kunjungan, '
            f'dan temukan tempat yang perlu mendapat perhatian.</p></div>', unsafe_allow_html=True)
        b = st.columns([1, 1.15, .6], gap="small")
        b[0].button("Jelajahi Dashboard", key="cta_dash", type="primary", width="stretch", on_click=cb_go, args=("Dashboard",))
        b[1].button("Bandingkan Dua Tempat", key="cta_cmp", width="stretch", on_click=cb_finding, args=(2,))
        st.markdown(f'<div class="hero-art">{hero_svg()}</div>', unsafe_allow_html=True)
    stats = [("ulasan", cnt(H["n"], "k"), "Ulasan"), ("pengguna", cnt(H["users"], "k"), "Pengguna unik"),
             ("tempat", cnt(H["n_attr"], "s"), "Tempat wisata"),
             ("rating", cnt(H["rating"] * 100, "d") + "<small style='font-size:.9rem;font-weight:700'>/5</small>", "Rating rata-rata")]
    st.markdown('<div class="statrow">' + "".join(
        f'<div class="stat"><div class="ic">{icon(i)}</div><div><b>{v}</b><span class="l">{l}</span></div></div>'
        for i, v, l in stats) + '</div>', unsafe_allow_html=True)
    st.markdown('<div class="qh" style="margin-top:14px">Pilih destinasi untuk dijelajahi</div>', unsafe_allow_html=True)
    cols = st.columns(3, gap="medium")
    for col, d in zip(cols, DEST_ORDER):
        r = ds.loc[d]
        with col:
            with st.container(key=f"dc_{d}"):
                st.markdown(
                    f'<div class="dcard" style="--c:{DEST_COLOR[d]}"><div class="art">{scene_svg(d)}</div><div class="bd">'
                    f'<div class="dname"><i class="dot"></i>{dn(d)}</div>'
                    f'<div class="dm"><div><b>{fi(r["jumlah_ulasan"])}</b><span>Ulasan</span></div>'
                    f'<div><b>{fd(r["rata2_rating"])}</b><span>Rating</span></div>'
                    f'<div><b>{fp(r["persen_rating_rendah"])}</b><span>Rating 1–3</span></div></div>'
                    f'<span class="go">Buka dashboard {dn(d)}</span></div></div>', unsafe_allow_html=True)
                st.button(f"Buka dashboard {dn(d)}", key=f"dcb_{d}", on_click=cb_pick_dest, args=(d,))
    st.markdown('<div class="qh" style="margin-top:18px">Tiga temuan singkat</div>', unsafe_allow_html=True)
    cols = st.columns(3, gap="medium")
    cc = ["#2A9D8F", "#E9C46A", "#E76F51"]
    for i, (col, (txt, ic)) in enumerate(zip(cols, findings(T)), start=1):
        with col:
            with st.container(key=f"tm_{i}"):
                st.markdown(f'<div class="tcard" style="--c:{cc[i - 1]}"><div class="ic">{icon(ic, 26)}</div><div><p>{txt}</p>'
                            f'<span class="go">Lihat grafiknya</span></div></div>', unsafe_allow_html=True)
                st.button(f"Buka grafik: {txt}", key=f"tmb_{i}", on_click=cb_finding, args=(i,))
    st.markdown('<div class="note" style="margin-top:16px"><b>Cara membaca.</b> Satu baris data adalah satu ulasan dari pengguna yang menulis ulasan, '
                'bukan jumlah wisatawan. Rating 1–3 dihitung sebagai ulasan kurang memuaskan.</div>', unsafe_allow_html=True)


# ───────────────────────────── DASHBOARD ─────────────────────────────
def kpi_html(items):
    return '<div class="kpis">' + "".join(
        f'<div class="kpi" style="--c:{c}"><span>{l}</span><b>{v}</b><i>{s}</i></div>' for l, v, s, c in items) + '</div>'


def fig_trend(d, metric):
    g = d.groupby(["VisitYear", "Destination"]).agg(n=("Rating", "size"), r=("Rating", "mean")).reset_index()
    fig = go.Figure()
    for dest in DEST_ORDER:
        x = g[g["Destination"] == dest]
        if x.empty:
            continue
        vol = metric == "Jumlah ulasan"
        y = x["n"] if vol else x["r"]
        sym = ["circle" if v >= 30 else "circle-open" for v in x["n"]]
        fig.add_trace(go.Scatter(
            x=x["VisitYear"], y=y, mode="lines+markers", name=dn(dest), line=dict(color=DEST_COLOR[dest], width=3.2),
            marker=dict(size=9, symbol=sym, color=DEST_COLOR[dest], line=dict(color=NAVY, width=1.2)),
            customdata=np.c_[x["n"], x["r"]],
            hovertemplate=f"<b>{dn(dest)} · %{{x}}</b><br>" + ("Ulasan: %{y:,.0f}<br>Rata-rata rating: %{customdata[1]:.2f}"
                                                              if vol else "Rata-rata rating: %{y:.2f}<br>Ulasan: %{customdata[0]:,.0f}") + "<extra></extra>"))
    fig.add_vrect(x0=2019.5, x1=2021.5, fillcolor="#FBE3CF", opacity=.6, line_width=0, layer="below",
                  annotation_text="Pandemi", annotation_position="top left", annotation_font_size=11)
    fig.update_xaxes(dtick=1, title=None)
    fig.update_yaxes(title=None, rangemode="tozero" if metric == "Jumlah ulasan" else "normal")
    return style(fig, 340)


def fig_donut(low, high):
    fig = go.Figure(go.Pie(labels=["Rating 1–3", "Rating 4–5"], values=[low, high], hole=.64, sort=False, direction="clockwise",
                           marker=dict(colors=[LOW_C, HIGH_C], line=dict(color="#fff", width=3)), textinfo="percent",
                           texttemplate="%{percent:.1%}", hovertemplate="<b>%{label}</b><br>%{value:,.0f} ulasan (%{percent:.1%})<extra></extra>"))
    tot = low + high
    fig.add_annotation(text=f"<b>{fp(100 * low / tot)}</b><br><span style='font-size:11px'>rating 1–3</span>", showarrow=False, font=dict(size=20))
    return style(fig, 300)


def fig_stars(d):
    c = d["Rating"].value_counts().reindex(range(1, 6), fill_value=0)
    p = 100 * c / c.sum()
    fig = go.Figure(go.Bar(x=[f"{i} bintang" for i in c.index], y=c.values, marker_color=[LOW_C, LOW_C, "#E58A5A", HIGH_C, "#1E4F78"],
                           customdata=p.values, text=[fp(v) for v in p.values], textposition="outside", cliponaxis=False,
                           hovertemplate="<b>%{x}</b><br>%{y:,.0f} ulasan (%{customdata:.1f}%)<extra></extra>"))
    fig.update_yaxes(title=None, rangemode="tozero")
    return style(fig, 300, False), c, p


def fig_modes(d):
    g = d.groupby(["Destination", "VisitMode"]).size().rename("n").reset_index()
    g["pct"] = 100 * g["n"] / g.groupby("Destination")["n"].transform("sum")
    fig = go.Figure()
    for dest in DEST_ORDER:
        x = g[g["Destination"] == dest].set_index("VisitMode").reindex(MODE_ORDER).fillna(0)
        if x["n"].sum() == 0:
            continue
        fig.add_trace(go.Bar(y=[MODE_ID[m] for m in MODE_ORDER], x=x["pct"], name=dn(dest), orientation="h",
                             marker_color=DEST_COLOR[dest], marker_line=dict(color=NAVY, width=.8), customdata=x["n"],
                             hovertemplate=f"<b>{dn(dest)} · %{{y}}</b><br>%{{x:.1f}}% dari ulasan<br>%{{customdata:,.0f}} ulasan<extra></extra>"))
    fig.update_layout(barmode="group")
    fig.update_yaxes(autorange="reversed", title=None)
    fig.update_xaxes(title="% ulasan", ticksuffix="%")
    return style(fig, 340), g


def page_dashboard(T):
    page_head("Dashboard", "Apa yang berubah saat Anda memilih destinasi, tahun, atau mode kunjungan?")
    filter_bar(T)
    if T["mode"] != "penuh":
        return dashboard_summary(T)
    df, ss = T["df"], st.session_state
    d = apply_filters(df)
    if d.empty:
        empty_state(T)
    H = T["head"]
    sc = "Seluruh data" if not filter_active() else "Sesuai filter aktif"
    n, u, r, low = len(d), d["UserId"].nunique(), d["Rating"].mean(), 100 * d["LowRating"].mean()
    col = DEST_COLOR[ss.f_dest[0]] if len(ss.f_dest) == 1 else NAVY
    st.markdown(kpi_html([
        ("Ulasan", fi(n), f"{sc} · dari {fi(H['n'])} ulasan", col), ("Pengguna unik", fi(u), "pengguna berbeda (UserId)", col),
        ("Rata-rata rating", f"{fd(r)} / 5", f"seluruh data: {fd(H['rating'])}", col),
        ("Rating 1–3", fp(low), f"seluruh data: {fp(H['low'])}", col)]), unsafe_allow_html=True)
    a, b = st.columns([1.7, 1], gap="medium")
    with a:
        with st.container(key="panel_trend"):
            title("Kapan ulasan paling banyak tercatat?", f"Tahun kunjungan · {sc}")
            st.segmented_control("Tampilkan", ["Jumlah ulasan", "Rata-rata rating"], key="d_metric", label_visibility="collapsed")
            metric = ss.d_metric or "Jumlah ulasan"
            show(fig_trend(d, metric), "ch_trend")
            yy = d.groupby("VisitYear").agg(n=("Rating", "size"), r=("Rating", "mean"))
            if metric == "Jumlah ulasan":
                find(f"Ulasan terbanyak tercatat pada kunjungan tahun {yy['n'].idxmax()} ({fi(yy['n'].max())} ulasan). 2022 hanya sampai {MONTHS[H['m1'] - 1]}.")
            else:
                ok = yy[yy["n"] >= 30]
                find(f"Dari tahun dengan minimal 30 ulasan, rating tertinggi pada {ok['r'].idxmax()} ({fd(ok['r'].max())}) dan terendah pada {ok['r'].idxmin()} ({fd(ok['r'].min())}). Titik kosong = kurang dari 30 ulasan." if len(ok) else "Semua tahun terpilih memiliki kurang dari 30 ulasan, jadi rating tahunan kurang andal.")
    with b:
        with st.container(key="panel_donut"):
            title("Seberapa puas pengulas?", "Rating 1–3 vs 4–5")
            lo = int(d["LowRating"].sum())
            show(fig_donut(lo, n - lo), "ch_donut")
            find(f"{fi(lo)} dari {fi(n)} ulasan ({fp(100 * lo / n)}) berating 1–3.")
    a, b = st.columns([1, 1.15], gap="medium")
    with a:
        with st.container(key="panel_stars"):
            title("Bagaimana sebaran bintangnya?", "Distribusi rating 1–5")
            fig, c, p = fig_stars(d)
            show(fig, "ch_stars")
            find(f"Bintang {int(c.idxmax())} paling sering muncul ({fp(p.max())} dari ulasan terpilih).")
    with b:
        with st.container(key="panel_modes"):
            title("Siapa yang berkunjung bersama siapa?", "Komposisi mode kunjungan, % ulasan per destinasi")
            fig, g = fig_modes(d)
            show(fig, "ch_modes")
            top = g.sort_values("pct", ascending=False).groupby("Destination").head(1)
            find("Mode terbanyak: " + "; ".join(f"{dn(x.Destination)} {MODE_ID[x.VisitMode]} ({fp(x.pct)})" for x in top.itertuples()) + ".")
    sm = d.groupby("Destination").agg(Ulasan=("Rating", "size"), Pengguna_unik=("UserId", "nunique"), Rata2_rating=("Rating", "mean"),
                                      Persen_rating_1_3=("LowRating", lambda s: 100 * s.mean())).reindex(DEST_ORDER).dropna().reset_index()
    sm["Destinasi"] = sm["Destination"].map(dn)
    sm = sm[["Destinasi", "Ulasan", "Pengguna_unik", "Rata2_rating", "Persen_rating_1_3"]]
    csv = sm.round(3).to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
    with st.container(key="panel_sum"):
        title("Ringkasan per destinasi", f"{sc}. Pengguna unik dihitung per destinasi, jadi tidak boleh dijumlahkan antardestinasi.")
        st.dataframe(sm.style.format({"Ulasan": fi, "Pengguna_unik": fi, "Rata2_rating": lambda v: fd(v, 3),
                                      "Persen_rating_1_3": lambda v: fd(v, 1)}), hide_index=True, width="stretch")
        st.download_button("Unduh ringkasan (CSV)", csv, "ringkasan_jejakwisata.csv", "text/csv", key="dl_sum")


def dashboard_summary(T):
    ss, H = st.session_state, T["head"]
    yr, ds = T["yearly"], T["dest"]
    y0, y1 = ss.f_years
    dests = ss.f_dest or DEST_ORDER
    yy = yr[yr["VisitYear"].between(y0, y1)]
    n = int(yy[dests].sum().sum())
    st.markdown('<div class="ban"><b>Mode ringkasan.</b> Hanya jumlah ulasan tahunan yang terinci per destinasi. Rating tahunan adalah gabungan ketiga destinasi.</div>', unsafe_allow_html=True)
    full_range = (y0, y1) == tuple(ss["_y"])
    sel = ds[ds["Destination"].isin(dests)]
    if full_range:
        r = (sel["rata2_rating"] * sel["jumlah_ulasan"]).sum() / sel["jumlah_ulasan"].sum()
        low = (sel["persen_rating_rendah"] * sel["jumlah_ulasan"]).sum() / sel["jumlah_ulasan"].sum()
        u = fi(sel["jumlah_pengguna"].sum()) if len(sel) == 1 else "—"
    else:
        w = yy["jumlah_ulasan"]
        r, low, u = (yy["rata2_rating"] * w).sum() / w.sum(), (yy["persen_rating_rendah"] * w).sum() / w.sum(), "—"
    st.markdown(kpi_html([("Ulasan", fi(n), "sesuai destinasi dan tahun", NAVY), ("Pengguna unik", u, "hanya satu destinasi, seluruh tahun", NAVY),
                          ("Rata-rata rating", fd(r), "gabungan" if not full_range or len(sel) > 1 else "seluruh periode", NAVY),
                          ("Rating 1–3", fp(low), "gabungan" if not full_range or len(sel) > 1 else "seluruh periode", NAVY)]), unsafe_allow_html=True)
    fig = go.Figure()
    for d in dests:
        fig.add_trace(go.Scatter(x=yy["VisitYear"], y=yy[d], mode="lines+markers", name=dn(d), line=dict(color=DEST_COLOR[d], width=3.2),
                                 marker=dict(size=9, color=DEST_COLOR[d], line=dict(color=NAVY, width=1.2)),
                                 hovertemplate=f"<b>{dn(d)} · %{{x}}</b><br>%{{y:,.0f}} ulasan<extra></extra>"))
    fig.add_vrect(x0=2019.5, x1=2021.5, fillcolor="#FBE3CF", opacity=.6, line_width=0, layer="below", annotation_text="Pandemi")
    fig.update_xaxes(dtick=1)
    with st.container(key="panel_trend"):
        title("Kapan ulasan paling banyak tercatat?", "Jumlah ulasan per tahun kunjungan")
        show(style(fig, 340), "ch_trend_s")
    a, b = st.columns(2, gap="medium")
    with a:
        with st.container(key="panel_donut"):
            title("Seberapa puas pengulas?", "Rating 1–3 vs 4–5, " + ("seluruh periode" if full_range else "gabungan tahun terpilih"))
            show(fig_donut(low, 100 - low), "ch_donut_s")
    with b:
        with st.container(key="panel_modes"):
            title("Siapa yang berkunjung bersama siapa?", "Persen ulasan per mode, seluruh data")
            fig = go.Figure()
            for d in dests:
                x = T["modes"][T["modes"]["Destination"] == d].set_index("VisitMode").reindex(MODE_ORDER)
                fig.add_trace(go.Bar(y=[MODE_ID[m] for m in MODE_ORDER], x=x["pct"], orientation="h", name=dn(d), marker_color=DEST_COLOR[d],
                                     marker_line=dict(color=NAVY, width=.8), hovertemplate="%{y}: %{x:.1f}%<extra></extra>"))
            fig.update_layout(barmode="group")
            fig.update_yaxes(autorange="reversed")
            show(style(fig, 300), "ch_modes_s")


# ───────────────────────────── EKSPLORASI ─────────────────────────────
def lbl_attr(T):
    dm = dict(zip(T["att"]["Attraction"], T["att"]["Destination"]))
    return dm, (lambda a: f"{a} · {dn(dm[a])}")


def attr_names(T):
    a = T["att"].copy()
    a["o"] = a["Destination"].map({d: i for i, d in enumerate(DEST_ORDER)})
    return list(a.sort_values(["o", "Attraction"])["Attraction"])


def metrics_of(A, name):
    r = A[A["Attraction"] == name]
    if r.empty:
        return None
    r = r.iloc[0]
    return dict(n=int(r["n"]), rating=float(r["rata2_rating"]), low=int(r["n_rendah"]), pct=float(r["persen_rating_rendah"]))


def cmp_card(name, m, dest):
    c = DEST_COLOR[dest]
    if m is None:
        return (f'<div class="cmp" style="--c:{c}"><h4>{name}</h4><div class="sub">{dn(dest)}</div>'
                '<p>Tidak ada ulasan pada cakupan data ini.</p></div>')
    badge = '<span class="badge">Sampel kecil</span>' if m["n"] < SMALL_N else ""
    return (f'<div class="cmp" style="--c:{c}"><h4>{name}{badge}</h4><div class="sub">{dn(dest)}</div><div class="g">'
            f'<div><b>{fi(m["n"])}</b><span>Volume ulasan</span></div><div><b>{fd(m["rating"])}</b><span>Rata-rata rating</span></div>'
            f'<div><b>{fi(m["low"])}</b><span>Ulasan rating 1–3</span></div><div><b>{fp(m["pct"])}</b><span>% rating 1–3</span></div></div></div>')


def tab_compare(T):
    ss = st.session_state
    dm, fmt = lbl_attr(T)
    names = attr_names(T)
    full = T["mode"] == "penuh"
    with st.container(key="panel_cmp"):
        title("Tempat mana yang lebih baik dinilai pengulas?", "Pilih dua tempat wisata, boleh dari destinasi berbeda.")
        if full:
            st.radio("Cakupan data", ["Seluruh data", "Sesuai filter aktif"], key="cmp_scope", horizontal=True)
        else:
            ss.cmp_scope = "Seluruh data"
        a, b = st.columns(2, gap="medium")
        a.selectbox("Tempat wisata A", names, key="cmp_a", format_func=fmt)
        b.selectbox("Tempat wisata B", names, key="cmp_b", format_func=fmt)
        if full and ss.cmp_scope != "Seluruh data":
            d = apply_filters(T["df"])
            A = attr_table(d) if len(d) else T["att"].iloc[0:0]
            cov = f"Sesuai filter aktif · {fi(len(d))} ulasan"
        else:
            A = T["att"]
            cov = f"Seluruh data · {T['head']['y0']}–{MONTHS[T['head']['m1'] - 1]} {T['head']['y1']} · {fi(T['head']['n'])} ulasan"
        st.markdown(f'<span class="sticker">Cakupan: {cov}</span>', unsafe_allow_html=True)
        ma, mb = metrics_of(A, ss.cmp_a), metrics_of(A, ss.cmp_b)
        c1, c2 = st.columns(2, gap="medium")
        c1.markdown(cmp_card(ss.cmp_a, ma, dm[ss.cmp_a]), unsafe_allow_html=True)
        c2.markdown(cmp_card(ss.cmp_b, mb, dm[ss.cmp_b]), unsafe_allow_html=True)
        if ss.cmp_a == ss.cmp_b:
            st.warning("Pilih dua tempat yang berbeda untuk melihat selisihnya.")
        elif ma and mb:
            dp = ma["pct"] - mb["pct"]
            dr = ma["rating"] - mb["rating"]
            hi, lo = (ss.cmp_a, ss.cmp_b) if dp > 0 else (ss.cmp_b, ss.cmp_a)
            find(f"Selisih persentase rating 1–3: <b>{fd(abs(dp), 1)} poin persentase</b> ({hi} lebih tinggi dari {lo}). "
                 f"Selisih rata-rata rating: <b>{fd(abs(dr), 2)} poin</b> ({ss.cmp_a if dr > 0 else ss.cmp_b} lebih tinggi). "
                 "Selisih ini deskriptif, bukan bukti sebab-akibat.")
        if (ma and ma["n"] < SMALL_N) or (mb and mb["n"] < SMALL_N):
            st.markdown('<div class="note">Salah satu tempat memiliki kurang dari 100 ulasan, jadi angkanya kurang stabil.</div>', unsafe_allow_html=True)
    with st.container(key="panel_rank"):
        title("Bagaimana peringkat 30 tempat wisata?", "Urut berdasarkan rata-rata rating. Klik judul kolom untuk mengurutkan, atau cari lewat ikon kaca pembesar.")
        st.toggle("Hanya tempat dengan minimal 100 ulasan", key="cmp_min100")
        R = A.copy()
        if ss.cmp_min100:
            R = R[R["n"] >= SMALL_N]
        R = R.sort_values("rata2_rating", ascending=False).reset_index(drop=True)
        R.insert(0, "Peringkat", np.arange(1, len(R) + 1))
        R["Destinasi"] = R["Destination"].map(dn)
        R["Catatan"] = np.where(R["n"] < SMALL_N, "Sampel kecil", "")
        out = R[["Peringkat", "Destinasi", "Attraction", "n", "rata2_rating", "n_rendah", "persen_rating_rendah", "Catatan"]]
        out.columns = ["Peringkat", "Destinasi", "Tempat wisata", "Ulasan", "Rata-rata rating", "Ulasan rating 1–3", "% rating 1–3", "Catatan"]
        st.dataframe(out.style.format({"Ulasan": fi, "Rata-rata rating": lambda v: fd(v, 2), "Ulasan rating 1–3": fi,
                                       "% rating 1–3": lambda v: fd(v, 1)}), hide_index=True, width="stretch", height=420)
        n_small = int((A["n"] < SMALL_N).sum()) if len(A) else 0
        st.caption(f"Menampilkan {len(out)} tempat. {n_small} tempat bersampel kecil (kurang dari 100 ulasan) "
                   + ("disembunyikan dari peringkat, tetapi tetap bisa dipilih di atas." if ss.cmp_min100 else "ditandai “Sampel kecil”."))


def cluster_info(T):
    att, kl, out = T["att"], T["klaster"], {}
    for k in range(1, 5):
        nm, tk = CLUSTER_FALLBACK[k]
        if kl is not None and "nama_klaster" in kl:
            r = kl[kl["klaster"] == k]
            if len(r):
                nm, tk = r.iloc[0]["nama_klaster"], r.iloc[0]["tindakan"]
        out[k] = dict(nama=nm, tindakan=tk, members=att[att["klaster"] == k].sort_values("n", ascending=False))
    return out


def tab_profile(T):
    full = T["mode"] == "penuh"
    if full:
        d = apply_filters(T["df"])
        if d.empty:
            empty_state(T)
        modes, c3 = mode_table(d), country_top3(d)
        scope = "Seluruh data" if not filter_active() else "Sesuai filter aktif"
    else:
        modes, c3, scope = T["modes"], T["c3"], "Seluruh data"
        need_full(T, "Filter pada tab ini")
    dests = [x for x in DEST_ORDER if x in set(modes["Destination"])]
    with st.container(key="panel_mode2"):
        title("Siapa yang berkunjung bersama siapa?", f"Mode kunjungan per destinasi · {scope}")
        fig = go.Figure()
        for dd in dests:
            x = modes[modes["Destination"] == dd].set_index("VisitMode").reindex(MODE_ORDER).fillna(0)
            fig.add_trace(go.Bar(y=[MODE_ID[m] for m in MODE_ORDER], x=x["pct"], orientation="h", name=dn(dd), marker_color=DEST_COLOR[dd],
                                 marker_line=dict(color=NAVY, width=.8), hovertemplate=f"<b>{dn(dd)} · %{{y}}</b><br>%{{x:.1f}}% dari ulasan<extra></extra>"))
        fig.update_layout(barmode="group")
        fig.update_yaxes(autorange="reversed")
        fig.update_xaxes(ticksuffix="%", title="% ulasan")
        show(style(fig, 330), "ch_mode2")
        tops = modes.sort_values("pct", ascending=False).groupby("Destination").head(1)
        find("Mode terbesar: " + "; ".join(f"{dn(r.Destination)} {MODE_ID[r.VisitMode]} ({fp(r.pct)})" for r in tops.itertuples()) + ".")
    with st.container(key="panel_country"):
        title("Dari negara mana pengulas terbanyak?", f"Tiga negara asal teratas per destinasi, % dari ulasan destinasi · {scope}")
        cds = [x for x in DEST_ORDER if x in set(c3["Destination"])]
        fig = make_subplots(rows=1, cols=max(len(cds), 1), subplot_titles=[dn(x) for x in cds], horizontal_spacing=.16)
        for i, dd in enumerate(cds, start=1):
            x = c3[c3["Destination"] == dd]
            fig.add_trace(go.Bar(y=x["Country"], x=x["pangsa_pct"], orientation="h", marker_color=DEST_COLOR[dd],
                                 marker_line=dict(color=NAVY, width=.8), showlegend=False, customdata=np.c_[x["ulasan"], x["pengguna"], x["rating"]],
                                 text=[fp(v) for v in x["pangsa_pct"]], textposition="outside", cliponaxis=False,
                                 hovertemplate="<b>%{y}</b><br>%{x:.1f}% ulasan (%{customdata[0]:,.0f})<br>%{customdata[1]:,.0f} pengguna unik<br>Rating %{customdata[2]:.2f}<extra></extra>"),
                          row=1, col=i)
            fig.update_yaxes(autorange="reversed", row=1, col=i)
            fig.update_xaxes(range=[0, max(x["pangsa_pct"].max() * 1.35, 10)], ticksuffix="%", row=1, col=i)
        show(style(fig, 300, False), "ch_country")
        seg = {c: k for k, v in SEG_NEGARA.items() for c in v["negara"]}
        t = c3.copy()
        t["Destinasi"], t["Segmen"] = t["Destination"].map(dn), t["Country"].map(lambda c: f"Segmen {seg[c]}" if c in seg else "di luar 19 negara utama")
        t = t[["Destinasi", "Country", "ulasan", "pangsa_pct", "pengguna", "pangsa_pengguna", "rating", "Segmen"]]
        t.columns = ["Destinasi", "Negara", "Ulasan", "% ulasan", "Pengguna unik", "% pengguna", "Rata-rata rating", "Segmen negara"]
        st.dataframe(t.style.format({"Ulasan": fi, "% ulasan": lambda v: fd(v, 1), "Pengguna unik": fi, "% pengguna": lambda v: fd(v, 1),
                                     "Rata-rata rating": lambda v: fd(v, 2)}), hide_index=True, width="stretch")
        st.markdown('<div class="note"><b>Persentase ulasan ≠ persentase orang.</b> “% ulasan” membagi ulasan dari negara itu dengan seluruh ulasan destinasi. '
                    '“% pengguna” membagi pengguna unik negara itu dengan seluruh pengguna unik destinasi. Satu orang dapat menulis beberapa ulasan, '
                    'sehingga keduanya berbeda.</div>', unsafe_allow_html=True)
    info = cluster_info(T)
    with st.container(key="panel_cluster"):
        title("Kelompok tempat wisata apa saja yang terbentuk?", f"Empat kelompok hasil K-Means atas 30 tempat wisata (silhouette {fd(SIL_ATRAKSI, 3)}). Klik satu kelompok.")
        st.segmented_control("Kelompok", [1, 2, 3, 4], key="cl_pick", format_func=lambda k: f"{k}. {info[k]['nama']}", label_visibility="collapsed")
        k = st.session_state.cl_pick or 2
        it = info[k]
        m = it["members"]
        cc, dd = st.columns([1.2, 1], gap="medium")
        with cc:
            st.markdown(f"**{it['nama']}** · {len(m)} tempat wisata · {fi(m['n'].sum())} ulasan")
            mm = m.assign(Destinasi=m["Destination"].map(dn))[["Attraction", "Destinasi", "n", "rata2_rating", "persen_rating_rendah"]]
            mm.columns = ["Tempat wisata", "Destinasi", "Ulasan", "Rata-rata rating", "% rating 1–3"]
            st.dataframe(mm.style.format({"Ulasan": fi, "Rata-rata rating": lambda v: fd(v, 2), "% rating 1–3": lambda v: fd(v, 1)}),
                         hide_index=True, width="stretch", height=min(380, 38 + 35 * len(mm)))
        with dd:
            kl = T["klaster"]
            if T["mode"] == "penuh" and kl is not None and "persen_couples" in kl:
                x = kl[kl["klaster"] == k]
                w = x["n_ulasan"]
                wm = lambda c: float((x[c] * w).sum() / w.sum())
                mix = {"Couples": wm("persen_couples"), "Family": wm("persen_family"), "Friends": wm("persen_friends"), "Solo": wm("persen_solo")}
                fig = go.Figure(go.Bar(y=[MODE_ID[a] for a in mix], x=list(mix.values()), orientation="h", marker_color=NAVY,
                                       text=[fp(v) for v in mix.values()], textposition="outside", cliponaxis=False,
                                       hovertemplate="%{y}: %{x:.1f}%<extra></extra>"))
                fig.update_yaxes(autorange="reversed")
                fig.update_xaxes(range=[0, 70], ticksuffix="%")
                st.markdown("**Karakteristik kelompok** (rata-rata berbobot jumlah ulasan)")
                show(style(fig, 200, False), "ch_cl")
                st.caption(f"Wisatawan domestik {fp(wm('persen_domestik'))} · musim kemarau {fp(wm('persen_kemarau'))} · rating 1–3 {fp(wm('persen_rendah'))}.")
            st.markdown(f'<div class="note"><b>Usulan tindakan (belum diuji):</b> {it["tindakan"]}</div>', unsafe_allow_html=True)
    with st.container(key="panel_seg"):
        title("Seperti apa dua segmen negara asal?", f"{SEG_META['min_ulasan']}+ ulasan per negara, mencakup {fp(SEG_META['cakupan'])} ulasan")
        a, b = st.columns(2, gap="medium")
        for col, k in zip((a, b), (1, 2)):
            s = SEG_NEGARA[k]
            col.markdown(f'<div class="cmp" style="--c:{"#E9C46A" if k == 1 else "#2A9D8F"}"><h4>Segmen {k}: {s["nama"]}</h4><div class="sub">{len(s["negara"])} negara</div>'
                         f'<p style="margin:0 0 8px">{", ".join(s["negara"])}.</p><p style="margin:0">{s["ciri"]}</p></div>', unsafe_allow_html=True)
        st.markdown(f'<div class="note" style="margin-top:10px"><b>Catatan.</b> Pemisahan segmen negara lemah (silhouette {fd(SEG_META["silhouette"], 3)}). '
                    'Gunakan sebagai gambaran awal untuk merancang uji promosi, bukan sebagai pembeda yang tegas.</div>', unsafe_allow_html=True)


def tab_time(T):
    ss = st.session_state
    Y = T["yearly"]
    y0, y1 = ss["_y"]
    with st.container(key="panel_year"):
        title("Bagaimana volume ulasan berubah tiap tahun?", "Jumlah ulasan menurut tahun kunjungan · seluruh data")
        st.slider("Rentang tahun", y0, y1, key="wk_years")
        a, b = ss.wk_years
        yy = Y[Y["VisitYear"].between(a, b)]
        fig = go.Figure()
        for dd in DEST_ORDER:
            fig.add_trace(go.Bar(x=yy["VisitYear"], y=yy[dd], name=dn(dd), marker_color=DEST_COLOR[dd], marker_line=dict(color=NAVY, width=.8),
                                 marker_opacity=[.55 if v == y1 else 1 for v in yy["VisitYear"]],
                                 hovertemplate=f"<b>{dn(dd)} · %{{x}}</b><br>%{{y:,.0f}} ulasan<extra></extra>"))
        fig.update_layout(barmode="stack")
        if a <= 2021 and b >= 2020:
            fig.add_vrect(x0=max(a, 2020) - .5, x1=min(b, 2021) + .5, fillcolor="#FBE3CF", opacity=.55, line_width=0, layer="below",
                          annotation_text="2020–2021 pandemi", annotation_position="top", annotation_font_size=11)
        if b >= y1:
            fig.add_annotation(x=y1, y=float(yy.loc[yy["VisitYear"] == y1, "jumlah_ulasan"].iloc[0]), text=f"Hanya sampai {MONTHS[T['head']['m1'] - 1]}", showarrow=True,
                               arrowhead=2, ay=-34, font=dict(size=11))
        fig.update_xaxes(dtick=1)
        show(style(fig, 340), "ch_year")
        pk = yy.loc[yy["jumlah_ulasan"].idxmax()]
        find(f"Pada rentang {a}–{b}, ulasan terbanyak tercatat pada kunjungan tahun {int(pk['VisitYear'])} ({fi(pk['jumlah_ulasan'])} ulasan).")
    S = T["seasonal"]
    with st.container(key="panel_season"):
        title("Bulan apa yang lebih ramai dari biasanya?", "Indeks musiman 2013–2019, sebelum pandemi")
        st.select_slider("Pilih bulan", list(range(1, 13)), key="wk_month", format_func=lambda m: MONTHS[m - 1])
        m = ss.wk_month
        z = S.reindex(DEST_ORDER).values
        fig = go.Figure(go.Heatmap(z=z, x=MON3, y=[dn(x) for x in DEST_ORDER], zmin=.2, zmax=1.8, zmid=1,
                                   colorscale=[[0, "#2F6B99"], [.5, "#F7FBFD"], [1, "#E76F51"]], texttemplate="%{z:.2f}", xgap=3, ygap=3,
                                   hovertemplate="<b>%{y} · %{x}</b><br>Indeks %{z:.2f}<extra></extra>", colorbar=dict(title="Indeks", thickness=12)))
        fig.add_shape(type="rect", x0=m - 1.5, x1=m - .5, y0=-.5, y1=2.5, line=dict(color=NAVY, width=3))
        fig.update_yaxes(autorange="reversed")
        show(style(fig, 230, False), "ch_heat")
        st.markdown(kpi_html([(f"{dn(dd)} · {MONTHS[m - 1]}", fd(S.loc[dd, m]), "di atas rata-rata bulanan" if S.loc[dd, m] > 1 else "di bawah rata-rata bulanan", DEST_COLOR[dd])
                              for dd in DEST_ORDER]).replace("kpis", "kpis k3"), unsafe_allow_html=True)
        mal = int(Y[Y["VisitYear"] <= 2019]["Malang"].sum())
        st.markdown(f'<div class="note"><b>Cara membaca.</b> Indeks 1,00 berarti bulan itu tepat sebesar rata-rata bulanan; 1,30 berarti 30% lebih ramai. '
                    'Indeks = rata-rata porsi ulasan bulan itu terhadap total tahunannya (per destinasi) × 12, hanya tahun 2013–2019. '
                    f'Sampel Malang lebih sedikit ({fi(mal)} ulasan pada 2013–2019), jadi polanya lebih mudah dipengaruhi kebetulan.</div>', unsafe_allow_html=True)


def page_explore(T):
    page_head("Eksplorasi", "Bandingkan tempat, kenali pengulas, dan lihat waktu kunjungan.")
    filter_bar(T)
    st.segmented_control("Bagian", TABS, key="xp_tab", label_visibility="collapsed")
    tab = st.session_state.xp_tab or TABS[0]
    {TABS[0]: tab_compare, TABS[1]: tab_profile, TABS[2]: tab_time}[tab](T)


# ───────────────────────────── REKOMENDASI ─────────────────────────────
def reco_text(A, B, na, nb, metric):
    lc = na if A["n_rendah"] > B["n_rendah"] else nb
    lp = na if A["persen_rating_rendah"] > B["persen_rating_rendah"] else nb
    S = lambda r, n: f"{n}: {fi(r['n_rendah'])} dari {fi(r['n'])} ulasan berbintang 1–3 ({fp(r['persen_rating_rendah'])})"
    if metric == "Jumlah rating rendah":
        head = f"<b>{lc}</b> mencatat jumlah ulasan 1–3 lebih banyak. {S(A, na)}; {S(B, nb)}."
    else:
        head = f"<b>{lp}</b> memiliki proporsi ulasan 1–3 lebih tinggi. {S(A, na)}; {S(B, nb)}."
    if lc != lp:
        extra = f" {lc} menonjol dari sisi jumlah, sedangkan proporsi {lp} lebih tinggi di antara kedua tempat itu."
    else:
        extra = f" {lc} lebih tinggi pada jumlah maupun proporsi."
    return head + extra


def fig_matrix(att, hi, medn, medr, sel):
    fig = go.Figure()
    fig.add_shape(type="rect", x0=medn, x1=30000, y0=3.2, y1=medr, fillcolor="#FBE3CF", opacity=.5, line_width=0, layer="below")
    for d in DEST_ORDER:
        x = att[att["Destination"] == d]
        on = hi in ("Semua", dn(d))
        fig.add_trace(go.Scatter(
            x=x["n"], y=x["rata2_rating"], mode="markers", name=dn(d),
            marker=dict(size=13, color=DEST_COLOR[d], opacity=1 if on else .16, line=dict(color=NAVY, width=1.3 if on else .6)),
            customdata=np.c_[x["Attraction"], x["prioritas"], x["n_rendah"], x["persen_rating_rendah"]],
            hovertemplate="<b>%{customdata[0]}</b><br>%{x:,.0f} ulasan · rating %{y:.2f}<br>%{customdata[2]:,.0f} ulasan 1–3 (%{customdata[3]:.1f}%)<br>Kategori: %{customdata[1]}<extra></extra>"))
    s = att[att["Attraction"] == sel]
    if len(s):
        fig.add_trace(go.Scatter(x=s["n"], y=s["rata2_rating"], mode="markers", showlegend=False, hoverinfo="skip",
                                 marker=dict(size=24, symbol="circle-open", color=NAVY, line=dict(width=3)),
                                 customdata=np.c_[s["Attraction"], s["prioritas"], s["n_rendah"], s["persen_rating_rendah"]]))
    fig.add_vline(x=medn, line_dash="dash", line_color=NAVY, line_width=1.4)
    fig.add_hline(y=medr, line_dash="dash", line_color=NAVY, line_width=1.4)
    cnt_ = att["prioritas"].value_counts()
    for q, (x, y, xa, ya) in {"Uji promosi": (.01, .99, "left", "top"), "Pertahankan": (.99, .99, "right", "top"),
                               "Telusuri": (.01, .01, "left", "bottom"), "Perbaiki": (.99, .01, "right", "bottom")}.items():
        fig.add_annotation(xref="paper", yref="paper", x=x, y=y, xanchor=xa, yanchor=ya, showarrow=False,
                           text=f"<b>{q}</b> ({int(cnt_.get(q, 0))})", font=dict(size=13, color=QUAD_COLOR[q]))
    fig.update_xaxes(type="log", range=[1.3, 4.3], tickvals=[30, 100, 300, 1000, 3000, 10000],
                     ticktext=["30", "100", "300", "1.000", "3.000", "10.000"], title="Jumlah ulasan (skala log)")
    fig.update_yaxes(range=[3.3, 4.85], title="Rata-rata rating")
    return style(fig, 470)


def page_reco(T):
    ss = st.session_state
    page_head("Rekomendasi", "Dari angka ke keputusan: tindakan di bawah ini adalah usulan yang belum diuji.")
    att, names = T["att"], attr_names(T)
    dm, fmt = lbl_attr(T)
    with st.container(key="panel_first"):
        title("Mana yang perlu didahulukan?", "Pilih dua tempat wisata, lalu pilih ukuran yang dipakai · Seluruh data")
        a, b = st.columns(2, gap="medium")
        a.selectbox("Tempat wisata A", names, key="pr_a", format_func=fmt)
        b.selectbox("Tempat wisata B", names, key="pr_b", format_func=fmt)
        st.segmented_control("Ukuran", ["Jumlah rating rendah", "Persentase rating rendah"], key="pr_metric", label_visibility="collapsed")
        metric = ss.pr_metric or "Jumlah rating rendah"
        if ss.pr_a == ss.pr_b:
            st.warning("Pilih dua tempat yang berbeda.")
        else:
            A = att[att["Attraction"] == ss.pr_a].iloc[0]
            B = att[att["Attraction"] == ss.pr_b].iloc[0]
            cnt_m = metric == "Jumlah rating rendah"
            rows = sorted([(ss.pr_a, A), (ss.pr_b, B)], key=lambda t: t[1]["n_rendah" if cnt_m else "persen_rating_rendah"], reverse=True)
            fig = go.Figure(go.Bar(
                y=[r[0] for r in rows], x=[r[1]["n_rendah" if cnt_m else "persen_rating_rendah"] for r in rows], orientation="h",
                marker_color=[DEST_COLOR[r[1]["Destination"]] for r in rows], marker_line=dict(color=NAVY, width=1),
                text=[(f"{fi(r[1]['n_rendah'])} dari {fi(r[1]['n'])}" if cnt_m else fp(r[1]['persen_rating_rendah'])) for r in rows],
                textposition="outside", cliponaxis=False,
                hovertemplate="<b>%{y}</b><br>" + ("%{x:,.0f} ulasan berbintang 1–3" if cnt_m else "%{x:.1f}% ulasan berbintang 1–3") + "<extra></extra>"))
            fig.update_yaxes(autorange="reversed", title=None)
            fig.update_xaxes(title=("Ulasan berbintang 1–3" if cnt_m else "% ulasan berbintang 1–3"), rangemode="tozero",
                             range=[0, max(r[1]["n_rendah" if cnt_m else "persen_rating_rendah"] for r in rows) * 1.35])
            show(style(fig, 230, False), "ch_first")
            find(reco_text(A, B, ss.pr_a, ss.pr_b, metric))
            st.markdown('<div class="note"><b>Usulan, belum diuji.</b> Data hanya memuat rating, bukan alasan rating rendah. Kumpulkan dulu alasannya '
                        '(misalnya survei singkat setelah kunjungan) sebelum mengusulkan intervensi spesifik. Alasan keluhan tidak boleh ditebak dari angka ini.</div>',
                        unsafe_allow_html=True)
            st.button("Lihat dua tempat ini di tab perbandingan", key="to_cmp", on_click=cb_compare_from_reco)
    with st.container(key="panel_matrix"):
        title("Tempat mana yang masuk Perbaiki, Pertahankan, Uji promosi, atau Telusuri?",
              f"Garis putus-putus = median 30 tempat: {fd(T['med_n'], 1)} ulasan dan rating {fd(T['med_r'], 3)}. Klik titik untuk membuka rinciannya.")
        st.segmented_control("Sorot destinasi", ["Semua"] + [dn(d) for d in DEST_ORDER], key="mx_hi")
        ev = st.plotly_chart(fig_matrix(att, ss.mx_hi or "Semua", T["med_n"], T["med_r"], ss.mx_pick), width="stretch", key="mx_chart",
                             on_select="rerun", selection_mode="points", config={"displayModeBar": False, "responsive": True})
        try:
            pts = ev.selection.points
        except Exception:
            pts = []
        if pts:
            cd = pts[0].get("customdata")
            nm = cd[0] if isinstance(cd, (list, tuple)) else cd
            sig = (nm, pts[0].get("curve_number"))
            if nm in set(att["Attraction"]) and sig != ss._mx_sig:
                ss._mx_sig, ss.mx_pick = sig, nm
        else:
            ss._mx_sig = None
        st.selectbox("Atau pilih nama tempat wisata", names, key="mx_pick", format_func=fmt)
        r = att[att["Attraction"] == ss.mx_pick].iloc[0]
        q = r["prioritas"]
        arti, aksi = QUAD[q]
        small = ('<div class="note" style="margin-top:8px">Sampel kecil (kurang dari 100 ulasan): baca angka ini dengan hati-hati.</div>' if r["n"] < SMALL_N else "")
        st.markdown(
            f'<div class="cmp" style="--c:{DEST_COLOR[r["Destination"]]}"><h4>{r["Attraction"]} <span class="badge q" style="background:{QUAD_COLOR[q]}">{q}</span></h4>'
            f'<div class="sub">{dn(r["Destination"])}</div><div class="g" style="grid-template-columns:repeat(4,1fr)">'
            f'<div><b>{fi(r["n"])}</b><span>Ulasan (median {fd(T["med_n"], 1)})</span></div><div><b>{fd(r["rata2_rating"])}</b><span>Rating (median {fd(T["med_r"], 3)})</span></div>'
            f'<div><b>{fi(r["n_rendah"])}</b><span>Ulasan rating 1–3</span></div><div><b>{fp(r["persen_rating_rendah"])}</b><span>% rating 1–3</span></div></div>'
            f'<p style="margin:12px 0 4px"><b>Arti temuan.</b> {arti}</p>'
            f'<p style="margin:0"><b>Tindakan yang dapat diuji (usulan, belum diuji).</b> {aksi}</p>{small}</div>', unsafe_allow_html=True)
        cq = att["prioritas"].value_counts()
        st.markdown('<div style="margin-top:10px">' + " ".join(
            f'<span class="sticker"><i class="dot" style="--c:{QUAD_COLOR[k]};background:{QUAD_COLOR[k]}"></i>{k}: {int(cq.get(k, 0))} tempat</span>' for k in QUAD) + '</div>',
            unsafe_allow_html=True)


# ───────────────────────────── MODEL ─────────────────────────────
def page_model(T):
    ss = st.session_state
    page_head("Model", "Seberapa baik model membedakan ulasan rating 1–3 dari 4–5? Ini evaluasi global, bukan prediksi per ulasan.")
    M = T["model"].copy()
    if M is None or len(M) == 0:
        st.warning("Tabel metrik model tidak ditemukan pada sumber data.")
        return
    with st.container(key="panel_model"):
        title("Model mana yang paling baik?", "Target: LowRating (rating ≤ 3). Pembagian latih–uji per pengguna (UserId).")
        st.segmented_control("Ukuran", ["ROC-AUC validasi silang", "ROC-AUC uji"], key="md_metric", label_visibility="collapsed")
        cv = (ss.md_metric or "ROC-AUC validasi silang") == "ROC-AUC validasi silang"
        col = "AUC_validasi_silang" if cv else "AUC_uji"
        fig = go.Figure(go.Scatter(
            x=M[col], y=M["model"], mode="markers+text", text=[fd(v, 3) for v in M[col]], textposition="top center",
            marker=dict(size=16, color=[NAVY if m != M.loc[M[col].idxmax(), "model"] else ORANGE for m in M["model"]], line=dict(color="#fff", width=2)),
            error_x=dict(type="data", array=M["SD_validasi_silang"] if cv else None, visible=cv, color="#6F8BA3", thickness=2),
            hovertemplate="<b>%{y}</b><br>" + ("ROC-AUC validasi silang %{x:.3f}" if cv else "ROC-AUC uji %{x:.3f}") + "<extra></extra>"))
        fig.add_vline(x=.5, line_dash="dot", line_color="#6F8BA3", annotation_text="tebakan acak (0,50)", annotation_position="bottom right")
        fig.update_xaxes(range=[.45, .74], title="ROC-AUC (skala 0–1)")
        fig.update_yaxes(autorange="reversed", title=None)
        show(style(fig, 280, False), "ch_model")
        bcv, bte = M.loc[M["AUC_validasi_silang"].idxmax()], M.loc[M["AUC_uji"].idxmax()]
        find(f"Validasi silang: <b>{bcv['model']}</b> unggul tipis ({fd(bcv['AUC_validasi_silang'], 3)}). Data uji: <b>{bte['model']}</b> tertinggi ({fd(bte['AUC_uji'], 3)}). "
             "Selisih kedua model pohon sangat kecil, lebih kecil daripada simpangan baku antarlipatan validasi silang." + (" Garis galat = simpangan baku antarlipatan." if cv else ""))
        t = M[["model", "AUC_validasi_silang", "AUC_latih", "AUC_uji", "PR_AUC_uji", "Recall_uji", "Precision_uji", "F1_uji", "Balanced_acc_uji"]].copy()
        t.columns = ["Model", "AUC validasi silang", "AUC latih", "AUC uji", "PR-AUC uji", "Recall uji", "Precision uji", "F1 uji", "Balanced accuracy uji"]
        st.dataframe(t.style.format({c: (lambda v: fd(v, 3)) for c in t.columns[1:]}), hide_index=True, width="stretch")
        st.markdown('<div class="note"><b>ROC-AUC bukan persentase akurasi.</b> Nilai 0,50 setara tebakan acak dan 1,00 berarti pemisahan sempurna. '
                    'Nilai sekitar 0,68 berarti kemampuan memisahkan yang terbatas: cocok untuk menyusun prioritas pemeriksaan kelompok ulasan, bukan untuk menilai ulasan satu per satu.</div>',
                    unsafe_allow_html=True)
    g = M[M["model"] == "Gradient Boosting"]
    with st.container(key="panel_conf"):
        C = T["conf"]
        tn, fp_, fn, tp = C[0][0], C[0][1], C[1][0], C[1][1]
        prec, rec = tp / (tp + fp_), tp / (tp + fn)
        title("Seberapa sering Gradient Boosting benar menandai rating 1–3?", f"Data uji {fi(tn + fp_ + fn + tp)} ulasan · ambang 0,50 · baris = aktual, kolom = prediksi")
        if len(g):
            r = g.iloc[0]
            st.markdown(kpi_html([("ROC-AUC uji", fd(r["AUC_uji"], 3), "Gradient Boosting", NAVY), ("Recall", fp(r["Recall_uji"] * 100), "rating 1–3 yang tertangkap", NAVY),
                                  ("Precision", fp(r["Precision_uji"] * 100), "tanda model yang benar", NAVY), ("F1", fd(r["F1_uji"], 3), "ambang 0,50", NAVY)]), unsafe_allow_html=True)
        a, b = st.columns([1.1, 1], gap="medium")
        with a:
            z = np.array(C)
            rowp = z / z.sum(axis=1, keepdims=True) * 100
            txt = [[f"<b>{fi(z[i][j])}</b><br>{fd(rowp[i][j], 1)}% dari baris" for j in range(2)] for i in range(2)]
            fig = go.Figure(go.Heatmap(z=z, x=["Prediksi 4–5", "Prediksi 1–3"], y=["Aktual 4–5", "Aktual 1–3"], text=txt, texttemplate="%{text}",
                                       colorscale=[[0, "#F2F8FC"], [1, "#2F6B99"]], showscale=False, xgap=4, ygap=4,
                                       hovertemplate="%{y} · %{x}: %{z:,.0f} ulasan<extra></extra>"))
            fig.update_yaxes(autorange="reversed")
            show(style(fig, 300, False), "ch_conf")
        with b:
            st.markdown(f"**Cara membacanya**\n\n- **Dari 100 ulasan yang ditandai model, sekitar {round(prec * 100)} benar-benar memiliki rating 1–3** (precision). Sisanya salah tandai.\n"
                        f"- **Dari 100 ulasan berating 1–3, model menandai sekitar {round(rec * 100)}** (recall); sekitar {100 - round(rec * 100)} terlewat.\n"
                        f"- Model menandai {fi(tp + fp_)} ulasan; {fi(tp)} benar dan {fi(fp_)} salah tandai. Karena salah tandainya banyak, skor lebih cocok dipakai menyusun prioritas pemeriksaan kelompok ulasan.")


# ───────────────────────────── TENTANG DATA ─────────────────────────────
def page_about(T):
    H = T["head"]
    page_head("Tentang Data", "Dari mana data berasal, bagaimana disiapkan, dan apa batasnya.")
    a, b = st.columns(2, gap="medium")
    with a:
        with st.container(key="panel_src"):
            title("Dari mana datanya?")
            st.markdown(f"- **Sumber:** ulasan TripAdvisor untuk Bali, Malang, dan Yogyakarta (ditampilkan sebagai Jogja), kunjungan {H['y0']}–{MONTHS[H['m1'] - 1]} {H['y1']}.\n"
                        f"- **Penggabungan:** 9 tabel digabung menjadi satu baris per ulasan.\n"
                        f"- **Duplikat:** {fi(H['dup'])} dugaan duplikat dihapus dari {fi(H['raw'])} baris, menyisakan {fi(H['n'])} ulasan dari {fi(H['users'])} pengguna unik.\n"
                        "- **LowRating:** bernilai 1 bila Rating ≤ 3, selain itu 0.\n"
                        "- **Latih–uji model:** dipisah berdasarkan UserId agar pengguna yang sama tidak ada di kedua bagian.\n"
                        "- **Istilah:** “atraksi” di notebook berarti tempat wisata di aplikasi ini.")
            if T["dq"] is not None:
                dq = T["dq"].copy()
                dq.columns = ["Pemeriksaan", "Jumlah", "Satuan"]
                st.dataframe(dq.style.format({"Jumlah": fi}), hide_index=True, width="stretch")
    with b:
        with st.container(key="panel_lim"):
            title("Apa yang perlu diingat?")
            st.markdown("- **Ulasan bukan wisatawan.** Satu baris adalah satu ulasan dari pengguna yang menulis ulasan. Volume ulasan tidak mengukur total wisatawan.\n"
                        "- **Isi data terbatas** pada rating dan atribut kunjungan. Tidak ada teks ulasan, jadi tidak ada analisis sentimen, kutipan pengunjung, atau alasan rating rendah.\n"
                        "- **Bukan sebab-akibat.** Perbedaan antar tempat atau waktu bersifat deskriptif.\n"
                        f"- **Sampel timpang.** Bali menyumbang {fp(T['dest'].set_index('Destination').loc['Bali', 'porsi_ulasan_persen'])} ulasan; Malang hanya {fi(T['dest'].set_index('Destination').loc['Malang', 'jumlah_ulasan'])} ulasan. "
                        f"{sum(T['att']['n'] < SMALL_N)} dari {len(T['att'])} tempat memiliki kurang dari 100 ulasan.\n"
                        "- **Setelah 2019 sangat sedikit ulasan** (2020: 491, 2021: 34, 2022: 239 hanya sampai Oktober), jadi pola pasca-pandemi belum dapat disimpulkan.\n"
                        "- **Usulan tindakan** pada aplikasi ini belum diuji dan perlu divalidasi pengelola.\n"
                        "- **Pengguna unik** dihitung per destinasi dan tidak boleh dijumlahkan antardestinasi.")
    if T["kamus"] is not None:
        with st.container(key="panel_dict"):
            title("Kamus data", "Kolom pada sheet Clean_Data")
            k = T["kamus"].copy()
            k.columns = ["Kolom", "Keterangan"]
            st.dataframe(k, hide_index=True, width="stretch")
    st.markdown(f'<span class="sticker">Sumber aktif: {T["sumber"]} · {"Mode data lengkap" if T["mode"] == "penuh" else "Mode ringkasan"}</span>', unsafe_allow_html=True)


# ───────────────────────────── MAIN ─────────────────────────────
def main():
    ph = st.empty()
    ph.markdown('<div style="text-align:center;padding:90px 20px;font-family:system-ui,sans-serif;color:#102D46">'
                '<div style="font-size:1.6rem;font-weight:800">JejakWisata</div>'
                '<p>Memuat data ulasan TripAdvisor. Pemuatan pertama dapat memakan waktu hingga satu menit.</p></div>',
                unsafe_allow_html=True)
    try:
        T = get_tables()
    except Exception as e:  # tampilkan penyebab, jangan biarkan layar kosong
        ph.empty()
        st.error(f"Data gagal dimuat: {type(e).__name__}: {e}")
        st.stop()
    ph.empty()
    if T is None:
        inject_css(False)
        st.markdown('<div class="note" style="margin-top:40px"><b>Berkas data belum ditemukan.</b><br>Unggah berkas Excel hasil bagian 10 notebook '
                    '(berisi sheet <i>Clean_Data</i>) ke repository GitHub, di folder yang sama dengan app.py, lalu muat ulang aplikasi. '
                    'Alternatifnya, letakkan <i>Ringkasan_TripAdvisor.json</i> untuk Mode ringkasan.</div>', unsafe_allow_html=True)
        return
    init_state(T)
    inject_css(bool(st.session_state.reduce_motion))
    render_nav()
    {"Beranda": page_home, "Dashboard": page_dashboard, "Eksplorasi": page_explore, "Rekomendasi": page_reco,
     "Model": page_model, "Tentang Data": page_about}[st.session_state.page](T)
    render_footer(T)


main()
