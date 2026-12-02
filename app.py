from __future__ import annotations

import math
import re
from datetime import date, datetime, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
import streamlit.components.v1 as components

# ============================================================
# VIDENICHI MOON PHASE — Observatory / Data Science Edition
# Put app.py and dataset_moon_phase.xlsx in the same repository folder.
# ============================================================

st.set_page_config(
    page_title="VIDENICHI — Lunar Observatory",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).parent
DATA_FILE = BASE_DIR / "dataset_moon_phase.xlsx"

# ---------- Visual system ----------
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=DM+Sans:wght@300;400;500;600;700&family=Playfair+Display:ital,wght@0,400;0,500;0,600;1,400&display=swap');
    :root { --paper:#f1efe9; --ink:#201d27; --muted:#77717d; --line:#d9d4dc; --violet:#79658f; --night:#11101a; }
    html, body, [class*="css"] { font-family:'DM Sans',sans-serif; }
    .stApp { background:var(--paper); color:var(--ink); }
    [data-testid="stHeader"] { background:transparent; }
    [data-testid="stToolbar"], #MainMenu, footer { visibility:hidden; }
    .block-container { max-width:1440px; padding-top:1.2rem; padding-bottom:4rem; }
    h1,h2,h3 { font-family:'Playfair Display',serif !important; letter-spacing:-.035em; }
    .eyebrow { font:11px 'DM Mono',monospace; letter-spacing:.16em; text-transform:uppercase; color:#857b8d; }
    .hero { position:relative; overflow:hidden; border-radius:26px; background:radial-gradient(circle at 75% 48%,#57466e 0%,#252033 29%,#15131e 65%,#100f17 100%); color:#f7f4f1; padding:clamp(28px,5vw,72px); min-height:440px; }
    .hero h1 { color:#fff; font-size:clamp(48px,7vw,92px); line-height:.98; max-width:720px; margin:18px 0; }
    .hero p { color:#d2cbd9; max-width:520px; line-height:1.8; font-size:15px; }
    .hero-meta { display:flex; gap:24px; flex-wrap:wrap; margin-top:36px; color:#c4bacd; font:11px 'DM Mono',monospace; letter-spacing:.08em; }
    .section-kicker { font:11px 'DM Mono',monospace; color:#8a7a99; letter-spacing:.16em; text-transform:uppercase; margin-bottom:10px; }
    .section-title { font:clamp(32px,4vw,54px) 'Playfair Display',serif; color:#25212b; line-height:1.05; margin:0 0 12px; }
    .section-copy { color:#77717d; max-width:720px; line-height:1.8; }
    .metric { background:#faf9f6; border:1px solid #ded9df; border-radius:18px; padding:20px 22px; min-height:120px; }
    .metric-label { color:#817a86; font:10px 'DM Mono',monospace; letter-spacing:.13em; text-transform:uppercase; }
    .metric-value { color:#25212b; font:32px 'Playfair Display',serif; margin-top:12px; }
    .metric-note { color:#928b96; font-size:11px; margin-top:3px; }
    .panel { background:#faf9f6; border:1px solid #ded9df; border-radius:20px; padding:22px; }
    .dark-panel { background:#171520; color:#f7f4f1; border-radius:22px; padding:24px; }
    .phase-chip { display:inline-block; border:1px solid #c9bfd1; color:#665477; padding:7px 12px; border-radius:100px; font:10px 'DM Mono',monospace; letter-spacing:.08em; }
    div[data-testid="stTabs"] button { font-family:'DM Mono',monospace; font-size:11px; }
    div[data-testid="stTabs"] button[aria-selected="true"] { color:#705b86; border-color:#705b86; }
    div[data-testid="stButton"] button { border-radius:100px; border:1px solid #766487; background:#766487; color:white; padding:.55rem 1.1rem; }
    div[data-testid="stButton"] button:hover { background:#5f4d70; border-color:#5f4d70; color:white; }
    div[data-testid="stDownloadButton"] button { border-radius:100px; }
    .small-note { color:#817a86; font-size:12px; line-height:1.7; }
    .flow-step { background:#faf9f6; border:1px solid #ddd7e0; border-radius:14px; padding:14px 16px; text-align:center; }
    .flow-step b { display:block; color:#2a2530; font:14px 'DM Sans',sans-serif; }
    .flow-step span { color:#837b89; font-size:11px; }
    .footer { border-top:1px solid #d9d4dc; margin-top:48px; padding-top:20px; color:#8a8390; font:10px 'DM Mono',monospace; letter-spacing:.08em; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------- Data utilities ----------
def norm(s: object) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(s).strip().lower()).strip()

def find_col(columns, keys):
    for c in columns:
        n = norm(c)
        if any(k in n for k in keys):
            return c
    return None

def to_numeric(series):
    return pd.to_numeric(
        series.astype(str).str.replace("%", "", regex=False).str.replace(",", ".", regex=False),
        errors="coerce",
    )

def load_workbook(path: Path):
    if not path.exists():
        return pd.DataFrame(), "File dataset_moon_phase.xlsx belum ditemukan."
    try:
        sheets = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    except Exception as exc:
        return pd.DataFrame(), f"Gagal membaca Excel: {exc}"

    pieces = []
    for sheet_name, frame in sheets.items():
        if frame is None or frame.empty:
            continue
        date_col = find_col(frame.columns, ["tanggal", "date", "datetime", "time", "epoch"])
        if date_col is None:
            continue
        phase_col = find_col(frame.columns, ["fase bulan", "moon phase", "phase", "fase"])
        illum_col = find_col(frame.columns, ["iluminasi", "illumination", "illuminated", "illum", "fraction"])
        dist_col = find_col(frame.columns, ["jarak bulan", "moon distance", "distance", "range"])
        angle_col = find_col(frame.columns, ["phase angle", "sudut fase", "elongation"])
        temp = pd.DataFrame()
        temp["date"] = pd.to_datetime(frame[date_col], errors="coerce", dayfirst=True).dt.normalize()
        if phase_col is not None:
            temp["phase"] = frame[phase_col].astype("string").str.strip()
        if illum_col is not None:
            temp["illumination"] = to_numeric(frame[illum_col])
        if dist_col is not None:
            temp["distance"] = to_numeric(frame[dist_col])
        if angle_col is not None:
            temp["phase_angle"] = to_numeric(frame[angle_col])
        temp = temp.dropna(subset=["date"])
        if not temp.empty:
            pieces.append(temp)

    if not pieces:
        return pd.DataFrame(), "Kolom tanggal tidak ditemukan pada sheet Excel."

    # Merge separate workbook sheets by date (Moon data, processed data, etc.)
    data = pieces[0]
    for part in pieces[1:]:
        data = data.merge(part, on="date", how="outer", suffixes=("", "_extra"))
        for col in ["phase", "illumination", "distance", "phase_angle"]:
            extra = f"{col}_extra"
            if extra in data.columns:
                if col not in data.columns:
                    data[col] = data[extra]
                else:
                    data[col] = data[col].combine_first(data[extra])
                data.drop(columns=[extra], inplace=True)
    data = data.sort_values("date").drop_duplicates("date").reset_index(drop=True)

    if "illumination" in data and data["illumination"].dropna().max() <= 1.01:
        data["illumination"] = data["illumination"] * 100

    if "phase" not in data:
        data["phase"] = pd.NA
    if "illumination" not in data:
        data["illumination"] = np.nan
    if "distance" not in data:
        data["distance"] = np.nan

    data["phase"] = data["phase"].astype("string").str.strip()
    data.loc[data["phase"].isin(["", "nan", "None", "<NA>"]), "phase"] = pd.NA
    data["phase"] = data["phase"].fillna(
        data["illumination"].apply(phase_from_illumination)
    )
    data["illumination"] = pd.to_numeric(data["illumination"], errors="coerce").clip(0, 100)
    data["distance"] = pd.to_numeric(data["distance"], errors="coerce")
    return data, f"Dataset terbaca: {len(data):,} tanggal dari {data['date'].min():%d %b %Y} sampai {data['date'].max():%d %b %Y}."

def phase_from_illumination(value):
    if pd.isna(value):
        return "Tidak diketahui"
    # Illumination alone cannot distinguish waxing from waning; this is a descriptive fallback only.
    v = float(value)
    if v < 1.5: return "New Moon"
    if v < 48: return "Crescent"
    if v <= 52: return "Quarter"
    if v < 98.5: return "Gibbous"
    return "Full Moon"

def phase_label(value):
    s = norm(value)
    if "new" in s or "bulan baru" in s: return "New Moon"
    if "waxing crescent" in s or "sabit muda" in s: return "Waxing Crescent"
    if "first quarter" in s or "perbani awal" in s: return "First Quarter"
    if "waxing gibbous" in s or "cembung awal" in s: return "Waxing Gibbous"
    if "full" in s or "purnama" in s: return "Full Moon"
    if "waning gibbous" in s or "cembung akhir" in s: return "Waning Gibbous"
    if "last quarter" in s or "third quarter" in s or "perbani akhir" in s: return "Last Quarter"
    if "waning crescent" in s or "sabit tua" in s: return "Waning Crescent"
    return str(value) if pd.notna(value) else "Tidak diketahui"

PHASES = ["New Moon", "Waxing Crescent", "First Quarter", "Waxing Gibbous",
          "Full Moon", "Waning Gibbous", "Last Quarter", "Waning Crescent"]

def add_features(frame):
    d = frame.copy()
    elapsed = (d["date"] - pd.Timestamp("2000-01-06 18:14")).dt.total_seconds() / 86400
    cycle = (elapsed % 29.530588853) / 29.530588853
    d["cycle_sin"] = np.sin(2 * np.pi * cycle)
    d["cycle_cos"] = np.cos(2 * np.pi * cycle)
    d["year_sin"] = np.sin(2 * np.pi * d["date"].dt.dayofyear / 365.2425)
    d["year_cos"] = np.cos(2 * np.pi * d["date"].dt.dayofyear / 365.2425)
    d["days_from_epoch"] = elapsed
    d["month"] = d["date"].dt.month
    return d

# ---------- Load data ----------
@st.cache_data(show_spinner=False)
def cached_data(path_str, modified):
    return load_workbook(Path(path_str))

df, data_status = cached_data(str(DATA_FILE), DATA_FILE.stat().st_mtime if DATA_FILE.exists() else 0)
if not df.empty:
    df["phase_clean"] = df["phase"].apply(phase_label)

# ---------- Header / navigation ----------
st.markdown(
    """
    <div style="display:flex;justify-content:space-between;align-items:center;padding:8px 2px 22px;border-bottom:1px solid #d9d4dc;margin-bottom:24px">
      <div style="font:12px 'DM Mono',monospace;letter-spacing:.16em;color:#40384b">VIDENICHI <span style="color:#9a8ba8">/ MOON PHASE</span></div>
      <div style="font:10px 'DM Mono',monospace;letter-spacing:.12em;color:#827b88">LUNAR OBSERVATORY · 2026</div>
    </div>
    """,
    unsafe_allow_html=True,
)
pages = [
    "Observatory", "Lunar Tracker", "Moon Phases", "Lunar Prediction",
    "Phase Classification", "Lunar Calendar", "Data Laboratory",
    "Science & Method", "Our Team",
]
page = st.radio("Navigation", pages, horizontal=True, label_visibility="collapsed")

# ---------- 3D Moon hero ----------
def moon_scene(height=430):
    html = """
    <div id="moon-stage" style="height:430px;width:100%;border-radius:22px;overflow:hidden;background:radial-gradient(circle at 50% 48%,#29243b,#12111b 68%);position:relative">
      <div style="position:absolute;z-index:2;left:22px;bottom:18px;color:#c9c0d1;font:10px monospace;letter-spacing:.14em">LUNAR BODY / LIVE ROTATION</div>
      <div style="position:absolute;z-index:2;right:22px;top:18px;color:#a99bb7;font:10px monospace">3D OBSERVATORY</div>
      <canvas id="moon-canvas" style="width:100%;height:100%;display:block"></canvas>
    </div>
    <script type="module">
      import * as THREE from 'https://cdn.jsdelivr.net/npm/three@0.160.0/build/three.module.js';
      const host=document.getElementById('moon-stage'), canvas=document.getElementById('moon-canvas');
      const scene=new THREE.Scene();
      const camera=new THREE.PerspectiveCamera(36,host.clientWidth/host.clientHeight,.1,100);
      camera.position.set(0,0,5.4);
      const renderer=new THREE.WebGLRenderer({canvas,antialias:true,alpha:true});
      renderer.setPixelRatio(Math.min(devicePixelRatio,2));
      renderer.setSize(host.clientWidth,host.clientHeight);
      renderer.outputColorSpace=THREE.SRGBColorSpace;
      const sphere=new THREE.Mesh(new THREE.SphereGeometry(1.35,96,96),new THREE.MeshStandardMaterial({color:0xb7b4b5,roughness:1}));
      scene.add(sphere);
      const loader=new THREE.TextureLoader();
      loader.load('https://threejs.org/examples/textures/planets/moon_1024.jpg',t=>{t.colorSpace=THREE.SRGBColorSpace;sphere.material.map=t;sphere.material.needsUpdate=true;});
      const key=new THREE.DirectionalLight(0xfff1dc,3.0);key.position.set(-3,1.5,4);scene.add(key);
      const fill=new THREE.AmbientLight(0x77718c,.42);scene.add(fill);
      const stars=new THREE.BufferGeometry(), pts=[];
      for(let i=0;i<900;i++){const r=8+Math.random()*18,a=Math.random()*Math.PI*2,b=Math.acos(2*Math.random()-1);pts.push(r*Math.sin(b)*Math.cos(a),r*Math.sin(b)*Math.sin(a),r*Math.cos(b));}
      stars.setAttribute('position',new THREE.Float32BufferAttribute(pts,3));
      scene.add(new THREE.Points(stars,new THREE.PointsMaterial({color:0xe9e3f0,size:.025,transparent:true,opacity:.8})));
      let down=false,last=0;
      host.addEventListener('pointerdown',e=>{down=true;last=e.clientX;});
      window.addEventListener('pointerup',()=>down=false);
      host.addEventListener('pointermove',e=>{if(down){sphere.rotation.y+=(e.clientX-last)*.008;last=e.clientX;}});
      function resize(){renderer.setSize(host.clientWidth,host.clientHeight);camera.aspect=host.clientWidth/host.clientHeight;camera.updateProjectionMatrix();}
      new ResizeObserver(resize).observe(host);
      function animate(){requestAnimationFrame(animate);if(!down)sphere.rotation.y+=.0018;renderer.render(scene,camera);}
      animate();
    </script>
    """
    components.html(html, height=height, scrolling=False)

def section(kicker, title, copy=""):
    st.markdown(f'<div class="section-kicker">{kicker}</div><div class="section-title">{title}</div><div class="section-copy">{copy}</div>', unsafe_allow_html=True)

def metric(label, value, note=""):
    st.markdown(f'<div class="metric"><div class="metric-label">{label}</div><div class="metric-value">{value}</div><div class="metric-note">{note}</div></div>', unsafe_allow_html=True)

def plot_theme(fig, height=360):
    fig.update_layout(
        height=height, paper_bgcolor="#faf9f6", plot_bgcolor="#faf9f6",
        font=dict(family="DM Sans", color="#514b58"),
        margin=dict(l=18,r=18,t=35,b=18),
        xaxis=dict(showgrid=False, zeroline=False),
        yaxis=dict(gridcolor="#e7e2e8", zeroline=False),
    )
    return fig

# ---------- ML model ----------
@st.cache_resource(show_spinner=False)
def train_models(frame_key, payload):
    from sklearn.ensemble import RandomForestClassifier, RandomForestRegressor
    from sklearn.metrics import accuracy_score, mean_absolute_error, mean_squared_error, confusion_matrix
    from sklearn.model_selection import train_test_split

    raw = pd.DataFrame(payload)
    raw["date"] = pd.to_datetime(raw["date"])
    raw = raw.dropna(subset=["date"])
    feat = add_features(raw)
    features = ["cycle_sin", "cycle_cos", "year_sin", "year_cos", "days_from_epoch", "month"]
    outputs = {}

    reg = feat.dropna(subset=["illumination"])
    if len(reg) >= 30:
        X, y = reg[features], reg["illumination"].astype(float)
        cut = max(1, int(len(reg) * .8))
        X_train, X_test, y_train, y_test = X.iloc[:cut], X.iloc[cut:], y.iloc[:cut], y.iloc[cut:]
        model = RandomForestRegressor(n_estimators=220, min_samples_leaf=2, random_state=42)
        model.fit(X_train, y_train)
        pred = model.predict(X_test) if len(X_test) else np.array([])
        outputs["regression"] = {
            "model": model,
            "mae": float(mean_absolute_error(y_test, pred)) if len(pred) else None,
            "rmse": float(np.sqrt(mean_squared_error(y_test, pred))) if len(pred) else None,
            "n": len(reg),
        }

    cls = feat.dropna(subset=["phase"])
    cls["phase_target"] = cls["phase"].apply(phase_label)
    cls = cls[cls["phase_target"].isin(PHASES)]
    if len(cls) >= 40 and cls["phase_target"].nunique() >= 2:
        X, y = cls[features], cls["phase_target"]
        cut = max(1, int(len(cls) * .8))
        X_train, X_test, y_train, y_test = X.iloc[:cut], X.iloc[cut:], y.iloc[:cut], y.iloc[cut:]
        model = RandomForestClassifier(n_estimators=240, min_samples_leaf=2, class_weight="balanced", random_state=42)
        model.fit(X_train, y_train)
        pred = model.predict(X_test) if len(X_test) else np.array([])
        outputs["classification"] = {
            "model": model,
            "accuracy": float(accuracy_score(y_test, pred)) if len(pred) else None,
            "labels": list(model.classes_),
            "confusion": confusion_matrix(y_test, pred, labels=list(model.classes_)).tolist() if len(pred) else [],
            "n": len(cls),
        }
    return outputs

def model_inputs(target_date):
    row = pd.DataFrame({"date":[pd.Timestamp(target_date)]})
    return add_features(row)[["cycle_sin","cycle_cos","year_sin","year_cos","days_from_epoch","month"]]

def get_models():
    if df.empty:
        return {}
    payload = df[["date","phase","illumination"]].copy()
    payload["date"] = payload["date"].dt.strftime("%Y-%m-%d")
    return train_models(str(len(payload)) + str(payload["date"].iloc[-1]), payload.to_dict("records"))

# ---------- Pages ----------
if page == "Observatory":
    st.markdown(
        """
        <div class="hero">
          <div class="eyebrow" style="color:#b7a8c5">A STUDY OF OUR CLOSEST CELESTIAL NEIGHBOUR</div>
          <h1>The Moon,<br><i>in motion.</i></h1>
          <p>Explore lunar phases, illumination, orbital patterns, and data-driven predictions through an interactive observatory.</p>
          <div class="hero-meta"><span>01 — OBSERVE</span><span>02 — UNDERSTAND</span><span>03 — PREDICT</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.write("")
    c1,c2 = st.columns([1.05, .95], gap="large")
    with c1:
        moon_scene()
    with c2:
        section("CURRENT OBSERVATION", "A changing celestial rhythm", "The lunar cycle is a continuous relationship between sunlight, the Moon, and the observer on Earth.")
        st.markdown('<span class="phase-chip">HISTORICAL DATA + MODEL-BASED ESTIMATES</span>', unsafe_allow_html=True)
        st.write("")
        if not df.empty:
            latest = df.dropna(subset=["date"]).iloc[-1]
            st.markdown(f"**Latest dataset record**  \n{latest['date']:%d %B %Y} · {latest['phase_clean']}")
            st.write(f"Illumination: **{latest['illumination']:.2f}%**" if pd.notna(latest["illumination"]) else "Illumination: —")
            st.write(f"Earth–Moon distance: **{latest['distance']:,.0f} km**" if pd.notna(latest["distance"]) else "Earth–Moon distance: —")
        else:
            st.warning(data_status)
    st.write("")
    section("THE ARCHIVE AT A GLANCE", "A record of lunar behaviour", "Summary statistics are calculated from the workbook available in this project.")
    if not df.empty:
        a,b,c,d = st.columns(4)
        with a: metric("RECORDS", f"{len(df):,}", "daily observations")
        with b: metric("MEAN ILLUMINATION", f"{df['illumination'].mean():.1f}%" if df["illumination"].notna().any() else "—", "available records")
        with c: metric("MEAN DISTANCE", f"{df['distance'].mean():,.0f} km" if df["distance"].notna().any() else "—", "Earth to Moon")
        with d: metric("DATE COVERAGE", f"{df['date'].min():%Y}–{df['date'].max():%Y}", "dataset period")
    else:
        st.info(data_status)

elif page == "Lunar Tracker":
    section("01 / OBSERVATION", "Lunar tracker", "Explore the most recent record available in the workbook, or request an observation from NASA JPL Horizons.")
    today = date.today()
    if st.button("Request current observation from NASA JPL Horizons"):
        with st.spinner("Menghubungi NASA JPL Horizons..."):
            try:
                params = {
                    "format":"json", "COMMAND":"'301'", "CENTER":"'500@399'",
                    "EPHEM_TYPE":"'OBSERVER'", "START_TIME":f"'{today.isoformat()}'",
                    "STOP_TIME":f"'{(today + timedelta(days=1)).isoformat()}'",
                    "STEP_SIZE":"'1 d'", "QUANTITIES":"'10,23,24,29'",
                }
                response = requests.get("https://ssd.jpl.nasa.gov/api/horizons.api", params=params, timeout=25)
                response.raise_for_status()
                payload = response.json()
                result = payload.get("result","")
                match = re.search(r"\$\$SOE(.*?)\$\$EOE", result, re.S)
                if match:
                    st.success("Respons observasi JPL diterima. Detail mentah tersedia di bawah.")
                    st.code(match.group(1).strip())
                    st.caption("Kolom hasil bergantung pada format ephemeris yang dikembalikan JPL. Periksa header tabel pada respons mentah sebelum menggunakannya sebagai angka final.")
                else:
                    st.warning("JPL merespons, tetapi baris data tidak ditemukan. Respons:")
                    st.code(result[:5000])
            except Exception as exc:
                st.error(f"Observasi JPL belum berhasil diambil: {exc}")
    st.caption("Permintaan ini mengambil keluaran ephemeris observer dari JPL Horizons. Jika API tidak dapat diakses dari server Streamlit, gunakan arsip dataset.")
    if not df.empty:
        chart = df.dropna(subset=["illumination"])
        if not chart.empty:
            fig = px.line(chart, x="date", y="illumination", title="Illumination across the archive")
            fig.update_traces(line_color="#806b98", line_width=2)
            fig.update_yaxes(title="Illumination (%)", range=[0,100])
            st.plotly_chart(plot_theme(fig), use_container_width=True)
        st.dataframe(df.tail(20).sort_values("date", ascending=False), use_container_width=True, hide_index=True)
    else:
        st.warning(data_status)

elif page == "Moon Phases":
    section("02 / LUNAR CYCLE", "Eight faces of the Moon", "The visible illuminated portion changes as the Moon travels around Earth. Select a phase to explore its place in the cycle.")
    phase_descriptions = {
        "New Moon":"The illuminated side faces away from Earth. The Moon is difficult to see in the night sky.",
        "Waxing Crescent":"A thin crescent becomes visible after the New Moon.",
        "First Quarter":"About half of the visible lunar disk is illuminated; the Moon is waxing.",
        "Waxing Gibbous":"More than half of the visible disk is illuminated, growing toward Full Moon.",
        "Full Moon":"The Earth-facing side of the Moon appears almost fully illuminated.",
        "Waning Gibbous":"The illuminated portion begins to decrease after Full Moon.",
        "Last Quarter":"About half of the visible disk is illuminated as the Moon wanes.",
        "Waning Crescent":"A thin crescent remains before the next New Moon.",
    }
    selected = st.selectbox("Choose a lunar phase", PHASES)
    left,right = st.columns([.8,1.2], gap="large")
    with left:
        st.markdown(f'<div class="dark-panel"><div class="eyebrow">PHASE STUDY</div><div style="font:36px Playfair Display;margin:18px 0">{selected}</div><div style="color:#c8bfce;line-height:1.8">{phase_descriptions[selected]}</div></div>', unsafe_allow_html=True)
    with right:
        st.image("https://science.nasa.gov/wp-content/uploads/2023/07/moon-phases-illustration.jpg", caption="Illustration of the lunar phase cycle (NASA)", use_container_width=True)

elif page == "Lunar Prediction":
    section("03 / PREDICTIVE MODELLING", "Lunar prediction", "Choose a date to estimate lunar illumination and phase using a model trained on the historical dataset.")
    models = get_models()
    target = st.date_input("Prediction date", value=date.today() + timedelta(days=1), min_value=date(2000,1,1), max_value=date(2100,12,31))
    if "regression" in models:
        reg = models["regression"]
        pred_illum = float(np.clip(reg["model"].predict(model_inputs(target))[0],0,100))
        st.markdown('<div class="panel">', unsafe_allow_html=True)
        x,y,z = st.columns(3)
        with x: metric("PREDICTED ILLUMINATION", f"{pred_illum:.2f}%", "model estimate")
        with y: metric("MODEL MAE", f"{reg['mae']:.2f}%" if reg["mae"] is not None else "—", "chronological test split")
        with z: metric("MODEL RMSE", f"{reg['rmse']:.2f}%" if reg["rmse"] is not None else "—", "chronological test split")
        st.markdown('</div>', unsafe_allow_html=True)
        st.progress(pred_illum/100)
        st.caption("Angka ini adalah estimasi model statistik, bukan hasil pengamatan langsung. Akurasi dipengaruhi cakupan dan kualitas dataset.")
    else:
        st.warning("Model regresi belum dapat dilatih. Pastikan dataset memiliki minimal 30 baris dengan nilai iluminasi.")
    if "classification" in models:
        predicted_phase = models["classification"]["model"].predict(model_inputs(target))[0]
        st.markdown(f'<div class="dark-panel"><div class="eyebrow">ESTIMATED LUNAR PHASE</div><div style="font:36px Playfair Display;margin:12px 0">{predicted_phase}</div><div style="color:#c9c0d1">Hasil klasifikasi otomatis untuk {target:%d %B %Y}</div></div>', unsafe_allow_html=True)
    else:
        st.warning("Model klasifikasi belum dapat dilatih. Dataset memerlukan label fase yang cukup dan bervariasi.")
    st.info("Model menggunakan fitur siklus sinodis dan kalender. Untuk penelitian, bandingkan hasil prediksi dengan data ephemeris independen dan laporkan keterbatasannya.")

elif page == "Phase Classification":
    section("04 / AUTOMATIC CLASSIFICATION", "Phase classification", "The classification model learns phase labels from the historical observations and assigns a phase category to a selected date.")
    models = get_models()
    if "classification" in models:
        cl = models["classification"]
        target = st.date_input("Date to classify", value=date.today(), key="class_date")
        prediction = cl["model"].predict(model_inputs(target))[0]
        probs = cl["model"].predict_proba(model_inputs(target))[0]
        a,b = st.columns([1,1], gap="large")
        with a:
            st.markdown(f'<div class="dark-panel"><div class="eyebrow">CLASSIFICATION RESULT</div><div style="font:36px Playfair Display;margin:15px 0">{prediction}</div><div style="color:#c9c0d1">{target:%d %B %Y}</div></div>', unsafe_allow_html=True)
            metric("TEST ACCURACY", f"{cl['accuracy']*100:.1f}%" if cl["accuracy"] is not None else "—", "chronological holdout")
        with b:
            prob_df = pd.DataFrame({"Phase":cl["labels"],"Probability":probs}).sort_values("Probability")
            fig = px.bar(prob_df, x="Probability", y="Phase", orientation="h", title="Model class probabilities")
            fig.update_traces(marker_color="#806b98")
            st.plotly_chart(plot_theme(fig, 340), use_container_width=True)
    else:
        st.warning("Model klasifikasi belum tersedia. Pastikan kolom fase berisi label yang konsisten dan memiliki setidaknya dua kategori fase.")
    st.caption("Klasifikasi ini adalah keluaran model yang dilatih dari label dataset. Kategori yang tidak muncul atau terlalu sedikit pada data pelatihan mungkin tidak dapat dikenali dengan baik.")

elif page == "Lunar Calendar":
    section("05 / CALENDAR", "The lunar calendar", "Select a date to inspect the closest record stored in the project archive. Dates outside the archive are not silently presented as observations.")
    if not df.empty:
        chosen = st.date_input("Choose a date", value=df["date"].max().date(), min_value=df["date"].min().date(), max_value=df["date"].max().date())
        row = df.iloc[(df["date"] - pd.Timestamp(chosen)).abs().argsort()[:1]].iloc[0]
        a,b,c = st.columns(3)
        with a: metric("PHASE", row["phase_clean"], f"{row['date']:%d %B %Y}")
        with b: metric("ILLUMINATION", f"{row['illumination']:.2f}%" if pd.notna(row["illumination"]) else "—", "archive observation")
        with c: metric("DISTANCE", f"{row['distance']:,.0f} km" if pd.notna(row["distance"]) else "—", "Earth–Moon")
        st.caption("Jika tanggal yang dipilih tidak tersedia persis, nilai yang ditampilkan berasal dari tanggal arsip terdekat.")
    else:
        st.warning(data_status)

elif page == "Data Laboratory":
    section("06 / DATA LABORATORY", "Read the lunar archive", "Explore the observations, compare variables, and download the processed table used by this website.")
    if not df.empty:
        c1,c2 = st.columns(2)
        with c1:
            variable = st.selectbox("Variable", ["illumination","distance"])
        with c2:
            st.write("")
            st.write("")
            st.caption("Data bersumber dari workbook proyek.")
        available = df.dropna(subset=[variable])
        if not available.empty:
            fig = px.scatter(available, x="date", y=variable, color="phase_clean", title=f"{variable.title()} over time", opacity=.75)
            st.plotly_chart(plot_theme(fig, 420), use_container_width=True)
        st.dataframe(df, use_container_width=True, hide_index=True)
        csv = df.to_csv(index=False).encode("utf-8")
        st.download_button("Download processed dataset (CSV)", csv, "videnichi_lunar_archive.csv", "text/csv")
    else:
        st.warning(data_status)

elif page == "Science & Method":
    section("07 / PROJECT METHOD", "From observation to insight", "The workflow below describes how the project prepares astronomical data, trains predictive models, and evaluates the results.")
    steps = [
        ("01","DATA COLLECTION","NASA JPL Horizons and historical workbook"),
        ("02","DATA PREPROCESSING","Cleaning, date alignment, missing-value checks"),
        ("03","FEATURE ENGINEERING","Sinodic-cycle and calendar features"),
        ("04","DATASET SPLITTING","Chronological training and testing sets"),
        ("05","MODEL DEVELOPMENT","Regression and phase classification"),
        ("06","MODEL EVALUATION","MAE, RMSE, accuracy and error analysis"),
        ("07","VISUALIZATION","Charts, prediction results and archive"),
    ]
    for i,(num,title,desc) in enumerate(steps):
        st.markdown(f'<div class="flow-step"><span>{num} / WORKFLOW</span><b>{title}</b><span>{desc}</span></div>', unsafe_allow_html=True)
        if i < len(steps)-1:
            st.markdown('<div style="text-align:center;color:#998da5;padding:4px">↓</div>', unsafe_allow_html=True)
    st.write("")
    st.markdown("**Methods and limitations**")
    st.markdown("""
    - Historical records are read from `dataset_moon_phase.xlsx`.
    - The prediction model uses a chronological 80:20 split to reduce temporal leakage.
    - Regression estimates illumination; classification predicts one of the phase labels available in the training data.
    - Model performance must be reported from the test set. A high score on one dataset does not guarantee generalization to all dates.
    - NASA JPL Horizons is used as an external ephemeris source. API output should be validated before being treated as a measured observation.
    """)
    st.markdown("**Data source:** NASA/JPL Solar System Dynamics — Horizons system.")

elif page == "Our Team":
    section("08 / THE PEOPLE", "A study made together", "VIDENICHI MOON PHASE is a collaborative project about observing and understanding the lunar cycle.")
    st.markdown('<div class="dark-panel"><div class="eyebrow">OUR TEAM</div><div style="font:32px Playfair Display;margin:14px 0">The minds behind the archive.</div><div style="color:#c9c0d1;line-height:1.8">Tambahkan nama anggota kelompok, pembagian tugas, dan identitas kelas pada bagian ini.</div></div>', unsafe_allow_html=True)
    st.caption("Edit bagian Our Team di app.py untuk memasukkan nama dan peran anggota kelompok.")

st.markdown('<div class="footer">VIDENICHI MOON PHASE · LUNAR OBSERVATORY · BUILT FOR EXPLORATION</div>', unsafe_allow_html=True)
