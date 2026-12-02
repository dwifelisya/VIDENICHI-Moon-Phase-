from __future__ import annotations

import json
from pathlib import Path
from datetime import date, timedelta

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

# VIDENICHI — Lunar Data Research Platform
# Keep app.py and dataset_moon_phase.xlsx in the same GitHub repository folder.

st.set_page_config(
    page_title="VIDENICHI — Lunar Data Research",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).parent
DATA_FILE = BASE_DIR / "dataset_moon_phase.xlsx"

# -------------------- DATA LOADING --------------------
def find_column(columns, keywords):
    for column in columns:
        name = str(column).strip().lower().replace("_", " ").replace("-", " ")
        if any(word in name for word in keywords):
            return column
    return None


def numeric(series):
    return pd.to_numeric(
        series.astype(str)
        .str.replace("%", "", regex=False)
        .str.replace(",", ".", regex=False),
        errors="coerce",
    )


@st.cache_data(show_spinner=False)
def load_lunar_workbook(path_string: str, modified_time: float):
    path = Path(path_string)
    if not path.exists():
        return pd.DataFrame(), "File dataset_moon_phase.xlsx tidak ditemukan."

    try:
        sheets = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    except Exception as exc:
        return pd.DataFrame(), f"Excel gagal dibaca: {exc}"

    # Read the actual source sheets and retain their separate variables.
    frames = {}
    for sheet_name, frame in sheets.items():
        if frame is None or frame.empty:
            continue
        date_col = find_column(frame.columns, ["tanggal", "date", "datetime", "time"])
        if date_col is None:
            continue

        temp = pd.DataFrame()
        temp["date"] = pd.to_datetime(frame[date_col], errors="coerce").dt.normalize()

        if sheet_name.strip().lower() == "data bulan":
            for key, words in {
                "moon_x": ["x km", "x"],
                "moon_y": ["y km", "y"],
                "moon_z": ["z km", "z"],
                "moon_distance": ["jarak km", "jarak"],
            }.items():
                col = find_column(frame.columns, words)
                if col is not None:
                    temp[key] = numeric(frame[col])

        elif sheet_name.strip().lower() == "data matahari":
            for key, words in {
                "sun_x": ["x km", "x"],
                "sun_y": ["y km", "y"],
                "sun_z": ["z km", "z"],
                "sun_distance": ["jarak km", "jarak"],
            }.items():
                col = find_column(frame.columns, words)
                if col is not None:
                    temp[key] = numeric(frame[col])

        elif sheet_name.strip().lower() == "data hasil pengolahan":
            for key, words in {
                "phase_angle": ["sudut fase bulan", "phase angle", "sudut fase"],
                "illumination": ["iluminasi", "illumination"],
                "phase": ["fase bulan", "moon phase"],
                "moon_distance_processed": ["jarak bulan", "moon distance"],
            }.items():
                col = find_column(frame.columns, words)
                if col is not None:
                    if key == "phase":
                        temp[key] = frame[col].astype("string").str.strip()
                    else:
                        temp[key] = numeric(frame[col])

        temp = temp.dropna(subset=["date"])
        if not temp.empty:
            frames[sheet_name.strip().lower()] = temp

    if "data hasil pengolahan" not in frames:
        return pd.DataFrame(), "Sheet 'Data Hasil Pengolahan' tidak ditemukan atau tidak memiliki kolom tanggal."

    data = frames["data hasil pengolahan"].copy()
    for name in ["data bulan", "data matahari"]:
        if name in frames:
            data = data.merge(frames[name], on="date", how="left", suffixes=("", "_duplicate"))

    if "moon_distance" not in data and "moon_distance_processed" in data:
        data["moon_distance"] = data["moon_distance_processed"]
    elif "moon_distance" in data and "moon_distance_processed" in data:
        data["moon_distance"] = data["moon_distance"].combine_first(data["moon_distance_processed"])

    data = data.drop(columns=["moon_distance_processed"], errors="ignore")
    data = data.sort_values("date").drop_duplicates("date").reset_index(drop=True)

    if "illumination" in data and data["illumination"].dropna().max() <= 1.01:
        data["illumination"] = data["illumination"] * 100

    for col in ["moon_x", "moon_y", "moon_z", "moon_distance",
                "sun_x", "sun_y", "sun_z", "sun_distance",
                "phase_angle", "illumination"]:
        if col not in data:
            data[col] = np.nan

    data["illumination"] = data["illumination"].clip(0, 100)
    data["phase"] = data["phase"].astype("string").str.strip()
    data.loc[data["phase"].isin(["", "nan", "None", "<NA>"]), "phase"] = pd.NA
    data["phase"] = data["phase"].fillna("Unknown")

    status = (
        f"{len(data):,} catatan · {data['date'].min():%d %b %Y} — "
        f"{data['date'].max():%d %b %Y} · NASA JPL Horizons (sesuai dokumentasi workbook)"
    )
    return data, status


modified = DATA_FILE.stat().st_mtime if DATA_FILE.exists() else 0
df, data_status = load_lunar_workbook(str(DATA_FILE), modified)

# Preserve the workbook's own Analisis and Sumber Data dan Metode sheets too.
workbook_summary = []
workbook_method = []
if DATA_FILE.exists():
    try:
        summary_sheet = pd.read_excel(DATA_FILE, sheet_name="Analisis", engine="openpyxl")
        workbook_summary = summary_sheet.dropna(how="all").fillna("").to_dict(orient="records")
    except Exception:
        workbook_summary = []
    try:
        method_sheet = pd.read_excel(DATA_FILE, sheet_name="Sumber Data dan Metode", engine="openpyxl")
        workbook_method = method_sheet.dropna(how="all").fillna("").to_dict(orient="records")
    except Exception:
        workbook_method = []

# -------------------- MACHINE LEARNING --------------------
def canonical_phase(value):
    s = str(value).strip().lower()
    mapping = {
        "new moon": "New Moon",
        "waxing crescent": "Waxing Crescent",
        "first quarter": "First Quarter",
        "waxing gibbous": "Waxing Gibbous",
        "full moon": "Full Moon",
        "waning gibbous": "Waning Gibbous",
        "last quarter": "Last Quarter",
        "third quarter": "Last Quarter",
        "waning crescent": "Waning Crescent",
    }
    return mapping.get(s, str(value).strip())


def make_features(dates):
    d = pd.to_datetime(pd.Series(dates)).dt.normalize()
    # Approximate synodic phase feature, anchored to a known New Moon epoch.
    epoch = pd.Timestamp("2000-01-06 18:14")
    days = (d - epoch).dt.total_seconds() / 86400
    cycle = (days / 29.530588853) % 1
    doy = d.dt.dayofyear
    return pd.DataFrame({
        "cycle_sin": np.sin(2 * np.pi * cycle),
        "cycle_cos": np.cos(2 * np.pi * cycle),
        "year_sin": np.sin(2 * np.pi * doy / 365.2425),
        "year_cos": np.cos(2 * np.pi * doy / 365.2425),
        "days_from_epoch": days,
    })


@st.cache_resource(show_spinner=False)
def fit_research_models(date_values, illumination_values, phase_values):
    from sklearn.ensemble import RandomForestClassifier, RandomForestRegressor
    from sklearn.metrics import (
        accuracy_score, precision_recall_fscore_support,
        mean_absolute_error, mean_squared_error, confusion_matrix,
    )

    dates = pd.to_datetime(pd.Series(date_values))
    X_all = make_features(dates)
    result = {}

    reg_y = pd.to_numeric(pd.Series(illumination_values), errors="coerce")
    reg_mask = reg_y.notna()
    Xr = X_all.loc[reg_mask].reset_index(drop=True)
    yr = reg_y.loc[reg_mask].reset_index(drop=True)

    if len(yr) >= 40:
        split = max(1, int(len(yr) * 0.8))
        reg = RandomForestRegressor(
            n_estimators=250, min_samples_leaf=2, random_state=42, n_jobs=-1
        )
        reg.fit(Xr.iloc[:split], yr.iloc[:split])
        test_pred = reg.predict(Xr.iloc[split:]) if split < len(yr) else np.array([])
        result["regression"] = {
            "model": reg,
            "mae": float(mean_absolute_error(yr.iloc[split:], test_pred)) if len(test_pred) else None,
            "rmse": float(np.sqrt(mean_squared_error(yr.iloc[split:], test_pred))) if len(test_pred) else None,
            "n": int(len(yr)),
            "test_n": int(len(test_pred)),
        }

    labels = pd.Series(phase_values).map(canonical_phase)
    cls_mask = labels.isin([
        "New Moon", "Waxing Crescent", "First Quarter", "Waxing Gibbous",
        "Full Moon", "Waning Gibbous", "Last Quarter", "Waning Crescent",
    ])
    Xc = X_all.loc[cls_mask].reset_index(drop=True)
    yc = labels.loc[cls_mask].reset_index(drop=True)

    if len(yc) >= 60 and yc.nunique() >= 2:
        split = max(1, int(len(yc) * 0.8))
        clf = RandomForestClassifier(
            n_estimators=250, min_samples_leaf=2, class_weight="balanced",
            random_state=42, n_jobs=-1
        )
        clf.fit(Xc.iloc[:split], yc.iloc[:split])
        test_pred = clf.predict(Xc.iloc[split:]) if split < len(yc) else np.array([])
        if len(test_pred):
            precision, recall, f1, _ = precision_recall_fscore_support(
                yc.iloc[split:], test_pred, average="weighted", zero_division=0
            )
            accuracy = accuracy_score(yc.iloc[split:], test_pred)
            cm = confusion_matrix(yc.iloc[split:], test_pred, labels=list(clf.classes_))
        else:
            precision = recall = f1 = accuracy = None
            cm = np.zeros((len(clf.classes_), len(clf.classes_)), dtype=int)
        result["classification"] = {
            "model": clf,
            "accuracy": float(accuracy) if accuracy is not None else None,
            "precision": float(precision) if precision is not None else None,
            "recall": float(recall) if recall is not None else None,
            "f1": float(f1) if f1 is not None else None,
            "classes": list(clf.classes_),
            "confusion": cm.tolist(),
            "n": int(len(yc)),
            "test_n": int(len(test_pred)),
        }
    return result


models = {}
if not df.empty:
    models = fit_research_models(
        tuple(df["date"].dt.strftime("%Y-%m-%d")),
        tuple(df["illumination"].where(df["illumination"].notna(), None)),
        tuple(df["phase"].fillna("Unknown")),
    )

# Precompute future estimates so the interactive research lab can run in the embedded page.
prediction_payload = []
if models and ("regression" in models or "classification" in models):
    start = (df["date"].max() + pd.Timedelta(days=1)) if not df.empty else pd.Timestamp.today().normalize()
    future_dates = pd.date_range(start, start + pd.Timedelta(days=365), freq="D")
    future_X = make_features(future_dates)
    for i, dt in enumerate(future_dates):
        item = {"date": dt.strftime("%Y-%m-%d")}
        if "regression" in models:
            item["illumination"] = float(np.clip(
                models["regression"]["model"].predict(future_X.iloc[[i]])[0], 0, 100
            ))
        if "classification" in models:
            item["phase"] = str(models["classification"]["model"].predict(future_X.iloc[[i]])[0])
        prediction_payload.append(item)

# Prepare complete source records for browser-side exploration.
records = []
if not df.empty:
    safe = df.copy()
    safe["date"] = safe["date"].dt.strftime("%Y-%m-%d")
    safe = safe.replace({np.nan: None, pd.NA: None})
    records = safe.to_dict(orient="records")

research_metrics = {
    "regression": {
        k: v for k, v in models.get("regression", {}).items() if k != "model"
    },
    "classification": {
        k: v for k, v in models.get("classification", {}).items()
        if k not in ("model", "confusion")
    } | ({"confusion": models["classification"]["confusion"],
          "classes": models["classification"]["classes"]}
         if "classification" in models else {}),
}
data_json = json.dumps(records, ensure_ascii=False, default=str)
pred_json = json.dumps(prediction_payload, ensure_ascii=False)
metrics_json = json.dumps(research_metrics, ensure_ascii=False, default=str)
status_json = json.dumps(data_status, ensure_ascii=False)
summary_json = json.dumps(workbook_summary, ensure_ascii=False, default=str)
method_json = json.dumps(workbook_method, ensure_ascii=False, default=str)

# -------------------- EMBEDDED WEBSITE --------------------
st.markdown("""
<style>
[data-testid="stHeader"],[data-testid="stToolbar"],#MainMenu,footer{visibility:hidden;height:0}
.stApp{background:#efede8}
.block-container{padding:0!important;max-width:100%!important}
iframe{border:0}
</style>
""", unsafe_allow_html=True)

html = r"""
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>VIDENICHI — Lunar Data Research</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=DM+Sans:wght@300;400;500;600;700&family=Playfair+Display:ital,wght@0,400;0,500;0,600;1,400&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/gsap@3.12.5/dist/gsap.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/gsap@3.12.5/dist/ScrollTrigger.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/@studio-freight/lenis@1.0.42/dist/lenis.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
:root{--paper:#efede8;--ink:#211e28;--muted:#817b89;--line:#d9d4dc;--violet:#8d78a8;--night:#111018;--serif:'Playfair Display',serif;--sans:'DM Sans',sans-serif;--mono:'DM Mono',monospace}
*{box-sizing:border-box}html{scroll-behavior:auto}body{margin:0;background:var(--paper);color:var(--ink);font-family:var(--sans);overflow-x:hidden}a{color:inherit;text-decoration:none}button,input,select{font:inherit}
#progress{position:fixed;z-index:999;top:0;left:0;height:3px;width:0;background:#a48dbd}
.nav{position:fixed;z-index:100;top:0;left:0;width:100%;padding:17px 5%;display:flex;justify-content:space-between;align-items:center;gap:20px;color:#f4f0f5;background:#111018aa;backdrop-filter:blur(14px);border-bottom:1px solid #ffffff18}
.brand{font:11px var(--mono);letter-spacing:2px;white-space:nowrap}.navlinks{display:flex;gap:19px;font:9px var(--mono);letter-spacing:1px}.navlinks a{opacity:.72;white-space:nowrap}.navlinks a:hover{opacity:1;color:#d2bce8}
.lang{border:1px solid #ffffff66;color:#fff;background:transparent;padding:8px 12px;font:9px var(--mono);cursor:pointer}
.wrap{width:min(1180px,90%);margin:auto}.kicker{font:10px var(--mono);letter-spacing:2px;color:#a08dae;text-transform:uppercase}
.hero{min-height:100svh;background:radial-gradient(ellipse at 75% 50%,#352b45,#17141f 45%,#111018 78%);color:#f7f3f8;display:flex;align-items:center;position:relative;overflow:hidden;padding:125px 0 65px}
.hero-grid{display:grid;grid-template-columns:1fr 1fr;gap:4vw;align-items:center;position:relative;z-index:2}
.hero h1{font:500 clamp(60px,9.5vw,132px)/.87 var(--serif);letter-spacing:-.06em;margin:25px 0}.hero h1 em{font-weight:400;color:#b9a1d0}
.copy{max-width:480px;color:#c6bdce;font-size:14px;line-height:1.95}
.hero-art{height:min(65vw,610px);min-height:350px;position:relative;display:grid;place-items:center;transform-style:preserve-3d}
.stars{position:absolute;inset:-20%;background-image:radial-gradient(#fff 1px,transparent 1.5px),radial-gradient(#d7c8e8 1px,transparent 1.5px);background-size:73px 73px,113px 113px;background-position:0 0,40px 25px;opacity:.35}
.orbit{position:absolute;width:88%;aspect-ratio:1;border:1px solid #d6c9e044;border-radius:50%;transform:rotate(-25deg)}
.orbit:after{content:'';position:absolute;top:11%;left:16%;width:9px;height:9px;background:#e9d9f5;border-radius:50%;box-shadow:0 0 25px #fff}
.moon{width:min(67%,390px);aspect-ratio:1;border-radius:50%;position:relative;background:radial-gradient(circle at 31% 25%,#f1eee9,#c7c1c7 34%,#827b89 70%,#403b48);box-shadow:inset -42px -20px 75px #08070d,0 0 100px #d9cde433}
.moon:before{content:'';position:absolute;inset:0;border-radius:50%;background:radial-gradient(circle at 65% 32%,#77717c 0 5%,transparent 5.7%),radial-gradient(circle at 38% 68%,#817b84 0 8%,transparent 8.7%),radial-gradient(circle at 73% 69%,#716b78 0 4%,transparent 4.8%);opacity:.6}
.hero-bottom{position:absolute;bottom:30px;left:5%;right:5%;display:flex;justify-content:space-between;border-top:1px solid #ffffff30;padding-top:15px;color:#c2b7cc;font:9px var(--mono);letter-spacing:1.5px}
.scrollcue{animation:bob 1.8s ease-in-out infinite}@keyframes bob{50%{transform:translateY(5px)}}
section{padding:120px 0}.head{display:flex;justify-content:space-between;align-items:end;gap:30px;margin-bottom:50px}
.title{font:500 clamp(42px,6.3vw,80px)/.97 var(--serif);letter-spacing:-.045em;margin:15px 0;color:var(--ink)}
.intro{max-width:390px;font-size:13px;line-height:1.9;color:var(--muted)}
.research-intro{display:grid;grid-template-columns:1fr 1fr;gap:6vw;align-items:center}
.quote{font:italic clamp(28px,4vw,50px)/1.2 var(--serif);margin:0 0 22px}
.dark-stage{min-height:430px;background:radial-gradient(ellipse,#40344f,#15121d 70%);display:grid;place-items:center;position:relative;overflow:hidden;border-radius:2px}
.dark-stage .moon{width:min(60%,300px)}
.phase-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:1px;background:var(--line);border:1px solid var(--line)}
.phase{background:var(--paper);padding:24px;min-height:205px;transition:background .3s,transform .3s}.phase:hover{background:#e7e1ec;transform:translateY(-4px)}
.phase small{font:10px var(--mono);color:var(--violet)}.phase h3{font:22px var(--serif);margin:18px 0 8px}.phase p{font-size:12px;line-height:1.7;color:var(--muted)}
.panel{background:var(--night);color:#f8f5fa;padding:36px;border-radius:3px}.panel .kicker{color:#b9a6ca}
.panel input,.panel select{background:#201c2b;color:white;border:1px solid #ffffff50;padding:11px;border-radius:0}
.action{background:#927aa9;color:white;border:0;padding:12px 17px;cursor:pointer;font:10px var(--mono);letter-spacing:1px}.action:hover{background:#705d85}
.result-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:18px;border-top:1px solid #ffffff40;padding-top:24px;margin-top:24px}
.result span{font:9px var(--mono);letter-spacing:1.3px;color:#bcb2c8}.result strong{display:block;font:clamp(20px,2.4vw,31px) var(--serif);margin-top:8px;overflow-wrap:anywhere}
.data-stats{display:grid;grid-template-columns:repeat(4,1fr);gap:20px;margin:36px 0}
.stat{border-top:1px solid var(--line);padding-top:15px}.stat small{font:9px var(--mono);letter-spacing:1px;color:var(--muted)}.stat strong{display:block;font:clamp(23px,3vw,39px) var(--serif);margin-top:10px;overflow-wrap:anywhere}
.chart-grid{display:grid;grid-template-columns:1fr 1fr;gap:20px}.chart-card{background:#e5e1dc;padding:22px;min-height:340px}.chart-card canvas{width:100%;max-height:275px}
.table-wrap{overflow:auto;max-height:440px;background:#e5e1dc}.table-wrap table{width:100%;border-collapse:collapse;font:11px var(--mono)}.table-wrap th,.table-wrap td{text-align:left;padding:12px;border-bottom:1px solid #d3cdd4;white-space:nowrap}.table-wrap th{position:sticky;top:0;background:#dcd6df}
.lab-controls{display:flex;gap:12px;flex-wrap:wrap;margin:22px 0}.lab-controls input,.lab-controls select{background:#201c2b;color:#fff;border:1px solid #ffffff55;padding:10px}
.metric-row{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin:25px 0}.metric-box{border:1px solid #ffffff28;padding:17px}.metric-box small{font:9px var(--mono);color:#bcb2c8}.metric-box b{display:block;font:26px var(--serif);margin-top:8px}
.workflow{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}.step{border:1px solid var(--line);padding:18px;min-height:120px;background:#f7f5f1}.step small{font:10px var(--mono);color:var(--violet)}.step b{display:block;font:17px var(--serif);margin:10px 0 6px}.step span{font-size:11px;color:var(--muted);line-height:1.6}
.team{display:grid;grid-template-columns:repeat(4,1fr);gap:20px}.member{border-top:1px solid var(--ink);padding:18px 0}.member small{font:10px var(--mono);color:var(--violet)}.member h3{font:21px var(--serif);margin:18px 0 5px}.member p{font-size:11px;color:var(--muted)}
.reveal{opacity:1;visibility:visible;transform:none}.pin-caption{color:#c9bed4;font:10px var(--mono);letter-spacing:1.4px}
footer{background:var(--night);color:white;padding:65px 5%}.foot{width:min(1180px,100%);margin:auto;display:flex;justify-content:space-between;align-items:end;gap:25px}.foot-title{font:clamp(38px,6vw,76px)/.94 var(--serif)}.foot small{font:9px var(--mono);line-height:2;color:#bcb3c7}
.note{font-size:11px;line-height:1.7;color:#a99fb2}.empty{font-size:13px;line-height:1.8;color:#d8cfdf}
@media(max-width:800px){.nav{flex-wrap:wrap}.navlinks{order:3;width:100%;overflow-x:auto;padding:8px 0 2px}.hero-grid,.research-intro{grid-template-columns:1fr}.hero{padding:145px 0 100px}.hero-art{min-height:320px}.head{display:block}.intro{margin-top:14px}.phase-grid{grid-template-columns:repeat(2,1fr)}.data-stats,.metric-row{grid-template-columns:repeat(2,1fr)}.chart-grid{grid-template-columns:1fr}.workflow{grid-template-columns:repeat(2,1fr)}.team{grid-template-columns:repeat(2,1fr)}section{padding:82px 0}.foot{display:block}.foot small{display:block;margin-top:25px}}
@media(max-width:440px){.hero h1{font-size:58px}.phase{padding:15px}.phase h3{font-size:18px}.result-grid{grid-template-columns:1fr 1fr}.data-stats{grid-template-columns:1fr 1fr}.workflow{grid-template-columns:1fr 1fr}}
@media(prefers-reduced-motion:reduce){*,*:before,*:after{scroll-behavior:auto!important;animation:none!important;transition:none!important}}
</style>
</head>
<body>
<div id="progress"></div>
<nav class="nav">
 <a class="brand" href="#home">VIDENICHI / LUNAR RESEARCH</a>
 <div class="navlinks">
  <a href="#research">RESEARCH</a><a href="#dataset">DATASET</a><a href="#analysis">ANALYSIS</a>
  <a href="#prediction">PREDICTION</a><a href="#classification">CLASSIFICATION</a><a href="#method">METHOD</a>
 </div>
 <button class="lang" id="langBtn">ID / EN</button>
</nav>

<header class="hero" id="home">
 <div class="wrap hero-grid">
  <div class="reveal">
   <div class="kicker">LUNAR DATA RESEARCH PLATFORM · 2026</div>
   <h1>READ THE<br><em>MOON</em><br>THROUGH DATA.</h1>
   <p class="copy">A research environment for exploring lunar measurements, identifying patterns, and evaluating predictive models built from astronomical observations.</p>
   <div style="margin-top:28px"><a class="action" href="#research">ENTER THE RESEARCH ARCHIVE ↓</a></div>
  </div>
  <div class="hero-art" id="heroArt"><div class="stars"></div><div class="orbit"></div><div class="moon" id="heroMoon"></div></div>
 </div>
 <div class="hero-bottom"><span>OBSERVE · ANALYZE · MODEL · EVALUATE</span><span class="scrollcue">SCROLL TO EXPLORE ↓</span></div>
</header>

<section id="research"><div class="wrap">
 <div class="head reveal"><div><div class="kicker">01 / RESEARCH CONTEXT</div><h2 class="title">From lunar<br>motion to data.</h2></div>
 <p class="intro">VIDENICHI is a research-oriented platform for exploring the relationship between lunar position, phase angle, illumination, and Earth–Moon distance through a structured astronomical dataset.</p></div>
 <div class="research-intro">
  <div class="dark-stage reveal"><div class="stars"></div><div class="orbit"></div><div class="moon"></div></div>
  <div class="reveal"><p class="quote">“A dataset is not only a collection of numbers. It is a record of a physical system.”</p>
   <p class="intro">The project brings together historical ephemeris records, exploratory analysis, regression, and phase classification. It is intended for students, early-stage researchers, and astronomy data enthusiasts.</p>
   <div class="note" id="datasetStatus">Loading source workbook…</div>
  </div>
 </div>
</div></section>

<section id="dataset"><div class="wrap">
 <div class="head reveal"><div><div class="kicker">02 / DATASET EXPLORER</div><h2 class="title">Inspect the<br>measurements.</h2></div>
 <p class="intro">Browse the actual records imported from the project's Excel workbook. Filter by date or phase, inspect variables, and export the selected records.</p></div>
 <div class="data-stats">
  <div class="stat reveal"><small>OBSERVATIONS</small><strong id="count">—</strong></div>
  <div class="stat reveal"><small>MEAN ILLUMINATION</small><strong id="avgIllum">—</strong></div>
  <div class="stat reveal"><small>MEAN MOON DISTANCE</small><strong id="avgDistance">—</strong></div>
  <div class="stat reveal"><small>DATE COVERAGE</small><strong id="coverage">—</strong></div>
 </div>
 <div class="panel reveal">
  <div class="kicker">FILTER THE ORIGINAL DATA</div>
  <div class="lab-controls">
   <input type="date" id="fromDate"><input type="date" id="toDate">
   <select id="phaseFilter"><option value="">All phase labels</option></select>
   <button class="action" id="applyFilter">APPLY FILTER</button>
   <button class="action" id="downloadCsv">DOWNLOAD CSV</button>
  </div>
  <div class="note" id="filterStatus">All available observations.</div>
  <div class="table-wrap"><table><thead id="tableHead"></thead><tbody id="tableBody"></tbody></table></div>
 </div>
</div></section>

<section id="analysis"><div class="wrap">
 <div class="head reveal"><div><div class="kicker">03 / EXPLORATORY DATA ANALYSIS</div><h2 class="title">Find the<br>relationships.</h2></div>
 <p class="intro">Explore temporal patterns and relationships between the measured astronomical variables. Charts below are generated from the imported workbook, not illustrative sample data.</p></div>
 <div class="chart-grid">
  <div class="chart-card reveal"><div class="kicker">LUNAR ILLUMINATION OVER TIME</div><canvas id="illumChart"></canvas></div>
  <div class="chart-card reveal"><div class="kicker">EARTH–MOON DISTANCE OVER TIME</div><canvas id="distanceChart"></canvas></div>
  <div class="chart-card reveal"><div class="kicker">PHASE ANGLE VS ILLUMINATION</div><canvas id="phaseScatter"></canvas></div>
  <div class="chart-card reveal"><div class="kicker">MOON DISTANCE VS ILLUMINATION</div><canvas id="distanceScatter"></canvas></div>
 </div>
 <div class="panel reveal" style="margin-top:22px">
  <div class="kicker">ORIGINAL WORKBOOK ANALYSIS</div>
  <div id="workbookSummary" class="metric-row"></div>
  <div class="note">Summary values above are read from the original “Analisis” sheet in the uploaded workbook.</div>
 </div>
 <div class="panel reveal" style="margin-top:22px">
  <div class="kicker">DESCRIPTIVE STATISTICS</div>
  <div class="metric-row" id="descriptiveStats"></div>
  <p class="note">Correlation describes association in this dataset; it does not by itself establish physical causation.</p>
 </div>
</div></section>

<section id="prediction"><div class="wrap">
 <div class="head reveal"><div><div class="kicker">04 / REGRESSION EXPERIMENT</div><h2 class="title">Predict the<br>illumination.</h2></div>
 <p class="intro">Select a future date to inspect the regression model's estimated illuminated fraction. Compare the estimate with the model's chronological holdout error.</p></div>
 <div class="panel reveal">
  <div class="kicker">LUNAR ILLUMINATION PREDICTION LAB</div>
  <div class="lab-controls"><input type="date" id="predictionDate"><button class="action" id="runPrediction">RUN PREDICTION</button></div>
  <div id="predictionOutput" class="result-grid">
   <div class="result"><span>ESTIMATED ILLUMINATION</span><strong>—</strong></div>
   <div class="result"><span>MODEL MAE</span><strong>—</strong></div>
   <div class="result"><span>MODEL RMSE</span><strong>—</strong></div>
   <div class="result"><span>MODEL TRAINING RECORDS</span><strong>—</strong></div>
  </div>
  <div class="note" id="predictionNote">Model estimates are not direct astronomical observations. Compare them with a validated ephemeris before scientific use.</div>
 </div>
</div></section>

<section id="classification"><div class="wrap">
 <div class="head reveal"><div><div class="kicker">05 / SUPERVISED CLASSIFICATION</div><h2 class="title">Classify the<br>lunar phase.</h2></div>
 <p class="intro">The classifier assigns one of the eight phase categories learned from the historical labels. The evaluation panel reports holdout metrics from the chronological test split.</p></div>
 <div class="panel reveal">
  <div class="kicker">AUTOMATIC PHASE CLASSIFICATION LAB</div>
  <div class="lab-controls"><input type="date" id="classDate"><button class="action" id="runClass">CLASSIFY DATE</button></div>
  <div id="classOutput" class="result-grid">
   <div class="result"><span>PREDICTED PHASE</span><strong>—</strong></div>
   <div class="result"><span>TEST ACCURACY</span><strong>—</strong></div>
   <div class="result"><span>WEIGHTED F1</span><strong>—</strong></div>
   <div class="result"><span>TRAINING RECORDS</span><strong>—</strong></div>
  </div>
  <div class="chart-card" style="margin-top:24px;background:#211d2b;color:#fff"><div class="kicker">CONFUSION MATRIX · CHRONOLOGICAL HOLDOUT</div><div id="confusionMatrix" style="overflow:auto;margin-top:18px"></div></div>
 </div>
</div></section>

<section id="method"><div class="wrap">
 <div class="head reveal"><div><div class="kicker">06 / RESEARCH METHOD</div><h2 class="title">A transparent<br>workflow.</h2></div>
 <p class="intro">The analysis separates source data, preprocessing, exploratory analysis, model development, and evaluation so the research process can be reviewed and reproduced.</p></div>
 <div class="workflow">
  <div class="step reveal"><small>01 / INPUT</small><b>Data collection</b><span>NASA JPL Horizons workbook records.</span></div>
  <div class="step reveal"><small>02 / CLEANING</small><b>Preprocessing</b><span>Date alignment, missing-value checks, numeric conversion.</span></div>
  <div class="step reveal"><small>03 / EXPLORATION</small><b>Data analysis</b><span>Descriptive statistics, temporal trends, variable relationships.</span></div>
  <div class="step reveal"><small>04 / FEATURES</small><b>Feature engineering</b><span>Synodic-cycle and annual calendar features.</span></div>
  <div class="step reveal"><small>05 / SPLIT</small><b>Chronological split</b><span>Earlier records for training, later records for testing.</span></div>
  <div class="step reveal"><small>06 / MODELS</small><b>Regression & classification</b><span>Illumination estimation and eight-phase classification.</span></div>
  <div class="step reveal"><small>07 / EVALUATION</small><b>Model evaluation</b><span>MAE/RMSE and accuracy/precision/recall/F1.</span></div>
  <div class="step reveal"><small>08 / OUTPUT</small><b>Interpretation</b><span>Charts, prediction results, limitations, and research notes.</span></div>
 </div>
 <div class="panel reveal" style="margin-top:24px">
  <div class="kicker">SOURCE WORKBOOK · METHOD PARAMETERS</div>
  <div id="workbookMethod" style="margin-top:16px"></div>
 </div>
 <div class="note" style="color:#817b89;margin-top:25px">Important: the date-based model uses an approximate synodic-cycle feature. Its outputs are experimental model estimates, not a replacement for precise ephemeris calculations. The holdout split is chronological to reduce temporal leakage.</div>
</div></section>

<section id="team"><div class="wrap">
 <div class="head reveal"><div><div class="kicker">07 / PROJECT CONTRIBUTORS</div><h2 class="title">The research<br>team.</h2></div>
 <p class="intro">VIDENICHI is a collaborative project combining data preparation, analysis, scientific interpretation, and web development.</p></div>
 <div class="team">
  <div class="member reveal"><small>MEMBER 01</small><h3>Devina Afriza Dwi Lestari</h3><p>Project Researcher</p></div>
  <div class="member reveal"><small>MEMBER 02</small><h3>Nisrina Puteri Effendi</h3><p>Data Analyst</p></div>
  <div class="member reveal"><small>MEMBER 03</small><h3>Dwi Felisya</h3><p>Web Developer</p></div>
  <div class="member reveal"><small>MEMBER 04</small><h3>Evelyn Chiara Prasaya</h3><p>Documentation</p></div>
 </div>
</div></section>

<footer><div class="foot"><div><div class="kicker">VIDENICHI · LUNAR DATA RESEARCH</div><div class="foot-title">OBSERVE.<br>QUESTION.<br>UNDERSTAND.</div></div><small>ASTRONOMICAL DATA PROJECT<br>NASA JPL HORIZONS · HISTORICAL ARCHIVE<br>2026</small></div></footer>

<script>
const DATA = __DATA__;
const PREDICTIONS = __PREDICTIONS__;
const METRICS = __METRICS__;
const STATUS = __STATUS__;
const WORKBOOK_SUMMARY = __SUMMARY__;
const WORKBOOK_METHOD = __METHOD__;
const $ = id => document.getElementById(id);
const fmt = (v,d=2) => v===null || v===undefined || !Number.isFinite(Number(v)) ? '—' : Number(v).toLocaleString('en-US',{maximumFractionDigits:d});
const dateText = v => v ? new Date(v+'T00:00:00').toLocaleDateString('en-GB',{day:'2-digit',month:'short',year:'numeric'}) : '—';
const phaseLabels = ['New Moon','Waxing Crescent','First Quarter','Waxing Gibbous','Full Moon','Waning Gibbous','Last Quarter','Waning Crescent'];
let filtered = DATA.slice();

$('datasetStatus').textContent = STATUS;
$('count').textContent = fmt(DATA.length,0);
const avg = key => {const a=DATA.map(x=>Number(x[key])).filter(Number.isFinite);return a.length?a.reduce((s,v)=>s+v,0)/a.length:null};
$('avgIllum').textContent = avg('illumination')===null?'—':fmt(avg('illumination'))+'%';
$('avgDistance').textContent = avg('moon_distance')===null?'—':fmt(avg('moon_distance'),0)+' km';
$('coverage').textContent = DATA.length ? DATA[0].date.slice(0,4)+'–'+DATA[DATA.length-1].date.slice(0,4) : '—';

function fillPhaseFilter(){
 const sel=$('phaseFilter'); [...new Set(DATA.map(x=>x.phase).filter(Boolean))].sort().forEach(p=>{const o=document.createElement('option');o.value=p;o.textContent=p;sel.appendChild(o);});
}
function renderTable(){
 const cols=['date','phase','phase_angle','illumination','moon_distance','moon_x','moon_y','moon_z','sun_distance'];
 $('tableHead').innerHTML='<tr>'+cols.map(c=>'<th>'+c.replaceAll('_',' ').toUpperCase()+'</th>').join('')+'</tr>';
 $('tableBody').innerHTML=filtered.slice(0,160).map(r=>'<tr>'+cols.map(c=>'<td>'+(r[c]===null||r[c]===undefined?'—':typeof r[c]==='number'?fmt(r[c],3):r[c])+'</td>').join('')+'</tr>').join('');
 $('filterStatus').textContent=`Showing ${Math.min(filtered.length,160)} of ${filtered.length} filtered records · full data available in CSV export`;
}
function applyFilter(){
 const from=$('fromDate').value,to=$('toDate').value,phase=$('phaseFilter').value;
 filtered=DATA.filter(r=>(!from||r.date>=from)&&(!to||r.date<=to)&&(!phase||r.phase===phase));
 renderTable();
}
$('applyFilter').addEventListener('click',applyFilter);
$('downloadCsv').addEventListener('click',()=>{
 const cols=Object.keys(DATA[0]||{});
 const csv=[cols.join(','),...filtered.map(r=>cols.map(k=>JSON.stringify(r[k]??'')).join(','))].join('\n');
 const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv'}));a.download='videnichi_lunar_research_data.csv';a.click();URL.revokeObjectURL(a.href);
});
fillPhaseFilter();renderTable();
if(DATA.length){$('fromDate').value=DATA[0].date;$('toDate').value=DATA[DATA.length-1].date;}

function chartLine(id, rows, key, color, label){
 const sampled=rows.filter((r,i)=>i%Math.max(1,Math.ceil(rows.length/240))===0 && Number.isFinite(Number(r[key])));
 if(!sampled.length){$(id).parentElement.insertAdjacentHTML('beforeend','<p class="note">No valid values for this variable.</p>');return;}
 new Chart($(id),{type:'line',data:{labels:sampled.map(r=>r.date),datasets:[{label,data:sampled.map(r=>Number(r[key])),borderColor:color,backgroundColor:color+'22',pointRadius:0,borderWidth:1.8,fill:true,tension:.2}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false}},scales:{x:{ticks:{maxTicksLimit:6,color:'#777'},grid:{display:false}},y:{ticks:{color:'#777'},grid:{color:'#d4cfd0'}}}}});
}
function chartScatter(id, rows, xkey, ykey, color){
 const pts=rows.filter(r=>Number.isFinite(Number(r[xkey]))&&Number.isFinite(Number(r[ykey]))).map(r=>({x:Number(r[xkey]),y:Number(r[ykey])}));
 if(!pts.length){$(id).parentElement.insertAdjacentHTML('beforeend','<p class="note">No valid paired values for this relationship.</p>');return;}
 new Chart($(id),{type:'scatter',data:{datasets:[{data:pts,backgroundColor:color+'99',pointRadius:2}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false}},scales:{x:{title:{display:true,text:xkey},grid:{color:'#d4cfd0'}},y:{title:{display:true,text:ykey},grid:{color:'#d4cfd0'}}}}});
}
if(DATA.length){
 chartLine('illumChart',DATA,'illumination','#806a98','Illumination (%)');
 chartLine('distanceChart',DATA,'moon_distance','#4f728b','Moon distance (km)');
 chartScatter('phaseScatter',DATA,'phase_angle','illumination','#806a98');
 chartScatter('distanceScatter',DATA,'moon_distance','illumination','#4f728b');
}
const statDefs=[
 ['Illumination mean',avg('illumination'),'%'],['Illumination std. dev.',(()=>{let a=DATA.map(x=>Number(x.illumination)).filter(Number.isFinite);if(!a.length)return null;let m=a.reduce((s,v)=>s+v,0)/a.length;return Math.sqrt(a.reduce((s,v)=>s+(v-m)**2,0)/a.length)})(),'%'],
 ['Moon distance min',Math.min(...DATA.map(x=>Number(x.moon_distance)).filter(Number.isFinite)),' km'],
 ['Moon distance max',Math.max(...DATA.map(x=>Number(x.moon_distance)).filter(Number.isFinite)),' km']
];
$('descriptiveStats').innerHTML=statDefs.map(([n,v,u])=>`<div class="metric-box"><small>${n.toUpperCase()}</small><b>${Number.isFinite(v)?fmt(v,2)+u:'—'}</b></div>`).join('');

// Render the original workbook's precomputed analysis sheet.
$('workbookSummary').innerHTML = WORKBOOK_SUMMARY
 .filter(row => String(row['Ringkasan']||'').trim() && String(row['Nilai']||'').trim())
 .map(row => `<div class="metric-box"><small>${String(row['Ringkasan'])}</small><b style="font-size:18px">${String(row['Nilai'])}</b></div>`).join('');
$('workbookMethod').innerHTML = WORKBOOK_METHOD
 .filter(row => String(row['Item']||'').trim() && String(row['Keterangan']||'').trim())
 .map(row => `<div style="display:grid;grid-template-columns:minmax(130px,.7fr) 2fr;gap:16px;padding:12px 0;border-bottom:1px solid #ffffff25">
  <b style="font:11px DM Mono;color:#c5b4d5">${String(row['Item'])}</b>
  <span style="font-size:12px;line-height:1.7;color:#e0d9e6">${String(row['Keterangan'])}</span>
 </div>`).join('');

function findPrediction(d){return PREDICTIONS.find(x=>x.date===d);}
const reg=METRICS.regression||{},cls=METRICS.classification||{};
if(DATA.length){const d=new Date(DATA[DATA.length-1].date+'T00:00:00');d.setDate(d.getDate()+30);$('predictionDate').value=d.toISOString().slice(0,10);$('classDate').value=d.toISOString().slice(0,10);}
$('predictionDate').min=PREDICTIONS[0]?.date||'';$('predictionDate').max=PREDICTIONS[PREDICTIONS.length-1]?.date||'';
function runPrediction(){
 const p=findPrediction($('predictionDate').value);
 if(!p||p.illumination===undefined){$('predictionOutput').innerHTML='<p class="empty">No model prediction is available for this date. Choose a date within the generated prediction period.</p>';return;}
 $('predictionOutput').innerHTML=`
 <div class="result"><span>ESTIMATED ILLUMINATION</span><strong>${fmt(p.illumination)}%</strong></div>
 <div class="result"><span>HOLDOUT MAE</span><strong>${reg.mae===null||reg.mae===undefined?'—':fmt(reg.mae)+'%'}</strong></div>
 <div class="result"><span>HOLDOUT RMSE</span><strong>${reg.rmse===null||reg.rmse===undefined?'—':fmt(reg.rmse)+'%'}</strong></div>
 <div class="result"><span>TRAINING RECORDS</span><strong>${fmt(reg.n,0)}</strong></div>`;
 $('predictionNote').textContent='Experimental regression estimate for '+dateText(p.date)+'. Holdout metrics are measured on the final chronological portion of the historical records.';
}
$('runPrediction').addEventListener('click',runPrediction);runPrediction();

function runClassification(){
 const p=findPrediction($('classDate').value);
 if(!p||!p.phase){$('classOutput').innerHTML='<p class="empty">No classifier result for this date. Choose a date within the generated prediction period.</p>';return;}
 $('classOutput').innerHTML=`
 <div class="result"><span>PREDICTED PHASE</span><strong>${p.phase}</strong></div>
 <div class="result"><span>HOLDOUT ACCURACY</span><strong>${cls.accuracy===null||cls.accuracy===undefined?'—':fmt(cls.accuracy*100,1)+'%'}</strong></div>
 <div class="result"><span>WEIGHTED F1</span><strong>${cls.f1===null||cls.f1===undefined?'—':fmt(cls.f1,3)}</strong></div>
 <div class="result"><span>TRAINING RECORDS</span><strong>${fmt(cls.n,0)}</strong></div>`;
}
$('runClass').addEventListener('click',runClassification);runClassification();
if(cls.confusion&&cls.classes){
 const labels=cls.classes, matrix=cls.confusion;
 let h='<table style="border-collapse:collapse;width:100%;font:10px DM Mono;color:#eee"><tr><th style="padding:8px">ACTUAL ↓ / PREDICTED →</th>'+labels.map(x=>'<th style="padding:8px">'+x+'</th>').join('')+'</tr>';
 matrix.forEach((row,i)=>{h+='<tr><th style="text-align:left;padding:8px">'+labels[i]+'</th>'+row.map(v=>'<td style="text-align:center;padding:8px;border:1px solid #ffffff22">'+v+'</td>').join('')+'</tr>';});h+='</table>';$('confusionMatrix').innerHTML=h;
}else{$('confusionMatrix').textContent='Classification model could not be trained from the available phase labels.';}

// GSAP + Lenis: smooth native scrolling with ScrollTrigger-synchronised reveals.
const reduceMotion=window.matchMedia('(prefers-reduced-motion: reduce)').matches;
if(!reduceMotion && window.gsap && window.ScrollTrigger){
 gsap.registerPlugin(ScrollTrigger);
 if(window.Lenis){
  const lenis=new Lenis({duration:1.15,easing:t=>Math.min(1,1.001-Math.pow(2,-10*t)),smoothWheel:true,gestureOrientation:'vertical',smoothTouch:false});
  lenis.on('scroll',ScrollTrigger.update);
  gsap.ticker.add(t=>lenis.raf(t*1000));
  gsap.ticker.lagSmoothing(0);
 }
 gsap.utils.toArray('.reveal').forEach(el=>gsap.fromTo(el,{y:42,autoAlpha:0},{y:0,autoAlpha:1,duration:1,ease:'power3.out',scrollTrigger:{trigger:el,start:'top 88%',toggleActions:'play none none none'}}));
 gsap.to('#heroArt',{yPercent:13,ease:'none',scrollTrigger:{trigger:'.hero',start:'top top',end:'bottom top',scrub:1}});
 gsap.to('#heroMoon',{rotation:32,scale:1.05,ease:'none',scrollTrigger:{trigger:'.hero',start:'top top',end:'bottom top',scrub:1}});
 gsap.to('#progress',{width:'100%',ease:'none',scrollTrigger:{trigger:document.body,start:'top top',end:'bottom bottom',scrub:.2}});
 gsap.utils.toArray('.phase').forEach((el,i)=>gsap.fromTo(el,{y:30,autoAlpha:0},{y:0,autoAlpha:1,duration:.65,delay:(i%4)*.07,scrollTrigger:{trigger:el,start:'top 90%'}}));
}

// Language toggle keeps the research labels understandable in Indonesian.
let isID=false;
$('langBtn').addEventListener('click',()=>{
 isID=!isID;
 $('langBtn').textContent=isID?'EN / ID':'ID / EN';
 document.querySelectorAll('[data-id]').forEach(el=>{if(isID){if(!el.dataset.original)el.dataset.original=el.innerHTML;el.innerHTML=el.dataset.id;}else if(el.dataset.original){el.innerHTML=el.dataset.original;}});
});
</script>
</body>
</html>
"""

html = (html.replace("__DATA__", data_json)
            .replace("__PREDICTIONS__", pred_json)
            .replace("__METRICS__", metrics_json)
            .replace("__STATUS__", status_json)
            .replace("__SUMMARY__", summary_json)
            .replace("__METHOD__", method_json))
components.html(html, height=1100, scrolling=True)
