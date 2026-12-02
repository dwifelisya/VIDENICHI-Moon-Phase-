from __future__ import annotations

import csv
import io
import json
import math
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

import numpy as np
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

# ============================================================
# VIDENICHI — LIVE LUNAR DATA RESEARCH
# Excel = historical table only.
# NASA/JPL Horizons = live actual data + ML training history.
# ============================================================

st.set_page_config(
    page_title="VIDENICHI — Live Lunar Research",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).parent
EXCEL_FILE = BASE_DIR / "dataset_moon_phase.xlsx"
HORIZONS_API = "https://ssd.jpl.nasa.gov/api/horizons.api"
SYNODIC_DAYS = 29.530588853
NEW_MOON_EPOCH = pd.Timestamp("2000-01-06 18:14:00", tz="UTC")
PHASES = [
    "New Moon",
    "Waxing Crescent",
    "First Quarter",
    "Waxing Gibbous",
    "Full Moon",
    "Waning Gibbous",
    "Last Quarter",
    "Waning Crescent",
]


# -------------------- SHARED DATA HELPERS --------------------

def phase_index(dates):
    """Approximate position in the synodic cycle, in the range [0, 1)."""
    d = pd.to_datetime(pd.Series(dates), utc=True)
    days = (d - NEW_MOON_EPOCH).dt.total_seconds() / 86400.0
    return (days / SYNODIC_DAYS) % 1.0


def phase_name_from_date(value):
    cycle = float(phase_index([value]).iloc[0])
    return PHASES[min(int(cycle * 8), 7)]


def make_features(dates):
    d = pd.to_datetime(pd.Series(dates), utc=True)
    cycle = phase_index(d)
    day_of_year = d.dt.dayofyear.astype(float)
    year_length = np.where(d.dt.is_leap_year, 366.0, 365.0)
    annual = day_of_year / year_length
    return pd.DataFrame({
        "cycle_sin": np.sin(2 * np.pi * cycle),
        "cycle_cos": np.cos(2 * np.pi * cycle),
        "year_sin": np.sin(2 * np.pi * annual),
        "year_cos": np.cos(2 * np.pi * annual),
    })


def parse_horizons_csv(result_text):
    """Parse the CSV rows enclosed by Horizons $$SOE and $$EOE markers."""
    if "$$SOE" not in result_text or "$$EOE" not in result_text:
        raise ValueError("Respons Horizons tidak memiliki blok data $$SOE/$$EOE.")

    block = result_text.split("$$SOE", 1)[1].split("$$EOE", 1)[0]
    records = []

    for raw_line in block.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        try:
            row = next(csv.reader([line], skipinitialspace=True))
        except Exception:
            continue
        if len(row) < 5:
            continue

        timestamp = pd.to_datetime(row[0].strip(), errors="coerce", utc=True)
        if pd.isna(timestamp):
            continue

        # Requested quantity order: 10 (illumination), 20 (range/range-rate),
        # 24 (phase angle). The resulting columns are:
        # date, illumination %, range km, range-rate, phase angle degrees.
        values = []
        for cell in row[1:]:
            cleaned = cell.strip().replace("−", "-")
            match = re.search(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[Ee][-+]?\d+)?", cleaned)
            values.append(float(match.group(0)) if match else np.nan)

        if len(values) >= 4:
            records.append({
                "date": timestamp,
                "illumination": values[0],
                "distance_km": values[1],
                "range_rate": values[2],
                "phase_angle": values[3],
            })

    if not records:
        raise ValueError("Tidak ada baris ephemeris yang berhasil dibaca dari Horizons.")
    return pd.DataFrame(records).sort_values("date").reset_index(drop=True)


def horizons_request(start_time, stop_time, step_size):
    params = {
        "format": "json",
        "COMMAND": "'301'",
        "OBJ_DATA": "'NO'",
        "MAKE_EPHEM": "'YES'",
        "EPHEM_TYPE": "'OBSERVER'",
        "CENTER": "'500@399'",
        "START_TIME": f"'{start_time}'",
        "STOP_TIME": f"'{stop_time}'",
        "STEP_SIZE": f"'{step_size}'",
        "TIME_TYPE": "'UT'",
        "QUANTITIES": "'10,20,24'",
        "RANGE_UNITS": "'KM'",
        "CSV_FORMAT": "'YES'",
        "CAL_FORMAT": "'CAL'",
    }
    response = requests.get(HORIZONS_API, params=params, timeout=35)
    response.raise_for_status()
    payload = response.json()

    if payload.get("error"):
        raise RuntimeError(str(payload["error"]))
    result_text = payload.get("result", "")
    if not result_text:
        raise RuntimeError("Horizons mengembalikan respons kosong.")
    return parse_horizons_csv(result_text)


@st.cache_data(ttl=240, show_spinner=False)
def get_live_moon_data(cache_minute):
    """Fetch a short current-time window; cache expires before the 5-min refresh."""
    now = datetime.now(timezone.utc).replace(second=0, microsecond=0)
    start = now.strftime("%Y-%b-%d %H:%M")
    stop = (now + timedelta(minutes=5)).strftime("%Y-%b-%d %H:%M")
    data = horizons_request(start, stop, "1 m")
    data["time_difference"] = (data["date"] - pd.Timestamp(now)).abs()
    row = data.sort_values("time_difference").iloc[0].to_dict()
    row["date"] = pd.Timestamp(row["date"]).isoformat()
    row.pop("time_difference", None)
    return row


@st.cache_data(ttl=240, show_spinner=False)
def get_live_forecast():
    """Hourly ephemeris trend for the next 24 hours, refreshed every 4 minutes."""
    now = datetime.now(timezone.utc).replace(second=0, microsecond=0)
    start = now.strftime("%Y-%b-%d %H:%M")
    stop = (now + timedelta(hours=24)).strftime("%Y-%b-%d %H:%M")
    return horizons_request(start, stop, "1 h")


@st.cache_data(ttl=300, show_spinner=False)
def get_simulation_ephemeris(utc_iso):
    """Fetch Horizons values for the date/time selected in Moon Simulator."""
    selected = pd.Timestamp(utc_iso).to_pydatetime()
    start = selected.strftime("%Y-%b-%d %H:%M")
    stop = (selected + timedelta(minutes=5)).strftime("%Y-%b-%d %H:%M")
    data = horizons_request(start, stop, "1 m")
    data["time_difference"] = (data["date"] - pd.Timestamp(selected)).abs()
    return data.sort_values("time_difference").iloc[0].drop(labels=["time_difference"]).to_dict()


@st.cache_data(ttl=86400, show_spinner=False)
def get_historical_horizons_data():
    """Separate NASA/JPL training archive; the uploaded Excel is not used here."""
    now = datetime.now(timezone.utc)
    start = "2022-Jan-01 00:00"
    stop = now.strftime("%Y-%b-%d %H:%M")
    data = horizons_request(start, stop, "1 d")
    data = data.dropna(subset=["date", "illumination"])
    data = data.drop_duplicates("date").sort_values("date").reset_index(drop=True)
    return data


@st.cache_resource(show_spinner=False)
def train_models(date_strings, illumination_values):
    from sklearn.ensemble import RandomForestClassifier, RandomForestRegressor
    from sklearn.metrics import (
        accuracy_score,
        mean_absolute_error,
        mean_squared_error,
        precision_recall_fscore_support,
    )

    dates = pd.to_datetime(pd.Series(date_strings), utc=True)
    y_illum = pd.to_numeric(pd.Series(illumination_values), errors="coerce")
    mask = y_illum.notna()
    dates = dates.loc[mask].reset_index(drop=True)
    y_illum = y_illum.loc[mask].reset_index(drop=True)
    X = make_features(dates)

    if len(X) < 100:
        raise ValueError("Data historis NASA terlalu sedikit untuk melatih model.")

    split = max(1, min(len(X) - 1, int(len(X) * 0.8)))

    reg = RandomForestRegressor(
        n_estimators=220,
        min_samples_leaf=2,
        max_features=1.0,
        random_state=42,
        n_jobs=-1,
    )
    reg.fit(X.iloc[:split], y_illum.iloc[:split])
    reg_test = reg.predict(X.iloc[split:])
    reg_mae = float(mean_absolute_error(y_illum.iloc[split:], reg_test))
    reg_rmse = float(np.sqrt(mean_squared_error(y_illum.iloc[split:], reg_test)))

    labels = pd.Series([phase_name_from_date(d) for d in dates])
    clf = RandomForestClassifier(
        n_estimators=220,
        min_samples_leaf=2,
        class_weight="balanced",
        random_state=42,
        n_jobs=-1,
    )
    clf.fit(X.iloc[:split], labels.iloc[:split])
    cls_test = clf.predict(X.iloc[split:])
    accuracy = float(accuracy_score(labels.iloc[split:], cls_test))
    precision, recall, f1, _ = precision_recall_fscore_support(
        labels.iloc[split:], cls_test, average="weighted", zero_division=0
    )

    return {
        "regressor": reg,
        "classifier": clf,
        "mae": reg_mae,
        "rmse": reg_rmse,
        "accuracy": accuracy,
        "precision": float(precision),
        "recall": float(recall),
        "f1": float(f1),
        "training_records": int(len(X)),
        "test_records": int(len(X) - split),
        "training_start": dates.iloc[0].strftime("%Y-%m-%d"),
        "training_end": dates.iloc[-1].strftime("%Y-%m-%d"),
    }


# -------------------- EXCEL: TABLE ONLY --------------------

@st.cache_data(show_spinner=False)
def load_excel_table(path_string, modified_time):
    path = Path(path_string)
    if not path.exists():
        return pd.DataFrame(), "File dataset_moon_phase.xlsx tidak ditemukan."

    try:
        frame = pd.read_excel(
            path,
            sheet_name="Data Hasil Pengolahan",
            engine="openpyxl",
        )
        return frame, f"{len(frame):,} baris dari sheet Data Hasil Pengolahan."
    except Exception as exc:
        return pd.DataFrame(), f"Excel gagal dibaca: {exc}"



def load_live_and_model():
    """Load current Horizons ephemeris and train/cache ML from Horizons history."""
    cache_key = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M")
    live = get_live_moon_data(cache_key)
    history = get_historical_horizons_data()
    if history.empty:
        raise ValueError("Arsip ephemeris NASA/JPL kosong; model belum bisa dilatih.")
    date_strings = tuple(
        pd.to_datetime(history["date"], utc=True).dt.strftime("%Y-%m-%dT%H:%M:%SZ").tolist()
    )
    illumination_values = tuple(pd.to_numeric(history["illumination"], errors="coerce").tolist())
    model = train_models(date_strings, illumination_values)
    return live, model, history


# -------------------- CINEMATIC SINGLE-PAGE EXPERIENCE --------------------

st.markdown("""
<style>
[data-testid="stHeader"],[data-testid="stToolbar"],#MainMenu,footer,
[data-testid="stSidebar"],[data-testid="collapsedControl"] {display:none !important}
.stApp {background:#080b12}
.block-container {padding:0 !important; max-width:100% !important}
</style>
""", unsafe_allow_html=True)

def _json_safe(value):
    return json.dumps(value, ensure_ascii=False, default=str).replace("</", "<\\/")

@st.fragment(run_every=300)
def render_videnichi():
    live = None
    model = None
    history = None
    live_error = None
    forecast = pd.DataFrame()
    try:
        live, model, history = load_live_and_model()
        live_time = pd.Timestamp(live["date"])
        actual = float(live["illumination"])
        prediction = float(np.clip(model["regressor"].predict(make_features([live_time]))[0], 0, 100))
        predicted_phase = str(model["classifier"].predict(make_features([live_time]))[0])
        phase = phase_name_from_date(live_time)
        try:
            forecast = get_live_forecast()
        except Exception:
            forecast = pd.DataFrame()
    except Exception as exc:
        live_error = str(exc)

    excel_df = pd.DataFrame()
    excel_note = "File dataset_moon_phase.xlsx tidak ditemukan."
    try:
        modified = EXCEL_FILE.stat().st_mtime if EXCEL_FILE.exists() else 0
        excel_df, excel_note = load_excel_table(str(EXCEL_FILE), modified)
    except Exception as exc:
        excel_note = f"Excel tidak dapat dibaca: {exc}"

    live_payload = {}
    model_payload = {}
    if live is not None and model is not None:
        live_payload = {
            "time": pd.Timestamp(live["date"]).strftime("%d %B %Y · %H:%M UTC"),
            "iso": pd.Timestamp(live["date"]).isoformat(),
            "illumination": round(float(live["illumination"]), 3),
            "distance": round(float(live["distance_km"]), 1),
            "angle": round(float(live["phase_angle"]), 3),
            "phase": phase,
            "prediction": round(prediction, 3),
            "predicted_phase": predicted_phase,
            "difference": round(abs(prediction - actual), 3),
        }
        model_payload = {
            "mae": round(float(model["mae"]), 3),
            "rmse": round(float(model["rmse"]), 3),
            "accuracy": round(float(model["accuracy"]) * 100, 2),
            "precision": round(float(model["precision"]) * 100, 2),
            "recall": round(float(model["recall"]) * 100, 2),
            "f1": round(float(model["f1"]), 3),
            "records": int(model["training_records"]),
            "test_records": int(model["test_records"]),
            "start": model["training_start"],
            "end": model["training_end"],
        }

    forecast_payload = []
    if not forecast.empty:
        for _, row in forecast.iterrows():
            forecast_payload.append({
                "time": pd.Timestamp(row["date"]).strftime("%H:%M"),
                "illumination": round(float(row["illumination"]), 3)
            })

    historical_payload = []
    if not excel_df.empty:
        # Keep the browser payload light; Excel remains a historical archive only.
        historical_payload = excel_df.head(300).where(pd.notna(excel_df), None).to_dict(orient="records")

    page_data = {
        "live": live_payload,
        "model": model_payload,
        "forecast": forecast_payload,
        "history": historical_payload,
        "excel_note": excel_note,
        "live_error": live_error,
    }

    html = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>VIDENICHI — The Lunar Archive</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=DM+Sans:wght@300;400;500;600&family=Playfair+Display:ital,wght@0,400;0,500;0,600;1,400;1,500&display=swap" rel="stylesheet">
<style>
:root{--bg:#080b12;--panel:#101722;--panel2:#131d29;--ink:#f1f0e9;--muted:#9ba7b4;--line:rgba(222,231,239,.14);--blue:#a9c5d8;--gold:#d6c6a0;--mono:'DM Mono',monospace;--sans:'DM Sans',sans-serif;--serif:'Playfair Display',serif}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:var(--bg);color:var(--ink);font-family:var(--sans);font-weight:300;overflow-x:hidden}
a{color:inherit;text-decoration:none}button,input{font:inherit}
.noise{position:fixed;inset:0;pointer-events:none;z-index:20;opacity:.035;background-image:url("data:image/svg+xml,%3Csvg viewBox='0 0 180 180' xmlns='http://www.w3.org/2000/svg'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='.8' numOctaves='3' stitchTiles='stitch'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)' opacity='.5'/%3E%3C/svg%3E")}
.topbar{position:fixed;z-index:30;top:0;left:0;width:100%;padding:19px 5.5vw;display:flex;align-items:center;justify-content:space-between;background:linear-gradient(180deg,rgba(8,11,18,.94),rgba(8,11,18,.55));backdrop-filter:blur(12px);border-bottom:1px solid rgba(255,255,255,.06)}
.brand{font:500 13px var(--mono);letter-spacing:.17em}.brand span{color:var(--blue)}.nav{display:flex;gap:clamp(12px,2.3vw,34px);align-items:center}.nav a{font:10px var(--mono);letter-spacing:.08em;color:#b6c0c9;transition:color .3s}.nav a:hover,.nav a.active{color:#fff}.nav a.active:after{content:'';display:block;height:1px;background:var(--gold);margin-top:6px}
.menu-toggle{display:none;color:var(--ink);background:none;border:0;font:11px var(--mono)}
main{width:100%}.wrap{width:min(1160px,89vw);margin:auto}.eyebrow{font:10px var(--mono);letter-spacing:.2em;text-transform:uppercase;color:var(--blue)}.serif{font-family:var(--serif);font-weight:400}.section{position:relative;padding:140px 0 120px;border-top:1px solid var(--line);overflow:hidden}.section-head{display:flex;justify-content:space-between;align-items:end;gap:25px;margin-bottom:55px}.section-no{font:11px var(--mono);color:var(--gold);letter-spacing:.15em}.section h2{font:400 clamp(42px,6vw,76px)/1.02 var(--serif);margin:13px 0 0;letter-spacing:-.035em}.section-intro{max-width:390px;color:var(--muted);font-size:14px;line-height:1.8}
.hero{min-height:100vh;display:flex;align-items:center;position:relative;padding:140px 0 90px;overflow:hidden}.hero:before{content:'';position:absolute;width:65vw;height:65vw;right:-14vw;top:4vh;border-radius:50%;background:radial-gradient(circle,rgba(97,135,164,.14),transparent 66%);filter:blur(12px)}
.hero-grid{display:grid;grid-template-columns:1.05fr .95fr;align-items:center;gap:5vw;position:relative;z-index:1}.hero-kicker{font:10px var(--mono);letter-spacing:.22em;color:var(--gold);margin-bottom:28px}.hero h1{font:400 clamp(62px,9vw,126px)/.88 var(--serif);letter-spacing:-.055em;margin:0 0 30px}.hero h1 em{color:var(--blue);font-weight:400}.hero-copy{max-width:460px;color:#aeb9c4;font-size:15px;line-height:1.9}.hero-meta{display:flex;align-items:center;gap:22px;margin-top:38px}.line-link{font:10px var(--mono);letter-spacing:.13em;text-transform:uppercase;border-bottom:1px solid var(--gold);padding-bottom:9px;color:var(--ink)}.hero-index{font:10px var(--mono);color:#778594;letter-spacing:.12em}
.moon-stage{height:min(62vw,600px);min-height:380px;display:grid;place-items:center;position:relative}.moon-orbit{width:min(39vw,440px);height:min(39vw,440px);min-width:280px;min-height:280px;border:1px solid rgba(180,203,220,.14);border-radius:50%;position:absolute;animation:orbit 60s linear infinite}.moon-orbit:before,.moon-orbit:after{content:'';position:absolute;width:5px;height:5px;background:var(--gold);border-radius:50%;top:17%;left:14%;box-shadow:0 0 12px var(--gold)}.moon-orbit:after{top:78%;left:83%;width:3px;height:3px;background:var(--blue)}@keyframes orbit{to{transform:rotate(360deg)}}
.moon{width:min(31vw,350px);height:min(31vw,350px);min-width:220px;min-height:220px;border-radius:50%;position:relative;overflow:hidden;background:radial-gradient(circle at 33% 29%,#f1eee4 0%,#c7c9c7 34%,#777f85 67%,#313d49 100%);box-shadow:inset -34px -22px 60px rgba(0,0,0,.65),inset 12px 9px 24px rgba(255,255,255,.38),0 0 90px rgba(155,190,213,.17);animation:float 7s ease-in-out infinite}
.moon:before{content:'';position:absolute;inset:0;background:radial-gradient(ellipse at 30% 36%,transparent 0 5%,rgba(70,76,79,.14) 5.5% 7%,transparent 7.5%),radial-gradient(circle at 65% 25%,rgba(68,74,77,.22) 0 8%,transparent 8.5%),radial-gradient(circle at 45% 67%,rgba(60,66,70,.2) 0 12%,transparent 12.5%),radial-gradient(circle at 77% 70%,rgba(60,66,70,.2) 0 5%,transparent 5.5%),radial-gradient(circle at 22% 77%,rgba(60,66,70,.16) 0 4%,transparent 4.5%),radial-gradient(circle at 52% 44%,rgba(255,255,255,.18) 0 3%,transparent 3.5%);mix-blend-mode:multiply;opacity:.8}
.moon:after{content:'';position:absolute;inset:0;background:linear-gradient(90deg,rgba(0,0,0,.0) 35%,rgba(0,0,0,.3) 100%);border-radius:50%}
@keyframes float{50%{transform:translateY(-13px)}}
.moon-caption{position:absolute;bottom:6%;right:0;font:10px var(--mono);color:#8797a6;letter-spacing:.1em}
.live-strip{border-top:1px solid var(--line);border-bottom:1px solid var(--line);padding:26px 0;display:grid;grid-template-columns:repeat(4,1fr);gap:20px}.live-item{padding-left:20px;border-left:1px solid var(--line)}.live-label{font:9px var(--mono);letter-spacing:.15em;color:#8493a1;text-transform:uppercase}.live-value{font:clamp(20px,2.4vw,30px) var(--serif);margin-top:9px}.live-sub{font:10px var(--mono);color:#83909b;margin-top:5px}
.prose{font-size:15px;line-height:1.9;color:#aeb9c4;max-width:650px}.two-col{display:grid;grid-template-columns:1fr 1fr;gap:7vw;align-items:center}.feature-number{font:clamp(90px,15vw,190px)/.8 var(--serif);color:rgba(169,197,216,.12);letter-spacing:-.08em}.data-panel{background:linear-gradient(135deg,#111a25,#0d131c);border:1px solid var(--line);padding:30px;position:relative}.data-panel:before{content:'';position:absolute;top:0;left:30px;width:50px;height:1px;background:var(--gold)}.panel-top{display:flex;justify-content:space-between;gap:15px;margin-bottom:28px}.small-mono{font:10px var(--mono);letter-spacing:.12em;color:#9aabba}.status-dot{display:inline-block;width:6px;height:6px;border-radius:50%;background:#a7cba9;margin-right:7px;box-shadow:0 0 10px #a7cba9}.bar-track{height:3px;background:#273442;margin:18px 0 8px}.bar-fill{height:100%;background:linear-gradient(90deg,#6f91a9,#d5c6a4);width:0;transition:width 1s}.chart-wrap{height:250px;margin-top:25px}.chart-wrap canvas{width:100%;height:100%}
.sim-box{display:grid;grid-template-columns:.8fr 1.2fr;gap:5vw;align-items:center}.sim-moon-wrap{min-height:370px;display:grid;place-items:center;background:radial-gradient(circle,rgba(124,157,180,.1),transparent 67%);border:1px solid var(--line)}.sim-moon{width:220px;height:220px;border-radius:50%;background:radial-gradient(circle at 32% 28%,#f2efe5,#aeb6b9 55%,#35414b);box-shadow:inset -32px -18px 45px rgba(0,0,0,.65),0 0 60px rgba(169,197,216,.12);position:relative;overflow:hidden}.sim-moon:after{content:'';position:absolute;inset:0;background:linear-gradient(90deg,transparent 0%,rgba(4,8,14,.88) 100%);border-radius:50%;transition:opacity .3s}.sim-controls{display:grid;gap:22px}.field label{display:block;font:10px var(--mono);letter-spacing:.14em;color:#98a7b5;margin-bottom:10px;text-transform:uppercase}.field input{width:100%;background:#111a24;border:1px solid var(--line);color:var(--ink);padding:13px 14px;outline:none}.sim-result{display:flex;gap:35px;flex-wrap:wrap;border-top:1px solid var(--line);padding-top:22px}.result-num{font:30px var(--serif)}.result-caption{font:9px var(--mono);color:#8b9aa8;letter-spacing:.1em;margin-top:4px}
.calendar-grid{display:grid;grid-template-columns:1fr 1fr;gap:25px}.calendar-note{font-size:12px;color:var(--muted);line-height:1.8}.table-wrap{overflow:auto;max-height:360px;border:1px solid var(--line);margin-top:25px}table{width:100%;border-collapse:collapse;font:11px var(--mono)}th,td{text-align:left;padding:13px 15px;border-bottom:1px solid var(--line);white-space:nowrap}th{color:var(--gold);font-weight:400;position:sticky;top:0;background:#101722}td{color:#b8c3cc}
.ml-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:15px;margin:35px 0}.ml-card{padding:24px;border:1px solid var(--line);background:#101722}.ml-card .metric{font:36px var(--serif);margin:12px 0 5px}.ml-card p{font-size:11px;color:var(--muted);line-height:1.6;margin:0}.code-block{background:#0d141d;border:1px solid var(--line);padding:25px;font:11px/2 var(--mono);color:#a9c5d8;overflow:auto}.flow{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;align-items:stretch;margin-top:45px}.flow-step{border:1px solid var(--line);padding:22px 15px;min-height:150px;background:linear-gradient(160deg,#121d28,#0b1119);position:relative}.flow-step:not(:last-child):after{content:'→';position:absolute;right:-13px;top:48%;z-index:2;color:var(--gold);font:16px var(--mono)}.flow-step b{display:block;font:10px var(--mono);color:var(--gold);margin-bottom:18px}.flow-step span{font:16px var(--serif);line-height:1.4}.flow-step small{display:block;color:var(--muted);font-size:10px;line-height:1.5;margin-top:10px}
.docs-grid{display:grid;grid-template-columns:repeat(2,1fr);gap:1px;background:var(--line);border:1px solid var(--line);margin-top:35px}.doc{background:var(--bg);padding:27px}.doc h3{font:22px var(--serif);margin:0 0 12px}.doc p{font-size:12px;line-height:1.8;color:var(--muted);margin:0}
footer{padding:55px 0 35px;border-top:1px solid var(--line)}.footer-row{display:flex;justify-content:space-between;gap:20px;align-items:end}.footer-brand{font:20px var(--serif)}.footer-note{font:9px var(--mono);letter-spacing:.12em;color:#758493;text-align:right}
.reveal{opacity:1;transform:none}
@media(max-width:800px){.topbar{padding:16px 5vw}.menu-toggle{display:block}.nav{display:none;position:absolute;top:58px;left:0;width:100%;padding:20px 5vw;background:#0b111a;border-bottom:1px solid var(--line);flex-wrap:wrap}.nav.open{display:flex}.hero-grid,.two-col,.sim-box,.calendar-grid{grid-template-columns:1fr}.hero{padding-top:130px}.moon-stage{height:390px;min-height:0}.moon{width:245px;height:245px}.moon-orbit{width:310px;height:310px}.section{padding:95px 0 85px}.section-head{display:block;margin-bottom:35px}.section-intro{margin-top:20px}.live-strip{grid-template-columns:1fr 1fr}.live-item{padding:10px 0 10px 14px}.ml-grid{grid-template-columns:1fr 1fr}.flow{grid-template-columns:1fr}.flow-step{min-height:0}.flow-step:not(:last-child):after{content:'↓';right:50%;top:auto;bottom:-18px}.footer-row{display:block}.footer-note{text-align:left;margin-top:20px}}
@media(max-width:460px){.ml-grid{grid-template-columns:1fr}.hero h1{font-size:62px}.moon-stage{height:320px}.moon{width:220px;height:220px}.moon-orbit{width:280px;height:280px}.live-value{font-size:21px}}
</style>
</head>
<body>
<div class="noise"></div>
<header class="topbar">
  <a class="brand" href="#top">VIDENICHI<span> / </span>MOON PHASE</a>
  <button class="menu-toggle" id="menuToggle">MENU +</button>
  <nav class="nav" id="nav">
    <a href="#overview" class="active">OVERVIEW</a><a href="#simulator">SIMULATOR</a><a href="#calendar">CALENDAR</a><a href="#algorithm">ALGORITHM</a><a href="#system">SYSTEM</a><a href="#documentation">DOCUMENTATION</a>
  </nav>
</header>
<main id="top">
<section class="hero" id="overview">
 <div class="wrap hero-grid">
  <div class="hero-copy-block">
   <div class="hero-kicker">AN EXPLORATION OF THE LUNAR CYCLE · 2026</div>
   <h1>THE MOON,<br><em>IN MOTION.</em></h1>
   <p class="hero-copy">A closer look at the changing face of the Moon. Explore live astronomical data, simulate lunar phases, and discover the patterns behind its motion.</p>
   <div class="hero-meta"><a class="line-link" href="#simulator">EXPLORE THE CYCLE ↓</a><span class="hero-index">01 — 06 / LUNAR ARCHIVE</span></div>
  </div>
  <div class="moon-stage"><div class="moon-orbit"></div><div class="moon" aria-label="Moon illustration"></div><div class="moon-caption">EARTH'S NATURAL SATELLITE / 01</div></div>
 </div>
</section>
<section class="wrap" style="padding:0 0 65px">
 <div class="live-strip">
  <div class="live-item"><div class="live-label">Current phase</div><div class="live-value" id="livePhase">—</div><div class="live-sub">NASA / JPL HORIZONS</div></div>
  <div class="live-item"><div class="live-label">Illuminated</div><div class="live-value" id="liveIllum">—</div><div class="live-sub">VISIBLE LUNAR DISC</div></div>
  <div class="live-item"><div class="live-label">Earth–Moon distance</div><div class="live-value" id="liveDistance">—</div><div class="live-sub">KILOMETRES</div></div>
  <div class="live-item"><div class="live-label">Phase angle</div><div class="live-value" id="liveAngle">—</div><div class="live-sub">DEGREES</div></div>
 </div>
 <div class="small-mono" style="margin-top:15px" id="updatedAt">WAITING FOR EPHEMERIS DATA</div>
 <div id="liveError" style="color:#d9a7a0;font-size:12px;margin-top:10px"></div>
</section>

<section class="section" id="simulator">
 <div class="wrap">
  <div class="section-head"><div><div class="section-no">02 / INTERACTIVE EXPERIENCE</div><h2>Moon Simulator</h2></div><p class="section-intro">Move through time and watch the illuminated portion of the Moon change. The simulator estimates the phase from the synodic cycle.</p></div>
  <div class="sim-box">
   <div class="sim-moon-wrap"><div class="sim-moon" id="simMoon"></div></div>
   <div class="sim-controls">
    <div class="field"><label for="simDate">Select a date</label><input type="date" id="simDate"></div>
    <div class="field"><label for="simTime">Select time (UTC)</label><input type="time" id="simTime" value="12:00"></div>
    <div class="sim-result"><div><div class="result-num" id="simPhase">—</div><div class="result-caption">ESTIMATED PHASE</div></div><div><div class="result-num" id="simPercent">—</div><div class="result-caption">ILLUMINATION</div></div></div>
    <p class="calendar-note">For an exact ephemeris at a selected time, use the NASA/JPL Horizons source. This visual simulator is an educational approximation based on the synodic cycle.</p>
   </div>
  </div>
 </div>
</section>

<section class="section" id="calendar">
 <div class="wrap">
  <div class="section-head"><div><div class="section-no">03 / DATA & VISUALIZATION</div><h2>Lunar Calendar</h2></div><p class="section-intro">A record of the lunar cycle. Live ephemeris is shown alongside the historical dataset supplied for this project.</p></div>
  <div class="calendar-grid">
   <div class="data-panel"><div class="panel-top"><span class="small-mono">LIVE ILLUMINATION</span><span class="small-mono"><i class="status-dot"></i>UPDATED</span></div><div class="serif" style="font-size:48px" id="calendarIllum">—</div><div class="bar-track"><div class="bar-fill" id="illumBar"></div></div><div class="small-mono" id="calendarPhase">CURRENT LUNAR PHASE</div></div>
   <div class="data-panel"><div class="panel-top"><span class="small-mono">NEXT 24 HOURS</span><span class="small-mono">EPHEMERIS TREND</span></div><div class="chart-wrap"><canvas id="forecastChart"></canvas></div></div>
  </div>
  <div style="margin-top:55px"><div class="eyebrow">HISTORICAL RECORD</div><h3 class="serif" style="font-size:30px;font-weight:400">The dataset archive</h3><p class="calendar-note" id="excelNote">Excel archive status.</p><div class="table-wrap"><table id="historyTable"><thead><tr><th>DATE</th><th>PHASE</th><th>ILLUMINATION</th></tr></thead><tbody><tr><td colspan="3">Historical dataset will appear here when available.</td></tr></tbody></table></div></div>
 </div>
</section>

<section class="section" id="algorithm">
 <div class="wrap">
  <div class="section-head"><div><div class="section-no">04 / MACHINE LEARNING</div><h2>Algorithm & Coding</h2></div><p class="section-intro">A learning model estimates lunar illumination and phase category. Its output is placed beside the current ephemeris value for comparison.</p></div>
  <div class="data-panel"><div class="panel-top"><span class="small-mono">PREDICTION / ACTUAL COMPARISON</span><span class="small-mono">RANDOM FOREST</span></div>
   <div class="ml-grid">
    <div class="ml-card"><div class="small-mono">ML PREDICTION</div><div class="metric" id="mlPrediction">—</div><p>Estimated illumination percentage</p></div>
    <div class="ml-card"><div class="small-mono">HORIZONS ACTUAL</div><div class="metric" id="mlActual">—</div><p>Current ephemeris illumination</p></div>
    <div class="ml-card"><div class="small-mono">ABSOLUTE DIFFERENCE</div><div class="metric" id="mlDifference">—</div><p>Difference in percentage points</p></div>
   </div>
   <div class="small-mono" id="mlPhase">PREDICTED PHASE: —</div>
  </div>
  <div class="eyebrow" style="margin-top:55px">MODEL EVALUATION</div>
  <div class="ml-grid">
   <div class="ml-card"><div class="small-mono">MAE</div><div class="metric" id="mae">—</div><p>Mean Absolute Error · percentage points</p></div>
   <div class="ml-card"><div class="small-mono">RMSE</div><div class="metric" id="rmse">—</div><p>Root Mean Squared Error · percentage points</p></div>
   <div class="ml-card"><div class="small-mono">PHASE ACCURACY</div><div class="metric" id="accuracy">—</div><p>Classification accuracy on held-out data</p></div>
  </div>
  <pre class="code-block"># Simplified model workflow

1. Retrieve daily lunar ephemeris from NASA / JPL Horizons
2. Build cyclical features from the synodic lunar cycle
3. Split observations chronologically: 80% training / 20% testing
4. Train a Random Forest Regressor for illumination
5. Train a Random Forest Classifier for phase category
6. Compare the current prediction with the Horizons value</pre>
  <p class="calendar-note" id="trainingInfo" style="margin-top:15px"></p>
 </div>
</section>

<section class="section" id="system">
 <div class="wrap">
  <div class="section-head"><div><div class="section-no">05 / SYSTEM ARCHITECTURE</div><h2>System Design</h2></div><p class="section-intro">From astronomical source to an experience that can be explored. The workflow keeps live observations, machine learning, and historical records separate.</p></div>
  <div class="flow">
   <div class="flow-step"><b>01 / SOURCE</b><span>NASA / JPL Horizons</span><small>Astronomical ephemeris API</small></div>
   <div class="flow-step"><b>02 / PROCESS</b><span>Data processing</span><small>Illumination, distance, phase angle</small></div>
   <div class="flow-step"><b>03 / MODEL</b><span>Machine Learning</span><small>Random Forest prediction</small></div>
   <div class="flow-step"><b>04 / ANALYSIS</b><span>Prediction vs actual</span><small>Evaluation and comparison</small></div>
   <div class="flow-step"><b>05 / INTERFACE</b><span>VIDENICHI website</span><small>Overview, simulator, calendar</small></div>
  </div>
  <div class="prose" style="margin-top:35px">The Excel workbook is connected only to the historical archive in Lunar Calendar. It does not supply the live values and is not used as the Machine Learning training source.</div>
 </div>
</section>

<section class="section" id="documentation">
 <div class="wrap">
  <div class="section-head"><div><div class="section-no">06 / PROJECT NOTES</div><h2>Documentation</h2></div><p class="section-intro">The methods and references behind the project, presented in one place.</p></div>
  <div class="docs-grid">
   <div class="doc"><h3>About the project</h3><p>VIDENICHI MOON PHASE explores lunar phases through astronomical ephemeris, interactive simulation, historical visualization, and machine learning.</p></div>
   <div class="doc"><h3>Data source</h3><p>NASA / JPL Horizons provides computed ephemeris values for lunar illumination, Earth–Moon distance, and phase angle. The group Excel workbook is used as a historical display archive.</p></div>
   <div class="doc"><h3>Method</h3><p>Synodic-cycle features are used to train Random Forest regression and classification models. The live prediction is compared with the current Horizons ephemeris.</p></div>
   <div class="doc"><h3>Scientific note</h3><p>Horizons provides calculated astronomical ephemerides for requested times, not a continuous telescope feed. The simulator's visual phase estimate is educational; use Horizons for precise ephemeris values.</p></div>
   <div class="doc"><h3>Project team</h3><p>Add the names of the project members and their respective contributions here.</p></div>
   <div class="doc"><h3>Refresh cycle</h3><p>The live section requests updated ephemeris every five minutes while the Streamlit application is active and reachable.</p></div>
  </div>
 </div>
</section>
</main>
<footer><div class="wrap footer-row"><div><div class="footer-brand">VIDENICHI <span style="color:var(--blue)">MOON PHASE</span></div><div class="small-mono" style="margin-top:10px">A LUNAR DATA EXPLORATION</div></div><div class="footer-note">ASTRONOMICAL DATA · SIMULATION · MACHINE LEARNING<br>2026 / GROUP PROJECT</div></div></footer>

<script src="https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.5/gsap.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.5/ScrollTrigger.min.js"></script>
<script src="https://unpkg.com/lenis@1.1.20/dist/lenis.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<script>
const DATA = __DATA__;
const $ = id => document.getElementById(id);
function setText(id,value){const el=$(id);if(el)el.textContent=value}
function phaseFor(date){
 const epoch=Date.UTC(2000,0,6,18,14), syn=29.530588853;
 const days=(date.getTime()-epoch)/86400000, cycle=((days/syn)%1+1)%1;
 const names=['New Moon','Waxing Crescent','First Quarter','Waxing Gibbous','Full Moon','Waning Gibbous','Last Quarter','Waning Crescent'];
 const illum=(1-Math.cos(2*Math.PI*cycle))/2*100;
 return {phase:names[Math.min(7,Math.floor(cycle*8))],illum,cycle};
}
function renderLive(){
 const d=DATA.live||{};
 if(!d.time){setText('liveError','Live ephemeris is temporarily unavailable. '+(DATA.live_error||''));return}
 setText('livePhase',d.phase);setText('liveIllum',d.illumination.toFixed(2)+'%');
 setText('liveDistance',Math.round(d.distance).toLocaleString('en-US'));setText('liveAngle',d.angle.toFixed(2)+'°');
 setText('updatedAt','LAST EPHEMERIS UPDATE · '+d.time);
 setText('calendarIllum',d.illumination.toFixed(2)+'%');setText('calendarPhase',d.phase.toUpperCase());
 $('illumBar').style.width=d.illumination+'%';
 setText('mlPrediction',d.prediction.toFixed(2)+'%');setText('mlActual',d.illumination.toFixed(2)+'%');setText('mlDifference',d.difference.toFixed(2)+' pp');
 setText('mlPhase','PREDICTED PHASE: '+d.predicted_phase);
 const m=DATA.model||{};setText('mae',m.mae==null?'—':m.mae.toFixed(2));setText('rmse',m.rmse==null?'—':m.rmse.toFixed(2));setText('accuracy',m.accuracy==null?'—':m.accuracy.toFixed(1)+'%');
 if(m.records)setText('trainingInfo',`Trained with ${m.records.toLocaleString()} NASA/JPL records · test records ${m.test_records.toLocaleString()} · ${m.start} to ${m.end}.`);
}
renderLive();
setText('excelNote',DATA.excel_note||'Historical workbook status unavailable.');
if(DATA.history&&DATA.history.length){
 const body=$('historyTable').querySelector('tbody');body.innerHTML='';
 const keys=Object.keys(DATA.history[0]);const dateKey=keys.find(k=>/date|tanggal/i.test(k))||keys[0];
 const phaseKey=keys.find(k=>/phase|fase/i.test(k));
 const illumKey=keys.find(k=>/illum|penerangan|persen/i.test(k));
 DATA.history.slice(0,120).forEach(row=>{const tr=document.createElement('tr');[row[dateKey],phaseKey?row[phaseKey]:'—',illumKey?row[illumKey]:'—'].forEach(v=>{const td=document.createElement('td');td.textContent=v==null?'—':String(v);tr.appendChild(td)});body.appendChild(tr)});
}
const forecast=DATA.forecast||[];
if(forecast.length&&window.Chart){new Chart($('forecastChart'),{type:'line',data:{labels:forecast.map(x=>x.time),datasets:[{data:forecast.map(x=>x.illumination),borderColor:'#a9c5d8',backgroundColor:'rgba(169,197,216,.10)',fill:true,tension:.38,pointRadius:0,borderWidth:2}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false}},scales:{x:{ticks:{color:'#7f8e9c',maxTicksLimit:6},grid:{display:false}},y:{min:0,max:100,ticks:{color:'#7f8e9c',callback:v=>v+'%'},grid:{color:'rgba(255,255,255,.07)'}}}}})}
const dateInput=$('simDate');dateInput.value=new Date().toISOString().slice(0,10);
function updateSim(){
 const date=new Date(dateInput.value+'T'+($('simTime').value||'12:00')+':00Z');const result=phaseFor(date);
 setText('simPhase',result.phase);setText('simPercent',result.illum.toFixed(1)+'%');
 const dark=1-result.illum/100;$('simMoon').style.setProperty('--dark',dark);
 $('simMoon').style.setProperty('filter',`brightness(${.45+result.illum/180})`);
 $('simMoon').style.setProperty('clip-path',`ellipse(${Math.max(8,result.illum/2)}% 50% at 50% 50%)`);
 $('simMoon').style.background=`radial-gradient(circle at 32% 28%,#f2efe5,#aeb6b9 55%,#35414b)`;
 $('simMoon').style.opacity='.95';
 $('simMoon').style.boxShadow=`inset -${Math.round(32+dark*65)}px -18px 45px rgba(0,0,0,.7),0 0 60px rgba(169,197,216,.12)`;
}
dateInput.addEventListener('change',updateSim);$('simTime').addEventListener('change',updateSim);updateSim();
$('menuToggle').addEventListener('click',()=>$('nav').classList.toggle('open'));
document.querySelectorAll('.nav a').forEach(a=>a.addEventListener('click',()=>$('nav').classList.remove('open')));
if(window.Lenis){
 const lenis=new Lenis({duration:1.15,easing:t=>Math.min(1,1.001-Math.pow(2,-10*t)),smoothWheel:true});
 lenis.on('scroll',()=>{if(window.ScrollTrigger)ScrollTrigger.update()});
 const raf=time=>{lenis.raf(time);requestAnimationFrame(raf)};requestAnimationFrame(raf);
}
if(window.gsap&&window.ScrollTrigger){
 gsap.registerPlugin(ScrollTrigger);
 gsap.utils.toArray('.section-head,.data-panel,.ml-card,.flow-step,.doc,.sim-moon-wrap').forEach((el,i)=>{
  gsap.fromTo(el,{y:34,opacity:0},{y:0,opacity:1,duration:.85,ease:'power2.out',scrollTrigger:{trigger:el,start:'top 88%',once:true},delay:(i%3)*.06});
 });
 gsap.to('.moon-stage',{y:55,ease:'none',scrollTrigger:{trigger:'.hero',start:'top top',end:'bottom top',scrub:1}});
 gsap.utils.toArray('.section').forEach(section=>ScrollTrigger.create({trigger:section,start:'top 40%',end:'bottom 40%',onEnter:()=>activate(section.id),onEnterBack:()=>activate(section.id)}));
}
function activate(id){document.querySelectorAll('.nav a').forEach(a=>a.classList.toggle('active',a.getAttribute('href')==='#'+id))}
</script>
</body></html>"""
    html = html.replace("__DATA__", _json_safe(page_data))
    components.html(html, height=9800, scrolling=False)

render_videnichi()
