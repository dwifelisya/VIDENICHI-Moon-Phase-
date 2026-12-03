import csv
import io
import html as html_lib
import json
import math
import re
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="VIDENICHI — The Lunar Archive",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# app.py dan dataset_moon_phase.xlsx berada di folder yang sama.
APP_DIR = Path(__file__).parent
# Menerima nama workbook yang sudah diganti: pilih file .xlsx yang tersedia.
_excel_files = sorted(
    f for f in APP_DIR.glob("*.xlsx")
    if not f.name.startswith("~$") and f.name.lower() != "requirements.xlsx"
)
DATA_FILE = next((f for f in _excel_files if f.name.lower() == "dataset_moon_phase.xlsx"),
                 _excel_files[0] if _excel_files else APP_DIR / "dataset_moon_phase.xlsx")
LOCAL_TZ = ZoneInfo("Asia/Jakarta")


def find_column(columns, keywords):
    for column in columns:
        name = str(column).strip().lower().replace("_", " ").replace("-", " ")
        if any(word in name for word in keywords):
            return column
    return None


@st.cache_data
def load_data(file_path, modified_time):
    path = Path(file_path)
    if not path.exists():
        return pd.DataFrame(), "File Excel dataset tidak ditemukan. Upload file .xlsx ke folder yang sama dengan app.py."

    try:
        sheets = pd.read_excel(path, sheet_name=None)
    except Exception as exc:
        return pd.DataFrame(), f"Excel gagal dibaca: {exc}"

    best = None
    best_score = -1
    best_cols = None

    for sheet_name, frame in sheets.items():
        if frame is None or frame.empty:
            continue
        date_col = find_column(frame.columns, ["tanggal", "date", "datetime", "time"])
        phase_col = find_column(frame.columns, ["fase bulan", "moon phase", "phase", "fase"])
        illum_col = find_column(frame.columns, ["iluminasi", "illumination", "illuminated", "illum"])
        dist_col = find_column(frame.columns, ["jarak bulan", "moon distance", "distance", "range"])

        if date_col is None:
            continue

        score = 2 + (3 if phase_col is not None else 0)
        score += 2 if illum_col is not None else 0
        score += 1 if dist_col is not None else 0

        if score > best_score:
            best_score = score
            best = frame.copy()
            best_cols = (date_col, phase_col, illum_col, dist_col, sheet_name)

    if best is None:
        return pd.DataFrame(), "Tidak menemukan kolom tanggal pada sheet Excel."

    date_col, phase_col, illum_col, dist_col, sheet_name = best_cols
    result = pd.DataFrame()
    result["date"] = pd.to_datetime(best[date_col], errors="coerce")
    result["phase"] = (
        best[phase_col].astype("string").fillna("Unknown")
        if phase_col is not None else "Unknown"
    )
    result["illumination"] = (
        pd.to_numeric(best[illum_col], errors="coerce")
        if illum_col is not None else pd.NA
    )
    result["distance"] = (
        pd.to_numeric(best[dist_col], errors="coerce")
        if dist_col is not None else pd.NA
    )

    result = result.dropna(subset=["date"]).sort_values("date").reset_index(drop=True)
    result["date"] = result["date"].dt.strftime("%Y-%m-%d")
    if result.empty:
        return pd.DataFrame(), f"Tidak ada tanggal valid di sheet {sheet_name}."

    # Jika kolom fase kosong/tidak tersedia, isi label estimasi dari tanggal.
    # Label asli Excel tetap dipakai jika memang tersedia.
    reference_new_moon = datetime(2000, 1, 6, 18, 14, tzinfo=ZoneInfo("UTC"))
    def phase_for_record(row):
        value = str(row["phase"]).strip()
        if value and value.lower() not in {"unknown", "nan", "none", "<na>"}:
            return value
        day = datetime.fromisoformat(str(row["date"])).replace(tzinfo=ZoneInfo("UTC"))
        age = ((day - reference_new_moon).total_seconds() / 86400) % 29.530588853
        return phase_from_age(age)
    result["phase"] = result.apply(phase_for_record, axis=1)

    # Samakan iluminasi ke persen jika workbook menyimpan pecahan 0–1.
    illum_numeric = pd.to_numeric(result["illumination"], errors="coerce")
    valid_illum = illum_numeric.dropna()
    if not valid_illum.empty and valid_illum.max() <= 1.01:
        result["illumination"] = illum_numeric * 100

    return result, f"Data berhasil dibaca dari sheet: {sheet_name}"


def phase_from_age(age):
    """Nama fase perkiraan dari umur siklus sinodis."""
    limits = [1.845, 5.536, 9.226, 12.915, 16.606, 20.296, 23.987, 27.677]
    names = [
        "New Moon", "Waxing Crescent", "First Quarter", "Waxing Gibbous",
        "Full Moon", "Waning Gibbous", "Last Quarter", "Waning Crescent",
        "New Moon",
    ]
    for i, limit in enumerate(limits):
        if age < limit:
            return names[i]
    return names[-1]


@st.cache_data
def load_sim_data(file_path, modified_time):
    """Read the same daily JPL workbook rows used by the 3D simulator."""
    path = Path(file_path)
    if not path.exists():
        return []
    try:
        sheets = pd.read_excel(path, sheet_name=None)
        moon = sheets.get("Data Bulan", pd.DataFrame()).copy()
        sun = sheets.get("Data Matahari", pd.DataFrame()).copy()
        processed = sheets.get("Data Hasil Pengolahan", pd.DataFrame()).copy()
        if moon.empty or sun.empty or processed.empty:
            return []
        for frame in (moon, sun, processed):
            frame["_date"] = pd.to_datetime(frame.iloc[:, 0], errors="coerce").dt.strftime("%Y-%m-%d")
        moon = moon.dropna(subset=["_date"]).drop_duplicates("_date").set_index("_date")
        sun = sun.dropna(subset=["_date"]).drop_duplicates("_date").set_index("_date")
        processed = processed.dropna(subset=["_date"]).drop_duplicates("_date").set_index("_date")
        phase_map = {
            "New Moon": 0, "Waxing Crescent": 1, "First Quarter": 2,
            "Waxing Gibbous": 3, "Full Moon": 4, "Waning Gibbous": 5,
            "Last Quarter": 6, "Third Quarter": 6, "Waning Crescent": 7,
        }
        output = []
        for date, row in processed.iterrows():
            if date not in moon.index or date not in sun.index:
                continue
            mr, sr = moon.loc[date], sun.loc[date]
            phase = str(row.get("Fase Bulan", "New Moon")).strip()
            def number(value, default=0.0):
                parsed = pd.to_numeric(value, errors="coerce")
                return float(parsed) if pd.notna(parsed) else default
            output.append({
                "date": date,
                "ill": number(row.get("Iluminasi (%)")),
                "ang": number(row.get("Sudut fase Bulan (derajat)")),
                "dist": number(row.get("Jarak Bulan (km)"), number(mr.get("Jarak (km)"))),
                "ph": phase_map.get(phase, 0),
                "m": [number(mr.get("X (km)")), number(mr.get("Y (km)")), number(mr.get("Z (km)"))],
                "s": [number(sr.get("X (km)")), number(sr.get("Y (km)")), number(sr.get("Z (km)"))],
            })
        return output
    except Exception:
        return []

modified_time = DATA_FILE.stat().st_mtime if DATA_FILE.exists() else 0
df, status = load_data(str(DATA_FILE), modified_time)
records = df.to_dict(orient="records") if not df.empty else []
data_json = json.dumps(records, ensure_ascii=False, default=str)
sim_records = load_sim_data(str(DATA_FILE), modified_time)
sim_data_json = json.dumps(sim_records, ensure_ascii=False, separators=(",", ":"))

now_local = datetime.now(LOCAL_TZ).replace(second=0, microsecond=0)
reference_new_moon = datetime(2000, 1, 6, 18, 14, tzinfo=ZoneInfo("UTC"))
utc_now = now_local.astimezone(ZoneInfo("UTC"))
age_days = ((utc_now - reference_new_moon).total_seconds() / 86400) % 29.530588853
illumination = (1 - math.cos(2 * math.pi * age_days / 29.530588853)) * 50
live_data = {
    "phase": phase_from_age(age_days),
    "age": age_days,
    "illumination": illumination,
    "distance": None,
    "phase_angle": None,
    "timestamp": now_local.strftime("%Y-%m-%d %H:%M"),
    "source": "Astronomical lunar-cycle calculation",
}
live_error = ""

live_json = json.dumps(live_data, ensure_ascii=False) if live_data else "null"

st.markdown(
    """
    <style>
    [data-testid="stHeader"],[data-testid="stToolbar"],#MainMenu,footer
    {visibility:hidden;height:0}
    .stApp{background:#efede7}
    .block-container{padding:0!important;max-width:100%!important}
    iframe{border:0}
    </style>
    """,
    unsafe_allow_html=True,
)

if df.empty:
    st.warning(status)
    st.caption(
        f"File yang dicari: {DATA_FILE.name}. Pastikan workbook .xlsx berada satu folder dengan app.py di branch Streamlit."
    )

html = r"""
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<link href="https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=DM+Sans:wght@300;400;500;600&family=Playfair+Display:ital,wght@0,400;0,500;0,600;1,400&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.5/gsap.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.5/ScrollTrigger.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<script src="https://unpkg.com/suncalc@1.9.0/suncalc.js"></script>
<style>
:root{--paper:#efede7;--ink:#242126;--muted:#77727a;--line:#d4cfd0;--purple:#75618f;--dark:#17151d;--serif:'Playfair Display',serif;--sans:'DM Sans',sans-serif;--mono:'DM Mono',monospace}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:var(--paper);color:var(--ink);font-family:var(--sans);overflow-x:hidden}a{color:inherit;text-decoration:none}button,input{font:inherit}
#progress{position:fixed;z-index:999;top:0;left:0;height:3px;width:0;background:var(--purple)}
nav{position:sticky;z-index:90;top:0;background:#efede7ed;backdrop-filter:blur(12px);border-bottom:1px solid var(--line);padding:15px 5%;display:flex;justify-content:space-between;align-items:center;gap:18px}
.brand{font:11px var(--mono);letter-spacing:2px;white-space:nowrap}.links{display:flex;gap:17px;font:10px var(--mono);letter-spacing:1px}.links a{opacity:.65;white-space:nowrap}.links a:hover{opacity:1;color:var(--purple)}
.lang{border:1px solid var(--ink);background:transparent;padding:8px 12px;font:10px var(--mono);cursor:pointer;white-space:nowrap}
.wrap{width:min(1160px,90%);margin:auto}.kicker{font:10px var(--mono);letter-spacing:2px;color:var(--muted)}
.hero{min-height:90vh;padding:9vh 0 45px;display:flex;flex-direction:column;justify-content:space-between}.hero-grid{display:grid;grid-template-columns:1fr 1fr;gap:5vw;align-items:center}
.hero h1{font:500 clamp(60px,9vw,130px)/.88 var(--serif);letter-spacing:-.06em;margin:25px 0}.hero h1 em{color:var(--purple);font-weight:400}
.copy{max-width:450px;color:var(--muted);font-size:14px;line-height:1.9}
.hero-art{height:min(60vw,550px);min-height:340px;background:radial-gradient(ellipse,#393244,#17151d 70%);display:grid;place-items:center;position:relative;overflow:hidden}
.stars{position:absolute;inset:0;background-image:radial-gradient(#fff 1px,transparent 1.5px);background-size:67px 67px;opacity:.35}
.orbit{position:absolute;width:80%;aspect-ratio:1;border:1px solid #d6c9e044;border-radius:50%;transform:rotate(-22deg)}.orbit:after{content:'';position:absolute;top:12%;left:15%;width:8px;height:8px;background:#e4d9f0;border-radius:50%;box-shadow:0 0 20px #fff}
/* Hanya visual Bulan yang diperbarui: tekstur kawah + terminator fase. */
.moon,.sim-moon{--illum:50;--wax:1;--shadow:50%;border-radius:50%;position:relative;isolation:isolate;overflow:hidden;
 background-color:#aaa5a9;
 background-image:
 radial-gradient(ellipse at 28% 24%,#f3eee5 0%,#d4cdd0 24%,transparent 48%),
 radial-gradient(circle at 28% 31%,#77717b 0 2.2%,#c9c1c2 2.6% 4.2%,transparent 4.6%),
 radial-gradient(circle at 63% 24%,#77717b 0 3.1%,#c9c1c2 3.5% 5.3%,transparent 5.7%),
 radial-gradient(circle at 72% 61%,#77717b 0 5%,#c9c1c2 5.4% 7.5%,transparent 8%),
 radial-gradient(circle at 39% 69%,#77717b 0 4%,#d0c9ca 4.4% 6.5%,transparent 7%),
 radial-gradient(circle at 49% 45%,#817b82 0 2.5%,#d6cfd0 2.9% 4.5%,transparent 4.9%),
 radial-gradient(circle at 18% 57%,#77717b 0 2.2%,#c9c1c2 2.6% 4%,transparent 4.5%),
 radial-gradient(circle at 55% 83%,#77717b 0 2.8%,#c9c1c2 3.2% 4.7%,transparent 5%),
 radial-gradient(circle at 80% 38%,#77717b 0 1.8%,#d2cbcd 2.2% 3.8%,transparent 4.2%),
 radial-gradient(circle at 45% 50%,#d8d1d0,#99929d 76%,#68616e 100%);
 box-shadow:inset -24px -18px 42px #15121e99,0 0 70px #d9cde433}
.moon{width:min(65%,350px);aspect-ratio:1}
.moon:before,.sim-moon:before{content:'';position:absolute;inset:0;border-radius:50%;z-index:2;pointer-events:none;
 background:#17151d;clip-path:ellipse(50% 50% at var(--shadow-x,50%) 50%);opacity:.94;mix-blend-mode:multiply}
.moon:after,.sim-moon:after{content:'';position:absolute;inset:0;border-radius:50%;z-index:3;pointer-events:none;
 background:radial-gradient(ellipse at 50% 50%,transparent 55%,#08070d 100%);box-shadow:inset -22px -12px 35px #08070d88}
.hero-art .moon{box-shadow:inset -38px -18px 65px #09080f,0 0 70px #d9cde433}
section{padding:110px 0}.head{display:flex;justify-content:space-between;align-items:end;gap:30px;margin-bottom:45px}
.title{font:500 clamp(40px,6vw,78px)/.98 var(--serif);letter-spacing:-.045em;margin:15px 0}.intro{max-width:360px;font-size:13px;line-height:1.9;color:var(--muted)}
.two{display:grid;grid-template-columns:1fr 1fr;gap:7vw;align-items:center}.dark-art{min-height:390px;background:radial-gradient(ellipse,#393244,#17151d 70%);display:grid;place-items:center;position:relative;overflow:hidden}
.quote{font:italic clamp(28px,4vw,48px)/1.2 var(--serif);margin:0 0 22px}
.phase-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:1px;background:var(--line);border:1px solid var(--line)}.phase{background:var(--paper);padding:23px;min-height:215px;transition:.3s}.phase:hover{background:#e7e2eb;transform:translateY(-4px)}
.phase small{font:10px var(--mono);color:var(--purple)}.phase h3{font:23px var(--serif);margin:18px 0 8px}.phase p{font-size:12px;line-height:1.7;color:var(--muted)}
.panel{background:var(--dark);color:#faf9f6;padding:35px}.panel input{background:transparent;color:white;border:1px solid #ffffff66;padding:11px}.panel button{color:white;border-color:#ffffff77}
.result{display:grid;grid-template-columns:repeat(3,1fr);gap:20px;border-top:1px solid #ffffff44;padding-top:25px;margin-top:25px}.result span{font:9px var(--mono);letter-spacing:1.5px;color:#bcb3c7}.result strong{display:block;font:25px var(--serif);margin-top:8px;overflow-wrap:anywhere}
.live-card{display:grid;grid-template-columns:190px 1fr;gap:30px;align-items:center;padding:0 0 28px;margin-bottom:28px;border-bottom:1px solid #ffffff44}
.live-orb{width:170px;aspect-ratio:1;border-radius:50%;background:radial-gradient(circle at 32% 28%,#f5f0e8,#c5bdc5 45%,#77717e 78%,#302c38);position:relative;overflow:hidden;box-shadow:inset -30px -16px 48px #09080f,0 0 35px #d9cde433}
.live-orb:before{content:'';position:absolute;inset:0;background:#100e17;clip-path:ellipse(50% 50% at var(--shadow-x,50%) 50%);opacity:.94;border-radius:50%;box-shadow:inset 0 0 18px #000}
.live-orb:after{content:'';position:absolute;inset:0;border-radius:50%;background:
 radial-gradient(circle at 28% 31%,#716b76 0 3%,transparent 3.8%),
 radial-gradient(circle at 63% 24%,#716b76 0 4%,transparent 4.8%),
 radial-gradient(circle at 72% 61%,#716b76 0 6%,transparent 6.8%),
 radial-gradient(circle at 39% 69%,#716b76 0 4%,transparent 4.8%),
 radial-gradient(ellipse at 50% 50%,transparent 55%,#08070d 100%)}
.live-status{font:10px var(--mono);letter-spacing:1.5px;color:#c7bdcf}.live-status:before{content:'';display:inline-block;width:7px;height:7px;border-radius:50%;background:#8fc69b;margin-right:8px;box-shadow:0 0 10px #8fc69b}
.live-phase{font:clamp(30px,4vw,48px) var(--serif);margin:10px 0}.live-time{font:10px var(--mono);color:#bcb3c7}
 .live-metrics{display:flex;gap:30px;flex-wrap:wrap;margin-top:18px}.live-metrics span{display:block;font:9px var(--mono);color:#bcb3c7;letter-spacing:1px}.live-metrics strong{display:block;font:23px var(--serif);margin-top:6px}
.calendar-feature{display:grid;grid-template-columns:220px 1fr;gap:34px;align-items:center;padding-bottom:30px;border-bottom:1px solid #ffffff44}
.calendar-feature .live-orb{width:205px;margin:auto}
.calendar-eyebrow{font:10px var(--mono);letter-spacing:1.7px;color:#c7bdcf}
.calendar-title{font:clamp(34px,5vw,58px)/1.05 var(--serif);margin:12px 0 8px}
.calendar-description{max-width:650px;color:#d1cbd7;font-size:13px;line-height:1.85}
.calendar-controls{display:grid;grid-template-columns:1fr auto;gap:14px;align-items:end;margin:25px 0 18px}
.calendar-controls label{display:block;font:9px var(--mono);letter-spacing:1.4px;color:#c7bdcf;margin-bottom:9px}
.calendar-controls input[type=datetime-local]{width:100%;background:#211e29;color:#fff;border:1px solid #ffffff55;padding:12px;font:12px var(--mono);color-scheme:dark}
.calendar-controls button{height:42px}
.time-control{padding:16px 0 23px;border-bottom:1px solid #ffffff33}
.time-control-top{display:flex;justify-content:space-between;gap:12px;font:10px var(--mono);letter-spacing:1px;color:#c7bdcf}
.time-control input{width:100%;margin-top:14px;accent-color:#bba7d4}
.time-ticks{display:flex;justify-content:space-between;font:9px var(--mono);color:#92899c}
.calendar-metrics{display:grid;grid-template-columns:repeat(3,1fr);gap:1px;background:#ffffff33;border:1px solid #ffffff33;margin-top:24px}
.calendar-metric{background:#211e29;padding:17px 18px;min-height:104px}
.calendar-metric span{display:block;font:9px var(--mono);letter-spacing:1.2px;color:#bcb3c7}
.calendar-metric strong{display:block;font:clamp(20px,2.8vw,29px) var(--serif);margin-top:10px;color:#fff}
.calendar-metric small{display:block;font:10px var(--sans);color:#aaa2b3;margin-top:4px}
.next-events{margin-top:27px}
.next-events-heading{font:10px var(--mono);letter-spacing:1.5px;color:#c7bdcf;margin-bottom:12px}
.next-event{display:grid;grid-template-columns:28px 1fr auto;gap:12px;align-items:center;padding:13px 0;border-top:1px solid #ffffff2b}
.next-event .event-index{font:10px var(--mono);color:#a995c2}
.next-event strong{display:block;font:18px var(--serif);font-weight:400}
.next-event small{display:block;font:10px var(--mono);color:#aaa2b3;margin-top:4px}
.next-event time{font:10px var(--mono);color:#d2c9dc;text-align:right}
.sim{display:grid;grid-template-columns:1fr 1fr;gap:5vw;align-items:center}.sim-stage{height:390px;background:radial-gradient(ellipse,#393244,#17151d 70%);display:grid;place-items:center}
.sim-moon{width:220px;height:220px}
.sim input[type=range]{width:100%;accent-color:var(--purple)}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:20px;margin:35px 0}.stat{border-top:1px solid var(--line);padding-top:15px}.stat small{font:9px var(--mono);letter-spacing:1px;color:var(--muted)}.stat strong{display:block;font:clamp(22px,3vw,38px) var(--serif);margin-top:10px;overflow-wrap:anywhere}
.archive{display:grid;grid-template-columns:.8fr 1.2fr;gap:5vw}.rows{border-top:1px solid var(--ink)}.row{display:grid;grid-template-columns:45px 1fr 20px;gap:12px;padding:20px 0;border-bottom:1px solid var(--line);align-items:center}
.row small{font:10px var(--mono);color:var(--purple)}.row h3{font:22px var(--serif);margin:0}.row p{font-size:11px;color:var(--muted);margin:5px 0}
.chart{background:#e5e1db;padding:22px;min-height:300px}.chart canvas{max-height:260px}
.team{display:grid;grid-template-columns:repeat(4,1fr);gap:20px}.member{border-top:1px solid var(--ink);padding:18px 0}.member small{font:10px var(--mono);color:var(--purple)}.member h3{font:23px var(--serif);margin:18px 0 5px}.member p{font-size:11px;color:var(--muted)}
/* Teks harus tetap terlihat meskipun library GSAP gagal dimuat. */
.reveal{opacity:1;visibility:visible;transform:none}
html.gsap-ready .reveal{opacity:0;transform:translateY(32px)}footer{background:var(--dark);color:white;padding:55px 5%}.foot{width:min(1160px,100%);margin:auto;display:flex;justify-content:space-between;align-items:end;gap:25px}
.foot-title{font:clamp(35px,6vw,72px)/.95 var(--serif)}.foot small{font:9px var(--mono);line-height:2;color:#bcb3c7}.note{font-size:11px;line-height:1.7;color:#bcb3c7;margin-top:20px}.empty{font-size:13px;line-height:1.8;color:#d8cfdf}
@media(max-width:760px){.calendar-feature{grid-template-columns:1fr;text-align:center}.calendar-feature .live-orb{width:170px}.calendar-controls{grid-template-columns:1fr}.calendar-metrics{grid-template-columns:1fr 1fr}.next-event{grid-template-columns:22px 1fr}.next-event time{grid-column:2;text-align:left}nav{flex-wrap:wrap}.links{order:3;width:100%;overflow-x:auto;padding-top:13px}.hero{padding-top:60px}.hero-grid,.two,.sim,.archive{grid-template-columns:1fr}.hero-art{min-height:320px}.head{display:block}.intro{margin-top:15px}.phase-grid{grid-template-columns:repeat(2,1fr)}.result{grid-template-columns:1fr}.team{grid-template-columns:repeat(2,1fr)}section{padding:80px 0}.foot{display:block}.foot small{display:block;margin-top:25px}.live-card{grid-template-columns:120px 1fr;gap:18px}.live-orb{width:115px}}
@media(max-width:420px){.calendar-metrics{grid-template-columns:1fr}.hero h1{font-size:57px}.phase{padding:15px}.phase h3{font-size:19px}.stats{grid-template-columns:1fr}.live-card{grid-template-columns:1fr}.live-orb{width:135px}}
</style>
</head>
<body>
<div id="progress"></div>
<nav>
 <a class="brand" href="#home">VIDENICHI / MOON PHASE</a>
 <div class="links">
  <a href="#about" data-en="ABOUT" data-id="TENTANG">ABOUT</a><a href="#phases" data-en="PHASES" data-id="FASE">PHASES</a>
  <a href="#calendar" data-en="CALENDAR" data-id="KALENDER">CALENDAR</a><a href="#simulator" data-en="EXPLORER" data-id="PENJELAJAH">EXPLORER</a>
  <a href="#data" data-en="DATA" data-id="DATA">DATA</a><a href="#team" data-en="TEAM" data-id="TIM">TEAM</a>
 </div>
 <button class="lang" id="lang">ID / EN</button>
</nav>
<main>
<section class="hero wrap" id="home">
 <div class="hero-grid">
  <div class="reveal"><div class="kicker" data-en="A DIGITAL LUNAR OBSERVATORY · 2026" data-id="OBSERVATORIUM BULAN DIGITAL · 2026">A DIGITAL LUNAR OBSERVATORY · 2026</div>
   <h1 data-en="THE MOON<br>HAS ITS <em>OWN</em><br>STORY." data-id="BULAN PUNYA<br><em>KISAH</em><br>TERSENDIRI.">THE MOON<br>HAS ITS <em>OWN</em><br>STORY.</h1>
   <p class="copy" data-en="An interactive archive exploring the phases, movements, illumination, and distance of Earth's natural satellite. Discover the Moon through observation and data." data-id="Arsip interaktif untuk menjelajahi fase, pergerakan, pencahayaan, dan jarak satelit alami Bumi. Kenali Bulan melalui pengamatan dan data.">An interactive archive exploring the phases, movements, illumination, and distance of Earth's natural satellite. Discover the Moon through observation and data.</p>
  </div>
  <div class="hero-art"><div class="stars"></div><div class="orbit"></div><div class="moon" id="heroMoon"></div></div>
 </div>
 <div class="hero-bottom"><span data-en="OBSERVE · UNDERSTAND · EXPLORE" data-id="AMATI · PAHAMI · JELAJAHI">OBSERVE · UNDERSTAND · EXPLORE</span><a href="#about" data-en="SCROLL TO DISCOVER ↓" data-id="GULIR UNTUK MENJELAJAHI ↓">SCROLL TO DISCOVER ↓</a></div>
</section>
<section id="about"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="01 / INTRODUCTION" data-id="01 / PENGANTAR">01 / INTRODUCTION</div><h2 class="title" data-en="A closer look<br>at our Moon." data-id="Melihat lebih dekat<br>Bulan kita.">A closer look<br>at our Moon.</h2></div>
 <p class="intro" data-en="The Moon is Earth's only natural satellite. Its changing appearance is shaped by its position relative to Earth and the Sun." data-id="Bulan adalah satu-satunya satelit alami Bumi. Penampakannya berubah sesuai posisinya terhadap Bumi dan Matahari.">The Moon is Earth's only natural satellite. Its changing appearance is shaped by its position relative to Earth and the Sun.</p></div>
 <div class="two"><div class="dark-art reveal"><div class="orbit"></div><div class="moon"></div></div><div class="reveal">
 <p class="quote" data-en="“Every night, the same Moon presents a different face.”" data-id="“Setiap malam, Bulan yang sama memperlihatkan wajah yang berbeda.”">“Every night, the same Moon presents a different face.”</p>
 <p class="intro" data-en="By observing its phases and measuring its distance and illumination, we can understand more about the motion of the Earth–Moon system." data-id="Dengan mengamati fase, jarak, dan pencahayaannya, kita dapat memahami lebih jauh gerak sistem Bumi–Bulan.">By observing its phases and measuring its distance and illumination, we can understand more about the motion of the Earth–Moon system.</p></div></div>
</div></section>
<section id="phases"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="02 / THE LUNAR CYCLE" data-id="02 / SIKLUS BULAN">02 / THE LUNAR CYCLE</div><h2 class="title" data-en="Eight faces<br>of the Moon." data-id="Delapan fase<br>Sang Bulan.">Eight faces<br>of the Moon.</h2></div>
 <p class="intro" data-en="The visible illuminated portion changes as the Moon travels around Earth." data-id="Bagian Bulan yang tampak terang berubah ketika Bulan bergerak mengelilingi Bumi.">The visible illuminated portion changes as the Moon travels around Earth.</p></div>
 <div class="phase-grid">
  <div class="phase reveal"><small>PHASE 01</small><h3 data-en="New Moon" data-id="Bulan Baru">New Moon</h3><p data-en="The illuminated side faces away from Earth." data-id="Sisi terang Bulan membelakangi Bumi.">The illuminated side faces away from Earth.</p></div>
  <div class="phase reveal"><small>PHASE 02</small><h3 data-en="Waxing Crescent" data-id="Sabit Awal">Waxing Crescent</h3><p data-en="A thin crescent of light becomes visible." data-id="Sabit tipis mulai terlihat terang.">A thin crescent of light becomes visible.</p></div>
  <div class="phase reveal"><small>PHASE 03</small><h3 data-en="First Quarter" data-id="Perbani Awal">First Quarter</h3><p data-en="Half of the visible lunar disk is illuminated." data-id="Setengah bagian Bulan yang terlihat diterangi.">Half of the visible lunar disk is illuminated.</p></div>
  <div class="phase reveal"><small>PHASE 04</small><h3 data-en="Waxing Gibbous" data-id="Cembung Awal">Waxing Gibbous</h3><p data-en="More than half of the visible disk is lit." data-id="Lebih dari setengah permukaan yang terlihat diterangi.">More than half of the visible disk is lit.</p></div>
  <div class="phase reveal"><small>PHASE 05</small><h3 data-en="Full Moon" data-id="Purnama">Full Moon</h3><p data-en="The visible face appears fully illuminated." data-id="Sisi Bulan yang menghadap Bumi tampak terang penuh.">The visible face appears fully illuminated.</p></div>
  <div class="phase reveal"><small>PHASE 06</small><h3 data-en="Waning Gibbous" data-id="Cembung Akhir">Waning Gibbous</h3><p data-en="The illuminated portion begins to decrease." data-id="Bagian Bulan yang terang mulai berkurang.">The illuminated portion begins to decrease.</p></div>
  <div class="phase reveal"><small>PHASE 07</small><h3 data-en="Last Quarter" data-id="Perbani Akhir">Last Quarter</h3><p data-en="Half of the visible disk is lit again." data-id="Setengah bagian Bulan kembali tampak terang.">Half of the visible disk is lit again.</p></div>
  <div class="phase reveal"><small>PHASE 08</small><h3 data-en="Waning Crescent" data-id="Sabit Akhir">Waning Crescent</h3><p data-en="A narrow crescent remains before the next cycle." data-id="Sabit tipis tersisa sebelum siklus berikutnya.">A narrow crescent remains before the next cycle.</p></div>
 </div>
 <!-- LUNAR ILLUMINATION EXPLANATION -->
<div class="lunar-illumination">

    <div class="kicker"
         data-en="LUNAR SCIENCE"
         data-id="SAINS BULAN">LUNAR SCIENCE</div>

    <h2 class="title"
        data-en="Understanding Moon<br>Illumination."
        data-id="Memahami Iluminasi<br>Bulan.">
        Understanding Moon<br>Illumination.
    </h2>

    <p class="intro"
       data-en="The Moon's appearance changes throughout its lunar cycle. Its illumination represents the percentage of the lunar surface visible from Earth that is illuminated by sunlight."
       data-id="Penampakan Bulan berubah sepanjang siklusnya. Iluminasi menunjukkan persentase permukaan Bulan yang terlihat dari Bumi dan terkena cahaya Matahari.">
        The Moon's appearance changes throughout its lunar cycle.
        Its illumination represents the percentage of the lunar surface
        visible from Earth that is illuminated by sunlight.
    </p>

    <div class="illumination-grid">

        <div class="illumination-card">
            <span class="illumination-number">01</span>
            <h3 data-en="New Moon" data-id="Bulan Baru">New Moon</h3>
            <div class="illumination-value">~0%</div>
            <p
               data-en="The Moon is positioned between Earth and the Sun. Its illuminated side faces away from Earth, making it nearly invisible in the night sky."
               data-id="Bulan berada di antara Bumi dan Matahari. Sisi Bulan yang terkena cahaya menghadap menjauhi Bumi sehingga hampir tidak terlihat di langit malam.">
                The Moon is positioned between Earth and the Sun.
                Its illuminated side faces away from Earth, making it
                nearly invisible in the night sky.
            </p>
            <span class="illumination-status"
                  data-en="MINIMUM ILLUMINATION"
                  data-id="ILUMINASI MINIMUM">MINIMUM ILLUMINATION</span>
        </div>

        <div class="illumination-card">
            <span class="illumination-number">02</span>
            <h3 data-en="Waxing Crescent" data-id="Sabit Muda">Waxing Crescent</h3>
            <div class="illumination-value">0–50%</div>
            <p
               data-en="A small crescent becomes visible as the illuminated portion gradually increases."
               data-id="Bentuk sabit mulai terlihat ketika bagian Bulan yang terkena cahaya secara bertahap semakin luas.">
                A small crescent becomes visible as the illuminated
                portion gradually increases.
            </p>
            <span class="illumination-status"
                  data-en="ILLUMINATION INCREASING"
                  data-id="ILUMINASI MENINGKAT">ILLUMINATION INCREASING</span>
        </div>

        <div class="illumination-card">
            <span class="illumination-number">03</span>
            <h3 data-en="First Quarter" data-id="Perbani Awal">First Quarter</h3>
            <div class="illumination-value">~50%</div>
            <p
               data-en="Approximately half of the Moon's visible disk is illuminated by sunlight."
               data-id="Sekitar setengah bagian permukaan Bulan yang terlihat dari Bumi diterangi oleh cahaya Matahari.">
                Approximately half of the Moon's visible disk is
                illuminated by sunlight.
            </p>
            <span class="illumination-status"
                  data-en="HALF ILLUMINATED"
                  data-id="SETENGAH TERANG">HALF ILLUMINATED</span>
        </div>

        <div class="illumination-card">
            <span class="illumination-number">04</span>
            <h3 data-en="Waxing Gibbous" data-id="Cembung Membesar">Waxing Gibbous</h3>
            <div class="illumination-value">50–100%</div>
            <p
               data-en="More than half of the visible lunar disk is illuminated, approaching the Full Moon phase."
               data-id="Lebih dari setengah permukaan Bulan yang terlihat diterangi cahaya Matahari dan semakin mendekati fase Purnama.">
                More than half of the visible lunar disk is illuminated,
                approaching the Full Moon phase.
            </p>
            <span class="illumination-status"
                  data-en="ILLUMINATION INCREASING"
                  data-id="ILUMINASI MENINGKAT">ILLUMINATION INCREASING</span>
        </div>

        <div class="illumination-card">
            <span class="illumination-number">05</span>
            <h3 data-en="Full Moon" data-id="Bulan Purnama">Full Moon</h3>
            <div class="illumination-value">~100%</div>
            <p
               data-en="The Moon's visible disk appears almost completely illuminated from Earth's perspective."
               data-id="Hampir seluruh permukaan Bulan yang menghadap Bumi terlihat terang dari sudut pandang pengamat di Bumi.">
                The Moon's visible disk appears almost completely
                illuminated from Earth's perspective.
            </p>
            <span class="illumination-status"
                  data-en="MAXIMUM ILLUMINATION"
                  data-id="ILUMINASI MAKSIMUM">MAXIMUM ILLUMINATION</span>
        </div>

        <div class="illumination-card">
            <span class="illumination-number">06</span>
            <h3 data-en="Waning Gibbous" data-id="Cembung Mengecil">Waning Gibbous</h3>
            <div class="illumination-value">100–50%</div>
            <p
               data-en="The illuminated portion gradually decreases after the Full Moon."
               data-id="Bagian permukaan Bulan yang terlihat terang mulai berkurang secara bertahap setelah fase Purnama.">
                The illuminated portion gradually decreases after
                the Full Moon.
            </p>
            <span class="illumination-status"
                  data-en="ILLUMINATION DECREASING"
                  data-id="ILUMINASI BERKURANG">ILLUMINATION DECREASING</span>
        </div>

        <div class="illumination-card">
            <span class="illumination-number">07</span>
            <h3 data-en="Last Quarter" data-id="Perbani Akhir">Last Quarter</h3>
            <div class="illumination-value">~50%</div>
            <p
               data-en="Approximately half of the visible lunar disk remains illuminated as the cycle continues."
               data-id="Sekitar setengah permukaan Bulan yang terlihat masih diterangi cahaya Matahari saat siklus berlanjut.">
                Approximately half of the visible lunar disk remains
                illuminated as the cycle continues.
            </p>
            <span class="illumination-status"
                  data-en="HALF ILLUMINATED"
                  data-id="SETENGAH TERANG">HALF ILLUMINATED</span>
        </div>

        <div class="illumination-card">
            <span class="illumination-number">08</span>
            <h3 data-en="Waning Crescent" data-id="Sabit Tua">Waning Crescent</h3>
            <div class="illumination-value">50–0%</div>
            <p
               data-en="The visible illuminated crescent becomes smaller until the next New Moon."
               data-id="Bagian Bulan yang terlihat terang semakin mengecil hingga memasuki fase Bulan Baru berikutnya.">
                The visible illuminated crescent becomes smaller
                until the next New Moon.
            </p>
            <span class="illumination-status"
                  data-en="ILLUMINATION DECREASING"
                  data-id="ILUMINASI BERKURANG">ILLUMINATION DECREASING</span>
        </div>

    </div>
</div>

<style>
.lunar-illumination {
    margin-top: 100px;
}

.illumination-grid {
    display: grid;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 1px;
    margin-top: 45px;
    background: var(--line);
    border: 1px solid var(--line);
}

.illumination-card {
    background: var(--paper);
    padding: 28px 22px;
    min-width: 0;
    transition: background .3s ease;
}

.illumination-card:hover {
    background: #eee9f0;
}

.illumination-number {
    font: 10px var(--mono);
    color: var(--purple);
    letter-spacing: 2px;
}

.illumination-card h3 {
    font-size: 17px;
    margin: 25px 0 12px;
    color: var(--ink);
}

.illumination-value {
    font-size: 27px;
    font-weight: 500;
    color: var(--purple);
    margin-bottom: 15px;
}

.illumination-card p {
    font-size: 12px;
    line-height: 1.8;
    color: var(--ink);
    min-height: 85px;
}

.illumination-status {
    display: inline-block;
    font: 9px var(--mono);
    letter-spacing: 1px;
    color: var(--purple);
    border-top: 1px solid var(--line);
    padding-top: 15px;
    margin-top: 10px;
}

@media(max-width: 900px) {
    .illumination-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
    }
}

@media(max-width: 520px) {
    .illumination-grid {
        grid-template-columns: 1fr;
    }

    .illumination-card p {
        min-height: auto;
    }
}
</style>
</div></section>
<section id="calendar"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="03 / LUNAR CALENDAR" data-id="03 / KALENDER BULAN">03 / LUNAR CALENDAR</div><h2 class="title" data-en="The Moon,<br>day by day." data-id="Bulan,<br>hari demi hari.">The Moon,<br>day by day.</h2></div>
 <p class="intro" data-en="See the current Moon phase and why it looks that way, then browse dates in your Excel archive." data-id="Lihat fase Bulan saat ini beserta alasannya, lalu telusuri tanggal dalam arsip Excel.">See the current Moon phase and why it looks that way, then browse dates in your Excel archive.</p></div>
 <div class="panel reveal">
  <div class="calendar-feature">
   <div><div class="live-orb" id="liveOrb"></div><div id="liveOrbLabel" class="live-time" style="text-align:center;margin-top:13px">Moon phase</div></div>
   <div>
    <div class="calendar-eyebrow" id="liveStatus">THE MOON RIGHT NOW · LOCAL TIME</div>
    <h3 class="calendar-title" id="livePhase">Loading Moon phase…</h3>
    <div class="live-time" id="liveTime">—</div>
    <p id="liveWhy" class="calendar-description">The Moon's appearance changes as it orbits Earth and we see different portions of its sunlit side.</p>
   </div>
  </div>
  <div class="calendar-controls">
   <div><label for="date" data-en="DATE &amp; TIME" data-id="TANGGAL &amp; WAKTU">DATE &amp; TIME</label><input type="datetime-local" id="date"></div>
   <button class="lang" id="latest" data-en="BACK TO NOW" data-id="KEMBALI KE SEKARANG">BACK TO NOW</button>
  </div>
  <div class="time-control">
   <div class="time-control-top"><span data-en="EXPLORE TIME" data-id="JELAJAHI WAKTU">EXPLORE TIME</span><strong id="timeLabel">—</strong></div>
   <input type="range" id="timeSlider" min="0" max="1439" step="10" value="720" aria-label="Explore time of day">
   <div class="time-ticks"><span>00:00</span><span>06:00</span><span>12:00</span><span>18:00</span><span>23:59</span></div>
  </div>
  <div class="calendar-metrics">
   <div class="calendar-metric"><span data-en="ILLUMINATED" data-id="BAGIAN TERANG">ILLUMINATED</span><strong id="calIllum">—</strong><small data-en="of the visible lunar disk" data-id="dari piringan Bulan yang terlihat">of the visible lunar disk</small></div>
   <div class="calendar-metric"><span data-en="MOON AGE" data-id="UMUR BULAN">MOON AGE</span><strong id="calAge">—</strong><small data-en="since the last New Moon" data-id="sejak Bulan Baru terakhir">since the last New Moon</small></div>
   <div class="calendar-metric"><span data-en="MOON DISTANCE" data-id="JARAK BULAN">MOON DISTANCE</span><strong id="calDistance">—</strong><small data-en="approx. distance from Earth" data-id="perkiraan jarak dari Bumi">approx. distance from Earth</small></div>
  </div>
  <div class="next-events"><div class="next-events-heading" data-en="UPCOMING LUNAR PHASES" data-id="FASE BULAN BERIKUTNYA">UPCOMING LUNAR PHASES</div><div id="nextEvents"></div></div>
  <p class="note" id="calnote">Calculated from astronomical lunar-cycle data. Times follow your device's local time.</p>
 </div>
</div></section>
<style>
/* UKURAN MOON EXPLORER 3D */
.sim3d-wrap {
    width: 100%;
    max-width: 100%;
    margin: 35px auto;
}

.sim3d-frame {
    display: block;
    width: 100%;
    height: 900px;
    min-height: 900px;
    border: none;
    border-radius: 14px;
    background: #0d1520;
}

@media (max-width: 768px) {
    .sim3d-frame {
        height: 1100px;
        min-height: 1100px;
    }
}
</style>
<section id="simulator"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="04 / MOON EXPLORER" data-id="04 / PENJELAJAH BULAN">04 / MOON EXPLORER</div><h2 class="title" data-en="3D Moonphase<br>Simulator." data-id="Simulator Fase<br>Bulan 3D.">3D Moonphase<br>Simulator.</h2></div>
 <p class="intro" data-en="Explore the 3D Earth–Moon–Sun geometry, phase calendar, observer sky view, and data models interactively." data-id="Jelajahi geometri 3D Bumi–Bulan–Matahari, kalender fase, tampilan langit pengamat, dan model data secara interaktif.">Explore the 3D Earth–Moon–Sun geometry, phase calendar, observer sky view, and data models interactively.</p></div>
 <div class="sim3d-wrap reveal">
  <div class="sim3d-header">
   <div>
    <div class="kicker" data-en="INTERACTIVE 3D ENGINE · EXCEL DATASET" data-id="MESIN 3D INTERAKTIF · DATASET EXCEL">INTERACTIVE 3D ENGINE · EXCEL DATASET</div>
    <h2 data-en="Videnichi 3D Moonphase Simulator" data-id="Simulator Fase Bulan 3D Videnichi">Videnichi 3D Moonphase Simulator</h2>
   </div>
   <p data-en="Switch between Earth view and orbit view, scrub through dates, check local sky elevation, or train the browser models." data-id="Beralih antara tampilan dari Bumi dan dari atas orbit, geser tanggal, cek tinggi Bulan di langit lokal, atau latih model di browser.">Switch between Earth view and orbit view, scrub through dates, check local sky elevation, or train the browser models.</p>
  </div>
  <iframe class="sim3d-frame" title="Simulator Fase Bulan 3D" loading="lazy" srcdoc="&lt;!doctype html&gt;&lt;html lang=&quot;id&quot;&gt;&lt;head&gt;&lt;meta charset=&quot;utf-8&quot;&gt;&lt;meta name=&quot;viewport&quot; content=&quot;width=device-width,initial-scale=1,viewport-fit=cover&quot;&gt;&lt;title&gt;Simulator Fase Bulan&lt;/title&gt;&lt;link rel=&quot;stylesheet&quot; href=&quot;https://fonts.googleapis.com/css2?family=Schibsted+Grotesk:wght@400;500;700&amp;display=swap&quot;&gt;&lt;style&gt;:root{--sky:#0d1520;--panel:#121c29;--line:#243245;--ink:#e3e9f0;--mute:#8296ab;--jpl:#9cc3ee;--ml:#ee7b8f;--moon:#f2ecda;box-sizing:border-box}*{box-sizing:inherit}html,body{height:100%;margin:0;background:var(--sky);color:var(--ink);font:15px/1.5 &#x27;Schibsted Grotesk&#x27;,system-ui,sans-serif;font-variant-numeric:tabular-nums}main{display:grid;grid-template-columns:1fr 410px;height:100%}#stage{position:relative;min-height:0}#gl{width:100%;height:100%;display:block;touch-action:none}#views{position:absolute;left:20px;top:20px;display:flex;gap:6px}button,select{font:inherit;color:var(--ink);background:transparent;border:1px solid var(--line);border-radius:6px;padding:6px 12px;cursor:pointer}button:hover{border-color:var(--mute)}button.on{background:var(--moon);color:#10161f;border-color:var(--moon)}#hint{position:absolute;left:20px;bottom:16px;margin:0;color:var(--mute);font-size:13px;max-width:44ch}aside{background:var(--panel);border-left:1px solid var(--line);overflow:auto;padding:22px 24px 28px}h1{font-size:15px;font-weight:500;margin:0;color:var(--mute)}#date{font-size:15px;margin-top:2px}#phase{font-size:34px;font-weight:700;line-height:1.1;margin:14px 0}dl{display:grid;grid-template-columns:repeat(3,auto);gap:0 18px;margin:0 0 18px;justify-content:start}dt{font-size:13px;color:var(--mute)}dd{margin:0;font-size:19px}input[type=range]{width:100%;accent-color:var(--moon);margin:4px 0 10px}.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.tabs{display:flex;gap:6px;margin-top:22px;padding-top:18px;border-top:1px solid var(--line);flex-wrap:wrap}.panel{display:none;margin-top:14px}.panel.on{display:block}.hd{display:flex;justify-content:space-between;align-items:center}#grid{display:grid;grid-template-columns:repeat(7,1fr);gap:2px;margin-top:8px}.wd{font-size:12px;color:var(--mute);text-align:center}.dc{border:1px solid transparent;border-radius:6px;padding:3px 0 2px;display:flex;flex-direction:column;align-items:center;font-size:12px;line-height:1.2;min-height:62px;gap:1px;background:transparent}.dc.sel{border-color:var(--moon);background:#1a2738}.dc small{font-size:10px;color:var(--mute);white-space:nowrap}@media(max-width:820px){main{grid-template-columns:1fr;grid-template-rows:54vh auto;height:auto}html,body{height:auto}aside{border-left:0;border-top:1px solid var(--line)}#hint{display:none}}&lt;/style&gt;&lt;/head&gt;&lt;body&gt;&lt;main&gt;&lt;div id=&quot;stage&quot;&gt;&lt;canvas id=&quot;gl&quot; aria-label=&quot;Model 3D Bulan&quot;&gt;&lt;/canvas&gt;&lt;div id=&quot;views&quot;&gt;&lt;button data-v=&quot;earth&quot; class=&quot;on&quot;&gt;Dari Bumi&lt;/button&gt;&lt;button data-v=&quot;orbit&quot;&gt;Dari atas orbit&lt;/button&gt;&lt;/div&gt;&lt;p id=&quot;hint&quot;&gt;&lt;/p&gt;&lt;/div&gt;&lt;aside&gt;&lt;h1&gt;Fase Bulan, 2022–2026&lt;/h1&gt;&lt;div id=&quot;date&quot;&gt;&lt;/div&gt;&lt;div id=&quot;phase&quot;&gt;&lt;/div&gt;&lt;dl&gt;&lt;div&gt;&lt;dt&gt;Iluminasi&lt;/dt&gt;&lt;dd id=&quot;fi&quot;&gt;&lt;/dd&gt;&lt;/div&gt;&lt;div&gt;&lt;dt&gt;Sudut fase&lt;/dt&gt;&lt;dd id=&quot;fa&quot;&gt;&lt;/dd&gt;&lt;/div&gt;&lt;div&gt;&lt;dt&gt;Jarak&lt;/dt&gt;&lt;dd id=&quot;fd&quot;&gt;&lt;/dd&gt;&lt;/div&gt;&lt;/dl&gt;&lt;input id=&quot;sl&quot; type=&quot;range&quot; min=&quot;0&quot; step=&quot;1&quot; aria-label=&quot;Tanggal&quot;&gt;&lt;div class=&quot;row&quot;&gt;&lt;button id=&quot;play&quot;&gt;Putar&lt;/button&gt;&lt;select id=&quot;spd&quot; aria-label=&quot;Kecepatan&quot;&gt;&lt;option value=&quot;1&quot;&gt;1 hari/detik&lt;/option&gt;&lt;option value=&quot;3&quot; selected&gt;3 hari/detik&lt;/option&gt;&lt;option value=&quot;10&quot;&gt;10 hari/detik&lt;/option&gt;&lt;/select&gt;&lt;button id=&quot;now&quot;&gt;Ke data terakhir&lt;/button&gt;&lt;/div&gt;&lt;div class=&quot;tabs&quot;&gt;&lt;button data-p=&quot;cal&quot; class=&quot;on&quot;&gt;Kalender&lt;/button&gt;&lt;button data-p=&quot;obs&quot;&gt;Pengamat&lt;/button&gt;&lt;/div&gt;&lt;div class=&quot;panel on&quot; id=&quot;p-cal&quot;&gt;&lt;div class=&quot;hd&quot;&gt;&lt;button id=&quot;cp&quot; aria-label=&quot;Bulan sebelumnya&quot;&gt;&amp;lsaquo;&lt;/button&gt;&lt;b id=&quot;cm&quot;&gt;&lt;/b&gt;&lt;button id=&quot;cn&quot; aria-label=&quot;Bulan berikutnya&quot;&gt;&amp;rsaquo;&lt;/button&gt;&lt;/div&gt;&lt;div id=&quot;grid&quot;&gt;&lt;/div&gt;&lt;/div&gt;&lt;div class=&quot;panel&quot; id=&quot;p-obs&quot;&gt;&lt;p style=&quot;color:var(--mute);font-size:14px&quot;&gt;Pilih kota dan jam lokal untuk melihat posisi Bulan di langit.&lt;/p&gt;&lt;div class=&quot;row&quot;&gt;&lt;select id=&quot;ct&quot; aria-label=&quot;Kota&quot;&gt;&lt;option value=&quot;bdg&quot;&gt;Bandung&lt;/option&gt;&lt;option value=&quot;jkt&quot;&gt;Jakarta&lt;/option&gt;&lt;option value=&quot;mks&quot;&gt;Makassar&lt;/option&gt;&lt;option value=&quot;tyo&quot;&gt;Tokyo&lt;/option&gt;&lt;option value=&quot;lon&quot;&gt;London&lt;/option&gt;&lt;option value=&quot;nyc&quot;&gt;New York&lt;/option&gt;&lt;option value=&quot;syd&quot;&gt;Sydney&lt;/option&gt;&lt;/select&gt;&lt;/div&gt;&lt;div style=&quot;margin-top:12px&quot;&gt;Jam lokal &lt;b id=&quot;hv&quot;&gt;&lt;/b&gt;&lt;/div&gt;&lt;input id=&quot;hr&quot; type=&quot;range&quot; min=&quot;0&quot; max=&quot;23.5&quot; step=&quot;0.5&quot; value=&quot;19&quot; aria-label=&quot;Jam lokal&quot;&gt;&lt;div id=&quot;oinfo&quot;&gt;&lt;/div&gt;&lt;/div&gt;&lt;/aside&gt;&lt;/main&gt;&lt;script src=&quot;https://cdnjs.cloudflare.com/ajax/libs/three.js/r128/three.min.js&quot;&gt;&lt;/script&gt;&lt;script&gt;const $=id=&gt;document.getElementById(id),EPS=23.4393*Math.PI/180,RAD=Math.PI/180,NAMES=[&#x27;Bulan Baru&#x27;,&#x27;Sabit Awal&#x27;,&#x27;Perempat Awal&#x27;,&#x27;Cembung Awal&#x27;,&#x27;Purnama&#x27;,&#x27;Cembung Akhir&#x27;,&#x27;Perempat Akhir&#x27;,&#x27;Sabit Akhir&#x27;],SIM=__SIM_DATA__,N=SIM.length,fmt=(v,d=0)=&gt;v.toLocaleString(&#x27;id-ID&#x27;,{minimumFractionDigits:d,maximumFractionDigits:d}),dateOf=i=&gt;new Date(SIM[i].date+&#x27;T00:00:00Z&#x27;).toLocaleDateString(&#x27;id-ID&#x27;,{day:&#x27;numeric&#x27;,month:&#x27;long&#x27;,year:&#x27;numeric&#x27;,timeZone:&#x27;UTC&#x27;});const D={ill:SIM.map(x=&gt;x.ill),ang:SIM.map(x=&gt;x.ang),dist:SIM.map(x=&gt;x.dist),ph:SIM.map(x=&gt;x.ph),M:SIM.flatMap(x=&gt;x.m.map(v=&gt;Math.round(v))),S:SIM.flatMap(x=&gt;x.s.map(v=&gt;Math.round(v)))};const hash=(x,y)=&gt;{const h=Math.sin(x*127.1+y*311.7)*43758.5453;return h-Math.floor(h)},vn=(x,y)=&gt;{const xi=Math.floor(x),yi=Math.floor(y),xf=x-xi,yf=y-yi,u=xf*xf*(3-2*xf),v=yf*yf*(3-2*yf);return hash(xi,yi)*(1-u)*(1-v)+hash(xi+1,yi)*u*(1-v)+hash(xi,yi+1)*(1-u)*v+hash(xi+1,yi+1)*u*v},fbm=(x,y,o)=&gt;{let s=0,a=.5;for(let k=0;k&lt;o;k++){s+=a*vn(x,y);x*=2;y*=2;a/=2}return s},sm=(a,b,x)=&gt;{x=Math.min(1,Math.max(0,(x-a)/(b-a)));return x*x*(3-2*x)},lerp=(a,b,t)=&gt;a+(b-a)*t;function paint(W,H,fn){const c=document.createElement(&#x27;canvas&#x27;);c.width=W;c.height=H;const x=c.getContext(&#x27;2d&#x27;),im=x.createImageData(W,H);for(let py=0;py&lt;H;py++)for(let px=0;px&lt;W;px++){const o=(py*W+px)*4,c3=fn(px/W,py/H);im.data[o]=c3[0];im.data[o+1]=c3[1];im.data[o+2]=c3[2];im.data[o+3]=255}x.putImageData(im,0,0);return c}function moonMap(){const c=paint(512,256,(u,v)=&gt;{const b=fbm(u*7,v*3.5,4),m=sm(.5,.62,fbm(u*4+9,v*2+4,3)),g=158+(b-.5)*80-m*58;return[g+5,g+1,g-6]});const x=c.getContext(&#x27;2d&#x27;),r=rng(21);for(let k=0;k&lt;220;k++){const px=r()*512,py=30+r()*196,rad=1+Math.pow(r(),3)*18,gr=x.createRadialGradient(px,py,0,px,py,rad);gr.addColorStop(0,&#x27;rgba(0,0,0,.20)&#x27;);gr.addColorStop(.8,&#x27;rgba(0,0,0,.10)&#x27;);gr.addColorStop(.92,&#x27;rgba(255,255,255,.22)&#x27;);gr.addColorStop(1,&#x27;rgba(255,255,255,0)&#x27;);x.fillStyle=gr;x.beginPath();x.arc(px,py,rad,0,7);x.fill()}return c}function earthMap(){return paint(256,128,(u,v)=&gt;{const l=fbm(u*6,v*3,4),pol=sm(.86,.95,Math.abs(v-.5)*2),land=sm(.5,.53,l);let c=[lerp(28,96,land),lerp(70,118,land),lerp(112,78,land)];return c.map((q,i)=&gt;lerp(q,[235,240,245][i],pol))})}const V=THREE.Vector3,gl=$(&#x27;gl&#x27;),R=new THREE.WebGLRenderer({canvas:gl,antialias:true});R.setPixelRatio(Math.min(devicePixelRatio,2));const scene=new THREE.Scene(),cam=new THREE.PerspectiveCamera(38,1,.5,3000),sunL=new THREE.DirectionalLight(0xfff3df,3.4);scene.add(sunL,new THREE.AmbientLight(0x5f7aa0,.14));const mm=new THREE.CanvasTexture(moonMap()),moon=new THREE.Mesh(new THREE.SphereGeometry(3.5,64,48),new THREE.MeshStandardMaterial({map:mm,bumpMap:mm,bumpScale:2,roughness:1,metalness:0}));scene.add(moon);const earth=new THREE.Mesh(new THREE.SphereGeometry(9,48,36),new THREE.MeshStandardMaterial({map:new THREE.CanvasTexture(earthMap()),roughness:.9})),eg=new THREE.Group();eg.rotation.x=-EPS;eg.add(earth);scene.add(eg);const pin=new THREE.Mesh(new THREE.SphereGeometry(.9,12,8),new THREE.MeshBasicMaterial({color:0xee7b8f}));eg.add(pin);const sunDot=new THREE.Mesh(new THREE.SphereGeometry(5,20,16),new THREE.MeshBasicMaterial({color:0xffeab8}));scene.add(sunDot);const sunRay=new THREE.Line(new THREE.BufferGeometry(),new THREE.LineBasicMaterial({color:0xffeab8,transparent:true,opacity:.28}));scene.add(sunRay);const TR=30,trailG=new THREE.BufferGeometry();trailG.setAttribute(&#x27;position&#x27;,new THREE.BufferAttribute(new Float32Array(TR*3),3));const trail=new THREE.Line(trailG,new THREE.LineBasicMaterial({color:0x6f8fb3,transparent:true,opacity:.7}));scene.add(trail);const vec=(A,i)=&gt;new V(A[3*i]/1e4,A[3*i+2]/1e4,-A[3*i+1]/1e4),dirAt=(A,t)=&gt;{t=Math.max(0,Math.min(N-1,t));const i=Math.floor(t),j=Math.min(i+1,N-1);return vec(A,i).lerp(vec(A,j),t-i).normalize()},distAt=t=&gt;{t=Math.max(0,Math.min(N-1,t));const i=Math.floor(t),j=Math.min(i+1,N-1);return lerp(D.dist[i],D.dist[j],t-i)};let t=N-1,view=&#x27;earth&#x27;,az=.9,el=.75,rad=260,playing=false,last=0,shown=-1,OBS={name:&#x27;Bandung&#x27;,lat:-6.917,lon:107.619,tz:&#x27;Asia/Jakarta&#x27;},hr=19,OFF=7;const camPos=new V(0,0,60),camLook=new V(),moonPos=new V(),camUp=new V(0,1,0),CITY={bdg:[&#x27;Bandung&#x27;,-6.917,107.619,&#x27;Asia/Jakarta&#x27;],jkt:[&#x27;Jakarta&#x27;,-6.2,106.817,&#x27;Asia/Jakarta&#x27;],mks:[&#x27;Makassar&#x27;,-5.147,119.432,&#x27;Asia/Makassar&#x27;],tyo:[&#x27;Tokyo&#x27;,35.68,139.69,&#x27;Asia/Tokyo&#x27;],lon:[&#x27;London&#x27;,51.507,-.128,&#x27;Europe/London&#x27;],nyc:[&#x27;New York&#x27;,40.713,-74.006,&#x27;America/New_York&#x27;],syd:[&#x27;Sydney&#x27;,-33.869,151.209,&#x27;Australia/Sydney&#x27;]};const fh=h=&gt;{h=((h%24)+24)%24;let H=Math.floor(h),M=Math.round((h-H)*60);if(M===60){H=(H+1)%24;M=0}return String(H).padStart(2,&#x27;0&#x27;)+&#x27;.&#x27;+String(M).padStart(2,&#x27;0&#x27;)},tEff=()=&gt;Math.max(0,Math.min(N-1,t+(hr-OFF)/24)),gmst=tt=&gt;((280.46061837+360.98564736629*(8035.5+tt))%360+360)%360*RAD;function eqDir(tt){const v=dirAt(D.M,tt),y=-v.z,z=v.y;return[v.x,y*Math.cos(EPS)-z*Math.sin(EPS),y*Math.sin(EPS)+z*Math.cos(EPS)]}function horiz(tt){const[a,b,c]=eqDir(tt),L=gmst(tt)+OBS.lon*RAD,p=OBS.lat*RAD,sl=Math.sin(L),cl=Math.cos(L),sp=Math.sin(p),cp=Math.cos(p);return{alt:Math.asin(cp*cl*a+cp*sl*b+sp*c)/RAD,az:(Math.atan2(-sl*a+cl*b,-sp*cl*a-sp*sl*b+cp*c)/RAD+360)%360}}function zenithUp(m){const L=gmst(tEff())+OBS.lon*RAD,p=OBS.lat*RAD,x=Math.cos(p)*Math.cos(L),y=Math.cos(p)*Math.sin(L),z=Math.sin(p),ey=y*Math.cos(EPS)+z*Math.sin(EPS),ez=-y*Math.sin(EPS)+z*Math.cos(EPS),u=new V(x,ez,-ey);u.addScaledVector(m,-u.dot(m));return u.length()&lt;1e-3?new V(0,1,0):u.normalize()}function spin(tt){const S=gmst(tt),ra=S+OBS.lon*RAD,p=OBS.lat*RAD;earth.rotation.y=S;pin.position.set(9.2*Math.cos(p)*Math.cos(ra),9.2*Math.sin(p),-9.2*Math.cos(p)*Math.sin(ra))}function place(tt){const m=dirAt(D.M,tt),s=dirAt(D.S,tt),d=distAt(tt);moonPos.copy(m).multiplyScalar(d/3844);moon.position.copy(moonPos);moon.lookAt(0,0,0);sunL.position.copy(s).multiplyScalar(500);sunDot.position.copy(s).multiplyScalar(190);sunRay.geometry.setFromPoints([new V(),sunDot.position]);const p=trailG.attributes.position;for(let k=0;k&lt;TR;k++){const q=Math.max(0,tt-(TR-1-k));vec(D.M,Math.round(q)).normalize().multiplyScalar(D.dist[Math.round(q)]/3844).toArray(p.array,k*3)}p.needsUpdate=true;return{m,d}}const DIR=[&#x27;utara&#x27;,&#x27;timur laut&#x27;,&#x27;timur&#x27;,&#x27;tenggara&#x27;,&#x27;selatan&#x27;,&#x27;barat daya&#x27;,&#x27;barat&#x27;,&#x27;barat laut&#x27;];function obsInfo(i){const now=horiz(tEff());let best=-99,top=0;for(let k=0;k&lt;=48;k++){const h=k/2,a=horiz(Math.max(0,Math.min(N-1,i+(h-OFF)/24))).alt;if(a&gt;best){best=a;top=h}}$(&#x27;hv&#x27;).textContent=fh(hr)+&#x27; WIB&#x27;;$(&#x27;oinfo&#x27;).innerHTML=`&lt;p style=&quot;margin:12px 0 10px;color:var(--ink)&quot;&gt;Pukul ${fh(hr)}: ${now.alt&gt;=0?`Bulan di atas ufuk, tinggi &lt;b&gt;${fmt(now.alt)}°&lt;/b&gt; ke arah ${DIR[Math.round(now.az/45)%8]}`:`Bulan di bawah ufuk (&lt;b&gt;${fmt(-now.alt)}°&lt;/b&gt; di bawahnya)`}. Tertinggi sekitar pukul ${fh(top)}.&lt;/p&gt;`}function readout(i){$(&#x27;date&#x27;).textContent=dateOf(i);$(&#x27;phase&#x27;).textContent=NAMES[D.ph[i]];$(&#x27;fi&#x27;).textContent=fmt(D.ill[i],1)+&#x27;%&#x27;;$(&#x27;fa&#x27;).textContent=fmt(D.ang[i],1)+&#x27;°&#x27;;$(&#x27;fd&#x27;).textContent=fmt(Math.round(D.dist[i]))+&#x27; km&#x27;;obsInfo(i);drawCal()}function setPlay(v){playing=v;$(&#x27;play&#x27;).textContent=v?&#x27;Jeda&#x27;:&#x27;Putar&#x27;}$(&#x27;sl&#x27;).max=N-1;$(&#x27;sl&#x27;).value=N-1;$(&#x27;sl&#x27;).oninput=e=&gt;{t=+e.target.value;setPlay(false)};$(&#x27;play&#x27;).onclick=()=&gt;{if(!playing&amp;&amp;t&gt;=N-1)t=0;setPlay(!playing)};$(&#x27;now&#x27;).onclick=()=&gt;{t=N-1;$(&#x27;sl&#x27;).value=t;setPlay(false)};document.querySelectorAll(&#x27;#views button&#x27;).forEach(b=&gt;b.onclick=()=&gt;{view=b.dataset.v;document.querySelectorAll(&#x27;#views button&#x27;).forEach(x=&gt;x.classList.toggle(&#x27;on&#x27;,x===b));size()});const dayIdx=(y,m,d)=&gt;Math.round((Date.UTC(y,m,d)-Date.UTC(2022,0,1))/864e5);let cy=2026,cm=11;function drawCal(){const first=new Date(Date.UTC(cy,cm,1)),lead=(first.getUTCDay()+6)%7,dim=new Date(Date.UTC(cy,cm+1,0)).getUTCDate(),cur=Math.round(t);$(&#x27;cm&#x27;).textContent=first.toLocaleDateString(&#x27;id-ID&#x27;,{month:&#x27;long&#x27;,year:&#x27;numeric&#x27;,timeZone:&#x27;UTC&#x27;});let h=[&#x27;Sen&#x27;,&#x27;Sel&#x27;,&#x27;Rab&#x27;,&#x27;Kam&#x27;,&#x27;Jum&#x27;,&#x27;Sab&#x27;,&#x27;Min&#x27;].map(x=&gt;`&lt;div class=&quot;wd&quot;&gt;${x}&lt;/div&gt;`).join(&#x27;&#x27;)+&#x27;&lt;span&gt;&lt;/span&gt;&#x27;.repeat(lead);for(let d=1;d&lt;=dim;d++){const i=dayIdx(cy,cm,d),ok=i&gt;=0&amp;&amp;i&lt;N;h+=`&lt;button class=&quot;dc${i===cur?&#x27; sel&#x27;:&#x27;&#x27;}&quot; data-i=&quot;${i}&quot;${ok?&#x27;&#x27;:&#x27; disabled&#x27;}&gt;&lt;span&gt;${d}&lt;/span&gt;&lt;small&gt;${ok?NAMES[D.ph[i]].split(&#x27; &#x27;)[0]:&#x27;&#x27;}&lt;/small&gt;&lt;/button&gt;`}$(&#x27;grid&#x27;).innerHTML=h}$(&#x27;grid&#x27;).onclick=e=&gt;{const b=e.target.closest(&#x27;.dc&#x27;);if(b&amp;&amp;!b.disabled){t=+b.dataset.i;$(&#x27;sl&#x27;).value=t;setPlay(false)}};$(&#x27;cp&#x27;).onclick=()=&gt;{cm--;if(cm&lt;0){cm=11;cy--}drawCal()};$(&#x27;cn&#x27;).onclick=()=&gt;{cm++;if(cm&gt;11){cm=0;cy++}drawCal()};$(&#x27;ct&#x27;).onchange=e=&gt;{const v=e.target.value;OBS={name:CITY[v][0],lat:CITY[v][1],lon:CITY[v][2],tz:CITY[v][3]};obsInfo(Math.round(t))};$(&#x27;hr&#x27;).oninput=e=&gt;{hr=+e.target.value;obsInfo(Math.round(t))};document.querySelectorAll(&#x27;.tabs button&#x27;).forEach(b=&gt;b.onclick=()=&gt;{document.querySelectorAll(&#x27;.tabs button&#x27;).forEach(x=&gt;x.classList.toggle(&#x27;on&#x27;,x===b));document.querySelectorAll(&#x27;.panel&#x27;).forEach(p=&gt;p.classList.toggle(&#x27;on&#x27;,p.id===&#x27;p-&#x27;+b.dataset.p))});let drag=null;gl.addEventListener(&#x27;pointerdown&#x27;,e=&gt;{if(view===&#x27;orbit&#x27;){drag=[e.clientX,e.clientY];gl.setPointerCapture(e.pointerId)}});gl.addEventListener(&#x27;pointermove&#x27;,e=&gt;{if(!drag)return;az-=(e.clientX-drag[0])*.006;el=Math.max(-1.4,Math.min(1.4,el+(e.clientY-drag[1])*.006));drag=[e.clientX,e.clientY]});gl.addEventListener(&#x27;pointerup&#x27;,()=&gt;drag=null);gl.addEventListener(&#x27;wheel&#x27;,e=&gt;{if(view===&#x27;orbit&#x27;){e.preventDefault();rad=Math.max(60,Math.min(700,rad*Math.exp(e.deltaY*.001)))}},{passive:false});function updateHint(){$(&#x27;hint&#x27;).textContent=view===&#x27;orbit&#x27;?`Seret untuk memutar, gulir untuk zoom. Titik merah adalah ${OBS.name}.`:`Bulan dilihat dari ${OBS.name} pukul ${fh(hr)}.`}function size(){const s=$(&#x27;stage&#x27;),w=s.clientWidth,h=s.clientHeight||360;R.setSize(w,h,false);cam.aspect=w/h;cam.updateProjectionMatrix();updateHint()}new ResizeObserver(size).observe($(&#x27;stage&#x27;));function frame(now){const dt=Math.min(.1,(now-last)/1000);last=now;if(playing){t+=dt*+$(&#x27;spd&#x27;).value;if(t&gt;=N-1){t=N-1;setPlay(false)}$(&#x27;sl&#x27;).value=Math.round(t)}const tt=tEff(),{m,d}=place(tt);spin(tt);const e=view===&#x27;earth&#x27;;[eg,sunDot,sunRay,trail].forEach(o=&gt;o.visible=!e);let tp,tl;if(e){tp=moonPos.clone().addScaledVector(m,-11*d/384400);tl=moonPos}else{tp=new V(rad*Math.cos(el)*Math.sin(az),rad*Math.sin(el),rad*Math.cos(el)*Math.cos(az));tl=new V()}const tU=e?zenithUp(m):new V(0,1,0);camUp.lerp(tU,.25);cam.up.copy(camUp).normalize();const k=e?.3:.1;camPos.lerp(tp,k);camLook.lerp(tl,k);cam.position.copy(camPos);cam.lookAt(camLook);R.render(scene,cam);const i=Math.round(t);if(i!==shown){shown=i;readout(i)}requestAnimationFrame(frame)}size();readout(N-1);requestAnimationFrame(frame);&lt;/script&gt;&lt;/body&gt;&lt;/html&gt;"></iframe>
 </div>
</div></section>
<section id="data">
<div class="wrap">
 <div class="head reveal">
  <div>
   <div class="kicker" data-en="05 / DATA ARCHIVE" data-id="05 / ARSIP DATA">05 / DATA ARCHIVE</div>
   <h2 class="title" data-en="Numbers tell<br>a story." data-id="Angka juga<br>bercerita.">Numbers tell<br>a story.</h2>
  </div>
  <p class="intro" data-en="Explore the measurements, sources, and system behind the lunar archive." data-id="Jelajahi pengukuran, sumber data, dan sistem di balik arsip Bulan.">Explore the measurements, sources, and system behind the lunar archive.</p>
 </div>

 <div class="stats">
  <div class="stat reveal"><small data-en="OBSERVATIONS" data-id="JUMLAH PENGAMATAN">OBSERVATIONS</small><strong id="count">—</strong></div>
  <div class="stat reveal"><small data-en="AVERAGE ILLUMINATION" data-id="RATA-RATA PENCAHAYAAN">AVERAGE ILLUMINATION</small><strong id="avgI">—</strong></div>
  <div class="stat reveal"><small data-en="AVERAGE DISTANCE" data-id="RATA-RATA JARAK">AVERAGE DISTANCE</small><strong id="avgD">—</strong></div>
 </div>

 <div class="archive">
  <div class="rows reveal">
   <div class="row"><small>01</small><div><h3 data-en="Observation period" data-id="Periode pengamatan">Observation period</h3><p id="period">—</p></div>↗</div>
   <div class="row"><small>02</small><div><h3 data-en="Archive source" data-id="Sumber arsip">Archive source</h3><p>Excel Dataset · Historical Records</p></div>↗</div>
   <div class="row"><small>03</small><div><h3 data-en="Data processing" data-id="Pengolahan data">Data processing</h3><p>Python · Pandas · Streamlit</p></div>↗</div>
  </div>
  <div class="chart reveal">
   <div class="kicker" data-en="ILLUMINATION OVER TIME · EXCEL ARCHIVE" data-id="PENCAHAYAAN DARI WAKTU KE WAKTU · ARSIP EXCEL">ILLUMINATION OVER TIME · EXCEL ARCHIVE</div>
   <canvas id="chart"></canvas>
   <p id="chartEmpty" class="note" style="color:#77727a;display:none"></p>
  </div>
 </div>
<div class="vid-table-section">
  <div class="kicker" data-en="OBSERVATION RECORDS" data-id="CATATAN PENGAMATAN">OBSERVATION RECORDS</div>
  <h2 class="title" data-en="The data<br>behind the chart." data-id="Data<br>di balik grafik.">The data<br>behind the chart.</h2>
  <p class="intro" data-en="Detailed lunar observations from the uploaded Excel dataset." data-id="Detail pengamatan Bulan dari dataset Excel yang diunggah.">Detailed lunar observations from the uploaded Excel dataset.</p>

  <div class="vid-table-scroll">
   <table class="vid-data-table">
    <thead>
     <tr>
      <th>NO.</th>
      <th data-en="DATE" data-id="TANGGAL">DATE</th>
      <th data-en="MOON PHASE" data-id="FASE BULAN">MOON PHASE</th>
      <th data-en="ILLUMINATION" data-id="ILUMINASI">ILLUMINATION</th>
      <th data-en="DISTANCE (KM)" data-id="JARAK (KM)">DISTANCE (KM)</th>
     </tr>
    </thead>
    <tbody id="archiveTableBody">
     <tr><td colspan="5">Loading data...</td></tr>
    </tbody>
   </table>
  </div>
  <p class="note" id="archiveTableCount" style="color:#77727a;margin-top:15px">—</p>
 </div>
<div class="vid-table-section" style="margin-top:80px">

    <div class="kicker"
     data-en="THE PHYSICS BEHIND THE MOON"
     data-id="FISIKA DI BALIK BULAN">
    THE PHYSICS BEHIND THE MOON
</div>

<h2 class="title"
    data-en="Understanding the Moon through physics."
    data-id="Memahami Bulan melalui ilmu fisika.">
    Understanding the Moon<br>through physics.
</h2>

<p class="intro"
   data-en="Lunar observations can be explained through orbital mechanics, gravitational interaction, and reflected sunlight."
   data-id="Pengamatan Bulan dapat dijelaskan melalui mekanika orbit, interaksi gravitasi, dan pantulan cahaya Matahari.">
    Lunar observations can be explained through orbital mechanics,
    gravitational interaction, and reflected sunlight.
</p>

<div class="vid-table-scroll" style="max-height:none">

    <!-- 01. LUNAR ORBITAL DISTANCE -->
    <div style="padding:25px;border-bottom:1px solid var(--line)">
        <h3 data-en="01. Lunar Orbital Distance"
            data-id="01. Jarak Orbit Bulan">
            01. Lunar Orbital Distance
        </h3>

        <p data-en="The distance between Earth and the Moon changes because the Moon follows an elliptical orbit. This variation can be described using the equation of an ellipse."
           data-id="Jarak antara Bumi dan Bulan berubah karena Bulan bergerak dalam orbit berbentuk elips. Perubahan jarak ini dapat dijelaskan menggunakan persamaan orbit elips.">
            The distance between Earth and the Moon changes because the Moon follows an elliptical orbit. This variation can be described using the equation of an ellipse.
        </p>

        <p><strong data-en="Formula:" data-id="Rumus:">Formula:</strong></p>
        <p>r = a(1 − e²) / (1 + e cos ν)</p>

        <p data-en="r = orbital distance, a = semi-major axis, e = orbital eccentricity, and ν = true anomaly."
           data-id="r = jarak orbit, a = sumbu semi-mayor, e = eksentrisitas orbit, dan ν = anomali sebenarnya.">
            r = orbital distance, a = semi-major axis, e = orbital eccentricity, and ν = true anomaly.
        </p>
    </div>

    <!-- 02. MOON ILLUMINATION -->
    <div style="padding:25px;border-bottom:1px solid var(--line)">
        <h3 data-en="02. Moon Illumination"
            data-id="02. Iluminasi Bulan">
            02. Moon Illumination
        </h3>

        <p data-en="Illumination is the percentage of the Moon's visible surface that appears bright from Earth due to reflected sunlight."
           data-id="Iluminasi merupakan persentase permukaan Bulan yang terlihat terang dari Bumi akibat pantulan cahaya Matahari.">
            Illumination is the percentage of the Moon's visible surface that appears bright from Earth due to reflected sunlight.
        </p>

        <p><strong data-en="Formula:" data-id="Rumus:">Formula:</strong></p>
        <p>k = (1 + cos α) / 2 × 100%</p>

        <p data-en="k = illumination percentage, and α = phase angle. Here, α is 0° at Full Moon and 180° at New Moon."
           data-id="k = persentase iluminasi, dan α = sudut fase. Dalam rumus ini, α bernilai 0° saat Bulan Purnama dan 180° saat Bulan Baru.">
            k = illumination percentage, and α = phase angle. Here, α is 0° at Full Moon and 180° at New Moon.
        </p>
    </div>

    <!-- 03. LUNAR ORBITAL PERIOD -->
    <div style="padding:25px;border-bottom:1px solid var(--line)">
        <h3 data-en="03. Lunar Orbital Period"
            data-id="03. Periode Orbit Bulan">
            03. Lunar Orbital Period
        </h3>

        <p data-en="The Moon moves around Earth periodically. Its orbital motion can be described using the orbital period and angular velocity."
           data-id="Bulan bergerak mengelilingi Bumi secara periodik. Gerakan orbitnya dapat dijelaskan menggunakan periode orbit dan kecepatan sudut.">
            The Moon moves around Earth periodically. Its orbital motion can be described using the orbital period and angular velocity.
        </p>

        <p><strong data-en="Formula:" data-id="Rumus:">Formula:</strong></p>
        <p>T = 2π / ω</p>

        <p data-en="T = orbital period, and ω = angular velocity."
           data-id="T = periode orbit, dan ω = kecepatan sudut.">
            T = orbital period, and ω = angular velocity.
        </p>
    </div>

    <!-- 04. GRAVITATIONAL FORCE -->
    <div style="padding:25px;border-bottom:1px solid var(--line)">
        <h3 data-en="04. Gravitational Force"
            data-id="04. Gaya Gravitasi">
            04. Gravitational Force
        </h3>

        <p data-en="The Moon remains in orbit around Earth because of gravitational attraction between the two celestial bodies. This force depends on their masses and separation."
           data-id="Bulan tetap berada pada orbitnya mengelilingi Bumi karena adanya gaya tarik gravitasi antara kedua benda langit. Gaya ini bergantung pada massa keduanya dan jarak yang memisahkan mereka.">
            The Moon remains in orbit around Earth because of gravitational attraction between the two celestial bodies. This force depends on their masses and separation.
        </p>

        <p><strong data-en="Formula:" data-id="Rumus:">Formula:</strong></p>
        <p>F = G M m / r²</p>

        <p data-en="F = gravitational force, G = gravitational constant, M = Earth's mass, m = Moon's mass, and r = distance between their centers."
           data-id="F = gaya gravitasi, G = konstanta gravitasi, M = massa Bumi, m = massa Bulan, dan r = jarak antara pusat kedua benda.">
            F = gravitational force, G = gravitational constant, M = Earth's mass, m = Moon's mass, and r = distance between their centers.
        </p>
    </div>

    <!-- 05. LUNAR ORBITAL VELOCITY -->
    <div style="padding:25px;border-bottom:1px solid var(--line)">
        <h3 data-en="05. Lunar Orbital Velocity"
            data-id="05. Kecepatan Orbit Bulan">
            05. Lunar Orbital Velocity
        </h3>

        <p data-en="The Moon's orbital speed changes along its elliptical path. It moves faster when closer to Earth and slower when farther away."
           data-id="Kecepatan orbit Bulan berubah sepanjang lintasan elipsnya. Bulan bergerak lebih cepat ketika lebih dekat dengan Bumi dan lebih lambat ketika lebih jauh.">
            The Moon's orbital speed changes along its elliptical path. It moves faster when closer to Earth and slower when farther away.
        </p>

        <p><strong data-en="Formula:" data-id="Rumus:">Formula:</strong></p>
        <p>v = √[GM(2/r − 1/a)]</p>

        <p data-en="v = orbital speed, G = gravitational constant, M = Earth's mass, r = current orbital distance, and a = semi-major axis."
           data-id="v = kecepatan orbit, G = konstanta gravitasi, M = massa Bumi, r = jarak orbit saat ini, dan a = sumbu semi-mayor.">
            v = orbital speed, G = gravitational constant, M = Earth's mass, r = current orbital distance, and a = semi-major axis.
        </p>
    </div>

    <!-- 06. KEPLER'S THIRD LAW -->
    <div style="padding:25px">
        <h3 data-en="06. Kepler's Third Law"
            data-id="06. Hukum Ketiga Kepler">
            06. Kepler's Third Law
        </h3>

        <p data-en="Kepler's Third Law explains the relationship between the orbital period and the size of an orbit. A larger orbit generally requires a longer orbital period."
           data-id="Hukum Ketiga Kepler menjelaskan hubungan antara periode orbit dan ukuran orbit. Orbit yang lebih besar umumnya membutuhkan waktu revolusi yang lebih lama.">
            Kepler's Third Law explains the relationship between the orbital period and the size of an orbit. A larger orbit generally requires a longer orbital period.
        </p>

        <p><strong data-en="Formula:" data-id="Rumus:">Formula:</strong></p>
        <p>T² = 4π²a³ / [G(M + m)]</p>

        <p data-en="T = orbital period, a = semi-major axis, G = gravitational constant, M = Earth's mass, and m = Moon's mass. For the Moon, Earth's mass is much greater, so m is often neglected."
           data-id="T = periode orbit, a = sumbu semi-mayor, G = konstanta gravitasi, M = massa Bumi, dan m = massa Bulan. Untuk sistem Bumi–Bulan, massa Bumi jauh lebih besar sehingga massa Bulan sering diabaikan dalam pendekatan sederhana.">
            T = orbital period, a = semi-major axis, G = gravitational constant, M = Earth's mass, and m = Moon's mass. For the Moon, Earth's mass is much greater, so m is often neglected.
        </p>
    </div>

</div>>
 <style>
 .vid-table-section{margin-top:85px}
 .vid-table-scroll {
    margin-top: 28px;
    max-height: 420px;
    overflow-y: auto;
    overflow-x: auto;
    border: 1px solid var(--line);
    background: var(--paper);
}

.vid-data-table thead {
    position: sticky;
    top: 0;
    z-index: 5;
}

.vid-data-table th {
    position: sticky;
    top: 0;
}
 .vid-data-table{width:100%;border-collapse:collapse;min-width:650px;text-align:left}
 .vid-data-table th{font:10px var(--mono);letter-spacing:1px;color:var(--purple);padding:18px 15px;border-bottom:1px solid var(--line);background:#e9e4eb}
 .vid-data-table td{font-size:12px;padding:17px 15px;border-bottom:1px solid var(--line);color:var(--ink)}
 .vid-data-table tbody tr{transition:background .2s}
 .vid-data-table tbody tr:hover{background:#eae5ed}
 .vid-data-table tbody tr:last-child td{border-bottom:0}
 .vid-data-table td:first-child{font:10px var(--mono);color:var(--purple)}
 @media(max-width:760px){.vid-table-section{margin-top:60px}.vid-data-table th,.vid-data-table td{padding:14px 12px}}
 </style>
 <div style="margin-top:90px">
  <div class="kicker" data-en="DATA SOURCES" data-id="SUMBER DATA">DATA SOURCES</div>
  <h2 class="title" data-en="Where does<br>the data come from?" data-id="Dari mana<br>data diperoleh?">Where does<br>the data come from?</h2>
  <p class="intro" data-en="Five components support the VIDENICHI lunar information system." data-id="Lima komponen mendukung sistem informasi Bulan VIDENICHI.">Five components support the VIDENICHI lunar information system.</p>
 </div>

 <style>
 .vid-source-grid{display:grid;grid-template-columns:repeat(2,1fr);gap:1px;background:var(--line);border:1px solid var(--line);margin-top:30px}
 .vid-source-card{background:var(--paper);padding:27px;min-height:205px;transition:.3s}
 .vid-source-card:hover{background:#e7e2eb;transform:translateY(-3px)}
 .vid-source-card small{font:10px var(--mono);color:var(--purple);letter-spacing:1px}
 .vid-source-card h3{font:26px var(--serif);margin:20px 0 10px}
 .vid-source-card p{font-size:12px;line-height:1.85;color:var(--muted)}
 .vid-source-tag{display:inline-block;margin-top:12px;padding:7px 10px;border:1px solid var(--line);font:9px var(--mono);letter-spacing:1px;color:var(--purple)}
 .vid-workflow{margin-top:80px}
 .vid-workflow-step{display:grid;grid-template-columns:48px 1fr;gap:15px;padding:22px 0;border-bottom:1px solid var(--line)}
 .vid-workflow-step small{font:11px var(--mono);color:var(--purple)}
 .vid-workflow-step h3{font:23px var(--serif);margin:0 0 7px}
 .vid-workflow-step p{font-size:12px;line-height:1.8;color:var(--muted);margin:0}
 .vid-note{margin-top:25px;padding:20px;border-left:2px solid var(--purple);background:#e5e1db;font-size:12px;line-height:1.9;color:#625d66}
 @media(max-width:760px){.vid-source-grid{grid-template-columns:1fr}.vid-source-card{padding:22px}.vid-workflow-step{grid-template-columns:35px 1fr}}
 </style>

 <div class="vid-source-grid">
  <article class="vid-source-card reveal">
   <small>01 / ASTRONOMICAL EPHEMERIS</small>
   <h3>NASA / JPL Horizons</h3>
   <p data-en="Designed as the source for lunar ephemeris data, including the Moon's astronomical position, distance from Earth, and illumination information." data-id="Direncanakan sebagai sumber data ephemeris Bulan, termasuk posisi astronomis, jarak Bulan dari Bumi, dan informasi iluminasi.">Designed as the source for lunar ephemeris data, including the Moon's astronomical position, distance from Earth, and illumination information.</p>
   <span class="vid-source-tag">PLANNED API SOURCE</span>
  </article>

  <article class="vid-source-card reveal">
   <small>02 / LUNAR PHASE EVENTS</small>
   <h3>USNO</h3>
   <p data-en="Provides the event times of the four primary lunar phases: New Moon, First Quarter, Full Moon, and Last Quarter." data-id="Menyediakan waktu terjadinya empat fase utama Bulan: Bulan Baru, Perbani Awal, Purnama, dan Perbani Akhir.">Provides the event times of the four primary lunar phases: New Moon, First Quarter, Full Moon, and Last Quarter.</p>
   <span class="vid-source-tag">PLANNED API SOURCE</span>
  </article>

  <article class="vid-source-card reveal">
   <small>03 / TIME REFERENCE</small>
   <h3>Device Time</h3>
   <p data-en="Uses the date and time from the visitor's device as the default reference for the lunar observation." data-id="Menggunakan tanggal dan waktu perangkat pengunjung sebagai acuan awal pengamatan Bulan.">Uses the date and time from the visitor's device as the default reference for the lunar observation.</p>
   <div id="deviceClock" style="font:22px var(--serif);margin-top:15px">—</div>
   <span class="vid-source-tag">LOCAL DEVICE TIME</span>
  </article>

  <article class="vid-source-card reveal">
   <small>04 / HISTORICAL RECORDS</small>
   <h3>Excel Dataset</h3>
   <p data-en="Stores historical lunar observations. Python and Pandas read and organize available dates, phase labels, illumination, and distance values." data-id="Menyimpan data pengamatan historis Bulan. Python dan Pandas membaca serta mengolah tanggal, nama fase, iluminasi, dan jarak yang tersedia.">Stores historical lunar observations. Python and Pandas read and organize available dates, phase labels, illumination, and distance values.</p>
   <span class="vid-source-tag">HISTORICAL DATA</span>
  </article>

  <article class="vid-source-card reveal">
   <small>05 / INTERACTIVE INTERFACE</small>
   <h3>JavaScript</h3>
   <p data-en="Handles interactive date and time selection, updates lunar visuals, and refreshes the displayed information when the selected time changes." data-id="Mengatur pemilihan tanggal dan waktu, memperbarui visual Bulan, serta memperbarui informasi ketika waktu pilihan berubah.">Handles interactive date and time selection, updates lunar visuals, and refreshes the displayed information when the selected time changes.</p>
   <span class="vid-source-tag">INTERACTIVE SYSTEM</span>
  </article>
 </div>

 <div class="vid-workflow">
  <div class="kicker" data-en="SYSTEM WORKFLOW" data-id="ALUR KERJA SISTEM">SYSTEM WORKFLOW</div>
  <h2 class="title" data-en="From time<br>to lunar insight." data-id="Dari waktu<br>menjadi informasi Bulan.">From time<br>to lunar insight.</h2>

  <div class="vid-workflow-step reveal">
   <small>01</small><div><h3 data-en="Time Input" data-id="Masukan Waktu">Time Input</h3><p data-en="The system reads the current date and time from the visitor's device, or accepts a date and time selected by the visitor." data-id="Sistem membaca tanggal dan waktu perangkat pengunjung atau menerima tanggal dan waktu yang dipilih pengunjung.">The system reads the current date and time from the visitor's device, or accepts a date and time selected by the visitor.</p></div>
  </div>
  <div class="vid-workflow-step reveal">
   <small>02</small><div><h3 data-en="Astronomical Data Retrieval" data-id="Pengambilan Data Astronomi">Astronomical Data Retrieval</h3><p data-en="NASA/JPL is planned for ephemeris information, while USNO is planned for the occurrence times of primary lunar phases." data-id="NASA/JPL direncanakan untuk informasi ephemeris, sedangkan USNO untuk waktu terjadinya fase utama Bulan.">NASA/JPL is planned for ephemeris information, while USNO is planned for the occurrence times of primary lunar phases.</p></div>
  </div>
  <div class="vid-workflow-step reveal">
   <small>03</small><div><h3 data-en="Data Processing" data-id="Pengolahan Data">Data Processing</h3><p data-en="Astronomical information is processed to determine the Moon's phase and related parameters for the selected time." data-id="Informasi astronomi diolah untuk menentukan fase Bulan dan parameter terkait pada waktu yang dipilih.">Astronomical information is processed to determine the Moon's phase and related parameters for the selected time.</p></div>
  </div>
  <div class="vid-workflow-step reveal">
   <small>04</small><div><h3 data-en="Historical Comparison" data-id="Perbandingan Data Historis">Historical Comparison</h3><p data-en="The Excel workbook is read as a historical archive and used to explore the available observation records." data-id="Workbook Excel dibaca sebagai arsip historis dan digunakan untuk menjelajahi catatan pengamatan yang tersedia.">The Excel workbook is read as a historical archive and used to explore the available observation records.</p></div>
  </div>
  <div class="vid-workflow-step reveal">
   <small>05</small><div><h3 data-en="Interactive Visualization" data-id="Visualisasi Interaktif">Interactive Visualization</h3><p data-en="JavaScript updates the Moon visualization and related information when the selected date or time changes." data-id="JavaScript memperbarui visualisasi Bulan dan informasi terkait ketika tanggal atau waktu pilihan berubah.">JavaScript updates the Moon visualization and related information when the selected date or time changes.</p></div>
  </div>
 </div>

 <p class="vid-note" data-en="Implementation status: the current website uses the Excel dataset and local lunar-cycle calculations with JavaScript. NASA/JPL Horizons and USNO are presented as planned sources. Their API connections must be implemented before the website can claim to retrieve live data from those services." data-id="Status implementasi: website saat ini menggunakan dataset Excel dan perhitungan siklus Bulan lokal dengan JavaScript. NASA/JPL Horizons dan USNO ditampilkan sebagai sumber yang direncanakan. Koneksi API keduanya harus dibuat sebelum website dapat menyatakan mengambil data realtime dari layanan tersebut.">Implementation status: the current website uses the Excel dataset and local lunar-cycle calculations with JavaScript. NASA/JPL Horizons and USNO are presented as planned sources. Their API connections must be implemented before the website can claim to retrieve live data from those services.</p>

 <p class="note" style="color:#77727a" data-en="Historical measurements are taken from the uploaded Excel workbook. The planned API sources are not yet connected." data-id="Pengukuran historis diambil dari workbook Excel yang diunggah. Sumber API yang direncanakan belum terhubung.">Historical measurements are taken from the uploaded Excel workbook. The planned API sources are not yet connected.</p>
</div>
</section>

<script>
(function(){
 const clock = document.getElementById('deviceClock');
 function updateDeviceClock(){
  if(clock) clock.textContent = new Date().toLocaleString(undefined,{
   weekday:'short',day:'2-digit',month:'short',year:'numeric',
   hour:'2-digit',minute:'2-digit',second:'2-digit'
  });
 }
 updateDeviceClock();
 setInterval(updateDeviceClock,1000);
})();
</script>
<section id="science"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="06 / ASTRONOMY NOTES" data-id="06 / CATATAN ASTRONOMI">06 / ASTRONOMY NOTES</div><h2 class="title" data-en="The science<br>behind the light." data-id="Ilmu di balik<br>cahaya Bulan.">The science<br>behind the light.</h2></div>
 <p class="intro" data-en="A few essential ideas help explain the Moon's changing appearance." data-id="Beberapa konsep dasar membantu menjelaskan perubahan penampakan Bulan.">A few essential ideas help explain the Moon's changing appearance.</p></div>
 <div class="phase-grid" style="grid-template-columns:repeat(2,1fr)">
 <div class="phase reveal"><small>01 / ORBIT</small><h3 data-en="An elliptical path" data-id="Lintasan elips">An elliptical path</h3><p data-en="The Moon travels around Earth along a slightly elliptical orbit." data-id="Bulan mengelilingi Bumi melalui orbit yang sedikit berbentuk elips.">The Moon travels around Earth along a slightly elliptical orbit.</p></div>
 <div class="phase reveal"><small>02 / LIGHT</small><h3 data-en="Reflected sunlight" data-id="Pantulan cahaya Matahari">Reflected sunlight</h3><p data-en="The Moon does not make its own visible light; it reflects sunlight." data-id="Bulan tidak menghasilkan cahaya sendiri; Bulan memantulkan cahaya Matahari.">The Moon does not make its own visible light; it reflects sunlight.</p></div>
 <div class="phase reveal"><small>03 / CYCLE</small><h3 data-en="About 29.5 days" data-id="Sekitar 29,5 hari">About 29.5 days</h3><p data-en="A synodic month lasts about 29.5 days on average." data-id="Satu bulan sinodis berlangsung rata-rata sekitar 29,5 hari.">A synodic month lasts about 29.5 days on average.</p></div>
 <div class="phase reveal"><small>04 / DISTANCE</small><h3 data-en="A changing distance" data-id="Jarak yang berubah">A changing distance</h3><p data-en="The Moon's distance from Earth changes during its orbit." data-id="Jarak Bulan dari Bumi berubah selama Bulan mengorbit.">The Moon's distance from Earth changes during its orbit.</p></div>
 </div>
</div></section>
<section id="method"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="07 / PROJECT METHOD" data-id="07 / METODE PROYEK">07 / PROJECT METHOD</div><h2 class="title" data-en="From raw data<br>to discovery." data-id="Dari data mentah<br>menjadi pengetahuan.">From raw data<br>to discovery.</h2></div>
 <p class="intro" data-en="The lunar-cycle calculation and Excel archive are processed into an interactive experience." data-id="Perhitungan siklus Bulan dan arsip Excel diolah menjadi pengalaman interaktif.">The lunar-cycle calculation and Excel archive are processed into an interactive experience.</p></div>
 <div class="rows">
 <div class="row reveal"><small>01</small><div><h3 data-en="Collect" data-id="Mengumpulkan">Collect</h3><p data-en="Calculate the current lunar phase and load historical workbook records." data-id="Menghitung fase Bulan terkini dan memuat catatan historis workbook.">Calculate the current lunar phase and load historical workbook records.</p></div>↗</div>
 <div class="row reveal"><small>02</small><div><h3 data-en="Process" data-id="Mengolah">Process</h3><p data-en="Read, validate, and organize observations with Python and Pandas." data-id="Membaca, memvalidasi, dan mengolah pengamatan dengan Python dan Pandas.">Read, validate, and organize observations with Python and Pandas.</p></div>↗</div>
 <div class="row reveal"><small>03</small><div><h3 data-en="Visualize" data-id="Memvisualisasikan">Visualize</h3><p data-en="Present current conditions and historical patterns through the lunar interface." data-id="Menyajikan kondisi terkini dan pola historis melalui antarmuka Bulan.">Present current conditions and historical patterns through the lunar interface.</p></div>↗</div>
 </div>
</div></section>
<section id="team"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="08 / THE PEOPLE BEHIND THE PROJECT" data-id="08 / ORANG DI BALIK PROYEK">08 / THE PEOPLE BEHIND THE PROJECT</div><h2 class="title" data-en="The team." data-id="Tim kami.">The team.</h2></div>
 <p class="intro" data-en="A collaborative project built through research, data, design, and development." data-id="Proyek kolaboratif melalui riset, data, desain, dan pengembangan.">A collaborative project built through research, data, design, and development.</p></div>
 <div class="team">
 <div class="member reveal"><small>MEMBER 01</small><h3>Devina Afriza Dwi Lestari</h3><p>2602006</p></div>
 <div class="member reveal"><small>MEMBER 02</small><h3>Dwi Felisya</h3><p>2609151</p></div>
 <div class="member reveal"><small>MEMBER 03</small><h3>Evelyna Chiara Prasaya</h3><p>2612561</p></div>
 <div class="member reveal"><small>MEMBER 04</small><h3>Nisrina Puteri Effendi</h3><p>2608336</p></div>
 </div>
</div></section>
</main>
<footer><div class="foot"><div><div class="kicker" style="color:#bcb3c7">VIDENICHI MOON PHASE</div><div class="foot-title">LOOK UP.<br>KEEP WONDERING.</div></div><small>THE LUNAR ARCHIVE<br>ASTRONOMY PROJECT · 2026<br>OBSERVE · UNDERSTAND · EXPLORE</small></div></footer>

<script>
const DATA = __DATA__;
const LIVE = __LIVE__;
let lang = 'en';

function fmt(value, digits = 1) {
 const number = Number(value);

 if (!Number.isFinite(number)) return '—';

 return number.toLocaleString(
  lang === 'id' ? 'id-ID' : 'en-US',
  {
   minimumFractionDigits: digits,
   maximumFractionDigits: digits
  }
 );
}

const byDate = new Map(DATA.map(item => [item.date, item]));
function renderArchiveTable() {
 const tbody = document.getElementById('archiveTableBody');
 const counter = document.getElementById('archiveTableCount');

 if (!tbody) return;

 if (!DATA.length) {
  tbody.innerHTML = '<tr><td colspan="5">No archive data available.</td></tr>';
  if (counter) counter.textContent = '0 observations';
  return;
 }

 const escapeHTML = value => String(value ?? '—').replace(/[&<>"']/g, char => ({
  '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;'
 }[char]));

 tbody.innerHTML = DATA.map((item, index) => {
  const state = calculateMoonState(new Date(item.date + 'T12:00:00'));
  const phase = item.phase || item.phase_name || state.phase;
  const illumination = item.illumination == null ? '—' : fmt(item.illumination) + '%';
  const distance = item.distance == null ? '—' : fmt(item.distance, 0) + ' km';

  return `
   <tr>
    <td>${index + 1}</td>
    <td>${escapeHTML(item.date)}</td>
    <td>${escapeHTML(phaseName(phase))}</td>
    <td>${illumination}</td>
    <td>${distance}</td>
   </tr>`;
 }).join('');

 if (counter) {
  counter.textContent = lang === 'id'
   ? `Menampilkan ${DATA.length} catatan pengamatan dari dataset Excel.`
   : `Showing ${DATA.length} observation records from the Excel dataset.`;
 }
}
function phaseName(value) {
 if (lang === 'en') return value || 'Unknown';
 const names = {'New Moon':'Bulan Baru','Waxing Crescent':'Sabit Awal','First Quarter':'Perbani Awal','Waxing Gibbous':'Cembung Awal','Full Moon':'Purnama','Waning Gibbous':'Cembung Akhir','Last Quarter':'Perbani Akhir','Third Quarter':'Perbani Akhir','Waning Crescent':'Sabit Akhir','New':'Bulan Baru','Full':'Purnama'};
 const key = String(value || '').trim();
 return names[key] || (key && key !== 'Unknown' ? key : (lang === 'id' ? 'Fase tidak diketahui' : 'Phase unavailable'));
}
function phaseExplanation(value) {
 const en = {
  'New Moon':'The Moon is between Earth and the Sun, so the side lit by the Sun mostly faces away from us.',
  'Waxing Crescent':'A thin sunlit crescent is visible, and the illuminated part is growing each night.',
  'First Quarter':'We see about half of the Moon’s visible disk illuminated while the lit portion is increasing.',
  'Waxing Gibbous':'More than half of the visible disk is lit, and the illuminated portion is still growing.',
  'Full Moon':'Earth is approximately between the Sun and the Moon, so the Moon’s visible side appears fully illuminated.',
  'Waning Gibbous':'More than half of the visible disk is lit, but the illuminated portion is shrinking.',
  'Last Quarter':'About half of the visible disk is illuminated, and the lit portion is decreasing.',
  'Third Quarter':'About half of the visible disk is illuminated, and the lit portion is decreasing.',
  'Waning Crescent':'Only a thin crescent remains visible before the next New Moon.'
 };
 const id = {
  'New Moon':'Bulan berada kira-kira di antara Bumi dan Matahari. Sisi Bulan yang terkena cahaya Matahari membelakangi Bumi, sehingga Bulan tampak gelap.',
  'Waxing Crescent':'Bagian Bulan yang terang masih berupa sabit tipis dan ukurannya bertambah setiap malam.',
  'First Quarter':'Sekitar setengah permukaan Bulan yang terlihat dari Bumi terkena cahaya Matahari. Bagian terang sedang bertambah.',
  'Waxing Gibbous':'Lebih dari setengah permukaan Bulan terlihat terang dan bagian terang masih bertambah menuju purnama.',
  'Full Moon':'Bumi berada kira-kira di antara Matahari dan Bulan, sehingga sisi Bulan yang menghadap Bumi tampak hampir seluruhnya terang.',
  'Waning Gibbous':'Lebih dari setengah permukaan Bulan masih terlihat terang, tetapi bagian terangnya mulai berkurang.',
  'Last Quarter':'Sekitar setengah permukaan Bulan terlihat terang. Bagian terang sedang berkurang.',
  'Third Quarter':'Sekitar setengah permukaan Bulan terlihat terang. Bagian terang sedang berkurang.',
  'Waning Crescent':'Bagian Bulan yang terlihat terang tinggal berupa sabit tipis sebelum kembali ke fase Bulan Baru.'
 };
 const key = String(value || '');
 return lang === 'id' ? (id[key] || 'Bentuk Bulan yang terlihat berubah karena posisi relatif Matahari, Bumi, dan Bulan selama Bulan mengorbit Bumi.') : (en[key] || 'The Moon’s appearance changes as the relative positions of the Sun, Earth, and Moon change during the lunar orbit.');
}

const SYNODIC_MONTH = 29.530588853;
const NEW_MOON_REFERENCE = Date.UTC(2000, 0, 6, 18, 14, 0);
function calculateMoonState(dateValue) {
 const date = dateValue instanceof Date ? dateValue : new Date(dateValue);
 if (window.SunCalc && typeof SunCalc.getMoonIllumination === 'function') {
  const result = SunCalc.getMoonIllumination(date);
  const p = result.phase;
  let phase;
  if (p < 0.03 || p >= 0.97) phase = 'New Moon';
  else if (p < 0.22) phase = 'Waxing Crescent';
  else if (p < 0.28) phase = 'First Quarter';
  else if (p < 0.47) phase = 'Waxing Gibbous';
  else if (p < 0.53) phase = 'Full Moon';
  else if (p < 0.72) phase = 'Waning Gibbous';
  else if (p < 0.78) phase = 'Last Quarter';
  else phase = 'Waning Crescent';
  const position = SunCalc.getMoonPosition(date, 0, 0);
  return {phase, illumination: result.fraction * 100, waxing: p < 0.5,
    age: p * SYNODIC_MONTH, distance: position.distance, phaseFraction: p};
 }
 const age = ((date.getTime() - NEW_MOON_REFERENCE) / 86400000 % SYNODIC_MONTH + SYNODIC_MONTH) % SYNODIC_MONTH;
 const illumination = (1 - Math.cos(2 * Math.PI * age / SYNODIC_MONTH)) * 50;
 const waxing = age < SYNODIC_MONTH / 2;
 let phase;
 if (age < 1.845 || age >= 27.677) phase = 'New Moon';
 else if (age < 5.536) phase = 'Waxing Crescent';
 else if (age < 9.226) phase = 'First Quarter';
 else if (age < 12.915) phase = 'Waxing Gibbous';
 else if (age < 16.606) phase = 'Full Moon';
 else if (age < 20.296) phase = 'Waning Gibbous';
 else if (age < 23.987) phase = 'Last Quarter';
 else phase = 'Waning Crescent';
 // Fallback orbital estimate keeps distance available if the astronomy library is offline.
 const anomalisticDays = 27.55455;
 const anomaly = 2 * Math.PI * ((date.getTime()/86400000 + 0.5) % anomalisticDays) / anomalisticDays;
 const distance = 384400 * (1 - 0.0549 * Math.cos(anomaly));
 return {phase, illumination, waxing, age, distance, phaseFraction: age / SYNODIC_MONTH};
}
function localInputValue(date) {
 const pad = n => String(n).padStart(2,'0');
 return `${date.getFullYear()}-${pad(date.getMonth()+1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}`;
}
function formatDistance(km) {
 return Number.isFinite(km) ? Math.round(km).toLocaleString(lang === 'id' ? 'id-ID' : 'en-US') + ' km' : '—';
}
function nextPhaseEvents(startDate) {
 const targets = [
  {phase:'New Moon', target:0}, {phase:'First Quarter', target:0.25},
  {phase:'Full Moon', target:0.5}, {phase:'Last Quarter', target:0.75}
 ];
 const phaseAt = t => {
  if (window.SunCalc && SunCalc.getMoonIllumination) return SunCalc.getMoonIllumination(new Date(t)).phase;
  return (((t - NEW_MOON_REFERENCE) / 86400000 / SYNODIC_MONTH) % 1 + 1) % 1;
 };
 function findCrossing(target) {
  let left = startDate.getTime();
  let pLeft = phaseAt(left);
  const step = 6 * 3600000;
  for (let right = left + step; right <= left + 36*86400000; right += step) {
   const pRight = phaseAt(right);
   const advance = (pRight - pLeft + 1) % 1;
   const wanted = (target - pLeft + 1) % 1;
   if (advance > 0 && wanted > 0.000001 && wanted <= advance + 0.000001) {
    let lo = left, hi = right;
    for (let i=0;i<32;i++) {
     const mid = (lo+hi)/2;
     const moved = (phaseAt(mid) - pLeft + 1) % 1;
     if (moved < wanted) lo = mid; else hi = mid;
    }
    return new Date((lo+hi)/2);
   }
   left = right; pLeft = pRight;
  }
  return null;
 }
 return targets.map(item => ({...item, date:findCrossing(item.target)}))
  .filter(item => item.date).sort((a,b)=>a.date-b.date);
}
function setMoonVisual(element, illumination, phase) {
 if (!element) return;
 const pct = Math.max(0, Math.min(100, Number(illumination) || 0));
 const waxing = /Waxing|New Moon|First Quarter/i.test(phase || '');
 element.style.setProperty('--illum', pct);
 element.style.setProperty('--wax', waxing ? '1' : '-1');
 const shadowCenter = waxing ? 50 - pct : 50 + pct;
 element.style.setProperty('--shadow-x', `${shadowCenter}%`);
 element.style.setProperty('--shadow', `${100-pct}%`);
}
function formatDate(date) {
 const y = date.getFullYear(), m = String(date.getMonth()+1).padStart(2,'0'), d = String(date.getDate()).padStart(2,'0');
 return `${y}-${m}-${d}`;
}
function renderCalendar(date, isCurrent) {
 const state = calculateMoonState(date);
 document.getElementById('liveStatus').textContent = isCurrent
  ? (lang === 'id' ? 'FASE BULAN SAAT INI · WAKTU LOKAL' : 'THE MOON RIGHT NOW · LOCAL TIME')
  : (lang === 'id' ? 'FASE BULAN PADA WAKTU PILIHAN' : 'MOON PHASE AT SELECTED TIME');
 document.getElementById('livePhase').textContent = phaseName(state.phase);
 document.getElementById('liveOrbLabel').textContent = phaseName(state.phase);
 document.getElementById('liveTime').textContent = date.toLocaleString(lang === 'id' ? 'id-ID' : 'en-US', {weekday:'long',year:'numeric',month:'long',day:'numeric',hour:'2-digit',minute:'2-digit'});
 document.getElementById('liveWhy').textContent = phaseExplanation(state.phase);
 setMoonVisual(document.getElementById('liveOrb'), state.illumination, state.phase);
 document.getElementById('calIllum').textContent = `${state.illumination.toFixed(1)}%`;
 document.getElementById('calAge').textContent = `${state.age.toFixed(1)} ${lang === 'id' ? 'hari' : 'days'}`;
 document.getElementById('calDistance').textContent = formatDistance(state.distance);
 const events = nextPhaseEvents(date);
 document.getElementById('nextEvents').innerHTML = events.map((event,index)=>
  `<div class="next-event"><span class="event-index">0${index+1}</span><div><strong>${phaseName(event.phase)}</strong><small>${event.date.toLocaleDateString(lang==='id'?'id-ID':'en-US',{weekday:'long',day:'numeric',month:'long',year:'numeric'})}</small></div><time>${event.date.toLocaleTimeString(lang==='id'?'id-ID':'en-US',{hour:'2-digit',minute:'2-digit'})}</time></div>`
 ).join('');
 document.getElementById('calnote').textContent = lang === 'id'
  ? 'Iluminasi, umur, dan jarak Bulan dihitung untuk waktu yang dipilih. Jarak merupakan perkiraan geosentris; waktu mengikuti zona waktu perangkat.'
  : 'Illumination, age, and lunar distance are calculated for the selected time. Distance is an approximate geocentric value; times follow your device timezone.';
}
function updateLive() {
 const now = new Date();
 setMoonVisual(document.getElementById('heroMoon'), calculateMoonState(now).illumination, calculateMoonState(now).phase);
 document.querySelectorAll('#about .moon').forEach(el => { const state=calculateMoonState(now); setMoonVisual(el,state.illumination,state.phase); });
 const input = document.getElementById('date');
 if (input && (!input.value || Math.abs(new Date(input.value).getTime() - now.getTime()) < 65000)) {
  input.value = localInputValue(now);
  document.getElementById('timeSlider').value = now.getHours()*60+now.getMinutes();
  document.getElementById('timeLabel').textContent = now.toLocaleTimeString(lang==='id'?'id-ID':'en-US',{hour:'2-digit',minute:'2-digit'});
  renderCalendar(now, true);
 }
}
function setLanguage(next) {
 lang = next;
 document.querySelectorAll('[data-en][data-id]').forEach(el => el.innerHTML = lang === 'id' ? el.dataset.id : el.dataset.en);
 document.getElementById('lang').textContent = lang === 'en' ? 'ID / EN' : 'EN / ID';
 updateCalendar(); updateLive();
}
document.getElementById('lang').addEventListener('click', () => setLanguage(lang === 'en' ? 'id' : 'en'));

const dateInput = document.getElementById('date');
const timeSlider = document.getElementById('timeSlider');
const today = new Date();
dateInput.value = localInputValue(today);
timeSlider.value = today.getHours()*60+today.getMinutes();
function updateCalendar() {
 const selected = dateInput.value ? new Date(dateInput.value) : new Date();
 const mins = selected.getHours()*60+selected.getMinutes();
 timeSlider.value = mins;
 document.getElementById('timeLabel').textContent = selected.toLocaleTimeString(lang==='id'?'id-ID':'en-US',{hour:'2-digit',minute:'2-digit'});
 renderCalendar(selected, Math.abs(selected.getTime()-Date.now()) < 65000);
}
dateInput.addEventListener('change', updateCalendar);
timeSlider.addEventListener('input', () => {
 const selected = dateInput.value ? new Date(dateInput.value) : new Date();
 selected.setHours(Math.floor(Number(timeSlider.value)/60), Number(timeSlider.value)%60, 0, 0);
 dateInput.value = localInputValue(selected);
 updateCalendar();
});
document.getElementById('latest').addEventListener('click', () => {
 const now = new Date(); dateInput.value = localInputValue(now); updateCalendar();
});


const illum = DATA.filter(item => item.illumination !== null && !Number.isNaN(Number(item.illumination)));
const dist = DATA.filter(item => item.distance !== null && !Number.isNaN(Number(item.distance)));
document.getElementById('count').textContent = fmt(DATA.length, 0);
document.getElementById('avgI').textContent = illum.length ? fmt(illum.reduce((s,x)=>s+Number(x.illumination),0)/illum.length)+'%' : '—';
document.getElementById('avgD').textContent = dist.length ? fmt(dist.reduce((s,x)=>s+Number(x.distance),0)/dist.length)+' km' : '—';
document.getElementById('period').textContent = DATA.length ? DATA[0].date+' — '+DATA[DATA.length-1].date : '—';
renderArchiveTable();

if (illum.length && window.Chart) {
 const step = Math.max(1, Math.ceil(illum.length/180));
 const sample = illum.filter((item,index)=>index%step===0);
 new Chart(document.getElementById('chart'), {
  type:'line',
  data:{labels:sample.map(x=>x.date),datasets:[{data:sample.map(x=>Number(x.illumination)),borderColor:'#75618f',backgroundColor:'#75618f22',borderWidth:2,pointRadius:0,fill:true,tension:.25}]},
  options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false}},scales:{x:{ticks:{maxTicksLimit:6,color:'#77727a'},grid:{display:false}},y:{ticks:{color:'#77727a'},grid:{color:'#d4cfd0'}}}}
 });
} else {
 document.getElementById('chart').style.display='none';
 document.getElementById('chartEmpty').style.display='block';
 document.getElementById('chartEmpty').textContent = DATA.length ? 'No illumination values found in the detected worksheet.' : 'Dataset not available. Check the Excel workbook in the app folder.';
}
updateCalendar(); updateLive();
setInterval(updateLive, 60 * 1000);

// GSAP scroll effects remain as in the original design.
if (window.gsap && window.ScrollTrigger) {
 document.documentElement.classList.add('gsap-ready');
 gsap.registerPlugin(ScrollTrigger);
 gsap.utils.toArray('.reveal').forEach(el => gsap.fromTo(el,{y:35,autoAlpha:0},{y:0,autoAlpha:1,duration:.9,ease:'power2.out',scrollTrigger:{trigger:el,start:'top 88%',toggleActions:'play none none none'}}));
 gsap.to('.hero-art',{yPercent:10,ease:'none',scrollTrigger:{trigger:'.hero',start:'top top',end:'bottom top',scrub:1}});
 gsap.to('.hero-art .moon',{rotation:22,ease:'none',scrollTrigger:{trigger:'.hero',start:'top top',end:'bottom top',scrub:1}});
 gsap.to('#progress',{width:'100%',ease:'none',scrollTrigger:{trigger:document.body,start:'top top',end:'bottom bottom',scrub:.2}});
}
</script>
</body>
</html>
"""

html = html.replace("__DATA__", data_json)
html = html.replace("__SIM_DATA__", html_lib.escape(sim_data_json, quote=True))
html = html.replace("__LIVE__", live_json)
components.html(html, height=1100, scrolling=True)
