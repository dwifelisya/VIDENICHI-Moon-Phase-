import csv
import io
import json
import math
import re
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from streamlit_autorefresh import st_autorefresh

st.set_page_config(
    page_title="VIDENICHI — The Lunar Archive",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Muat ulang data NASA/JPL otomatis setiap 15 menit.
st_autorefresh(interval=15 * 60 * 1000, key="videnichi_live_refresh")

# app.py dan dataset_moon_phase.xlsx berada di folder yang sama.
APP_DIR = Path(__file__).parent
# Menerima nama workbook yang sudah diganti: pilih file .xlsx yang tersedia.
_excel_files = sorted(
    f for f in APP_DIR.glob("*.xlsx")
    if not f.name.startswith("~$") and f.name.lower() != "requirements.xlsx"
)
DATA_FILE = next((f for f in _excel_files if f.name.lower() == "dataset_moon_phase.xlsx"),
                 _excel_files[0] if _excel_files else APP_DIR / "dataset_moon_phase.xlsx")
JPL_API = "https://ssd.jpl.nasa.gov/api/horizons.api"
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


def parse_horizons_result(result_text):
    """Ambil baris data di antara penanda $$SOE dan $$EOE."""
    if "$$SOE" not in result_text or "$$EOE" not in result_text:
        raise ValueError("NASA/JPL tidak mengembalikan tabel ephemeris.")
    body = result_text.split("$$SOE", 1)[1].split("$$EOE", 1)[0].strip()
    rows = list(csv.reader(io.StringIO(body)))
    for row in rows:
        if not row:
            continue
        # Kolom pertama adalah waktu; kolom berikutnya berisi quantity 10, 20, 24.
        numeric = []
        for cell in row[1:]:
            match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][-+]?\d+)?", cell.replace(",", ""))
            numeric.append(float(match.group()) if match else None)
        numeric = [v for v in numeric if v is not None]
        if len(numeric) >= 4:
            # Quantity 10 = illuminated fraction (%); 20 = range (km) dan range-rate;
            # 24 = phase angle (derajat).
            return {
                "illumination": numeric[0],
                "distance": numeric[1],
                "phase_angle": numeric[3],
            }
    raise ValueError("Format tabel NASA/JPL tidak dikenali.")


@st.cache_data(ttl=900, show_spinner=False)
def get_live_moon(date_time_iso):
    """Ambil ephemeris Bulan dari NASA/JPL Horizons (cache 15 menit)."""
    moment = datetime.fromisoformat(date_time_iso)
    utc_moment = moment.astimezone(ZoneInfo("UTC"))
    utc_stamp = utc_moment.strftime("%Y-%m-%d %H:%M")
    local_stamp = moment.strftime("%Y-%m-%d %H:%M")

    common = {
        "format": "json",
        "COMMAND": "301",
        "OBJ_DATA": "NO",
        "MAKE_EPHEM": "YES",
        "EPHEM_TYPE": "OBSERVER",
        "CENTER": "500@399",
        "TIME_TYPE": "UT",
        "QUANTITIES": "10,20,24",
        "RANGE_UNITS": "KM",
        "CSV_FORMAT": "YES",
        "CAL_FORMAT": "CAL",
    }
    # Horizons lebih konsisten menerima satu rentang pendek dibanding TLIST
    # untuk satu timestamp. Minta dua titik agar baris ephemeris tetap terbentuk.
    params = {
        **common,
        "START_TIME": utc_stamp,
        "STOP_TIME": (utc_moment + timedelta(minutes=2)).strftime("%Y-%m-%d %H:%M"),
        "STEP_SIZE": "1 m",
    }
    response = requests.get(JPL_API, params=params, timeout=30,
                            headers={"User-Agent": "VIDENICHI-Moon-Phase/1.0"})
    response.raise_for_status()
    payload = response.json()
    if payload.get("error"):
        raise ValueError(str(payload["error"]))
    result_text = payload.get("result", "")
    try:
        values = parse_horizons_result(result_text)
    except Exception:
        # Tampilkan pesan kesalahan Horizons yang sesungguhnya jika API menolak query.
        if "$$SOE" not in result_text:
            raise ValueError(result_text[-1200:] or "NASA/JPL tidak mengembalikan data.")
        raise

    reference_new_moon = datetime(2000, 1, 6, 18, 14, tzinfo=ZoneInfo("UTC"))
    age_days = ((utc_moment - reference_new_moon).total_seconds() / 86400) % 29.530588853
    values["phase"] = phase_from_age(age_days)
    values["age"] = age_days
    values["timestamp"] = local_stamp
    values["source"] = "NASA/JPL Horizons"
    return values


modified_time = DATA_FILE.stat().st_mtime if DATA_FILE.exists() else 0
df, status = load_data(str(DATA_FILE), modified_time)
records = df.to_dict(orient="records") if not df.empty else []
data_json = json.dumps(records, ensure_ascii=False, default=str)

now_local = datetime.now(LOCAL_TZ).replace(second=0, microsecond=0)
try:
    live_data = get_live_moon(now_local.isoformat())
    live_status = "LIVE"
    live_error = ""
except Exception as exc:
    # Tetap tampilkan nama fase berdasarkan siklus sinodis jika layanan Horizons
    # sedang tidak dapat diakses. Ini bukan hasil observasi mentah NASA/JPL.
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
        "source": "Lunar cycle calculation",
    }
    live_status = "CALCULATED"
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
.sim{display:grid;grid-template-columns:1fr 1fr;gap:5vw;align-items:center}.sim-stage{height:390px;background:radial-gradient(ellipse,#393244,#17151d 70%);display:grid;place-items:center}
.sim-moon{width:220px;height:220px}
.sim input[type=range]{width:100%;accent-color:var(--purple)}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:20px;margin:35px 0}.stat{border-top:1px solid var(--line);padding-top:15px}.stat small{font:9px var(--mono);letter-spacing:1px;color:var(--muted)}.stat strong{display:block;font:clamp(22px,3vw,38px) var(--serif);margin-top:10px;overflow-wrap:anywhere}
.archive{display:grid;grid-template-columns:.8fr 1.2fr;gap:5vw}.rows{border-top:1px solid var(--ink)}.row{display:grid;grid-template-columns:45px 1fr 20px;gap:12px;padding:20px 0;border-bottom:1px solid var(--line);align-items:center}
.row small{font:10px var(--mono);color:var(--purple)}.row h3{font:22px var(--serif);margin:0}.row p{font-size:11px;color:var(--muted);margin:5px 0}
.chart{background:#e5e1db;padding:22px;min-height:300px}.chart canvas{max-height:260px}
.team{display:grid;grid-template-columns:repeat(4,1fr);gap:20px}.member{border-top:1px solid var(--ink);padding:18px 0}.member small{font:10px var(--mono);color:var(--purple)}.member h3{font:23px var(--serif);margin:18px 0 5px}.member p{font-size:11px;color:var(--muted)}
.reveal{opacity:0;transform:translateY(32px)}footer{background:var(--dark);color:white;padding:55px 5%}.foot{width:min(1160px,100%);margin:auto;display:flex;justify-content:space-between;align-items:end;gap:25px}
.foot-title{font:clamp(35px,6vw,72px)/.95 var(--serif)}.foot small{font:9px var(--mono);line-height:2;color:#bcb3c7}.note{font-size:11px;line-height:1.7;color:#bcb3c7;margin-top:20px}.empty{font-size:13px;line-height:1.8;color:#d8cfdf}
@media(max-width:760px){nav{flex-wrap:wrap}.links{order:3;width:100%;overflow-x:auto;padding-top:13px}.hero{padding-top:60px}.hero-grid,.two,.sim,.archive{grid-template-columns:1fr}.hero-art{min-height:320px}.head{display:block}.intro{margin-top:15px}.phase-grid{grid-template-columns:repeat(2,1fr)}.result{grid-template-columns:1fr}.team{grid-template-columns:repeat(2,1fr)}section{padding:80px 0}.foot{display:block}.foot small{display:block;margin-top:25px}.live-card{grid-template-columns:120px 1fr;gap:18px}.live-orb{width:115px}}
@media(max-width:420px){.hero h1{font-size:57px}.phase{padding:15px}.phase h3{font-size:19px}.stats{grid-template-columns:1fr}.live-card{grid-template-columns:1fr}.live-orb{width:135px}}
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
</div></section>
<section id="calendar"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="03 / LUNAR CALENDAR" data-id="03 / KALENDER BULAN">03 / LUNAR CALENDAR</div><h2 class="title" data-en="The Moon,<br>day by day." data-id="Bulan,<br>hari demi hari.">The Moon,<br>day by day.</h2></div>
 <p class="intro" data-en="See the current Moon phase and why it looks that way, then browse dates in your Excel archive." data-id="Lihat fase Bulan saat ini beserta alasannya, lalu telusuri tanggal dalam arsip Excel.">See the current Moon phase and why it looks that way, then browse dates in your Excel archive.</p></div>
 <div class="panel reveal">
  <div class="live-card">
   <div><div class="live-orb" id="liveOrb"></div><div id="liveOrbLabel" class="live-time" style="text-align:center;margin-top:12px">Moon phase</div></div>
   <div>
    <div class="live-status" id="liveStatus">NASA/JPL · LIVE DATA</div>
    <div class="live-phase" id="livePhase">Loading today's Moon…</div>
    <div class="live-time" id="liveTime">—</div>
    <p id="liveWhy" class="intro" style="max-width:650px;margin-top:18px" data-en="The Moon's phase depends on how much of its sunlit half is visible from Earth." data-id="Fase Bulan ditentukan oleh seberapa banyak bagian Bulan yang terkena cahaya Matahari terlihat dari Bumi.">The Moon's phase depends on how much of its sunlit half is visible from Earth.</p>
   </div>
  </div>
  <div class="kicker" style="color:#c7bdcf" data-en="LOOK UP AN ARCHIVE OBSERVATION" data-id="CARI DATA ARSIP">LOOK UP AN ARCHIVE OBSERVATION</div>
  <div style="display:flex;gap:12px;flex-wrap:wrap;margin:22px 0"><input type="date" id="date"><button class="lang" id="latest" data-en="LATEST DATE" data-id="TANGGAL TERAKHIR">LATEST DATE</button></div>
  <div id="calout"></div><p class="note" id="calnote"></p>
  <p class="note" id="liveError" style="color:#d8cfdf"></p>
 </div>
</div></section>
<section id="simulator"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="04 / MOON EXPLORER" data-id="04 / PENJELAJAH BULAN">04 / MOON EXPLORER</div><h2 class="title" data-en="Move through<br>the lunar record." data-id="Jelajahi<br>catatan Bulan.">Move through<br>the lunar record.</h2></div>
 <p class="intro" data-en="Move the slider to explore available observations from the Excel archive." data-id="Geser pengatur untuk menjelajahi data pengamatan dari arsip Excel.">Move the slider to explore available observations from the Excel archive.</p></div>
 <div class="sim"><div class="sim-stage reveal" style="display:flex;flex-direction:column;justify-content:center;align-items:center;gap:18px"><div class="sim-moon" id="simMoon"></div><div id="simMoonLabel" style="font:15px var(--mono);letter-spacing:1px;color:#e8e1ee;text-align:center">—</div></div>
 <div class="reveal"><div class="kicker" data-en="SELECT AN OBSERVATION" data-id="PILIH PENGAMATAN">SELECT AN OBSERVATION</div><h3 id="simPhase" style="font:38px var(--serif)">Moon observation</h3>
 <p id="simDate" class="intro">—</p><input type="range" id="slider" min="0" max="0" value="0">
 <p id="simWhy" class="intro" style="margin-top:20px">—</p></div></div>
</div></section>
<section id="data"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="05 / DATA ARCHIVE" data-id="05 / ARSIP DATA">05 / DATA ARCHIVE</div><h2 class="title" data-en="Numbers tell<br>a story." data-id="Angka juga<br>bercerita.">Numbers tell<br>a story.</h2></div>
 <p class="intro" data-en="Explore the measurements and patterns contained in the Excel lunar dataset." data-id="Jelajahi pengukuran dan pola yang terdapat dalam dataset Bulan Excel.">Explore the measurements and patterns contained in the Excel lunar dataset.</p></div>
 <div class="stats"><div class="stat reveal"><small data-en="OBSERVATIONS" data-id="JUMLAH PENGAMATAN">OBSERVATIONS</small><strong id="count">—</strong></div>
 <div class="stat reveal"><small data-en="AVERAGE ILLUMINATION" data-id="RATA-RATA PENCAHAYAAN">AVERAGE ILLUMINATION</small><strong id="avgI">—</strong></div>
 <div class="stat reveal"><small data-en="AVERAGE DISTANCE" data-id="RATA-RATA JARAK">AVERAGE DISTANCE</small><strong id="avgD">—</strong></div></div>
 <div class="archive"><div class="rows reveal">
 <div class="row"><small>01</small><div><h3 data-en="Observation period" data-id="Periode pengamatan">Observation period</h3><p id="period">—</p></div>↗</div>
 <div class="row"><small>02</small><div><h3 data-en="Live source" data-id="Sumber realtime">Live source</h3><p>NASA/JPL Horizons API</p></div>↗</div>
 <div class="row"><small>03</small><div><h3 data-en="Archive source" data-id="Sumber arsip">Archive source</h3><p>Excel workbook · Python · Pandas</p></div>↗</div></div>
 <div class="chart reveal"><div class="kicker" data-en="ILLUMINATION OVER TIME · EXCEL ARCHIVE" data-id="PENCAHAYAAN DARI WAKTU KE WAKTU · ARSIP EXCEL">ILLUMINATION OVER TIME · EXCEL ARCHIVE</div><canvas id="chart"></canvas><p id="chartEmpty" class="note" style="color:#77727a;display:none"></p></div></div>
 <p class="note" style="color:#77727a" data-en="Live values come from NASA/JPL Horizons. Calendar archive, explorer, and historical chart values come from the uploaded workbook." data-id="Nilai realtime berasal dari NASA/JPL Horizons. Kalender arsip, penjelajah, dan grafik historis berasal dari workbook yang diunggah.">Live values come from NASA/JPL Horizons. Calendar archive, explorer, and historical chart values come from the uploaded workbook.</p>
</div></section>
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
 <p class="intro" data-en="NASA/JPL ephemeris data and the Excel archive are processed into an interactive experience." data-id="Data ephemeris NASA/JPL dan arsip Excel diolah menjadi pengalaman interaktif.">NASA/JPL ephemeris data and the Excel archive are processed into an interactive experience.</p></div>
 <div class="rows">
 <div class="row reveal"><small>01</small><div><h3 data-en="Collect" data-id="Mengumpulkan">Collect</h3><p data-en="Retrieve current ephemeris from NASA/JPL and load historical workbook records." data-id="Mengambil ephemeris terkini dari NASA/JPL dan memuat catatan historis workbook.">Retrieve current ephemeris from NASA/JPL and load historical workbook records.</p></div>↗</div>
 <div class="row reveal"><small>02</small><div><h3 data-en="Process" data-id="Mengolah">Process</h3><p data-en="Read, validate, and organize observations with Python and Pandas." data-id="Membaca, memvalidasi, dan mengolah pengamatan dengan Python dan Pandas.">Read, validate, and organize observations with Python and Pandas.</p></div>↗</div>
 <div class="row reveal"><small>03</small><div><h3 data-en="Visualize" data-id="Memvisualisasikan">Visualize</h3><p data-en="Present current conditions and historical patterns through the lunar interface." data-id="Menyajikan kondisi terkini dan pola historis melalui antarmuka Bulan.">Present current conditions and historical patterns through the lunar interface.</p></div>↗</div>
 </div>
</div></section>
<section id="team"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="08 / THE PEOPLE BEHIND THE PROJECT" data-id="08 / ORANG DI BALIK PROYEK">08 / THE PEOPLE BEHIND THE PROJECT</div><h2 class="title" data-en="The team." data-id="Tim kami.">The team.</h2></div>
 <p class="intro" data-en="A collaborative project built through research, data, design, and development." data-id="Proyek kolaboratif melalui riset, data, desain, dan pengembangan.">A collaborative project built through research, data, design, and development.</p></div>
 <div class="team">
 <div class="member reveal"><small>MEMBER 01</small><h3>Devina Afriza Dwi Lestari</h3><p>Project Researcher</p></div>
 <div class="member reveal"><small>MEMBER 02</small><h3>Nisrina Puteri Effendi</h3><p>Data Analyst</p></div>
 <div class="member reveal"><small>MEMBER 03</small><h3>Dwi Felisya</h3><p>Web Developer</p></div>
 <div class="member reveal"><small>MEMBER 04</small><h3>Evelyn Chiara Prasaya</h3><p>Documentation</p></div>
 </div>
</div></section>
</main>
<footer><div class="foot"><div><div class="kicker" style="color:#bcb3c7">VIDENICHI MOON PHASE</div><div class="foot-title">LOOK UP.<br>KEEP WONDERING.</div></div><small>THE LUNAR ARCHIVE<br>ASTRONOMY PROJECT · 2026<br>OBSERVE · UNDERSTAND · EXPLORE</small></div></footer>

<script>
const DATA = __DATA__;
const LIVE = __LIVE__;
let lang = 'en';
const byDate = new Map(DATA.map(item => [item.date, item]));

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

function fmt(value, digits=2) {
 if (value === null || value === undefined || Number.isNaN(Number(value))) return '—';
 return Number(value).toLocaleString(lang === 'id' ? 'id-ID' : 'en-US', {maximumFractionDigits:digits});
}
function setMoonVisual(element, illumination, phase) {
 if (!element || illumination == null) return;
 const pct = Math.max(0, Math.min(100, Number(illumination)));
 element.style.setProperty('--illum', pct);
 // Waxing dan waning diberi arah pencahayaan berbeda.
 const waxing = /Waxing|New Moon/i.test(phase || '');
 element.style.setProperty('--wax', waxing ? '1' : '-1');
 const shadowCenter = waxing ? 50 - pct : 50 + pct;
 element.style.setProperty('--shadow-x', `${shadowCenter}%`);
 element.style.setProperty('--shadow', `${100-pct}%`);
}
function updateLive() {
 const status = document.getElementById('liveStatus');
 if (!LIVE) {
  status.textContent = lang === 'id' ? 'FASE BULAN · PERHITUNGAN SIKLUS' : 'MOON PHASE · CYCLE CALCULATION';
  document.getElementById('livePhase').textContent = lang === 'id' ? 'Fase belum dapat dimuat' : 'Phase could not be loaded';
  document.getElementById('liveOrbLabel').textContent = lang === 'id' ? 'Periksa koneksi data' : 'Check data connection';
  document.getElementById('liveWhy').textContent = __LIVE_ERROR__;
  document.getElementById('liveError').textContent = '';
  return;
 }
 status.textContent = LIVE.source === 'NASA/JPL Horizons' ? 'NASA/JPL · LIVE' : (lang === 'id' ? 'FASE BULAN · HASIL PERHITUNGAN' : 'MOON PHASE · CALCULATED');
 document.getElementById('livePhase').textContent = phaseName(LIVE.phase);
 document.getElementById('liveOrbLabel').textContent = phaseName(LIVE.phase);
 document.getElementById('liveTime').textContent = (lang === 'id' ? 'WAKTU LOKAL · ' : 'LOCAL TIME · ') + LIVE.timestamp + ' WIB';
 document.getElementById('liveWhy').textContent = phaseExplanation(LIVE.phase);
 document.getElementById('liveError').textContent = '';
 setMoonVisual(document.getElementById('liveOrb'), LIVE.illumination, LIVE.phase);
 setMoonVisual(document.getElementById('heroMoon'), LIVE.illumination, LIVE.phase);
 document.querySelectorAll('#about .moon').forEach(el => setMoonVisual(el, LIVE.illumination, LIVE.phase));
}
function setLanguage(next) {
 lang = next;
 document.querySelectorAll('[data-en][data-id]').forEach(el => el.innerHTML = lang === 'id' ? el.dataset.id : el.dataset.en);
 document.getElementById('lang').textContent = lang === 'en' ? 'ID / EN' : 'EN / ID';
 updateCalendar(); updateSimulator(); updateLive();
}
document.getElementById('lang').addEventListener('click', () => setLanguage(lang === 'en' ? 'id' : 'en'));

const dateInput = document.getElementById('date');
if (DATA.length) {
 dateInput.min = DATA[0].date; dateInput.max = DATA[DATA.length-1].date; dateInput.value = DATA[DATA.length-1].date;
}
function updateCalendar() {
 const output = document.getElementById('calout');
 const note = document.getElementById('calnote');
 if (!DATA.length) {
  output.innerHTML = '<p class="empty">Dataset belum terbaca. Periksa file Excel dan kolom tanggal.</p>';
  note.textContent = ''; return;
 }
 const item = byDate.get(dateInput.value);
 if (!item) {
  output.innerHTML = '<p class="empty">' + (lang === 'id' ? 'Tidak ada data arsip untuk tanggal ini.' : 'No archive observation for this date.') + '</p>';
  note.textContent = DATA[0].date + ' — ' + DATA[DATA.length-1].date; return;
 }
 output.innerHTML = `<div class="kicker">${lang === 'id' ? 'FASE BULAN PADA TANGGAL INI' : 'MOON PHASE ON THIS DATE'}</div>
 <h2 style="font:clamp(30px,5vw,52px) var(--serif);margin:12px 0 14px">${phaseName(item.phase)}</h2>
 <div class="result"><div><span>${lang === 'id' ? 'TANGGAL' : 'DATE'}</span><strong>${item.date}</strong></div></div>
 <p class="intro" style="margin-top:18px">${phaseExplanation(item.phase)}</p>`;
 note.textContent = lang === 'id' ? 'Nama fase diambil dari dataset Excel. Jika label fase kosong, website memperkirakannya dari siklus Bulan.' : 'The phase name comes from the Excel archive. If its phase label is blank, the website estimates it from the lunar cycle.';
}
dateInput.addEventListener('change', updateCalendar);
document.getElementById('latest').addEventListener('click', () => {
 if (DATA.length) { dateInput.value = DATA[DATA.length-1].date; updateCalendar(); }
});

const slider = document.getElementById('slider');
if (DATA.length) slider.max = DATA.length - 1;
function updateSimulator() {
 if (!DATA.length) {
  document.getElementById('simPhase').textContent = lang === 'id' ? 'Dataset belum tersedia' : 'Dataset unavailable';
  document.getElementById('simDate').textContent = '';
  document.getElementById('simMoonLabel').textContent = lang === 'id' ? 'Dataset belum tersedia' : 'Dataset unavailable'; return;
 }
 const item = DATA[Number(slider.value)];
 document.getElementById('simPhase').textContent = phaseName(item.phase);
 document.getElementById('simMoonLabel').textContent = phaseName(item.phase);
 document.getElementById('simDate').textContent = item.date;
 document.getElementById('simWhy').textContent = phaseExplanation(item.phase);
 setMoonVisual(document.getElementById('simMoon'), item.illumination, item.phase);
}
slider.addEventListener('input', updateSimulator);

const illum = DATA.filter(item => item.illumination !== null && !Number.isNaN(Number(item.illumination)));
const dist = DATA.filter(item => item.distance !== null && !Number.isNaN(Number(item.distance)));
document.getElementById('count').textContent = fmt(DATA.length, 0);
document.getElementById('avgI').textContent = illum.length ? fmt(illum.reduce((s,x)=>s+Number(x.illumination),0)/illum.length)+'%' : '—';
document.getElementById('avgD').textContent = dist.length ? fmt(dist.reduce((s,x)=>s+Number(x.distance),0)/dist.length)+' km' : '—';
document.getElementById('period').textContent = DATA.length ? DATA[0].date+' — '+DATA[DATA.length-1].date : '—';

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
updateCalendar(); updateSimulator(); updateLive();

// GSAP scroll effects remain as in the original design.
if (window.gsap && window.ScrollTrigger) {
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
html = html.replace("__LIVE__", live_json)
html = html.replace("__LIVE_ERROR__", json.dumps(live_error, ensure_ascii=False))
components.html(html, height=1100, scrolling=True)
