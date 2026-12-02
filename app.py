import json
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="VIDENICHI — The Lunar Archive",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# app.py dan dataset_moon_phase.xlsx harus berada di folder yang sama.
DATA_FILE = Path(__file__).parent / "dataset_moon_phase.xlsx"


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
        return pd.DataFrame(), "File dataset_moon_phase.xlsx tidak ditemukan."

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
        best[phase_col].astype("string")
        if phase_col is not None
        else "Unknown"
    )
    result["illumination"] = (
        pd.to_numeric(best[illum_col], errors="coerce")
        if illum_col is not None
        else pd.NA
    )
    result["distance"] = (
        pd.to_numeric(best[dist_col], errors="coerce")
        if dist_col is not None
        else pd.NA
    )

    result = result.dropna(subset=["date"]).sort_values("date").reset_index(drop=True)
    result["date"] = result["date"].dt.strftime("%Y-%m-%d")

    if result.empty:
        return pd.DataFrame(), f"Tidak ada tanggal valid di sheet {sheet_name}."

    return result, f"Data berhasil dibaca dari sheet: {sheet_name}"


modified_time = DATA_FILE.stat().st_mtime if DATA_FILE.exists() else 0
df, status = load_data(str(DATA_FILE), modified_time)
records = df.to_dict(orient="records") if not df.empty else []
data_json = json.dumps(records, ensure_ascii=False, default=str)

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
        "Pastikan dataset_moon_phase.xlsx berada satu folder dengan app.py "
        "di branch yang dipakai Streamlit."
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
.moon{width:min(65%,350px);aspect-ratio:1;border-radius:50%;position:relative;background:radial-gradient(circle at 32% 28%,#f5f0e8,#c5bdc5 35%,#77717e 70%,#302c38);box-shadow:inset -38px -18px 65px #09080f,0 0 70px #d9cde433}
.moon:after{content:'';position:absolute;inset:0;border-radius:50%;background:radial-gradient(circle at 62% 35%,#716b76 0 5%,transparent 5.5%),radial-gradient(circle at 38% 65%,#77717b 0 8%,transparent 8.5%);opacity:.5}
.hero-bottom{display:flex;justify-content:space-between;border-top:1px solid var(--line);padding-top:18px;margin-top:45px;font:10px var(--mono);letter-spacing:1.5px;color:var(--muted)}
section{padding:110px 0}.head{display:flex;justify-content:space-between;align-items:end;gap:30px;margin-bottom:45px}
.title{font:500 clamp(40px,6vw,78px)/.98 var(--serif);letter-spacing:-.045em;margin:15px 0}.intro{max-width:360px;font-size:13px;line-height:1.9;color:var(--muted)}
.two{display:grid;grid-template-columns:1fr 1fr;gap:7vw;align-items:center}.dark-art{min-height:390px;background:radial-gradient(ellipse,#393244,#17151d 70%);display:grid;place-items:center;position:relative;overflow:hidden}
.quote{font:italic clamp(28px,4vw,48px)/1.2 var(--serif);margin:0 0 22px}
.phase-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:1px;background:var(--line);border:1px solid var(--line)}.phase{background:var(--paper);padding:23px;min-height:215px;transition:.3s}.phase:hover{background:#e7e2eb;transform:translateY(-4px)}
.phase small{font:10px var(--mono);color:var(--purple)}.phase h3{font:23px var(--serif);margin:18px 0 8px}.phase p{font-size:12px;line-height:1.7;color:var(--muted)}
.panel{background:var(--dark);color:#faf9f6;padding:35px}.panel input{background:transparent;color:white;border:1px solid #ffffff66;padding:11px}.panel button{color:white;border-color:#ffffff77}
.result{display:grid;grid-template-columns:repeat(3,1fr);gap:20px;border-top:1px solid #ffffff44;padding-top:25px;margin-top:25px}.result span{font:9px var(--mono);letter-spacing:1.5px;color:#bcb3c7}.result strong{display:block;font:25px var(--serif);margin-top:8px;overflow-wrap:anywhere}
.sim{display:grid;grid-template-columns:1fr 1fr;gap:5vw;align-items:center}.sim-stage{height:390px;background:radial-gradient(ellipse,#393244,#17151d 70%);display:grid;place-items:center}
.sim-moon{width:220px;height:220px;border-radius:50%;background:radial-gradient(circle at 32% 28%,#f5f0e8,#aaa1ad 60%,#514b59);box-shadow:inset -30px -10px 50px #09080f;position:relative;overflow:hidden}
.sim-moon:after{content:'';position:absolute;inset:0 0 0 auto;width:var(--shadow,50%);background:#100e17;border-radius:50%}.sim input[type=range]{width:100%;accent-color:var(--purple)}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:20px;margin:35px 0}.stat{border-top:1px solid var(--line);padding-top:15px}.stat small{font:9px var(--mono);letter-spacing:1px;color:var(--muted)}.stat strong{display:block;font:clamp(22px,3vw,38px) var(--serif);margin-top:10px;overflow-wrap:anywhere}
.archive{display:grid;grid-template-columns:.8fr 1.2fr;gap:5vw}.rows{border-top:1px solid var(--ink)}.row{display:grid;grid-template-columns:45px 1fr 20px;gap:12px;padding:20px 0;border-bottom:1px solid var(--line);align-items:center}
.row small{font:10px var(--mono);color:var(--purple)}.row h3{font:22px var(--serif);margin:0}.row p{font-size:11px;color:var(--muted);margin:5px 0}
.chart{background:#e5e1db;padding:22px;min-height:300px}.chart canvas{max-height:260px}
.team{display:grid;grid-template-columns:repeat(4,1fr);gap:20px}.member{border-top:1px solid var(--ink);padding:18px 0}.member small{font:10px var(--mono);color:var(--purple)}.member h3{font:23px var(--serif);margin:18px 0 5px}.member p{font-size:11px;color:var(--muted)}
.reveal{opacity:0;transform:translateY(32px)}footer{background:var(--dark);color:white;padding:55px 5%}.foot{width:min(1160px,100%);margin:auto;display:flex;justify-content:space-between;align-items:end;gap:25px}
.foot-title{font:clamp(35px,6vw,72px)/.95 var(--serif)}.foot small{font:9px var(--mono);line-height:2;color:#bcb3c7}.note{font-size:11px;line-height:1.7;color:#bcb3c7;margin-top:20px}.empty{font-size:13px;line-height:1.8;color:#d8cfdf}

/* DATA SOURCES & WORKFLOW */
.source-heading{margin-top:78px;margin-bottom:28px;border-top:1px solid var(--line);padding-top:28px}
.source-grid{display:grid;grid-template-columns:repeat(2,1fr);gap:1px;background:var(--line);border:1px solid var(--line)}
.source-card{background:var(--paper);padding:27px;min-height:205px;transition:background .3s,transform .3s}
.source-card:hover{background:#e7e2eb;transform:translateY(-3px)}
.source-card small{font:10px var(--mono);color:var(--purple);letter-spacing:1.5px}
.source-card h3{font:25px var(--serif);margin:18px 0 10px}
.source-card p{font-size:12px;line-height:1.8;color:var(--muted)}
.source-status{display:inline-block;margin-top:10px;padding:6px 9px;border:1px solid var(--line);font:9px var(--mono);color:var(--muted)}
.device-clock{font:22px var(--serif);margin-top:12px}
.workflow-note{font-size:11px;line-height:1.8;color:var(--muted);margin-top:18px}
@media(max-width:760px){.source-grid{grid-template-columns:1fr}}

@media(max-width:760px){nav{flex-wrap:wrap}.links{order:3;width:100%;overflow-x:auto;padding-top:13px}.hero{padding-top:60px}.hero-grid,.two,.sim,.archive{grid-template-columns:1fr}.hero-art{min-height:320px}.head{display:block}.intro{margin-top:15px}.phase-grid{grid-template-columns:repeat(2,1fr)}.result{grid-template-columns:1fr}.team{grid-template-columns:repeat(2,1fr)}section{padding:80px 0}.foot{display:block}.foot small{display:block;margin-top:25px}}
@media(max-width:420px){.hero h1{font-size:57px}.phase{padding:15px}.phase h3{font-size:19px}.stats{grid-template-columns:1fr}}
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
  <div class="hero-art"><div class="stars"></div><div class="orbit"></div><div class="moon"></div></div>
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
 <p class="intro" data-en="Choose a date to view the lunar observation recorded in the dataset." data-id="Pilih tanggal untuk melihat pengamatan Bulan yang tercatat dalam dataset.">Choose a date to view the lunar observation recorded in the dataset.</p></div>
 <div class="panel reveal"><div class="kicker" style="color:#c7bdcf" data-en="LOOK UP AN OBSERVATION" data-id="CARI DATA PENGAMATAN">LOOK UP AN OBSERVATION</div>
 <div style="display:flex;gap:12px;flex-wrap:wrap;margin:22px 0"><input type="date" id="date"><button class="lang" id="latest" data-en="LATEST DATE" data-id="TANGGAL TERAKHIR">LATEST DATE</button></div>
 <div id="calout"></div><p class="note" id="calnote"></p></div>
</div></section>
<section id="simulator"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="04 / MOON EXPLORER" data-id="04 / PENJELAJAH BULAN">04 / MOON EXPLORER</div><h2 class="title" data-en="Move through<br>the lunar record." data-id="Jelajahi<br>catatan Bulan.">Move through<br>the lunar record.</h2></div>
 <p class="intro" data-en="Move the slider to explore available observations. This is a data browser, not a 3D orbital simulation." data-id="Geser pengatur untuk menjelajahi data pengamatan. Fitur ini merupakan penjelajah data, bukan simulasi orbit 3D.">Move the slider to explore available observations. This is a data browser, not a 3D orbital simulation.</p></div>
 <div class="sim"><div class="sim-stage reveal"><div class="sim-moon" id="simMoon"></div></div>
 <div class="reveal"><div class="kicker" data-en="SELECT AN OBSERVATION" data-id="PILIH PENGAMATAN">SELECT AN OBSERVATION</div><h3 id="simPhase" style="font:38px var(--serif)">Moon observation</h3>
 <p id="simDate" class="intro">—</p><input type="range" id="slider" min="0" max="0" value="0">
 <div class="stats" style="grid-template-columns:1fr 1fr"><div class="stat"><small data-en="ILLUMINATION" data-id="PENCAHAYAAN">ILLUMINATION</small><strong id="simIllum">—</strong></div><div class="stat"><small data-en="DISTANCE" data-id="JARAK">DISTANCE</small><strong id="simDist">—</strong></div></div></div></div>
</div></section>
<section id="data"><div class="wrap">
 <div class="head reveal"><div><div class="kicker" data-en="05 / DATA ARCHIVE" data-id="05 / ARSIP DATA">05 / DATA ARCHIVE</div><h2 class="title" data-en="Numbers tell<br>a story." data-id="Angka juga<br>bercerita.">Numbers tell<br>a story.</h2></div>
 <p class="intro" data-en="Explore the measurements and patterns contained in the lunar dataset." data-id="Jelajahi pengukuran dan pola yang terdapat dalam dataset Bulan.">Explore the measurements and patterns contained in the lunar dataset.</p></div>
 <div class="stats"><div class="stat reveal"><small data-en="OBSERVATIONS" data-id="JUMLAH PENGAMATAN">OBSERVATIONS</small><strong id="count">—</strong></div>
 <div class="stat reveal"><small data-en="AVERAGE ILLUMINATION" data-id="RATA-RATA PENCAHAYAAN">AVERAGE ILLUMINATION</small><strong id="avgI">—</strong></div>
 <div class="stat reveal"><small data-en="AVERAGE DISTANCE" data-id="RATA-RATA JARAK">AVERAGE DISTANCE</small><strong id="avgD">—</strong></div></div>
 <div class="archive"><div class="rows reveal">
 <div class="row"><small>01</small><div><h3 data-en="Observation period" data-id="Periode pengamatan">Observation period</h3><p id="period">—</p></div>↗</div>
 <div class="row"><small>02</small><div><h3 data-en="Data source" data-id="Sumber data">Data source</h3><p>NASA JPL Horizons (as documented in workbook)</p></div>↗</div>
 <div class="row"><small>03</small><div><h3 data-en="Processing" data-id="Pengolahan">Processing</h3><p>Python · Pandas · Streamlit</p></div>↗</div></div>
 <div class="chart reveal"><div class="kicker" data-en="ILLUMINATION OVER TIME" data-id="PENCAHAYAAN DARI WAKTU KE WAKTU">ILLUMINATION OVER TIME</div><canvas id="chart"></canvas><p id="chartEmpty" class="note" style="color:#77727a;display:none"></p></div></div>

 <div class="source-heading reveal">
  <div class="kicker" data-en="DATA SOURCES & SYSTEM WORKFLOW" data-id="SUMBER DATA & ALUR KERJA SISTEM">DATA SOURCES & SYSTEM WORKFLOW</div>
  <h2 class="title" data-en="Where does<br>the data come from?" data-id="Dari mana<br>data diperoleh?">Where does<br>the data come from?</h2>
  <p class="intro" data-en="VIDENICHI combines astronomical references, historical observations, and interactive technology to explore the Moon." data-id="VIDENICHI menggabungkan referensi astronomi, data pengamatan historis, dan teknologi interaktif untuk mempelajari Bulan.">VIDENICHI combines astronomical references, historical observations, and interactive technology to explore the Moon.</p>
 </div>
 <div class="source-grid">
  <article class="source-card reveal"><small>01 / ASTRONOMICAL DATA</small><h3>NASA / JPL Horizons</h3><p data-en="Provides astronomical ephemeris information, including the Moon's position, distance from Earth, and illuminated fraction." data-id="Menyediakan informasi ephemeris astronomi, termasuk posisi Bulan, jarak dari Bumi, dan bagian permukaan yang diterangi.">Provides astronomical ephemeris information, including the Moon's position, distance from Earth, and illuminated fraction.</p><span class="source-status" data-en="ASTRONOMICAL DATA SOURCE" data-id="SUMBER DATA ASTRONOMI">ASTRONOMICAL DATA SOURCE</span></article>
  <article class="source-card reveal"><small>02 / LUNAR EVENTS</small><h3>USNO</h3><p data-en="Provides the occurrence times of the four primary lunar phases: New Moon, First Quarter, Full Moon, and Last Quarter." data-id="Menyediakan waktu terjadinya empat fase utama Bulan: Bulan Baru, Perbani Awal, Purnama, dan Perbani Akhir.">Provides the occurrence times of the four primary lunar phases: New Moon, First Quarter, Full Moon, and Last Quarter.</p><span class="source-status" data-en="LUNAR PHASE REFERENCE" data-id="REFERENSI FASE BULAN">LUNAR PHASE REFERENCE</span></article>
  <article class="source-card reveal"><small>03 / TIME REFERENCE</small><h3>Device Time</h3><p data-en="Uses the date and time from the user's device as the default time reference. A user-selected date can replace this default." data-id="Menggunakan tanggal dan waktu perangkat sebagai acuan awal. Pengguna juga dapat memilih tanggal lain sebagai pengganti waktu default.">Uses the date and time from the user's device as the default time reference. A user-selected date can replace this default.</p><div class="device-clock" id="deviceClock">--:--:--</div><span class="source-status" data-en="LOCAL DEVICE CLOCK" data-id="JAM PERANGKAT LOKAL">LOCAL DEVICE CLOCK</span></article>
  <article class="source-card reveal"><small>04 / HISTORICAL RECORDS</small><h3>Excel Dataset</h3><p data-en="Stores historical lunar observations used in Data Archive, such as dates, phase names, illumination, and distance when those columns are available." data-id="Menyimpan catatan pengamatan Bulan historis untuk Data Archive, seperti tanggal, nama fase, iluminasi, dan jarak jika kolom tersebut tersedia.">Stores historical lunar observations used in Data Archive, such as dates, phase names, illumination, and distance when those columns are available.</p><span class="source-status" data-en="HISTORICAL DATASET" data-id="DATASET HISTORIS">HISTORICAL DATASET</span></article>
  <article class="source-card reveal"><small>05 / INTERACTIVE TECHNOLOGY</small><h3>JavaScript</h3><p data-en="Controls interactive date selection and updates the lunar visualization and displayed information when the selected observation changes." data-id="Mengatur pemilihan tanggal interaktif serta memperbarui visualisasi Bulan dan informasi yang ditampilkan ketika pilihan pengamatan berubah.">Controls interactive date selection and updates the lunar visualization and displayed information when the selected observation changes.</p><span class="source-status" data-en="INTERACTIVE INTERFACE" data-id="ANTARMUKA INTERAKTIF">INTERACTIVE INTERFACE</span></article>
 </div>
 <div class="source-heading reveal">
  <div class="kicker" data-en="SYSTEM WORKFLOW" data-id="ALUR KERJA SISTEM">SYSTEM WORKFLOW</div>
  <h2 class="title" data-en="From time<br>to lunar insight." data-id="Dari waktu<br>menjadi informasi Bulan.">From time<br>to lunar insight.</h2>
  <p class="intro" data-en="The following workflow describes how the planned data sources and website components work together." data-id="Alur berikut menjelaskan bagaimana sumber data dan komponen website dirancang untuk saling bekerja.">The following workflow describes how the planned data sources and website components work together.</p>
 </div>
 <div class="rows">
  <div class="row reveal"><small>01</small><div><h3 data-en="Time Input" data-id="Masukan Waktu">Time Input</h3><p data-en="Read the current device date and time, or use the date selected by the user." data-id="Membaca tanggal dan waktu perangkat saat ini, atau menggunakan tanggal yang dipilih pengguna.">Read the current device date and time, or use the date selected by the user.</p></div>↗</div>
  <div class="row reveal"><small>02</small><div><h3 data-en="Astronomical Data Retrieval" data-id="Pengambilan Data Astronomi">Astronomical Data Retrieval</h3><p data-en="NASA/JPL is intended for ephemeris data, while USNO is intended for the times of primary lunar phases." data-id="NASA/JPL direncanakan untuk data ephemeris, sedangkan USNO untuk waktu terjadinya fase-fase utama Bulan.">NASA/JPL is intended for ephemeris data, while USNO is intended for the times of primary lunar phases.</p></div>↗</div>
  <div class="row reveal"><small>03</small><div><h3 data-en="Data Processing" data-id="Pengolahan Data">Data Processing</h3><p data-en="Process the astronomical information to determine the lunar phase and related parameters for the selected time." data-id="Mengolah informasi astronomi untuk menentukan fase Bulan dan parameter terkait pada waktu yang dipilih.">Process the astronomical information to determine the lunar phase and related parameters for the selected time.</p></div>↗</div>
  <div class="row reveal"><small>04</small><div><h3 data-en="Historical Comparison" data-id="Perbandingan Data Historis">Historical Comparison</h3><p data-en="Read the Excel workbook as a historical archive and compare its available observation records." data-id="Membaca workbook Excel sebagai arsip historis dan membandingkan catatan pengamatan yang tersedia.">Read the Excel workbook as a historical archive and compare its available observation records.</p></div>↗</div>
  <div class="row reveal"><small>05</small><div><h3 data-en="Interactive Visualization" data-id="Visualisasi Interaktif">Interactive Visualization</h3><p data-en="JavaScript updates the Moon display and relevant information when the selected date or time changes." data-id="JavaScript memperbarui tampilan Bulan dan informasi terkait ketika tanggal atau waktu pilihan berubah.">JavaScript updates the Moon display and relevant information when the selected date or time changes.</p></div>↗</div>
 </div>
 <p class="workflow-note" data-en="Implementation note: the current website code reads the Excel workbook and uses JavaScript for its interactive display. NASA/JPL and USNO are described here as intended data sources; their live API connections must be implemented separately before the website can claim to retrieve real-time data from them." data-id="Catatan implementasi: kode website saat ini membaca workbook Excel dan menggunakan JavaScript untuk tampilan interaktif. NASA/JPL dan USNO dijelaskan sebagai sumber data yang direncanakan; koneksi API langsung keduanya perlu dibuat terlebih dahulu sebelum website dapat menyatakan mengambil data realtime dari sana.">Implementation note: the current website code reads the Excel workbook and uses JavaScript for its interactive display. NASA/JPL and USNO are described here as intended data sources; their live API connections must be implemented separately before the website can claim to retrieve real-time data from them.</p>

 <p class="note" style="color:#77727a" data-en="Calendar and explorer values come from the uploaded workbook. Dates outside the dataset are not invented." data-id="Nilai kalender dan penjelajah berasal dari file Excel. Tanggal di luar dataset tidak dibuat-buat.">Calendar and explorer values come from the uploaded workbook. Dates outside the dataset are not invented.</p>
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
 <p class="intro" data-en="The project turns an astronomical workbook into an interactive experience." data-id="Proyek ini mengubah lembar kerja astronomi menjadi pengalaman interaktif.">The project turns an astronomical workbook into an interactive experience.</p></div>
 <div class="rows">
 <div class="row reveal"><small>01</small><div><h3 data-en="Collect" data-id="Mengumpulkan">Collect</h3><p data-en="Gather astronomical observation records." data-id="Mengumpulkan catatan pengamatan astronomi.">Gather astronomical observation records.</p></div>↗</div>
 <div class="row reveal"><small>02</small><div><h3 data-en="Process" data-id="Mengolah">Process</h3><p data-en="Read and organize data with Python and Pandas." data-id="Membaca dan mengolah data dengan Python dan Pandas.">Read and organize data with Python and Pandas.</p></div>↗</div>
 <div class="row reveal"><small>03</small><div><h3 data-en="Visualize" data-id="Memvisualisasikan">Visualize</h3><p data-en="Present results through metrics, calendar, and charts." data-id="Menyajikan hasil melalui metrik, kalender, dan grafik.">Present results through metrics, calendar, and charts.</p></div>↗</div>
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
let lang = 'en';
const byDate = new Map(DATA.map(item => [item.date, item]));

function phaseName(value) {
 if (lang === 'en') return value || 'Unknown';
 const names = {'New Moon':'Bulan Baru','Waxing Crescent':'Sabit Awal','First Quarter':'Perbani Awal','Waxing Gibbous':'Cembung Awal','Full Moon':'Purnama','Waning Gibbous':'Cembung Akhir','Last Quarter':'Perbani Akhir','Third Quarter':'Perbani Akhir','Waning Crescent':'Sabit Akhir'};
 return names[value] || value || 'Tidak diketahui';
}
function fmt(value, digits=2) {
 if (value === null || value === undefined || Number.isNaN(Number(value))) return '—';
 return Number(value).toLocaleString(lang === 'id' ? 'id-ID' : 'en-US', {maximumFractionDigits:digits});
}
function setLanguage(next) {
 lang = next;
 document.querySelectorAll('[data-en][data-id]').forEach(el => el.innerHTML = lang === 'id' ? el.dataset.id : el.dataset.en);
 document.getElementById('lang').textContent = lang === 'en' ? 'ID / EN' : 'EN / ID';
 updateCalendar(); updateSimulator();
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
  output.innerHTML = '<p class="empty">' + (lang === 'id' ? 'Tidak ada data untuk tanggal ini.' : 'No observation for this date.') + '</p>';
  note.textContent = DATA[0].date + ' — ' + DATA[DATA.length-1].date; return;
 }
 output.innerHTML = `<div class="kicker">${lang === 'id' ? 'HASIL PENGAMATAN' : 'OBSERVATION RESULT'}</div>
 <h2 style="font:clamp(30px,5vw,52px) var(--serif);margin:12px 0 22px">${phaseName(item.phase)}</h2>
 <div class="result">
 <div><span>${lang === 'id' ? 'TANGGAL' : 'DATE'}</span><strong>${item.date}</strong></div>
 <div><span>${lang === 'id' ? 'PENCAHAYAAN' : 'ILLUMINATION'}</span><strong>${item.illumination == null ? '—' : fmt(item.illumination)+'%'}</strong></div>
 <div><span>${lang === 'id' ? 'JARAK BULAN' : 'MOON DISTANCE'}</span><strong>${item.distance == null ? '—' : fmt(item.distance)+' km'}</strong></div>
 </div>`;
 note.textContent = lang === 'id' ? 'Data berasal dari catatan dalam dataset.' : 'Values are taken from the dataset record.';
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
  document.getElementById('simDate').textContent = ''; return;
 }
 const item = DATA[Number(slider.value)];
 document.getElementById('simPhase').textContent = phaseName(item.phase);
 document.getElementById('simDate').textContent = item.date;
 document.getElementById('simIllum').textContent = item.illumination == null ? '—' : fmt(item.illumination)+'%';
 document.getElementById('simDist').textContent = item.distance == null ? '—' : fmt(item.distance)+' km';
 const illumination = item.illumination == null ? 50 : Math.max(0, Math.min(100, Number(item.illumination)));
 document.getElementById('simMoon').style.setProperty('--shadow', (100-illumination)+'%');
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
 document.getElementById('chartEmpty').textContent = DATA.length ? 'No illumination values found in the detected worksheet.' : 'Dataset not available. Check dataset_moon_phase.xlsx.';
}
updateCalendar(); updateSimulator();

function updateDeviceClock() {
 const clock = document.getElementById('deviceClock');
 if (!clock) return;
 clock.textContent = new Date().toLocaleTimeString('id-ID', {
  hour:'2-digit', minute:'2-digit', second:'2-digit'
 });
}
updateDeviceClock();
setInterval(updateDeviceClock, 1000);

// GSAP scroll effects: elements appear, hero parallax, progress indicator.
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
components.html(html, height=1100, scrolling=True)
