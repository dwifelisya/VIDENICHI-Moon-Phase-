import streamlit as st
import pandas as pd
import numpy as np
import calendar
from pathlib import Path
from datetime import date
import streamlit.components.v1 as components
# ==========================================
# PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="VIDENICHI — The Lunar Archive",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ==========================================
# DESIGN / CSS
# ==========================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=Playfair+Display:wght@400;500;600;700&family=DM+Sans:wght@300;400;500;600;700&display=swap');

:root {
    --paper: #f1eee7;
    --ink: #211f20;
    --muted: #77716c;
    --line: #d8d2c8;
    --purple: #8b79a8;
}

.stApp {
    background: var(--paper);
    color: var(--ink);
}

.block-container {
    max-width: 1250px;
    padding-top: 2rem;
    padding-bottom: 5rem;
}

h1, h2, h3 {
    font-family: 'Playfair Display', serif !important;
    color: var(--ink) !important;
}

p, label, div {
    font-family: 'DM Sans', sans-serif;
}

.topline {
    border-top: 1px solid var(--ink);
    border-bottom: 1px solid var(--line);
    padding: 13px 0;
    display: flex;
    justify-content: space-between;
    font-family: 'DM Mono', monospace;
    font-size: 11px;
    letter-spacing: 1.5px;
}

.hero-title {
    font-family: 'Playfair Display', serif;
    font-size: clamp(48px, 8vw, 105px);
    line-height: 0.98;
    letter-spacing: -4px;
    color: var(--ink);
    margin: 35px 0 20px 0;
}

.hero-subtitle {
    font-size: 15px;
    line-height: 1.8;
    color: var(--muted);
    max-width: 480px;
}

.moon-visual {
    height: 390px;
    width: 100%;
    border-radius: 3px;
    background:
      radial-gradient(circle at 35% 35%, #f5f1e9 0%, #c8c1b8 18%,
      #8b8582 38%, #333139 65%, #111116 100%);
    box-shadow: inset -35px -10px 65px #08080c,
                inset 10px 5px 35px #fff3;
    position: relative;
    overflow: hidden;
}

.moon-visual:after {
    content: "";
    position: absolute;
    width: 100%;
    height: 100%;
    background: radial-gradient(circle at 70% 60%, transparent 0%, #0008 80%);
}

.section-label {
    font-family: 'DM Mono', monospace;
    font-size: 11px;
    letter-spacing: 2px;
    color: var(--muted);
    text-transform: uppercase;
    border-top: 1px solid var(--line);
    padding-top: 15px;
    margin-bottom: 18px;
}

.big-heading {
    font-family: 'Playfair Display', serif;
    font-size: clamp(35px, 5vw, 65px);
    line-height: 1.05;
    letter-spacing: -1.5px;
    margin-bottom: 15px;
}

.body-copy {
    color: var(--muted);
    line-height: 1.8;
    font-size: 14px;
}

.archive-card {
    border-top: 1px solid var(--ink);
    padding: 20px 5px 25px 5px;
    min-height: 140px;
}

.archive-number {
    font-family: 'DM Mono', monospace;
    font-size: 11px;
    color: var(--purple);
}

.archive-title {
    font-family: 'Playfair Display', serif;
    font-size: 25px;
    margin: 15px 0 8px 0;
}

.metric-number {
    font-family: 'Playfair Display', serif;
    font-size: 35px;
    color: var(--ink);
}

.footer {
    border-top: 1px solid var(--ink);
    margin-top: 65px;
    padding-top: 18px;
    font-family: 'DM Mono', monospace;
    font-size: 10px;
    color: var(--muted);
    letter-spacing: 1px;
}

div[data-testid="stRadio"] > div {
    gap: 8px;
}

div[data-testid="stRadio"] label {
    font-size: 12px;
}

.stButton button {
    border-radius: 0;
    border: 1px solid var(--ink);
    background: transparent;
    color: var(--ink);
    padding: 8px 20px;
}

.stButton button:hover {
    background: var(--ink);
    color: white;
    border-color: var(--ink);
}

[data-testid="stMetric"] {
    background: transparent;
    border-top: 1px solid var(--line);
    padding: 15px 0;
}

[data-testid="stMetricValue"] {
    font-family: 'Playfair Display', serif;
}

hr {
    border-color: var(--line);
}
</style>
""", unsafe_allow_html=True)

# ==========================================
# DATASET
# ==========================================

FILE_PATH = "dataset_moon_phase.xlsx"

@st.cache_data
def load_data():
    path = Path(FILE_PATH)

    if not path.exists():
        return pd.DataFrame()

    try:
        sheets = pd.read_excel(path, sheet_name=None)
    except Exception:
        return pd.DataFrame()

    # Pilih sheet yang paling mungkin berisi data fase Bulan
    selected = None
    for name, frame in sheets.items():
        cols = [str(c).lower() for c in frame.columns]
        has_date = any("tanggal" in c or "date" in c or "time" in c for c in cols)
        has_phase = any("fase" in c or "phase" in c for c in cols)
        if has_date and has_phase:
            selected = frame.copy()
            break

    if selected is None:
        for frame in sheets.values():
            if not frame.empty:
                selected = frame.copy()
                break

    if selected is None:
        return pd.DataFrame()

    return selected

df = load_data()

def find_column(data, words):
    for col in data.columns:
        name = str(col).lower().replace("_", " ")
        if any(word in name for word in words):
            return col
    return None

date_col = find_column(df, ["tanggal", "date", "time"])
phase_col = find_column(df, ["fase bulan", "moon phase", "phase", "fase"])
illum_col = find_column(df, ["iluminasi", "illumination", "illuminated"])
distance_col = find_column(df, ["jarak bulan", "moon distance", "distance"])

if not df.empty and date_col:
    df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
    df = df.dropna(subset=[date_col]).sort_values(date_col)

# ==========================================
# HEADER & NAVIGATION
# ==========================================

st.markdown("""
<div class="topline">
    <span>VIDENICHI MOON PHASE</span>
    <span>THE LUNAR ARCHIVE · 2026</span>
    <span>ASTRONOMY PROJECT</span>
</div>
""", unsafe_allow_html=True)

pages = {
    "HOME": "The starting point of our lunar archive.",
    "LUNAR PHASES": "Discover the eight phases of the Moon.",
    "LUNAR CALENDAR": "Explore lunar observations by date.",
    "MOON SIMULATOR": "Explore recorded lunar movements.",
    "DATA ARCHIVE": "Measurements, statistics, and visualizations.",
    "ASTRONOMY": "Learn about the science behind the Moon.",
    "ALGORITHM": "How astronomical data is processed.",
    "SYSTEM DESIGN": "Explore the architecture of this project.",
    "OUR TEAM": "Meet the people behind VIDENICHI."
}

st.markdown('<div class="section-label">EXPLORE THE ARCHIVE</div>',
            unsafe_allow_html=True)

if "selected_page" not in st.session_state:
    st.session_state.selected_page = "HOME"

for name, description in pages.items():
    selected = st.session_state.selected_page == name

    if st.button(
        f"{'●' if selected else '○'}   {name}   —   {description}",
        key=f"nav_{name}",
        use_container_width=True
    ):
        st.session_state.selected_page = name

page = st.session_state.selected_page

st.markdown("---")

st.markdown("---")

# ==========================================
# REUSABLE HELPERS
# ==========================================

def get_phase(value):
    if pd.isna(value):
        return "Unknown"
    return str(value)

def show_footer():
    st.markdown("""
    <div class="footer">
        VIDENICHI MOON PHASE · AN EXPLORATION OF THE MOON<br><br>
        DATA-BASED ASTRONOMY PROJECT · 2026
    </div>
    """, unsafe_allow_html=True)

def show_no_data():
    st.warning(
        "Dataset belum ditemukan. Pastikan file "
        "`dataset_moon_phase.xlsx` sudah diunggah ke repository "
        "dan berada sejajar dengan app.py."
    )

# ==========================================
# HOME
# ==========================================

if page == "HOME":

    st.markdown("""
    <div class="hero-title">
        THE MOON<br>
        HAS ITS<br>
        OWN STORY.
    </div>
    <div class="hero-subtitle">
        A digital archive exploring the phases, movements,
        illumination, and distance of Earth's natural satellite.
        Discover the Moon through observation and data.
    </div>
    """, unsafe_allow_html=True)

    st.write("")

    left, right = st.columns([1.25, 1])

    with left:
        st.markdown("""
        <div class="moon-visual"></div>
        """, unsafe_allow_html=True)

    with right:
        st.markdown("""
        <div style="padding:25px 10px 10px 25px;">
            <div class="section-label">01 / INTRODUCTION</div>
            <div class="big-heading">A closer look at our Moon.</div>
            <p class="body-copy">
            The Moon is Earth's only natural satellite.
            Its changing appearance is the result of its
            position relative to the Earth and the Sun.
            </p>
            <p class="body-copy">
            Through this archive, we explore lunar phases,
            orbital movement, and astronomical data.
            </p>
        </div>
        """, unsafe_allow_html=True)

    st.write("")
    st.write("")

    st.markdown('<div class="section-label">02 / EXPLORE THE ARCHIVE</div>',
                unsafe_allow_html=True)

    cards = [
        ("01", "Lunar Phases", "Discover the eight phases of the Moon."),
        ("02", "Lunar Calendar", "Explore lunar phases by date."),
        ("03", "Moon Simulator", "Explore the available lunar observations."),
        ("04", "Data Archive", "Examine astronomical data and analysis.")
    ]

    cols = st.columns(4)
    for col, item in zip(cols, cards):
        with col:
            st.markdown(f"""
            <div class="archive-card">
                <div class="archive-number">{item[0]} / ARCHIVE</div>
                <div class="archive-title">{item[1]}</div>
                <p class="body-copy">{item[2]}</p>
            </div>
            """, unsafe_allow_html=True)

    if not df.empty:
        st.markdown('<div class="section-label">03 / DATA SNAPSHOT</div>',
                    unsafe_allow_html=True)
        a, b, c = st.columns(3)

        with a:
            st.metric("OBSERVATIONS", f"{len(df):,}")

        with b:
            if illum_col:
                values = pd.to_numeric(df[illum_col], errors="coerce").dropna()
                if not values.empty:
                    st.metric("AVERAGE ILLUMINATION", f"{values.mean():.2f}%")
                else:
                    st.metric("AVERAGE ILLUMINATION", "—")
            else:
                st.metric("AVERAGE ILLUMINATION", "—")

        with c:
            if date_col:
                st.metric("DATA PERIOD", f"{df[date_col].min():%Y}–{df[date_col].max():%Y}")
            else:
                st.metric("DATA PERIOD", "—")

# ==========================================
# LUNAR PHASES
# ==========================================

elif page == "LUNAR PHASES":

    st.markdown('<div class="section-label">01 / THE LUNAR CYCLE</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">Eight faces of the Moon.</div>',
                unsafe_allow_html=True)

    st.markdown("""
    <p class="body-copy">
    The Moon appears to change shape throughout its orbit around Earth.
    These changing appearances are called lunar phases.
    </p>
    """, unsafe_allow_html=True)

    phases = [
        ("01", "New Moon", "The illuminated side faces away from Earth."),
        ("02", "Waxing Crescent", "A small illuminated crescent becomes visible."),
        ("03", "First Quarter", "Half of the Moon appears illuminated."),
        ("04", "Waxing Gibbous", "More than half of the Moon is illuminated."),
        ("05", "Full Moon", "The visible face appears fully illuminated."),
        ("06", "Waning Gibbous", "The illuminated portion begins to decrease."),
        ("07", "Last Quarter", "Half of the Moon appears illuminated again."),
        ("08", "Waning Crescent", "A thin crescent remains before the new cycle.")
    ]

    for i in range(0, 8, 2):
        c1, c2 = st.columns(2)
        for col, item in zip([c1, c2], phases[i:i+2]):
            with col:
                st.markdown(f"""
                <div class="archive-card">
                    <div class="archive-number">PHASE {item[0]}</div>
                    <div class="archive-title">{item[1]}</div>
                    <p class="body-copy">{item[2]}</p>
                </div>
                """, unsafe_allow_html=True)

# ==========================================
# LUNAR CALENDAR
# ==========================================

elif page == "LUNAR CALENDAR":

    st.markdown('<div class="section-label">02 / LUNAR CALENDAR</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">The Moon, day by day.</div>',
                unsafe_allow_html=True)

    if df.empty or not date_col:
        show_no_data()
    else:
        min_date = df[date_col].min().date()
        max_date = df[date_col].max().date()

        selected_date = st.date_input(
            "Choose a date",
            value=max_date,
            min_value=min_date,
            max_value=max_date
        )

        result = df[df[date_col].dt.date == selected_date]

        if result.empty:
            st.info("No observation is available for this date.")
        else:
            row = result.iloc[0]

            if phase_col:
                st.markdown(
                    f'<div class="big-heading">{get_phase(row[phase_col])}</div>',
                    unsafe_allow_html=True
                )

            col1, col2 = st.columns(2)

            with col1:
                if illum_col:
                    st.metric(
                        "ILLUMINATION",
                        f"{pd.to_numeric(row[illum_col], errors='coerce'):.2f}%"
                    )

            with col2:
                if distance_col:
                    st.metric(
                        "MOON DISTANCE",
                        f"{pd.to_numeric(row[distance_col], errors='coerce'):,.2f} km"
                    )

        st.markdown("---")
        st.subheader(f"{calendar.month_name[selected_date.month]} {selected_date.year}")

        cal = calendar.monthcalendar(selected_date.year, selected_date.month)
        headers = ["MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN"]

        cols = st.columns(7)
        for col, day in zip(cols, headers):
            col.markdown(f"**{day}**")

        for week in cal:
            cols = st.columns(7)
            for col, day in zip(cols, week):
                if day == 0:
                    col.write(" ")
                    continue

                day_date = date(selected_date.year, selected_date.month, day)
                day_data = df[df[date_col].dt.date == day_date]

                if not day_data.empty and phase_col:
                    phase_name = str(day_data.iloc[0][phase_col])
                    col.markdown(f"**{day}**")
                    col.caption(phase_name)
                else:
                    col.write(day)

# ==========================================
# MOON SIMULATOR
# ==========================================

elif page == "MOON SIMULATOR":

    st.markdown('<div class="section-label">03 / MOON SIMULATOR</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">Explore the lunar record.</div>',
                unsafe_allow_html=True)

    if df.empty or not date_col:
        show_no_data()
    else:
        dates = df[date_col].dt.date.tolist()

        index = st.slider(
            "Select observation",
            min_value=0,
            max_value=len(df)-1,
            value=len(df)-1
        )

        row = df.iloc[index]

        st.markdown(f"""
        <div class="moon-visual"></div>
        <div class="section-label">OBSERVATION DATE</div>
        <div class="big-heading">{row[date_col]:%d %B %Y}</div>
        """, unsafe_allow_html=True)

        if phase_col:
            st.subheader(get_phase(row[phase_col]))

        a, b = st.columns(2)

        with a:
            if illum_col:
                st.metric(
                    "ILLUMINATION",
                    f"{pd.to_numeric(row[illum_col], errors='coerce'):.2f}%"
                )

        with b:
            if distance_col:
                st.metric(
                    "DISTANCE",
                    f"{pd.to_numeric(row[distance_col], errors='coerce'):,.2f} km"
                )

        st.caption(
            "This page displays recorded observations from the dataset. "
            "The lunar illustration is decorative, not a physical orbital simulation."
        )

# ==========================================
# DATA ARCHIVE
# ==========================================

elif page == "DATA ARCHIVE":

    st.markdown('<div class="section-label">04 / DATA & ANALYSIS</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">Numbers tell a story.</div>',
                unsafe_allow_html=True)

    if df.empty:
        show_no_data()
    else:
        st.markdown("""
        <p class="body-copy">
        Explore the available lunar observations, measurements,
        and recorded patterns in the dataset.
        </p>
        """, unsafe_allow_html=True)

        if illum_col:
            values = pd.to_numeric(df[illum_col], errors="coerce").dropna()
            if not values.empty:
                st.subheader("Moon illumination")
                st.line_chart(values.reset_index(drop=True))

        if distance_col:
            values = pd.to_numeric(df[distance_col], errors="coerce").dropna()
            if not values.empty:
                st.subheader("Moon distance")
                st.line_chart(values.reset_index(drop=True))

        if phase_col:
            st.subheader("Distribution of lunar phases")
            counts = df[phase_col].astype(str).value_counts()
            st.bar_chart(counts)

        st.markdown("---")
        st.subheader("Observation table")

        st.dataframe(df, use_container_width=True)

        csv = df.to_csv(index=False).encode("utf-8")
        st.download_button(
            "Download data as CSV",
            data=csv,
            file_name="videnichi_moon_data.csv",
            mime="text/csv"
        )

# ==========================================
# ASTRONOMY
# ==========================================

elif page == "ASTRONOMY":

    st.markdown('<div class="section-label">05 / ASTRONOMY</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">Understanding our satellite.</div>',
                unsafe_allow_html=True)

    topics = [
        ("01 / ORBIT", "The Moon orbits Earth in an elliptical path."),
        ("02 / ILLUMINATION", "The Moon does not produce its own light. It reflects sunlight."),
        ("03 / SYNODIC MONTH", "The lunar phase cycle takes approximately 29.5 days."),
        ("04 / DISTANCE", "The distance between Earth and Moon changes throughout the orbit.")
    ]

    for number, description in topics:
        st.markdown(f"""
        <div class="archive-card">
            <div class="archive-number">{number}</div>
            <p class="body-copy">{description}</p>
        </div>
        """, unsafe_allow_html=True)

# ==========================================
# ALGORITHM
# ==========================================

elif page == "ALGORITHM":

    st.markdown('<div class="section-label">06 / ALGORITHM & CODING</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">From data to discovery.</div>',
                unsafe_allow_html=True)

    st.markdown("""
    <p class="body-copy">
    The project uses astronomical observations and data processing
    to present information about the Moon in a more accessible way.
    </p>
    """, unsafe_allow_html=True)

    steps = [
        "Collect astronomical observation data.",
        "Read the dataset using Python and Pandas.",
        "Process dates, lunar phases, illumination, and distance.",
        "Present the results through tables and visualizations."
    ]

    for i, step in enumerate(steps, 1):
        st.markdown(f"""
        <div class="archive-card">
            <div class="archive-number">STEP 0{i}</div>
            <div class="archive-title">{step}</div>
        </div>
        """, unsafe_allow_html=True)

# ==========================================
# SYSTEM DESIGN
# ==========================================

elif page == "SYSTEM DESIGN":

    st.markdown('<div class="section-label">07 / SYSTEM DESIGN</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">How the archive works.</div>',
                unsafe_allow_html=True)

    st.markdown("""
    <div class="archive-card">
        <div class="archive-number">INPUT</div>
        <div class="archive-title">Astronomical Dataset</div>
        <p class="body-copy">Excel data containing Moon observations.</p>
    </div>
    <div class="archive-card">
        <div class="archive-number">PROCESS</div>
        <div class="archive-title">Python & Pandas</div>
        <p class="body-copy">Reading, organizing, and processing observations.</p>
    </div>
    <div class="archive-card">
        <div class="archive-number">OUTPUT</div>
        <div class="archive-title">VIDENICHI Website</div>
        <p class="body-copy">Calendar, phase information, and data visualization.</p>
    </div>
    """, unsafe_allow_html=True)

# ==========================================
# OUR TEAM
# ==========================================

elif page == "OUR TEAM":

    st.markdown('<div class="section-label">08 / THE PEOPLE BEHIND THE PROJECT</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="big-heading">The team.</div>',
                unsafe_allow_html=True)

    st.markdown("""
    <p class="body-copy">
    VIDENICHI MOON PHASE is a collaborative astronomy project.
    </p>
    """, unsafe_allow_html=True)

    # GANTI NAMA DAN PERAN DI BAGIAN INI
    team = [
        ("Devina Afriza Dwi Lestari", "Project Researcher"),
        ("Nisrina Puteri Effendi", "Data Analyst"),
        ("Dwi Felisya", "Web Developer"),
        ("Evelyn Chiara Prasaya", "Documentation")
    ]

    cols = st.columns(2)

    for i, member in enumerate(team):
        with cols[i % 2]:
            st.markdown(f"""
            <div class="archive-card">
                <div class="archive-number">TEAM MEMBER 0{i+1}</div>
                <div class="archive-title">{member[0]}</div>
                <p class="body-copy">{member[1]}</p>
            </div>
            """, unsafe_allow_html=True)

# ==========================================
# FOOTER
# ==========================================

show_footer()
components.html("""
<script>
  const parentDoc = window.parent.document;
  const parentWin = window.parent;

  if (!parentWin.lenisActive) {
    parentWin.lenisActive = true;

    const style = parentDoc.createElement('style');
    style.innerHTML = `
      [data-testid="stMain"].lenis { height: auto; }
      .lenis.lenis-smooth { scroll-behavior: auto !important; }
      .lenis.lenis-stopped { overflow: hidden; }
    `;
    parentDoc.head.appendChild(style);

    const loadScript = (src) => new Promise((resolve) => {
      const s = parentDoc.createElement('script');
      s.src = src;
      s.onload = resolve;
      parentDoc.head.appendChild(s);
    });

    (async () => {
      await loadScript('https://jsdelivr.net');
      await loadScript('https://jsdelivr.net');
      await loadScript('https://unpkg.com');

      parentWin.gsap.registerPlugin(parentWin.ScrollTrigger);

      const allEls = [
        parentDoc.querySelector('[data-testid="stMain"]'),
        parentDoc.querySelector('[data-testid="stAppViewContainer"]'),
        parentDoc.querySelector('section.main'),
        parentDoc.documentElement
      ].filter(Boolean);

      const wrapper = allEls.find(el => el.scrollHeight > el.clientHeight + 5) || allEls[0];
      const content = wrapper === parentDoc.documentElement ? parentDoc.body : wrapper.firstElementChild;

      if (wrapper && content) {
        const lenis = new parentWin.Lenis({
          wrapper: wrapper,
          content: content,
          duration: 1.4,
          smoothWheel: true,
          wheelMultiplier: 1.0
        });

        lenis.on('scroll', parentWin.ScrollTrigger.update);
        parentWin.gsap.ticker.add((time) => lenis.raf(time * 1000));
        parentWin.gsap.ticker.lagSmoothing(0);

        console.log('✅ LENIS ACTIVE ON:', wrapper.getAttribute('data-testid') || wrapper.tagName);
      } else {
        console.log('⚠️ No scrollable container found yet');
      }
    })();
  }
</script>
""", height=0, width=0)
