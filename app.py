import streamlit as st

# ==========================================
# PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="VIDENICHI MOON PHASE",
    page_icon="🌙",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==========================================
# CUSTOM CSS
# ==========================================

st.markdown("""
<style>

/* Main background */

.stApp {
    background: #130D20;
    color: #F5F0FA;
}

/* Main content spacing */

.block-container {
    max-width: 1350px;
    padding-top: 3.5rem;
    padding-bottom: 4rem;
    padding-left: 3rem;
    padding-right: 3rem;
}

/* Sidebar */

[data-testid="stSidebar"] {
    background-color: #1B1429;
    border-right: 1px solid #40304F;
}

[data-testid="stSidebar"] .block-container {
    padding-top: 2rem;
    padding-left: 1.3rem;
    padding-right: 1.3rem;
}

/* Sidebar radio */

.stRadio > div {
    gap: 9px;
}

.stRadio label {
    color: #E7DDF1;
}

/* Hero section */

.hero {
    background: linear-gradient(
        115deg,
        #302044,
        #493260,
        #61477A
    );
    border: 1px solid #745B8E;
    border-radius: 22px;
    padding: 48px 45px;
    min-height: 260px;
    margin-bottom: 45px;
}

.hero h1 {
    color: #FFFFFF;
    font-size: 43px;
    font-weight: 700;
    margin-top: 12px;
    margin-bottom: 16px;
}

.hero p {
    color: #E2D7EC;
    font-size: 16px;
    line-height: 1.8;
}

.hero-label {
    color: #D6BDEB;
    font-size: 12px;
    letter-spacing: 2px;
    font-weight: 600;
}

/* Section title */

.section-title {
    color: #E7D5F7;
    font-size: 25px;
    font-weight: 700;
    margin-top: 45px;
    margin-bottom: 25px;
}

/* Information cards */

.info-card {
    background: #21182F;
    border: 1px solid #49375B;
    border-radius: 16px;
    padding: 27px;
    min-height: 150px;
    margin-bottom: 18px;
    transition: 0.2s ease;
}

.info-card:hover {
    border-color: #A58AC2;
    background: #281D39;
}

.info-card h3 {
    color: #E9D9FA;
    font-size: 19px;
    margin-bottom: 12px;
}

.info-card p {
    color: #C8BBD6;
    font-size: 14px;
    line-height: 1.7;
}

/* Overview cards */

.stat-card {
    background: #21182F;
    border: 1px solid #49375B;
    border-radius: 15px;
    padding: 23px;
    min-height: 120px;
}

.stat-card p {
    color: #BFAED0;
    font-size: 13px;
}

.stat-card h2 {
    color: #F0E5FC;
    font-size: 27px;
}

/* Footer */

.footer {
    text-align: center;
    color: #A99AB9;
    padding-top: 45px;
    margin-top: 50px;
    border-top: 1px solid #392B49;
    line-height: 1.8;
}

/* Responsive layout */

@media (max-width: 768px) {
    .block-container {
        padding-left: 1.2rem;
        padding-right: 1.2rem;
        padding-top: 2rem;
    }

    .hero {
        padding: 30px 24px;
    }

    .hero h1 {
        font-size: 31px;
    }
}

</style>
""", unsafe_allow_html=True)


# ==========================================
# SIDEBAR NAVIGATION
# ==========================================

with st.sidebar:

    st.markdown("## 🌙 VIDENICHI")
    st.caption("MOON PHASE PROJECT")

    st.divider()

    st.markdown("### ✦ EXPLORE")

    menu = st.radio(
        "Navigation",
        [
            "Moon Overview",
            "Lunar Phases",
            "Lunar Calendar",
            "Moon Simulator",
            "Astronomy & Theory",
            "Algorithm & Coding",
            "System Design",
            "Our Team",
            "Documentation"
        ],
        label_visibility="collapsed"
    )

    st.divider()

    st.markdown("### ✦ PROJECT")

    st.caption("VIDENICHI MOON PHASE")
    st.caption("Astronomy Project · 2026")


# ==========================================
# HOME / MOON OVERVIEW
# ==========================================

if menu == "Moon Overview":

    st.markdown("""
<div class="hero">
    <div class="hero-label">
        ASTRONOMY PROJECT · LUNAR EXPLORATION
    </div>
    <h1>VIDENICHI MOON PHASE</h1>
    <p>
        Explore the Beauty and Science of the Moon.
        Discover its phases, cycles, and the fascinating
        relationship between Earth, the Moon, and the Sun.
    </p>
</div>
""", unsafe_allow_html=True)

    st.markdown("""
    <div class="section-title">
        ✦ Moon Overview
    </div>
    """, unsafe_allow_html=True)

    st.write("""
    Welcome to VIDENICHI MOON PHASE.

    This project introduces the lunar cycle and explores
    how the Moon appears to change throughout its journey
    around Earth.
    """)

    st.write("")

    # Overview information

    col1, col2, col3 = st.columns(3, gap="large")

    with col1:
        st.markdown("""
        <div class="stat-card">
            <p>MAIN LUNAR PHASES</p>
            <h2>8 Phases</h2>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        st.markdown("""
        <div class="stat-card">
            <p>AVERAGE LUNAR CYCLE</p>
            <h2>29.5 Days</h2>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown("""
        <div class="stat-card">
            <p>PROJECT STATUS</p>
            <h2>Developing</h2>
        </div>
        """, unsafe_allow_html=True)

    # Discover section

    st.markdown("""
    <div class="section-title">
        ✦ Discover the Moon
    </div>
    """, unsafe_allow_html=True)

    col1, col2 = st.columns(2, gap="large")

    with col1:

        st.markdown("""
        <div class="info-card">
            <h3>🌑 Lunar Phases</h3>
            <p>
            Learn about the eight main phases of the Moon
            and how its illuminated appearance changes.
            </p>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("""
        <div class="info-card">
            <h3>🌌 Moon Simulator</h3>
            <p>
            Explore the changing appearance of the Moon
            through a visual simulation.
            </p>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("""
        <div class="info-card">
            <h3>💻 Algorithm & Coding</h3>
            <p>
            Discover the programming methods and
            algorithms used in this project.
            </p>
        </div>
        """, unsafe_allow_html=True)

    with col2:

        st.markdown("""
        <div class="info-card">
            <h3>📅 Lunar Calendar</h3>
            <p>
            Explore the lunar cycle through calendar-based
            information.
            </p>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("""
        <div class="info-card">
            <h3>🔭 Astronomy & Theory</h3>
            <p>
            Understand the astronomical concepts behind
            the Moon and its phases.
            </p>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("""
        <div class="info-card">
            <h3>⚙️ System Design</h3>
            <p>
            Learn how the website is structured and
            how its features work together.
            </p>
        </div>
        """, unsafe_allow_html=True)


# ==========================================
# LUNAR PHASES
# ==========================================

elif menu == "Lunar Phases":

    st.title("🌑 Lunar Phases")

    st.write("""
    The Moon appears differently throughout its orbit
    around Earth. These changing appearances are called
    lunar phases.
    """)

    st.info("Detailed lunar phase explanations will be added here.")


# ==========================================
# LUNAR CALENDAR
# ==========================================

elif menu == "Lunar Calendar":

    st.title("📅 Lunar Calendar")

    st.write("""
    Explore the lunar cycle and the dates associated
    with different Moon phases.
    """)

    st.info("The lunar calendar feature will be developed here.")


# ==========================================
# MOON SIMULATOR
# ==========================================

elif menu == "Moon Simulator":

    st.title("🌌 Moon Simulator")

    st.write("""
    This section will provide a visual representation
    of the Moon's changing appearance.
    """)

    st.info("The Moon simulator will be developed here.")


# ==========================================
# ASTRONOMY & THEORY
# ==========================================

elif menu == "Astronomy & Theory":

    st.title("🔭 Astronomy & Theory")

    st.write("""
    Learn about the Moon, its orbit, illumination,
    and its relationship with Earth and the Sun.
    """)

    st.info("Astronomy learning materials will be added here.")


# ==========================================
# ALGORITHM & CODING
# ==========================================

elif menu == "Algorithm & Coding":

    st.title("💻 Algorithm & Coding")

    st.write("""
    This section explains the logic, calculations,
    and programming used to develop the project.
    """)

    st.info("Algorithm explanations and source code will be added here.")


# ==========================================
# SYSTEM DESIGN
# ==========================================

elif menu == "System Design":

    st.title("⚙️ System Design")

    st.write("""
    Explore the structure, workflow, and design
    of the VIDENICHI MOON PHASE website.
    """)

    st.info("System diagrams and flowcharts will be added here.")


# ==========================================
# OUR TEAM
# ==========================================

elif menu == "Our Team":

    st.title("👥 Our Team")

    st.write("""
    Meet the team behind VIDENICHI MOON PHASE.
    """)
    
    st.markdown("### Project Members")

    members = [
        {
            "name": "Devina Afriza Dwi Lestari",
            "nim": "2602006",
        },
        {
            "name": "Dwi Felisya",
            "nim": "2609151",
        },
        {
            "name": "Evelyna Chiara Prasaya",
            "nim": "2612561",
        },
        {
            "name": "Nisrina Puteri Effendi",
            "nim": "2608336",
        }
    ]

    col1, col2 = st.columns(2, gap="large")

    for i, member in enumerate(members):
        with [col1, col2][i % 2]:
            st.markdown(
                f"""
                <div class="info-card">
                    <h3>🌙 {member['name']}</h3>
                    <p>NIM: {member['nim']}</p>
                </div>
                """,
                unsafe_allow_html=True
            )


# ==========================================
# DOCUMENTATION
# ==========================================

elif menu == "Documentation":

    st.title("📄 Documentation")

    st.write("""
    This section contains project reports,
    references, and development documentation.
    """)

    st.info("Project documentation will be added here.")


# ==========================================
# FOOTER
# ==========================================

st.markdown("""
<div class="footer">
    <strong>VIDENICHI MOON PHASE</strong>
    <br>
    Explore · Discover · Understand
    <br>
    Astronomy Project · 2026
</div>
""", unsafe_allow_html=True)
