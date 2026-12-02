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


# -------------------- UI / STYLE --------------------

st.markdown("""
<style>
[data-testid="stHeader"],[data-testid="stToolbar"],#MainMenu,footer{visibility:hidden;height:0}
.stApp{background:#111018;color:#f4eff7}
.block-container{padding:1.2rem 3vw 3rem!important;max-width:1500px}
h1,h2,h3{font-family:Georgia,serif!important;color:#f4eff7}
p,li,label{color:#d3cadc}
[data-testid="stMetric"]{background:#211c2b;border:1px solid #4a4054;padding:18px;border-radius:4px}
[data-testid="stMetricLabel"]{color:#b9a9c7}
[data-testid="stMetricValue"]{color:#fff}
div[data-testid="stDataFrame"]{border:1px solid #554b60}
.stButton>button{background:#927aa9;color:white;border:0;border-radius:0;padding:.6rem 1rem}
.stButton>button:hover{background:#705d85;color:white}
hr{border-color:#4a4054}
.small-muted{font:11px monospace;color:#b8aabd;letter-spacing:1px}
.hero-box{padding:5rem 2rem 3.5rem;background:radial-gradient(ellipse at 75% 40%,#443653,#17141f 55%,#111018 85%);border:1px solid #45394f;margin-bottom:2rem}
.hero-kicker{font:11px monospace;letter-spacing:3px;color:#c0a9d4}
.hero-title{font:clamp(48px,8vw,100px)/.9 Georgia,serif;color:#f8f3fa;letter-spacing:-4px;margin:25px 0}
.hero-title em{color:#c0a8d5;font-weight:400}
.hero-copy{font-size:14px;line-height:1.9;color:#d2c7da;max-width:700px}
.section-kicker{font:10px monospace;letter-spacing:2px;color:#b69acb;margin-bottom:10px}
.section-title{font:clamp(34px,5vw,62px)/1 Georgia,serif;color:#f6f0f8;margin:0 0 18px}
.live-panel{padding:22px;background:linear-gradient(135deg,#282132,#17141f);border:1px solid #51445d;margin:12px 0 22px}
.live-status{font:10px monospace;letter-spacing:1.5px;color:#c4a9d8}
.notice{background:#282132;border-left:3px solid #a68abb;padding:14px 17px;color:#d5c9df;font-size:12px;line-height:1.7}
</style>
""", unsafe_allow_html=True)


# -------------------- LIVE PAGE, AUTO REFRESH EVERY 5 MINUTES --------------------

@st.fragment(run_every=300)
def live_research_panel():
    st.markdown("""
    <div class="hero-box">
      <div class="hero-kicker">ASTRONOMICAL DATA · LIVE RESEARCH PLATFORM</div>
      <div class="hero-title">READ THE<br><em>MOON</em><br>THROUGH DATA.</div>
      <div class="hero-copy">
        A live lunar research environment combining NASA/JPL Horizons ephemeris,
        historical astronomical training data, and machine-learning estimates.
        The Excel workbook is reserved for the historical data table.
      </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="section-kicker">01 / LIVE LUNAR OBSERVATION</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-title">The Moon, right now.</div>', unsafe_allow_html=True)

    live = None
    live_error = None
    try:
        cache_key = datetime.now(timezone.utc).strftime("%Y%m%d%H%M")
        live = get_live_moon_data(cache_key)
    except Exception as exc:
        live_error = str(exc)

    model_pack = None
    model_error = None
    try:
        history = get_historical_horizons_data()
        model_pack = train_models(
            tuple(history["date"].dt.strftime("%Y-%m-%d %H:%M:%S")),
            tuple(history["illumination"].astype(float)),
        )
    except Exception as exc:
        model_error = str(exc)

    if live is None:
        st.error(
            "Data live NASA JPL Horizons belum berhasil diambil. "
            "Tidak ada nilai live yang akan direkayasa atau diganti dengan data Excel."
        )
        st.caption(f"Detail: {live_error}")
    else:
        live_time = pd.Timestamp(live["date"])
        live_illum = float(live["illumination"])
        live_distance = float(live["distance_km"])
        live_phase_angle = float(live["phase_angle"])
        live_phase = phase_name_from_date(live_time)

        predicted_illum = None
        predicted_phase = None
        if model_pack:
            features = make_features([live_time])
            predicted_illum = float(np.clip(
                model_pack["regressor"].predict(features)[0], 0, 100
            ))
            predicted_phase = str(model_pack["classifier"].predict(features)[0])

        st.markdown(
            f'<div class="live-panel"><span class="live-status">● LIVE FROM NASA / JPL HORIZONS</span>'
            f'<br><span class="small-muted">EPHEMERIS TIME (UTC): {live_time.strftime("%d %b %Y · %H:%M:%S UTC")}'
            f' &nbsp; | &nbsp; AUTO REFRESH: 5 MINUTES</span></div>',
            unsafe_allow_html=True,
        )

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Moon illumination", f"{live_illum:.2f}%")
        c2.metric("Earth–Moon distance", f"{live_distance:,.0f} km")
        c3.metric("Phase angle", f"{live_phase_angle:.2f}°")
        c4.metric("Estimated phase", live_phase)

        st.markdown("---")
        st.markdown('<div class="section-kicker">02 / MACHINE LEARNING VS LIVE ACTUAL</div>', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Prediction meets observation.</div>', unsafe_allow_html=True)

        if model_pack:
            p1, p2, p3 = st.columns(3)
            if predicted_illum is not None:
                difference = predicted_illum - live_illum
                p1.metric(
                    "ML illumination estimate",
                    f"{predicted_illum:.2f}%",
                    delta=f"{difference:+.2f} percentage points vs actual",
                    delta_color="inverse",
                )
                p2.metric("Actual NASA illumination", f"{live_illum:.2f}%")
                p3.metric("Absolute difference", f"{abs(difference):.2f} points")

            st.markdown("#### Phase classification comparison")
            q1, q2 = st.columns(2)
            q1.metric("ML predicted phase", predicted_phase or "—")
            q2.metric("Cycle-derived phase reference", live_phase)
            st.caption(
                "Phase reference is assigned from the approximate synodic-cycle position. "
                "It is a comparison label, not a separately observed telescope image."
            )

            st.markdown("#### Model evaluation · chronological holdout")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Illumination MAE", f"{model_pack['mae']:.2f} pp")
            m2.metric("Illumination RMSE", f"{model_pack['rmse']:.2f} pp")
            m3.metric("Phase accuracy", f"{model_pack['accuracy'] * 100:.1f}%")
            m4.metric("Weighted F1", f"{model_pack['f1']:.3f}")

            st.caption(
                f"Training source: NASA/JPL Horizons daily ephemeris · "
                f"{model_pack['training_records']:,} records · "
                f"{model_pack['training_start']} to {model_pack['training_end']} · "
                f"test records: {model_pack['test_records']:,}."
            )
        else:
            st.warning(
                "Data live berhasil diperoleh, tetapi model ML belum dapat dilatih. "
                f"Detail: {model_error}"
            )

        st.markdown(
            '<div class="notice">Scientific note: NASA/JPL Horizons provides computed ephemeris '
            'values for the requested time, not a continuous telescope feed. The ML result is an '
            'experimental estimate. The live Horizons value is the reference actual value for this comparison.</div>',
            unsafe_allow_html=True,
        )

    st.markdown("---")
    st.markdown('<div class="section-kicker">03 / LIVE DATA TREND</div>', unsafe_allow_html=True)
    st.markdown(
        "The live panel refreshes every five minutes. A failed API request is shown as an error "
        "rather than silently substituting historical spreadsheet values."
    )


live_research_panel()


# -------------------- EXCEL ARCHIVE: TABLE ONLY --------------------

st.markdown("---")
st.markdown('<div class="section-kicker">04 / HISTORICAL ARCHIVE</div>', unsafe_allow_html=True)
st.markdown('<div class="section-title">The Excel dataset.</div>', unsafe_allow_html=True)
st.markdown(
    "Workbook digunakan hanya sebagai arsip tabel historis proyek. "
    "Nilai pada bagian live dan pelatihan Machine Learning berasal dari NASA/JPL Horizons."
)

modified_time = EXCEL_FILE.stat().st_mtime if EXCEL_FILE.exists() else 0
excel_df, excel_status = load_excel_table(str(EXCEL_FILE), modified_time)
st.caption(excel_status)

if not excel_df.empty:
    filter_cols = st.columns([1, 1, 2])
    date_candidates = [
        c for c in excel_df.columns
        if any(k in str(c).lower() for k in ("tanggal", "date", "time"))
    ]
    phase_candidates = [
        c for c in excel_df.columns
        if any(k in str(c).lower() for k in ("fase bulan", "moon phase", "fase"))
    ]

    filtered_excel = excel_df.copy()
    if date_candidates:
        date_col = date_candidates[0]
        parsed_dates = pd.to_datetime(filtered_excel[date_col], errors="coerce")
        with filter_cols[0]:
            date_min = parsed_dates.min()
            date_max = parsed_dates.max()
            if pd.notna(date_min) and pd.notna(date_max):
                selected_range = st.date_input(
                    "Rentang tanggal",
                    value=(date_min.date(), date_max.date()),
                    min_value=date_min.date(),
                    max_value=date_max.date(),
                )
                if isinstance(selected_range, tuple) and len(selected_range) == 2:
                    start_date, end_date = selected_range
                    filtered_excel = filtered_excel[
                        (parsed_dates.dt.date >= start_date)
                        & (parsed_dates.dt.date <= end_date)
                    ]

    if phase_candidates:
        phase_col = phase_candidates[0]
        with filter_cols[1]:
            choices = ["Semua fase"] + sorted(
                filtered_excel[phase_col].dropna().astype(str).unique().tolist()
            )
            selected_phase = st.selectbox("Fase Bulan", choices)
            if selected_phase != "Semua fase":
                filtered_excel = filtered_excel[
                    filtered_excel[phase_col].astype(str) == selected_phase
                ]

    with filter_cols[2]:
        search_text = st.text_input("Cari di tabel", placeholder="Ketik kata kunci…")
        if search_text:
            mask = filtered_excel.astype(str).apply(
                lambda col: col.str.contains(search_text, case=False, na=False)
            ).any(axis=1)
            filtered_excel = filtered_excel[mask]

    st.caption(f"Menampilkan {len(filtered_excel):,} dari {len(excel_df):,} baris arsip.")
    st.dataframe(filtered_excel, use_container_width=True, hide_index=True, height=460)

    csv_bytes = filtered_excel.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "Download filtered archive (CSV)",
        data=csv_bytes,
        file_name="videnichi_historical_archive.csv",
        mime="text/csv",
    )
else:
    st.warning(excel_status)


# -------------------- METHOD & FOOTER --------------------

st.markdown("---")
st.markdown('<div class="section-kicker">05 / DATA PIPELINE & METHOD</div>', unsafe_allow_html=True)
st.markdown('<div class="section-title">Where each number comes from.</div>', unsafe_allow_html=True)

method_left, method_right = st.columns(2)
with method_left:
    st.markdown("#### Live astronomical data")
    st.write(
        "- NASA/JPL Horizons API\n"
        "- Target: Moon (301)\n"
        "- Center: geocentric Earth (500@399)\n"
        "- Observer quantities: illuminated fraction, range, phase angle\n"
        "- Refresh interval: 5 minutes"
    )
with method_right:
    st.markdown("#### Machine-learning workflow")
    st.write(
        "- Training archive: daily NASA/JPL Horizons ephemeris, 2022 onward\n"
        "- Regression: Random Forest for illuminated fraction\n"
        "- Classification: Random Forest for eight synodic phase labels\n"
        "- Evaluation: chronological 80/20 holdout\n"
        "- Comparison: ML estimate versus current Horizons value"
    )

st.markdown(
    '<div class="notice">The Excel workbook is not used to calculate live values or train the models. '
    'It is displayed only as the project historical table. Horizons ephemeris values are computed '
    'astronomical data; they are not direct measurements from a live telescope.</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<p class="small-muted" style="text-align:center;margin-top:45px">'
    'VIDENICHI · LUNAR DATA RESEARCH · NASA/JPL HORIZONS · 2026</p>',
    unsafe_allow_html=True,
)
