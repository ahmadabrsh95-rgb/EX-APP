import re
import unicodedata
import numpy as np
import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.gridspec import GridSpec
import io

# =========================================================
# CONFIG
# =========================================================
st.set_page_config(
    page_title="Renovation Scenario Recommender",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded",
)

FILE_PATH = "trade_off_summary.xlsx"
SHEET_NAME = "TradeOff_Summary"
SCENARIOS = ["S01", "S02", "S03"]
BASELINE = "BC"

INDICATOR_ALTERNATIVES = {
    "energy": ["Total energy"],
    "gwp": ["Total GWP"],
    "overheating": [
        "Mean Overheating [% of Apr-Sep hours]",
        "Mean Overheating [% of Apr–Sep hours]",
        "Mean overheating [% of Apr-Sep hours]",
        "Mean overheating [% of Apr–Sep hours]",
    ],
    "circularity": ["Circularity score"],
}

DIRECTION = {
    "energy": "lower_better",
    "gwp": "lower_better",
    "overheating": "lower_better",
    "circularity": "higher_better",
}

INDICATOR_LABELS = {
    "energy": "Energy Use",
    "gwp": "Total GWP",
    "overheating": "Overheating",
    "circularity": "Circularity",
}

INDICATOR_UNITS = {
    "energy": "kWh/m²",
    "gwp": "kgCO₂e/m²",
    "overheating": "% hours",
    "circularity": "%",
}

INDICATOR_ICONS = {
    "energy": "⚡",
    "gwp": "🌿",
    "overheating": "🌡️",
    "circularity": "♻️",
}

SCENARIO_COLORS = {
    "S01": "#2196F3",
    "S02": "#4CAF50",
    "S03": "#FF9800",
}

SCENARIO_DESCRIPTIONS = {
    "S01": "Light Renovation",
    "S02": "Moderate Renovation",
    "S03": "Deep Renovation",
}

# =========================================================
# CUSTOM STYLES
# =========================================================
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700&family=DM+Mono:wght@400;500&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

/* Header */
.main-header {
    background: linear-gradient(135deg, #0f2027 0%, #203a43 50%, #2c5364 100%);
    border-radius: 16px;
    padding: 2.5rem 3rem;
    margin-bottom: 2rem;
    position: relative;
    overflow: hidden;
}
.main-header::before {
    content: '';
    position: absolute;
    top: -60px; right: -60px;
    width: 220px; height: 220px;
    border-radius: 50%;
    background: rgba(255,255,255,0.04);
}
.main-header h1 {
    color: #ffffff;
    font-size: 2rem;
    font-weight: 700;
    margin: 0 0 0.4rem 0;
    letter-spacing: -0.5px;
}
.main-header p {
    color: rgba(255,255,255,0.65);
    font-size: 0.95rem;
    margin: 0;
    font-weight: 400;
}
.header-tag {
    display: inline-block;
    background: rgba(255,255,255,0.12);
    color: rgba(255,255,255,0.85);
    border-radius: 6px;
    padding: 3px 10px;
    font-size: 0.75rem;
    font-weight: 500;
    letter-spacing: 0.5px;
    text-transform: uppercase;
    margin-bottom: 0.8rem;
}

/* Metric cards */
.metric-card {
    background: #ffffff;
    border: 1px solid #e8edf2;
    border-radius: 12px;
    padding: 1.2rem 1.5rem;
    margin-bottom: 1rem;
    box-shadow: 0 2px 8px rgba(0,0,0,0.04);
    transition: box-shadow 0.2s;
}
.metric-card:hover { box-shadow: 0 4px 16px rgba(0,0,0,0.08); }
.metric-card .label {
    font-size: 0.78rem;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.8px;
    color: #8a94a0;
    margin-bottom: 0.3rem;
}
.metric-card .value {
    font-size: 2rem;
    font-weight: 700;
    color: #1a2332;
    font-family: 'DM Mono', monospace;
    line-height: 1;
}
.metric-card .sub {
    font-size: 0.8rem;
    color: #6b7585;
    margin-top: 0.3rem;
}

/* Recommendation banner */
.rec-banner {
    background: linear-gradient(135deg, #1a472a 0%, #2d6a4f 100%);
    border-radius: 14px;
    padding: 2rem 2.5rem;
    color: white;
    margin-bottom: 1.5rem;
    display: flex;
    align-items: center;
    gap: 1.5rem;
}
.rec-icon {
    font-size: 3.5rem;
    line-height: 1;
}
.rec-title {
    font-size: 0.75rem;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 1px;
    color: rgba(255,255,255,0.6);
    margin-bottom: 0.3rem;
}
.rec-scenario {
    font-size: 2.2rem;
    font-weight: 700;
    color: white;
    line-height: 1.1;
}
.rec-description {
    font-size: 0.9rem;
    color: rgba(255,255,255,0.75);
    margin-top: 0.2rem;
}

/* Score bar */
.score-row {
    display: flex;
    align-items: center;
    gap: 12px;
    margin-bottom: 0.7rem;
}
.score-label { width: 80px; font-size: 0.82rem; font-weight: 500; color: #444; }
.score-bar-bg {
    flex: 1;
    background: #eef0f3;
    border-radius: 6px;
    height: 10px;
    overflow: hidden;
}
.score-bar-fill {
    height: 100%;
    border-radius: 6px;
    transition: width 0.5s ease;
}
.score-val { width: 42px; text-align: right; font-size: 0.8rem; font-family: 'DM Mono', monospace; color: #555; }

/* Indicator detail cards */
.ind-card {
    background: #f7f9fb;
    border: 1px solid #e4e9ef;
    border-radius: 10px;
    padding: 1rem 1.2rem;
    margin-bottom: 0.6rem;
}
.ind-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 0.5rem;
}
.ind-name { font-weight: 600; font-size: 0.88rem; color: #2a3444; }
.ind-direction {
    font-size: 0.7rem;
    padding: 2px 8px;
    border-radius: 4px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.5px;
}
.lower { background: #e8f5e9; color: #2e7d32; }
.higher { background: #e3f2fd; color: #1565c0; }

/* Sidebar styling */
section[data-testid="stSidebar"] {
    background: #f0f4f8;
    border-right: 1px solid #dde3ea;
}

/* Weight summary pills */
.weight-pill {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background: #e8edf3;
    border-radius: 20px;
    padding: 4px 12px;
    margin: 3px;
    font-size: 0.8rem;
    font-weight: 500;
    color: #3a4455;
}

/* Section header */
.section-header {
    font-size: 1.05rem;
    font-weight: 700;
    color: #1a2332;
    border-bottom: 2px solid #e8edf2;
    padding-bottom: 0.5rem;
    margin-bottom: 1rem;
}

/* Sensitivity table */
.sensitivity-note {
    background: #fff8e1;
    border-left: 4px solid #f59e0b;
    border-radius: 0 8px 8px 0;
    padding: 0.8rem 1.1rem;
    font-size: 0.84rem;
    color: #92400e;
    margin-bottom: 1rem;
}

/* Footer */
.footer {
    margin-top: 3rem;
    padding-top: 1.5rem;
    border-top: 1px solid #e4e9ef;
    text-align: center;
    font-size: 0.78rem;
    color: #9ca8b5;
}
</style>
""", unsafe_allow_html=True)

# =========================================================
# HELPERS
# =========================================================
def normalize_text(text):
    text = str(text)
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("–", "-").replace("—", "-").replace("−", "-")
    text = re.sub(r"\s+", " ", text.strip())
    return text.lower()


@st.cache_data
def load_data(file_path, sheet_name):
    df = pd.read_excel(file_path, sheet_name=sheet_name)
    df.columns = [str(c).strip() for c in df.columns]
    if "Indicator" not in df.columns:
        raise ValueError("Excel-arket måste innehålla en kolumn med namnet 'Indicator'.")
    df["Indicator"] = df["Indicator"].astype(str).str.strip()
    df["Indicator_clean"] = df["Indicator"].apply(normalize_text)
    return df


def find_indicator_row(df, possible_names):
    candidates = [normalize_text(x) for x in possible_names]
    for cand in candidates:
        exact = df[df["Indicator_clean"] == cand]
        if not exact.empty:
            return exact.iloc[0]
    for cand in candidates:
        contains = df[df["Indicator_clean"].str.contains(re.escape(cand), na=False)]
        if not contains.empty:
            return contains.iloc[0]
    if any("overheating" in cand for cand in candidates):
        mask = (
            df["Indicator_clean"].str.contains("overheating", na=False)
            & df["Indicator_clean"].str.contains("apr", na=False)
            & df["Indicator_clean"].str.contains("sep", na=False)
        )
        row = df.loc[mask]
        if not row.empty:
            return row.iloc[0]
    raise ValueError(f"Hittade inte indikatorrad för: {possible_names}")


def min_max_score(values, direction):
    values = np.array(values, dtype=float)
    vmin, vmax = np.min(values), np.max(values)
    if np.isclose(vmin, vmax):
        return np.ones_like(values, dtype=float)
    if direction == "lower_better":
        return (vmax - values) / (vmax - vmin)
    return (values - vmin) / (vmax - vmin)


def get_raw_and_scores(df, building):
    rows = {k: find_indicator_row(df, v) for k, v in INDICATOR_ALTERNATIVES.items()}

    # Include baseline for reference
    all_cols_keys = [BASELINE] + SCENARIOS
    raw_data, baseline_data = {}, {}

    for key, row in rows.items():
        vals_scenarios = []
        for s in SCENARIOS:
            col = f"{building}-{s}"
            if col not in df.columns:
                raise ValueError(f"Kolumn saknas i Excel: {col}")
            vals_scenarios.append(float(row[col]))

        bc_col = f"{building}-{BASELINE}"
        bc_val = float(row[bc_col]) if bc_col in df.columns else None

        raw_data[key] = np.array(vals_scenarios, dtype=float)
        baseline_data[key] = bc_val

    scores = {k: min_max_score(raw_data[k], DIRECTION[k]) for k in raw_data}
    return raw_data, scores, baseline_data


def compute_result(raw_data, scores, weights):
    total_scores = np.zeros(len(SCENARIOS), dtype=float)
    for key in scores:
        total_scores += weights[key] * scores[key]

    result_df = pd.DataFrame({
        "Scenario": SCENARIOS,
        "Energy use (kWh/m²)": raw_data["energy"],
        "Total GWP (kgCO₂e/m²)": raw_data["gwp"],
        "Overheating (%)": raw_data["overheating"],
        "Circularity (%)": raw_data["circularity"],
        "Energy score": scores["energy"],
        "GWP score": scores["gwp"],
        "Overheating score": scores["overheating"],
        "Circularity score": scores["circularity"],
        "Weighted total score": total_scores,
    })

    result_df = result_df.sort_values("Weighted total score", ascending=False).reset_index(drop=True)
    return result_df


def make_radar_chart(result_df, building_label):
    categories = ["Energy", "GWP", "Overheating", "Circularity"]
    N = len(categories)
    angles = np.linspace(0, 2 * np.pi, N, endpoint=False).tolist()
    angles += angles[:1]

    fig, ax = plt.subplots(figsize=(5, 5), subplot_kw=dict(polar=True))
    fig.patch.set_facecolor("#f7f9fb")
    ax.set_facecolor("#f7f9fb")

    for _, row in result_df.iterrows():
        scenario = row["Scenario"]
        vals = [
            row["Energy score"], row["GWP score"],
            row["Overheating score"], row["Circularity score"]
        ]
        vals += vals[:1]
        color = SCENARIO_COLORS.get(scenario, "#888")
        ax.plot(angles, vals, "o-", linewidth=2, color=color, label=f"{scenario} – {SCENARIO_DESCRIPTIONS.get(scenario, '')}")
        ax.fill(angles, vals, alpha=0.15, color=color)

    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(categories, fontsize=10, fontweight="600", color="#2a3444")
    ax.set_ylim(0, 1)
    ax.set_yticks([0.25, 0.5, 0.75, 1.0])
    ax.set_yticklabels(["0.25", "0.50", "0.75", "1.00"], fontsize=7, color="#9aa0a6")
    ax.tick_params(pad=10)
    ax.spines["polar"].set_color("#dde3ea")
    ax.grid(color="#dde3ea", linewidth=0.8)

    ax.legend(
        loc="upper right",
        bbox_to_anchor=(1.35, 1.25),
        fontsize=8.5,
        frameon=True,
        framealpha=0.9,
        edgecolor="#dde3ea",
    )
    fig.suptitle(f"Performance profil – {building_label}", fontsize=10, fontweight="600", color="#2a3444", y=1.02)
    fig.tight_layout()
    return fig


def make_bar_chart(result_df, building_label):
    sorted_df = result_df.sort_values("Scenario")

    fig, ax = plt.subplots(figsize=(6, 3.5))
    fig.patch.set_facecolor("#f7f9fb")
    ax.set_facecolor("#f7f9fb")

    scenarios = sorted_df["Scenario"].tolist()
    scores = sorted_df["Weighted total score"].tolist()
    colors = [SCENARIO_COLORS.get(s, "#888") for s in scenarios]

    bars = ax.bar(scenarios, scores, color=colors, width=0.5, zorder=3, edgecolor="white", linewidth=1.5)

    best_idx = scores.index(max(scores))
    bars[best_idx].set_edgecolor("#ffd700")
    bars[best_idx].set_linewidth(2.5)

    for bar, val, sc in zip(bars, scores, scenarios):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            val + 0.015,
            f"{val:.3f}",
            ha="center", va="bottom",
            fontsize=9, fontweight="600",
            color=SCENARIO_COLORS.get(sc, "#444"),
            fontfamily="monospace"
        )
        label = SCENARIO_DESCRIPTIONS.get(sc, "")
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            -0.06,
            label,
            ha="center", va="top",
            fontsize=7.5, color="#6b7585",
            transform=ax.get_xaxis_transform()
        )

    ax.set_ylabel("Viktat totalpoäng", fontsize=9, color="#4a5568")
    ax.set_ylim(0, min(1.0, max(scores) * 1.25))
    ax.grid(axis="y", linestyle="--", linewidth=0.6, alpha=0.5, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#dde3ea")
    ax.spines["bottom"].set_color("#dde3ea")
    ax.tick_params(colors="#6b7585")
    ax.set_title(f"Scenariorankng – {building_label}", fontsize=10, fontweight="600", color="#2a3444", pad=12)

    fig.tight_layout()
    return fig


def make_breakdown_chart(result_df, weights):
    """Stacked bar showing weighted score contributions per indicator."""
    sorted_df = result_df.sort_values("Scenario").reset_index(drop=True)
    scenarios = sorted_df["Scenario"].tolist()

    ind_colors = {"energy": "#3b82f6", "gwp": "#10b981", "overheating": "#f59e0b", "circularity": "#8b5cf6"}
    keys = ["energy", "gwp", "overheating", "circularity"]
    score_cols = {"energy": "Energy score", "gwp": "GWP score", "overheating": "Overheating score", "circularity": "Circularity score"}

    fig, ax = plt.subplots(figsize=(6, 3.5))
    fig.patch.set_facecolor("#f7f9fb")
    ax.set_facecolor("#f7f9fb")

    bottom = np.zeros(len(scenarios))
    for key in keys:
        contributions = sorted_df[score_cols[key]].values * weights[key]
        ax.bar(
            scenarios, contributions, bottom=bottom,
            label=f"{INDICATOR_ICONS[key]} {INDICATOR_LABELS[key]}",
            color=ind_colors[key], width=0.5, edgecolor="white", linewidth=1, zorder=3
        )
        bottom += contributions

    ax.set_ylabel("Bidrag till totalpoäng", fontsize=9, color="#4a5568")
    ax.grid(axis="y", linestyle="--", linewidth=0.6, alpha=0.4, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#dde3ea")
    ax.spines["bottom"].set_color("#dde3ea")
    ax.tick_params(colors="#6b7585")
    ax.legend(fontsize=8, frameon=True, framealpha=0.9, edgecolor="#dde3ea", loc="upper left")
    ax.set_title("Indikatorernas bidrag per scenario", fontsize=10, fontweight="600", color="#2a3444", pad=12)
    fig.tight_layout()
    return fig


def sensitivity_analysis(raw_data, base_weights):
    """Quick sensitivity: which scenario wins when each weight is doubled."""
    results = {}
    for sweep_key in base_weights:
        sweep_weights = {k: v for k, v in base_weights.items()}
        sweep_weights[sweep_key] = min(1.0, sweep_weights[sweep_key] * 2)
        total = sum(sweep_weights.values())
        sweep_weights = {k: v / total for k, v in sweep_weights.items()}

        scores = {k: min_max_score(raw_data[k], DIRECTION[k]) for k in raw_data}
        total_scores = np.zeros(len(SCENARIOS))
        for k in scores:
            total_scores += sweep_weights[k] * scores[k]

        best_idx = np.argmax(total_scores)
        results[sweep_key] = SCENARIOS[best_idx]
    return results


# =========================================================
# SIDEBAR
# =========================================================
with st.sidebar:
    st.markdown("### 🏗️ Inställningar")

    building_label = st.selectbox(
        "Byggnadstyp",
        ["Flervåningshus (HRB)", "Låghus (LRB)"],
        help="Välj vilken byggnadstyp du vill analysera"
    )
    building_code = "HRB" if "HRB" in building_label else "LRB"

    st.markdown("---")
    st.markdown("### ⚖️ Viktningsfaktorer")
    st.caption("Justera vikterna för varje indikator (0–100). Normaliseras automatiskt.")

    w_energy = st.slider("⚡ Energianvändning", 0, 100, 30)
    w_gwp = st.slider("🌿 Klimatpåverkan (GWP)", 0, 100, 30)
    w_over = st.slider("🌡️ Överhettning", 0, 100, 20)
    w_circ = st.slider("♻️ Cirkularitet", 0, 100, 20)

    raw_weights = {
        "energy": float(w_energy),
        "gwp": float(w_gwp),
        "overheating": float(w_over),
        "circularity": float(w_circ),
    }
    weight_sum = sum(raw_weights.values())

    st.markdown("---")
    st.markdown("### 📐 Normaliserade vikter")
    if weight_sum > 0:
        weights = {k: v / weight_sum for k, v in raw_weights.items()}
        for k, label in INDICATOR_LABELS.items():
            pct = weights[k] * 100
            st.markdown(
                f'<div class="weight-pill">{INDICATOR_ICONS[k]} {label}: <strong>{pct:.1f}%</strong></div>',
                unsafe_allow_html=True
            )
    else:
        st.warning("Ange minst en viktnivå > 0")

    st.markdown("---")
    st.markdown("### ℹ️ Om verktyget")
    st.caption(
        "Verktyget använder min–max normalisering för att göra indikatorerna jämförbara, "
        "sedan väger det samman dem till en totalpoäng. "
        "Scenariot med högst totalpoäng rekommenderas."
    )

# =========================================================
# MAIN CONTENT
# =========================================================
if weight_sum == 0:
    st.error("Vänligen ange minst en viktnivå > 0 i sidopanelen.")
    st.stop()

# Load data
try:
    df = load_data(FILE_PATH, SHEET_NAME)
except Exception as e:
    st.error(f"Kunde inte läsa in Excel-filen: {e}")
    st.info("Se till att 'trade_off_summary.xlsx' finns i samma mapp som appen.")
    st.stop()

# Compute
try:
    raw_data, scores, baseline_data = get_raw_and_scores(df, building_code)
    result_df = compute_result(raw_data, scores, weights)
except Exception as e:
    st.error(f"Beräkningsfel: {e}")
    st.stop()

recommended = result_df.iloc[0]["Scenario"]
recommended_score = result_df.iloc[0]["Weighted total score"]

# ---- HEADER ----
st.markdown(f"""
<div class="main-header">
    <div class="header-tag">Beslutsverktyg</div>
    <h1>🏗️ Renoveringsscenario Rekommendatör</h1>
    <p>Viktad flerkriterie-analys för att jämföra renoveringsscenarier baserat på energi, klimat, överhettning och cirkularitet.</p>
</div>
""", unsafe_allow_html=True)

# ---- RECOMMENDATION ----
st.markdown('<div class="section-header">Rekommendation</div>', unsafe_allow_html=True)

col_rec, col_interp = st.columns([1.2, 1])

with col_rec:
    desc = SCENARIO_DESCRIPTIONS.get(recommended, "")
    color = SCENARIO_COLORS.get(recommended, "#2d6a4f")
    st.markdown(f"""
    <div class="rec-banner" style="background: linear-gradient(135deg, {color}cc 0%, {color} 100%);">
        <div class="rec-icon">🏆</div>
        <div>
            <div class="rec-title">Rekommenderat scenario</div>
            <div class="rec-scenario">{recommended} – {desc}</div>
            <div class="rec-description">Totalpoäng: <strong>{recommended_score:.3f}</strong> / 1.000</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Score bars for all scenarios
    st.markdown("**Scenarioranking**")
    for _, row in result_df.iterrows():
        s = row["Scenario"]
        score = row["Weighted total score"]
        bar_color = SCENARIO_COLORS.get(s, "#888")
        bar_pct = score * 100
        st.markdown(f"""
        <div class="score-row">
            <div class="score-label">{s}</div>
            <div class="score-bar-bg">
                <div class="score-bar-fill" style="width:{bar_pct:.1f}%;background:{bar_color};"></div>
            </div>
            <div class="score-val">{score:.3f}</div>
        </div>
        """, unsafe_allow_html=True)

with col_interp:
    st.markdown("**Vad betyder det här?**")
    st.info(
        f"**{recommended} ({desc})** är det bästa alternativet *givet dina valda vikter*. "
        "Ändrar du prioriteringar kan ett annat scenario bli optimalt. "
        "Resultaten baseras på min–max normalisering av råvärden."
    )

    # Show raw indicator values for recommended scenario
    st.markdown(f"**Nyckeltal för {recommended}**")
    rec_row = result_df[result_df["Scenario"] == recommended].iloc[0]

    cols4 = st.columns(2)
    items = [
        ("⚡", "Energi", rec_row["Energy use (kWh/m²)"], "kWh/m²"),
        ("🌿", "GWP", rec_row["Total GWP (kgCO₂e/m²)"], "kgCO₂e/m²"),
        ("🌡️", "Överhettning", rec_row["Overheating (%)"], "%"),
        ("♻️", "Cirkularitet", rec_row["Circularity (%)"], "%"),
    ]
    for i, (icon, label, val, unit) in enumerate(items):
        with cols4[i % 2]:
            if baseline_data and label.lower() in {"energi": "energy", "gwp": "gwp", "överhettning": "overheating", "cirkularitet": "circularity"}.values():
                pass
            st.metric(f"{icon} {label}", f"{val:.1f} {unit}")

# ---- CHARTS ----
st.markdown('<div class="section-header" style="margin-top:2rem;">Visualiseringar</div>', unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs(["📊 Totalpoäng", "🕸️ Radardiagram", "📦 Indikatorsbidrag"])

with tab1:
    fig_bar = make_bar_chart(result_df, building_label)
    st.pyplot(fig_bar, use_container_width=True)

with tab2:
    fig_radar = make_radar_chart(result_df, building_label)
    st.pyplot(fig_radar, use_container_width=True)
    st.caption("Radardiagrammet visar normaliserade poäng (0–1) per indikator. Större yta = bättre prestanda.")

with tab3:
    fig_stack = make_breakdown_chart(result_df, weights)
    st.pyplot(fig_stack, use_container_width=True)
    st.caption("Visar hur mycket varje indikator bidrar till den slutliga totalpoängen.")

# ---- DETAILED TABLE ----
st.markdown('<div class="section-header" style="margin-top:2rem;">Detaljerad resultatstabell</div>', unsafe_allow_html=True)

display_cols_raw = ["Scenario", "Energy use (kWh/m²)", "Total GWP (kgCO₂e/m²)", "Overheating (%)", "Circularity (%)"]
display_cols_scores = ["Scenario", "Energy score", "GWP score", "Overheating score", "Circularity score", "Weighted total score"]

tab_raw, tab_scores = st.tabs(["📋 Råvärden", "🔢 Normaliserade poäng"])

with tab_raw:
    styled_raw = (
        result_df[display_cols_raw]
        .sort_values("Scenario")
        .style
        .format({
            "Energy use (kWh/m²)": "{:.2f}",
            "Total GWP (kgCO₂e/m²)": "{:.2f}",
            "Overheating (%)": "{:.2f}",
            "Circularity (%)": "{:.1f}",
        })
        .set_properties(**{"font-family": "DM Mono, monospace", "font-size": "13px"})
        .highlight_max(subset=["Circularity (%)"], color="#e8f5e9")
        .highlight_min(subset=["Energy use (kWh/m²)", "Total GWP (kgCO₂e/m²)", "Overheating (%)"], color="#e8f5e9")
    )
    st.dataframe(styled_raw, use_container_width=True)

with tab_scores:
    styled_scores = (
        result_df[display_cols_scores]
        .style
        .format({c: "{:.3f}" for c in display_cols_scores[1:]})
        .background_gradient(subset=["Weighted total score"], cmap="Greens")
        .set_properties(**{"font-family": "DM Mono, monospace", "font-size": "13px"})
    )
    st.dataframe(styled_scores, use_container_width=True)

# ---- SENSITIVITY ANALYSIS ----
st.markdown('<div class="section-header" style="margin-top:2rem;">🔍 Känslighetsanalys</div>', unsafe_allow_html=True)

st.markdown("""
<div class="sensitivity-note">
    ⚠️ Visar vilket scenario som <em>vinner</em> om varje enskild viktningsfaktor fördubblas (övriga justeras proportionellt).
    Hjälper dig förstå hur robust rekommendationen är.
</div>
""", unsafe_allow_html=True)

sensitivity = sensitivity_analysis(raw_data, weights)

sens_cols = st.columns(4)
for i, (key, winning_scenario) in enumerate(sensitivity.items()):
    with sens_cols[i]:
        is_same = winning_scenario == recommended
        color = SCENARIO_COLORS.get(winning_scenario, "#888")
        badge = "✅ Stabilt" if is_same else "⚡ Ändras"
        badge_style = "color:#2e7d32;background:#e8f5e9;" if is_same else "color:#b45309;background:#fff8e1;"
        st.markdown(f"""
        <div class="metric-card">
            <div class="label">{INDICATOR_ICONS[key]} {INDICATOR_LABELS[key]} × 2</div>
            <div class="value" style="font-size:1.6rem;color:{color};">{winning_scenario}</div>
            <div class="sub">{SCENARIO_DESCRIPTIONS.get(winning_scenario,'')}</div>
            <div style="margin-top:0.5rem;font-size:0.75rem;font-weight:600;padding:3px 8px;border-radius:5px;display:inline-block;{badge_style}">{badge}</div>
        </div>
        """, unsafe_allow_html=True)

# ---- INDICATOR DETAILS ----
with st.expander("📌 Visa indikatordetaljer"):
    for key in INDICATOR_ALTERNATIVES:
        direction_label = "Lägre = bättre" if DIRECTION[key] == "lower_better" else "Högre = bättre"
        direction_class = "lower" if DIRECTION[key] == "lower_better" else "higher"

        row_vals = []
        for i, s in enumerate(SCENARIOS):
            row_vals.append({
                "Scenario": s,
                "Värde": raw_data[key][i],
                "Poäng": scores[key][i],
                "Färg": SCENARIO_COLORS.get(s, "#888"),
            })

        st.markdown(f"""
        <div class="ind-card">
            <div class="ind-header">
                <span class="ind-name">{INDICATOR_ICONS[key]} {INDICATOR_LABELS[key]}</span>
                <span class="ind-direction {direction_class}">{direction_label}</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

        micro_cols = st.columns(3)
        for j, rv in enumerate(row_vals):
            with micro_cols[j]:
                st.metric(
                    rv["Scenario"],
                    f"{rv['Värde']:.2f} {INDICATOR_UNITS[key]}",
                    f"Poäng: {rv['Poäng']:.3f}",
                )

# ---- FOOTER ----
st.markdown("""
<div class="footer">
    Renovation Scenario Recommender · Viktat beslutsverktyg baserat på min–max normalisering · 
    Indikatordata från <em>trade_off_summary.xlsx</em>
</div>
""", unsafe_allow_html=True)
