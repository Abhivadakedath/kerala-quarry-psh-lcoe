"""Interactive Pumped Storage Hydropower — Abandoned Quarry Screening & Levelized Cost Dashboard.

Powered 100% by the verified 261223 Excel Master Table equations (psh_engine) with:
  - Executive visual styling, Site Quality (Length-to-Head) badge, and Rank #1 Winner Spotlight
  - One-click Kerala scenario presets for instant expert & audience exploration
  - Interactive Sensitivity & ₹10/kWh Target Explorer (Charging Price & Pit Distance curves)
  - Live Vendor Cost Editor, Full 35-Row Audit Table, and Transparent Scope & Sources tab
"""

from __future__ import annotations

import math
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as st_components

from psh_engine import (
    DEFAULT_EXCEL_PATH,
    FilterConfig,
    PSHInputs,
    export_full_csv_bytes,
    export_results_excel_bytes,
    load_master_workbook,
    run_psh_analysis,
)
from psh_engine.exporter import prepare_full_export_df


st.set_page_config(
    page_title="Kerala Quarry PSH — LCOE Screening Tool",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Custom Clean Executive Styling ────────────────────────────────────────────
st.markdown(
    """
    <style>
    .block-container { padding-top: 1.4rem; padding-bottom: 2rem; }
    .hero-card {
        background: linear-gradient(135deg, #0F4C75 0%, #1B6B93 100%);
        color: #FFFFFF;
        padding: 1.25rem 1.5rem;
        border-radius: 12px;
        margin-bottom: 1rem;
        box-shadow: 0 4px 14px rgba(15, 76, 117, 0.14);
    }
    .hero-title {
        font-size: 1.55rem;
        font-weight: 700;
        margin: 0 0 0.25rem 0;
        letter-spacing: -0.01em;
    }
    .hero-sub {
        font-size: 0.94rem;
        opacity: 0.92;
        margin: 0;
    }
    .badge-row {
        margin-top: 0.7rem;
        display: flex;
        flex-wrap: wrap;
        gap: 0.5rem;
    }
    .pill {
        display: inline-block;
        padding: 0.22rem 0.7rem;
        border-radius: 999px;
        font-size: 0.80rem;
        font-weight: 600;
        background: rgba(255, 255, 255, 0.18);
        color: #FFFFFF;
        border: 1px solid rgba(255, 255, 255, 0.28);
    }
    .spotlight-card {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #0F4C75;
        border-radius: 10px;
        padding: 1rem 1.25rem;
        margin: 0.6rem 0 1rem 0;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
    }
    .spotlight-title {
        font-size: 0.82rem;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #0F4C75;
        font-weight: 700;
        margin-bottom: 0.2rem;
    }
    .spotlight-main {
        font-size: 1.15rem;
        font-weight: 700;
        color: #0F172A;
        margin-bottom: 0.45rem;
    }
    .spotlight-grid {
        display: flex;
        flex-wrap: wrap;
        gap: 1.2rem;
        font-size: 0.88rem;
        color: #334155;
    }
    .kpi-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
        gap: 0.75rem;
        margin: 0.5rem 0 0.9rem 0;
    }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        padding: 0.85rem 1rem;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }
    .kpi-label {
        font-size: 0.78rem;
        font-weight: 600;
        color: #475569;
        margin-bottom: 0.3rem;
        line-height: 1.25;
    }
    .kpi-value {
        font-size: 1.32rem;
        font-weight: 700;
        color: #0F172A;
        line-height: 1.25;
        white-space: normal;
        overflow: visible;
        text-overflow: clip;
        word-break: keep-all;
    }
    .insight-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
        gap: 0.8rem;
        margin: 0.3rem 0 0.2rem 0;
    }
    .insight-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 3px solid #1B6CA8;
        border-radius: 9px;
        padding: 0.85rem 0.95rem;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }
    .insight-head {
        font-size: 0.88rem;
        font-weight: 700;
        color: #0F4C75;
        margin-bottom: 0.3rem;
    }
    .insight-body {
        font-size: 0.82rem;
        line-height: 1.42;
        color: #334155;
        margin: 0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(show_spinner=False)
def _load_bundled_workbook():
    return load_master_workbook(DEFAULT_EXCEL_PATH)


@st.cache_data(show_spinner=False)
def _load_uploaded_workbook(file_bytes: bytes):
    return load_master_workbook(file_bytes)


def _apply_scenario(
    defaults: PSHInputs,
    *,
    mode: str = "volume",
    head_m: float | None = None,
    volume_m3: float | None = None,
    distance_m: float | None = None,
    discharge_h: float | None = None,
    charge_h: float | None = None,
    charging_price: float | None = None,
    cycles: float | None = None,
    fixed_om: float | None = None,
    include_rep: bool | None = None,
) -> None:
    st.session_state.sizing_mode_label = (
        "Quarry Volume (cubic metres)" if mode == "volume" else "Target Power (kilowatt)"
    )
    st.session_state.gross_head_m = float(defaults.head_min_m if head_m is None else head_m)
    st.session_state.quarry_volume_m3 = float(defaults.quarry_volume_m3 if volume_m3 is None else volume_m3)
    st.session_state.pit_distance_m = float(defaults.pit_distance_m if distance_m is None else distance_m)
    st.session_state.usable_vol_pct = int(round(defaults.usable_volume_fraction * 100))
    st.session_state.rated_power_kw = float(defaults.rated_power_kw)
    st.session_state.discharge_hours = float(defaults.discharge_hours if discharge_h is None else discharge_h)
    st.session_state.charge_hours = float(defaults.charge_hours if charge_h is None else charge_h)
    st.session_state.charging_price = float(
        defaults.charging_price_inr_per_kwh if charging_price is None else charging_price
    )
    st.session_state.cycles_per_year = float(defaults.cycles_per_year if cycles is None else cycles)
    st.session_state.fixed_om_fraction = float(defaults.fixed_om_fraction if fixed_om is None else fixed_om)
    st.session_state.include_replacement = bool(defaults.include_replacement if include_rep is None else include_rep)
    st.session_state.include_reservoir_cost = defaults.reservoir_cost_inr_per_m3 > 0
    st.session_state.reservoir_cost = (
        float(defaults.reservoir_cost_inr_per_m3)
        if defaults.reservoir_cost_inr_per_m3 > 0
        else 1500.0
    )


def _init_session_defaults(defaults: PSHInputs) -> None:
    if "initialized" not in st.session_state:
        st.session_state.initialized = True
        _apply_scenario(defaults, mode=defaults.sizing_mode)


def _site_quality_badge(lh_ratio: float) -> tuple[str, str]:
    if lh_ratio <= 5.0:
        return "Favorable Topography", f"Distance-to-Head (D/H) = {lh_ratio:.2f}"
    if lh_ratio <= 10.0:
        return "Acceptable Topography", f"Distance-to-Head (D/H) = {lh_ratio:.2f}"
    return "High Penstock Ratio", f"Distance-to-Head (D/H) = {lh_ratio:.2f}"


def _format_inr_crore_or_lakh(amount_inr: float) -> str:
    if amount_inr >= 1e7:
        return f"₹{amount_inr / 1e7:.2f} Crore"
    return f"₹{amount_inr / 1e5:.2f} Lakh"


def _format_inr_int(amount_inr: float) -> str:
    n = int(round(amount_inr))
    s = str(abs(n))
    if len(s) > 3:
        last3 = s[-3:]
        rest = s[:-3]
        parts = []
        while len(rest) > 2:
            parts.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            parts.append(rest)
        s = ",".join(reversed(parts)) + "," + last3
    return f"-₹{s}" if n < 0 else f"₹{s}"


def _build_executive_table(matched: pd.DataFrame) -> pd.DataFrame:
    ordered = matched.sort_values(by=["rank", "combination_number"]).reset_index(drop=True)
    return pd.DataFrame(
        {
            "Rank": ordered["rank"].astype(int),
            "Configuration": ordered["configuration"],
            "Pump": ordered["pump_type"],
            "Turbine": ordered["turbine_type"],
            "Calculated Generating Power (kW)": ordered["effective_power_kw"].round(1),
            "Pump Motor Power Needed (kW)": ordered["pump_motor_power_kw"].round(1),
            "Round-Trip Efficiency (%)": (ordered["round_trip_efficiency"] * 100.0).round(1),
            "Electricity Delivered per Year (kWh/yr)": ordered["annual_electricity_delivered_kwh"].round(0),
            "Penstock Installed Cost (₹ Lakh)": (ordered["penstock_cost_inr"] / 1e5).round(2),
            "Total Capital Expenditure (₹ Lakh)": (ordered["total_capital_cost_inr"] / 1e5).round(2),
            "LCOE (₹/kWh)": ordered["lcoe_total_inr_per_kwh"].round(2),
        }
    )



LCOE_TREE_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<style>
  * { box-sizing: border-box; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }
  body { margin: 0; padding: 0; background: transparent; color: #1E293B; }
  .wrap { background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 10px; padding: 14px 16px; }
  svg { width: 100%; height: auto; display: block; max-width: 780px; margin: 0 auto; }
  .node { cursor: pointer; }
  .node rect { fill: #F1F5F9; stroke: #64748B; stroke-width: 1.1; transition: all 0.15s ease; }
  .node.focal rect { fill: #E0F2FE; stroke: #0F4C75; stroke-width: 1.6; }
  .node.active rect { fill: #DBEAFE; stroke: #0F4C75; stroke-width: 2.2; }
  .edge { fill: none; stroke: #334155; stroke-width: 1.3; stroke-dasharray: 2 3; marker-end: url(#arrow); }
  .detail {
    margin-top: 12px; background: #F8FAFC; border: 1px solid #E2E8F0;
    border-left: 4px solid #0F4C75; border-radius: 8px; padding: 10px 14px;
  }
  .d-head { display: flex; justify-content: space-between; align-items: baseline; flex-wrap: wrap; gap: 6px; margin-bottom: 4px; }
  .d-title { font-size: 14px; font-weight: 700; color: #0F4C75; }
  .d-stage { font-size: 12px; color: #64748B; font-weight: 600; }
  .d-text { font-size: 13px; line-height: 1.45; color: #334155; margin: 0; }
  .hint { font-size: 11.5px; color: #64748B; text-align: center; margin: 4px 0 0 0; }
</style>
</head>
<body>
<div class="wrap">
  <svg viewBox="0 0 700 310" role="img" aria-label="LCOE Calculation Flow">
    <defs>
      <marker id="arrow" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="7" markerHeight="7" orient="auto">
        <path d="M 1 1 L 8 5 L 1 9" fill="none" stroke="#334155" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
      </marker>
    </defs>
    <text x="86" y="18" text-anchor="middle" font-size="11.5" font-weight="600" fill="#475569">1. INPUTS</text>
    <text x="262" y="18" text-anchor="middle" font-size="11.5" font-weight="600" fill="#475569">2. SIZING &amp; CAPEX</text>
    <text x="444" y="18" text-anchor="middle" font-size="11.5" font-weight="600" fill="#475569">3. COST PER kWh</text>
    <text x="620" y="18" text-anchor="middle" font-size="11.5" font-weight="600" fill="#475569">4. OUTPUT</text>

    <path class="edge" d="M 160 72 L 186 72"/>
    <path class="edge" d="M 160 164 L 186 164"/>
    <path class="edge" d="M 160 256 L 186 256"/>
    <path class="edge" d="M 160 86 L 172 86 L 172 150 L 186 150"/>
    <path class="edge" d="M 160 178 L 172 178 L 172 242 L 186 242"/>

    <path class="edge" d="M 338 72 L 366 72"/>
    <path class="edge" d="M 338 164 L 366 164"/>
    <path class="edge" d="M 338 256 L 366 256"/>
    <path class="edge" d="M 338 86 L 352 86 L 352 242 L 366 242"/>
    <path class="edge" d="M 338 150 L 352 150 L 352 86 L 366 86"/>

    <path class="edge" d="M 522 72 L 538 72 L 538 140 L 552 140"/>
    <path class="edge" d="M 522 164 L 552 164"/>
    <path class="edge" d="M 522 256 L 538 256 L 538 188 L 552 188"/>

    <g class="node" data-id="site">
      <rect x="12" y="38" width="148" height="68" rx="18"/>
      <text x="86" y="64" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Site &amp; Cycle</text>
      <text x="86" y="84" text-anchor="middle" font-size="11.5" fill="#475569">Head, volume, distance</text>
    </g>
    <g class="node" data-id="catalog">
      <rect x="12" y="130" width="148" height="68" rx="18"/>
      <text x="86" y="156" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Machine Catalog</text>
      <text x="86" y="176" text-anchor="middle" font-size="11.5" fill="#475569">35 pump–turbine pairs</text>
    </g>
    <g class="node" data-id="finance">
      <rect x="12" y="222" width="148" height="68" rx="18"/>
      <text x="86" y="248" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Cost &amp; Finance</text>
      <text x="86" y="268" text-anchor="middle" font-size="11.5" fill="#475569">Tariff, rates, life</text>
    </g>

    <g class="node" data-id="hydraulics">
      <rect x="188" y="38" width="150" height="68" rx="18"/>
      <text x="263" y="64" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Hydraulics &amp; Power</text>
      <text x="263" y="84" text-anchor="middle" font-size="11.5" fill="#475569">Flow, kW, kWh/yr</text>
    </g>
    <g class="node" data-id="penstock">
      <rect x="188" y="130" width="150" height="68" rx="18"/>
      <text x="263" y="156" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Penstock &amp; CapEx</text>
      <text x="263" y="176" text-anchor="middle" font-size="11.5" fill="#475569">Pipe, machines, BoP</text>
    </g>
    <g class="node" data-id="gate">
      <rect x="188" y="222" width="150" height="68" rx="18"/>
      <text x="263" y="248" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Selection Gate</text>
      <text x="263" y="268" text-anchor="middle" font-size="11.5" fill="#475569">Head &amp; power limits</text>
    </g>

    <g class="node" data-id="cap_om">
      <rect x="368" y="38" width="154" height="68" rx="18"/>
      <text x="445" y="64" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Capital &amp; Fixed O&amp;M</text>
      <text x="445" y="84" text-anchor="middle" font-size="11.5" fill="#475569">CapEx-driven ₹/kWh</text>
    </g>
    <g class="node" data-id="rep_vom">
      <rect x="368" y="130" width="154" height="68" rx="18"/>
      <text x="445" y="156" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Replacement &amp; Var.</text>
      <text x="445" y="176" text-anchor="middle" font-size="11.5" fill="#475569">Lifecycle O&amp;M ₹/kWh</text>
    </g>
    <g class="node" data-id="charging">
      <rect x="368" y="222" width="154" height="68" rx="18"/>
      <text x="445" y="248" text-anchor="middle" font-size="13" font-weight="600" fill="#0F172A">Charging Power</text>
      <text x="445" y="268" text-anchor="middle" font-size="11.5" fill="#475569">Tariff / efficiency</text>
    </g>

    <g class="node focal active" data-id="lcoe">
      <rect x="554" y="120" width="134" height="88" rx="22"/>
      <text x="621" y="156" text-anchor="middle" font-size="14.5" font-weight="700" fill="#0F4C75">LCOE &amp; Rank</text>
      <text x="621" y="178" text-anchor="middle" font-size="12" fill="#334155">₹/kWh delivered</text>
    </g>
  </svg>
  <p class="hint">Click any stage above to inspect its parameters (exact mathematical equations are shown below).</p>
  <div class="detail">
    <div class="d-head">
      <div class="d-title" id="dt">Levelized Cost of Energy (LCOE) &amp; Rank</div>
      <div class="d-stage" id="ds">Stage 4 — Final Output</div>
    </div>
    <p class="d-text" id="dd">Sums all 5 unit cost components (Capital Recovery, Fixed O&amp;M, Machine Replacement, Variable O&amp;M, and Charging Electricity) in ₹/kWh delivered, then ranks all technically matching combinations lowest-to-highest.</p>
  </div>
</div>
<script>
const INFO = {
  lcoe: ["Levelized Cost of Energy (LCOE) & Rank", "Stage 4 — Final Output", "Sums all 5 unit cost components (Capital Recovery, Fixed O&M, Machine Replacement, Variable O&M, and Charging Electricity) in ₹/kWh delivered, then ranks all technically matching combinations lowest-to-highest."],
  site: ["Site Geometry & Operating Cycle Inputs", "Stage 1 — Inputs", "Gross head (m), Usable quarry pair volume (m³), Horizontal distance between quarry pits (m), Discharge duration (h), Charge duration (h), Annual full cycles, Plant availability factor, and Gravitational acceleration (9.81 m/s²)."],
  catalog: ["Machine Catalog (35 Pump–Turbine Combinations)", "Stage 1 — Inputs", "Number of machines (1 reversible/PAT or 2 separate), Pump & turbine head ranges (m), Turbine & pump power ranges (kW), Hydraulic efficiencies, Unit equipment costs (₹/kW), and Machine design life (yr)."],
  finance: ["Cost, Efficiency & Financial Assumptions", "Stage 1 — Inputs", "Charging electricity price (₹/kWh), Discount rate, Project analysis life (yr), Number of new reservoirs, Motor/generator/electrical efficiencies, Hydraulic head loss, Non-penstock Balance of Plant factor, Mild Steel penstock rate (₹/kg), Reservoir rate (₹/m³), Indirect costs, Contingency, Fixed & variable O&M, and Replacement toggle."],
  hydraulics: ["Hydraulics, Power & Annual Electricity Delivered", "Stage 2 — Sizing & CapEx", "Generating net head (m), Pumping total head (m), Water flow while generating (m³/s), Round-trip efficiency (RTE), Calculated generating power (kW), Pump motor power needed (kW), and Electricity delivered per year (kWh/yr)."],
  penstock: ["Mild Steel Penstock Sizing & Total Capital Expenditure", "Stage 2 — Sizing & CapEx", "Penstock slope length (m), Distance-to-Head (D/H) ratio, Internal diameter at 3.0 m/s flow velocity (m), Barlow wall thickness with 2 mm corrosion allowance, Penstock installed cost (₹), Machine equipment cost (₹), Reservoir construction cost (₹), and Total capital expenditure (₹)."],
  gate: ["Technical Selection Gate", "Stage 2 — Sizing & CapEx", "Checks head overlap, turbine generating power range, and pump motor power range. Only combinations passing all three checks receive a Rank."],
  cap_om: ["Capital Recovery & Fixed O&M Components", "Stage 3 — Cost per kWh", "Annualized capital charge (CapEx × CRF) and annual fixed operation & maintenance (CapEx × Fixed O&M rate), each divided by annual electricity delivered (kWh/yr)."],
  rep_vom: ["Machine Replacement & Variable O&M Components", "Stage 3 — Cost per kWh", "Present value of periodic machine replacements whenever machine life is shorter than project life (up to 3 cycles, if enabled), plus direct Variable O&M (₹/kWh)."],
  charging: ["Charging Electricity Cost Component", "Stage 3 — Cost per kWh", "Annual charging electricity cost divided by annual electricity delivered, which simplifies directly to Charging Electricity Price ÷ Round-Trip Efficiency."]
};
document.querySelectorAll('.node').forEach(n => {
  n.addEventListener('click', () => {
    document.querySelectorAll('.node').forEach(x => x.classList.remove('active'));
    n.classList.add('active');
    const [t, s, d] = INFO[n.dataset.id];
    document.getElementById('dt').textContent = t;
    document.getElementById('ds').textContent = s;
    document.getElementById('dd').textContent = d;
  });
});
</script>
</body>
</html>"""


def main() -> None:
    # ── Sidebar: Quick Scenarios & Core Site Inputs First ─────────────────────
    # Load default or uploaded workbook (uploader placed neatly at bottom of sidebar)
    if "uploaded_xlsx_bytes" in st.session_state and st.session_state.uploaded_xlsx_bytes is not None:
        defaults, base_catalog_df, sources_df = _load_uploaded_workbook(
            st.session_state.uploaded_xlsx_bytes
        )
        source_label = st.session_state.uploaded_xlsx_name
    else:
        defaults, base_catalog_df, sources_df = _load_bundled_workbook()
        source_label = DEFAULT_EXCEL_PATH.name

    _init_session_defaults(defaults)

    catalog_key = f"editable_catalog::{source_label}"
    if catalog_key not in st.session_state:
        st.session_state[catalog_key] = base_catalog_df.copy()
    active_catalog_df = st.session_state[catalog_key]

    valid_usable = active_catalog_df[
        active_catalog_df["pump_head_min_m"].combine(active_catalog_df["turbine_head_min_m"], max)
        <= active_catalog_df["pump_head_max_m"].combine(active_catalog_df["turbine_head_max_m"], min)
    ]
    slider_min = float(valid_usable[["pump_head_min_m", "turbine_head_min_m"]].max(axis=1).min())
    slider_max = float(valid_usable[["pump_head_max_m", "turbine_head_max_m"]].min(axis=1).max())

    with st.sidebar:
        st.markdown("### 1. Site & Operating Inputs")
        if st.button("↺ Reset to Baseline Inputs", use_container_width=True, help="Restore default 261223 Master Table inputs (25 m head, 17,810 m³, 250 m distance)"):
            _apply_scenario(defaults, mode="volume")
            st.rerun()

        sizing_mode_label = st.radio(
            "Sizing Method",
            options=["Quarry Volume (cubic metres)", "Target Power (kilowatt)"],
            horizontal=False,
            key="sizing_mode_label",
            help="Quarry Volume uses your GIS pit water volume to calculate each machine's real power and energy. Target Power sizes the reservoir for a fixed kilowatt output.",
        )
        sizing_mode = "volume" if sizing_mode_label.startswith("Quarry") else "power"

        gross_head_m = st.slider(
            "Gross Head (m)",
            min_value=slider_min,
            max_value=slider_max,
            step=1.0,
            key="gross_head_m",
            help="Vertical elevation drop between upper and lower quarry water levels.",
        )

        pit_distance_m = st.number_input(
            "Horizontal Distance Between Quarry Pits (m)",
            min_value=0.0,
            max_value=20000.0,
            step=25.0,
            key="pit_distance_m",
            help="Horizontal GIS distance between upper and lower quarries. Drives penstock slope length and Mild Steel pipe cost.",
        )
        slope_len_m = math.sqrt(pit_distance_m ** 2 + gross_head_m ** 2)
        lh_ratio = slope_len_m / gross_head_m
        st.caption(f"Penstock slope length: **{slope_len_m:,.1f} m**  |  Distance-to-Head (D/H): **{lh_ratio:.2f}**")

        if sizing_mode == "volume":
            quarry_volume_m3 = st.number_input(
                "Usable Quarry Pair Volume (m³)",
                min_value=10.0,
                max_value=10_000_000.0,
                step=500.0,
                key="quarry_volume_m3",
                help="Paired pit water storage volume from GIS.",
            )
            usable_vol_pct = st.slider(
                "Usable Volume Share (%)",
                min_value=50,
                max_value=100,
                step=5,
                key="usable_vol_pct",
                help="Keep at 100% if your GIS volume already applies the 80% usable rule; set to 80% for raw pit volume.",
            )
            usable_volume_fraction = usable_vol_pct / 100.0
            rated_power_kw = float(st.session_state.rated_power_kw)
            st.caption(f"Working water volume: **{quarry_volume_m3 * usable_volume_fraction:,.0f} m³**")
        else:
            rated_power_kw = st.number_input(
                "Target Generating Power (kilowatt)",
                min_value=0.1,
                max_value=100000.0,
                step=5.0,
                key="rated_power_kw",
            )
            quarry_volume_m3 = float(st.session_state.quarry_volume_m3)
            usable_volume_fraction = float(st.session_state.usable_vol_pct) / 100.0

        c_dur1, c_dur2 = st.columns(2)
        with c_dur1:
            discharge_hours = st.number_input(
                "Discharge (hrs/cycle)",
                min_value=0.25,
                max_value=24.0,
                step=0.5,
                key="discharge_hours",
                help="Hours spent generating electricity per cycle.",
            )
        with c_dur2:
            charge_hours = st.number_input(
                "Charge (hrs/cycle)",
                min_value=0.25,
                max_value=24.0,
                step=0.5,
                key="charge_hours",
                help="Hours spent pumping water back up. Longer charging shrinks pump motor size.",
            )

        charging_price = st.number_input(
            "Charging Electricity Price (₹/kWh)",
            min_value=0.0,
            max_value=50.0,
            step=0.25,
            key="charging_price",
            help="Midday solar PPA / Indian Energy Exchange price paid to pump water up.",
        )

        include_res = st.checkbox(
            "Include New Reservoir Excavation Cost",
            key="include_reservoir_cost",
            help="Leave unchecked (₹0/m³) when reusing existing abandoned granite quarries.",
        )
        if include_res:
            reservoir_cost = st.number_input(
                "Reservoir Cost (₹ per cubic metre)",
                min_value=0.0,
                max_value=50000.0,
                step=100.0,
                key="reservoir_cost",
            )
        else:
            reservoir_cost = 0.0

        # ── Sidebar: Advanced Filters ─────────────────────────────────────────
        st.divider()
        with st.expander("2. Machine Screening Filters", expanded=False):
            match_mode = st.radio(
                "Feasibility Rule",
                options=[
                    "Strict: Head + Turbine + Pump power limits",
                    "Exploratory: Head range only",
                ],
                index=0,
            )
            require_power_match = match_mode.startswith("Strict")

            all_configs = sorted(active_catalog_df["configuration"].unique().tolist())
            sel_configs = st.multiselect(
                "Machine Configuration",
                options=all_configs,
                default=all_configs,
            )
            sel_pumps = st.multiselect(
                "Filter by Pump Type (blank = all)",
                options=sorted(active_catalog_df["pump_type"].unique().tolist()),
                default=[],
            )
            sel_turbines = st.multiselect(
                "Filter by Turbine Type (blank = all)",
                options=sorted(active_catalog_df["turbine_type"].unique().tolist()),
                default=[],
            )
            max_lcoe_cap = st.number_input(
                "Maximum Levelized Cost Filter (₹/kWh, 0 = off)",
                min_value=0.0,
                max_value=500.0,
                value=0.0,
                step=1.0,
            )
            max_lcoe = None if max_lcoe_cap <= 0 else float(max_lcoe_cap)
            min_rte_pct = st.slider(
                "Minimum Round-Trip Efficiency (%)",
                min_value=0,
                max_value=80,
                value=0,
                step=2,
            )
            min_rte = None if min_rte_pct <= 0 else min_rte_pct / 100.0

        # ── Sidebar: Advanced Economic & Technical Assumptions ────────────────
        with st.expander("3. Economic & Technical Assumptions", expanded=False):
            cycles_per_year = st.number_input(
                "Cycles per year (Cell D10)",
                min_value=1.0,
                max_value=730.0,
                step=10.0,
                key="cycles_per_year",
            )
            availability = st.number_input(
                "Plant availability fraction (Cell D11)",
                min_value=0.05,
                max_value=1.0,
                value=float(defaults.availability),
                step=0.01,
                format="%.2f",
            )
            discount_rate = st.number_input(
                "Discount rate / Cost of Capital (Cell D13)",
                min_value=0.0,
                max_value=0.50,
                value=float(defaults.discount_rate),
                step=0.005,
                format="%.4f",
            )
            project_life = st.number_input(
                "Project analysis life, years (Cell D14)",
                min_value=1.0,
                max_value=100.0,
                value=float(defaults.project_life_years),
                step=1.0,
            )
            num_reservoirs = st.selectbox(
                "New reservoirs to construct (Cell D15)",
                options=[0, 1, 2],
                index=[0, 1, 2].index(int(defaults.num_reservoirs)),
            )
            motor_eff = st.number_input(
                "Pump motor efficiency (Cell D16)",
                min_value=0.10,
                max_value=1.0,
                value=float(defaults.motor_efficiency),
                step=0.01,
                format="%.2f",
            )
            gen_eff = st.number_input(
                "Generator efficiency (Cell D17)",
                min_value=0.10,
                max_value=1.0,
                value=float(defaults.generator_efficiency),
                step=0.01,
                format="%.2f",
            )
            elec_eff = st.number_input(
                "Electrical efficiency, each way (Cell D18)",
                min_value=0.10,
                max_value=1.0,
                value=float(defaults.electrical_efficiency),
                step=0.01,
                format="%.2f",
            )
            head_loss = st.number_input(
                "Hydraulic head loss, each way (Cell D19)",
                min_value=0.0,
                max_value=0.50,
                value=float(defaults.hydraulic_head_loss),
                step=0.01,
                format="%.2f",
            )
            bop_factor = st.number_input(
                "Balance of Plant factor excluding penstock (Cell D20)",
                min_value=0.0,
                max_value=5.0,
                value=float(defaults.bop_factor),
                step=0.05,
                format="%.2f",
                help="0.45x covers intake, valves, powerhouse, transformer, and access without double-counting the penstock.",
            )
            penstock_steel_rate = st.number_input(
                "Installed Mild Steel penstock rate, ₹/kg (Cell D21)",
                min_value=0.0,
                max_value=2000.0,
                value=float(defaults.penstock_steel_rate_inr_per_kg),
                step=10.0,
                format="%.0f",
                help="Pipe material + welding, epoxy coating, anchor blocks, and installation (₹180/kg Indian benchmark). Set 0 to exclude.",
            )
            indirect_frac = st.number_input(
                "Indirect costs fraction (Cell D23)",
                min_value=0.0,
                max_value=1.0,
                value=float(defaults.indirect_cost_fraction),
                step=0.01,
                format="%.2f",
            )
            contingency_frac = st.number_input(
                "Contingency allowance fraction (Cell D24)",
                min_value=0.0,
                max_value=1.0,
                value=float(defaults.contingency_fraction),
                step=0.01,
                format="%.2f",
            )
            fixed_om_frac = st.number_input(
                "Annual fixed operation & maintenance (Cell D25)",
                min_value=0.0,
                max_value=0.50,
                step=0.005,
                format="%.3f",
                key="fixed_om_fraction",
            )
            var_om = st.number_input(
                "Variable operation & maintenance, ₹/kWh (Cell D26)",
                min_value=0.0,
                max_value=10.0,
                value=float(defaults.variable_om_inr_per_kwh),
                step=0.01,
                format="%.3f",
            )
            include_replacement = st.checkbox(
                "Include machine replacement cost (Cell D27)",
                key="include_replacement",
            )
            gravity = st.number_input(
                "Gravitational acceleration, m/s² (Cell D28)",
                min_value=9.0,
                max_value=10.5,
                value=float(defaults.gravity),
                step=0.01,
                format="%.2f",
            )

        with st.expander("4. Custom Excel Upload (Optional)", expanded=False):
            uploaded_file = st.file_uploader(
                "Upload custom Master Table (.xlsx)",
                type=["xlsx"],
                help="Defaults to the bundled 261223 Expert Review Master Table.",
            )
            if uploaded_file is not None:
                st.session_state.uploaded_xlsx_bytes = uploaded_file.getvalue()
                st.session_state.uploaded_xlsx_name = uploaded_file.name
                st.rerun()

    # ── Execute Unified Pipeline ──────────────────────────────────────────────
    inputs = PSHInputs(
        sizing_mode=sizing_mode,
        quarry_volume_m3=float(quarry_volume_m3),
        usable_volume_fraction=float(usable_volume_fraction),
        pit_distance_m=float(pit_distance_m),
        head_min_m=float(gross_head_m),
        head_max_m=float(gross_head_m),
        rated_power_kw=float(rated_power_kw),
        discharge_hours=float(discharge_hours),
        charge_hours=float(charge_hours),
        cycles_per_year=float(cycles_per_year),
        availability=float(availability),
        charging_price_inr_per_kwh=float(charging_price),
        discount_rate=float(discount_rate),
        project_life_years=float(project_life),
        num_reservoirs=int(num_reservoirs),
        motor_efficiency=float(motor_eff),
        generator_efficiency=float(gen_eff),
        electrical_efficiency=float(elec_eff),
        hydraulic_head_loss=float(head_loss),
        bop_factor=float(bop_factor),
        penstock_steel_rate_inr_per_kg=float(penstock_steel_rate),
        reservoir_cost_inr_per_m3=float(reservoir_cost),
        indirect_cost_fraction=float(indirect_frac),
        contingency_fraction=float(contingency_frac),
        fixed_om_fraction=float(fixed_om_frac),
        variable_om_inr_per_kwh=float(var_om),
        include_replacement=bool(include_replacement),
        gravity=float(gravity),
    )

    filters = FilterConfig(
        require_power_match=require_power_match,
        configurations=sel_configs if sel_configs else None,
        pump_types=sel_pumps if sel_pumps else None,
        turbine_types=sel_turbines if sel_turbines else None,
        max_lcoe_inr_per_kwh=max_lcoe,
        min_round_trip_efficiency=min_rte,
        rank_by="lcoe_min",
    )

    results = run_psh_analysis(
        catalog_df=active_catalog_df,
        inputs=inputs,
        filters=filters,
        sources_df=sources_df,
    )
    matched = results.matched_table
    badge_title, badge_detail = _site_quality_badge(lh_ratio)

    # ── Executive Hero Header ─────────────────────────────────────────────────
    mode_pill = (
        f"Usable Quarry Volume: {inputs.usable_quarry_volume_m3:,.0f} m³"
        if sizing_mode == "volume"
        else f"Target Generating Power: {rated_power_kw:,.1f} kW"
    )
    st.markdown(
        f"""
        <div class="hero-card">
            <div class="hero-title">Pumped Storage Hydropower (PSH) — Levelized Cost of Energy (LCOE) Screening Tool</div>
            <p class="hero-sub">
                Stage-1 techno-economic screening of paired abandoned granite quarries in Kerala (35 pump–turbine combinations, Indian market benchmarks).
            </p>
            <div class="badge-row">
                <span class="pill">{badge_title} · {badge_detail}</span>
                <span class="pill">Gross Head: {gross_head_m:.0f} m</span>
                <span class="pill">{mode_pill}</span>
                <span class="pill">Charging Electricity Price: ₹{charging_price:.2f}/kWh</span>
                <span class="pill">Capital Recovery Factor: {results.crf:.4f}</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # ── Key Insights: How to Control LCOE ─────────────────────────────────────
    with st.expander("Key Engineering Levers for Lower LCOE", expanded=True):
        st.markdown(
            """
            <div class="insight-grid">
                <div class="insight-card">
                    <div class="insight-head">1. Higher Gross Head &amp; Usable Volume</div>
                    <p class="insight-body">
                        Higher head and working volume raise generating power (kW) and annual electricity (kWh/yr), lowering unit capital cost — within each machine's rated head and power envelope.
                    </p>
                </div>
                <div class="insight-card">
                    <div class="insight-head">2. Lower Distance-to-Head (D/H) Ratio</div>
                    <p class="insight-body">
                        Shorter horizontal pit separation relative to gross head (<b>D/H ≤ 10</b>) cuts Mild Steel penstock weight and installed cost with zero energy loss.
                    </p>
                </div>
                <div class="insight-card">
                    <div class="insight-head">3. Lower Charging Electricity Price</div>
                    <p class="insight-body">
                        At 35–44% round-trip efficiency, every <b>₹1/kWh</b> drop in charging tariff reduces LCOE by <b>₹2.3–₹2.9/kWh</b>; surplus solar or off-peak power is the primary operational lever.
                    </p>
                </div>
                <div class="insight-card">
                    <div class="insight-head">4. Longer Charge Duration &amp; Higher Cycling</div>
                    <p class="insight-body">
                        Charging over <b>8–9 hr</b> lowers pump motor power so single-unit Pump As Turbine (PAT) options qualify; higher annual cycles spread capital recovery across more kWh.
                    </p>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # ── Top 5 KPI Cards (Full Values & Units — Zero Truncation) ───────────────
    if not matched.empty:
        best = matched.iloc[0]
        best_name = (
            best["pump_type"]
            if best["pump_type"] == best["turbine_type"]
            else f"{best['pump_type']} + {best['turbine_type']}"
        )
        kpi_lcoe = f"₹{best['lcoe_total_inr_per_kwh']:.2f} / kWh"
        kpi_power = f"{best['effective_power_kw']:.1f} kW"
        kpi_energy = f"{best['annual_electricity_delivered_kwh']:,.0f} kWh/yr"
        capex_per_kw = float(best["total_capital_cost_inr"]) / max(float(best["effective_power_kw"]), 1e-9)
        kpi_capex_kw = f"{_format_inr_int(capex_per_kw)} / kW"
    else:
        best = None
        best_name = ""
        kpi_lcoe = "No match"
        kpi_power = "—"
        kpi_energy = "—"
        kpi_capex_kw = "—"

    st.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-card">
                <div class="kpi-label">All Selection Criteria Match</div>
                <div class="kpi-value">{len(matched)} / {len(results.full_table)}</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Lowest LCOE</div>
                <div class="kpi-value">{kpi_lcoe}</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Calculated Generating Power</div>
                <div class="kpi-value">{kpi_power}</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Electricity Delivered per Year</div>
                <div class="kpi-value">{kpi_energy}</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Capital Cost per kW</div>
                <div class="kpi-value">{kpi_capex_kw}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if best is not None:
        chg_share_pct = (
            float(best["lcoe_charging_inr_per_kwh"]) / float(best["lcoe_total_inr_per_kwh"]) * 100.0
        )
        st.markdown(
            f"""
            <div class="spotlight-card">
                <div class="spotlight-title">Rank #1 Matching Combination</div>
                <div class="spotlight-main">{best_name} ({best['configuration']})</div>
                <div class="spotlight-grid">
                    <span><b>Pump Motor Power Needed:</b> {best['pump_motor_power_kw']:.1f} kW</span>
                    <span><b>Round-Trip Efficiency:</b> {best['round_trip_efficiency']*100:.1f}%</span>
                    <span><b>Penstock:</b> {best['penstock_diameter_m']*1000:.0f} mm dia × {best['penstock_slope_length_m']:.0f} m ({_format_inr_crore_or_lakh(float(best['penstock_cost_inr']))})</span>
                    <span><b>Total Capital Expenditure:</b> {_format_inr_crore_or_lakh(float(best['total_capital_cost_inr']))}</span>
                    <span><b>Charging Share of LCOE:</b> {chg_share_pct:.0f}% (₹{best['lcoe_charging_inr_per_kwh']:.2f}/kWh)</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # ── Main Content Tabs ─────────────────────────────────────────────────────
    tab_dash, tab_sens, tab_edit, tab_full, tab_sources = st.tabs(
        [
            "Overview & Ranking",
            "Sensitivity Analysis",
            "Equipment Cost Editor",
            "Master Table (All 35 Rows)",
            "Methodology & Sources",
        ]
    )

    # ── TAB 1: Overview & Ranking ─────────────────────────────────────────────
    with tab_dash:
        if matched.empty:
            st.warning(
                "No combinations match all criteria for the current inputs. "
                "Increase Charge duration (to reduce pump motor power), adjust Gross head, "
                "or switch to Head-range-only screening in the sidebar."
            )
        else:
            st.subheader(
                f"Matching Combinations — {gross_head_m:.0f} m Gross Head, {pit_distance_m:,.0f} m Pit Distance ({len(matched)} of {len(results.full_table)})"
            )
            exec_df = _build_executive_table(matched)
            st.dataframe(
                exec_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Calculated Generating Power (kW)": st.column_config.NumberColumn(format="%.1f"),
                    "Pump Motor Power Needed (kW)": st.column_config.NumberColumn(format="%.1f"),
                    "Round-Trip Efficiency (%)": st.column_config.NumberColumn(format="%.1f%%"),
                    "Electricity Delivered per Year (kWh/yr)": st.column_config.NumberColumn(format="%,.0f"),
                    "Penstock Installed Cost (₹ Lakh)": st.column_config.NumberColumn(format="₹%.2f L"),
                    "Total Capital Expenditure (₹ Lakh)": st.column_config.NumberColumn(format="₹%.2f L"),
                    "LCOE (₹/kWh)": st.column_config.NumberColumn(format="₹%.2f"),
                },
            )

            ch1, ch2 = st.columns(2)
            plot_df = matched.copy()
            plot_df["System"] = plot_df.apply(
                lambda r: f"#{int(r['rank'])} "
                + (
                    r["pump_type"]
                    if r["pump_type"] == r["turbine_type"]
                    else f"{r['pump_type']} + {r['turbine_type']}"
                ),
                axis=1,
            )

            with ch1:
                st.subheader("LCOE Breakdown (₹/kWh)")
                fig_bar = go.Figure()
                lcoe_components = [
                    ("lcoe_capital_inr_per_kwh", "Capital Recovery", "#0F4C75"),
                    ("lcoe_fixed_om_inr_per_kwh", "Fixed O&M", "#3282B8"),
                    ("lcoe_replacement_inr_per_kwh", "Machine Replacement", "#93C5FD"),
                    ("lcoe_variable_om_inr_per_kwh", "Variable O&M", "#FDBA74"),
                    ("lcoe_charging_inr_per_kwh", "Charging Electricity", "#D97706"),
                ]
                for col_name, label, color in lcoe_components:
                    fig_bar.add_trace(
                        go.Bar(
                            y=plot_df["System"],
                            x=plot_df[col_name],
                            name=label,
                            orientation="h",
                            marker_color=color,
                        )
                    )
                fig_bar.add_vline(
                    x=10.0,
                    line_dash="dash",
                    line_color="#DC2626",
                    annotation_text="₹10/kWh benchmark",
                    annotation_position="top right",
                )
                fig_bar.update_layout(
                    barmode="stack",
                    xaxis_title="LCOE (₹/kWh delivered)",
                    yaxis=dict(autorange="reversed"),
                    height=max(360, len(plot_df) * 34 + 130),
                    margin=dict(l=10, r=10, t=30, b=40),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0),
                )
                st.plotly_chart(fig_bar, use_container_width=True)

            with ch2:
                st.subheader("Electricity Delivered per Year vs. LCOE")
                fig_trade = px.scatter(
                    plot_df,
                    x="lcoe_total_inr_per_kwh",
                    y="annual_electricity_delivered_kwh",
                    color="configuration",
                    size="effective_power_kw",
                    hover_name="System",
                    hover_data={
                        "effective_power_kw": ":.1f",
                        "pump_motor_power_kw": ":.1f",
                        "lcoe_total_inr_per_kwh": ":.2f",
                        "annual_electricity_delivered_kwh": ":,.0f",
                    },
                    labels={
                        "lcoe_total_inr_per_kwh": "LCOE (₹/kWh)",
                        "annual_electricity_delivered_kwh": "Electricity Delivered per Year (kWh/yr)",
                        "configuration": "Configuration",
                    },
                )
                fig_trade.add_vline(x=10.0, line_dash="dash", line_color="#DC2626")
                fig_trade.update_layout(
                    height=max(360, len(plot_df) * 34 + 130),
                    margin=dict(l=10, r=10, t=30, b=40),
                    legend=dict(orientation="h", yanchor="top", y=-0.22, x=0),
                )
                st.plotly_chart(fig_trade, use_container_width=True)

    # ── TAB 2: Sensitivity Analysis ───────────────────────────────────────────
    with tab_sens:
        st.subheader("One-Variable LCOE Sensitivity")
        ref_pool = matched if not matched.empty else results.full_table
        ref_options = {
            f"Combination {int(r['combination_number'])}: "
            + (
                r["pump_type"]
                if r["pump_type"] == r["turbine_type"]
                else f"{r['pump_type']} + {r['turbine_type']}"
            ): int(r["combination_number"])
            for _, r in ref_pool.iterrows()
        }
        chosen_label = st.selectbox("Select Combination", list(ref_options.keys()))
        chosen_combo = ref_options[chosen_label]

        s_col1, s_col2 = st.columns(2)

        with s_col1:
            prices = np.linspace(0.5, 5.0, 19)
            lcoe_by_price = []
            for p in prices:
                p_inp = PSHInputs(**{**inputs.__dict__, "charging_price_inr_per_kwh": float(p)})
                p_res = run_psh_analysis(active_catalog_df, p_inp, FilterConfig(require_power_match=False))
                row = p_res.full_table[p_res.full_table["combination_number"] == chosen_combo].iloc[0]
                lcoe_by_price.append(float(row["lcoe_total_inr_per_kwh"]))

            fig_p = go.Figure()
            fig_p.add_trace(
                go.Scatter(
                    x=prices,
                    y=lcoe_by_price,
                    mode="lines+markers",
                    name="LCOE",
                    line=dict(color="#0F4C75", width=3),
                )
            )
            fig_p.add_hline(y=10.0, line_dash="dash", line_color="#DC2626", annotation_text="₹10/kWh")
            fig_p.add_vline(x=charging_price, line_dash="dot", line_color="#059669", annotation_text=f"₹{charging_price:.2f}")
            fig_p.update_layout(
                title="LCOE vs. Charging Electricity Price",
                xaxis_title="Charging Electricity Price (₹/kWh)",
                yaxis_title="LCOE (₹/kWh)",
                height=370,
                margin=dict(l=10, r=10, t=45, b=40),
            )
            st.plotly_chart(fig_p, use_container_width=True)
            st.caption(
                f"Reducing charging price from ₹3.00 to ₹1.50/kWh lowers LCOE by **₹{(lcoe_by_price[10] - lcoe_by_price[4]):.2f}/kWh**."
            )

        with s_col2:
            dists = np.linspace(50.0, 1500.0, 16)
            lcoe_by_dist = []
            for d in dists:
                d_inp = PSHInputs(**{**inputs.__dict__, "pit_distance_m": float(d)})
                d_res = run_psh_analysis(active_catalog_df, d_inp, FilterConfig(require_power_match=False))
                row = d_res.full_table[d_res.full_table["combination_number"] == chosen_combo].iloc[0]
                lcoe_by_dist.append(float(row["lcoe_total_inr_per_kwh"]))

            fig_d = go.Figure()
            fig_d.add_trace(
                go.Scatter(
                    x=dists,
                    y=lcoe_by_dist,
                    mode="lines+markers",
                    name="LCOE",
                    line=dict(color="#D97706", width=3),
                )
            )
            fig_d.add_hline(y=10.0, line_dash="dash", line_color="#DC2626", annotation_text="₹10/kWh")
            fig_d.add_vline(x=pit_distance_m, line_dash="dot", line_color="#059669", annotation_text=f"{pit_distance_m:.0f} m")
            fig_d.update_layout(
                title="LCOE vs. Horizontal Distance Between Pits",
                xaxis_title="Horizontal Distance Between Quarry Pits (m)",
                yaxis_title="LCOE (₹/kWh)",
                height=370,
                margin=dict(l=10, r=10, t=45, b=40),
            )
            st.plotly_chart(fig_d, use_container_width=True)
            st.caption(
                f"Increasing horizontal distance from 150 m to 1,000 m adds **₹{(lcoe_by_dist[10] - lcoe_by_dist[1]):.2f}/kWh**."
            )

    # ── TAB 3: Equipment Cost Editor ──────────────────────────────────────────
    with tab_edit:
        st.subheader("Equipment Cost & Efficiency Editor")
        st.caption("Edit unit equipment costs (₹/kW) or efficiencies to test supplier quotes; results update automatically.")
        if st.button("Reset Equipment Catalog to Master Table Defaults"):
            st.session_state[catalog_key] = base_catalog_df.copy()
            st.rerun()

        editable_cols = [
            "combination_number",
            "configuration",
            "pump_type",
            "turbine_type",
            "pump_efficiency",
            "turbine_efficiency",
            "pump_cost_inr_per_kw",
            "turbine_cost_inr_per_kw",
            "machine_life_years",
        ]
        edited_view = st.data_editor(
            active_catalog_df[editable_cols],
            use_container_width=True,
            hide_index=True,
            disabled=["combination_number", "configuration", "pump_type", "turbine_type"],
            key=f"editor_widget::{source_label}",
        )
        updated = active_catalog_df.copy()
        for c in [
            "pump_efficiency",
            "turbine_efficiency",
            "pump_cost_inr_per_kw",
            "turbine_cost_inr_per_kw",
            "machine_life_years",
        ]:
            updated[c] = edited_view[c].astype(float)

        single_mask = updated["num_machines"] == 1
        for idx in updated[single_mask].index:
            old_p = float(active_catalog_df.at[idx, "pump_cost_inr_per_kw"])
            old_q = float(active_catalog_df.at[idx, "turbine_cost_inr_per_kw"])
            new_p = float(updated.at[idx, "pump_cost_inr_per_kw"])
            new_q = float(updated.at[idx, "turbine_cost_inr_per_kw"])
            if abs(new_p - old_p) > 1e-6 and abs(new_q - old_q) <= 1e-6:
                updated.at[idx, "turbine_cost_inr_per_kw"] = new_p
            elif abs(new_q - old_q) > 1e-6 and abs(new_p - old_p) <= 1e-6:
                updated.at[idx, "pump_cost_inr_per_kw"] = new_q

        if not updated[editable_cols].equals(active_catalog_df[editable_cols]):
            st.session_state[catalog_key] = updated
            st.rerun()

    # ── TAB 4: Master Table (All 35 Rows) ─────────────────────────────────────
    with tab_full:
        st.subheader("Master Table — All 35 Combinations (50 Columns)")
        excel_bytes = export_results_excel_bytes(results)
        csv_bytes = export_full_csv_bytes(results)
        file_tag = (
            f"H{int(gross_head_m)}m_V{int(inputs.usable_quarry_volume_m3)}m3_D{int(pit_distance_m)}m"
            if sizing_mode == "volume"
            else f"H{int(gross_head_m)}m_P{int(rated_power_kw)}kW_D{int(pit_distance_m)}m"
        )
        d1, d2, _ = st.columns([1.5, 1.5, 3.0])
        with d1:
            st.download_button(
                label="Download Master Table (.xlsx)",
                data=excel_bytes,
                file_name=f"PSH_LCOE_Results_{file_tag}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with d2:
            st.download_button(
                label="Download Full Table (.csv)",
                data=csv_bytes,
                file_name=f"PSH_LCOE_Full_{file_tag}.csv",
                mime="text/csv",
                use_container_width=True,
            )

        st.dataframe(
            prepare_full_export_df(results),
            use_container_width=True,
            hide_index=True,
        )

    # ── TAB 5: Methodology & Sources ──────────────────────────────────────────
    with tab_sources:
        st.subheader("LCOE Calculation Flow (Interactive Overview)")
        st_components.html(LCOE_TREE_HTML, height=495, scrolling=False)

        st.subheader("Governing Equations (Stage by Stage)")
        with st.expander("Stage 1 — Capital Recovery Factor (CRF)", expanded=True):
            st.latex(r"\text{CRF} = \frac{r\,(1+r)^n}{(1+r)^n - 1}")
            st.caption(
                r"**Where:** $r$ = discount rate (cost of capital), $n$ = project analysis life (years). "
                r"If $r = 0$, $\text{CRF} = 1/n$."
            )

        with st.expander("Stage 2A — Hydraulics, Power & Annual Electricity Delivered", expanded=False):
            st.latex(r"H_{\text{net}} = H_{\text{gross}}(1 - h_L) \qquad H_{\text{pump}} = H_{\text{gross}}(1 + h_L)")
            st.latex(r"Q = \frac{V_{\text{usable}}}{t_d \times 3600} \qquad \eta_{\text{RT}} = \eta_p \cdot \eta_t \cdot \eta_m \cdot \eta_g \cdot \eta_e^2 \cdot \frac{1 - h_L}{1 + h_L}")
            st.latex(r"P_{\text{gen}} = g \cdot Q \cdot H_{\text{net}} \cdot \eta_t \cdot \eta_g \cdot \eta_e \qquad P_{\text{pump}} = \frac{P_{\text{gen}} \cdot t_d}{\eta_{\text{RT}} \cdot t_c}")
            st.latex(r"E_{\text{annual}} = P_{\text{gen}} \cdot t_d \cdot N_{\text{cycles}} \cdot A")
            st.caption(
                r"**Where:** $H_{\text{gross}}$ = gross head (m), $h_L$ = hydraulic head loss fraction per direction, "
                r"$H_{\text{net}}$ = generating net head (m), $H_{\text{pump}}$ = pumping total head (m), "
                r"$V_{\text{usable}}$ = usable quarry pair volume (m³), $t_d$ = discharge duration (hr), $t_c$ = charge duration (hr), "
                r"$Q$ = generating water flow rate (m³/s), $\eta_p$ = pump hydraulic efficiency, $\eta_t$ = turbine hydraulic efficiency, "
                r"$\eta_m$ = pump motor efficiency, $\eta_g$ = generator efficiency, $\eta_e$ = electrical efficiency per direction, "
                r"$\eta_{\text{RT}}$ = round-trip efficiency, $g$ = gravitational acceleration (9.81 m/s²), "
                r"$P_{\text{gen}}$ = calculated generating power (kW), $P_{\text{pump}}$ = pump motor power needed (kW), "
                r"$N_{\text{cycles}}$ = full charge–discharge cycles per year, $A$ = plant availability factor, "
                r"$E_{\text{annual}}$ = electricity delivered per year (kWh/yr)."
            )

        with st.expander("Stage 2B — Mild Steel Penstock Sizing & Total Capital Expenditure", expanded=False):
            st.latex(r"L_s = \sqrt{D_h^2 + H_{\text{gross}}^2} \qquad \frac{D}{H} = \frac{L_s}{H_{\text{gross}}} \qquad d = \sqrt{\frac{4 \cdot V_{\text{usable}} / (\min(t_d, t_c) \cdot 3600)}{\pi \cdot 3.0}}")
            st.latex(r"t_w = \max\!\left(0.004,\; \frac{1000 \cdot g \cdot (1.25 \cdot H_{\text{pump}}) \cdot d}{2 \cdot 140 \times 10^6} + 0.002\right)")
            st.latex(r"C_{\text{pen}} = \pi \cdot d \cdot t_w \cdot L_s \cdot 7850 \cdot R_{\text{steel}} \qquad C_{\text{res}} = N_{\text{res}} \cdot V_{\text{usable}} \cdot R_{\text{res}}")
            st.latex(r"C_{\text{mach}} = \begin{cases} \max(P_{\text{gen}}, P_{\text{pump}}) \cdot c_t & (\text{1 reversible / PAT unit}) \\ P_{\text{gen}} \cdot c_t + P_{\text{pump}} \cdot c_p & (\text{2 separate units}) \end{cases}")
            st.latex(r"\text{CapEx} = \bigl(C_{\text{mach}}(1 + f_{\text{BoP}}) + C_{\text{pen}} + C_{\text{res}}\bigr)(1 + f_{\text{ind}})(1 + f_{\text{cont}})")
            st.caption(
                r"**Where:** $D_h$ = horizontal distance between quarry pits (m), $L_s$ = penstock slope length (m), "
                r"$D/H$ = distance-to-head ratio, $d$ = penstock internal diameter at 3.0 m/s design velocity (m), "
                r"$t_w$ = Barlow steel wall thickness with 1.25 surge factor, 140 MPa allowable stress, 2 mm corrosion allowance, and 4 mm minimum floor (m), "
                r"$7850$ = Mild Steel density (kg/m³), $R_{\text{steel}}$ = installed Mild Steel penstock rate (₹/kg), "
                r"$C_{\text{pen}}$ = penstock installed cost (₹), $N_{\text{res}}$ = number of new reservoirs, $R_{\text{res}}$ = reservoir cost rate (₹/m³), "
                r"$C_{\text{res}}$ = reservoir construction cost (₹), $c_p, c_t$ = pump and turbine unit costs (₹/kW), "
                r"$C_{\text{mach}}$ = machine equipment cost (₹), $f_{\text{BoP}}$ = non-penstock Balance of Plant factor, "
                r"$f_{\text{ind}}$ = indirect cost fraction, $f_{\text{cont}}$ = contingency allowance fraction, "
                r"$\text{CapEx}$ = total capital expenditure (₹)."
            )

        with st.expander("Stage 2C — Technical Selection Gate", expanded=False):
            st.latex(r"\max(H_{p,\min}, H_{t,\min}) \le H_{\text{gross}} \le \min(H_{p,\max}, H_{t,\max})")
            st.latex(r"P_{t,\min} \le P_{\text{gen}} \le P_{t,\max} \qquad P_{p,\min} \le P_{\text{pump}} \le P_{p,\max}")
            st.caption(
                r"**Where:** $H_{p,\min}, H_{p,\max}$ = pump head operating limits (m), $H_{t,\min}, H_{t,\max}$ = turbine head operating limits (m), "
                r"$P_{t,\min}, P_{t,\max}$ = turbine generating power limits (kW), $P_{p,\min}, P_{p,\max}$ = pump motor power limits (kW). "
                r"A combination receives a Rank only when all three checks are satisfied."
            )

        with st.expander("Stages 3 & 4 — Annualized Costs, LCOE Breakdown & Rank", expanded=True):
            st.latex(r"\text{LCOE}_{\text{cap}} = \frac{\text{CapEx} \cdot \text{CRF}}{E_{\text{annual}}} \qquad \text{LCOE}_{\text{FOM}} = \frac{\text{CapEx} \cdot f_{\text{FOM}}}{E_{\text{annual}}}")
            st.latex(r"\text{LCOE}_{\text{rep}} = \frac{C_{\text{mach}} \cdot \sum_{k=1}^{3} \mathbf{1}_{(k \cdot L_m < n)}(1+r)^{-k L_m} \cdot \text{CRF}}{E_{\text{annual}}}")
            st.latex(r"\text{LCOE}_{\text{VOM}} = c_{\text{VOM}} \qquad \text{LCOE}_{\text{chg}} = \frac{(E_{\text{annual}} / \eta_{\text{RT}}) \cdot p_{\text{chg}}}{E_{\text{annual}}} = \frac{p_{\text{chg}}}{\eta_{\text{RT}}}")
            st.latex(r"\text{LCOE}_{\text{total}} = \text{LCOE}_{\text{cap}} + \text{LCOE}_{\text{FOM}} + \text{LCOE}_{\text{rep}} + \text{LCOE}_{\text{VOM}} + \text{LCOE}_{\text{chg}}")
            st.caption(
                r"**Where:** $\text{LCOE}_{\text{cap}}$ = capital recovery cost (₹/kWh), $f_{\text{FOM}}$ = annual fixed O&M fraction of CapEx, "
                r"$\text{LCOE}_{\text{FOM}}$ = fixed O&M cost (₹/kWh), $L_m$ = machine design life (years), "
                r"$\mathbf{1}_{(k \cdot L_m < n)}$ = 1 when replacement cycle $k$ occurs before project life $n$ (and replacement toggle is ON), else 0, "
                r"$\text{LCOE}_{\text{rep}}$ = annualized machine replacement cost (₹/kWh), $c_{\text{VOM}}$ = variable O&M cost (₹/kWh), "
                r"$p_{\text{chg}}$ = charging electricity price (₹/kWh), $\text{LCOE}_{\text{chg}}$ = charging electricity cost per kWh delivered (₹/kWh), "
                r"$\text{LCOE}_{\text{total}}$ = total Levelized Cost of Energy (₹/kWh delivered)."
            )

        st.subheader("Scope & Screening Boundaries")
        st.info(
            """Stage-1 pre-feasibility screening model for paired abandoned granite quarries in Kerala (not a bankable Detailed Project Report):

1. **Screening-level unit machine costs**: Flat ₹/kW equipment benchmarks without power-law economies of scale.
2. **Fixed 5% hydraulic head loss**: Mild Steel penstock sizing scales with head and distance (Barlow wall thickness at 3.0 m/s); friction loss is held at 5% per direction.
3. **Constant gross head**: Reservoir drawdown head variation and off-design efficiency shifts are excluded.
4. **Zero reservoir excavation cost**: Assumes existing watertight granite pits without seepage or evaporation make-up modeling.
5. **Conservative O&M + optional replacement**: Fixed 4.0% O&M plus optional machine replacement, toggleable in the sidebar.
6. **Pre-tax LCOE framework**: Excludes income tax, depreciation shields, debt–equity structure, inflation, and external grid interconnection."""
        )

        st.subheader("Reference Sources & Indian Market Benchmarks")
        if not sources_df.empty:
            st.dataframe(
                sources_df,
                use_container_width=True,
                hide_index=True,
                column_config={"Link": st.column_config.LinkColumn("Reference Link")},
            )


if __name__ == "__main__":
    main()
