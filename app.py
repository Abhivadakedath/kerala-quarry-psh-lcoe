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
    page_title="Kerala Quarry Pumped Storage Hydropower — Levelized Cost Explorer",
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
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        padding: 0.75rem 0.9rem;
        border-radius: 10px;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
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
        return "🟢 Strong Compact Site", f"Length-to-Head = {lh_ratio:.1f} (Low penstock cost per kWh)"
    if lh_ratio <= 10.0:
        return "🟡 Moderate Site Geometry", f"Length-to-Head = {lh_ratio:.1f} (Typical quarry pair)"
    return "🔴 Long Penstock Run", f"Length-to-Head = {lh_ratio:.1f} (Penstock drives higher cost)"


def _format_inr_crore_or_lakh(amount_inr: float) -> str:
    if amount_inr >= 1e7:
        return f"₹{amount_inr / 1e7:.2f} Crore"
    return f"₹{amount_inr / 1e5:.2f} Lakh"


def _build_executive_table(matched: pd.DataFrame) -> pd.DataFrame:
    ordered = matched.sort_values(by=["rank", "combination_number"]).reset_index(drop=True)
    return pd.DataFrame(
        {
            "Rank": ordered["rank"].astype(int),
            "Configuration": ordered["configuration"],
            "Pump Machine": ordered["pump_type"],
            "Turbine Machine": ordered["turbine_type"],
            "Generating Power (kW)": ordered["effective_power_kw"].round(1),
            "Pump Power (kW)": ordered["pump_motor_power_kw"].round(1),
            "Round-Trip Eff. (%)": (ordered["round_trip_efficiency"] * 100.0).round(1),
            "Annual Energy (kWh/yr)": ordered["annual_electricity_delivered_kwh"].round(0),
            "Penstock Cost (₹ Lakh)": (ordered["penstock_cost_inr"] / 1e5).round(2),
            "Total CapEx (₹ Lakh)": (ordered["total_capital_cost_inr"] / 1e5).round(2),
            "Levelized Cost (₹/kWh)": ordered["lcoe_total_inr_per_kwh"].round(2),
        }
    )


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
            "Gross Head (metres)",
            min_value=slider_min,
            max_value=slider_max,
            step=1.0,
            key="gross_head_m",
            help="Vertical elevation drop between upper and lower quarry water levels.",
        )

        pit_distance_m = st.number_input(
            "Horizontal Distance Between Pits (metres)",
            min_value=0.0,
            max_value=20000.0,
            step=25.0,
            key="pit_distance_m",
            help="Horizontal GIS distance between upper and lower quarries. Drives penstock slope length and Mild Steel pipe cost.",
        )
        slope_len_m = math.sqrt(pit_distance_m ** 2 + gross_head_m ** 2)
        lh_ratio = slope_len_m / gross_head_m
        st.caption(f"Penstock slope length: **{slope_len_m:,.1f} m**  |  Length-to-Head: **{lh_ratio:.2f}**")

        if sizing_mode == "volume":
            quarry_volume_m3 = st.number_input(
                "Quarry Pair Water Volume (cubic metres)",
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
        f"Volume: {inputs.usable_quarry_volume_m3:,.0f} m³"
        if sizing_mode == "volume"
        else f"Target Power: {rated_power_kw:,.1f} kW"
    )
    st.markdown(
        f"""
        <div class="hero-card">
            <div class="hero-title">💧 Pumped Storage Hydropower — Quarry Screening & Levelized Cost Explorer</div>
            <p class="hero-sub">
                Stage-1 techno-economic screening for reusing paired abandoned granite quarry pits in Kerala
                (35 pump-turbine combinations, Mild Steel penstock sizing, and Indian market benchmarks).
            </p>
            <div class="badge-row">
                <span class="pill">{badge_title} · {badge_detail}</span>
                <span class="pill">Gross Head: {gross_head_m:.0f} m</span>
                <span class="pill">{mode_pill}</span>
                <span class="pill">Charging Price: ₹{charging_price:.2f}/kWh</span>
                <span class="pill">Capital Recovery Factor: {results.crf:.4f}</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # ── Key Insights: How to Keep LCOE Low ────────────────────────────────────
    with st.expander("💡 Key Insights: How to Control & Keep Levelized Cost (LCOE) Low", expanded=True):
        st.markdown(
            """
            <div class="insight-grid">
                <div class="insight-card">
                    <div class="insight-head">1. Higher Head &amp; Volume (Within Machine Limits)</div>
                    <p class="insight-body">
                        Greater vertical drop and larger usable quarry volume deliver more power (kW) and annual energy (kWh/yr),
                        spreading fixed civil and pipe costs across more output — <b>provided head and capacity stay within each machine's rated envelope</b>.
                    </p>
                </div>
                <div class="insight-card">
                    <div class="insight-head">2. Compact Pit Separation (Low L/H Ratio)</div>
                    <p class="insight-body">
                        Pairing quarries with tight horizontal spacing relative to vertical head (<b>Length-to-Head &lt; 10</b>)
                        minimizes Mild Steel penstock weight and capital cost — extra pipe distance adds cost without adding energy.
                    </p>
                </div>
                <div class="insight-card">
                    <div class="insight-head">3. Low-Cost Charging Power (Midday Solar)</div>
                    <p class="insight-body">
                        At ~35–44% micro-scale round-trip efficiency, every <b>₹1/kWh cut</b> in charging electricity trims final LCOE
                        by roughly <b>₹2.3–₹2.9/kWh</b> — making off-peak or surplus solar tariff the strongest operational lever.
                    </p>
                </div>
                <div class="insight-card">
                    <div class="insight-head">4. Longer Charging Window &amp; High Cycling</div>
                    <p class="insight-body">
                        Pumping slower over <b>8–9 hours</b> reduces pump motor size so lower-cost single-unit <b>Pump As Turbine (PAT)</b>
                        systems qualify, while running <b>300–350 cycles/yr</b> amortizes upfront capital over higher annual output.
                    </p>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # ── Top 5 KPI Cards ───────────────────────────────────────────────────────
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Feasible Systems", f"{len(matched)} / {len(results.full_table)}")
    if not matched.empty:
        best = matched.iloc[0]
        best_name = (
            best["pump_type"]
            if best["pump_type"] == best["turbine_type"]
            else f"{best['pump_type']} + {best['turbine_type']}"
        )
        k2.metric("Lowest Levelized Cost", f"₹{best['lcoe_total_inr_per_kwh']:.2f}/kWh")
        k3.metric("Generating Power", f"{best['effective_power_kw']:.1f} kW")
        k4.metric("Annual Energy Delivered", f"{best['annual_electricity_delivered_kwh']:,.0f} kWh/yr")
        k5.metric("Penstock Installed Cost", _format_inr_crore_or_lakh(float(best["penstock_cost_inr"])))

        chg_share_pct = (
            float(best["lcoe_charging_inr_per_kwh"]) / float(best["lcoe_total_inr_per_kwh"]) * 100.0
        )
        st.markdown(
            f"""
            <div class="spotlight-card">
                <div class="spotlight-title">🏆 Rank #1 Recommended System for This Site</div>
                <div class="spotlight-main">{best_name} ({best['configuration']})</div>
                <div class="spotlight-grid">
                    <span><b>Pump Motor Needed:</b> {best['pump_motor_power_kw']:.1f} kW</span>
                    <span><b>Round-Trip Efficiency:</b> {best['round_trip_efficiency']*100:.1f}%</span>
                    <span><b>Penstock Pipe:</b> {best['penstock_diameter_m']*1000:.0f} mm dia × {best['penstock_slope_length_m']:.0f} m</span>
                    <span><b>Total Capital Cost:</b> {_format_inr_crore_or_lakh(float(best['total_capital_cost_inr']))}</span>
                    <span><b>Charging Share of LCOE:</b> {chg_share_pct:.0f}% (₹{best['lcoe_charging_inr_per_kwh']:.2f}/kWh)</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        k2.metric("Lowest Levelized Cost", "No match")
        k3.metric("Generating Power", "—")
        k4.metric("Annual Energy Delivered", "—")
        k5.metric("Penstock Installed Cost", "—")

    # ── Main Content Tabs ─────────────────────────────────────────────────────
    tab_dash, tab_sens, tab_edit, tab_full, tab_sources = st.tabs(
        [
            "📊 Overview & Ranking",
            "🎯 Sensitivity & ₹10/kWh Explorer",
            "✏️ Live Vendor Cost Editor",
            "📋 Full Calculations (All 35 Rows)",
            "📚 Methodology, Limitations & Sources",
        ]
    )

    # ── TAB 1: Executive Overview & Charts ────────────────────────────────────
    with tab_dash:
        if matched.empty:
            st.warning(
                "No pump and turbine combinations fit all criteria at your current site inputs. "
                "Try **increasing Charge duration (hrs/cycle)** in the sidebar (to shrink required pump motor power), "
                "adjusting **Gross Head**, or switching to **Exploratory: Head range only** under Machine Screening Filters."
            )
        else:
            st.subheader(
                f"Feasible Pump & Turbine Systems at {gross_head_m:.0f} m Head and {pit_distance_m:,.0f} m Distance ({len(matched)} matches)"
            )
            exec_df = _build_executive_table(matched)
            st.dataframe(
                exec_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Generating Power (kW)": st.column_config.NumberColumn(format="%.1f"),
                    "Pump Power (kW)": st.column_config.NumberColumn(format="%.1f"),
                    "Round-Trip Eff. (%)": st.column_config.NumberColumn(format="%.1f%%"),
                    "Annual Energy (kWh/yr)": st.column_config.NumberColumn(format="%,.0f"),
                    "Penstock Cost (₹ Lakh)": st.column_config.NumberColumn(format="₹%.2f L"),
                    "Total CapEx (₹ Lakh)": st.column_config.NumberColumn(format="₹%.2f L"),
                    "Levelized Cost (₹/kWh)": st.column_config.NumberColumn(format="₹%.2f"),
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
                st.subheader("Levelized Cost Breakdown (₹/kWh)")
                fig_bar = go.Figure()
                components = [
                    ("lcoe_capital_inr_per_kwh", "Capital Recovery", "#0F4C75"),
                    ("lcoe_fixed_om_inr_per_kwh", "Fixed O&M", "#3282B8"),
                    ("lcoe_replacement_inr_per_kwh", "Replacement", "#93C5FD"),
                    ("lcoe_variable_om_inr_per_kwh", "Variable O&M", "#FDBA74"),
                    ("lcoe_charging_inr_per_kwh", "Charging Electricity", "#D97706"),
                ]
                for col_name, label, color in components:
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
                    annotation_text="₹10/kWh target",
                    annotation_position="top right",
                )
                fig_bar.update_layout(
                    barmode="stack",
                    xaxis_title="Levelized Cost of Energy (₹ / kWh delivered)",
                    yaxis=dict(autorange="reversed"),
                    height=max(360, len(plot_df) * 34 + 130),
                    margin=dict(l=10, r=10, t=30, b=40),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0),
                )
                st.plotly_chart(fig_bar, use_container_width=True)

            with ch2:
                st.subheader("Annual Energy vs. Levelized Cost Trade-Off")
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
                        "lcoe_total_inr_per_kwh": "Levelized Cost (₹/kWh) — lower is better",
                        "annual_electricity_delivered_kwh": "Annual Energy (kWh/yr) — higher is better",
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

    # ── TAB 2: Interactive Sensitivity & ₹10/kWh Explorer ─────────────────────
    with tab_sens:
        st.subheader("What Drives Levelized Cost on This Quarry Site?")
        st.caption(
            "These live curves hold your current site fixed and sweep one driver at a time for your "
            "selected machine, showing exactly what it takes to cross the ₹10/kWh threshold."
        )
        ref_pool = matched if not matched.empty else results.full_table
        ref_options = {
            f"Combo #{int(r['combination_number'])}: "
            + (
                r["pump_type"]
                if r["pump_type"] == r["turbine_type"]
                else f"{r['pump_type']} + {r['turbine_type']}"
            ): int(r["combination_number"])
            for _, r in ref_pool.iterrows()
        }
        chosen_label = st.selectbox("Select machine combination to analyze", list(ref_options.keys()))
        chosen_combo = ref_options[chosen_label]

        s_col1, s_col2 = st.columns(2)

        # Sensitivity 1: Charging Electricity Price (₹0.50 to ₹5.00/kWh)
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
                    name="Levelized Cost",
                    line=dict(color="#0F4C75", width=3),
                )
            )
            fig_p.add_hline(y=10.0, line_dash="dash", line_color="#DC2626", annotation_text="₹10/kWh target")
            fig_p.add_vline(x=charging_price, line_dash="dot", line_color="#059669", annotation_text=f"Current ₹{charging_price:.2f}")
            fig_p.update_layout(
                title="Sensitivity to Charging Electricity Price",
                xaxis_title="Charging Electricity Price (₹/kWh)",
                yaxis_title="Levelized Cost of Energy (₹/kWh)",
                height=380,
                margin=dict(l=10, r=10, t=45, b=40),
            )
            st.plotly_chart(fig_p, use_container_width=True)
            st.caption(
                f"Because of round-trip losses, cutting charging price from ₹3.00 to ₹1.50/kWh "
                f"saves **₹{(lcoe_by_price[10] - lcoe_by_price[4]):.2f}/kWh** on this machine."
            )

        # Sensitivity 2: Horizontal Pit Distance (50 m to 1,500 m)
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
                    name="Levelized Cost",
                    line=dict(color="#D97706", width=3),
                )
            )
            fig_d.add_hline(y=10.0, line_dash="dash", line_color="#DC2626", annotation_text="₹10/kWh target")
            fig_d.add_vline(x=pit_distance_m, line_dash="dot", line_color="#059669", annotation_text=f"Current {pit_distance_m:.0f} m")
            fig_d.update_layout(
                title="Sensitivity to Horizontal Pit Distance (Penstock Run)",
                xaxis_title="Horizontal Distance Between Quarry Pits (metres)",
                yaxis_title="Levelized Cost of Energy (₹/kWh)",
                height=380,
                margin=dict(l=10, r=10, t=45, b=40),
            )
            st.plotly_chart(fig_d, use_container_width=True)
            st.caption(
                f"Moving from 150 m to 1,000 m pit separation adds "
                f"**₹{(lcoe_by_dist[10] - lcoe_by_dist[1]):.2f}/kWh** in penstock capital and O&M."
            )

    # ── TAB 3: Live Vendor Cost Editor ────────────────────────────────────────
    with tab_edit:
        st.subheader("Live Equipment Cost & Efficiency Editor (Test Indian Supplier Quotes)")
        st.caption(
            "Edit any pump/turbine cost (₹/kW) or efficiency below — charts and rankings update immediately. "
            "Single-unit Pump As Turbine / Reversible rows stay synced automatically."
        )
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

    # ── TAB 4: Full 35-Row Audit Table + Downloads ────────────────────────────
    with tab_full:
        st.subheader("Complete 35-Combination Audit Table (All 50 Ordered Columns)")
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
                label="📥 Download Complete Results (.xlsx)",
                data=excel_bytes,
                file_name=f"PSH_LCOE_Results_{file_tag}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with d2:
            st.download_button(
                label="📄 Download Full Audit Table (.csv)",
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

    # ── TAB 5: Methodology, Limitations & Sources ─────────────────────────────
    with tab_sources:
        st.subheader("How Everything Connects (Plain-Language Overview)")
        st.markdown(
            """
            - **Head ↑ → Levelized Cost ↓**: Higher vertical drop yields more power and annual energy from the same quarry water and penstock.
            - **Pit Distance ↑ → Levelized Cost ↑**: Longer horizontal distance increases Mild Steel penstock cost with zero extra energy (lower **Length-to-Head ratio** is better).
            - **Charging Price & Round-Trip Efficiency**: At 35–44% micro-scale round-trip efficiency, every ₹1/kWh in charging electricity adds roughly ₹2.3–₹2.9/kWh to final Levelized Cost.
            - **Charging Duration ↑ → Smaller Pump**: Pumping slower over 8–9 hours shrinks pump motor power and allows lower-cost single-unit **Pump As Turbine (PAT)** systems to qualify.
            """
        )

        st.subheader("Model Scope & Screening Limitations (For Expert Review)")
        st.info(
            """This calculator is a **Stage-1 Pre-Feasibility & Geographic Information System Screening Tool** for ranking paired abandoned granite quarry pits in Kerala — not a bankable Detailed Project Report financial model. Key transparent boundaries:

1. **Flat per-kilowatt machine pricing**: Uses screening-level ₹/kW benchmarks without power-law economies of scale.
2. **Fixed 5% hydraulic head loss**: Penstock cost scales dynamically with distance and pressure (Barlow steel sizing at 3.0 m/s), while friction loss is held at 5% per direction.
3. **Constant gross head**: Drawdown head variation and off-design efficiency shifts are excluded.
4. **Zero reservoir excavation cost**: Assumes watertight existing granite quarry pits without evaporation or seepage make-up modeling.
5. **Conservative O&M + replacement option**: Fixed 4.0% O&M plus optional full-machine replacement (`Cell D27`) is slightly conservative (~4–5%) and can be toggled in the sidebar.
6. **Simplified Levelized Cost framework**: Excludes income tax, depreciation shields, debt–equity financing structure, inflation, and external grid line extensions."""
        )

        st.subheader("Verified Data Sources & Indian Market Benchmarks")
        if not sources_df.empty:
            st.dataframe(
                sources_df,
                use_container_width=True,
                hide_index=True,
                column_config={"Link": st.column_config.LinkColumn("Reference Link")},
            )


if __name__ == "__main__":
    main()
