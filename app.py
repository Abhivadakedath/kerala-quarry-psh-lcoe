"""Interactive Pumped Storage Hydro (PSH) Master Table & LCOE Dashboard.

Workflow architecture inspired by IdahoLabResearch/HydroGenerate:
  Inputs -> Machine Selection -> Hydraulic Sizing -> Economic/LCOE Engine -> Dashboard

Uses a single site Gross Head (m) so every feasible machine reports exact single values
for Generating Power (kW), Annual Energy Delivered (kWh/yr), and LCOE (INR/kWh).
Supports both Quarry Volume Mode (default) and Target Power Mode.
"""

from __future__ import annotations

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
    page_title="PSH Master Table & LCOE Dashboard (INR)",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_data(show_spinner=False)
def _load_bundled_workbook():
    return load_master_workbook(DEFAULT_EXCEL_PATH)


@st.cache_data(show_spinner=False)
def _load_uploaded_workbook(file_bytes: bytes):
    return load_master_workbook(file_bytes)


def _init_session_defaults(defaults: PSHInputs) -> None:
    if "initialized" not in st.session_state:
        st.session_state.initialized = True
        st.session_state.sizing_mode_label = (
            "Quarry Volume (m³)" if defaults.sizing_mode == "volume" else "Target Power (kW)"
        )
        st.session_state.gross_head_m = float(defaults.head_min_m)
        st.session_state.quarry_volume_m3 = float(defaults.quarry_volume_m3)
        st.session_state.pit_distance_m = float(defaults.pit_distance_m)
        st.session_state.usable_vol_pct = int(round(defaults.usable_volume_fraction * 100))
        st.session_state.rated_power_kw = float(defaults.rated_power_kw)
        st.session_state.discharge_hours = float(defaults.discharge_hours)
        st.session_state.charge_hours = float(defaults.charge_hours)
        st.session_state.charging_price = float(defaults.charging_price_inr_per_kwh)
        st.session_state.include_reservoir_cost = defaults.reservoir_cost_inr_per_m3 > 0
        st.session_state.reservoir_cost = (
            float(defaults.reservoir_cost_inr_per_m3)
            if defaults.reservoir_cost_inr_per_m3 > 0
            else 1500.0
        )


def _apply_preset(defaults: PSHInputs, mode: str) -> None:
    st.session_state.sizing_mode_label = (
        "Quarry Volume (m³)" if mode == "volume" else "Target Power (kW)"
    )
    st.session_state.gross_head_m = float(defaults.head_min_m)
    st.session_state.quarry_volume_m3 = float(defaults.quarry_volume_m3)
    st.session_state.pit_distance_m = float(defaults.pit_distance_m)
    st.session_state.usable_vol_pct = int(round(defaults.usable_volume_fraction * 100))
    st.session_state.rated_power_kw = float(defaults.rated_power_kw)
    st.session_state.discharge_hours = float(defaults.discharge_hours)
    st.session_state.charge_hours = float(defaults.charge_hours)
    st.session_state.charging_price = float(defaults.charging_price_inr_per_kwh)
    st.session_state.include_reservoir_cost = defaults.reservoir_cost_inr_per_m3 > 0
    st.session_state.reservoir_cost = (
        float(defaults.reservoir_cost_inr_per_m3)
        if defaults.reservoir_cost_inr_per_m3 > 0
        else 1500.0
    )


def main() -> None:
    st.title("💧 Pumped Storage Hydro (PSH) — Machine Selection & LCOE Dashboard")
    st.caption(
        "Modular HydroGenerate-style workflow powered 100% by your Excel Master Table "
        "(single site Gross Head with Quarry Volume or Target Power sizing in INR/kWh)."
    )

    # ── Sidebar: Master Table Loader ──────────────────────────────────────────
    with st.sidebar:
        with st.expander("📂 Master Table Source (.xlsx)", expanded=False):
            uploaded_file = st.file_uploader(
                "Upload custom Master Table Excel (optional)",
                type=["xlsx"],
                help="Uses the bundled Volume-Based Master Table Excel by default.",
            )

    if uploaded_file is not None:
        defaults, base_catalog_df, sources_df = _load_uploaded_workbook(
            uploaded_file.getvalue()
        )
        source_label = uploaded_file.name
    else:
        defaults, base_catalog_df, sources_df = _load_bundled_workbook()
        source_label = DEFAULT_EXCEL_PATH.name

    _init_session_defaults(defaults)

    catalog_key = f"editable_catalog::{source_label}"
    if catalog_key not in st.session_state:
        st.session_state[catalog_key] = base_catalog_df.copy()
    active_catalog_df = st.session_state[catalog_key]

    valid_usable = active_catalog_df[
        active_catalog_df["pump_head_min_m"].combine(
            active_catalog_df["turbine_head_min_m"], max
        )
        <= active_catalog_df["pump_head_max_m"].combine(
            active_catalog_df["turbine_head_max_m"], min
        )
    ]
    slider_min = float(
        valid_usable[["pump_head_min_m", "turbine_head_min_m"]].max(axis=1).min()
    )
    slider_max = float(
        valid_usable[["pump_head_max_m", "turbine_head_max_m"]].min(axis=1).max()
    )

    # ── Sidebar: Basic Inputs (Always Visible) ────────────────────────────────
    with st.sidebar:
        st.header("1. Basic Site & Sizing Inputs")

        sizing_mode_label = st.radio(
            "Sizing Mode",
            options=["Quarry Volume (m³)", "Target Power (kW)"],
            horizontal=True,
            key="sizing_mode_label",
            help=(
                "Quarry Volume Mode: enter actual paired pit volume (m³) so each machine "
                "calculates its own generating power & annual kWh. "
                "Target Power Mode: enter desired kW output."
            ),
        )
        sizing_mode = "volume" if sizing_mode_label.startswith("Quarry") else "power"

        col_r1, col_r2 = st.columns(2)
        with col_r1:
            if st.button("Reset: Volume", use_container_width=True):
                _apply_preset(defaults, "volume")
                st.rerun()
        with col_r2:
            if st.button("Reset: 55 kW", use_container_width=True):
                _apply_preset(defaults, "power")
                st.rerun()

        gross_head_m = st.slider(
            "Gross Head (m)",
            min_value=slider_min,
            max_value=slider_max,
            step=1.0,
            key="gross_head_m",
            help="Vertical elevation drop between upper and lower quarry water levels.",
        )

        pit_distance_m = st.number_input(
            "Horizontal Pit Distance (m)",
            min_value=0.0,
            max_value=20000.0,
            step=25.0,
            key="pit_distance_m",
            help="Horizontal GIS distance between upper and lower quarry pits. Drives penstock slope length & cost.",
        )
        lh_ratio = ((pit_distance_m ** 2 + gross_head_m ** 2) ** 0.5) / gross_head_m
        st.caption(f"Slope length: **{(pit_distance_m ** 2 + gross_head_m ** 2) ** 0.5:,.1f} m**  |  L/H ratio: **{lh_ratio:.2f}**")

        if sizing_mode == "volume":
            quarry_volume_m3 = st.number_input(
                "Quarry Pair Volume (m³)",
                min_value=10.0,
                max_value=10_000_000.0,
                step=500.0,
                key="quarry_volume_m3",
            )
            usable_vol_pct = st.slider(
                "Usable Volume (%)",
                min_value=50,
                max_value=100,
                step=5,
                key="usable_vol_pct",
                help="Use 100% if your GIS volume already applied the 80% usable rule, or 80% for raw pit volume.",
            )
            usable_volume_fraction = usable_vol_pct / 100.0
            rated_power_kw = float(st.session_state.rated_power_kw)
            st.caption(
                f"Effective usable volume: **{quarry_volume_m3 * usable_volume_fraction:,.0f} m³**"
            )
        else:
            rated_power_kw = st.number_input(
                "Rated Generating Power (kW)",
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
            )
        with c_dur2:
            charge_hours = st.number_input(
                "Charge (hrs/cycle)",
                min_value=0.25,
                max_value=24.0,
                step=0.5,
                key="charge_hours",
            )

        charging_price = st.number_input(
            "Charging Electricity Price (INR/kWh)",
            min_value=0.0,
            max_value=50.0,
            step=0.25,
            key="charging_price",
        )

        include_res = st.checkbox(
            "Include Reservoir Construction Cost",
            key="include_reservoir_cost",
            help="Unchecked = ₹0/m³ (brownfield abandoned quarry pits).",
        )
        if include_res:
            reservoir_cost = st.number_input(
                "Reservoir Cost (INR/m³)",
                min_value=0.0,
                max_value=50000.0,
                step=100.0,
                key="reservoir_cost",
            )
        else:
            reservoir_cost = 0.0

        # ── Sidebar: Advanced Filters ─────────────────────────────────────────
        st.divider()
        with st.expander("2. Advanced Filters", expanded=False):
            match_mode = st.radio(
                "Machine Matching Criteria",
                options=[
                    "Head + Power range (Excel strict)",
                    "Head only (ignore power limits)",
                ],
                index=0,
            )
            require_power_match = match_mode.startswith("Head + Power")

            all_configs = sorted(active_catalog_df["configuration"].unique().tolist())
            sel_configs = st.multiselect(
                "Configuration",
                options=all_configs,
                default=all_configs,
            )

            all_pumps = sorted(active_catalog_df["pump_type"].unique().tolist())
            sel_pumps = st.multiselect(
                "Pump (or pumping machine)",
                options=all_pumps,
                default=[],
                placeholder="All pump types",
            )

            all_turbines = sorted(active_catalog_df["turbine_type"].unique().tolist())
            sel_turbines = st.multiselect(
                "Turbine (or generating machine)",
                options=all_turbines,
                default=[],
                placeholder="All turbine types",
            )

            use_max_lcoe = st.checkbox("Filter by Maximum LCOE (INR/kWh)", value=False)
            max_lcoe = (
                st.number_input(
                    "Max LCOE (INR/kWh)",
                    min_value=1.0,
                    max_value=500.0,
                    value=30.0,
                    step=1.0,
                )
                if use_max_lcoe
                else None
            )

            min_rte_pct = st.slider(
                "Minimum Round-Trip Efficiency (%)",
                min_value=0,
                max_value=90,
                value=0,
                step=5,
            )
            min_rte = (min_rte_pct / 100.0) if min_rte_pct > 0 else None

        # ── Sidebar: Advanced Engineering & Financial Settings ────────────────
        with st.expander("3. Advanced Engineering & Financial Settings", expanded=False):
            cycles_per_year = st.number_input(
                "Cycles per year (D9)",
                min_value=1.0,
                max_value=1000.0,
                value=float(defaults.cycles_per_year),
                step=10.0,
            )
            availability = st.number_input(
                "Plant availability (D10)",
                min_value=0.05,
                max_value=1.0,
                value=float(defaults.availability),
                step=0.01,
                format="%.2f",
            )
            discount_rate = st.number_input(
                "Discount rate (D12)",
                min_value=0.0,
                max_value=0.50,
                value=float(defaults.discount_rate),
                step=0.005,
                format="%.4f",
            )
            project_life = st.number_input(
                "Project life, years (D13)",
                min_value=1.0,
                max_value=100.0,
                value=float(defaults.project_life_years),
                step=1.0,
            )
            num_reservoirs = st.selectbox(
                "Number of reservoirs to build (D14)",
                options=[0, 1, 2],
                index=[0, 1, 2].index(int(defaults.num_reservoirs)),
            )
            motor_eff = st.number_input(
                "Motor efficiency (D15)",
                min_value=0.10,
                max_value=1.0,
                value=float(defaults.motor_efficiency),
                step=0.01,
                format="%.2f",
            )
            gen_eff = st.number_input(
                "Generator efficiency (D16)",
                min_value=0.10,
                max_value=1.0,
                value=float(defaults.generator_efficiency),
                step=0.01,
                format="%.2f",
            )
            elec_eff = st.number_input(
                "Electrical efficiency, each direction (D17)",
                min_value=0.10,
                max_value=1.0,
                value=float(defaults.electrical_efficiency),
                step=0.01,
                format="%.2f",
            )
            head_loss = st.number_input(
                "Hydraulic head loss, each direction (D18)",
                min_value=0.0,
                max_value=0.50,
                value=float(defaults.hydraulic_head_loss),
                step=0.01,
                format="%.2f",
            )
            bop_factor = st.number_input(
                "Non-penstock BoP factor (D20)",
                min_value=0.0,
                max_value=5.0,
                value=float(defaults.bop_factor),
                step=0.05,
                format="%.2f",
                help="Excludes penstock (0.45x default) so there is zero double-counting with distance-based penstock cost.",
            )
            penstock_steel_rate = st.number_input(
                "Installed penstock steel rate, INR/kg (D21)",
                min_value=0.0,
                max_value=2000.0,
                value=float(defaults.penstock_steel_rate_inr_per_kg),
                step=10.0,
                format="%.0f",
                help="MS steel pipe + welding, epoxy coating, anchor blocks & quarry installation (₹180/kg default). Set 0 to exclude penstock.",
            )
            indirect_frac = st.number_input(
                "Indirect costs fraction (D21)",
                min_value=0.0,
                max_value=1.0,
                value=float(defaults.indirect_cost_fraction),
                step=0.01,
                format="%.2f",
            )
            contingency_frac = st.number_input(
                "Contingency fraction (D22)",
                min_value=0.0,
                max_value=1.0,
                value=float(defaults.contingency_fraction),
                step=0.01,
                format="%.2f",
            )
            fixed_om_frac = st.number_input(
                "Fixed O&M fraction of CapEx/yr (D23)",
                min_value=0.0,
                max_value=0.50,
                value=float(defaults.fixed_om_fraction),
                step=0.005,
                format="%.3f",
            )
            var_om = st.number_input(
                "Variable O&M, INR/kWh (D24)",
                min_value=0.0,
                max_value=20.0,
                value=float(defaults.variable_om_inr_per_kwh),
                step=0.01,
                format="%.3f",
            )
            include_replacement = st.checkbox(
                "Include machine replacement (D25)",
                value=bool(defaults.include_replacement),
            )
            gravity = st.number_input(
                "Gravity, m/s² (D26)",
                min_value=9.0,
                max_value=10.5,
                value=float(defaults.gravity),
                step=0.01,
                format="%.2f",
            )

    # ── Execute Unified Pipeline (Single Gross Head) ──────────────────────────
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

    # ── One-Click Download Bar ────────────────────────────────────────────────
    dl_col1, dl_col2, dl_col3 = st.columns([1.4, 1.4, 3.2])
    excel_bytes = export_results_excel_bytes(results)
    csv_bytes = export_full_csv_bytes(results)
    if sizing_mode == "volume":
        file_tag = f"H{int(gross_head_m)}m_V{int(inputs.usable_quarry_volume_m3)}m3"
        mode_banner = f"**Mode:** Quarry Volume ({inputs.usable_quarry_volume_m3:,.0f} m³ usable)"
    else:
        file_tag = f"H{int(gross_head_m)}m_P{int(rated_power_kw)}kW"
        mode_banner = f"**Mode:** Target Power ({rated_power_kw:.1f} kW)"

    with dl_col1:
        st.download_button(
            label="📥 Download Complete Results (.xlsx)",
            data=excel_bytes,
            file_name=f"PSH_LCOE_Results_{file_tag}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with dl_col2:
        st.download_button(
            label="📄 Download Full Calculations (.csv)",
            data=csv_bytes,
            file_name=f"PSH_LCOE_Full_{file_tag}.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with dl_col3:
        st.info(
            f"{mode_banner}  |  **Head:** {gross_head_m:.0f} m  |  "
            f"**Distance:** {pit_distance_m:,.0f} m (L/H = {lh_ratio:.1f})  |  "
            f"**CRF:** {results.crf:.4f}"
        )

    # ── Top KPI Cards ─────────────────────────────────────────────────────────
    matched = results.matched_table
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Matching Systems", f"{len(matched)} / {len(results.full_table)}")
    if not matched.empty:
        best = matched.iloc[0]
        best_name = (
            best["pump_type"]
            if best["pump_type"] == best["turbine_type"]
            else f"{best['pump_type']} + {best['turbine_type']}"
        )
        k2.metric("Rank #1 LCOE", f"₹{best['lcoe_total_inr_per_kwh']:.2f}/kWh", delta=best_name, delta_color="off")
        if sizing_mode == "volume":
            k3.metric("Rank #1 Generating Power", f"{best['effective_power_kw']:.1f} kW")
            k4.metric("Rank #1 Annual Energy", f"{best['annual_electricity_delivered_kwh']:,.0f} kWh/yr")
        else:
            k3.metric(
                "Highest Round-Trip Eff.",
                f"{matched['round_trip_efficiency'].max() * 100:.1f}%",
            )
            k4.metric(
                "Annual Energy Delivered",
                f"{best['annual_electricity_delivered_kwh']:,.0f} kWh/yr",
            )
    else:
        k2.metric("Rank #1 LCOE", "No matches")
        k3.metric("Rank #1 Generating Power" if sizing_mode == "volume" else "Highest Round-Trip Eff.", "—")
        k4.metric("Rank #1 Annual Energy" if sizing_mode == "volume" else "Annual Energy Delivered", "—")

    # ── Main Content Tabs ─────────────────────────────────────────────────────
    tab_dash, tab_edit, tab_full, tab_sources = st.tabs(
        [
            "📊 Dashboard & Charts",
            "✏️ Edit Equipment Costs (Live)",
            "📋 Full Calculations (All 35 Rows)",
            "📚 Sources & Workflow",
        ]
    )

    with tab_dash:
        if matched.empty:
            st.warning(
                "No pump/turbine combinations match your current head, sizing inputs, "
                "and advanced filters. Tip: If required pump motor power exceeds machine limits, "
                "try increasing **Charge (hrs/cycle)** in the sidebar, adjusting Gross Head, "
                "or switching to 'Head only' under Advanced Filters."
            )
        else:
            st.subheader(
                f"Feasible Pump + Turbine / PAT Combinations at {gross_head_m:.0f} m Head ({len(matched)} matches)"
            )
            st.dataframe(
                results.dashboard_table,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Pump efficiency": st.column_config.NumberColumn(format="%.2f"),
                    "Turbine efficiency": st.column_config.NumberColumn(format="%.2f"),
                    "Generating power (kW)": st.column_config.NumberColumn(format="%.1f"),
                    "Annual energy delivered (kWh/yr)": st.column_config.NumberColumn(format="%,.0f"),
                    "Pump equipment cost (INR per kW of motor power)": st.column_config.NumberColumn(
                        format="₹%,.2f"
                    ),
                    "Turbine equipment cost (INR per kW of generator power)": st.column_config.NumberColumn(
                        format="₹%,.2f"
                    ),
                    "LEVELIZED COST OF ENERGY (INR per kWh delivered)": st.column_config.NumberColumn(
                        format="₹%.2f"
                    ),
                },
            )

            ch1, ch2 = st.columns(2)
            with ch1:
                st.subheader("LCOE Cost Breakdown (INR/kWh)")
                plot_df = matched.copy()
                plot_df["System"] = plot_df.apply(
                    lambda r: f"R{int(r['rank'])} | #{int(r['combination_number'])} "
                    + (
                        r["pump_type"]
                        if r["pump_type"] == r["turbine_type"]
                        else f"{r['pump_type']} + {r['turbine_type']}"
                    ),
                    axis=1,
                )
                fig_bar = go.Figure()
                components = [
                    ("lcoe_capital_inr_per_kwh", "Capital", "#1F4E78"),
                    ("lcoe_fixed_om_inr_per_kwh", "Fixed O&M", "#2E75B6"),
                    ("lcoe_replacement_inr_per_kwh", "Replacement", "#9DC3E6"),
                    ("lcoe_variable_om_inr_per_kwh", "Variable O&M", "#F4B183"),
                    ("lcoe_charging_inr_per_kwh", "Charging Electricity", "#C55A11"),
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
                fig_bar.update_layout(
                    barmode="stack",
                    xaxis_title="LCOE (INR / kWh delivered)",
                    yaxis=dict(autorange="reversed"),
                    height=max(360, len(plot_df) * 34 + 120),
                    margin=dict(l=10, r=10, t=20, b=40),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0),
                )
                st.plotly_chart(fig_bar, use_container_width=True)

            with ch2:
                if sizing_mode == "volume":
                    st.subheader("Annual Energy Delivered vs. LCOE")
                    scatter_df = plot_df.copy()
                    fig_trade = px.scatter(
                        scatter_df,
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
                            "lcoe_total_inr_per_kwh": "LCOE (INR / kWh) — lower is better",
                            "annual_electricity_delivered_kwh": "Annual Energy (kWh/yr) — higher is better",
                            "configuration": "Configuration",
                        },
                    )
                    fig_trade.update_layout(
                        height=max(360, len(plot_df) * 34 + 120),
                        margin=dict(l=10, r=10, t=20, b=40),
                        legend=dict(orientation="h", yanchor="top", y=-0.22, x=0),
                    )
                    st.plotly_chart(fig_trade, use_container_width=True)
                else:
                    st.subheader("Total CapEx (INR Lakhs) vs. LCOE")
                    cap_df = plot_df.copy()
                    cap_df["capex_lakhs"] = cap_df["total_capital_cost_inr"] / 1e5
                    fig_cap = px.scatter(
                        cap_df,
                        x="lcoe_total_inr_per_kwh",
                        y="capex_lakhs",
                        color="configuration",
                        hover_name="System",
                        labels={
                            "lcoe_total_inr_per_kwh": "LCOE (INR / kWh)",
                            "capex_lakhs": "Total CapEx (INR Lakhs)",
                            "configuration": "Configuration",
                        },
                    )
                    fig_cap.update_layout(
                        height=max(360, len(plot_df) * 34 + 120),
                        margin=dict(l=10, r=10, t=20, b=40),
                        legend=dict(orientation="h", yanchor="top", y=-0.22, x=0),
                    )
                    st.plotly_chart(fig_cap, use_container_width=True)

    with tab_edit:
        st.subheader("Live Master Table Equipment Cost & Efficiency Editor")
        st.caption(
            "Edit pump/turbine unit costs (INR/kW) or efficiencies below to test real vendor quotes. "
            "For single-unit PAT / Reversible rows (1 machine), editing either Pump or Turbine cost "
            "automatically keeps both columns synced."
        )
        if st.button("Reset Table to Original Excel Values"):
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
            if abs(new_p - old_p) > 1e-9 and abs(new_q - old_q) <= 1e-9:
                updated.at[idx, "turbine_cost_inr_per_kw"] = new_p
            elif abs(new_q - old_q) > 1e-9 and abs(new_p - old_p) <= 1e-9:
                updated.at[idx, "pump_cost_inr_per_kw"] = new_q

        if not updated.equals(active_catalog_df):
            st.session_state[catalog_key] = updated
            st.rerun()

    with tab_full:
        st.subheader("Complete Calculations — All 35 Combinations")
        st.caption(
            "Includes every hydraulic sizing variable, calculated generating power (kW), "
            "pump motor power (kW), annual energy delivered (kWh/yr), CapEx, annual charges, "
            "and 5-part LCOE breakdown."
        )
        st.dataframe(
            prepare_full_export_df(results),
            use_container_width=True,
            hide_index=True,
        )

    with tab_sources:
        st.subheader("Data Sources & Benchmarks (from Excel 'Sources' Sheet)")
        if not sources_df.empty:
            st.dataframe(
                sources_df,
                use_container_width=True,
                hide_index=True,
                column_config={"Link": st.column_config.LinkColumn("Link")},
            )
        else:
            st.info("No Sources sheet found in the uploaded workbook.")

        st.subheader("Model Scope & Screening Limitations (For Expert Review)")
        st.info(
            "This interactive tool is a **Stage-1 Pre-Feasibility & Geographic Information System Screening Calculator** "
            "for reusing paired abandoned granite quarry pits in Kerala. Key modeling boundaries:\n"
            "- **Equipment pricing**: Flat Indian Rupees per kilowatt screening rates (no power-law economies of scale yet).\n"
            "- **Hydraulic head loss**: Fixed 5% per direction (penstock cost scales with distance via Barlow steel sizing, while friction loss is constant).\n"
            "- **Operating head**: Constant gross head per cycle (drawdown variation and off-design efficiency shifts are excluded).\n"
            "- **Water balance**: Assumes watertight granite quarry pits with zero reservoir excavation cost (evaporation/seepage make-up excluded).\n"
            "- **Financial scope**: Simplified Levelized Cost of Energy (excludes income taxes, depreciation shields, debt-equity structure, and inflation)."
        )

        st.subheader("HydroGenerate-Inspired Pipeline Architecture")
        st.markdown(
            """
            1. **Data Loader (`psh_engine/data_loader.py`)**: Reads your Excel Master Table inputs (`D5:D26`),
               all 35 machine combinations (`A56:S90`), and the `Sources` sheet directly.
            2. **Machine Selection (`psh_engine/selection.py`)**: Computes usable head `[MAX(F, H), MIN(G, I)]`,
               checks your site's Gross Head, and verifies turbine & pump power limits.
            3. **Hydraulic & Penstock Sizing (`psh_engine/hydraulics.py`)**: Supports both **Quarry Volume Mode**
               (`Q = V_usable / (t_d × 3600)` → `P_gen = g × Q × H_gen × η_t × η_g × η_e`) and
               **Target Power Mode** (`P_gen = D6` → `Q` and `V`), plus distance-driven MS steel penstock sizing
               (`L = √(distance² + H²)`, diameter at `3.0 m/s`, Barlow hoop wall thickness, `Col AV–AX`).
            4. **Economic & LCOE Engine (`psh_engine/economics.py`)**: Computes CRF (`D29`), single-machine PAT vs.
               two-machine equipment cost (`AG`), non-penstock BoP (`0.45×`) + penstock (`AX`) + reservoir (`AH`)
               total CapEx (`AI`), multi-replacement discounting (`AL`), 5-part LCOE (`AN–AS`), and ranking (`AT`).
            """
        )


if __name__ == "__main__":
    main()
