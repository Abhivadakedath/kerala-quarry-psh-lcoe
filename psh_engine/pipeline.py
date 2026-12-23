"""Unified PSH analysis pipeline (HydroGenerate-inspired single-entry workflow).

Supports both:
  - sizing_mode == "volume" (Quarry Pair Volume -> actual power & annual energy per machine)
  - sizing_mode == "power"  (Target Rated Power -> required reservoir volume per machine)
"""

from __future__ import annotations

from typing import Optional
import numpy as np
import pandas as pd

from .economics import assign_ranks, compute_replacement_pv_factor, evaluate_economics
from .hydraulics import evaluate_hydraulics
from .models import FilterConfig, PSHInputs, PSHResults
from .selection import apply_criteria_and_filters, evaluate_head_selection


DASHBOARD_COLUMNS = [
    "Sl No",
    "Configuration",
    "Pump (or pumping machine)",
    "Turbine (or generating machine)",
    "Pump head range - minimum (m)",
    "Pump head range - maximum (m)",
    "Turbine head range - minimum (m)",
    "Turbine head range - maximum (m)",
    "Pump efficiency",
    "Turbine efficiency",
    "Pump equipment cost (INR per kW of motor power)",
    "Turbine equipment cost (INR per kW of generator power)",
    "LEVELIZED COST OF ENERGY (INR per kWh delivered)",
    "Rank",
]

VOLUME_DASHBOARD_COLUMNS = [
    "Sl No",
    "Configuration",
    "Pump (or pumping machine)",
    "Turbine (or generating machine)",
    "Pump head range - minimum (m)",
    "Pump head range - maximum (m)",
    "Turbine head range - minimum (m)",
    "Turbine head range - maximum (m)",
    "Pump efficiency",
    "Turbine efficiency",
    "Generating power (kW)",
    "Annual energy delivered (kWh/yr)",
    "Penstock cost (INR)",
    "Pump equipment cost (INR per kW of motor power)",
    "Turbine equipment cost (INR per kW of generator power)",
    "LEVELIZED COST OF ENERGY (INR per kWh delivered)",
    "Rank",
]


def _format_range_or_val(lo: float, hi: float, decimals: int = 2) -> float | str:
    if abs(hi - lo) < 1e-6:
        return round(lo, decimals)
    if decimals == 0:
        return f"{lo:,.0f} – {hi:,.0f}"
    return f"{lo:.{decimals}f} – {hi:.{decimals}f}"


def build_dashboard_table(matched_df: pd.DataFrame, inputs: PSHInputs) -> pd.DataFrame:
    """Build the dashboard table (exact 14 user-requested columns in Power Mode,
    plus Generating power & Annual energy delivered per machine in Volume Mode)."""
    target_cols = (
        VOLUME_DASHBOARD_COLUMNS if inputs.sizing_mode == "volume" else DASHBOARD_COLUMNS
    )
    if matched_df.empty:
        return pd.DataFrame(columns=target_cols)

    ordered = matched_df.sort_values(
        by=["rank", "combination_number"], ascending=[True, True]
    ).reset_index(drop=True)

    has_head_variation = (
        inputs.reservoir_cost_inr_per_m3 > 0.0
        and inputs.head_max_m > inputs.head_min_m
    )

    lcoe_col = ordered.apply(
        lambda r: _format_range_or_val(
            float(r["lcoe_min_inr_per_kwh"]),
            float(r["lcoe_max_inr_per_kwh"]),
            decimals=2,
        )
        if has_head_variation
        else round(float(r["lcoe_min_inr_per_kwh"]), 2),
        axis=1,
    )

    data = {
        "Sl No": range(1, len(ordered) + 1),
        "Configuration": ordered["configuration"],
        "Pump (or pumping machine)": ordered["pump_type"],
        "Turbine (or generating machine)": ordered["turbine_type"],
        "Pump head range - minimum (m)": ordered["pump_head_min_m"],
        "Pump head range - maximum (m)": ordered["pump_head_max_m"],
        "Turbine head range - minimum (m)": ordered["turbine_head_min_m"],
        "Turbine head range - maximum (m)": ordered["turbine_head_max_m"],
        "Pump efficiency": ordered["pump_efficiency"],
        "Turbine efficiency": ordered["turbine_efficiency"],
    }

    if inputs.sizing_mode == "volume":
        data["Generating power (kW)"] = ordered.apply(
            lambda r: _format_range_or_val(
                float(r["effective_power_kw_at_hmin"]),
                float(r["effective_power_kw_at_hmax"]),
                decimals=1,
            ),
            axis=1,
        )
        data["Annual energy delivered (kWh/yr)"] = ordered.apply(
            lambda r: _format_range_or_val(
                float(r["annual_electricity_delivered_kwh_at_hmin"]),
                float(r["annual_electricity_delivered_kwh_at_hmax"]),
                decimals=0,
            ),
            axis=1,
        )
        data["Penstock cost (INR)"] = ordered["penstock_cost_inr"].round(0)

    data.update(
        {
            "Pump equipment cost (INR per kW of motor power)": ordered[
                "pump_cost_inr_per_kw"
            ],
            "Turbine equipment cost (INR per kW of generator power)": ordered[
                "turbine_cost_inr_per_kw"
            ],
            "LEVELIZED COST OF ENERGY (INR per kWh delivered)": lcoe_col,
            "Rank": ordered["rank"].astype(int),
        }
    )
    return pd.DataFrame(data)


def compute_head_sweep(
    matched_df: pd.DataFrame,
    inputs: PSHInputs,
    crf: float,
    num_points: int = 25,
) -> pd.DataFrame:
    """Evaluate exact LCOE, generating power, and reservoir volume across [H_eff_min, H_eff_max]."""
    if matched_df.empty:
        return pd.DataFrame(
            columns=[
                "combination_number",
                "system_label",
                "configuration",
                "head_m",
                "effective_power_kw",
                "reservoir_volume_m3",
                "lcoe_inr_per_kwh",
            ]
        )

    rows = []
    for _, r in matched_df.iterrows():
        h_lo = float(r["effective_head_min_m"])
        h_hi = float(r["effective_head_max_m"])
        heads = np.array([h_lo]) if abs(h_hi - h_lo) < 1e-9 else np.linspace(h_lo, h_hi, num_points)
        label = f"#{int(r['combination_number'])}: {r['pump_type']} + {r['turbine_type']}"
        if r["pump_type"] == r["turbine_type"]:
            label = f"#{int(r['combination_number'])}: {r['pump_type']}"

        eta_t = float(r["turbine_efficiency"])
        rte = float(r["round_trip_efficiency"])
        p_cost = float(r["pump_cost_inr_per_kw"])
        t_cost = float(r["turbine_cost_inr_per_kw"])
        n_mach = int(r["num_machines"])
        pv_factor = (
            compute_replacement_pv_factor(
                float(r["machine_life_years"]),
                inputs.project_life_years,
                inputs.discount_rate,
            )
            if inputs.include_replacement
            else 0.0
        )

        for h in heads:
            gen_h = h * (1.0 - inputs.hydraulic_head_loss)
            if inputs.sizing_mode == "volume":
                vol = inputs.usable_quarry_volume_m3
                flow = vol / (inputs.discharge_hours * 3600.0)
                p_gen = (
                    inputs.gravity
                    * flow
                    * gen_h
                    * eta_t
                    * inputs.generator_efficiency
                    * inputs.electrical_efficiency
                )
            else:
                p_gen = inputs.rated_power_kw
                flow = p_gen / (
                    inputs.gravity
                    * gen_h
                    * eta_t
                    * inputs.generator_efficiency
                    * inputs.electrical_efficiency
                )
                vol = flow * inputs.discharge_hours * 3600.0

            p_pump = p_gen * inputs.discharge_hours / rte / inputs.charge_hours
            annual_kwh = (
                p_gen
                * inputs.discharge_hours
                * inputs.cycles_per_year
                * inputs.availability
            )
            equip = (
                max(p_gen, p_pump) * t_cost
                if n_mach == 1
                else p_gen * t_cost + p_pump * p_cost
            )
            res_cost = inputs.num_reservoirs * vol * inputs.reservoir_cost_inr_per_m3
            capex = (
                (equip * (1.0 + inputs.bop_factor) + res_cost)
                * (1.0 + inputs.indirect_cost_fraction)
                * (1.0 + inputs.contingency_fraction)
            )
            annual_repl = equip * pv_factor * crf
            annual_chg = annual_kwh / rte * inputs.charging_price_inr_per_kwh
            lcoe = (
                (capex * crf) / annual_kwh
                + (capex * inputs.fixed_om_fraction) / annual_kwh
                + annual_repl / annual_kwh
                + inputs.variable_om_inr_per_kwh
                + annual_chg / annual_kwh
            )
            rows.append(
                {
                    "combination_number": int(r["combination_number"]),
                    "system_label": label,
                    "configuration": r["configuration"],
                    "head_m": float(h),
                    "effective_power_kw": float(p_gen),
                    "reservoir_volume_m3": float(vol),
                    "lcoe_inr_per_kwh": float(lcoe),
                }
            )

    return pd.DataFrame(rows)


def run_psh_analysis(
    catalog_df: pd.DataFrame,
    inputs: PSHInputs,
    filters: Optional[FilterConfig] = None,
    sources_df: Optional[pd.DataFrame] = None,
) -> PSHResults:
    """Execute the full HydroGenerate-style PSH sizing & LCOE pipeline."""
    inputs.validate()
    active_filters = filters if filters is not None else FilterConfig()

    # Stage 1: Head range overlap selection
    df = evaluate_head_selection(catalog_df, inputs)

    # Stage 2: Hydraulic & energy sizing (Volume Mode or Target Power Mode)
    df = evaluate_hydraulics(df, inputs)

    # Stage 3: Economics & LCOE across [H_eff_min, H_eff_max]
    df, crf = evaluate_economics(df, inputs)

    # Stage 4: Generating & pump power fit, criteria match, advanced filters & ranking
    df = apply_criteria_and_filters(df, active_filters)
    rank_col = (
        "lcoe_max_inr_per_kwh"
        if active_filters.rank_by == "lcoe_max"
        else "lcoe_min_inr_per_kwh"
    )
    df = assign_ranks(df, rank_col=rank_col)

    matched_df = (
        df[df["passes_all_filters"]]
        .sort_values(by=["rank", "combination_number"], ascending=[True, True])
        .reset_index(drop=True)
    )

    dashboard_df = build_dashboard_table(matched_df, inputs)
    head_sweep_df = compute_head_sweep(matched_df, inputs, crf)

    return PSHResults(
        inputs=inputs,
        filters=active_filters,
        crf=crf,
        full_table=df,
        matched_table=matched_df,
        dashboard_table=dashboard_df,
        head_sensitivity=head_sweep_df,
        sources=sources_df if sources_df is not None else pd.DataFrame(),
    )
